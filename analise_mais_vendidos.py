import argparse
import json
import time
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font
from playwright.sync_api import sync_playwright

# Configurações
DEBUG = False
HEADLESS = True
TIMEOUT = 15000
USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36"
CONFIG_PATH = Path(__file__).with_name("sites_to_scrape.json")
OUTPUT_DIR = Path(__file__).with_name("output")
JSON_OUTPUT_PATH = OUTPUT_DIR / "dados_produtos.json"
XLSX_OUTPUT_PATH = OUTPUT_DIR / "relatorio_produtos.xlsx"

SITES_TO_SCRAPE = {}
EXAMPLE_CONFIG = {
    "https://www.exemplo-loja.com.br/produtos": {
        "product_selector": ".product-card",
        "fields": {
            "nome": ".product-name",
            "preco": ".product-price"
        },
        "scroll_required": True,
        "scroll_iterations": 2,
        "script": False,
        "script_code": ""
    }
}


def load_sites_to_scrape() -> Dict:
    # O JSON deve ser um objeto onde cada chave e uma URL e cada valor tem:
    # product_selector (string), fields (objeto com nome/preco), scroll_required
    # (boolean), scroll_iterations (numero), script (boolean) e script_code (string).
    if not CONFIG_PATH.exists():
        with CONFIG_PATH.open("w", encoding="utf-8") as f:
            json.dump(EXAMPLE_CONFIG, f, ensure_ascii=False, indent=2)
        print(
            f"Arquivo de configuracao criado em '{CONFIG_PATH.name}'. "
            "Preencha o JSON antes de executar o script novamente."
        )
        raise SystemExit(1)

    with CONFIG_PATH.open("r", encoding="utf-8") as f:
        return json.load(f)


def parse_args():
    parser = argparse.ArgumentParser(
        description="Analisa produtos de sites configurados em sites_to_scrape.json."
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Gera apenas a saída JSON em output/dados_produtos.json.",
    )
    parser.add_argument(
        "--xlsx", "--excel",
        action="store_true",
        help="Gera apenas a saída XLSX em output/relatorio_produtos.xlsx.",
    )
    return parser.parse_args()


def smart_scroll(page, iterations: int = 1):
    """Faz scroll suave na página conforme necessário"""
    for _ in range(iterations):
        page.evaluate("""() => {
            window.scrollBy(0, window.innerHeight * 0.8);
        }""")
        time.sleep(1)


def run_script(page, script: str):
    page.evaluate(script)


def extract_product_data(product_element, fields: Dict) -> Dict:
    """Extrai dados específicos de um elemento de produto"""
    product_data = {}
    for field_name, selector in fields.items():
        element = product_element.query_selector(selector)
        product_data[field_name] = element.inner_text().strip() if element else "N/A"
    return product_data


def scrape_site(page, url: str, rules: Dict) -> Optional[List[Dict]]:
    """Coleta dados dos produtos de um site"""
    try:
        print(f"\nProcessando: {url}")
        page.goto(url, timeout=TIMEOUT)
        page.wait_for_load_state("networkidle")
        if DEBUG:
            html_completo = page.content()
            with open("debug_pagina.html", "w", encoding="utf-8") as f:
                f.write(html_completo)
            print("HTML salvo em 'debug_pagina.html'")

        if rules.get("script", False):
            time.sleep(5)
            run_script(page, rules.get("script_code"))

        if rules.get("scroll_required", False):
            smart_scroll(page, rules.get("scroll_iterations", 2))
            time.sleep(1.5)

        page.wait_for_selector(rules["product_selector"], timeout=5000)
        product_elements = page.query_selector_all(rules["product_selector"])
        print(f"Encontrados {len(product_elements)} produtos")

        product_elements = product_elements[:10]
        products_data = []
        for product in product_elements:
            products_data.append(extract_product_data(product, rules["fields"]))

        return products_data

    except Exception as e:
        print(f"Erro ao processar {url}: {str(e)}")
        return None


def create_excel_report(data: Dict, filename: Path):
    """Cria arquivo XLSX com múltiplas abas usando apenas o domínio principal"""
    wb = Workbook()

    if "Sheet" in wb.sheetnames:
        wb.remove(wb["Sheet"])

    for site_url, products in data.items():
        domain_parts = site_url.split("//")[-1].split("/")[0].split(".")
        if len(domain_parts) >= 3:
            sheet_name = domain_parts[1]
        else:
            sheet_name = domain_parts[0].split(".")[0]

        sheet_name = "".join(c for c in sheet_name if c.isalnum() or c in ("_", "-"))[:31]
        ws = wb.create_sheet(title=sheet_name)

        if products:
            headers = list(products[0].keys())
            for col_num, header in enumerate(headers, 1):
                cell = ws.cell(row=1, column=col_num, value=header)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center")

            for row_num, product in enumerate(products, 2):
                for col_num, (_, value) in enumerate(product.items(), 1):
                    ws.cell(row=row_num, column=col_num, value=value)

            for col in ws.columns:
                max_length = 0
                column = col[0].column_letter
                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except Exception:
                        pass
                adjusted_width = (max_length + 2) * 1.2
                ws.column_dimensions[column].width = adjusted_width

    wb.save(filename)


def main():
    args = parse_args()
    global SITES_TO_SCRAPE
    SITES_TO_SCRAPE = load_sites_to_scrape()
    OUTPUT_DIR.mkdir(exist_ok=True)

    export_json = args.json or not args.xlsx
    export_xlsx = args.xlsx or not args.json

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=HEADLESS)
        context = browser.new_context(user_agent=USER_AGENT)
        page = context.new_page()

        all_results = {}

        for url, rules in SITES_TO_SCRAPE.items():
            products = scrape_site(page, url, rules)
            if products:
                all_results[url] = products

        browser.close()

        if export_json:
            with JSON_OUTPUT_PATH.open("w", encoding="utf-8") as f:
                json.dump(all_results, f, ensure_ascii=False, indent=2)
            print(f"\nJSON salvo em: {JSON_OUTPUT_PATH}")

        if export_xlsx:
            create_excel_report(all_results, XLSX_OUTPUT_PATH)
            print(f"XLSX salvo em: {XLSX_OUTPUT_PATH}")

        print("\nRelatório Final:")
        for url, products in all_results.items():
            print(f"\n{url} ({len(products)} produtos coletados):")
            for i, product in enumerate(products[:3], 1):
                print(f"  Produto {i}: {product.get('nome')} - {product.get('preco')}")


main()
