# Analise de preco de produto

Utilitario em Python para coletar produtos de diferentes lojas com `Playwright` e gerar saidas estruturadas em `JSON` e `XLSX`.

A ideia do projeto e centralizar a configuracao de scraping em um arquivo externo, para que o mesmo codigo consiga analisar sites diferentes apenas trocando seletores e parametros de scroll.

## Como funciona

1. O script le o arquivo `sites_to_scrape.json`.
2. Cada URL configurada define como os produtos devem ser encontrados e quais campos devem ser extraidos.
3. O coletor abre cada pagina com `Playwright`, aplica scroll quando necessario e captura os primeiros produtos encontrados.
4. Os resultados sao salvos na pasta `output/`.

## Estrutura do JSON

O arquivo `sites_to_scrape.json` deve ser um objeto em que cada chave e uma URL e cada valor contem as regras de coleta para aquele site.

Exemplo:

```json
{
  "https://www.exemplo-loja.com.br/produtos": {
    "product_selector": ".product-card",
    "fields": {
      "nome": ".product-name",
      "preco": ".product-price"
    },
    "scroll_required": true,
    "scroll_iterations": 2,
    "script": false,
    "script_code": ""
  }
}
```

Campos esperados:
- `product_selector`: seletor CSS do container principal do produto.
- `fields`: mapa de campos que serao extraidos dentro de cada produto.
- `scroll_required`: define se a pagina precisa de scroll antes da coleta.
- `scroll_iterations`: quantidade de scrolls usados para carregar mais conteudo.
- `script`: ativa ou nao a execucao de um script customizado antes da coleta.
- `script_code`: codigo JavaScript opcional para paginas que exigem interacao extra.

## Saidas

O projeto grava os arquivos gerados em `output/`:
- `dados_produtos.json`
- `relatorio_produtos.xlsx`

## Flags

Por padrao, o script gera as duas saidas.

- `--json`: gera apenas o arquivo JSON.
- `--xlsx`: gera apenas o arquivo XLSX.

Exemplos:

```bash
python analise_mais_vendidos.py
python analise_mais_vendidos.py --json
python analise_mais_vendidos.py --xlsx
```

