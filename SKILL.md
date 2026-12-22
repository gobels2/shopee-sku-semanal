---
name: shopee-sku-semanal
description: Use quando a pessoa entregar a exportação de desempenho de produtos da Shopee, o arquivo "parentskudetail" em .xlsx, ou pedir as unidades pagas por SKU. Exemplos - "aqui está a exportação da Shopee", "SKU e unidades da semana", "quanto vendeu cada SKU na Shopee". Gera um CSV com uma linha por SKU, sem contar venda em dobro.
---

# Unidades pagas por SKU na Shopee

O script `sku_unicos.py` fica na mesma pasta deste arquivo. Ele lê a exportação e grava um CSV com uma linha por SKU. Só precisa do Python 3.9 ou mais novo.

## Passo 1: ache a exportação

Use o arquivo que a pessoa indicou. Se ela não indicou nenhum, procure na pasta de Downloads os arquivos com nome que começa com `parentskudetail` e termina com `.xlsx`. Pegue o mais recente. Se houver mais de um período possível, pergunte qual é o certo.

## Passo 2: rode o script

```
python "${CLAUDE_SKILL_DIR}/sku_unicos.py" "<caminho da exportação>"
```

No macOS e no Linux, o comando pode ser `python3`. Para escolher onde o CSV fica, acrescente `--saida "<arquivo.csv>"`.

## Passo 3: mostre o resumo

O script imprime o resumo. Passe para a pessoa:

- as linhas lidas da planilha
- a quantidade de SKUs
- o total de unidades pagas
- cada linha que começa com `Atenção:`, se aparecer

No CSV, a linha `(diferença no anúncio)` traz as unidades que estão na linha do anúncio e em nenhuma variação. A linha `(sem SKU)` é um anúncio que não tem SKU na Shopee.

## Passo 4: diga onde está o CSV

A última linha do script traz o caminho do arquivo. Sem `--saida`, ele fica ao lado da exportação, com o mesmo nome e o final `.sku-unicos.csv`.

## Regras

- Se o script parar com uma linha que começa com `Erro:`, mostre essa linha para a pessoa. Não some a planilha por conta própria: a soma simples conta vendas em dobro.
- Não mude a exportação.
- Os SKUs com zero unidades ficam no CSV. Não tire.
- O número é o de pedidos pagos, não o de pedidos realizados.
