# Consolidador de Planilhas do Excel utilizando python

## Problema:
Áreas diferentes normalmente enviam planilhas de despesas por exemplo com formatos e nomes de colunas diferentes,
reformar e consolidar tudo manualmente é mais lento e tem mais propensão a erros.

## Solução:
Um Script em Python que usa a biblioteca 'pandas' para a gestão e manipulação dos dados da planilha. Padroniza os nomes das colunas,
junta tudo em uma única tabela e gera um relátorio no Excel, com três abas: dados consolidados, total por área e total por mês.

## Como rodar:
1. Instale as dependências: `pip install -r requirements.txt`
2. Gere os dados de exemplo: `py gerar_dados.py`
3. Rode a consolidação: `py automatizacao.py`

O relatório é salvo como `Relatorio Consolidado.xlsx`.

## Tecnologias
Python, pandas, openpyxl



