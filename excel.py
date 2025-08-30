#leitura de dados em python

from openpyxl import load_workbook

planilha_vendas = load_workbook('vendas_de_lanches.xlsx')

pagina_vendas = planilha_vendas['Sheet']

for linha in pagina_vendas.iter_rows(values_only=True):
    print(linha)