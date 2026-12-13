"""Gera a planilha 'Controle Financeiro PME' (projeto de demonstração do portfólio).

Abas: Lançamentos (tabela com validação), Categorias, Painel (resumo mensal com fórmulas e gráficos).
Tudo calculado por fórmulas do Excel: o cliente só lança entradas e saídas.
"""
import random
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

AZUL = "1F4E79"
CLARO = "DDEBF7"
VERDE = "C6EFCE"
VERMELHO = "FFC7CE"
BRL = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
fino = Side(style="thin", color="BFBFBF")
borda = Border(left=fino, right=fino, top=fino, bottom=fino)

CATEGORIAS = {
    "Entrada": ["Vendas", "Serviços", "Outras entradas"],
    "Saída": ["Fornecedores", "Aluguel", "Salários", "Marketing", "Impostos", "Contas (água/luz/internet)", "Outras saídas"],
}
MESES = ["Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez"]

wb = Workbook()

# ---- Categorias ----
cat = wb.active
cat.title = "Categorias"
cat.append(["Tipo", "Categoria"])
for tipo, lista in CATEGORIAS.items():
    for c in lista:
        cat.append([tipo, c])
for cell in cat[1]:
    cell.font = Font(bold=True, color="FFFFFF")
    cell.fill = PatternFill("solid", fgColor=AZUL)
cat.column_dimensions["A"].width = 12
cat.column_dimensions["B"].width = 30
n_cat = cat.max_row

# ---- Lançamentos (dados de exemplo fictícios) ----
lan = wb.create_sheet("Lançamentos", 0)
cab = ["Data", "Descrição", "Tipo", "Categoria", "Forma de pagamento", "Valor"]
lan.append(cab)
random.seed(7)
inicio = date(2026, 1, 1)
exemplos_entrada = ["Venda balcão", "Venda online", "Serviço de instalação", "Pedido atacado"]
exemplos_saida = {
    "Fornecedores": "Compra de mercadoria", "Aluguel": "Aluguel da loja", "Salários": "Folha de pagamento",
    "Marketing": "Anúncios Instagram", "Impostos": "DAS Simples Nacional",
    "Contas (água/luz/internet)": "Conta de luz", "Outras saídas": "Material de limpeza",
}
for mes in range(1, 13):
    for _ in range(random.randint(8, 12)):
        d = date(2026, mes, random.randint(1, 28))
        cat_e = random.choice(["Vendas", "Vendas", "Vendas", "Serviços", "Outras entradas"])
        lan.append([d, random.choice(exemplos_entrada), "Entrada", cat_e, random.choice(["Pix", "Cartão", "Dinheiro"]),
                    round(random.uniform(300, 2500), 2)])
    for c, desc in exemplos_saida.items():
        fixo = {"Aluguel": 2200, "Salários": 4800}.get(c)
        valor = fixo if fixo else round(random.uniform(150, 3500 if c == "Fornecedores" else 900), 2)
        lan.append([date(2026, mes, random.randint(1, 28)), desc, "Saída", c, random.choice(["Pix", "Boleto"]), valor])
rows = list(lan.iter_rows(min_row=2, values_only=True))
rows.sort(key=lambda r: r[0])
lan.delete_rows(2, lan.max_row)
for r in rows:
    lan.append(r)
ultima = lan.max_row
for r in range(2, ultima + 1):
    lan.cell(r, 1).number_format = "DD/MM/YYYY"
    lan.cell(r, 6).number_format = BRL
tab = Table(displayName="Lancamentos", ref=f"A1:F{ultima}")
tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
lan.add_table(tab)
for col, w in zip("ABCDEF", [12, 28, 10, 28, 20, 14]):
    lan.column_dimensions[col].width = w
lan.freeze_panes = "A2"
dv_tipo = DataValidation(type="list", formula1='"Entrada,Saída"', allow_blank=False)
dv_cat = DataValidation(type="list", formula1=f"=Categorias!$B$2:$B${n_cat}")
dv_pg = DataValidation(type="list", formula1='"Pix,Cartão,Dinheiro,Boleto,Transferência"')
for dv, col in [(dv_tipo, "C"), (dv_cat, "D"), (dv_pg, "E")]:
    lan.add_data_validation(dv)
    dv.add(f"{col}2:{col}2000")
lan.conditional_formatting.add(f"C2:C2000", CellIsRule(operator="equal", formula=['"Entrada"'], fill=PatternFill("solid", fgColor=VERDE)))
lan.conditional_formatting.add(f"C2:C2000", CellIsRule(operator="equal", formula=['"Saída"'], fill=PatternFill("solid", fgColor=VERMELHO)))

# ---- Painel ----
p = wb.create_sheet("Painel", 0)
p["A1"] = "Controle Financeiro PME - Painel 2026"
p["A1"].font = Font(size=16, bold=True, color=AZUL)
p["A2"] = "Projeto de demonstração com dados fictícios. Tudo é calculado por fórmulas a partir da aba Lançamentos."
p["A2"].font = Font(italic=True, color="808080")

# Indicadores
ind = [("Total de entradas", '=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Entrada")'),
       ("Total de saídas", '=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Saída")'),
       ("Lucro do ano", "=B4-B5"),
       ("Margem", "=IF(B4=0,0,B6/B4)")]
for i, (nome, f) in enumerate(ind, start=4):
    p.cell(i, 1, nome).font = Font(bold=True)
    c = p.cell(i, 2, f)
    c.number_format = "0.0%" if nome == "Margem" else BRL
    c.font = Font(bold=True, size=12)
    for col in (1, 2):
        p.cell(i, col).border = borda
        p.cell(i, col).fill = PatternFill("solid", fgColor=CLARO)

# Resumo mensal
p["A9"] = "Resumo mensal"
p["A9"].font = Font(size=13, bold=True, color=AZUL)
cab_m = ["Mês", "Entradas", "Saídas", "Lucro", "Saldo acumulado"]
for j, t in enumerate(cab_m, start=1):
    c = p.cell(10, j, t)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL)
    c.alignment = Alignment(horizontal="center")
for m in range(12):
    r = 11 + m
    ini = f"DATE(2026,{m+1},1)"
    fim = f"EOMONTH(DATE(2026,{m+1},1),0)"
    p.cell(r, 1, MESES[m])
    p.cell(r, 2, f'=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Entrada",Lancamentos[Data],">="&{ini},Lancamentos[Data],"<="&{fim})')
    p.cell(r, 3, f'=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Saída",Lancamentos[Data],">="&{ini},Lancamentos[Data],"<="&{fim})')
    p.cell(r, 4, f"=B{r}-C{r}")
    p.cell(r, 5, f"=D{r}" if m == 0 else f"=E{r-1}+D{r}")
    for col in range(1, 6):
        p.cell(r, col).border = borda
        if col > 1:
            p.cell(r, col).number_format = BRL
p.conditional_formatting.add("D11:D22", CellIsRule(operator="lessThan", formula=["0"], fill=PatternFill("solid", fgColor=VERMELHO)))

# Gastos por categoria
p["G9"] = "Saídas por categoria"
p["G9"].font = Font(size=13, bold=True, color=AZUL)
for j, t in enumerate(["Categoria", "Total", "% das saídas"], start=7):
    c = p.cell(10, j, t)
    c.font = Font(bold=True, color="FFFFFF")
    c.fill = PatternFill("solid", fgColor=AZUL)
for k, nome in enumerate(CATEGORIAS["Saída"]):
    r = 11 + k
    p.cell(r, 7, nome).border = borda
    c = p.cell(r, 8, f'=SUMIFS(Lancamentos[Valor],Lancamentos[Tipo],"Saída",Lancamentos[Categoria],G{r})')
    c.number_format = BRL
    c.border = borda
    c = p.cell(r, 9, f"=IF($B$5=0,0,H{r}/$B$5)")
    c.number_format = "0.0%"
    c.border = borda
fim_cat = 10 + len(CATEGORIAS["Saída"])

for col, w in zip("ABCDEFGHI", [20, 16, 16, 16, 18, 3, 28, 16, 14]):
    p.column_dimensions[col].width = w

g1 = BarChart()
g1.title = "Entradas x Saídas por mês"
g1.y_axis.title = "R$"
g1.add_data(Reference(p, min_col=2, max_col=3, min_row=10, max_row=22), titles_from_data=True)
g1.set_categories(Reference(p, min_col=1, min_row=11, max_row=22))
g1.height, g1.width = 8, 18
p.add_chart(g1, "A25")

g2 = PieChart()
g2.title = "Para onde vai o dinheiro"
g2.add_data(Reference(p, min_col=8, min_row=10, max_row=fim_cat), titles_from_data=True)
g2.set_categories(Reference(p, min_col=7, min_row=11, max_row=fim_cat))
g2.height, g2.width = 8, 12
p.add_chart(g2, "G25")
p.page_setup.orientation = "landscape"
p.sheet_properties.pageSetUpPr.fitToPage = True
p.page_setup.fitToWidth = 1
p.page_setup.fitToHeight = 1
p.print_area = "A1:I42"

# ---- Como usar ----
h = wb.create_sheet("Como usar")
for i, linha in enumerate([
    "Como usar esta planilha",
    "1. Na aba Lançamentos, apague os dados de exemplo e lance cada entrada ou saída numa linha nova.",
    "2. Tipo, Categoria e Forma de pagamento têm listas prontas (clique na célula e escolha).",
    "3. Para criar categorias novas, adicione na aba Categorias.",
    "4. O Painel atualiza sozinho: totais, lucro, margem, resumo por mês e gráficos.",
    "5. Funciona no Excel e no Google Planilhas (Arquivo > Importar).",
], start=1):
    h.cell(i, 1, linha).font = Font(bold=(i == 1), size=14 if i == 1 else 11)
h.column_dimensions["A"].width = 100

wb.save("controle-financeiro-pme.xlsx")
print("ok", ultima - 1, "lançamentos")
