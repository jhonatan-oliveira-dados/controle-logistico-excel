from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo

OUT = Path.home() / "workspace/freelance/agentes/excel/controle-logistico-demo.xlsx"

NAVY = "12355B"
TEAL = "0E7C7B"
LIGHT = "EAF2F8"
LIGHT_TEAL = "E6F4F1"
GOLD = "F2B705"
RED = "C0392B"
GREEN = "1E8449"
GREY = "5D6D7E"
WHITE = "FFFFFF"

thin = Side(style="thin", color="D5DCE5")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
title_font = Font(name="Calibri", size=18, bold=True, color=WHITE)
subtitle_font = Font(name="Calibri", size=10, color=WHITE)
header_font = Font(name="Calibri", size=10, bold=True, color=WHITE)
body_font = Font(name="Calibri", size=10, color="1B2631")
small_font = Font(name="Calibri", size=9, color=GREY)
bold_font = Font(name="Calibri", size=10, bold=True, color="1B2631")
money = 'R$ #,##0.00'
number = '#,##0'
decimal = '#,##0.00'
percent = '0.0%'
date_fmt = 'dd/mm/yyyy'


def setup_sheet(ws, title, subtitle, widths, print_title_rows="1:4"):
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_margins.left = ws.page_margins.right = 0.35
    ws.page_margins.top = ws.page_margins.bottom = 0.45
    ws.print_title_rows = print_title_rows
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    last = get_column_letter(len(widths))
    ws.merge_cells(f"A1:{last}1")
    c = ws["A1"]
    c.value = title
    c.font = title_font
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{last}2")
    c = ws["A2"]
    c.value = subtitle
    c.font = subtitle_font
    c.fill = PatternFill("solid", fgColor=TEAL)
    c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[2].height = 22


def style_header(ws, row, cols):
    for col in range(1, cols + 1):
        c = ws.cell(row=row, column=col)
        c.font = header_font
        c.fill = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = border
    ws.row_dimensions[row].height = 34


def style_range(ws, min_row, max_row, cols, zebra=True):
    for r in range(min_row, max_row + 1):
        ws.row_dimensions[r].height = 19
        for col in range(1, cols + 1):
            c = ws.cell(row=r, column=col)
            c.font = body_font
            c.border = border
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if zebra and r % 2 == 0:
                c.fill = PatternFill("solid", fgColor="F7F9FB")


wb = Workbook()

# ---------------- Instruções ----------------
ws = wb.active
ws.title = "Instruções"
setup_sheet(
    ws,
    "CONTROLE LOGÍSTICO — PLANILHA DEMONSTRATIVA",
    "Estoque, fretes e indicadores • Dados fictícios para portfólio • Jhonatan Oliveira",
    [28, 105],
    print_title_rows="1:2",
)
ws.sheet_properties.tabColor = GOLD
instructions = [
    ("Objetivo", "Demonstrar uma planilha operacional para acompanhar estoque, custos de frete e indicadores logísticos em um único arquivo."),
    ("Dados", "Todos os produtos, transportadoras, valores e datas são fictícios. Substitua-os pelos dados reais da operação."),
    ("Dashboard", "Visão executiva com cartões de KPI e gráficos. Os valores são calculados automaticamente a partir das demais abas."),
    ("Estoque", "Informe SKU, produto, categoria, quantidades e custo. Valor em estoque, situação e sugestão de reposição são calculados por fórmula."),
    ("Fretes", "Registre cada embarque. Custo por kg, custo por km e cumprimento do prazo são calculados automaticamente."),
    ("Indicadores", "Consolida OTIF simplificado, custo de frete, itens críticos, valor imobilizado e resultados por categoria/transportadora."),
    ("Validações", "Categoria, unidade e status possuem listas suspensas. Quantidades, pesos, distâncias e valores aceitam apenas números não negativos."),
    ("Alertas", "Itens abaixo do estoque mínimo e entregas fora do prazo são destacados automaticamente."),
    ("Como adaptar", "Mantenha os cabeçalhos. Para incluir linhas, copie as fórmulas e validações da linha anterior e ajuste os intervalos das tabelas/gráficos se necessário."),
    ("Observação", "Esta é uma amostra de portfólio. Para uso real, recomenda-se definir responsáveis, rotina de atualização, backup e regras de acesso."),
]
ws["A4"] = "Tema"
ws["B4"] = "Orientação"
style_header(ws, 4, 2)
for i, (a, b) in enumerate(instructions, 5):
    ws.cell(row=i, column=1, value=a)
    ws.cell(row=i, column=2, value=b)
    ws.row_dimensions[i].height = 31
style_range(ws, 5, 14, 2)
for r in range(5, 15):
    ws.cell(row=r, column=1).font = bold_font
    ws.cell(row=r, column=1).alignment = Alignment(vertical="center", wrap_text=True)
    ws.cell(row=r, column=2).alignment = Alignment(vertical="center", wrap_text=True)
ws.merge_cells("A16:B16")
ws["A16"] = "Serviços demonstrados: Excel avançado • fórmulas • validações • formatação condicional • dashboards • indicadores logísticos"
ws["A16"].font = Font(name="Calibri", size=10, bold=True, color=NAVY)
ws["A16"].fill = PatternFill("solid", fgColor=LIGHT_TEAL)
ws["A16"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
ws.row_dimensions[16].height = 28
ws.freeze_panes = "A5"
ws.sheet_properties.pageSetUpPr.fitToPage = True

# ---------------- Estoque ----------------
est = wb.create_sheet("Estoque")
setup_sheet(
    est,
    "CONTROLE DE ESTOQUE",
    "Atualize as colunas A:G • Valor, situação e reposição sugerida são automáticos",
    [14, 34, 18, 10, 15, 15, 15, 15, 17, 15, 19],
)
est.sheet_properties.tabColor = TEAL
headers = ["SKU", "Produto", "Categoria", "Unidade", "Estoque atual", "Estoque mínimo", "Estoque máximo", "Custo unitário", "Valor em estoque", "Situação", "Reposição sugerida"]
for i, h in enumerate(headers, 1):
    est.cell(row=4, column=i, value=h)
style_header(est, 4, len(headers))

stock = [
    ("SKU-001", "Caixa de papelão 40×40×40", "Embalagens", "un", 1250, 800, 2500, 4.85),
    ("SKU-002", "Filme stretch 500 mm", "Embalagens", "rolo", 96, 120, 300, 42.90),
    ("SKU-003", "Palete de madeira PBR", "Movimentação", "un", 340, 250, 700, 58.00),
    ("SKU-004", "Etiqueta térmica 100×150", "Expedição", "rolo", 210, 150, 500, 31.75),
    ("SKU-005", "Fita adesiva transparente", "Embalagens", "un", 620, 700, 1800, 6.40),
    ("SKU-006", "Luva de proteção nitrílica", "EPI", "par", 480, 300, 900, 8.90),
    ("SKU-007", "Coletor de dados portátil", "Equipamentos", "un", 18, 12, 30, 1850.00),
    ("SKU-008", "Bateria para empilhadeira", "Equipamentos", "un", 7, 8, 16, 4200.00),
    ("SKU-009", "Cinta de amarração 5 m", "Movimentação", "un", 260, 180, 600, 24.50),
    ("SKU-010", "Saco plástico reforçado", "Embalagens", "pacote", 890, 600, 1600, 18.25),
    ("SKU-011", "Capacete de segurança", "EPI", "un", 145, 100, 300, 39.90),
    ("SKU-012", "Impressora térmica de etiquetas", "Equipamentos", "un", 9, 6, 15, 1290.00),
    ("SKU-013", "Cantoneira de papelão", "Embalagens", "un", 2100, 1500, 4000, 1.95),
    ("SKU-014", "Carrinho plataforma 300 kg", "Movimentação", "un", 14, 10, 24, 780.00),
    ("SKU-015", "Envelope de segurança", "Expedição", "un", 1750, 2000, 5000, 0.85),
]
for r, row in enumerate(stock, 5):
    for c, value in enumerate(row, 1):
        est.cell(row=r, column=c, value=value)
    est.cell(row=r, column=9, value=f"=E{r}*H{r}")
    est.cell(row=r, column=10, value=f'=IF(E{r}<F{r},"CRÍTICO",IF(E{r}>G{r},"EXCESSO","OK"))')
    est.cell(row=r, column=11, value=f"=MAX(G{r}-E{r},0)")
last_stock = 4 + len(stock)
style_range(est, 5, last_stock, len(headers))
for r in range(5, last_stock + 1):
    for c in (5, 6, 7, 11):
        est.cell(row=r, column=c).number_format = number
        est.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")
    for c in (8, 9):
        est.cell(row=r, column=c).number_format = money
        est.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")
    est.cell(row=r, column=10).alignment = Alignment(horizontal="center", vertical="center")
    est.cell(row=r, column=10).font = bold_font

# Totais
tr = last_stock + 2
est.cell(row=tr, column=2, value="TOTAL").font = bold_font
est.cell(row=tr, column=5, value=f"=SUM(E5:E{last_stock})")
est.cell(row=tr, column=9, value=f"=SUM(I5:I{last_stock})")
est.cell(row=tr, column=11, value=f"=SUM(K5:K{last_stock})")
for c in range(1, 12):
    cell = est.cell(row=tr, column=c)
    cell.fill = PatternFill("solid", fgColor=LIGHT)
    cell.border = border
    cell.font = bold_font
est.cell(row=tr, column=5).number_format = number
est.cell(row=tr, column=9).number_format = money
est.cell(row=tr, column=11).number_format = number

# Validações e alertas
for formula, rng, title, prompt in [
    ('"Embalagens,Movimentação,Expedição,EPI,Equipamentos,Outros"', f"C5:C{last_stock+20}", "Categoria", "Selecione a categoria do item."),
    ('"un,rolo,pacote,par,kg,caixa"', f"D5:D{last_stock+20}", "Unidade", "Selecione a unidade de medida."),
]:
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    dv.error = "Selecione um valor da lista."
    dv.errorTitle = "Valor inválido"
    dv.prompt = prompt
    dv.promptTitle = title
    dv.showErrorMessage = True
    est.add_data_validation(dv)
    dv.add(rng)

dv_num = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
dv_num.error = "Informe um número maior ou igual a zero."
dv_num.errorTitle = "Número inválido"
dv_num.showErrorMessage = True
est.add_data_validation(dv_num)
dv_num.add(f"E5:H{last_stock+20}")

est.conditional_formatting.add(f"J5:J{last_stock}", FormulaRule(formula=['$J5="CRÍTICO"'], fill=PatternFill("solid", fgColor="FADBD8"), font=Font(color=RED, bold=True)))
est.conditional_formatting.add(f"J5:J{last_stock}", FormulaRule(formula=['$J5="OK"'], fill=PatternFill("solid", fgColor="D5F5E3"), font=Font(color=GREEN, bold=True)))
est.conditional_formatting.add(f"E5:E{last_stock}", FormulaRule(formula=["$E5<$F5"], fill=PatternFill("solid", fgColor="FADBD8"), font=Font(color=RED, bold=True)))
est.auto_filter.ref = f"A4:K{last_stock}"
est.freeze_panes = "A5"

# ---------------- Fretes ----------------
fre = wb.create_sheet("Fretes")
setup_sheet(
    fre,
    "CONTROLE DE FRETES E ENTREGAS",
    "Registre cada embarque • Custos unitários e cumprimento de prazo são automáticos",
    [13, 24, 20, 20, 13, 12, 13, 15, 14, 14, 15, 13, 13],
)
fre.sheet_properties.tabColor = NAVY
headers = ["Data", "Transportadora", "Origem", "Destino", "NF / Pedido", "Peso (kg)", "Distância (km)", "Valor do frete", "Prazo prometido (dias)", "Prazo realizado (dias)", "Status", "Custo/kg", "Custo/km"]
for i, h in enumerate(headers, 1):
    fre.cell(row=4, column=i, value=h)
style_header(fre, 4, len(headers))

freights = [
    (date(2026,12,1), "TransABC Logística", "São Bernardo do Campo", "Santo André", "NF-1001", 850, 18, 420.00, 1, 1, "Entregue"),
    (date(2026,12,1), "Rota Sul Transportes", "São Bernardo do Campo", "Diadema", "NF-1002", 620, 14, 350.00, 1, 2, "Entregue"),
    (date(2026,12,2), "TransABC Logística", "São Bernardo do Campo", "Mauá", "NF-1003", 1240, 25, 610.00, 2, 2, "Entregue"),
    (date(2026,12,3), "Expresso Paulista", "São Caetano do Sul", "Santo Amaro", "NF-1004", 480, 22, 390.00, 1, 1, "Entregue"),
    (date(2026,12,4), "Rota Sul Transportes", "Diadema", "Interlagos", "NF-1005", 930, 19, 475.00, 2, 3, "Entregue"),
    (date(2026,12,5), "TransABC Logística", "São Bernardo do Campo", "Ribeirão Pires", "NF-1006", 760, 31, 520.00, 2, 2, "Entregue"),
    (date(2026,12,7), "Expresso Paulista", "Santo André", "Jabaquara", "NF-1007", 540, 24, 430.00, 1, 1, "Entregue"),
    (date(2026,12,8), "LogPrime", "São Bernardo do Campo", "São Caetano do Sul", "NF-1008", 1510, 16, 690.00, 1, 1, "Entregue"),
    (date(2026,12,9), "Rota Sul Transportes", "Mauá", "Santo André", "NF-1009", 690, 17, 385.00, 2, 2, "Entregue"),
    (date(2026,12,10), "LogPrime", "Diadema", "Campo Limpo", "NF-1010", 880, 29, 560.00, 2, 4, "Entregue"),
    (date(2026,12,11), "TransABC Logística", "São Bernardo do Campo", "Moema", "NF-1011", 430, 27, 455.00, 1, 1, "Entregue"),
    (date(2026,12,14), "Expresso Paulista", "São Caetano do Sul", "Diadema", "NF-1012", 720, 13, 340.00, 1, 1, "Entregue"),
    (date(2026,12,15), "LogPrime", "São Bernardo do Campo", "Mauá", "NF-1013", 1320, 25, 640.00, 2, None, "Em trânsito"),
    (date(2026,12,16), "Rota Sul Transportes", "Santo André", "São Bernardo do Campo", "NF-1014", 590, 18, 370.00, 1, None, "Em trânsito"),
    (date(2026,12,17), "TransABC Logística", "Diadema", "Santo Amaro", "NF-1015", 1010, 21, 505.00, 2, None, "Programado"),
]
for r, row in enumerate(freights, 5):
    for c, value in enumerate(row, 1):
        fre.cell(row=r, column=c, value=value)
    fre.cell(row=r, column=12, value=f'=IF(F{r}=0,"",H{r}/F{r})')
    fre.cell(row=r, column=13, value=f'=IF(G{r}=0,"",H{r}/G{r})')
last_freight = 4 + len(freights)
style_range(fre, 5, last_freight, len(headers))
for r in range(5, last_freight + 1):
    fre.cell(row=r, column=1).number_format = date_fmt
    fre.cell(row=r, column=1).alignment = Alignment(horizontal="center", vertical="center")
    for c in (6, 7, 9, 10):
        fre.cell(row=r, column=c).number_format = number
        fre.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")
    for c in (8, 12, 13):
        fre.cell(row=r, column=c).number_format = money
        fre.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")
    fre.cell(row=r, column=11).alignment = Alignment(horizontal="center", vertical="center")

tr = last_freight + 2
fre.cell(row=tr, column=2, value="TOTAL / MÉDIA").font = bold_font
fre.cell(row=tr, column=6, value=f"=SUM(F5:F{last_freight})")
fre.cell(row=tr, column=8, value=f"=SUM(H5:H{last_freight})")
fre.cell(row=tr, column=12, value=f"=IF(F{tr}=0,\"\",H{tr}/F{tr})")
fre.cell(row=tr, column=13, value=f"=AVERAGE(M5:M{last_freight})")
for c in range(1, 14):
    cell = fre.cell(row=tr, column=c)
    cell.fill = PatternFill("solid", fgColor=LIGHT)
    cell.border = border
    cell.font = bold_font
fre.cell(row=tr, column=6).number_format = number
for c in (8, 12, 13):
    fre.cell(row=tr, column=c).number_format = money

dv_status = DataValidation(type="list", formula1='"Programado,Em trânsito,Entregue,Cancelado"', allow_blank=True, showDropDown=False)
dv_status.error = "Selecione um status válido."
dv_status.errorTitle = "Status inválido"
dv_status.showErrorMessage = True
fre.add_data_validation(dv_status)
dv_status.add(f"K5:K{last_freight+20}")

dv_num2 = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
dv_num2.error = "Informe um número maior ou igual a zero."
dv_num2.errorTitle = "Número inválido"
dv_num2.showErrorMessage = True
fre.add_data_validation(dv_num2)
dv_num2.add(f"F5:J{last_freight+20}")

fre.conditional_formatting.add(
    f"J5:J{last_freight}",
    FormulaRule(formula=[f'AND($K5="Entregue",$J5>$I5)'], fill=PatternFill("solid", fgColor="FADBD8"), font=Font(color=RED, bold=True)),
)
fre.conditional_formatting.add(
    f"K5:K{last_freight}",
    FormulaRule(formula=['$K5="Entregue"'], fill=PatternFill("solid", fgColor="D5F5E3"), font=Font(color=GREEN, bold=True)),
)
fre.auto_filter.ref = f"A4:M{last_freight}"
fre.freeze_panes = "A5"

# ---------------- Indicadores ----------------
ind = wb.create_sheet("Indicadores")
setup_sheet(
    ind,
    "INDICADORES LOGÍSTICOS",
    "KPIs calculados automaticamente a partir das abas Estoque e Fretes",
    [42, 20, 18, 52],
)
ind.sheet_properties.tabColor = GOLD
ind.merge_cells("A4:D4")
ind["A4"] = "RESUMO OPERACIONAL"
ind["A4"].font = header_font
ind["A4"].fill = PatternFill("solid", fgColor=NAVY)
ind["A4"].alignment = Alignment(horizontal="center", vertical="center")
ind.row_dimensions[4].height = 26

kpis = [
    ("SKUs cadastrados", f"=COUNTA(Estoque!A5:A{last_stock})", number, "Quantidade de itens controlados"),
    ("Itens em situação crítica", f'=COUNTIF(Estoque!J5:J{last_stock},"CRÍTICO")', number, "Estoque atual abaixo do mínimo"),
    ("% de SKUs críticos", f'=IF(B5=0,0,B6/B5)', percent, "Itens críticos ÷ total de SKUs"),
    ("Valor total em estoque", f"=SUM(Estoque!I5:I{last_stock})", money, "Capital imobilizado nos itens cadastrados"),
    ("Unidades em estoque", f"=SUM(Estoque!E5:E{last_stock})", number, "Soma das quantidades, respeitando unidades distintas"),
    ("Embarques registrados", f"=COUNTA(Fretes!E5:E{last_freight})", number, "Total de NF/pedidos na amostra"),
    ("Entregas concluídas", f'=COUNTIF(Fretes!K5:K{last_freight},"Entregue")', number, "Status igual a Entregue"),
    ("Entregas no prazo", f'=SUMPRODUCT((Fretes!K5:K{last_freight}="Entregue")*(Fretes!J5:J{last_freight}<=Fretes!I5:I{last_freight}))', number, "Prazo realizado menor ou igual ao prometido"),
    ("OTIF simplificado (prazo)", f'=IF(B11=0,0,B12/B11)', percent, "Entregas no prazo ÷ entregas concluídas"),
    ("Custo total de fretes", f"=SUM(Fretes!H5:H{last_freight})", money, "Soma dos embarques registrados"),
    ("Custo médio por embarque", f"=IF(B10=0,0,B14/B10)", money, "Custo total ÷ embarques"),
    ("Peso total transportado (kg)", f"=SUM(Fretes!F5:F{last_freight})", number, "Soma dos pesos registrados"),
    ("Custo médio por kg", f"=IF(B16=0,0,B14/B16)", money, "Custo total ÷ peso total"),
    ("Custo médio por km", f"=AVERAGE(Fretes!M5:M{last_freight})", money, "Média do custo/km por embarque"),
]
# Linhas 5..18; fórmulas internas acima foram desenhadas para essas posições.
for i, (label, formula, fmt, note) in enumerate(kpis, 5):
    ind.cell(row=i, column=1, value=label)
    ind.cell(row=i, column=2, value=formula)
    ind.cell(row=i, column=3, value="Meta/ref.")
    ind.cell(row=i, column=4, value=note)
style_range(ind, 5, 18, 4)
for i, (_, _, fmt, _) in enumerate(kpis, 5):
    ind.cell(row=i, column=1).font = bold_font
    ind.cell(row=i, column=2).number_format = fmt
    ind.cell(row=i, column=2).alignment = Alignment(horizontal="right", vertical="center")
    ind.cell(row=i, column=2).font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    ind.cell(row=i, column=3).alignment = Alignment(horizontal="center", vertical="center")
    ind.cell(row=i, column=3).font = small_font
metas = {7: "≤ 10%", 13: "≥ 95%"}
for row, meta in metas.items():
    ind.cell(row=row, column=3, value=meta)
    ind.cell(row=row, column=3).font = bold_font

ind.conditional_formatting.add("B7", CellIsRule(operator="greaterThan", formula=["0.10"], fill=PatternFill("solid", fgColor="FADBD8"), font=Font(color=RED, bold=True)))
ind.conditional_formatting.add("B13", CellIsRule(operator="lessThan", formula=["0.95"], fill=PatternFill("solid", fgColor="FCF3CF"), font=Font(color="7D6608", bold=True)))

# Tabelas de apoio para gráficos
ind.merge_cells("A20:D20")
ind["A20"] = "VALOR EM ESTOQUE POR CATEGORIA"
ind["A20"].font = header_font
ind["A20"].fill = PatternFill("solid", fgColor=TEAL)
ind["A20"].alignment = Alignment(horizontal="center", vertical="center")
ind.row_dimensions[20].height = 24
ind.cell(row=21, column=1, value="Categoria")
ind.cell(row=21, column=2, value="Valor em estoque")
ind.cell(row=21, column=3, value="SKUs")
ind.cell(row=21, column=4, value="Itens críticos")
style_header(ind, 21, 4)
categories = ["Embalagens", "Movimentação", "Expedição", "EPI", "Equipamentos"]
for i, cat in enumerate(categories, 22):
    ind.cell(row=i, column=1, value=cat)
    ind.cell(row=i, column=2, value=f'=SUMIF(Estoque!$C$5:$C${last_stock},A{i},Estoque!$I$5:$I${last_stock})')
    ind.cell(row=i, column=3, value=f'=COUNTIF(Estoque!$C$5:$C${last_stock},A{i})')
    ind.cell(row=i, column=4, value=f'=COUNTIFS(Estoque!$C$5:$C${last_stock},A{i},Estoque!$J$5:$J${last_stock},"CRÍTICO")')
style_range(ind, 22, 26, 4)
for r in range(22, 27):
    ind.cell(row=r, column=2).number_format = money
    for c in (2, 3, 4):
        ind.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")

ind.merge_cells("A28:D28")
ind["A28"] = "FRETES POR TRANSPORTADORA"
ind["A28"].font = header_font
ind["A28"].fill = PatternFill("solid", fgColor=TEAL)
ind["A28"].alignment = Alignment(horizontal="center", vertical="center")
ind.row_dimensions[28].height = 24
for c, h in enumerate(["Transportadora", "Custo total", "Embarques", "Custo médio"], 1):
    ind.cell(row=29, column=c, value=h)
style_header(ind, 29, 4)
carriers = ["TransABC Logística", "Rota Sul Transportes", "Expresso Paulista", "LogPrime"]
for i, carrier in enumerate(carriers, 30):
    ind.cell(row=i, column=1, value=carrier)
    ind.cell(row=i, column=2, value=f'=SUMIF(Fretes!$B$5:$B${last_freight},A{i},Fretes!$H$5:$H${last_freight})')
    ind.cell(row=i, column=3, value=f'=COUNTIF(Fretes!$B$5:$B${last_freight},A{i})')
    ind.cell(row=i, column=4, value=f'=IF(C{i}=0,0,B{i}/C{i})')
style_range(ind, 30, 33, 4)
for r in range(30, 34):
    for c in (2, 4):
        ind.cell(row=r, column=c).number_format = money
        ind.cell(row=r, column=c).alignment = Alignment(horizontal="right", vertical="center")
    ind.cell(row=r, column=3).alignment = Alignment(horizontal="right", vertical="center")
ind.freeze_panes = "A5"

# ---------------- Dashboard ----------------
dash = wb.create_sheet("Dashboard", 1)
setup_sheet(
    dash,
    "DASHBOARD LOGÍSTICO",
    "Visão executiva automática • Estoque, fretes e nível de serviço • Dados fictícios",
    [22, 22, 22, 22, 22, 22],
    print_title_rows="1:2",
)
dash.sheet_properties.tabColor = RED
cards = [
    ("VALOR EM ESTOQUE", "=Indicadores!B8", money, NAVY),
    ("SKUs CRÍTICOS", "=Indicadores!B6", number, RED),
    ("OTIF (PRAZO)", "=Indicadores!B13", percent, TEAL),
    ("CUSTO DE FRETES", "=Indicadores!B14", money, NAVY),
    ("CUSTO MÉDIO / KG", "=Indicadores!B17", money, TEAL),
    ("ENTREGAS CONCLUÍDAS", "=Indicadores!B11", number, NAVY),
]
for idx, (label, formula, fmt, color) in enumerate(cards):
    col = idx + 1
    letter = get_column_letter(col)
    dash.cell(row=4, column=col, value=label)
    dash.cell(row=5, column=col, value=formula)
    dash.cell(row=4, column=col).font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    dash.cell(row=4, column=col).fill = PatternFill("solid", fgColor=color)
    dash.cell(row=4, column=col).alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    dash.cell(row=5, column=col).font = Font(name="Calibri", size=16, bold=True, color=color)
    dash.cell(row=5, column=col).fill = PatternFill("solid", fgColor=LIGHT)
    dash.cell(row=5, column=col).alignment = Alignment(horizontal="center", vertical="center")
    dash.cell(row=5, column=col).number_format = fmt
    for r in (4, 5):
        dash.cell(row=r, column=col).border = border
dash.row_dimensions[4].height = 30
dash.row_dimensions[5].height = 34

dash.merge_cells("A7:F7")
dash["A7"] = "Leitura rápida: acompanhe itens críticos para evitar ruptura, OTIF para nível de serviço e custo/kg para negociar fretes."
dash["A7"].font = Font(name="Calibri", size=10, italic=True, color=GREY)
dash["A7"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
dash.row_dimensions[7].height = 28

chart1 = BarChart()
chart1.type = "col"
chart1.style = 10
chart1.title = "Valor em estoque por categoria"
chart1.y_axis.title = "R$"
chart1.x_axis.title = "Categoria"
chart1.height = 6.8
chart1.width = 24
data = Reference(ind, min_col=2, min_row=21, max_row=26)
cats = Reference(ind, min_col=1, min_row=22, max_row=26)
chart1.add_data(data, titles_from_data=True)
chart1.set_categories(cats)
chart1.legend = None
chart1.dataLabels = None
dash.add_chart(chart1, "A9")

chart2 = BarChart()
chart2.type = "bar"
chart2.style = 10
chart2.title = "Custo de fretes por transportadora"
chart2.x_axis.title = "R$"
chart2.height = 6.8
chart2.width = 24
data2 = Reference(ind, min_col=2, min_row=29, max_row=33)
cats2 = Reference(ind, min_col=1, min_row=30, max_row=33)
chart2.add_data(data2, titles_from_data=True)
chart2.set_categories(cats2)
chart2.legend = None
dash.add_chart(chart2, "A24")

dash.merge_cells("A41:F41")
dash["A41"] = "Amostra criada para demonstração de portfólio. Os gráficos e cartões recalculam quando Estoque e Fretes são atualizados."
dash["A41"].font = small_font
dash["A41"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
dash.sheet_properties.pageSetUpPr.fitToPage = True
dash.page_setup.orientation = "landscape"
dash.print_area = "A1:F41"

# Ordem e metadados
wb.active = wb["Dashboard"]
wb.properties.creator = "Jhonatan Oliveira"
wb.properties.title = "Controle Logístico — Estoque, Fretes e Indicadores (demonstração)"
wb.properties.subject = "Planilha demonstrativa com dados fictícios"
wb.properties.keywords = "Excel, logística, estoque, fretes, indicadores, OTIF, dashboard"
wb.properties.category = "Portfólio"

OUT.parent.mkdir(parents=True, exist_ok=True)
wb.save(OUT)
print(OUT)
