from datetime import date
from pathlib import Path
from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.properties import CalcProperties

ROOT = Path(__file__).parent
OUT = ROOT / "Freelancer_Income_Invoice_Tracker_Rendix.xlsx"

# Palette
NAVY = "101820"
INK = "31404A"
CORAL = "E9775A"
CORAL_DARK = "C85D45"
MINT = "C9EAD9"
MINT_DARK = "2B7358"
YELLOW = "F5CE72"
PAPER = "F7F3EB"
PAPER_DEEP = "EEE8DD"
WHITE = "FFFDF9"
LINE = "D9E0DC"
BLUE_INPUT = "1F5EA8"
GREEN_LINK = "3D7A5C"
RED = "FBE1DA"

thin_gray = Side(style="thin", color=LINE)
medium_navy = Side(style="medium", color=NAVY)

wb = Workbook()
ws = wb.active
ws.title = "Invoice Log"
monthly = wb.create_sheet("Monthly Income")
tax = wb.create_sheet("Tax Set-Aside")
dash = wb.create_sheet("Dashboard")
inst = wb.create_sheet("Instructions")
wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)

for sheet in [ws, monthly, tax, dash, inst]:
    sheet.sheet_view.showGridLines = False
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.sheet_properties.tabColor = NAVY

monthly.sheet_properties.tabColor = MINT_DARK
tax.sheet_properties.tabColor = YELLOW
dash.sheet_properties.tabColor = CORAL
inst.sheet_properties.tabColor = "809AB7"

# Helpers
def fill(color):
    return PatternFill("solid", fgColor=color)

def set_title(sheet, title, subtitle, end_col):
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    cell = sheet.cell(1, 1, title)
    cell.font = Font(name="Aptos Display", size=23, bold=True, color=WHITE)
    cell.fill = fill(NAVY)
    cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 38
    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    sub = sheet.cell(2, 1, subtitle)
    sub.font = Font(name="Aptos", size=10, italic=True, color=INK)
    sub.fill = fill(PAPER_DEEP)
    sub.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[2].height = 27

def header_row(sheet, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        c = sheet.cell(row, col)
        c.fill = fill(NAVY)
        c.font = Font(name="Aptos", size=10, bold=True, color=WHITE)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(top=medium_navy, bottom=medium_navy)
    sheet.row_dimensions[row].height = 28

def apply_grid(sheet, min_row, max_row, min_col, max_col):
    for row in sheet.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for c in row:
            c.border = Border(bottom=thin_gray)
            c.alignment = Alignment(vertical="center")
            if c.row % 2 == 0 and c.fill.fgColor.rgb in ("00000000", "000000", None):
                c.fill = fill("FBFAF7")

def unlock(cell):
    cell.protection = Protection(locked=False)
    cell.font = cell.font.copy(color=BLUE_INPUT)

currency_fmt = '#,##0.00 [$€-pt-PT];[Red]-#,##0.00 [$€-pt-PT];-'
short_currency_fmt = '#,##0.00 [$€-pt-PT];[Red]-#,##0.00 [$€-pt-PT];-'
percent_fmt = '0.0%'
date_fmt = 'dd mmm yyyy'

# Invoice Log
set_title(ws, "Invoice Log", "Registe uma linha por fatura. Os campos em azul são editáveis; o estado tem lista e cores automáticas.", 6)
headers = ["Invoice number / Nº", "Client / Cliente", "Issue date / Emissão", "Due date / Vencimento", "Amount / Valor", "Status / Estado"]
for i, value in enumerate(headers, 1):
    ws.cell(5, i, value)
header_row(ws, 5, 1, 6)

sample = [
    ["INV-024", "Atelier Norte", date(2026, 5, 2), date(2026, 5, 15), 1250.00, "Paid"],
    ["INV-025", "Lumen Studio", date(2026, 5, 10), date(2026, 5, 28), 680.00, "Pending"],
    ["INV-026", "Rita & Co.", date(2026, 4, 25), date(2026, 5, 2), 420.00, "Overdue"],
    ["INV-027", "Atelier Norte", date(2026, 4, 14), date(2026, 4, 30), 840.00, "Paid"],
    ["INV-028", "Lumen Studio", date(2026, 3, 6), date(2026, 3, 20), 1100.00, "Paid"],
    ["INV-029", "Rita & Co.", date(2026, 2, 18), date(2026, 3, 4), 360.00, "Pending"],
    ["INV-030", "Atelier Norte", date(2026, 1, 12), date(2026, 1, 26), 1620.00, "Paid"],
    ["INV-031", "Lumen Studio", date(2026, 1, 22), date(2026, 2, 5), 420.00, "Paid"],
]
for r in range(6, 206):
    values = sample[r - 6] if r - 6 < len(sample) else [None] * 6
    for c, value in enumerate(values, 1):
        cell = ws.cell(r, c, value)
        cell.font = Font(name="Aptos", size=10, color=BLUE_INPUT)
        if c in (3, 4) and value:
            cell.number_format = date_fmt
        if c == 5 and value:
            cell.number_format = currency_fmt
        if c == 6 and value:
            cell.alignment = Alignment(horizontal="center")
        unlock(cell)
    ws.row_dimensions[r].height = 20
apply_grid(ws, 6, 205, 1, 6)
for col, width in {"A": 19, "B": 24, "C": 16, "D": 18, "E": 16, "F": 17}.items():
    ws.column_dimensions[col].width = width
ws.freeze_panes = "A6"
ws.auto_filter.ref = "A5:F205"

status_validation = DataValidation(type="list", formula1='"Paid,Pending,Overdue"', allow_blank=True)
status_validation.errorTitle = "Estado inválido"
status_validation.error = "Escolha Paid, Pending ou Overdue. / Choose a valid status."
status_validation.promptTitle = "Estado da fatura / Invoice status"
status_validation.prompt = "Escolha o estado atual da fatura."
ws.add_data_validation(status_validation)
status_validation.add("F6:F205")
ws.conditional_formatting.add("F6:F205", FormulaRule(formula=['F6="Paid"'], fill=fill(MINT), font=Font(color=MINT_DARK, bold=True)))
ws.conditional_formatting.add("F6:F205", FormulaRule(formula=['F6="Pending"'], fill=fill("FFF0C7"), font=Font(color="8B641B", bold=True)))
ws.conditional_formatting.add("F6:F205", FormulaRule(formula=['F6="Overdue"'], fill=fill(RED), font=Font(color=CORAL_DARK, bold=True)))

invoice_table = Table(displayName="InvoiceLogTable", ref="A5:F205")
invoice_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=False, showColumnStripes=False)
ws.add_table(invoice_table)
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.protection.sheet = True
ws.protection.password = "rendix"
ws.protection.selectLockedCells = False
ws.protection.selectUnlockedCells = True

# Monthly Income
set_title(monthly, "Monthly Income", "Totais automáticos de pagamentos com estado Paid, agrupados por mês de emissão e por cliente.", 6)
monthly_headers = ["Month / Mês", "Atelier Norte", "Lumen Studio", "Rita & Co.", "Other / Outro", "Total received / Total recebido"]
for i, value in enumerate(monthly_headers, 1):
    monthly.cell(5, i, value)
header_row(monthly, 5, 1, 6)
for r in range(6, 18):
    month = date(2026, r - 5, 1)
    c = monthly.cell(r, 1, month)
    c.number_format = "mmm yyyy"
    c.font = Font(name="Aptos", size=10, bold=True, color=INK)
    unlock(c)
    for col in range(2, 6):
        header_ref = f"{chr(64+col)}$5"
        monthly.cell(r, col, f'=SUMIFS(\'Invoice Log\'!$E$6:$E$205,\'Invoice Log\'!$C$6:$C$205,">="&$A{r},\'Invoice Log\'!$C$6:$C$205,"<"&EDATE($A{r},1),\'Invoice Log\'!$B$6:$B$205,{header_ref},\'Invoice Log\'!$F$6:$F$205,"Paid")')
        monthly.cell(r, col).number_format = currency_fmt
        monthly.cell(r, col).font = Font(name="Aptos", size=10, color=GREEN_LINK)
    monthly.cell(r, 6, f"=SUM(B{r}:E{r})")
    monthly.cell(r, 6).number_format = currency_fmt
    monthly.cell(r, 6).font = Font(name="Aptos", size=10, bold=True, color=INK)
for col, width in {"A": 18, "B": 18, "C": 18, "D": 18, "E": 18, "F": 22}.items():
    monthly.column_dimensions[col].width = width
for col in range(2, 6):
    unlock(monthly.cell(5, col))
monthly["A20"] = "Total / Total"
monthly["A20"].font = Font(name="Aptos", size=11, bold=True, color=WHITE)
monthly["A20"].fill = fill(NAVY)
monthly["F20"] = "=SUM(F6:F17)"
monthly["F20"].number_format = currency_fmt
monthly["F20"].font = Font(name="Aptos", size=11, bold=True, color=WHITE)
monthly["F20"].fill = fill(NAVY)
for c in range(2, 6):
    monthly.cell(20, c).fill = fill(NAVY)
apply_grid(monthly, 6, 17, 1, 6)
monthly.freeze_panes = "B6"
monthly.page_setup.orientation = "landscape"
monthly.page_setup.fitToWidth = 1
monthly.page_setup.fitToHeight = 1
monthly.protection.sheet = True
monthly.protection.password = "rendix"
monthly.protection.selectLockedCells = False
monthly.protection.selectUnlockedCells = True

# Tax Set-Aside
set_title(tax, "Tax Set-Aside", "Defina a sua percentagem de reserva e veja uma referência para pagamentos já recebidos. Não substitui aconselhamento fiscal.", 5)
tax["A4"] = "Adjustable reserve rate / Percentagem ajustável"
tax["A4"].font = Font(name="Aptos", size=10, bold=True, color=INK)
tax["B4"] = 0.25
tax["B4"].number_format = percent_fmt
tax["B4"].fill = fill("FFF0C7")
tax["B4"].font = Font(name="Aptos", size=12, bold=True, color=BLUE_INPUT)
unlock(tax["B4"])
tax["D4"] = "Total to set aside / Total a reservar"
tax["D4"].font = Font(name="Aptos", size=10, bold=True, color=INK)
tax["E4"] = "=SUM(E8:E207)"
tax["E4"].number_format = currency_fmt
tax["E4"].font = Font(name="Aptos", size=12, bold=True, color=CORAL_DARK)
headers_tax = ["Invoice / Fatura", "Client / Cliente", "Paid amount / Recebido", "Status / Estado", "Suggested reserve / A reservar"]
for i, value in enumerate(headers_tax, 1):
    tax.cell(7, i, value)
header_row(tax, 7, 1, 5)
for r in range(8, 208):
    source_r = r - 2
    tax.cell(r, 1, f"='Invoice Log'!A{source_r}")
    tax.cell(r, 2, f"='Invoice Log'!B{source_r}")
    tax.cell(r, 3, f"='Invoice Log'!E{source_r}")
    tax.cell(r, 4, f"='Invoice Log'!F{source_r}")
    tax.cell(r, 5, f'=IF(D{r}="Paid",C{r}*$B$4,0)')
    for c in range(1, 6):
        tax.cell(r, c).font = Font(name="Aptos", size=10, color=GREEN_LINK if c < 5 else INK)
    tax.cell(r, 3).number_format = currency_fmt
    tax.cell(r, 5).number_format = currency_fmt
apply_grid(tax, 8, 207, 1, 5)
for col, width in {"A": 20, "B": 25, "C": 19, "D": 16, "E": 24}.items():
    tax.column_dimensions[col].width = width
tax.freeze_panes = "A8"
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Paid"'], fill=fill(MINT), font=Font(color=MINT_DARK, bold=True)))
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Pending"'], fill=fill("FFF0C7"), font=Font(color="8B641B", bold=True)))
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Overdue"'], fill=fill(RED), font=Font(color=CORAL_DARK, bold=True)))
tax.page_setup.orientation = "landscape"
tax.page_setup.fitToWidth = 1
tax.page_setup.fitToHeight = 0
tax.protection.sheet = True
tax.protection.password = "rendix"
tax.protection.selectLockedCells = False
tax.protection.selectUnlockedCells = True

# Dashboard
set_title(dash, "Dashboard", "Uma leitura rápida do que entrou, do que falta cobrar e da reserva sugerida.", 12)
# KPI cards
kpis = [
    ("A4", "A5", "Earned / Recebido", '=SUMIF(\'Invoice Log\'!$F$6:$F$205,"Paid",\'Invoice Log\'!$E$6:$E$205)', MINT, MINT_DARK),
    ("D4", "D5", "Pending / Pendente", '=SUMIF(\'Invoice Log\'!$F$6:$F$205,"Pending",\'Invoice Log\'!$E$6:$E$205)', "FFF0C7", "8B641B"),
    ("G4", "G5", "Overdue / Em atraso", '=SUMIF(\'Invoice Log\'!$F$6:$F$205,"Overdue",\'Invoice Log\'!$E$6:$E$205)', RED, CORAL_DARK),
]
for label_cell, value_cell, label, formula, bg, fg in kpis:
    col = dash[label_cell].column
    dash.merge_cells(start_row=4, start_column=col, end_row=4, end_column=col+1)
    dash.merge_cells(start_row=5, start_column=col, end_row=6, end_column=col+1)
    dash[label_cell] = label
    dash[label_cell].fill = fill(bg)
    dash[label_cell].font = Font(name="Aptos", size=10, bold=True, color=fg)
    dash[label_cell].alignment = Alignment(horizontal="left", vertical="center")
    dash[value_cell] = formula
    dash[value_cell].fill = fill(bg)
    dash[value_cell].font = Font(name="Aptos Display", size=22, bold=True, color=NAVY)
    dash[value_cell].number_format = currency_fmt
    dash[value_cell].alignment = Alignment(horizontal="left", vertical="center")
    for r in range(4, 7):
        for c in range(col, col + 2):
            dash.cell(r, c).border = Border(left=thin_gray if c == col else Side(style=None), right=thin_gray if c == col+1 else Side(style=None), top=thin_gray if r == 4 else Side(style=None), bottom=thin_gray if r == 6 else Side(style=None))

# Status source for second chart
status_start = 27
dash["A27"] = "Status"
dash["B27"] = "Amount"
for cell in (dash["A27"], dash["B27"]):
    cell.font = Font(name="Aptos", size=9, bold=True, color=WHITE)
    cell.fill = fill(NAVY)
for r, label in enumerate(["Paid", "Pending", "Overdue"], 28):
    dash.cell(r, 1, label)
    dash.cell(r, 2, f'=SUMIF(\'Invoice Log\'!$F$6:$F$205,A{r},\'Invoice Log\'!$E$6:$E$205)')
    dash.cell(r, 2).number_format = currency_fmt
    dash.cell(r, 1).font = Font(name="Aptos", size=9, color=INK)
    dash.cell(r, 2).font = Font(name="Aptos", size=9, color=INK)
for col, width in {"A": 16, "B": 16, "C": 4, "D": 16, "E": 16, "F": 4, "G": 16, "H": 16, "I": 4, "J": 16, "K": 16, "L": 4}.items():
    dash.column_dimensions[col].width = width
for r in range(8, 25):
    dash.row_dimensions[r].height = 22
# Chart 1: monthly totals
chart1 = BarChart()
chart1.type = "col"
chart1.style = 10
chart1.title = "Received by month / Recebido por mês"
chart1.y_axis.title = "EUR"
chart1.x_axis.title = "Month / Mês"
chart1.height = 8
chart1.width = 14
chart1.add_data(Reference(monthly, min_col=6, min_row=5, max_row=17), titles_from_data=True)
chart1.set_categories(Reference(monthly, min_col=1, min_row=6, max_row=17))
chart1.legend = None
chart1.series[0].graphicalProperties.solidFill = CORAL
chart1.series[0].graphicalProperties.line.solidFill = CORAL
chart1.varyColors = False
dash.add_chart(chart1, "A9")
# Chart 2: status breakdown
chart2 = BarChart()
chart2.type = "bar"
chart2.style = 11
chart2.title = "By status / Por estado"
chart2.y_axis.title = "Status"
chart2.x_axis.title = "EUR"
chart2.height = 8
chart2.width = 14
chart2.add_data(Reference(dash, min_col=2, min_row=27, max_row=30), titles_from_data=True)
chart2.set_categories(Reference(dash, min_col=1, min_row=28, max_row=30))
chart2.legend = None
chart2.series[0].graphicalProperties.solidFill = MINT_DARK
chart2.series[0].graphicalProperties.line.solidFill = MINT_DARK
chart2.varyColors = True
dash.add_chart(chart2, "G9")
# Visible tip card
dash.merge_cells("A25:L25")
dash["A25"] = "Tip: atualize o Invoice Log; o Dashboard e o Tax Set-Aside recalculam automaticamente."
dash["A25"].font = Font(name="Aptos", size=10, italic=True, color=INK)
dash["A25"].fill = fill(PAPER_DEEP)
dash["A25"].alignment = Alignment(horizontal="left", vertical="center")
dash.row_dimensions[25].height = 24
dash.sheet_state = "visible"
dash.freeze_panes = "A9"
dash.page_setup.orientation = "landscape"
dash.page_setup.fitToWidth = 1
dash.page_setup.fitToHeight = 1
dash.protection.sheet = True
dash.protection.password = "rendix"
dash.protection.selectLockedCells = False
dash.protection.selectUnlockedCells = True

# Instructions
set_title(inst, "Instructions / Instruções", "Leia primeiro. As folhas de cálculo são bilingues; as instruções abaixo explicam o fluxo principal.", 4)
inst.column_dimensions["A"].width = 26
inst.column_dimensions["B"].width = 62
inst.column_dimensions["C"].width = 26
inst.column_dimensions["D"].width = 62
inst["A4"] = "PORTUGUÊS (PORTUGAL)"
inst["C4"] = "ENGLISH"
for c in (inst["A4"], inst["C4"]):
    c.font = Font(name="Aptos", size=12, bold=True, color=WHITE)
    c.fill = fill(CORAL)
    c.alignment = Alignment(vertical="center")
rows = [
    ("1. Invoice Log", "Preencha uma linha por fatura. Os campos azuis são inputs. Escolha Paid, Pending ou Overdue na coluna Estado.", "1. Invoice Log", "Add one row per invoice. Blue cells are inputs. Choose Paid, Pending or Overdue in the Status column."),
    ("2. Monthly Income", "Esta folha soma automaticamente os pagamentos Paid por mês de emissão e por cliente. Pode editar os nomes dos clientes no cabeçalho.", "2. Monthly Income", "This sheet automatically sums Paid invoices by issue month and client. You can edit the client names in the header."),
    ("3. Tax Set-Aside", "Altere a percentagem em B4. A coluna A reservar mostra uma referência apenas para pagamentos Paid.", "3. Tax Set-Aside", "Change the percentage in B4. The Suggested reserve column is a reference for Paid invoices only."),
    ("4. Dashboard", "Veja os KPIs Earned, Pending e Overdue e consulte os dois gráficos. Os dados são atualizados a partir do Invoice Log.", "4. Dashboard", "Review the Earned, Pending and Overdue KPIs and the two charts. Data updates from Invoice Log."),
    ("Proteção", "As células com fórmulas estão protegidas para reduzir alterações acidentais. Palavra-passe técnica: rendix.", "Protection", "Formula cells are protected to reduce accidental edits. Technical password: rendix."),
    ("Dados de exemplo", "Substitua ou apague os dados de exemplo antes de usar o ficheiro no dia a dia. Eles servem apenas para demonstrar o fluxo.", "Sample data", "Replace or delete the sample data before using the file day to day. It is included only to demonstrate the workflow."),
    ("Nota importante", "Este template é uma ferramenta de organização. Não emite faturas/recibos verdes e não substitui aconselhamento contabilístico ou fiscal.", "Important note", "This template is an organisation tool. It does not issue invoices/green receipts and does not replace accounting or tax advice."),
]
for idx, row in enumerate(rows, 5):
    for col, value in enumerate(row, 1):
        cell = inst.cell(idx, col, value)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.font = Font(name="Aptos", size=10, color=INK)
        cell.border = Border(bottom=thin_gray)
        if idx % 2 == 0:
            cell.fill = fill("FBFAF7")
    inst.row_dimensions[idx].height = 58
inst.freeze_panes = "A5"
inst.page_setup.orientation = "landscape"
inst.page_setup.fitToWidth = 1
inst.page_setup.fitToHeight = 1
inst.protection.sheet = True
inst.protection.password = "rendix"

# Workbook metadata and workbook protection
wb.properties.title = "Freelancer Income & Invoice Tracker — Rendix"
wb.properties.subject = "Excel template for freelancers in Portugal"
wb.properties.creator = "Rendix"
wb.properties.description = "Invoice log, monthly income, tax set-aside and dashboard template."
wb.security.lockStructure = True
wb.security.workbookPassword = "rendix"

# Ensure formula cells are explicitly black/green and inputs remain unlocked.
for sheet in [monthly, tax, dash]:
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                if sheet.title == "Tax Set-Aside" and cell.column == 5:
                    cell.font = Font(name="Aptos", size=10, color=INK)
                elif sheet.title in ("Monthly Income", "Tax Set-Aside") and cell.column < 6:
                    cell.font = Font(name="Aptos", size=10, color=GREEN_LINK)
                else:
                    cell.font = Font(name="Aptos", size=10, color=INK)

# Save
wb.save(OUT)
print(OUT)
