from copy import copy
from datetime import date
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import CalcProperties

ROOT = Path(__file__).parent
OUT = ROOT / "Freelancer_Income_Invoice_Tracker_Rendix.xlsx"

# Rendix palette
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
SOFT_BLUE = "E8F0F7"
BLUE_INPUT = "1F5EA8"
GREEN_LINK = "3D7A5C"
RED = "FBE1DA"
AMBER = "FFF0C7"
DARK_GRAY = "76838A"

thin_gray = Side(style="thin", color=LINE)
medium_navy = Side(style="medium", color=NAVY)
no_side = Side(style=None)

currency_fmt = '#,##0.00 [$€-pt-PT];[Red]-#,##0.00 [$€-pt-PT];-'
percent_fmt = '0.0%'
date_fmt = 'dd mmm yyyy'
integer_fmt = '#,##0;[Red]-#,##0;-'

wb = Workbook()
ws = wb.active
ws.title = "Dashboard"
invoice = wb.create_sheet("Invoice Log")
monthly = wb.create_sheet("Monthly Income")
tax = wb.create_sheet("Tax Set-Aside")
inst = wb.create_sheet("Instructions")
lists = wb.create_sheet("Lists")
wb.calculation = CalcProperties(calcMode="auto", fullCalcOnLoad=True, forceFullCalc=True)

for sheet in [ws, invoice, monthly, tax, inst, lists]:
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 90
    sheet.sheet_properties.tabColor = NAVY

ws.sheet_properties.tabColor = CORAL
invoice.sheet_properties.tabColor = NAVY
monthly.sheet_properties.tabColor = MINT_DARK
tax.sheet_properties.tabColor = YELLOW
inst.sheet_properties.tabColor = "809AB7"
lists.sheet_properties.tabColor = "B8C1C3"
lists.sheet_state = "hidden"

# ---------- Helpers ----------
def solid(color):
    return PatternFill("solid", fgColor=color)


def font(size=10, bold=False, color=INK, italic=False, name="Aptos"):
    return Font(name=name, size=size, bold=bold, color=color, italic=italic)


def set_title(sheet, title, subtitle, end_col):
    sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=end_col)
    cell = sheet.cell(1, 1, title)
    cell.fill = solid(NAVY)
    cell.font = font(23, True, WHITE, name="Aptos Display")
    cell.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 38

    sheet.merge_cells(start_row=2, start_column=1, end_row=2, end_column=end_col)
    sub = sheet.cell(2, 1, subtitle)
    sub.fill = solid(PAPER_DEEP)
    sub.font = font(10, False, INK, True)
    sub.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[2].height = 28


def header_row(sheet, row, start_col, end_col):
    for col in range(start_col, end_col + 1):
        cell = sheet.cell(row, col)
        cell.fill = solid(NAVY)
        cell.font = font(9, True, WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(top=medium_navy, bottom=medium_navy)
    sheet.row_dimensions[row].height = 31


def apply_grid(sheet, min_row, max_row, min_col, max_col):
    for row in sheet.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            cell.border = Border(bottom=thin_gray)
            cell.alignment = Alignment(vertical="center")
            if cell.row % 2 == 0 and cell.fill.fill_type is None:
                cell.fill = solid("FBFAF7")


def unlock(cell, color=BLUE_INPUT):
    cell.protection = Protection(locked=False)
    cell.font = copy(cell.font)
    cell.font = copy(cell.font)
    cell.font = Font(name=cell.font.name or "Aptos", size=cell.font.sz or 10, bold=cell.font.bold, italic=cell.font.italic, color=color)


def add_comment(cell, text):
    cell.comment = Comment(text, "Rendix")


def protect(sheet):
    sheet.protection.sheet = True
    sheet.protection.password = "rendix"
    sheet.protection.selectLockedCells = False
    sheet.protection.selectUnlockedCells = True
    sheet.protection.autoFilter = True


def style_formula(cell, green=False, bold=False):
    cell.font = font(10, bold, GREEN_LINK if green else INK)


# ---------- Hidden lists and named ranges ----------
status_values = ["Paid", "Pending", "Overdue"]
client_values = ["Atelier Norte", "Lumen Studio", "Rita & Co.", "Outro cliente"]
year_values = [2025, 2026, 2027, 2028, 2029, 2030]
for i, value in enumerate(status_values, 2):
    lists.cell(i, 1, value)
for i, value in enumerate(client_values, 2):
    lists.cell(i, 2, value)
for i, value in enumerate(year_values, 2):
    lists.cell(i, 3, value)
wb.defined_names.add(DefinedName("StatusList", attr_text="'Lists'!$A$2:$A$4"))
wb.defined_names.add(DefinedName("ClientList", attr_text="'Lists'!$B$2:$B$5"))
wb.defined_names.add(DefinedName("YearList", attr_text="'Lists'!$C$2:$C$7"))

# ---------- Invoice Log ----------
set_title(
    invoice,
    "Invoice Log / Registo de Faturas",
    "Preencha os campos azuis. O estado é selecionável e as cores ajudam a encontrar o que precisa de atenção.",
    9,
)
invoice["A4"] = "INPUTS"
invoice["A4"].font = font(9, True, WHITE)
invoice["A4"].fill = solid(BLUE_INPUT)
invoice.merge_cells("B4:D4")
invoice["B4"] = "Número · cliente · datas · valor · estado · pagamento"
invoice["B4"].font = font(9, False, BLUE_INPUT)
invoice["B4"].alignment = Alignment(vertical="center")
invoice.merge_cells("E4:I4")
invoice["E4"] = "Dica: não apague as linhas vazias — estão prontas para novas faturas."
invoice["E4"].font = font(9, False, DARK_GRAY, True)
invoice["E4"].alignment = Alignment(horizontal="right", vertical="center")
headers = [
    "Invoice number / Nº",
    "Client / Cliente",
    "Issue date / Emissão",
    "Due date / Vencimento",
    "Amount / Valor",
    "Status / Estado",
    "Payment date / Pago em",
    "Notes / Notas",
    "Input check / Validação",
]
for col, value in enumerate(headers, 1):
    invoice.cell(7, col, value)
header_row(invoice, 7, 1, 9)

sample = [
    ["INV-024", "Atelier Norte", date(2026, 5, 2), date(2026, 5, 15), 1250.00, "Paid", date(2026, 5, 14), "Projeto website"],
    ["INV-025", "Lumen Studio", date(2026, 5, 10), date(2026, 5, 28), 680.00, "Pending", None, "Aguardar aprovação"],
    ["INV-026", "Rita & Co.", date(2026, 4, 25), date(2026, 5, 2), 420.00, "Overdue", None, "Enviar lembrete"],
    ["INV-027", "Atelier Norte", date(2026, 4, 14), date(2026, 4, 30), 840.00, "Paid", date(2026, 4, 29), "Manutenção mensal"],
    ["INV-028", "Lumen Studio", date(2026, 3, 6), date(2026, 3, 20), 1100.00, "Paid", date(2026, 3, 19), "Identidade visual"],
    ["INV-029", "Rita & Co.", date(2026, 2, 18), date(2026, 3, 4), 360.00, "Pending", None, "Follow-up em junho"],
    ["INV-030", "Atelier Norte", date(2026, 1, 12), date(2026, 1, 26), 1620.00, "Paid", date(2026, 1, 25), "Consultoria"],
    ["INV-031", "Lumen Studio", date(2026, 1, 22), date(2026, 2, 5), 420.00, "Paid", date(2026, 2, 4), "Ajustes finais"],
]
for row_num in range(8, 208):
    values = sample[row_num - 8] if row_num - 8 < len(sample) else [None] * 8
    for col_num in range(1, 9):
        cell = invoice.cell(row_num, col_num, values[col_num - 1])
        cell.font = font(10, False, BLUE_INPUT)
        if col_num in (3, 4, 7) and values[col_num - 1]:
            cell.number_format = date_fmt
        if col_num == 5 and values[col_num - 1] is not None:
            cell.number_format = currency_fmt
        unlock(cell)
    # Validation column is formula-driven and locked.
    invoice.cell(row_num, 9, f'=IF(A{row_num}="","",IF(OR(B{row_num}="",C{row_num}="",D{row_num}="",E{row_num}="",F{row_num}=""),"Review missing input","OK"))')
    style_formula(invoice.cell(row_num, 9), bold=True)
    invoice.cell(row_num, 9).alignment = Alignment(horizontal="center")
    invoice.row_dimensions[row_num].height = 20
apply_grid(invoice, 8, 207, 1, 9)
for col, width in {"A": 19, "B": 24, "C": 16, "D": 18, "E": 16, "F": 17, "G": 18, "H": 26, "I": 19}.items():
    invoice.column_dimensions[col].width = width
invoice.freeze_panes = "A8"
invoice.auto_filter.ref = "A7:I207"

status_validation = DataValidation(type="list", formula1="=StatusList", allow_blank=True)
status_validation.errorTitle = "Estado inválido / Invalid status"
status_validation.error = "Escolha Paid, Pending ou Overdue."
status_validation.promptTitle = "Estado da fatura / Invoice status"
status_validation.prompt = "Escolha o estado atual."
invoice.add_data_validation(status_validation)
status_validation.add("F8:F207")

client_validation = DataValidation(type="list", formula1="=ClientList", allow_blank=True)
client_validation.errorTitle = "Cliente fora da lista"
client_validation.error = "Pode escrever um novo nome ou escolher um exemplo."
client_validation.showErrorMessage = False
invoice.add_data_validation(client_validation)
client_validation.add("B8:B207")

amount_validation = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True)
amount_validation.errorTitle = "Valor inválido"
amount_validation.error = "Introduza um valor igual ou superior a 0."
invoice.add_data_validation(amount_validation)
amount_validation.add("E8:E207")

for sqref in ["C8:C207", "D8:D207", "G8:G207"]:
    date_validation = DataValidation(type="date", operator="between", formula1="DATE(2000,1,1)", formula2="DATE(2100,12,31)", allow_blank=True)
    date_validation.errorTitle = "Data inválida"
    date_validation.error = "Introduza uma data entre 2000 e 2100."
    invoice.add_data_validation(date_validation)
    date_validation.add(sqref)

invoice.conditional_formatting.add("F8:F207", FormulaRule(formula=['F8="Paid"'], fill=solid(MINT), font=font(10, True, MINT_DARK)))
invoice.conditional_formatting.add("F8:F207", FormulaRule(formula=['F8="Pending"'], fill=solid(AMBER), font=font(10, True, "8B641B")))
invoice.conditional_formatting.add("F8:F207", FormulaRule(formula=['F8="Overdue"'], fill=solid(RED), font=font(10, True, CORAL_DARK)))
invoice.conditional_formatting.add("I8:I207", FormulaRule(formula=['I8="Review missing input"'], fill=solid(RED), font=font(9, True, CORAL_DARK)))
invoice.conditional_formatting.add("I8:I207", FormulaRule(formula=['I8="OK"'], fill=solid(MINT), font=font(9, True, MINT_DARK)))
invoice.conditional_formatting.add("E8:E207", CellIsRule(operator="lessThan", formula=["0"], fill=solid(RED), font=font(10, True, CORAL_DARK)))
for cell in [invoice["A7"], invoice["B7"], invoice["C7"], invoice["D7"], invoice["E7"], invoice["F7"], invoice["G7"], invoice["H7"]]:
    add_comment(cell, "Campo editável / Editable input")
add_comment(invoice["F7"], "Lista: Paid, Pending, Overdue. / Escolha o estado atual da fatura.")

invoice_table = Table(displayName="InvoiceLogTable", ref="A7:I207")
invoice_table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showFirstColumn=False, showLastColumn=False, showRowStripes=False, showColumnStripes=False)
invoice.add_table(invoice_table)
invoice.page_setup.orientation = "landscape"
invoice.page_setup.fitToWidth = 1
invoice.page_setup.fitToHeight = 0
invoice.print_area = "A1:I32"
protect(invoice)

# ---------- Monthly Income ----------
set_title(monthly, "Monthly Income / Rendimentos Mensais", "Mude o ano em B3. Os totais consideram apenas faturas com estado Paid e agrupam pela data de emissão.", 7)
monthly["A3"] = "Year / Ano"
monthly["A3"].font = font(10, True, INK)
monthly["B3"] = 2026
monthly["B3"].fill = solid("FFF0C7")
monthly["B3"].font = font(12, True, BLUE_INPUT)
monthly["B3"].alignment = Alignment(horizontal="center")
unlock(monthly["B3"])
add_comment(monthly["B3"], "Escolha o ano que quer analisar. / Select the year to analyse.")
monthly["D3"] = "Paid invoices only / Apenas Paid"
monthly["D3"].font = font(10, False, MINT_DARK, True)
monthly.merge_cells("D3:G3")
monthly["D3"].alignment = Alignment(horizontal="right")
year_validation = DataValidation(type="list", formula1="=YearList", allow_blank=False)
monthly.add_data_validation(year_validation)
year_validation.add("B3")

monthly_headers = ["Month / Mês", "Atelier Norte", "Lumen Studio", "Rita & Co.", "Other / Outro", "Total received / Total recebido", "% of year / % do ano"]
for col, value in enumerate(monthly_headers, 1):
    monthly.cell(6, col, value)
header_row(monthly, 6, 1, 7)
for row_num in range(7, 19):
    monthly.cell(row_num, 1, f'=DATE($B$3,ROW()-6,1)')
    monthly.cell(row_num, 1).number_format = "mmm yyyy"
    style_formula(monthly.cell(row_num, 1), green=True, bold=True)
    for col_num in range(2, 6):
        col_letter = chr(64 + col_num)
        formula = f'=SUMIFS(\'Invoice Log\'!$E$8:$E$207,\'Invoice Log\'!$C$8:$C$207,">="&$A{row_num},\'Invoice Log\'!$C$8:$C$207,"<"&EDATE($A{row_num},1),\'Invoice Log\'!$B$8:$B$207,{col_letter}$6,\'Invoice Log\'!$F$8:$F$207,"Paid")'
        monthly.cell(row_num, col_num, formula)
        monthly.cell(row_num, col_num).number_format = currency_fmt
        style_formula(monthly.cell(row_num, col_num), green=True)
    monthly.cell(row_num, 6, f"=SUM(B{row_num}:E{row_num})")
    monthly.cell(row_num, 6).number_format = currency_fmt
    style_formula(monthly.cell(row_num, 6), bold=True)
    monthly.cell(row_num, 7, f'=IFERROR(F{row_num}/$F$19,0)')
    monthly.cell(row_num, 7).number_format = percent_fmt
    style_formula(monthly.cell(row_num, 7))
    monthly.row_dimensions[row_num].height = 21
monthly["A19"] = "Total / Total"
monthly["A19"].font = font(11, True, WHITE)
monthly["A19"].fill = solid(NAVY)
for col_num in range(2, 7):
    monthly.cell(19, col_num, f"=SUM({chr(64 + col_num)}7:{chr(64 + col_num)}18)")
    monthly.cell(19, col_num).number_format = currency_fmt
    monthly.cell(19, col_num).font = font(11, True, WHITE)
    monthly.cell(19, col_num).fill = solid(NAVY)
monthly["G19"] = "=SUM(G7:G18)"
monthly["G19"].number_format = percent_fmt
monthly["G19"].font = font(11, True, WHITE)
monthly["G19"].fill = solid(NAVY)
for col_num in range(2, 6):
    unlock(monthly.cell(6, col_num))
    add_comment(monthly.cell(6, col_num), "Pode substituir este nome por outro cliente. / You can replace this name with another client.")

monthly["A22"] = "Client summary / Resumo por cliente"
monthly["A22"].font = font(12, True, WHITE)
monthly["A22"].fill = solid(CORAL)
monthly.merge_cells("A22:C22")
monthly["A23"] = "Client / Cliente"
monthly["B23"] = "Paid total / Total Paid"
monthly["C23"] = "% of year / % do ano"
header_row(monthly, 23, 1, 3)
for row_num in range(24, 28):
    col_num = row_num - 22
    monthly.cell(row_num, 1, f"={chr(64 + col_num)}$6")
    style_formula(monthly.cell(row_num, 1), green=True)
    monthly.cell(row_num, 2, f'=SUMIFS(\'Invoice Log\'!$E$8:$E$207,\'Invoice Log\'!$B$8:$B$207,A{row_num},\'Invoice Log\'!$F$8:$F$207,"Paid",\'Invoice Log\'!$C$8:$C$207,">="&DATE($B$3,1,1),\'Invoice Log\'!$C$8:$C$207,"<"&DATE($B$3+1,1,1))')
    monthly.cell(row_num, 2).number_format = currency_fmt
    style_formula(monthly.cell(row_num, 2))
    monthly.cell(row_num, 3, f'=IFERROR(B{row_num}/$F$19,0)')
    monthly.cell(row_num, 3).number_format = percent_fmt
    style_formula(monthly.cell(row_num, 3))
apply_grid(monthly, 7, 18, 1, 7)
apply_grid(monthly, 24, 27, 1, 3)
for col, width in {"A": 19, "B": 18, "C": 18, "D": 18, "E": 18, "F": 23, "G": 16}.items():
    monthly.column_dimensions[col].width = width
monthly.freeze_panes = "B7"
monthly.page_setup.orientation = "landscape"
monthly.page_setup.fitToWidth = 1
monthly.page_setup.fitToHeight = 1
monthly.print_area = "A1:G27"
protect(monthly)

# ---------- Tax Set-Aside ----------
set_title(tax, "Tax Set-Aside / Reserva para Impostos", "Escolha a percentagem que quer reservar. O cálculo é uma referência sobre pagamentos Paid e não substitui aconselhamento fiscal.", 6)
tax["A4"] = "Reserve rate / Percentagem"
tax["A4"].font = font(10, True, INK)
tax["B4"] = 0.25
tax["B4"].number_format = percent_fmt
tax["B4"].fill = solid("FFF0C7")
tax["B4"].font = font(13, True, BLUE_INPUT)
tax["B4"].alignment = Alignment(horizontal="center")
unlock(tax["B4"])
add_comment(tax["B4"], "Ajustável. Escolha a percentagem com base na sua situação real. / Adjustable input.")
tax["D4"] = "Total suggested / Total sugerido"
tax["D4"].font = font(10, True, INK)
tax["E4"] = "=SUM(E8:E207)"
tax["E4"].number_format = currency_fmt
tax["E4"].font = font(13, True, CORAL_DARK)
tax["E4"].alignment = Alignment(horizontal="right")
headers_tax = ["Invoice / Fatura", "Client / Cliente", "Paid amount / Recebido", "Status / Estado", "Suggested reserve / A reservar", "Payment date / Pago em"]
for col, value in enumerate(headers_tax, 1):
    tax.cell(7, col, value)
header_row(tax, 7, 1, 6)
for row_num in range(8, 208):
    source_row = row_num
    tax.cell(row_num, 1, f"='Invoice Log'!A{source_row}")
    tax.cell(row_num, 2, f"='Invoice Log'!B{source_row}")
    tax.cell(row_num, 3, f"='Invoice Log'!E{source_row}")
    tax.cell(row_num, 4, f"='Invoice Log'!F{source_row}")
    tax.cell(row_num, 5, f'=IF(D{row_num}="Paid",C{row_num}*$B$4,0)')
    tax.cell(row_num, 6, f"='Invoice Log'!G{source_row}")
    tax.cell(row_num, 3).number_format = currency_fmt
    tax.cell(row_num, 5).number_format = currency_fmt
    tax.cell(row_num, 6).number_format = date_fmt
    for col_num in range(1, 7):
        style_formula(tax.cell(row_num, col_num), green=col_num in (1, 2, 3, 4, 6))
    tax.row_dimensions[row_num].height = 20
apply_grid(tax, 8, 207, 1, 6)
for col, width in {"A": 20, "B": 24, "C": 19, "D": 16, "E": 24, "F": 18}.items():
    tax.column_dimensions[col].width = width
tax.freeze_panes = "A8"
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Paid"'], fill=solid(MINT), font=font(10, True, MINT_DARK)))
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Pending"'], fill=solid(AMBER), font=font(10, True, "8B641B")))
tax.conditional_formatting.add("D8:D207", FormulaRule(formula=['D8="Overdue"'], fill=solid(RED), font=font(10, True, CORAL_DARK)))
tax.page_setup.orientation = "landscape"
tax.page_setup.fitToWidth = 1
tax.page_setup.fitToHeight = 0
tax.print_area = "A1:F32"
protect(tax)

# ---------- Dashboard ----------
set_title(ws, "Dashboard / Visão Geral", "Comece aqui. O Dashboard lê o Invoice Log e mostra uma fotografia rápida do seu ano.", 8)
ws["A3"] = "Year / Ano"
ws["A3"].font = font(10, True, INK)
ws["B3"] = "='Monthly Income'!B3"
ws["B3"].font = font(12, True, GREEN_LINK)
ws["B3"].fill = solid(SOFT_BLUE)
ws["B3"].alignment = Alignment(horizontal="center")
ws["D3"] = "Year selector → Monthly Income!B3 / Seletor de ano"
ws["D3"].font = font(9, False, DARK_GRAY, True)
ws.merge_cells("D3:H3")
ws["D3"].alignment = Alignment(horizontal="right")

# KPI cards: compact two-column cards across A:H.
kpis = [
    ("A5", "A6", "Earned / Recebido", '=SUMIF(\'Invoice Log\'!$F$8:$F$207,"Paid",\'Invoice Log\'!$E$8:$E$207)', MINT, MINT_DARK),
    ("C5", "C6", "Pending / Pendente", '=SUMIF(\'Invoice Log\'!$F$8:$F$207,"Pending",\'Invoice Log\'!$E$8:$E$207)', AMBER, "8B641B"),
    ("E5", "E6", "Overdue / Em atraso", '=SUMIF(\'Invoice Log\'!$F$8:$F$207,"Overdue",\'Invoice Log\'!$E$8:$E$207)', RED, CORAL_DARK),
    ("G5", "G6", "Open invoices / Em aberto", '=COUNTIF(\'Invoice Log\'!$F$8:$F$207,"Pending")+COUNTIF(\'Invoice Log\'!$F$8:$F$207,"Overdue")', SOFT_BLUE, BLUE_INPUT),
]
for label_ref, value_ref, label, formula, bg, fg in kpis:
    start_col = ws[label_ref].column
    end_col = start_col + 1
    ws.merge_cells(start_row=5, start_column=start_col, end_row=5, end_column=end_col)
    ws.merge_cells(start_row=6, start_column=start_col, end_row=7, end_column=end_col)
    ws[label_ref] = label
    ws[label_ref].fill = solid(bg)
    ws[label_ref].font = font(9, True, fg)
    ws[label_ref].alignment = Alignment(horizontal="left", vertical="center")
    ws[value_ref] = formula
    ws[value_ref].fill = solid(bg)
    ws[value_ref].font = font(22, True, NAVY, name="Aptos Display")
    ws[value_ref].alignment = Alignment(horizontal="left", vertical="center")
    ws[value_ref].number_format = integer_fmt if "Open invoices" in label else currency_fmt
    for row_num in range(5, 8):
        for col_num in range(start_col, end_col + 1):
            ws.cell(row_num, col_num).border = Border(
                left=thin_gray if col_num == start_col else no_side,
                right=thin_gray if col_num == end_col else no_side,
                top=thin_gray if row_num == 5 else no_side,
                bottom=thin_gray if row_num == 7 else no_side,
            )

# Charts source block, kept below the visible area.
ws["A29"] = "Status"
ws["B29"] = "Amount"
for cell in (ws["A29"], ws["B29"]):
    cell.fill = solid(NAVY)
    cell.font = font(9, True, WHITE)
for row_num, label in enumerate(status_values, 30):
    ws.cell(row_num, 1, label)
    ws.cell(row_num, 2, f'=SUMIF(\'Invoice Log\'!$F$8:$F$207,A{row_num},\'Invoice Log\'!$E$8:$E$207)')
    ws.cell(row_num, 2).number_format = currency_fmt

# Chart 1: monthly received
chart1 = LineChart()
chart1.title = "Received by month / Recebido por mês"
chart1.style = 13
chart1.height = 8.2
chart1.width = 10.4
chart1.y_axis.title = "EUR"
chart1.x_axis.title = "Month / Mês"
chart1.add_data(Reference(monthly, min_col=6, min_row=6, max_row=18), titles_from_data=True)
chart1.set_categories(Reference(monthly, min_col=1, min_row=7, max_row=18))
chart1.legend = None
chart1.series[0].graphicalProperties.line.solidFill = CORAL
chart1.series[0].graphicalProperties.line.width = 28575
chart1.series[0].graphicalProperties.solidFill = CORAL
chart1.series[0].marker.symbol = "circle"
chart1.series[0].marker.size = 7
chart1.series[0].graphicalProperties.solidFill = CORAL
ws.add_chart(chart1, "A10")

# Chart 2: status breakdown
chart2 = BarChart()
chart2.type = "bar"
chart2.style = 11
chart2.title = "By status / Estado"
chart2.height = 8.2
chart2.width = 10.4
chart2.x_axis.title = "EUR"
chart2.y_axis.title = "Status"
chart2.add_data(Reference(ws, min_col=2, min_row=29, max_row=32), titles_from_data=True)
chart2.set_categories(Reference(ws, min_col=1, min_row=30, max_row=32))
chart2.legend = None
chart2.varyColors = True
ws.add_chart(chart2, "E10")

# Dashboard quality panel
ws.merge_cells("A25:H25")
ws["A25"] = "Data quality / Qualidade dos dados"
ws["A25"].fill = solid(CORAL)
ws["A25"].font = font(11, True, WHITE)
ws["A25"].alignment = Alignment(vertical="center")
quality = [
	    ("A26", "Missing client / Cliente em falta", "=COUNTIFS('Invoice Log'!$A$8:$A$207,\"<>\",'Invoice Log'!$B$8:$B$207,\"\")"),
	    ("C26", "Missing due date / Vencimento em falta", "=COUNTIFS('Invoice Log'!$A$8:$A$207,\"<>\",'Invoice Log'!$D$8:$D$207,\"\")"),
    ("E26", "Paid without date / Paid sem data", '=COUNTIFS(\'Invoice Log\'!$F$8:$F$207,"Paid",\'Invoice Log\'!$G$8:$G$207,"")'),
]
for label_ref, label, formula in quality:
    start_col = ws[label_ref].column
    ws.cell(26, start_col, label)
    ws.cell(26, start_col).font = font(8, True, DARK_GRAY)
    ws.cell(27, start_col, formula)
    ws.cell(27, start_col).font = font(16, True, NAVY)
    ws.cell(27, start_col).number_format = integer_fmt
    ws.cell(27, start_col).alignment = Alignment(horizontal="left")
    ws.merge_cells(start_row=26, start_column=start_col, end_row=26, end_column=start_col + 1)
    ws.merge_cells(start_row=27, start_column=start_col, end_row=27, end_column=start_col + 1)
    for row_num in (26, 27):
        for col_num in range(start_col, start_col + 2):
            ws.cell(row_num, col_num).border = Border(bottom=thin_gray)

ws.merge_cells("A34:H34")
ws["A34"] = "Quick workflow / Fluxo rápido: 1) registe em Invoice Log  2) marque Paid quando receber  3) reveja Dashboard  4) ajuste a percentagem em Tax Set-Aside."
ws["A34"].fill = solid(PAPER_DEEP)
ws["A34"].font = font(10, False, INK, True)
ws["A34"].alignment = Alignment(vertical="center", wrap_text=True)
ws.row_dimensions[34].height = 28
for col, width in {"A": 15, "B": 13, "C": 15, "D": 13, "E": 15, "F": 13, "G": 18, "H": 13}.items():
    ws.column_dimensions[col].width = width
for row_num in range(8, 35):
    ws.row_dimensions[row_num].height = 21
ws.freeze_panes = "A10"
ws.page_setup.orientation = "landscape"
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 1
ws.print_area = "A1:H34"
protect(ws)

# ---------- Instructions ----------
set_title(inst, "Instructions / Instruções", "Comece pelo Dashboard. As folhas são bilingues e os campos de edição estão assinalados a azul.", 4)
for col, width in {"A": 27, "B": 65, "C": 27, "D": 65}.items():
    inst.column_dimensions[col].width = width
inst["A4"] = "PORTUGUÊS (PORTUGAL)"
inst["C4"] = "ENGLISH"
for cell in (inst["A4"], inst["C4"]):
    cell.fill = solid(CORAL)
    cell.font = font(12, True, WHITE)
    cell.alignment = Alignment(vertical="center")

instructions = [
    ("1. Comece no Dashboard", "Escolha o ano em Monthly Income!B3 e use os KPIs para uma leitura rápida. Os gráficos e alertas leem o Invoice Log.", "1. Start at Dashboard", "Choose the year in Monthly Income!B3 and use the KPIs for a quick read. Charts and alerts read Invoice Log."),
    ("2. Registe cada fatura", "Preencha os campos azuis no Invoice Log. O número, cliente, datas, valor e estado são os campos essenciais. Payment date ajuda a confirmar o que entrou.", "2. Log every invoice", "Fill the blue cells in Invoice Log. Number, client, dates, amount and status are essential. Payment date helps confirm what was received."),
    ("3. Use os estados", "Paid = recebido; Pending = ainda dentro do prazo; Overdue = precisa de atenção. Use a lista e não deixe o estado vazio.", "3. Use statuses", "Paid = received; Pending = not yet received; Overdue = needs attention. Use the dropdown and avoid blank statuses."),
    ("4. Reveja os totais", "Monthly Income soma apenas Paid por mês e por cliente. Pode editar os nomes dos clientes no cabeçalho sem alterar as fórmulas.", "4. Review totals", "Monthly Income sums only Paid invoices by month and client. You can edit client names in the header without changing formulas."),
    ("5. Defina a reserva", "Tax Set-Aside usa a percentagem em B4 para calcular uma referência sobre os pagamentos Paid. A escolha da percentagem é sua.", "5. Set aside", "Tax Set-Aside uses the percentage in B4 to calculate a reference on Paid invoices. Choose the percentage that fits your situation."),
    ("6. Proteção e edição", "As fórmulas estão protegidas para evitar cliques acidentais. As células de input continuam editáveis e aparecem a azul.", "6. Protection and editing", "Formulas are protected to prevent accidental edits. Input cells remain editable and appear in blue."),
    ("7. Dados de exemplo", "Os dados incluídos são fictícios e servem só para demonstrar o fluxo. Substitua-os antes de usar o ficheiro no dia a dia.", "7. Sample data", "The included data is fictional and exists only to demonstrate the workflow. Replace it before daily use."),
    ("Nota importante", "Este template organiza informação. Não emite faturas ou recibos verdes e não substitui aconselhamento contabilístico ou fiscal.", "Important note", "This template organises information. It does not issue invoices or green receipts and does not replace accounting or tax advice."),
]
for row_num, values in enumerate(instructions, 5):
    for col_num, value in enumerate(values, 1):
        cell = inst.cell(row_num, col_num, value)
        cell.font = font(10, False, INK)
        cell.alignment = Alignment(vertical="top", wrap_text=True)
        cell.border = Border(bottom=thin_gray)
        if row_num % 2 == 0:
            cell.fill = solid("FBFAF7")
    inst.row_dimensions[row_num].height = 59
inst.freeze_panes = "A5"
inst.page_setup.orientation = "landscape"
inst.page_setup.fitToWidth = 1
inst.page_setup.fitToHeight = 1
inst.print_area = "A1:D13"
protect(inst)

# ---------- Workbook metadata ----------
wb.properties.title = "Freelancer Income & Invoice Tracker — Rendix"
wb.properties.subject = "Professional income and invoice tracker for freelancers in Portugal"
wb.properties.creator = "Rendix"
wb.properties.description = "Invoice log, monthly income, tax set-aside and dashboard template."
wb.security.lockStructure = True
wb.security.workbookPassword = "rendix"

# Explicit formula styling after all writes.
for sheet in [ws, monthly, tax, invoice]:
    for row in sheet.iter_rows():
        for cell in row:
            if isinstance(cell.value, str) and cell.value.startswith("="):
                # Keep input references green, calculations black.
                if sheet.title in ("Monthly Income", "Tax Set-Aside") and cell.column in (1, 2, 3, 4, 6):
                    style_formula(cell, green=True, bold=cell.row in (19, 23))
                elif sheet.title == "Invoice Log" and cell.column == 9:
                    style_formula(cell, bold=True)
                else:
                    style_formula(cell)

# Save, reopen, and ensure the workbook is structurally readable before final handoff.
wb.save(OUT)
check = load_workbook(OUT, data_only=False)
assert check.sheetnames[:5] == ["Dashboard", "Invoice Log", "Monthly Income", "Tax Set-Aside", "Instructions"]
assert len(check["Dashboard"]._charts) == 2
assert len(check["Invoice Log"].data_validations.dataValidation) >= 4
print(OUT)
