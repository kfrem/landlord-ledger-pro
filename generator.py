import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.chart import BarChart, Reference

# Constants
COLOR_NAVY = "0A2A43"
COLOR_ROYAL = "1F6FEB"
COLOR_GREY = "F2F4F7"
COLOR_CHARCOAL = "333333"
COLOR_WHITE = "FFFFFF"
COLOR_IMPORT_BG = "E6F3FF"

FONT_HEADER = Font(name="Segoe UI Semibold", size=14, color=COLOR_WHITE, bold=True)
FONT_SUBHEADER = Font(name="Segoe UI Semibold", size=12, color=COLOR_NAVY, bold=True)
FONT_BODY = Font(name="Segoe UI", size=11, color=COLOR_CHARCOAL)
FONT_BODY_BOLD = Font(name="Segoe UI", size=11, color=COLOR_CHARCOAL, bold=True)
FONT_INSTRUCTION = Font(name="Segoe UI", size=10, color="555555", italic=True)

FILL_NAVY = PatternFill(start_color=COLOR_NAVY, end_color=COLOR_NAVY, fill_type="solid")
FILL_ROYAL = PatternFill(start_color=COLOR_ROYAL, end_color=COLOR_ROYAL, fill_type="solid")
FILL_GREY = PatternFill(start_color=COLOR_GREY, end_color=COLOR_GREY, fill_type="solid")
FILL_IMPORT = PatternFill(start_color=COLOR_IMPORT_BG, end_color=COLOR_IMPORT_BG, fill_type="solid")

BORDER_THIN = Side(border_style="thin", color="CCCCCC")
BORDER_BOX = Border(left=BORDER_THIN, right=BORDER_THIN, top=BORDER_THIN, bottom=BORDER_THIN)

wb = openpyxl.Workbook()

# Helper Functions
def style_header_cell(cell, text):
    cell.value = text
    cell.font = FONT_HEADER
    cell.fill = FILL_NAVY
    cell.alignment = Alignment(horizontal='center', vertical='center')

def set_column_widths(ws, widths):
    for col, width in widths.items():
        ws.column_dimensions[col].width = width

# ================================
# 1. ADMIN_DATA (Hidden)
# ================================
ws_admin = wb.active
ws_admin.title = "ADMIN_DATA"
ws_admin.sheet_state = "hidden"

categories = [
    "Rent Income", "Mortgage Interest", "Management Fees", "Repairs & Maintenance",
    "Insurance", "Council Tax/Rates", "Utility Bills", "Legal & Prof. Fees",
    "Service Charge", "Ground Rent", "Cleaning", "Gardening", "Advertising",
    "Travel Costs", "Office Expenses", "Other Expenses"
]
for i, cat in enumerate(categories, start=1):
    ws_admin[f"A{i}"] = cat
wb.create_named_range("Categories", ws_admin, f"ADMIN_DATA!$A$1:$A${len(categories)}")

for i in range(1, 51):
    ws_admin[f"B{i}"] = i
wb.create_named_range("CountParams", ws_admin, "ADMIN_DATA!$B$1:$B$50")

# ================================
# 2. START HERE
# ================================
ws_start = wb.create_sheet("START HERE", 0)
ws_start.sheet_view.showGridLines = False
ws_start.column_dimensions['A'].width = 2
ws_start.column_dimensions['B'].width = 25
ws_start.column_dimensions['C'].width = 20

# Title
ws_start.merge_cells("B2:H4")
title = ws_start["B2"]
title.value = "LANDLORD LEDGER PRO 360"
title.font = Font(name="Segoe UI Semibold", size=24, color=COLOR_WHITE, bold=True)
title.fill = FILL_NAVY
title.alignment = Alignment(horizontal='center', vertical='center')

ws_start["B10"] = "Properties:"
ws_start["C10"] = 1
dv_count = DataValidation(type="list", formula1="=CountParams", allow_blank=False)
ws_start.add_data_validation(dv_count)
dv_count.add(ws_start["C10"])

ws_start["B12"] = "Key:"
ws_start["C12"].border = BORDER_BOX

ws_admin["F1"] = "=IF('START HERE'!C12=\"PRO360\", 50, 1)"
wb.create_named_range("MaxAllowed", ws_admin, "ADMIN_DATA!$F$1")

# ================================
# 3. PROPERTIES
# ================================
ws_props = wb.create_sheet("PROPERTIES")
set_column_widths(ws_props, {"A": 5, "B": 25, "C": 35})

headers = ["ID", "Short Name", "Address", "Owner", "Lender", "Rate"]
for col, h in enumerate(headers, 1):
    style_header_cell(ws_props.cell(1, col), h)

for i in range(1, 51):
    row = i + 1
    ws_props.cell(row, 1).value = i
    for c in range(1, 7):
        ws_props.cell(row, c).border = BORDER_BOX

grey_font = Font(color="AAAAAA", strike=True)
red_fill = PatternFill(start_color="EEEEEE", end_color="EEEEEE", fill_type="solid")
rule = FormulaRule(formula=['$A2 > MaxAllowed'], font=grey_font, fill=red_fill)
ws_props.conditional_formatting.add("A2:F51", rule)

dv_lock = DataValidation(type="custom", formula1="=A2<=MaxAllowed", showErrorMessage=True, error="Upgrade Required")
ws_props.add_data_validation(dv_lock)
dv_lock.add("B2:B51")
wb.create_named_range("PropertyList", ws_props, "PROPERTIES!$B$2:$B$51")

# ================================
# 4. LEDGER
# ================================
ws_ledger = wb.create_sheet("LEDGER")
set_column_widths(ws_ledger, {"A": 12, "B": 20, "C": 20, "D": 30, "E": 12, "F": 12, "G": 12})
for col, h in enumerate(["Date", "Property", "Category", "Description", "Income", "Expense", "Net"], 1):
    style_header_cell(ws_ledger.cell(1, col), h)

dv_props = DataValidation(type="list", formula1="=PropertyList")
ws_ledger.add_data_validation(dv_props)
dv_props.add("B2:B500")

dv_cats = DataValidation(type="list", formula1="=Categories")
ws_ledger.add_data_validation(dv_cats)
dv_cats.add("C2:C500")

for r in range(2, 501):
    ws_ledger.cell(r, 7).value = f"=E{r}-F{r}"
    ws_ledger.cell(r, 7).number_format = '£#,##0.00'

# ================================
# 5. IMPORT HUB (Fixed Alignment)
# ================================
ws_import = wb.create_sheet("IMPORT_HUB")
ws_import.sheet_view.showGridLines = False
set_column_widths(ws_import, {"A": 2, "B": 15, "C": 35, "D": 15, "E": 5, "F": 15, "G": 20, "H": 20, "I": 35, "J": 15, "K": 15})

# Title
ws_import.merge_cells("B2:K4")
head = ws_import["B2"]
head.value = " IMPORT HUB: GET DATA INTO YOUR LEDGER"
head.font = FONT_HEADER
head.fill = FILL_NAVY
head.alignment = Alignment(horizontal='center', vertical='center')

# Instructions
ws_import.merge_cells("B6:K6")
ws_import["B6"] = "HOW TO IMPORT YOUR BANK DATA"
ws_import["B6"].font = FONT_SUBHEADER
ws_import["B6"].alignment = Alignment(horizontal='center')

ws_import["B8"] = "1. Go to Data > From Text/CSV."
ws_import["B9"] = "2. Select your file."
ws_import["B10"] = "3. Click 'Load To...' (NOT just Load)."
ws_import["B11"] = "4. Select 'Existing Worksheet'."
ws_import["B12"] = "5. CLICK CELL B20 BELOW (The Orange Header)."
ws_import["B13"] = "6. Click OK. Your data will fill the yellow zone."

# Visual Arrow
ws_import["B18"] = "⬇️ LOAD DATA INTO CELL B20 HERE ⬇️"
ws_import["B18"].font = Font(color="FF0000", bold=True)
ws_import["B18"].alignment = Alignment(horizontal='center')
ws_import.merge_cells("B18:D18")

# RAW DATA ZONE (Yellow) - Aligning exactly with instructions
start_row = 20
ws_import.cell(start_row, 2).value = "Date"
ws_import.cell(start_row, 3).value = "Description"
ws_import.cell(start_row, 4).value = "Amount"

for col in range(2, 5):
    cell = ws_import.cell(start_row, col)
    cell.font = FONT_BODY_BOLD
    cell.fill = PatternFill(start_color="FF9900", end_color="FF9900", fill_type="solid") # Orange Target
    cell.border = BORDER_BOX
    cell.alignment = Alignment(horizontal='center')

# PROCESSED DATA ZONE (Blue) - Headers
output_headers = ["Formatted Date", "Property", "Category", "Description", "Income", "Expense"]
for col, h in enumerate(output_headers, 6): # F
    cell = ws_import.cell(start_row, col)
    cell.value = h
    cell.font = FONT_BODY_BOLD
    cell.fill = FILL_NAVY # Navy headers for output
    cell.font = Font(color="FFFFFF", bold=True)
    cell.border = BORDER_BOX
    cell.alignment = Alignment(horizontal='center')

# Formulas - NOW LINKED CORRECTLY to B21, C21, D21...
# We give 500 rows of breathing room
for r in range(start_row + 1, start_row + 501):
    # Input Styling (Yellow placeholder)
    for c in range(2, 5): # B, C, D
        ws_import.cell(r, c).fill = PatternFill(start_color="FFFFE0", end_color="FFFFE0", fill_type="solid")
        ws_import.cell(r, c).border = BORDER_THIN
    
    # Output Styling (Blue)
    for c in range(6, 12): # F to K
        ws_import.cell(r, c).fill = FILL_IMPORT
        ws_import.cell(r, c).border = BORDER_THIN
        
    # LOGIC
    # Date (F) from B
    ws_import[f"F{r}"] = f"=IF(B{r}=\"\", \"\", B{r})"
    ws_import[f"F{r}"].number_format = 'dd/mm/yyyy'
    
    # Property (G)
    ws_import[f"G{r}"] = "Property 1"
    
    # Category (H) - Simple keyword matching?
    # Let's add simple smarts: IF description contains "Rent" -> "Rent Income", else "Other"
    ws_import[f"H{r}"] = f'=IF(ISNUMBER(SEARCH("Rent", C{r})), "Rent Income", IF(D{r}<0, "Other Expenses", "Rent Income"))'
    
    # Description (I) from C
    ws_import[f"I{r}"] = f"=IF(C{r}=\"\", \"\", C{r})"
    
    # Income (J) from D
    ws_import[f"J{r}"] = f"=IF(D{r}>0, D{r}, 0)"
    ws_import[f"J{r}"].number_format = '£#,##0.00'
    
    # Expense (K) from D
    ws_import[f"K{r}"] = f"=IF(D{r}<0, ABS(D{r}), 0)"
    ws_import[f"K{r}"].number_format = '£#,##0.00'

wb.save("Landlord_Ledger_Pro_360_v4.xlsx")
# ================================
# 6. DASHBOARD
# ================================
ws_dash = wb.create_sheet("DASHBOARD")
ws_dash.sheet_view.showGridLines = False
ws_dash["B2"] = "DASHBOARD"
ws_dash["B2"].font = Font(size=20, bold=True, color=COLOR_NAVY)

ws_dash["C4"] = "Total Income"
ws_dash["C5"] = "=SUM(LEDGER!E:E)"
ws_dash["E4"] = "Total Expense"
ws_dash["E5"] = "=SUM(LEDGER!F:F)"
ws_dash["G4"] = "Net Profit"
ws_dash["G5"] = "=SUM(LEDGER!G:G)"

ws_dash["K3"] = "Category"
ws_dash["L3"] = "Amount"
for i, cat in enumerate(categories, 4):
    ws_dash[f"K{i}"] = cat
    ws_dash[f"L{i}"] = f'=SUMIF(LEDGER!C:C, K{i}, LEDGER!F:F)'

chart = BarChart()
chart.title = "Expenses"
data = Reference(ws_dash, min_col=12, min_row=3, max_row=3+len(categories))
cats = Reference(ws_dash, min_col=11, min_row=4, max_row=3+len(categories))
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
ws_dash.add_chart(chart, "B10")

wb.save("Landlord_Ledger_Pro_360_v2.xlsx")
print("Workbook created successfully")
