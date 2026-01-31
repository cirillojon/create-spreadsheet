import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# Create a new workbook
wb = Workbook()

# Define styles
header_font = Font(bold=True, color="FFFFFF", size=11)
header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
cell_alignment = Alignment(horizontal="left", vertical="center")
currency_alignment = Alignment(horizontal="right", vertical="center")
thin_border = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)

# Formats
currency_format = '"$"#,##0.00'
date_format = "MM/DD/YYYY"  # Standard date format
phone_format = "(###) ###-####"

# Data validation for date column
from openpyxl.worksheet.datavalidation import DataValidation


def style_header(ws, num_cols):
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = thin_border
    ws.row_dimensions[1].height = 25


def set_column_widths(ws, widths):
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width


# ============ Tab 1: Daily Job Orders ============
ws1 = wb.active
ws1.title = "Daily Job Orders"
ws1.append(
    [
        "Order #",
        "Customer Name",
        "Customer Phone Number",
        "Job Description",
        "Total Price",
        "Payment Type",
    ]
)
style_header(ws1, 6)
set_column_widths(ws1, [12, 25, 22, 40, 15, 15])

# Set number format for currency column (E) and phone column (C)
for row in range(2, 1001):
    ws1.cell(row=row, column=5).number_format = currency_format
    ws1.cell(row=row, column=5).alignment = currency_alignment
    ws1.cell(row=row, column=3).number_format = phone_format

ws1.freeze_panes = "A2"

# ============ Tab 2: Taxable Item Breakdown ============
ws2 = wb.create_sheet("Taxable Item Breakdown")
ws2.append(["Job Order #", "Item Ordered", "Cost of Item", "Tax Amount", "Total"])
style_header(ws2, 5)
set_column_widths(ws2, [12, 30, 15, 15, 15])

for row in range(2, 1001):
    ws2.cell(row=row, column=3).number_format = currency_format
    ws2.cell(row=row, column=3).alignment = currency_alignment
    ws2.cell(row=row, column=4).number_format = currency_format
    ws2.cell(row=row, column=4).alignment = currency_alignment
    ws2.cell(row=row, column=5).number_format = currency_format
    ws2.cell(row=row, column=5).alignment = currency_alignment
    # Add formula for Total column (Cost + Tax) for ALL rows
    ws2.cell(row=row, column=5).value = f"=IF(OR(C{row}<>\"\",D{row}<>\"\"),C{row}+D{row},\"\")"

ws2.freeze_panes = "A2"

# ============ Tab 3: Tax Write Off Items ============
ws3 = wb.create_sheet("Tax Write Off Items")
ws3.append(["Date", "Item or Mileage", "Amount"])
style_header(ws3, 3)
set_column_widths(ws3, [18, 45, 15])

for row in range(2, 1001):
    # Date formatting - using a format Excel recognizes well
    ws3.cell(row=row, column=1).number_format = "MM/DD/YYYY"
    ws3.cell(row=row, column=1).alignment = Alignment(
        horizontal="center", vertical="center"
    )
    # Currency formatting for Amount
    ws3.cell(row=row, column=3).number_format = currency_format
    ws3.cell(row=row, column=3).alignment = currency_alignment

# Add sample date to show formatting works (user can delete)
from datetime import date
ws3.cell(row=2, column=1).value = date.today()

ws3.freeze_panes = "A2"

# ============ Tab 4: Customer Database ============
ws4 = wb.create_sheet("Customer Database")
ws4.append(
    ["Name", "Phone Number", "Email Address", "Items They Own / Want (Guitars, etc.)"]
)
style_header(ws4, 4)
set_column_widths(ws4, [25, 20, 30, 50])

for row in range(2, 1001):
    ws4.cell(row=row, column=2).number_format = phone_format

ws4.freeze_panes = "A2"

# Save the workbook
wb.save(r"c:\Users\jcirillo\Documents\misc\job_tracker.xlsx")
print("Enhanced Excel file created successfully!")
print("")
print("Enhancements added:")
print("  - Blue header row with white bold text on all tabs")
print("  - Frozen header rows (scroll and headers stay visible)")
print("  - Currency columns auto-format with $ sign")
print("  - Date column formatted as MM/DD/YYYY")
print("  - Phone number columns formatted as (###) ###-####")
print("  - Optimized column widths for readability")
print("  - Auto-sum formula in Taxable Item Breakdown (Total = Cost + Tax)")
