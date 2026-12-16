"""
Build excel/sales_dashboard.xlsx from data/sales.csv using openpyxl.

Run from the project root:

    python3 excel/build_workbook.py

The workbook contains four sheets:

1. Summary        — KPI cells and breakdown tables. Every figure is a
                    live Excel formula (SUM, COUNTA, AVERAGE, SUMIF,
                    COUNTIF, AVERAGEIF, VLOOKUP) pointing at Sales_Data,
                    so editing the raw data updates the whole dashboard.
2. Sales_Data     — the 480 synthetic orders. Revenue (column I) and the
                    Month helper (column J) are formulas too.
3. Product_Lookup — product / category / list-price table used by the
                    VLOOKUP demo on the Summary sheet.
4. How_to_Use     — a beginner-friendly guide to the formulas.

Requires: openpyxl (pip install openpyxl). The analysis script
(analysis/analyze.py) is standard-library only; only this builder
needs openpyxl.
"""

import csv
from collections import defaultdict
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

PROJECT_ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = PROJECT_ROOT / "data" / "sales.csv"
XLSX_PATH = Path(__file__).resolve().parent / "sales_dashboard.xlsx"

# --- Style palette -------------------------------------------------------
NAVY = "14365E"
TEAL = "0F766E"
AMBER = "F59E0B"
LIGHT = "F2F4F7"
INPUT_YELLOW = "FFF3CD"
WHITE = "FFFFFF"

TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=WHITE)
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color=WHITE)
SECTION_FONT = Font(name="Calibri", size=12, bold=True, color=NAVY)
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color=WHITE)
LABEL_FONT = Font(name="Calibri", size=11, color="1F2937")
LABEL_BOLD = Font(name="Calibri", size=11, bold=True, color="1F2937")
KPI_FONT = Font(name="Calibri", size=13, bold=True, color=NAVY)
NOTE_FONT = Font(name="Calibri", size=10, italic=True, color="475569")

NAVY_FILL = PatternFill("solid", fgColor=NAVY)
TEAL_FILL = PatternFill("solid", fgColor=TEAL)
LIGHT_FILL = PatternFill("solid", fgColor=LIGHT)
INPUT_FILL = PatternFill("solid", fgColor=INPUT_YELLOW)
TOTAL_FILL = PatternFill("solid", fgColor="E0E7FF")

THIN_BORDER = Border(
    left=Side(style="thin", color="D9DEE6"),
    right=Side(style="thin", color="D9DEE6"),
    top=Side(style="thin", color="D9DEE6"),
    bottom=Side(style="thin", color="D9DEE6"),
)

EUR = '€#,##0.00'
EUR_WHOLE = '€#,##0'
NUMBER = '#,##0'
PERCENT = '0.0%'
DATE_FMT = 'yyyy-mm-dd'


def load_rows():
    with CSV_PATH.open(newline="", encoding="utf-8") as handle:
        return list(csv.DictReader(handle))


def order_by_revenue(rows, key):
    """Group labels sorted by total revenue, highest first."""
    totals = defaultdict(float)
    for row in rows:
        totals[row[key]] += float(row["revenue"])
    return sorted(totals, key=lambda name: -totals[name])


def style_header_row(sheet, row, columns):
    for column in range(1, columns + 1):
        cell = sheet.cell(row=row, column=column)
        cell.font = HEADER_FONT
        cell.fill = TEAL_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
        cell.border = THIN_BORDER


def add_breakdown_table(sheet, title, labels, first_row, criteria_column,
                        last_data_row, total_revenue_cell):
    """
    Write a breakdown table (orders / units / revenue / share / avg order)
    starting at first_row. Returns the row after the table's Total row.

    criteria_column is the Sales_Data column letter matched against each
    label, e.g. "D" for category. All figures are live formulas.
    """
    sheet.cell(row=first_row, column=1, value=title).font = SECTION_FONT
    header_row = first_row + 1
    headers = [title.split(" by ")[-1].strip().title() if " by " in title
               else "Group",
               "Orders", "Units", "Revenue", "Share", "Avg order"]
    # The first header reads better as the thing being grouped.
    headers[0] = {"Revenue by category": "Category",
                  "Revenue by store": "Store",
                  "Revenue by month": "Month",
                  "Revenue by salesperson": "Salesperson"}[title]
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=header_row, column=column, value=header)
    style_header_row(sheet, header_row, len(headers))

    data = f"Sales_Data!${criteria_column}$2:${criteria_column}${last_data_row}"
    qty = f"Sales_Data!$G$2:$G${last_data_row}"
    revenue = f"Sales_Data!$I$2:$I${last_data_row}"

    row = header_row + 1
    first_label_row = row
    for label in labels:
        sheet.cell(row=row, column=1, value=label).font = LABEL_FONT
        # COUNTIF: how many orders match this label?
        sheet.cell(row=row, column=2,
                   value=f"=COUNTIF({data},$A{row})").number_format = NUMBER
        # SUMIF: units sold for this label.
        sheet.cell(row=row, column=3,
                   value=f"=SUMIF({data},$A{row},{qty})").number_format = NUMBER
        # SUMIF: revenue for this label.
        sheet.cell(row=row, column=4,
                   value=f"=SUMIF({data},$A{row},{revenue})").number_format = EUR
        # Share of total revenue (points at the KPI cell).
        sheet.cell(row=row, column=5,
                   value=f"=IF({total_revenue_cell}=0,0,"
                         f"D{row}/{total_revenue_cell})").number_format = PERCENT
        # AVERAGEIF: average order value for this label.
        sheet.cell(row=row, column=6,
                   value=f"=AVERAGEIF({data},$A{row},{revenue})"
                   ).number_format = EUR
        for column in range(1, 7):
            cell = sheet.cell(row=row, column=column)
            cell.border = THIN_BORDER
            if column > 1:
                cell.alignment = Alignment(horizontal="right")
            if row % 2 == 0:
                cell.fill = LIGHT_FILL
        row += 1
    last_label_row = row - 1

    # Total row: plain SUMs of the table above (should match the KPIs).
    sheet.cell(row=row, column=1, value="Total").font = LABEL_BOLD
    for column, fmt in [(2, NUMBER), (3, NUMBER), (4, EUR), (5, PERCENT)]:
        letter = get_column_letter(column)
        cell = sheet.cell(row=row, column=column,
                          value=f"=SUM({letter}{first_label_row}:"
                                f"{letter}{last_label_row})")
        cell.number_format = fmt
        cell.font = LABEL_BOLD
    # Overall average order value = total revenue / total orders.
    cell = sheet.cell(row=row, column=6, value=f"=IF(B{row}=0,0,D{row}/B{row})")
    cell.number_format = EUR
    cell.font = LABEL_BOLD
    for column in range(1, 7):
        cell = sheet.cell(row=row, column=column)
        cell.fill = TOTAL_FILL
        cell.border = THIN_BORDER
        if column > 1:
            cell.alignment = Alignment(horizontal="right")

    # Conditional formatting: colour-scale the revenue column and
    # highlight any group contributing more than 20% of revenue.
    sheet.conditional_formatting.add(
        f"D{first_label_row}:D{last_label_row}",
        ColorScaleRule(start_type="min", start_color="F2F4F7",
                       end_type="max", end_color="99F6E4"),
    )
    sheet.conditional_formatting.add(
        f"E{first_label_row}:E{last_label_row}",
        CellIsRule(operator="greaterThan", formula=["0.2"],
                   fill=PatternFill("solid", fgColor="FEF3C7"),
                   font=Font(bold=True, color="92400E")),
    )
    return row + 2  # leave one blank row before the next section


def build_sales_data_sheet(workbook, rows):
    sheet = workbook.create_sheet("Sales_Data")
    sheet.sheet_properties.tabColor = TEAL
    headers = ["Order ID", "Date", "Product", "Category", "Store",
               "Salesperson", "Quantity", "Unit price", "Revenue",
               "Month (helper)"]
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=1, column=column, value=header)
    style_header_row(sheet, 1, len(headers))
    sheet.row_dimensions[1].height = 30

    for index, row in enumerate(rows, start=2):
        year, month, day = (int(part) for part in row["date"].split("-"))
        values = [row["order_id"], date(year, month, day), row["product"],
                  row["category"], row["store"], row["salesperson"],
                  int(row["quantity"]), float(row["unit_price"])]
        for column, value in enumerate(values, start=1):
            sheet.cell(row=index, column=column, value=value)
        # Revenue is a formula, not a typed value: quantity x unit price.
        sheet.cell(row=index, column=9, value=f"=G{index}*H{index}")
        # Helper column turning the date into "2025-01" text so the
        # monthly table can use a simple SUMIF.
        sheet.cell(row=index, column=10,
                   value=f'=TEXT(B{index},"yyyy-mm")')

        sheet.cell(row=index, column=2).number_format = DATE_FMT
        sheet.cell(row=index, column=7).number_format = NUMBER
        sheet.cell(row=index, column=7).alignment = Alignment(horizontal="right")
        sheet.cell(row=index, column=8).number_format = EUR
        sheet.cell(row=index, column=9).number_format = EUR
        sheet.cell(row=index, column=10).alignment = Alignment(horizontal="center")
        for column in range(1, 11):
            cell = sheet.cell(row=index, column=column)
            cell.font = LABEL_FONT
            cell.border = THIN_BORDER
            if index % 2 == 0:
                cell.fill = LIGHT_FILL

    last_row = len(rows) + 1
    sheet.auto_filter.ref = f"A1:J{last_row}"
    sheet.freeze_panes = "A2"
    widths = [12, 12, 20, 16, 14, 14, 10, 12, 12, 15]
    for column, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.print_title_rows = "1:1"
    return last_row


def build_product_lookup_sheet(workbook, rows):
    sheet = workbook.create_sheet("Product_Lookup")
    sheet.sheet_properties.tabColor = AMBER
    sheet.merge_cells("A1:C1")
    title = sheet["A1"]
    title.value = "Product lookup table (used by VLOOKUP on Summary)"
    title.font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    sheet.merge_cells("A2:C2")
    note = sheet["A2"]
    note.value = ("VLOOKUP searches the first column (Product) and returns "
                  "a value from another column in the same row.")
    note.font = NOTE_FONT

    headers = ["Product", "Category", "List price"]
    for column, header in enumerate(headers, start=1):
        sheet.cell(row=3, column=column, value=header)
    style_header_row(sheet, 3, len(headers))

    products = {}
    for row in rows:
        products[row["product"]] = (row["category"], float(row["unit_price"]))
    ordered = sorted(products.items(), key=lambda item: (item[1][0], item[0]))
    for index, (product, (category, price)) in enumerate(ordered, start=4):
        sheet.cell(row=index, column=1, value=product).font = LABEL_FONT
        sheet.cell(row=index, column=2, value=category).font = LABEL_FONT
        price_cell = sheet.cell(row=index, column=3, value=price)
        price_cell.number_format = EUR
        price_cell.font = LABEL_FONT
        for column in range(1, 4):
            cell = sheet.cell(row=index, column=column)
            cell.border = THIN_BORDER
            if index % 2 == 0:
                cell.fill = LIGHT_FILL
    last_row = 3 + len(ordered)
    sheet.auto_filter.ref = f"A3:C{last_row}"
    sheet.freeze_panes = "A4"
    for column, width in enumerate([22, 18, 13], start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width
    return last_row


def build_summary_sheet(workbook, rows, last_data_row, lookup_last_row):
    sheet = workbook.active
    sheet.title = "Summary"
    sheet.sheet_properties.tabColor = NAVY
    for column, width in enumerate([30, 16, 14, 17, 12, 16], start=1):
        sheet.column_dimensions[get_column_letter(column)].width = width

    # Title block.
    sheet.merge_cells("A1:F1")
    title = sheet["A1"]
    title.value = "Retail Sales Dashboard — 2025"
    title.font = TITLE_FONT
    title.fill = NAVY_FILL
    title.alignment = Alignment(vertical="center")
    sheet.row_dimensions[1].height = 28
    sheet.merge_cells("A2:F2")
    subtitle = sheet["A2"]
    subtitle.value = ("Synthetic data (480 made-up orders). Every figure "
                      "below is a live formula linked to the Sales_Data "
                      "sheet — click any number to see its formula.")
    subtitle.font = SUBTITLE_FONT
    subtitle.fill = PatternFill("solid", fgColor=TEAL)
    subtitle.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[2].height = 30

    revenue_range = f"Sales_Data!$I$2:$I${last_data_row}"
    qty_range = f"Sales_Data!$G$2:$G${last_data_row}"
    id_range = f"Sales_Data!$A$2:$A${last_data_row}"
    date_range = f"Sales_Data!$B$2:$B${last_data_row}"

    # Headline KPIs (rows 4-11). Total revenue lives in B5; the tables
    # below reference $B$5 for their Share column.
    sheet.cell(row=4, column=1, value="Headline KPIs").font = SECTION_FONT
    kpis = [
        ("Total revenue", f"=SUM({revenue_range})", EUR),
        ("Total orders", f"=COUNTA({id_range})", NUMBER),
        ("Units sold", f"=SUM({qty_range})", NUMBER),
        ("Average order value", f"=AVERAGE({revenue_range})", EUR),
        ("Average unit price", "=IF(B7=0,0,B5/B7)", EUR),
        ("First order date", f"=MIN({date_range})", DATE_FMT),
        ("Last order date", f"=MAX({date_range})", DATE_FMT),
    ]
    row = 5
    for label, formula, fmt in kpis:
        sheet.cell(row=row, column=1, value=label).font = LABEL_BOLD
        value_cell = sheet.cell(row=row, column=2, value=formula)
        value_cell.number_format = fmt
        value_cell.font = KPI_FONT
        value_cell.alignment = Alignment(horizontal="right")
        for column in (1, 2):
            cell = sheet.cell(row=row, column=column)
            cell.border = THIN_BORDER
            cell.fill = LIGHT_FILL if row % 2 == 1 else PatternFill(
                "solid", fgColor=WHITE)
        row += 1
    sheet.merge_cells(f"C5:F5")
    sheet["C5"] = "← =SUM(Sales_Data!I2:I481)"
    sheet.merge_cells(f"C6:F6")
    sheet["C6"] = "← =COUNTA(Sales_Data!A2:A481)"
    sheet.merge_cells(f"C8:F8")
    sheet["C8"] = "← =AVERAGE(Sales_Data!I2:I481)"
    for note_row in (5, 6, 8):
        sheet.cell(row=note_row, column=3).font = NOTE_FONT

    # Breakdown tables. Criteria columns on Sales_Data:
    # D = Category, E = Store, J = Month helper, F = Salesperson.
    next_row = row + 1  # row 13
    next_row = add_breakdown_table(
        sheet, "Revenue by category", order_by_revenue(rows, "category"),
        next_row, "D", last_data_row, "$B$5")
    next_row = add_breakdown_table(
        sheet, "Revenue by store", order_by_revenue(rows, "store"),
        next_row, "E", last_data_row, "$B$5")
    months = [f"2025-{month:02d}" for month in range(1, 13)]
    next_row = add_breakdown_table(
        sheet, "Revenue by month", months,
        next_row, "J", last_data_row, "$B$5")
    next_row = add_breakdown_table(
        sheet, "Revenue by salesperson", order_by_revenue(rows, "salesperson"),
        next_row, "F", last_data_row, "$B$5")

    # VLOOKUP demo: type (or pick) a product, get its category/price back.
    sheet.cell(row=next_row, column=1,
               value="Product lookup (VLOOKUP demo)").font = SECTION_FONT
    input_row = next_row + 1
    sheet.cell(row=input_row, column=1,
               value="Type a product name:").font = LABEL_BOLD
    sheet.merge_cells(start_row=input_row, start_column=2,
                      end_row=input_row, end_column=3)
    input_cell = sheet.cell(row=input_row, column=2, value="Running Shoes")
    input_cell.font = LABEL_BOLD
    input_cell.fill = INPUT_FILL
    input_cell.border = THIN_BORDER
    input_cell.alignment = Alignment(horizontal="left")
    # Drop-down list of valid products so beginners cannot mistype.
    validation = DataValidation(
        type="list",
        formula1=f"Product_Lookup!$A$4:$A${lookup_last_row}",
        allow_blank=True,
        promptTitle="Pick a product",
        prompt="Choose a product from the list.",
        showDropDown=False,
    )
    sheet.add_data_validation(validation)
    validation.add(input_cell)

    lookup_table = f"Product_Lookup!$A$4:$C${lookup_last_row}"
    product_range = f"Sales_Data!$C$2:$C${last_data_row}"
    demo_rows = [
        ("Category",
         f'=IFERROR(VLOOKUP($B${input_row},{lookup_table},2,FALSE),'
         f'"Product not found")', None),
        ("List price",
         f'=IFERROR(VLOOKUP($B${input_row},{lookup_table},3,FALSE),'
         f'"Product not found")', EUR),
        ("Orders for this product",
         f"=COUNTIF({product_range},$B${input_row})", NUMBER),
        ("Revenue from this product",
         f"=SUMIF({product_range},$B${input_row},{revenue_range})", EUR),
    ]
    row = input_row + 1
    for label, formula, fmt in demo_rows:
        sheet.cell(row=row, column=1, value=label).font = LABEL_FONT
        sheet.merge_cells(start_row=row, start_column=2,
                          end_row=row, end_column=3)
        cell = sheet.cell(row=row, column=2, value=formula)
        cell.font = LABEL_BOLD
        cell.border = THIN_BORDER
        if fmt:
            cell.number_format = fmt
            cell.alignment = Alignment(horizontal="right")
        row += 1
    sheet.merge_cells(start_row=row, start_column=1,
                      end_row=row + 1, end_column=6)
    note = sheet.cell(row=row, column=1)
    note.value = ("Try it: change the yellow cell to another product "
                  "(for example Smart Watch) and watch the category, "
                  "price, orders and revenue update. VLOOKUP's FALSE "
                  "means \"exact match\". In newer Excel, XLOOKUP does "
                  "the same job with a cleaner syntax — see the README.")
    note.font = NOTE_FONT
    note.alignment = Alignment(wrap_text=True, vertical="top")
    sheet.row_dimensions[row].height = 30

    sheet.freeze_panes = "A4"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:2"


def build_how_to_use_sheet(workbook):
    sheet = workbook.create_sheet("How_to_Use")
    sheet.sheet_properties.tabColor = "64748B"
    sheet.column_dimensions["A"].width = 34
    sheet.column_dimensions["B"].width = 88

    sheet.merge_cells("A1:B1")
    title = sheet["A1"]
    title.value = "How to use this workbook"
    title.font = Font(name="Calibri", size=14, bold=True, color=NAVY)

    entries = [
        ("About the data",
         "Synthetic data: 480 made-up retail orders from 2025 across five "
         "Malta store locations. It does not describe a real business."),
        ("Summary sheet",
         "The dashboard. Every number is a live formula — click a cell "
         "and read its formula in the formula bar. Change any value on "
         "Sales_Data and the Summary updates instantly."),
        ("Sales_Data sheet",
         "The raw orders. Use the filter arrows in row 1 to explore "
         "(for example, filter Store = Valletta). Column I (Revenue) is "
         "=Quantity*Unit price and column J turns the date into "
         "\"2025-01\" text with TEXT so monthly totals can use SUMIF."),
        ("Product_Lookup sheet",
         "The product / category / list-price table that VLOOKUP "
         "searches. The product name must be in the first column."),
        ("SUM / COUNTA / AVERAGE",
         "Headline KPIs: =SUM(Sales_Data!I2:I481) adds all revenue, "
         "=COUNTA(...) counts orders, =AVERAGE(...) gives the average "
         "order value. MIN/MAX find the first and last order dates."),
        ("SUMIF",
         "Example: =SUMIF(Sales_Data!$D$2:$D$481,$A15,Sales_Data!$I$2:$I$481) "
         "adds revenue only where the category matches the label in "
         "A15. The $ signs lock the ranges so the formula can be "
         "copied down the table."),
        ("COUNTIF",
         "Same idea as SUMIF but counts matching rows instead of "
         "adding them — used for the Orders column in every table."),
        ("AVERAGEIF",
         "Average revenue for matching rows only — used for the "
         "\"Avg order\" column in every table."),
        ("VLOOKUP",
         "Example: =VLOOKUP($B$58,Product_Lookup!$A$4:$C$23,2,FALSE) finds the "
         "product typed in the yellow cell and returns its category "
         "(column 2) or list price (column 3). FALSE = exact match. "
         "IFERROR around it shows \"Product not found\" instead of #N/A."),
        ("XLOOKUP (newer Excel)",
         "Microsoft 365 Excel also has XLOOKUP, e.g. "
         "=XLOOKUP($B$58,Product_Lookup!A4:A23,Product_Lookup!B4:B23,"
         "\"Product not found\"). This workbook uses VLOOKUP so it "
         "works in older Excel and LibreOffice too."),
        ("Conditional formatting",
         "Revenue columns have a colour scale (darker teal = more "
         "revenue) and any Share above 20% is highlighted amber. "
         "Select a column and open Home > Conditional Formatting to "
         "see the rules."),
        ("Try this",
         "1) Change the yellow product cell on Summary.  2) Edit a "
         "quantity on Sales_Data and watch the KPIs move.  3) Add a "
         "filter on Sales_Data. Undo with Ctrl+Z when you are done."),
    ]
    row = 3
    for label, text in entries:
        label_cell = sheet.cell(row=row, column=1, value=label)
        label_cell.font = LABEL_BOLD
        label_cell.alignment = Alignment(vertical="top", wrap_text=True)
        text_cell = sheet.cell(row=row, column=2, value=text)
        text_cell.font = LABEL_FONT
        text_cell.alignment = Alignment(vertical="top", wrap_text=True)
        sheet.row_dimensions[row].height = 42
        row += 1
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1


def main():
    rows = load_rows()
    workbook = Workbook()
    # Build Sales_Data and Product_Lookup first so Summary formulas can
    # reference their final row numbers, then move Summary to the front.
    last_data_row = build_sales_data_sheet(workbook, rows)
    lookup_last_row = build_product_lookup_sheet(workbook, rows)
    build_summary_sheet(workbook, rows, last_data_row, lookup_last_row)
    build_how_to_use_sheet(workbook)
    # Summary was the workbook's first sheet, so the order is already
    # Summary, Sales_Data, Product_Lookup, How_to_Use.
    workbook.active = workbook["Summary"]
    workbook.save(XLSX_PATH)
    print(f"Wrote {XLSX_PATH.relative_to(PROJECT_ROOT)} "
          f"({len(rows)} orders, sheets: {', '.join(workbook.sheetnames)})")


if __name__ == "__main__":
    main()
