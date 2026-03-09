"""Build an Excel workbook with live formulas for rental property deal analysis."""

import argparse
import json
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side, numbers
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName

# Style constants
BLUE_FONT = Font(color="0000CC", size=11)
BLUE_FONT_BOLD = Font(color="0000CC", size=11, bold=True)
BLACK_FONT = Font(color="000000", size=11)
BLACK_FONT_BOLD = Font(color="000000", size=11, bold=True)
HEADER_FONT = Font(color="FFFFFF", size=11, bold=True)
YELLOW_FILL = PatternFill(start_color="FFFF99", end_color="FFFF99", fill_type="solid")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
GREEN_FILL = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
YELLOW_COND_FILL = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
RED_FILL = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"),
    right=Side(style="thin"),
    top=Side(style="thin"),
    bottom=Side(style="thin"),
)
CURRENCY_FMT = '$#,##0'
PCT_FMT = '0.0%'
NUM_FMT = '0.00'

# Assumptions: (label, named_range, default_value, number_format)
ASSUMPTIONS = [
    ("Vacancy Rate", "vacancy_rate", 0.05, PCT_FMT),
    ("Property Management Fee", "pm_fee", 0.08, PCT_FMT),
    ("Maintenance (% of Price)", "maintenance_pct", 0.01, PCT_FMT),
    ("Insurance (% of Price)", "insurance_pct", 0.005, PCT_FMT),
    ("Property Tax Rate", "property_tax_pct", 0.012, PCT_FMT),
    ("Closing Costs (%)", "closing_costs_pct", 0.03, PCT_FMT),
    ("Down Payment (%)", "down_payment_pct", 0.25, PCT_FMT),
    ("Interest Rate", "interest_rate", 0.07, PCT_FMT),
    ("Loan Term (Years)", "loan_term_years", 30, "0"),
]

PROP_DATA_HEADERS = [
    "Address", "Asking Price", "Beds", "Baths", "Sqft",
    "Monthly Rent Estimate", "Property Type", "Listing URL", "Notes",
]

ANALYSIS_HEADERS = [
    "Address", "Asking Price", "Monthly Rent", "Gross Annual Rent",
    "Vacancy Loss", "Effective Gross Income", "Property Tax", "Insurance",
    "Maintenance", "PM Fee", "Total Operating Expenses", "NOI",
    "Cap Rate", "Price per Sqft", "Loan Amount", "Monthly Mortgage",
    "Annual Debt Service", "Cash Flow After DS", "Cash on Cash Return",
    "DSCR", "GRM",
]


def _auto_fit_columns(ws, min_width=10, max_width=40):
    """Set column widths based on content length."""
    for col_cells in ws.columns:
        col_letter = get_column_letter(col_cells[0].column)
        max_len = min_width
        for cell in col_cells:
            val = str(cell.value or "")
            max_len = max(max_len, len(val) + 2)
        ws.column_dimensions[col_letter].width = min(max_len, max_width)


def _apply_header_style(ws, num_cols):
    """Style the header row."""
    for col in range(1, num_cols + 1):
        cell = ws.cell(row=1, column=col)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN_BORDER


def build_assumptions_sheet(wb: Workbook):
    """Create the Assumptions sheet with named ranges."""
    ws = wb.active
    ws.title = "Assumptions"

    ws.cell(row=1, column=1, value="Assumption").font = BLACK_FONT_BOLD
    ws.cell(row=1, column=2, value="Value").font = BLACK_FONT_BOLD
    ws.cell(row=1, column=1).fill = HEADER_FILL
    ws.cell(row=1, column=2).fill = HEADER_FILL
    ws.cell(row=1, column=1).font = HEADER_FONT
    ws.cell(row=1, column=2).font = HEADER_FONT

    for i, (label, name, default, fmt) in enumerate(ASSUMPTIONS, start=2):
        label_cell = ws.cell(row=i, column=1, value=label)
        label_cell.font = BLACK_FONT_BOLD
        label_cell.border = THIN_BORDER

        value_cell = ws.cell(row=i, column=2, value=default)
        value_cell.font = BLUE_FONT
        value_cell.fill = YELLOW_FILL
        value_cell.number_format = fmt
        value_cell.border = THIN_BORDER
        value_cell.alignment = Alignment(horizontal="center")

        defn = DefinedName(name, attr_text=f"Assumptions!$B${i}")
        wb.defined_names.add(defn)

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 15
    ws.freeze_panes = "A2"


def build_property_data_sheet(wb: Workbook, properties: list[dict]):
    """Create the Property Data sheet populated from scraped data."""
    ws = wb.create_sheet("Property Data")

    for col, header in enumerate(PROP_DATA_HEADERS, start=1):
        ws.cell(row=1, column=col, value=header)
    _apply_header_style(ws, len(PROP_DATA_HEADERS))

    for row_idx, prop in enumerate(properties, start=2):
        cells = [
            (1, prop.get("address", ""), None, BLACK_FONT),
            (2, prop.get("price"), CURRENCY_FMT, BLUE_FONT),
            (3, prop.get("beds"), "0", BLUE_FONT),
            (4, prop.get("baths"), "0.0", BLUE_FONT),
            (5, prop.get("sqft"), "#,##0", BLUE_FONT),
            (6, prop.get("rent_estimate"), CURRENCY_FMT, BLUE_FONT),
            (7, prop.get("property_type", ""), None, BLACK_FONT),
            (8, prop.get("url", ""), None, BLACK_FONT),
            (9, "", None, BLUE_FONT),  # Notes column
        ]
        for col, value, fmt, font in cells:
            cell = ws.cell(row=row_idx, column=col, value=value)
            cell.font = font
            cell.border = THIN_BORDER
            if fmt:
                cell.number_format = fmt
            if col in (2, 3, 4, 5, 6, 9):  # editable columns
                cell.fill = YELLOW_FILL

    ws.auto_filter.ref = f"A1:{get_column_letter(len(PROP_DATA_HEADERS))}{len(properties) + 1}"
    ws.freeze_panes = "A2"
    _auto_fit_columns(ws)


def _analysis_formulas(row: int) -> list[tuple[str, str]]:
    """Return (formula, number_format) pairs for one Analysis row."""
    r = row
    return [
        # A: Address
        (f"='Property Data'!A{r}", None),
        # B: Asking Price
        (f"='Property Data'!B{r}", CURRENCY_FMT),
        # C: Monthly Rent
        (f"='Property Data'!F{r}", CURRENCY_FMT),
        # D: Gross Annual Rent
        (f"=C{r}*12", CURRENCY_FMT),
        # E: Vacancy Loss
        (f"=D{r}*vacancy_rate", CURRENCY_FMT),
        # F: EGI
        (f"=D{r}-E{r}", CURRENCY_FMT),
        # G: Property Tax
        (f"=B{r}*property_tax_pct", CURRENCY_FMT),
        # H: Insurance
        (f"=B{r}*insurance_pct", CURRENCY_FMT),
        # I: Maintenance
        (f"=B{r}*maintenance_pct", CURRENCY_FMT),
        # J: PM Fee
        (f"=F{r}*pm_fee", CURRENCY_FMT),
        # K: Total OpEx
        (f"=SUM(G{r}:J{r})", CURRENCY_FMT),
        # L: NOI
        (f"=F{r}-K{r}", CURRENCY_FMT),
        # M: Cap Rate
        (f"=IF(B{r}>0,L{r}/B{r},0)", PCT_FMT),
        # N: Price per Sqft
        (f"=IF('Property Data'!E{r}>0,B{r}/'Property Data'!E{r},0)", CURRENCY_FMT),
        # O: Loan Amount
        (f"=B{r}*(1-down_payment_pct)", CURRENCY_FMT),
        # P: Monthly Mortgage (PMT)
        (f"=IF(O{r}>0,-PMT(interest_rate/12,loan_term_years*12,O{r}),0)", CURRENCY_FMT),
        # Q: Annual Debt Service
        (f"=P{r}*12", CURRENCY_FMT),
        # R: Cash Flow After Debt Service
        (f"=L{r}-Q{r}", CURRENCY_FMT),
        # S: Cash on Cash Return
        (f"=IF((B{r}*down_payment_pct+B{r}*closing_costs_pct)>0,R{r}/(B{r}*down_payment_pct+B{r}*closing_costs_pct),0)", PCT_FMT),
        # T: DSCR
        (f"=IF(Q{r}>0,L{r}/Q{r},0)", NUM_FMT),
        # U: GRM
        (f"=IF(D{r}>0,B{r}/D{r},0)", NUM_FMT),
    ]


def build_analysis_sheet(wb: Workbook, num_properties: int):
    """Create the Analysis sheet with live Excel formulas."""
    ws = wb.create_sheet("Analysis")

    for col, header in enumerate(ANALYSIS_HEADERS, start=1):
        ws.cell(row=1, column=col, value=header)
    _apply_header_style(ws, len(ANALYSIS_HEADERS))

    for row_idx in range(2, num_properties + 2):
        formulas = _analysis_formulas(row_idx)
        for col, (formula, fmt) in enumerate(formulas, start=1):
            cell = ws.cell(row=row_idx, column=col, value=formula)
            cell.font = BLACK_FONT
            cell.border = THIN_BORDER
            if fmt:
                cell.number_format = fmt

    last_row = num_properties + 1
    if last_row >= 2:
        # Cap Rate conditional formatting (column M)
        cap_range = f"M2:M{last_row}"
        ws.conditional_formatting.add(
            cap_range,
            CellIsRule(
                operator="greaterThan",
                formula=["0.07"],
                fill=GREEN_FILL,
            ),
        )
        ws.conditional_formatting.add(
            cap_range,
            CellIsRule(
                operator="between",
                formula=["0.05", "0.07"],
                fill=YELLOW_COND_FILL,
            ),
        )
        ws.conditional_formatting.add(
            cap_range,
            CellIsRule(
                operator="lessThan",
                formula=["0.05"],
                fill=RED_FILL,
            ),
        )

    ws.auto_filter.ref = f"A1:{get_column_letter(len(ANALYSIS_HEADERS))}{last_row}"
    ws.freeze_panes = "A2"
    _auto_fit_columns(ws, min_width=12)


def _rough_cap_rate(prop: dict) -> float:
    """Estimate cap rate in Python for pre-sorting. Not used in Excel."""
    price = prop.get("price") or 0
    rent = prop.get("rent_estimate") or 0
    if price <= 0 or rent <= 0:
        return 0
    gross_rent = rent * 12
    egi = gross_rent * 0.95  # 5% vacancy
    opex = price * (0.012 + 0.005 + 0.01) + egi * 0.08
    noi = egi - opex
    return noi / price


def build_workbook(data_path: str, output_path: str = "deal_analysis.xlsx"):
    """Build the complete Excel workbook from scraped data."""
    path = Path(data_path)
    if not path.exists():
        print(f"ERROR: Data file not found: {data_path}")
        print("Run the scraper first or provide a --csv file.")
        sys.exit(1)

    with open(path) as f:
        properties = json.load(f)

    if not properties:
        print("ERROR: No properties found in data file.")
        sys.exit(1)

    # Pre-sort by estimated cap rate descending
    properties.sort(key=_rough_cap_rate, reverse=True)

    print(f"Building workbook with {len(properties)} properties...")

    wb = Workbook()
    build_assumptions_sheet(wb)
    build_property_data_sheet(wb, properties)
    build_analysis_sheet(wb, len(properties))

    wb.save(output_path)
    print(f"Workbook saved: {output_path}")
    print("Open in Excel to see live formula calculations.")

    # Try COM recalc on Windows
    _try_recalc(output_path)


def _try_recalc(filepath: str):
    """Attempt to recalculate formulas via Excel COM automation."""
    try:
        import subprocess
        result = subprocess.run(
            [sys.executable, "scripts/recalc.py", filepath],
            capture_output=True,
            text=True,
            timeout=30,
        )
        if result.returncode == 0:
            print(result.stdout.strip())
        # Silently skip if recalc fails (pywin32 not installed, Excel not available, etc.)
    except Exception:
        pass


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Build Deal Analysis Workbook")
    parser.add_argument("data_file", help="Path to scraped_data.json")
    parser.add_argument("--output", default="deal_analysis.xlsx", help="Output xlsx file")
    args = parser.parse_args()
    build_workbook(args.data_file, args.output)
