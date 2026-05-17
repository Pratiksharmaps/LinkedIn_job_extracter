"""
reformat_excel.py
─────────────────
Cleans and reformats the existing hiring_data.xlsx in-place:
  - Strips markdown links from email cells → raw email address
  - Adds missing columns (Poster Name) if not present
  - Reorders columns to the canonical order
  - Applies full professional formatting:
      · Dark navy header row with white bold text
      · Alternating row shading (light blue / white)
      · Colour-coded columns (contact fields highlighted)
      · Auto row-height based on content
      · Thin cell borders throughout
      · Frozen header row + auto-filter dropdowns
      · Proper column widths
"""

import re
import os
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

EXCEL_FILE = "hiring_data.xlsx"

COLUMNS = [
    "Company Name",
    "Poster Name",
    "Position",
    "Required Experience",
    "Hiring Location",
    "Budget / Salary",
    "HR Name",
    "HR Email",
    "HR Phone",
    "Skills Required",
    "Company Info",
    "Other Useful Info",
    "Raw LLM Output",
    "Source File",
]

COL_WIDTHS = {
    "Company Name":        24,
    "Poster Name":         22,
    "Position":            28,
    "Required Experience": 20,
    "Hiring Location":     20,
    "Budget / Salary":     22,
    "HR Name":             22,
    "HR Email":            34,
    "HR Phone":            18,
    "Skills Required":     40,
    "Company Info":        40,
    "Other Useful Info":   40,
    "Raw LLM Output":      50,
    "Source File":         38,
}

# Columns that get a subtle green tint to highlight contact info
CONTACT_COLS = {"HR Name", "HR Email", "HR Phone"}

# Budget column gets a gold tint
BUDGET_COLS = {"Budget / Salary"}

# ─── Data Cleaning ────────────────────────────────────────────────────────────

def extract_email_from_markdown(cell_value):
    """Convert '[foo@bar.com](mailto:foo@bar.com)' → 'foo@bar.com'"""
    if not isinstance(cell_value, str):
        return cell_value
    # Match markdown link pattern [text](url)
    md_link = re.findall(r'\[([^\]]+)\]\(mailto:([^)]+)\)', cell_value)
    if md_link:
        # Return just the email addresses found, comma separated
        emails = [m[1].strip() for m in md_link]
        return ", ".join(emails)
    # Also strip plain brackets around emails
    cell_value = re.sub(r'[<>()\[\]]', '', cell_value)
    return cell_value.strip()


def clean_phone(cell_value):
    if not isinstance(cell_value, str):
        return cell_value
    return re.sub(r'[<>()\[\]]', '', cell_value).strip()


def clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    # Add missing columns with empty values
    for col in COLUMNS:
        if col not in df.columns:
            df[col] = None

    # Clean email and phone columns
    df["HR Email"] = df["HR Email"].apply(extract_email_from_markdown)
    df["HR Phone"] = df["HR Phone"].apply(clean_phone)

    # Replace NaN with empty string for display
    df = df.fillna("")

    # Reorder to canonical column order
    df = df[COLUMNS]
    return df


# ─── Excel Formatting ─────────────────────────────────────────────────────────

def make_border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)


THIN = make_border("thin")
MEDIUM = make_border("medium")

# Colour palette
HEADER_BG   = "1F3864"   # dark navy
HEADER_FG   = "FFFFFF"   # white
EVEN_ROW    = "E8F0FE"   # soft blue
ODD_ROW     = "FFFFFF"   # white
CONTACT_BG  = "E6F4EA"   # soft green tint for contact columns
CONTACT_HDR = "1A6B3C"   # dark green header for contact columns
BUDGET_BG   = "FFF8E1"   # soft gold tint for budget column
BUDGET_HDR  = "7B5800"   # dark gold header for budget column


def apply_formatting(ws, num_data_rows: int, col_names: list):
    num_cols = len(col_names)
    col_name_to_idx = {name: idx + 1 for idx, name in enumerate(col_names)}

    # ── Header row ────────────────────────────────────────────────────────────
    for col_idx, col_name in enumerate(col_names, 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.value = col_name

        is_contact = col_name in CONTACT_COLS
        is_budget  = col_name in BUDGET_COLS
        bg = CONTACT_HDR if is_contact else (BUDGET_HDR if is_budget else HEADER_BG)

        cell.fill      = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        cell.font      = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        cell.border    = THIN
        cell.alignment = Alignment(
            horizontal="center", vertical="center",
            wrap_text=True
        )
    ws.row_dimensions[1].height = 32

    # ── Data rows ─────────────────────────────────────────────────────────────
    for row_idx in range(2, num_data_rows + 2):
        is_even = row_idx % 2 == 0
        default_bg = EVEN_ROW if is_even else ODD_ROW

        for col_idx, col_name in enumerate(col_names, 1):
            cell = ws.cell(row=row_idx, column=col_idx)

            # Contact columns → green tint; Budget → gold tint
            if col_name in CONTACT_COLS:
                bg = "D6EDD9" if is_even else CONTACT_BG
            elif col_name in BUDGET_COLS:
                bg = "FFF0C2" if is_even else BUDGET_BG
            else:
                bg = default_bg

            cell.fill      = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
            cell.font      = Font(name="Calibri", size=10)
            cell.border    = THIN
            cell.alignment = Alignment(vertical="top", wrap_text=True)

        # Auto row height (estimate by content length in longest cell)
        max_lines = 1
        for col_idx in range(1, num_cols + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            lines = max(1, len(val) // 40 + val.count("\n") + 1)
            max_lines = max(max_lines, lines)
        ws.row_dimensions[row_idx].height = min(max_lines * 15, 80)

    # ── Column widths ─────────────────────────────────────────────────────────
    for col_idx, col_name in enumerate(col_names, 1):
        ws.column_dimensions[get_column_letter(col_idx)].width = COL_WIDTHS.get(col_name, 22)

    # ── Freeze pane + auto-filter ─────────────────────────────────────────────
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    # ── Excel Table (named range with built-in style) ─────────────────────────
    last_col_letter = get_column_letter(num_cols)
    last_row = num_data_rows + 1
    table_ref = f"A1:{last_col_letter}{last_row}"
    table = Table(displayName="HiringData", ref=table_ref)
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False,
    )
    # Remove existing tables to avoid conflict
    ws._tables.clear()
    ws.add_table(table)


# ─── Main ─────────────────────────────────────────────────────────────────────

def main():
    if not os.path.exists(EXCEL_FILE):
        print(f"File not found: {EXCEL_FILE}")
        return

    print(f"Reading {EXCEL_FILE} ...")
    df = pd.read_excel(EXCEL_FILE)
    print(f"  {len(df)} rows, {len(df.columns)} columns found.")

    print("Cleaning data ...")
    df = clean_dataframe(df)

    print("Writing cleaned data back ...")
    # Write fresh sheet with openpyxl
    with pd.ExcelWriter(EXCEL_FILE, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Hiring Data")

    print("Applying formatting ...")
    wb = load_workbook(EXCEL_FILE)
    ws = wb.active
    ws.title = "Hiring Data"

    apply_formatting(ws, num_data_rows=len(df), col_names=COLUMNS)
    wb.save(EXCEL_FILE)

    print(f"\nDone! File saved: {EXCEL_FILE}")
    print(f"  Rows    : {len(df)}")
    print(f"  Columns : {len(COLUMNS)}")
    print(f"  Emails cleaned, columns reordered, formatting applied.")


if __name__ == "__main__":
    main()
