"""
excel_engine.py
Generic Excel reading helpers so the tool works regardless of which row
the headers sit on, or which columns Name / Invitation Type happen to be.
"""

import openpyxl
from openpyxl.utils import get_column_letter


def list_sheets(xlsx_path):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


def read_header_cells(xlsx_path, sheet_name, header_row):
    """
    Return a list of (col_index, col_letter, value) for every non-empty
    cell in `header_row` on `sheet_name`. Used to populate the "which
    column is Name / Invitation Type" dropdowns in the GUI.
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb[sheet_name]
        out = []
        for col in range(1, ws.max_column + 1):
            val = ws.cell(row=header_row, column=col).value
            if val is not None and str(val).strip() != "":
                out.append((col, get_column_letter(col), str(val).strip()))
        return out
    finally:
        wb.close()


def read_rows(xlsx_path, sheet_name, data_start_row, name_col, type_col):
    """
    Read (name, invitation_type) pairs starting at data_start_row.
    name_col / type_col are 1-indexed column numbers.
    Rows where both name and type are empty are skipped (blank spacer rows).
    Returns a list of dicts: {"row": excel_row_number, "name": str, "type": value}
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb[sheet_name]
        rows = []
        for r in range(data_start_row, ws.max_row + 1):
            name = ws.cell(row=r, column=name_col).value
            typ = ws.cell(row=r, column=type_col).value
            if (name is None or str(name).strip() == "") and typ is None:
                continue
            if name is None or str(name).strip() == "":
                # Has a type but no name — malformed row, keep it so the
                # GUI can flag it rather than silently skipping a guest.
                name = ""
            rows.append({"row": r, "name": str(name).strip(), "type": typ})
        return rows
    finally:
        wb.close()


def unique_types(rows):
    """Distinct invitation-type values present in the parsed rows, in first-seen order."""
    seen = []
    for r in rows:
        t = r["type"]
        if t is not None and t not in seen:
            seen.append(t)
    return seen
