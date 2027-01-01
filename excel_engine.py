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


def normalize_type_value(value):
    """
    Collapse the different ways the same invitation-type value can show up
    in Excel (1, 1.0, "1", " 1 ") into one canonical form, so a mapping
    configured against one doesn't silently miss rows written as another.
    Whole-number floats become ints; numeric-looking strings are converted
    to the same int/float a number cell would give (so "1" and 1 match);
    non-numeric strings (e.g. a named type like "Gold-Family") are kept as
    trimmed strings. None stays None (caller treats that as "not set").
    """
    if value is None:
        return None
    if isinstance(value, bool):
        return value  # guard: bool is a subclass of int in Python, keep it as-is
    if isinstance(value, float):
        return int(value) if value.is_integer() else value
    if isinstance(value, str):
        stripped = value.strip()
        if stripped == "":
            return None
        try:
            f = float(stripped)
            return int(f) if f.is_integer() else f
        except ValueError:
            return stripped
    return value


def read_rows(xlsx_path, sheet_name, data_start_row, name_col, type_col):
    """
    Read (name, invitation_type) pairs starting at data_start_row.
    name_col / type_col are 1-indexed column numbers.
    Rows where both name and type are empty are skipped (blank spacer rows).
    Invitation type values are normalized (see normalize_type_value) so
    "1", 1 and 1.0 in different rows are treated as the same type.
    Returns a list of dicts:
        {"row": excel_row_number, "name": str, "type": normalized value,
         "raw_type": value exactly as Excel had it}
    """
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    try:
        ws = wb[sheet_name]
        rows = []
        for r in range(data_start_row, ws.max_row + 1):
            name = ws.cell(row=r, column=name_col).value
            raw_typ = ws.cell(row=r, column=type_col).value
            typ = normalize_type_value(raw_typ)
            if (name is None or str(name).strip() == "") and typ is None:
                continue
            if name is None or str(name).strip() == "":
                # Has a type but no name — malformed row, keep it so the
                # GUI can flag it rather than silently skipping a guest.
                name = ""
            rows.append({"row": r, "name": str(name).strip(),
                         "type": typ, "raw_type": raw_typ})
        return rows
    finally:
        wb.close()


def unique_types(rows):
    """
    Distinct normalized invitation-type values present in the parsed rows,
    in first-seen order. None (blank type) is deliberately excluded here —
    use rows_missing_type() to find those; they need a different kind of
    fix (fill in the sheet) than an unmapped-type does (configure a mapping).
    """
    seen = []
    for r in rows:
        t = r["type"]
        if t is not None and t not in seen:
            seen.append(t)
    return seen


def rows_missing_name(rows):
    """Rows that have an invitation type but no guest name — can't generate these."""
    return [r for r in rows if not r["name"]]


def rows_missing_type(rows):
    """Rows that have a guest name but no invitation type — can't generate these either."""
    return [r for r in rows if r["name"] and r["type"] is None]


def duplicate_names(rows):
    """
    Names (case/whitespace-insensitive) that appear on more than one row.
    Returns {normalized_name: [row_numbers]} for every name used 2+ times.
    These aren't errors — they just all resolve to the same output filename
    base, so the user should know which ones will get a (2), (3) suffix.
    """
    seen = {}
    for r in rows:
        if not r["name"]:
            continue
        key = " ".join(r["name"].split()).lower()
        seen.setdefault(key, []).append(r["row"])
    return {k: v for k, v in seen.items() if len(v) > 1}
