"""Spreadsheets from a spec dict: create, read, edit, describe. openpyxl does the work.

Formulas are plain strings starting with '=' (openpyxl stores them as formulas,
Excel or LibreOffice calculates them when the file opens). Reading returns the
formula text, not a calculated value.
"""

import csv
import os
import re

import openpyxl

CELL_RE = re.compile(r"^[A-Za-z]{1,3}[1-9][0-9]*$")
RANGE_RE = re.compile(r"^[A-Za-z]{1,3}[1-9][0-9]*:[A-Za-z]{1,3}[1-9][0-9]*$")
BAD_TITLE = re.compile(r"[\[\]:*?/\\]")


def _check_xlsx(path, what="output"):
    if not isinstance(path, str) or not path.lower().endswith(".xlsx"):
        raise ValueError(f"{what} has to end in .xlsx, got {path!r}")


def _check_sheet_name(name):
    if not isinstance(name, str) or not name or len(name) > 31:
        raise ValueError(f"sheet name has to be 1-31 characters, got {name!r}")
    if BAD_TITLE.search(name):
        raise ValueError(f"sheet name can't hold [ ] : * ? / or \\, got {name!r}")
    return name


def _check_cell(cell):
    if not isinstance(cell, str) or not CELL_RE.match(cell):
        raise ValueError(f"bad cell ref '{cell}', use e.g. 'B2'")
    return cell.upper()


def _check_value(value):
    if value is None or isinstance(value, (str, bool, int, float)):
        return value
    raise ValueError(f"cell values have to be text, numbers, true/false or empty, got {value!r}")


def _check_rows(rows):
    if not isinstance(rows, list):
        raise ValueError("'rows' has to be a list of rows, e.g. [[\"a\", 1], [\"b\", 2]]")
    for row in rows:
        if not isinstance(row, list):
            raise ValueError(f"every row has to be a list, got {row!r}")
        for v in row:
            _check_value(v)
    return rows


def _write_sheet(ws, rows, freeze=None, widths=None):
    for r, row in enumerate(rows, start=1):
        for c, value in enumerate(row, start=1):
            ws.cell(row=r, column=c, value=value)
    if freeze is not None:
        ws.freeze_panes = _check_cell(freeze)
    for letter, width in (widths or {}).items():
        if not isinstance(letter, str) or not re.fullmatch(r"[A-Za-z]{1,3}", letter):
            raise ValueError(f"bad column letter '{letter}', use e.g. 'A'")
        if not isinstance(width, (int, float)) or width <= 0:
            raise ValueError(f"width for column '{letter}' has to be over 0")
        ws.column_dimensions[letter.upper()].width = width


def _sheet_info(ws):
    return {"name": ws.title, "rows": ws.max_row, "columns": ws.max_column, "dimensions": ws.dimensions}


def _rows_of(ws, cell_range=None):
    if cell_range is not None:
        if not RANGE_RE.match(cell_range):
            raise ValueError(f"bad range '{cell_range}', use e.g. 'A1:C3'")
        cells = ws[cell_range]
    else:
        cells = ws.iter_rows()
    rows = [[c.value for c in row] for row in cells]
    while rows and all(v is None for v in rows[-1]):
        rows.pop()
    return [[v for v in row] for row in rows]


def create_workbook(structure, output):
    """Build an .xlsx from a spec dict. Returns info about the file."""
    _check_xlsx(output)
    if not isinstance(structure, dict) or not isinstance(structure.get("sheets"), list) or not structure["sheets"]:
        raise ValueError("structure needs a non-empty 'sheets' list, e.g. {\"sheets\": [{\"name\": \"Sales\", \"rows\": [[\"a\", 1]]}]}")
    names = []
    for spec in structure["sheets"]:
        if not isinstance(spec, dict):
            raise ValueError("every sheet has to be a dict, e.g. {\"name\": \"Sales\", \"rows\": [[\"a\", 1]]}")
        name = _check_sheet_name(spec.get("name") or f"Sheet{len(names) + 1}")
        if name in names:
            raise ValueError(f"sheet name '{name}' is used twice")
        _check_rows(spec.get("rows") or [])
        names.append(name)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for spec, name in zip(structure["sheets"], names):
        ws = wb.create_sheet(title=name)
        _write_sheet(ws, spec.get("rows") or [], freeze=spec.get("freeze"), widths=spec.get("widths"))
    wb.save(output)
    return {"output": output, "sheets": names, "size_bytes": os.path.getsize(output)}


def list_sheets(path):
    if not os.path.isfile(path):
        raise ValueError(f"can't find '{path}'")
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def read_workbook(path, sheet=None, cell_range=None):
    """Rows of one sheet (or every sheet when sheet is None). Formulas come back as text."""
    if not os.path.isfile(path):
        raise ValueError(f"can't find '{path}'")
    wb = openpyxl.load_workbook(path)
    try:
        if sheet is None:
            return {"sheets": {ws.title: {"rows": _rows_of(ws, cell_range), "dimensions": ws.dimensions} for ws in wb.worksheets}}
        if sheet not in wb.sheetnames:
            raise ValueError(f"no sheet called '{sheet}' in '{path}'. Sheets: {wb.sheetnames}")
        ws = wb[sheet]
        return {"sheet": sheet, "rows": _rows_of(ws, cell_range), "dimensions": ws.dimensions}
    finally:
        wb.close()


def describe(path):
    """File info: size plus one entry per sheet with rows, columns and dimensions."""
    if not os.path.isfile(path):
        raise ValueError(f"can't find '{path}'")
    wb = openpyxl.load_workbook(path)
    try:
        return {"path": path, "size_bytes": os.path.getsize(path), "sheets": [_sheet_info(ws) for ws in wb.worksheets]}
    finally:
        wb.close()


def edit_cell(path, sheet, cell, value):
    """Set one cell (value or '=FORMULA') and save in place."""
    if not os.path.isfile(path):
        raise ValueError(f"can't find '{path}'")
    wb = openpyxl.load_workbook(path)
    if sheet not in wb.sheetnames:
        raise ValueError(f"no sheet called '{sheet}' in '{path}'. Sheets: {wb.sheetnames}")
    wb[sheet][_check_cell(cell)] = _check_value(value)
    wb.save(path)
    wb.close()
    return {"path": path, "sheet": sheet, "cell": cell.upper(), "value": value}


def add_sheet(path, name, rows=None):
    """Add a new sheet (optionally with rows) and save in place."""
    if not os.path.isfile(path):
        raise ValueError(f"can't find '{path}'")
    name = _check_sheet_name(name)
    wb = openpyxl.load_workbook(path)
    if name in wb.sheetnames:
        raise ValueError(f"sheet '{name}' already exists in '{path}'")
    ws = wb.create_sheet(title=name)
    _write_sheet(ws, _check_rows(rows or []))
    names = list(wb.sheetnames)
    wb.save(path)
    wb.close()
    return {"path": path, "sheet": name, "sheets": names}


def _csv_value(text):
    if text == "":
        return None
    try:
        return int(text)
    except ValueError:
        pass
    try:
        return float(text)
    except ValueError:
        return text


def workbook_from_csv(csv_path, output, sheet="Sheet1"):
    """CSV to .xlsx: first row is the header, numbers come back as numbers."""
    if not os.path.isfile(csv_path):
        raise ValueError(f"can't find '{csv_path}'")
    with open(csv_path, newline="", encoding="utf-8") as f:
        rows = [[_csv_value(v) for v in row] for row in csv.reader(f)]
    if not rows:
        raise ValueError(f"'{csv_path}' is empty")
    return create_workbook({"sheets": [{"name": sheet, "rows": rows}]}, output)
