"""Five data-oriented spreadsheet operations. Input workbooks are never edited."""
from collections import OrderedDict
from pathlib import Path
import re
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill

MAX_ROWS = 1_048_576
MAX_COLS = 16_384

def _blank(value):
    return value is None or (isinstance(value, str) and not value.strip())

def _typed(value):
    return (type(value).__name__, value)

def _rowkey(row):
    return tuple(_typed(value) for value in row)

def _open(path):
    if Path(path).suffix.lower() != ".xlsx":
        raise ValueError("Only .xlsx files are supported")
    return load_workbook(path, read_only=True, data_only=False)

def read_table(path, sheet=None):
    """Read one header-first worksheet, rejecting formulas and error cells."""
    book = _open(path)
    try:
        ws = book[sheet] if sheet else book[book.sheetnames[0]]
        if ws.max_row and ws.max_row > MAX_ROWS or ws.max_column and ws.max_column > MAX_COLS:
            raise ValueError("Worksheet exceeds Excel dimensions")
        rows = ws.iter_rows()
        first = next(rows, ())
        headers = [c.value for c in first]
        while headers and _blank(headers[-1]):
            headers.pop()
        if not headers or any(not isinstance(h, str) or not h.strip() for h in headers):
            raise ValueError("First row must contain nonempty text column headers")
        headers = [h.strip() for h in headers]
        if len(headers) != len(set(headers)):
            raise ValueError("Duplicate column headers")
        if any(c.data_type in ("f", "e") for c in first):
            raise ValueError("Formula or error in header")
        data = []
        for i, cells in enumerate(rows, 2):
            if any(c.data_type in ("f", "e") for c in cells):
                raise ValueError(f"Formula/error cell in {ws.title}, row {i}; use a values-only copy")
            vals = [c.value for c in cells]
            if any(not _blank(v) for v in vals[len(headers):]):
                raise ValueError(f"Data beyond headers in row {i}")
            data.append(tuple((vals + [None] * len(headers))[:len(headers)]))
        return tuple(headers), data
    finally:
        book.close()

def _new():
    book = Workbook()
    book.remove(book.active)
    return book

def _sheet_name(book, name):
    name = re.sub(r"[\[\]:*?/\\]", "_", str(name)).strip().strip("'") or "Blank"
    name = name[:31]
    used = {n.casefold() for n in book.sheetnames}
    base = name
    suffix = 2
    while name.casefold() in used:
        tail = f"_{suffix}"
        name = base[:31-len(tail)] + tail
        suffix += 1
    return name

def _table(book, name, headers, rows):
    if len(headers) > MAX_COLS or len(rows) + 1 > MAX_ROWS:
        raise ValueError("Output exceeds Excel row or column limits")
    ws = book.create_sheet(_sheet_name(book, name))
    for i, row in enumerate([headers, *rows], 1):
        for j, value in enumerate(row, 1):
            cell = ws.cell(i, j, value)
            if isinstance(value, str):
                cell.data_type = "s"  # keep literal text literal, including =...
            if i == 1:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="245A73")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    return ws

def _save(book, output, inputs):
    path = Path(output)
    if path.suffix.lower() != ".xlsx":
        raise ValueError("Output must be an .xlsx file")
    if path.resolve() in {Path(p).resolve() for p in inputs}:
        raise ValueError("Output cannot be an input workbook")
    # Exclusive creation also prevents accidental overwrite.
    try:
        handle = path.open("xb")
    except FileExistsError:
        raise ValueError("Output already exists; choose a new filename") from None
    try:
        with handle:
            book.save(handle)
    except Exception:
        path.unlink(missing_ok=True)
        raise
    finally:
        book.close()
    return path

def merge(inputs, output, sheet=None):
    """Append matching tables from multiple workbooks, recording source filename."""
    inputs = list(inputs)
    if len(inputs) < 2:
        raise ValueError("Select at least two input workbooks")
    headers = None
    merged = []
    for path in inputs:
        h, rows = read_table(path, sheet)
        if headers is None:
            headers = h
            if "_source_file" in headers:
                raise ValueError("Reserved column _source_file already exists")
        if h != headers:
            raise ValueError(f"Column mismatch in {Path(path).name}; same order required")
        merged.extend((Path(path).name, *r) for r in rows if not all(_blank(v) for v in r))
    book = _new()
    _table(book, "Merged", ("_source_file", *headers), merged)
    return _save(book, output, inputs)

def split(source, output, column, sheet=None):
    """Split a table into worksheets by distinct category, including blanks."""
    headers, rows = read_table(source, sheet)
    if column not in headers:
        raise ValueError(f"Column not found: {column}")
    index = headers.index(column)
    groups = OrderedDict()
    for row in rows:
        if all(_blank(v) for v in row):
            continue
        value = row[index]
        key = ("blank", None) if _blank(value) else _typed(value)
        groups.setdefault(key, []).append(row)
    book = _new()
    manifest = []
    for (kind, value), group in groups.items():
        ws = _table(book, "Blank" if kind == "blank" else str(value), headers, group)
        manifest.append((kind, value, ws.title, len(group)))
    _table(book, "Split summary", ("category_type", "category", "worksheet", "rows"), manifest)
    return _save(book, output, [source])

def _unique_rows(headers, rows, column):
    if column not in headers:
        raise ValueError(f"Key column not found: {column}")
    index = headers.index(column)
    result = {}
    for row in rows:
        if all(_blank(v) for v in row):
            continue
        if _blank(row[index]):
            raise ValueError("Missing comparison key")
        key = _typed(row[index])
        if key in result:
            raise ValueError(f"Duplicate key: {row[index]}")
        result[key] = row
    return result

def compare(left, right, output, column, sheet=None):
    """Compare two matching tables by unique typed key; report all changed cells."""
    h1, r1 = read_table(left, sheet)
    h2, r2 = read_table(right, sheet)
    if h1 != h2:
        raise ValueError("Column names and order must match")
    a, b = _unique_rows(h1, r1, column), _unique_rows(h2, r2, column)
    changes = []
    for key, old in a.items():
        if key in b:
            for col, v1, v2 in zip(h1, old, b[key]):
                if _typed(v1) != _typed(v2):
                    changes.append((key[1], col, v1, v2))
    only_a = [v for k, v in a.items() if k not in b]
    only_b = [v for k, v in b.items() if k not in a]
    book = _new()
    _table(book, "Summary", ("metric", "count"), [
        ("Left rows", len(a)), ("Right rows", len(b)),
        ("Only left", len(only_a)), ("Only right", len(only_b)),
        ("Changed cells", len(changes))])
    _table(book, "Changed cells", ("key", "column", "left_value", "right_value"), changes)
    _table(book, "Only left", h1, only_a)
    _table(book, "Only right", h1, only_b)
    return _save(book, output, [left, right])

def clean(source, output, sheet=None, deduplicate=False):
    """Trim text, remove blank rows, and optionally remove exact duplicate rows."""
    headers, rows = read_table(source, sheet)
    kept, seen = [], set()
    blanks = duplicates = trimmed = 0
    for row in rows:
        updated = tuple(v.strip() if isinstance(v, str) else v for v in row)
        trimmed += sum(isinstance(v, str) and v != u for v, u in zip(row, updated))
        updated = tuple(None if isinstance(v, str) and not v else v for v in updated)
        if all(_blank(v) for v in updated):
            blanks += 1
            continue
        key = _rowkey(updated)
        if deduplicate and key in seen:
            duplicates += 1
            continue
        seen.add(key)
        kept.append(updated)
    book = _new()
    _table(book, "Cleaned", headers, kept)
    _table(book, "Cleanup summary", ("metric", "count"), [
        ("Original rows", len(rows)), ("Output rows", len(kept)),
        ("Blank rows removed", blanks), ("Duplicate rows removed", duplicates),
        ("Text cells trimmed", trimmed)])
    return _save(book, output, [source])

def inventory(inputs, output):
    """Inventory every worksheet, including hidden tabs, formulas and error cells."""
    inputs = list(inputs)
    if not inputs:
        raise ValueError("Select at least one workbook")
    results = []
    for path in inputs:
        book = _open(path)
        try:
            for ws in book.worksheets:
                populated = formula = errors = data_rows = max_col = 0
                for row in ws.iter_rows():
                    nonempty = [i for i,c in enumerate(row, 1) if c.value is not None]
                    if nonempty:
                        data_rows += 1
                        max_col = max(max_col, nonempty[-1])
                        populated += len(nonempty)
                    formula += sum(c.data_type == "f" for c in row)
                    errors += sum(c.data_type == "e" for c in row)
                results.append((Path(path).name, ws.title, ws.sheet_state, data_rows,
                                max_col, populated, formula, errors))
        finally:
            book.close()
    result = _new()
    _table(result, "Inventory", ("file", "sheet", "visibility", "nonempty_rows",
          "last_populated_column", "populated_cells", "formulas", "errors"), results)
    return _save(result, output, inputs)
