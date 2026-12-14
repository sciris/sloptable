"""
Read and edit one sheet of an Excel workbook in place, for serve.py. Needs openpyxl.

The browser works with a grid of strings, so read() turns cells into text. write() compares the
edited grid with the file and only touches cells that changed, which keeps formatting, formulas,
and the other sheets. Anything that could quietly corrupt the workbook raises ValueError instead:

  - Formula cells cannot be changed. A saved file has no calculated values until Excel next
    recalculates it, so until then they show the formula itself.
  - Rows and columns can always be added at the end, but not inserted or deleted elsewhere if the
    workbook has formulas or the sheet has merged cells, because openpyxl does not adjust those.
"""

import copy
import datetime as dt
import io
import re
import warnings
import zipfile

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles.numbers import is_date_format
from openpyxl.utils import get_column_letter, range_boundaries

NUMBER = re.compile(r'-?(0|[1-9]\d{0,14})(\.\d+)?([eE][-+]?\d+)?')
DATE = re.compile(r'(\d{1,2})/(\d{1,2})/(\d{4})(?: (\d{1,2}):(\d{2})(?::(\d{2}))?)?')
ISO = re.compile(r'(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?')


def sheet_names(path):
    """The names of the worksheets, with the one Excel would open on first."""
    wb = openpyxl.load_workbook(path, read_only=True)
    names = [ws.title for ws in wb.worksheets]
    active = wb.active.title if wb.active is not None else None
    wb.close()
    return sorted(names, key=lambda n: n != active)


# ---- cells as text ----

def is_formula(cell):
    return cell.data_type == 'f'


def formula_text(cell):
    return cell.value if isinstance(cell.value, str) else getattr(cell.value, 'text', None) or '=…'  # array formulas


def to_text(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float) and v.is_integer() and abs(v) < 1e15:
        return str(int(v))
    if isinstance(v, dt.datetime):
        time = '' if v.time() == dt.time(0) else ' %d:%02d' % (v.hour, v.minute) + (':%02d' % v.second if v.second else '')
        return '%d/%d/%d%s' % (v.month, v.day, v.year, time)
    if isinstance(v, dt.date):
        return '%d/%d/%d' % (v.month, v.day, v.year)
    return str(v)


def from_text(s):
    """What Excel would make of some typed text: a number, date, TRUE/FALSE, or the text itself."""
    t = s.strip()
    if not t:
        return None
    if NUMBER.fullmatch(t):
        return float(t) if re.search('[.eE]', t) else int(t)
    m = re.fullmatch(r'(-?)(\$?)((?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?)(%?)', t)
    if m and (m[2] or m[4] or ',' in t):  # $5, 25%, 1,200
        n = float(m[3].replace(',', '')) * (-1 if m[1] else 1)
        return n / 100 if m[4] else n
    if t.upper() in ('TRUE', 'FALSE'):
        return t.upper() == 'TRUE'
    for pattern, order in ((DATE, (2, 0, 1)), (ISO, (0, 1, 2))):
        m = pattern.fullmatch(t)
        if m:
            g = m.groups()
            try:
                return dt.datetime(*(int(g[i]) for i in order), *(int(x or 0) for x in g[3:]))
            except ValueError:
                return s  # such as 31 February
    return s


# ---- reading ----

def load(path):
    return openpyxl.load_workbook(path, rich_text=True, keep_vba=path.lower().endswith('.xlsm'))


def grid(wb, values, sheet):
    """The sheet as rows of text without trailing blanks, and the cells that cannot be edited."""
    ws, vs = wb[sheet], values[sheet]
    rows, locked = [], []
    for r, row in enumerate(ws.iter_rows()):
        out = []
        for c, cell in enumerate(row):
            v = cell.value
            if is_formula(cell):
                v = vs.cell(r + 1, c + 1).value
                v = formula_text(cell) if v is None else v
                locked.append((r, c))
            elif isinstance(cell, MergedCell):
                locked.append((r, c))
            out.append(to_text(v))
        rows.append(out)
    used = {(r, c) for r, row in enumerate(rows) for c, v in enumerate(row) if v}
    height, width = (max((x[i] for x in used), default=-1) + 1 for i in (0, 1))
    return [row[:width] for row in rows[:height]], [x for x in locked if x[0] < height and x[1] < width]


def why_fixed(wb, sheet):
    """Why rows and columns cannot be inserted or deleted, or None if they can."""
    if wb[sheet].merged_cells.ranges:
        return 'this sheet has merged cells'
    if any(is_formula(cell) for ws in wb.worksheets for row in ws.iter_rows() for cell in row):
        return 'this workbook has formulas'
    return None


def what_is_lost(path, caught):
    """Features in the file that openpyxl would drop on saving."""
    lost = set()
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if 'slicer' in name:
                lost.add('slicers')
            elif 'threadedComment' in name:
                lost.add('comment threads')
            elif re.match(r'xl/drawings/drawing\d+\.xml', name) and re.search(rb'<xdr:(sp|cxnSp|grpSp)\b', z.read(name)):
                lost.add('shapes')
            elif name.startswith('xl/worksheets/sheet') and b'sparklineGroup' in z.read(name):
                lost.add('sparklines')
    for w in caught:
        m = re.match(r'(Data Validation|Conditional Formatting) extension', str(w.message))
        if m:
            lost.add('some %s rules' % m[1].lower())
    return sorted(lost)


def read(path, sheet):
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter('always')
        wb = load(path)
        rows, locked = grid(wb, openpyxl.load_workbook(path, data_only=True), sheet)
    return {'rows': rows, 'locked': locked, 'fixed': why_fixed(wb, sheet), 'lost': what_is_lost(path, caught)}


# ---- writing ----

def origins(old, n):
    """Where each of n rows (or columns) was in the file, with None for new ones; order must be kept."""
    out, last = [], -1
    for i in (old or range(n)):
        ok = isinstance(i, int) and i > last
        out.append(i if ok else None)
        last = i if ok else last
    return out


def reshape(ws, src, before, rows=True):
    """Delete and insert rows (or columns) so that position i holds what was at src[i]."""
    delete, insert = (ws.delete_rows, ws.insert_rows) if rows else (ws.delete_cols, ws.insert_cols)
    dims = ws.row_dimensions if rows else ws.column_dimensions
    name = (lambda i: i + 1) if rows else (lambda i: get_column_letter(i + 1))
    sizes = {i: (dims[name(i)].height if rows else dims[name(i)].width) for i in range(before) if name(i) in dims}
    kept = {i for i in src if i is not None}
    for i in reversed(range(before)):
        if i not in kept:
            delete(i + 1)
    last = max((p for p, i in enumerate(src) if i is not None), default=-1)
    for p, i in enumerate(src):
        if i is None:
            if p < last:
                insert(p + 1)
            copy_style(ws, p, rows)
    for p, i in enumerate(src):  # openpyxl leaves row heights and column widths where they were
        size = sizes.get(i)
        if size is not None or name(p) in dims:
            setattr(dims[name(p)], 'height' if rows else 'width', size if rows or size else 13)


def copy_style(ws, p, rows):
    """Format a new row like the one above it (or the one below, under the header)."""
    n = p - 1 if p > (1 if rows else 0) else p + 1
    for k in range(1, (ws.max_column if rows else ws.max_row) + 1):
        a, b = ((n + 1, k), (p + 1, k)) if rows else ((k, n + 1), (k, p + 1))
        if a in ws._cells and ws._cells[a].has_style:
            ws.cell(*b)._style = copy.copy(ws._cells[a]._style)


def move_range(ref, src, before):
    """A table's or filter's range after its rows have moved."""
    c1, r1, c2, r2 = range_boundaries(ref)
    at = {i: p for p, i in enumerate(src) if i is not None}
    if r1 - 1 not in at:
        raise ValueError('the header row of a table cannot be deleted')
    inside = [at[i] for i in range(r1 - 1, r2) if i in at]
    end = len(src) if r2 >= before else max(inside) + 1  # grows with rows added just below it
    return '%s%d:%s%d' % (get_column_letter(c1), at[r1 - 1] + 1, get_column_letter(c2), max(end, at[r1 - 1] + 2))


def create(rows):
    """A new workbook holding the rows, as bytes. Numbers and dates become real ones; formulas stay as text."""
    wb = openpyxl.Workbook()
    ws = wb.active
    for r, row in enumerate(rows, 1):
        for c, text in enumerate(row, 1):
            cell = ws.cell(r, c)
            cell.value = text if r == 1 else from_text(text)
            if isinstance(cell.value, dt.datetime):
                cell.number_format = ('yyyy-mm-dd' if re.match(r'\s*\d{4}-', text) else 'm/d/yyyy') + ('' if cell.value.time() == dt.time(0) else ' h:mm')
            elif isinstance(cell.value, float) and text.strip().endswith('%'):
                cell.number_format = '0.##%'
            elif is_formula(cell):
                cell.data_type = 's'
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def write(path, sheet, rows, row_src=None, col_src=None):
    """
    The workbook with the sheet changed to match rows, as bytes.

    row_src and col_src give the position in the file that each row and column came from, or
    None for a new one; without them, every row and column is taken to be where it was.
    """
    with warnings.catch_warnings():
        warnings.simplefilter('ignore')
        wb = load(path)
        old, locked = grid(wb, openpyxl.load_workbook(path, data_only=True), sheet)
    ws = wb[sheet]
    height, width = len(old), len(old[0]) if old else 0
    row_src = origins(row_src, len(rows))
    col_src = origins(col_src, max(map(len, rows), default=0))
    row_src = [i if i is not None and i < height else None for i in row_src]
    col_src = [i if i is not None and i < width else None for i in col_src]

    moved_rows = row_src[:height] != list(range(height))
    moved_cols = col_src[:width] != list(range(width))
    if height and (moved_rows or moved_cols):
        reason = why_fixed(wb, sheet)
        if reason:
            raise ValueError('rows and columns cannot be inserted or deleted, because %s' % reason)
        if moved_cols and ws.tables:
            raise ValueError('columns cannot be inserted or deleted, because this sheet has an Excel table')
    if height and row_src != list(range(height)):
        for table in ws.tables.values():
            grows = not table.totalsRowCount
            table.ref = move_range(table.ref, row_src, height if grows else float('inf'))
            if table.autoFilter:
                table.autoFilter.ref = table.ref if grows else move_range(table.autoFilter.ref, row_src, float('inf'))
        if ws.auto_filter.ref:
            ws.auto_filter.ref = move_range(ws.auto_filter.ref, row_src, height)
        reshape(ws, row_src, height)
    if width and col_src != list(range(width)):
        reshape(ws, col_src, width, rows=False)

    locked = set(locked)
    for c, oc in enumerate(col_src):
        # Columns where numbers or dates are stored as text stay that way
        as_text = any(isinstance(cell.value, str) and not is_formula(cell) and not isinstance(from_text(cell.value), (str, type(None)))
                      for (cell,) in ws.iter_rows(min_row=2, min_col=c + 1, max_col=c + 1))
        for r, (row, orow) in enumerate(zip(rows, row_src)):
            new = row[c] if c < len(row) else ''
            was = old[orow][oc] if orow is not None and oc is not None else ''
            if new == was:
                continue
            where = '%s%d' % (get_column_letter(c + 1), r + 1)
            if (orow, oc) in locked:
                raise ValueError('%s is a formula or part of a merged cell, which cannot be edited' % where)
            cell = ws.cell(r + 1, c + 1)
            value = (new or None) if as_text or cell.number_format == '@' or (r == 0 and isinstance(cell.value, (str, type(None)))) else from_text(new)
            fmt = cell.number_format
            cell.value = value
            if isinstance(value, dt.datetime) and not is_date_format(fmt):
                cell.number_format = 'm/d/yyyy h:mm' if value.time() != dt.time(0) else 'm/d/yyyy'
            elif new.strip().endswith('%') and isinstance(value, float) and fmt == 'General':
                cell.number_format = '0.##%'

    for table in ws.tables.values():  # Excel rejects the file if these do not match the header cells
        c1, r1, c2, _ = range_boundaries(table.ref)
        if table.headerRowCount == 0:
            continue
        names = [to_text(ws.cell(r1, c).value) for c in range(c1, c2 + 1)]
        if not all(names) or len({n.lower() for n in names}) < len(names):
            raise ValueError('the columns of an Excel table need names that are all different')
        for col, n in zip(table.tableColumns, names):
            col.name = n

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()
