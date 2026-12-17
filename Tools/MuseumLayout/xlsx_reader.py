"""Read an .xlsx workbook with the Python standard library only.

Unreal's embedded Python has no openpyxl, so the Unreal-side script uses this.
It understands what a layout workbook needs: sheets found by name through
workbook.xml and its relationships, shared strings (including rich text runs),
inline strings, formula string results, numbers, booleans and blank cells.

read_workbook(path) -> {sheet_name: [[cell, ...], ...]}  (rows of raw values)
read_tables(path)   -> {sheet_name: [ {header: value}, ... ]} using row 1 as headers

Values: str, int (whole numbers), float, bool, or None for a blank cell.
"""

import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET

NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
NS_REL_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
NS_REL_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'

_M = '{%s}' % NS_MAIN
_CELL_RE = re.compile(r'^([A-Z]+)(\d+)$')


def column_index(letters):
    """'A' -> 0, 'Z' -> 25, 'AA' -> 26."""
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def column_letters(index):
    """0 -> 'A'."""
    s = ''
    index += 1
    while index:
        index, rem = divmod(index - 1, 26)
        s = chr(65 + rem) + s
    return s


def _text_of(si):
    """Concatenate every <t> under a shared-string or inline-string item (rich text runs included),
    skipping phonetic runs (<rPh>)."""
    parts = []
    for child in si:
        if child.tag == _M + 't' and child.text:
            parts.append(child.text)
        elif child.tag == _M + 'r':
            t = child.find(_M + 't')
            if t is not None and t.text:
                parts.append(t.text)
    return ''.join(parts)


def _number(text):
    if text is None or text == '':
        return None
    try:
        f = float(text)
    except ValueError:
        return text
    if f.is_integer() and 'E' not in text.upper() and abs(f) < 1e15:
        return int(f)
    return f


def _resolve_target(base_dir, target):
    if target.startswith('/'):
        return target.lstrip('/')
    return posixpath.normpath(posixpath.join(base_dir, target))


def sheet_paths(zf):
    """Return [(sheet_name, part_path)] in workbook order."""
    wb = ET.fromstring(zf.read('xl/workbook.xml'))
    rels = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
    rel_map = {}
    for rel in rels.findall('{%s}Relationship' % NS_REL_PKG):
        rel_map[rel.get('Id')] = _resolve_target('xl', rel.get('Target'))
    out = []
    sheets = wb.find(_M + 'sheets')
    if sheets is None:
        return out
    for sh in sheets.findall(_M + 'sheet'):
        rid = sh.get('{%s}id' % NS_REL_DOC)
        out.append((sh.get('name'), rel_map.get(rid)))
    return out


def _shared_strings(zf):
    try:
        data = zf.read('xl/sharedStrings.xml')
    except KeyError:
        return []
    root = ET.fromstring(data)
    return [_text_of(si) for si in root.findall(_M + 'si')]


def _read_sheet(zf, part, shared):
    root = ET.fromstring(zf.read(part))
    data = root.find(_M + 'sheetData')
    rows = {}
    if data is None:
        return []
    next_row = 1
    for row in data.findall(_M + 'row'):
        r_attr = row.get('r')
        r = int(r_attr) if r_attr else next_row
        next_row = r + 1
        cells = {}
        next_col = 0
        for c in row.findall(_M + 'c'):
            ref = c.get('r')
            if ref:
                m = _CELL_RE.match(ref)
                col = column_index(m.group(1))
            else:
                col = next_col
            next_col = col + 1
            t = c.get('t', 'n')
            v = c.find(_M + 'v')
            vtext = v.text if v is not None else None
            if t == 's':
                value = shared[int(vtext)] if vtext not in (None, '') else None
            elif t == 'inlineStr':
                is_ = c.find(_M + 'is')
                value = _text_of(is_) if is_ is not None else None
            elif t == 'str':
                value = vtext
            elif t == 'b':
                value = None if vtext in (None, '') else (vtext.strip() == '1')
            elif t == 'e':
                value = vtext  # error literal such as #N/A, kept as text so validation can report it
            else:  # 'n' or 'd' (ISO date text)
                value = _number(vtext) if t == 'n' else vtext
            if isinstance(value, str) and value == '':
                value = None
            cells[col] = value
        if cells:
            width = max(cells) + 1
            rows[r] = [cells.get(i) for i in range(width)]
    if not rows:
        return []
    last = max(rows)
    return [rows.get(i, []) for i in range(1, last + 1)]


def read_workbook(path):
    """{sheet_name: [[value, ...], ...]} for every sheet, rows from row 1."""
    with zipfile.ZipFile(path) as zf:
        shared = _shared_strings(zf)
        out = {}
        for name, part in sheet_paths(zf):
            if part is None:
                continue
            out[name] = _read_sheet(zf, part, shared)
        return out


def rows_to_records(rows):
    """Row 1 is the header. Returns (headers, [ {header: value, '_row': excel_row_number} ]).
    Fully blank rows are skipped. Columns with a blank header are ignored."""
    if not rows:
        return [], []
    headers = [(str(h).strip() if h is not None else None) for h in rows[0]]
    records = []
    for i, row in enumerate(rows[1:], start=2):
        rec = {}
        any_value = False
        for col, h in enumerate(headers):
            if not h:
                continue
            v = row[col] if col < len(row) else None
            if isinstance(v, str):
                v = v.replace('\r\n', '\n').replace('\r', '\n')
                if v.strip() == '':
                    v = None
            if v is not None:
                any_value = True
            rec[h] = v
        if any_value:
            rec['_row'] = i
            records.append(rec)
    return headers, records


def read_tables(path):
    """{sheet_name: (headers, records)}"""
    return {name: rows_to_records(rows) for name, rows in read_workbook(path).items()}
