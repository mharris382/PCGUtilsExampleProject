"""MuseumLayout workbook builder (runs outside Unreal, needs openpyxl: python -m pip install --user openpyxl).

  python build_workbook.py --init [--force]     create the workbook with the schema (refuses to replace
                                                a workbook that already has data unless --force)
  python build_workbook.py --merge export.json  add/update rows from a museum_layout_unreal.py --export
  python build_workbook.py --check              validate the workbook (assets checked against Content/)
  python build_workbook.py --csv                only refresh the CSV snapshot

Every run refreshes the CSV snapshot in MuseumLayout_csv/. --merge edits the existing workbook in place,
so your own formatting, column widths and extra sheets survive; only cell values change and rows are
appended. ReadMe and Lists are regenerated each time.
"""

import argparse
import json
import os
import sys

sys.dont_write_bytecode = True   # keep __pycache__ out of the tool folder
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import layout_core as C  # noqa: E402
import layout_schema as S  # noqa: E402
import xlsx_reader  # noqa: E402

PROJECT_DIR = os.path.normpath(os.path.join(HERE, '..', '..'))
DEFAULT_BOOK = os.path.join(PROJECT_DIR, 'MuseumLayout.xlsx')
MAX_ROWS = 1000   # data validation reaches this far

SEED = {
    'Styles': [
        {'style_id': 'Station', 'title_format': '{number:02d}  {title}', 'title_scale': 150, 'text_alignment': 'Center',
         'text_offset': '80, 0, -100', 'notes': 'Format of the nine placeholder stations set up in November.'},
        {'style_id': 'Panel', 'title_scale': 150, 'description_scale': 82.4936, 'text_alignment': 'Left',
         'text_offset': '80, 0, -100', 'notes': 'Matches the TITLE HERE sample panel on L_DynMesh (2026-12-04).'},
    ],
    'Sizes': [
        {'size_id': 'Station', 'width': 22, 'depth': 14, 'height': 6, 'notes': 'The November placeholder stations.'},
        {'size_id': 'Panel', 'width': 22.6515, 'depth': 10.0874, 'height': 7.8183, 'notes': 'The TITLE HERE sample panel on L_DynMesh.'},
    ],
}


def need_openpyxl():
    try:
        import openpyxl  # noqa: F401
        return openpyxl
    except ImportError:
        sys.exit('openpyxl is not installed. Run: python -m pip install --user openpyxl')


def asset_exists_on_disk(path):
    if not path.startswith('/Game/'):
        return True   # engine / plugin content: cannot check from outside Unreal
    rel = path[len('/Game/'):]
    base = os.path.join(PROJECT_DIR, 'Content', *rel.split('/'))
    return os.path.isfile(base + '.uasset') or os.path.isfile(base + '.umap')


def has_schema(book):
    if not os.path.isfile(book):
        return False
    try:
        names = [n for n, _ in _sheet_names(book)]
    except Exception:
        return False
    return all(s in names for s in S.DATA_SHEETS)


def _sheet_names(book):
    import zipfile
    with zipfile.ZipFile(book) as zf:
        return xlsx_reader.sheet_paths(zf)

# ---------------------------------------------------------------------------------------------


def _styles(openpyxl):
    from openpyxl.styles import Alignment, Font, PatternFill
    return {
        'head_font': Font(bold=True, color='FFFFFF'),
        'head_fill': PatternFill('solid', fgColor='2F4F6F'),
        'written_fill': PatternFill('solid', fgColor='1F6F4F'),
        'head_align': Alignment(vertical='center', wrap_text=True),
        'wrap': Alignment(vertical='top', wrap_text=True),
        'top': Alignment(vertical='top'),
    }


def _list_ranges():
    from openpyxl.utils import get_column_letter
    out = {}
    for i, (name, values) in enumerate(S.LISTS.items(), start=1):
        col = get_column_letter(i)
        out[name] = "Lists!$%s$2:$%s$%d" % (col, col, len(values) + 1)
    return out


def _key_range(sheet):
    from openpyxl.utils import get_column_letter
    idx = [c.name for c in S.columns(sheet)].index(S.KEY_COLUMN[sheet]) + 1
    col = get_column_letter(idx)
    return "%s!$%s$2:$%s$%d" % (sheet, col, col, MAX_ROWS)


def write_lists(wb, openpyxl):
    st = _styles(openpyxl)
    ws = wb['Lists'] if 'Lists' in wb.sheetnames else wb.create_sheet('Lists')
    ws.delete_rows(1, ws.max_row)
    for i, (name, values) in enumerate(S.LISTS.items(), start=1):
        c = ws.cell(row=1, column=i, value=name)
        c.font, c.fill = st['head_font'], st['head_fill']
        for j, v in enumerate(values, start=2):
            if name == 'bool':
                v = (v == 'TRUE')     # real booleans, so a typed TRUE (which Excel stores as a boolean) passes the list check
            ws.cell(row=j, column=i, value=v)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 16
    ws.freeze_panes = 'A2'


def write_readme(wb, openpyxl):
    st = _styles(openpyxl)
    from openpyxl.styles import Font
    if 'ReadMe' in wb.sheetnames:
        del wb['ReadMe']
    ws = wb.create_sheet('ReadMe', 0)
    ws.column_dimensions['A'].width = 16
    ws.column_dimensions['B'].width = 20
    ws.column_dimensions['C'].width = 90
    ws.column_dimensions['D'].width = 46
    r = 1
    ws.cell(row=r, column=1, value='MuseumLayout').font = Font(bold=True, size=14)
    r += 1
    ws.cell(row=r, column=1, value='This workbook lays out the PCGUtils example museum levels. Tools/MuseumLayout/MuseumLayout.ps1 reads it and updates the levels. '
                                   'Dry run by default; -Apply changes the levels; -Save saves them. Green headers are written to Unreal; blue headers are ids, references and notes.')
    ws.cell(row=r, column=1).alignment = st['wrap']
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws.row_dimensions[r].height = 45
    r += 2
    ws.cell(row=r, column=1, value='Rules').font = Font(bold=True, size=12)
    r += 1
    for rule in S.README_RULES:
        c = ws.cell(row=r, column=1, value='- ' + rule)
        c.alignment = st['wrap']
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        ws.row_dimensions[r].height = 32
        r += 1
    r += 1
    for i, h in enumerate(['Sheet', 'Column', 'Meaning', 'Written to Unreal'], start=1):
        c = ws.cell(row=r, column=i, value=h)
        c.font, c.fill = st['head_font'], st['head_fill']
    ws.freeze_panes = None
    r += 1
    for sheet in S.DATA_SHEETS:
        for col in S.columns(sheet):
            ws.cell(row=r, column=1, value=sheet)
            ws.cell(row=r, column=2, value=col.name + (' (required)' if col.required else ''))
            doc = col.doc
            if col.list:
                doc += ' Allowed: ' + ', '.join(S.LISTS[col.list]) + '.'
            c = ws.cell(row=r, column=3, value=doc)
            c.alignment = st['wrap']
            ws.cell(row=r, column=4, value=col.writes or 'no').alignment = st['wrap']
            r += 1


def _format_sheet(ws, sheet, openpyxl):
    from openpyxl.comments import Comment
    from openpyxl.worksheet.datavalidation import DataValidation
    st = _styles(openpyxl)
    lists = _list_ranges()
    ws.freeze_panes = 'B2'
    for i, col in enumerate(S.columns(sheet), start=1):
        letter = openpyxl.utils.get_column_letter(i)
        c = ws.cell(row=1, column=i, value=col.name)
        c.font = st['head_font']
        c.fill = st['written_fill'] if col.writes and col.name not in ('map_path',) else st['head_fill']
        c.alignment = st['head_align']
        tip = col.doc + ('\n\nWrites: ' + col.writes if col.writes else '\n\nNot written to Unreal.')
        c.comment = Comment(tip, 'MuseumLayout', width=320, height=140)
        ws.column_dimensions[letter].width = col.width
        rng = '%s2:%s%d' % (letter, letter, MAX_ROWS)
        formula = None
        if col.list:
            formula = '=' + lists[col.list]
        elif col.type.startswith('ref:'):
            formula = '=' + _key_range(col.type.split(':', 1)[1])
        if formula:
            dv = DataValidation(type='list', formula1=formula, allow_blank=True, showErrorMessage=True,
                                errorTitle='MuseumLayout', error='Pick a value from the list (%s).' % col.name)
            dv.add(rng)
            ws.add_data_validation(dv)
    ws.row_dimensions[1].height = 30
    ws.auto_filter.ref = 'A1:%s1' % openpyxl.utils.get_column_letter(len(S.columns(sheet)))


def init_workbook(book, force=False, seed=True):
    openpyxl = need_openpyxl()
    if has_schema(book) and not force:
        tables = xlsx_reader.read_tables(book)
        if any(tables.get(s, ([], []))[1] for s in S.DATA_SHEETS):
            sys.exit('%s already has data. Use --force to replace it (keep a copy first).' % book)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for sheet in S.DATA_SHEETS:
        ws = wb.create_sheet(sheet)
        _format_sheet(ws, sheet, openpyxl)
        if seed:
            for rec in SEED.get(sheet, []):
                ws.append([rec.get(c.name) for c in S.columns(sheet)])
    write_lists(wb, openpyxl)
    write_readme(wb, openpyxl)
    wb.active = 0
    wb.save(book)
    return book


def write_records(book, recs):
    """Write merged records back into the existing workbook in place (values only; rows appended)."""
    openpyxl = need_openpyxl()
    st = _styles(openpyxl)
    wb = openpyxl.load_workbook(book)
    changed = 0
    for sheet in S.DATA_SHEETS:
        ws = wb[sheet]
        header = {}
        for i, cell in enumerate(ws[1], start=1):
            if cell.value:
                header[str(cell.value).strip()] = i
        for c in S.columns(sheet):
            if c.name not in header:      # a column the designer's copy lacks: add it at the end
                i = ws.max_column + 1
                ws.cell(row=1, column=i, value=c.name)
                header[c.name] = i
        next_row = max([r.get('_row', 1) for r in recs[sheet]] + [1]) + 1
        while ws.cell(row=next_row, column=1).value is not None:
            next_row += 1
        for rec in recs[sheet]:
            row = rec.get('_row')
            if row is None:
                row = next_row
                next_row += 1
            for c in S.columns(sheet):
                v = rec.get(c.name)
                cell = ws.cell(row=row, column=header[c.name])
                cur = cell.value
                if isinstance(cur, str) and cur.strip() == '':
                    cur = None
                if v is None and cur is None:
                    continue
                if v is not None and cur is not None and not C._cell_differs(cur, v):
                    continue
                if v is None:
                    continue      # never blank a cell
                cell.value = v
                if c.type == 'multiline' or (isinstance(v, str) and '\n' in v):
                    cell.alignment = st['wrap']
                changed += 1
    write_lists(wb, openpyxl)
    write_readme(wb, openpyxl)
    wb.save(book)
    return changed


def refresh_csv(book):
    paths = C.write_csv_snapshots(xlsx_reader.read_workbook(book), book)
    print('CSV snapshot: %s (%d sheets)' % (C.csv_folder_for(book), len(paths)))


def check(book):
    model, issues = C.load_model(xlsx_reader.read_tables(book), asset_exists=asset_exists_on_disk)
    for i in issues:
        print(i)
    errs = [i for i in issues if i.severity == 'error']
    print('%d level(s), %d room(s), %d display(s), %d label row(s), %d style(s), %d size(s); %d error(s), %d warning(s).'
          % (len(model.levels), len(model.rooms), len(model.displays), len(model.labels), len(model.styles), len(model.sizes),
             len(errs), len(issues) - len(errs)))
    return 1 if errs else 0


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('--workbook', default=DEFAULT_BOOK)
    ap.add_argument('--init', action='store_true')
    ap.add_argument('--force', action='store_true')
    ap.add_argument('--merge', metavar='EXPORT_JSON')
    ap.add_argument('--check', action='store_true')
    ap.add_argument('--csv', action='store_true')
    a = ap.parse_args(argv)
    book = a.workbook
    code = 0
    if a.init or (a.merge and not has_schema(book)):
        if a.merge and os.path.isfile(book) and not has_schema(book):
            print('%s has no MuseumLayout sheets; building the schema first.' % book)
            force = True
        else:
            force = a.force
        init_workbook(book, force=force)
        print('Workbook written: %s' % book)
    if a.merge:
        with open(a.merge, encoding='utf-8') as f:
            data = json.load(f)
        tables = xlsx_reader.read_tables(book)
        recs, report = C.merge_export(tables, data['snapshots'])
        for line in report:
            print(line)
        n = write_records(book, recs)
        print('Merged %d level snapshot(s); %d cell(s) written to %s.' % (len(data['snapshots']), n, book))
    if a.check or a.merge or a.init:
        code = check(book)
    if os.path.isfile(book):
        refresh_csv(book)
    return code


if __name__ == '__main__':
    sys.exit(main())
