"""MuseumLayout core: parse and validate the workbook, plan changes against actor snapshots, merge exports.

Pure Python (standard library only) so it runs both inside Unreal and outside it, and so
test_layout_core.py can exercise it with fake actor records.

Data flow
  workbook --xlsx_reader--> tables --load_model--> Model (+ issues)
  Unreal level --museum_layout_unreal.snapshot_level--> snapshot (plain dicts, canonical values)
  plan_level(model, level_id, snapshot) --> LevelPlan (creates / sets / tags / reports)
  merge_export(tables, snapshots) --> updated rows per sheet (for --export)

Canonical values (what is compared): str, tuple of str, int, float, bool, '#RRGGBB' colours,
(x, y, z) tuples, asset package paths ('' for none), enum display names.
"""

import csv
import math
import os
import re
from collections import OrderedDict

import layout_schema as S

# ---------------------------------------------------------------------------------------------
# Issues
# ---------------------------------------------------------------------------------------------


class Issue(object):
    def __init__(self, sheet, row, column, value, message, severity='error'):
        self.sheet, self.row, self.column, self.value, self.message, self.severity = sheet, row, column, value, message, severity

    def __str__(self):
        where = self.sheet
        if self.row is not None:
            where += ' row %s' % self.row
        if self.column:
            where += ', column "%s"' % self.column
        val = '' if self.value is None else ': value %s' % _quote(self.value)
        return '%s: %s%s: %s' % (self.severity.upper(), where, val, self.message)


def _quote(v):
    s = v if isinstance(v, str) else repr(v)
    s = s.replace('\n', '\\n')
    if len(s) > 80:
        s = s[:77] + '...'
    return '"%s"' % s

# ---------------------------------------------------------------------------------------------
# Canonical value helpers
# ---------------------------------------------------------------------------------------------


_HEX_RE = re.compile(r'^#?([0-9A-Fa-f]{6})([0-9A-Fa-f]{2})?$')
ID_RE = re.compile(r'^[A-Za-z0-9][A-Za-z0-9_\-]*$')


def parse_hex(text):
    m = _HEX_RE.match(text.strip())
    if not m:
        return None
    rgb = m.group(1).upper()
    a = (m.group(2) or 'FF').upper()
    return '#' + rgb + ('' if a == 'FF' else a)


def hex_to_bytes(h):
    h = h.lstrip('#')
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    a = int(h[6:8], 16) if len(h) >= 8 else 255
    return r, g, b, a


def bytes_to_hex(r, g, b, a=255):
    s = '#%02X%02X%02X' % (r, g, b)
    if a != 255:
        s += '%02X' % a
    return s


def _lin_to_srgb_byte(c):
    c = min(max(float(c), 0.0), 1.0)
    s = c * 12.92 if c <= 0.0031308 else 1.055 * math.pow(c, 1.0 / 2.4) - 0.055
    return int(math.floor(s * 255.999))


def _srgb_byte_to_lin(b):
    c = b / 255.0
    return c / 12.92 if c <= 0.04045 else math.pow((c + 0.055) / 1.055, 2.4)


def linear_to_hex(r, g, b, a=1.0):
    """FLinearColor -> sRGB hex, the way FLinearColor::ToFColor(true) quantises."""
    return bytes_to_hex(_lin_to_srgb_byte(r), _lin_to_srgb_byte(g), _lin_to_srgb_byte(b),
                        int(math.floor(min(max(float(a), 0.0), 1.0) * 255.999)))


def hex_to_linear(h):
    r, g, b, a = hex_to_bytes(h)
    return _srgb_byte_to_lin(r), _srgb_byte_to_lin(g), _srgb_byte_to_lin(b), a / 255.0


def parse_vec3(text):
    if isinstance(text, (int, float)):
        return None
    parts = [p for p in re.split(r'[,;\s]+', str(text).strip().strip('()')) if p]
    if len(parts) != 3:
        return None
    try:
        return tuple(round(float(p.split('=')[-1]), 3) for p in parts)
    except ValueError:
        return None


def fmt_vec3(v):
    return ', '.join(fmt_num(x) for x in v)


def fmt_num(x):
    if x is None:
        return ''
    if isinstance(x, bool):
        return 'TRUE' if x else 'FALSE'
    if isinstance(x, int):
        return str(x)
    r = round(float(x), 4)
    if r == int(r):
        return str(int(r))
    return ('%.4f' % r).rstrip('0').rstrip('.')


def normalize_asset(path):
    """'/Game/A/B.B' -> '/Game/A/B'; '' / None / 'None' -> ''."""
    if path is None:
        return ''
    p = str(path).strip()
    if p in ('', 'None'):
        return ''
    m = re.match(r"^[A-Za-z]+'(.*)'$", p)       # Class'/Game/..' form
    if m:
        p = m.group(1)
    if '.' in p.rsplit('/', 1)[-1]:
        pkg, obj = p.rsplit('.', 1)
        if pkg.rsplit('/', 1)[-1] == obj:
            p = pkg
        else:
            p = pkg
    return p


def same_value(kind, a, b):
    if a is None or b is None:
        return a is None and b is None
    if kind == 'float':
        return abs(float(a) - float(b)) <= 1e-3
    if kind == 'int':
        return int(a) == int(b)
    if kind == 'vec3' or kind == 'location':
        tol = 0.05 if kind == 'location' else 1e-3
        return all(abs(float(x) - float(y)) <= tol for x, y in zip(a, b))
    if kind == 'yaw':
        d = (float(a) - float(b)) % 360.0
        return min(d, 360.0 - d) <= 0.01
    if kind in ('fcolor', 'lcolor'):
        return str(a).upper() == str(b).upper()
    if kind == 'asset':
        return normalize_asset(a) == normalize_asset(b)
    if kind == 'textlist':
        return tuple(a) == tuple(b)
    return a == b


def show(v):
    if v is None:
        return '-'
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, (int, float)):
        return fmt_num(v)
    if isinstance(v, tuple) and len(v) == 3 and all(isinstance(x, (int, float)) for x in v):
        return '(' + fmt_vec3(v) + ')'
    if isinstance(v, (tuple, list)):
        return ' | '.join(str(x) for x in v) if v else '(empty)'
    if v == '':
        return '(empty)'
    return str(v)

# ---------------------------------------------------------------------------------------------
# Struct export text (user-defined structs such as S_RoomSettings / S_OnboardingLabel)
# ---------------------------------------------------------------------------------------------


_FIELD_NAME_RE = re.compile(r'^(.*?)_\d+_[0-9A-Fa-f]{32}$')


def _split_top(body):
    """Split 'a=1,b=(x=1,y=2),c="q,\\"r"' at top-level commas."""
    parts, depth, cur, i, inq = [], 0, [], 0, False
    while i < len(body):
        ch = body[i]
        if inq:
            cur.append(ch)
            if ch == '\\' and i + 1 < len(body):
                cur.append(body[i + 1])
                i += 2
                continue
            if ch == '"':
                inq = False
        elif ch == '"':
            inq = True
            cur.append(ch)
        elif ch == '(':
            depth += 1
            cur.append(ch)
        elif ch == ')':
            depth -= 1
            cur.append(ch)
        elif ch == ',' and depth == 0:
            parts.append(''.join(cur))
            cur = []
        else:
            cur.append(ch)
        i += 1
    if cur:
        parts.append(''.join(cur))
    return parts


def parse_struct_text(text):
    """'(Name_1_GUID=v,Sub_2_GUID=(A_1_GUID=1))' -> OrderedDict(full_name -> raw or OrderedDict)."""
    text = text.strip()
    if not (text.startswith('(') and text.endswith(')')):
        raise ValueError('not a struct export: %s' % text[:60])
    out = OrderedDict()
    for part in _split_top(text[1:-1]):
        if '=' not in part:
            continue
        k, v = part.split('=', 1)
        v = v.strip()
        k = k.strip()
        if v.startswith('(') and v.endswith(')') and _FIELD_NAME_RE.match(_first_key(v) or ''):
            out[k] = parse_struct_text(v)
        else:
            out[k] = v
    return out


def _first_key(v):
    inner = v[1:-1]
    if '=' not in inner:
        return None
    return inner.split('=', 1)[0].strip()


def struct_text(tree):
    items = []
    for k, v in tree.items():
        items.append('%s=%s' % (k, struct_text(v) if isinstance(v, dict) else v))
    return '(' + ','.join(items) + ')'


def _prefix(full):
    m = _FIELD_NAME_RE.match(full)
    return m.group(1) if m else full


def struct_fields_raw(tree, base=''):
    """Flatten to {'RoomName': raw, 'LightRoom.Enabled': raw, ...}."""
    out = OrderedDict()
    for k, v in tree.items():
        key = base + _prefix(k)
        if isinstance(v, dict):
            out.update(struct_fields_raw(v, key + '.'))
        else:
            out[key] = v
    return out


def set_struct_field_raw(tree, dotted, raw):
    head, _, rest = dotted.partition('.')
    for k in tree:
        if _prefix(k) == head:
            if rest:
                if not isinstance(tree[k], dict):
                    raise KeyError(dotted)
                set_struct_field_raw(tree[k], rest, raw)
            else:
                tree[k] = raw
            return
    raise KeyError(dotted)


def _unescape(s):
    out, i = [], 0
    while i < len(s):
        ch = s[i]
        if ch == '\\' and i + 1 < len(s):
            nxt = s[i + 1]
            out.append({'n': '\n', 'r': '\r', 't': '\t'}.get(nxt, nxt))
            i += 2
            continue
        out.append(ch)
        i += 1
    return ''.join(out)


def _escape(s):
    return s.replace('\\', '\\\\').replace('"', '\\"').replace('\n', '\\n')


_QSTR = r'"((?:[^"\\]|\\.)*)"'


def raw_to_canonical(kind, raw):
    raw = raw.strip()
    if kind in ('text', 'str'):
        for pat in (r'^NSLOCTEXT\(\s*' + _QSTR + r'\s*,\s*' + _QSTR + r'\s*,\s*' + _QSTR + r'\s*\)$',
                    r'^LOCTEXT\(\s*' + _QSTR + r'\s*,\s*' + _QSTR + r'\s*\)$',
                    r'^INVTEXT\(\s*' + _QSTR + r'\s*\)$',
                    r'^' + _QSTR + r'$'):
            m = re.match(pat, raw, re.S)
            if m:
                return _unescape(m.groups()[-1])
        return raw
    if kind == 'int':
        return int(round(float(raw)))
    if kind == 'float':
        return round(float(raw), 4)
    if kind == 'bool':
        return raw.lower() == 'true'
    if kind == 'enum':
        for name, enum in S.WALL_DROP_ENUM.items():
            if raw == enum or raw.endswith('::' + enum):
                return name
        return raw
    if kind == 'lcolor':
        vals = dict((m.group(1), float(m.group(2))) for m in re.finditer(r'([RGBA])=([-0-9.eE]+)', raw))
        return linear_to_hex(vals.get('R', 0), vals.get('G', 0), vals.get('B', 0), vals.get('A', 1))
    if kind == 'valign':
        return raw
    return raw


def canonical_to_raw(kind, value):
    if kind == 'text':
        return 'INVTEXT("%s")' % _escape(value)
    if kind == 'str':
        return '"%s"' % _escape(value)
    if kind == 'int':
        return str(int(value))
    if kind == 'float':
        return '%f' % float(value)
    if kind == 'bool':
        return 'True' if value else 'False'
    if kind == 'enum':
        return S.WALL_DROP_ENUM.get(value, value)
    if kind == 'lcolor':
        r, g, b, a = hex_to_linear(value)
        return '(R=%f,G=%f,B=%f,A=%f)' % (r, g, b, a)
    return str(value)


def struct_canonical(text, fields):
    """Struct export text -> {field: canonical} for the fields named in `fields` (name -> kind)."""
    raw = struct_fields_raw(parse_struct_text(text))
    out = OrderedDict()
    for f, kind in fields.items():
        if f in raw:
            out[f] = raw_to_canonical(kind, raw[f])
    return out


def struct_with_changes(text, changes, fields):
    """Return new export text with {field: canonical} applied."""
    tree = parse_struct_text(text)
    for f, value in changes.items():
        set_struct_field_raw(tree, f, canonical_to_raw(fields[f], value))
    return struct_text(tree)

# ---------------------------------------------------------------------------------------------
# Cell parsing and the model
# ---------------------------------------------------------------------------------------------


class Model(object):
    def __init__(self):
        self.levels = OrderedDict()
        self.rooms = OrderedDict()
        self.displays = OrderedDict()
        self.labels = []            # list of row dicts
        self.styles = OrderedDict()
        self.sizes = OrderedDict()

    def rooms_of(self, level_id):
        return sorted([r for r in self.rooms.values() if r.get('level_id') == level_id], key=lambda r: r.get('order') or 0)

    def displays_of_level(self, level_id):
        out = []
        for d in self.displays.values():
            room = self.rooms.get(d.get('room_id'))
            if room and room.get('level_id') == level_id:
                out.append(d)
        return out


_TRUE = ('true', 'yes', 'y', '1', 'x')
_FALSE = ('false', 'no', 'n', '0')


def parse_cell(sheet, col, rec, issues, asset_exists=None):
    """Return the typed value of rec[col.name] or None (blank). Appends issues for bad values."""
    raw = rec.get(col.name)
    row = rec.get('_row')
    if raw is None:
        if col.required:
            issues.append(Issue(sheet, row, col.name, None, 'is required and is blank.'))
        return None
    t = col.type
    sval = raw if isinstance(raw, str) else None

    def bad(msg):
        issues.append(Issue(sheet, row, col.name, raw, msg))
        return None

    if sval is not None and sval.strip().lower() == S.CLEAR:
        if t in ('text', 'multiline', 'url', 'asset') and col.writes and col.name not in ('map_path',):
            return S.CLEAR
        return bad('(clear) is only allowed in text, link and asset columns that are written to Unreal.')

    if t == 'id':
        v = str(raw).strip() if not isinstance(raw, float) else fmt_num(raw)
        if not ID_RE.match(v):
            return bad('ids may only use letters, digits, "-" and "_", starting with a letter or digit.')
        return v
    if t.startswith('ref:'):
        return str(raw).strip() if not isinstance(raw, (int, float)) or isinstance(raw, bool) else fmt_num(raw)
    if t == 'text':
        v = str(raw) if not isinstance(raw, (int, float)) or isinstance(raw, bool) else fmt_num(raw)
        if '\n' in v and col.writes:
            return bad('must be one line; use the description column for several lines.')
        return v.strip() if col.name not in ('title_format',) else v
    if t == 'multiline':
        v = str(raw) if not isinstance(raw, (int, float)) else fmt_num(raw)
        lines = [ln.rstrip() for ln in v.split('\n')]
        while lines and lines[-1] == '':
            lines.pop()
        return tuple(lines)
    if t == 'url':
        v = str(raw).strip()
        if not re.match(r'^https?://\S+$', v):
            return bad('must be a link starting with http:// or https:// and containing no spaces.')
        return v
    if t == 'asset':
        v = str(raw).strip()
        if not v.startswith('/'):
            return bad('must be an Unreal package path such as /Game/Folder/AssetName.')
        v = normalize_asset(v)
        if asset_exists is not None and not asset_exists(v):
            return bad('no asset exists at this path (checked %s).' % v)
        return v
    if t == 'int':
        if isinstance(raw, bool):
            return bad('must be a whole number.')
        try:
            f = float(raw)
        except (TypeError, ValueError):
            return bad('must be a whole number.')
        if not f.is_integer():
            return bad('must be a whole number (no decimals).')
        return int(f)
    if t == 'float':
        if isinstance(raw, bool):
            return bad('must be a number.')
        try:
            return float(raw)
        except (TypeError, ValueError):
            return bad('must be a number.')
    if t == 'bool':
        if isinstance(raw, bool):
            return raw
        s = str(raw).strip().lower()
        if isinstance(raw, (int, float)):
            s = fmt_num(raw)
        if s in _TRUE:
            return True
        if s in _FALSE:
            return False
        return bad('must be TRUE or FALSE.')
    if t.startswith('enum:'):
        allowed = S.LISTS[col.list]
        s = str(raw).strip()
        for a in allowed:
            if a.lower() == s.lower():
                return a
        return bad('is not allowed; use one of: %s.' % ', '.join(allowed))
    if t == 'colour':
        h = parse_hex(str(raw)) if isinstance(raw, str) else None
        if h is None:
            return bad('must be a hex colour #RRGGBB or #RRGGBBAA.')
        return h
    if t == 'vec3':
        v = parse_vec3(raw)
        if v is None:
            return bad('must be three numbers "x, y, z".')
        return v
    return raw


def load_model(tables, asset_exists=None):
    """tables: {sheet: (headers, records)} from xlsx_reader.read_tables. Returns (Model, [Issue])."""
    issues = []
    model = Model()
    for sheet in S.DATA_SHEETS:
        if sheet not in tables:
            issues.append(Issue(sheet, None, None, None, 'sheet is missing from the workbook.'))
            continue
        headers, records = tables[sheet]
        known = set(c.name for c in S.columns(sheet))
        for h in headers:
            if h and h not in known:
                issues.append(Issue(sheet, 1, h, None, 'unknown column; expected one of: %s.' % ', '.join(c.name for c in S.columns(sheet)), 'warning'))
        for c in S.columns(sheet):
            if c.required and c.name not in headers:
                issues.append(Issue(sheet, 1, c.name, None, 'required column header is missing.'))
        key = S.KEY_COLUMN.get(sheet)
        for rec in records:
            row = OrderedDict([('_row', rec['_row'])])
            for c in S.columns(sheet):
                row[c.name] = parse_cell(sheet, c, rec, issues, asset_exists)
            if key:
                kid = row.get(key)
                if kid is None:
                    continue
                target = {'Levels': model.levels, 'Rooms': model.rooms, 'Displays': model.displays,
                          'Styles': model.styles, 'Sizes': model.sizes}[sheet]
                if kid in target:
                    issues.append(Issue(sheet, rec['_row'], key, kid, 'duplicate id; it is already used on row %d. Ids must be unique.' % target[kid]['_row']))
                    continue
                target[kid] = row
            else:
                model.labels.append(row)
    _validate_references(model, issues)
    return model, issues


def _validate_references(model, issues):
    level_ids = list(model.levels)
    maps = {}
    for lid, lv in model.levels.items():
        mp = lv.get('map_path')
        if mp and mp in maps:
            issues.append(Issue('Levels', lv['_row'], 'map_path', mp, 'the same map is already used by level "%s"; one row per level.' % maps[mp]))
        maps[mp] = lid
    seen_order = {}
    for rid, r in model.rooms.items():
        if r.get('level_id') is not None and r['level_id'] not in model.levels:
            issues.append(Issue('Rooms', r['_row'], 'level_id', r['level_id'], 'is not a level_id on sheet Levels (known: %s).' % (', '.join(level_ids) or 'none')))
        o = r.get('order')
        if o is not None:
            if o < 1:
                issues.append(Issue('Rooms', r['_row'], 'order', o, 'must be 1 or more (1 = first room).'))
            k = (r.get('level_id'), o)
            if k in seen_order:
                issues.append(Issue('Rooms', r['_row'], 'order', o, 'room "%s" in the same level already has this order; each Rooms[] element can have one row.' % seen_order[k]))
            seen_order[k] = rid
        if r.get('layout') == 'auto':
            for c in ('wall', 'first_offset', 'wall_offset'):
                if r.get(c) is None:
                    issues.append(Issue('Rooms', r['_row'], c, None, 'is required when layout is auto.'))
        if r.get('length') is not None and r['length'] < 1:
            issues.append(Issue('Rooms', r['_row'], 'length', r['length'], 'must be 1 or more segments.'))
    for did, d in model.displays.items():
        if d.get('room_id') is not None and d['room_id'] not in model.rooms:
            issues.append(Issue('Displays', d['_row'], 'room_id', d['room_id'], 'is not a room_id on sheet Rooms (known: %s).' % (', '.join(model.rooms) or 'none')))
        if d.get('style') is not None and d['style'] not in model.styles:
            issues.append(Issue('Displays', d['_row'], 'style', d['style'], 'is not a style_id on sheet Styles (known: %s).' % (', '.join(model.styles) or 'none')))
        if d.get('size') is not None and d['size'] not in model.sizes:
            issues.append(Issue('Displays', d['_row'], 'size', d['size'], 'is not a size_id on sheet Sizes (known: %s).' % (', '.join(model.sizes) or 'none')))
        st = model.styles.get(d.get('style'))
        fmt = st.get('title_format') if st else None
        if fmt and d.get('title') not in (None, S.CLEAR):
            if '{number' in fmt and d.get('number') is None:
                issues.append(Issue('Displays', d['_row'], 'number', None, 'is blank but style "%s" has title_format %s, which uses {number}.' % (d['style'], _quote(fmt))))
        for c in ('width', 'depth', 'height'):
            if d.get(c) is not None and d[c] <= 0:
                issues.append(Issue('Displays', d['_row'], c, d[c], 'must be greater than 0.'))
        if d.get('grid_y') is not None and d['grid_y'] < 1:
            issues.append(Issue('Displays', d['_row'], 'grid_y', d['grid_y'], 'must be 1 or more.'))
    seen_slot = {}
    for lb in model.labels:
        if lb.get('display_id') is not None and lb['display_id'] not in model.displays:
            issues.append(Issue('Labels', lb['_row'], 'display_id', lb['display_id'], 'is not a display_id on sheet Displays.'))
        if lb.get('slot') is not None:
            if lb['slot'] < 1:
                issues.append(Issue('Labels', lb['_row'], 'slot', lb['slot'], 'must be 1 or more (1 = first label).'))
            k = (lb.get('display_id'), lb['slot'])
            if k in seen_slot:
                issues.append(Issue('Labels', lb['_row'], 'slot', lb['slot'], 'display "%s" already has a row for this slot on row %d.' % (k[0], seen_slot[k])))
            seen_slot[k] = lb['_row']
    for sid, st in model.styles.items():
        fmt = st.get('title_format')
        if fmt:
            try:
                fmt.format(number=1, title='Title', id='id')
            except (KeyError, ValueError, IndexError) as e:
                issues.append(Issue('Styles', st['_row'], 'title_format', fmt, 'is not a valid format (%s); only {number}, {number:02d} and {title} may be used.' % e))

# ---------------------------------------------------------------------------------------------
# Desired state
# ---------------------------------------------------------------------------------------------


def _val(v):
    return '' if v == S.CLEAR else v


def title_text(model, d):
    t = d.get('title')
    if t is None:
        return None
    if t == S.CLEAR:
        return ''
    st = model.styles.get(d.get('style'))
    fmt = st.get('title_format') if st else None
    if not fmt:
        return t
    return fmt.format(number=d.get('number') if d.get('number') is not None else 0, title=t, id=d['display_id'])


def desired_display_props(model, d):
    """{prop: canonical} for every filled cell that drives a display property."""
    out = OrderedDict()
    tt = title_text(model, d)
    if tt is not None:
        out['Title Text'] = tt
    if d.get('description') is not None:
        out['Description Text'] = () if d['description'] == S.CLEAR else tuple(d['description'])
    if d.get('doc_link') is not None:
        out['OfficialDocumentationLink'] = _val(d['doc_link'])
    if d.get('pcg_graph') is not None:
        out['PCGDemoGraph'] = _val(d['pcg_graph'])
    size = model.sizes.get(d.get('size')) or {}
    for c, p in (('width', 'Width'), ('depth', 'Depth'), ('height', 'Height')):
        v = d.get(c) if d.get(c) is not None else size.get(c)
        if v is not None:
            out[p] = float(v)
    if d.get('grid_y') is not None:
        out['GridY'] = d['grid_y']
    st = model.styles.get(d.get('style')) or {}
    for c, p in S.STYLE_COLUMN_TO_PROP.items():
        if st.get(c) is not None:
            out[p] = st[c]
    return out


def desired_label_fields(model, d, current_count):
    """{slot(1-based): {field: canonical}}"""
    out = OrderedDict()
    rows = [lb for lb in model.labels if lb.get('display_id') == d['display_id'] and lb.get('slot')]
    st = model.styles.get(d.get('style')) or {}
    max_slot = max([current_count] + [lb['slot'] for lb in rows])
    style_fields = OrderedDict((f, st[c]) for c, f in S.STYLE_COLUMN_TO_LABEL_FIELD.items() if st.get(c) is not None)
    for slot in range(1, max_slot + 1):
        fields = OrderedDict(style_fields)
        for lb in rows:
            if lb['slot'] == slot:
                for c, f in S.LABEL_COLUMN_TO_FIELD.items():
                    if lb.get(c) is not None:
                        fields[f] = _val(lb[c])
        if fields:
            out[slot] = fields
    return out


def room_spans(model, level_id, snap):
    """Start X (cm, world) and length (segments) of every Rooms[] element, using the sheet value
    where it is filled and the actor's value otherwise. Returns (spans, room_location)."""
    room = snap.get('room') or snap.get('room_default') or {}
    cur = [struct_canonical(t, S.ROOM_FIELDS) for t in room.get('rooms_export', [])]
    default = struct_canonical(snap['room_default']['rooms_export'][0], S.ROOM_FIELDS) if snap.get('room_default') and snap['room_default'].get('rooms_export') else {'Length': 5}
    sheet_rooms = model.rooms_of(level_id)
    n = max([len(cur)] + [r['order'] for r in sheet_rooms if r.get('order')])
    lengths = []
    for i in range(n):
        L = cur[i].get('Length') if i < len(cur) else default.get('Length', 5)
        for r in sheet_rooms:
            if r.get('order') == i + 1 and r.get('length') is not None:
                L = r['length']
        lengths.append(L)
    lv = model.levels.get(level_id) or {}
    spacer = lv.get('spacer_size')
    if spacer is None:
        spacer = (room.get('props') or {}).get('SpacerSize', 0.5)
    loc = tuple(room.get('location') or (0.0, 0.0, 0.0))
    spans, x = [], loc[0]
    for L in lengths:
        spans.append((x, L))
        x += (L + spacer) * S.SEGMENT_CM
    return spans, loc


def auto_positions(model, level_id, snap):
    """{display_id: ((x, y, z), yaw)} for displays in auto-layout rooms."""
    spans, loc = room_spans(model, level_id, snap)
    out = {}
    for r in model.rooms_of(level_id):
        if r.get('layout') != 'auto' or not r.get('order'):
            continue
        idx = r['order'] - 1
        if idx >= len(spans):
            continue
        start, L = spans[idx]
        ds = [d for d in model.displays.values() if d.get('room_id') == r['room_id'] and d.get('status') != 'hidden']
        ds.sort(key=lambda d: (d.get('order') if d.get('order') is not None else 1e9, d['display_id']))
        n = len(ds)
        first = r.get('first_offset') or 0.0
        if r.get('spacing') is not None:
            step = r['spacing']
        else:
            step = (L * S.SEGMENT_CM - 2.0 * first) / (n - 1) if n > 1 else 0.0
        for k, d in enumerate(ds):
            side = r.get('wall')
            if side == 'alternate':
                side = '+Y' if k % 2 == 0 else '-Y'
            sign = 1.0 if side == '+Y' else -1.0
            x = start + first + k * step + (d.get('offset_x') or 0.0)
            y = loc[1] + sign * (r.get('wall_offset') or 0.0) + (d.get('offset_y') or 0.0)
            out[d['display_id']] = ((round(x, 3), round(y, 3), round(loc[2], 3)), -90.0 if sign > 0 else 90.0)
    return out

# ---------------------------------------------------------------------------------------------
# Planning
# ---------------------------------------------------------------------------------------------


class Change(object):
    """One line of the plan. kind: room_prop | room_field | display_prop | label_field | location | yaw |
    hidden | tag | spawn_room | spawn_display | delete | report"""

    def __init__(self, level_id, target, kind, key, old, new, actor=None, display_id=None, index=None, ptype=None):
        self.level_id, self.target, self.kind, self.key = level_id, target, kind, key
        self.old, self.new, self.actor, self.display_id, self.index, self.ptype = old, new, actor, display_id, index, ptype

    def row(self):
        return [self.level_id, self.target, self.key, show(self.old), show(self.new)]


class LevelPlan(object):
    def __init__(self, level_id, map_path):
        self.level_id, self.map_path = level_id, map_path
        self.changes = []
        self.reports = []
        self.errors = []

    @property
    def change_count(self):
        return len([c for c in self.changes if c.kind not in ('report',)])


def _actor_display_id(actor):
    for t in actor.get('tags', []):
        if t.startswith(S.DEMO_TAG_PREFIX):
            return t[len(S.DEMO_TAG_PREFIX):]
    return None


def plan_level(model, level_id, snap, prune=False):
    lv = model.levels[level_id]
    plan = LevelPlan(level_id, lv.get('map_path'))
    sheet_rooms = model.rooms_of(level_id)
    room = snap.get('room')
    default = snap.get('room_default') or {}

    # ---- room actor ---------------------------------------------------------------------------
    for msg in snap.get('room_messages', []):
        plan.errors.append(msg)
    level_cols = [c for c in S.LEVEL_COLUMN_TO_PROP if lv.get(c) is not None]
    if room is None and (sheet_rooms or level_cols):
        if snap.get('room_ambiguous'):
            pass
        else:
            plan.changes.append(Change(level_id, 'room actor', 'spawn_room', 'create BP_DemoRoom', None, 'at origin, tag ' + S.ROOM_TAG))
    cur_room = room or default
    cur_props = cur_room.get('props', {})
    for c, p in S.LEVEL_COLUMN_TO_PROP.items():
        v = lv.get(c)
        if v is None:
            continue
        v = _val(v)
        kind = S.ROOM_ACTOR_PROPS[p]
        old = cur_props.get(p)
        if not same_value(kind, old, v):
            plan.changes.append(Change(level_id, 'room actor', 'room_prop', p, old, v, actor=(room or {}).get('name'), ptype=kind))
    # A room actor that will be spawned starts from the Blueprint defaults (one Rooms element).
    cur_rooms_text = cur_room.get('rooms_export', [])
    cur_rooms = [struct_canonical(t, S.ROOM_FIELDS) for t in cur_rooms_text]
    for r in sheet_rooms:
        idx = r['order'] - 1
        exists = idx < len(cur_rooms)
        cur = cur_rooms[idx] if exists else {}
        target = 'room %s (Rooms[%d])' % (r['room_id'], idx)
        if not exists:
            plan.changes.append(Change(level_id, target, 'room_field', '(add Rooms element)', None, 'Rooms[%d] from the Blueprint default' % idx, actor=(room or {}).get('name'), index=idx))
        for c, f in S.ROOM_COLUMN_TO_FIELD.items():
            v = r.get(c)
            if v is None:
                continue
            v = _val(v)
            kind = S.ROOM_FIELDS[f]
            old = cur.get(f) if exists else None
            if not exists or not same_value(kind if kind != 'text' else 'str', old, v):
                plan.changes.append(Change(level_id, target, 'room_field', f, old, v, actor=(room or {}).get('name'), index=idx, ptype=kind))
    if room is not None and len(cur_rooms) > len(sheet_rooms):
        listed = set(r['order'] for r in sheet_rooms)
        for i in range(len(cur_rooms)):
            if i + 1 not in listed:
                plan.reports.append('Rooms[%d] ("%s") of %s is not on the Rooms sheet; left as it is.' % (i, cur_rooms[i].get('RoomName', ''), level_id))

    # ---- displays -----------------------------------------------------------------------------
    actors = snap.get('displays', [])
    by_tag, by_name = {}, {}
    for a in actors:
        by_name[a['name']] = a
        did = _actor_display_id(a)
        if did:
            by_tag.setdefault(did, []).append(a)
    positions = auto_positions(model, level_id, snap)
    spans, loc = room_spans(model, level_id, snap)
    sheet_ids = set()
    adopted = set()
    for d in model.displays_of_level(level_id):
        did = d['display_id']
        sheet_ids.add(did)
        target = 'display ' + did
        tagged = by_tag.get(did, [])
        if len(tagged) > 1:
            plan.errors.append('Displays row %d, display "%s": %d actors carry the tag %s%s (%s). Remove the tag from all but one in Unreal.'
                               % (d['_row'], did, len(tagged), S.DEMO_TAG_PREFIX, did, ', '.join(a['name'] for a in tagged)))
            continue
        actor = tagged[0] if tagged else None
        if actor is None and d.get('actor_name'):
            cand = by_name.get(d['actor_name'])
            if cand is None:
                plan.errors.append('Displays row %d, column "actor_name": value "%s": no display actor with that object name in %s (display actors there: %s).'
                                   % (d['_row'], d['actor_name'], plan.map_path, ', '.join(sorted(by_name)) or 'none'))
                continue
            other = _actor_display_id(cand)
            if other and other != did:
                plan.errors.append('Displays row %d, column "actor_name": value "%s": that actor already carries the tag %s%s.'
                                   % (d['_row'], d['actor_name'], S.DEMO_TAG_PREFIX, other))
                continue
            actor = cand
            adopted.add(cand['name'])
            plan.changes.append(Change(level_id, target, 'tag', 'tag', None, S.DEMO_TAG_PREFIX + did, actor=cand['name'], display_id=did))
        if actor is None:
            if d.get('status') == 'hidden':
                plan.reports.append('display %s is hidden and has no actor; not spawned.' % did)
                continue
            pos = positions.get(did)
            if pos is None:
                room_row = model.rooms.get(d['room_id'])
                idx = (room_row.get('order') or 1) - 1
                sx = spans[idx][0] if idx < len(spans) else loc[0]
                p = (d.get('x') if d.get('x') is not None else sx, d.get('y') if d.get('y') is not None else loc[1], d.get('z') if d.get('z') is not None else loc[2])
                pos = (tuple(float(v) for v in p), d.get('yaw') if d.get('yaw') is not None else 0.0)
                if d.get('x') is None or d.get('y') is None:
                    plan.reports.append('display %s will be spawned at the start of its room because its room is manual and x/y are blank.' % did)
            label = ('%02d %s' % (d['number'], d.get('title') or did)) if d.get('number') is not None else (d.get('title') or did)
            plan.changes.append(Change(level_id, target, 'spawn_display', 'create BP_DemoDisplay', None,
                                       {'location': pos[0], 'yaw': pos[1], 'label': label, 'folder': 'Demos/' + d['room_id'], 'tag': S.DEMO_TAG_PREFIX + did},
                                       display_id=did))
            cur_props, cur_labels, cur_loc, cur_yaw, cur_hidden = {}, [], None, None, None
            new_actor = True
        else:
            cur_props = actor.get('props', {})
            cur_labels = [struct_canonical(t, S.LABEL_FIELDS) for t in actor.get('labels_export', [])]
            cur_loc, cur_yaw, cur_hidden = tuple(actor.get('location')), actor.get('yaw'), actor.get('hidden')
            new_actor = False
        aname = actor['name'] if actor else None
        for p, v in desired_display_props(model, d).items():
            kind = S.DISPLAY_PROPS[p]
            old = cur_props.get(p)
            if new_actor or not same_value(kind, old, v):
                plan.changes.append(Change(level_id, target, 'display_prop', p, old if not new_actor else None, v, actor=aname, display_id=did, ptype=kind))
        if new_actor:
            cur_labels = [struct_canonical(t, S.LABEL_FIELDS) for t in snap.get('display_default', {}).get('labels_export', [])]
        for slot, fields in desired_label_fields(model, d, len(cur_labels)).items():
            cur = cur_labels[slot - 1] if slot - 1 < len(cur_labels) else None
            for f, v in fields.items():
                kind = S.LABEL_FIELDS[f]
                old = cur.get(f) if cur else None
                if cur is None or not same_value(kind, old, v):
                    plan.changes.append(Change(level_id, target, 'label_field', 'Labels[%d].%s' % (slot - 1, f), old, v, actor=aname, display_id=did, index=slot - 1, ptype=kind))
        if not new_actor:
            want_loc, want_yaw = None, None
            if did in positions:
                want_loc, want_yaw = positions[did]
            else:
                room_row = model.rooms.get(d['room_id']) or {}
                if room_row.get('layout') != 'auto':
                    if any(d.get(c) is not None for c in ('x', 'y', 'z')):
                        want_loc = (d['x'] if d.get('x') is not None else cur_loc[0],
                                    d['y'] if d.get('y') is not None else cur_loc[1],
                                    d['z'] if d.get('z') is not None else cur_loc[2])
                    if d.get('yaw') is not None:
                        want_yaw = d['yaw']
            if want_loc is not None and not same_value('location', cur_loc, want_loc):
                plan.changes.append(Change(level_id, target, 'location', 'location', cur_loc, tuple(round(float(v), 3) for v in want_loc), actor=aname, display_id=did))
            if want_yaw is not None and not same_value('yaw', cur_yaw, want_yaw):
                plan.changes.append(Change(level_id, target, 'yaw', 'yaw', cur_yaw, float(want_yaw), actor=aname, display_id=did))
        if d.get('status') is not None:
            want_hidden = d['status'] == 'hidden'
            if new_actor:
                if want_hidden:
                    plan.changes.append(Change(level_id, target, 'hidden', 'Hidden In Game', None, True, actor=aname, display_id=did))
            elif bool(cur_hidden) != want_hidden:
                plan.changes.append(Change(level_id, target, 'hidden', 'Hidden In Game', bool(cur_hidden), want_hidden, actor=aname, display_id=did))

    # ---- actors the sheet does not list -------------------------------------------------------
    for a in actors:
        did = _actor_display_id(a)
        if did and did in sheet_ids:
            continue
        if a['name'] in adopted:
            continue
        if did:
            elsewhere = model.displays.get(did)
            if elsewhere:
                why = 'the sheet puts display %s in room %s, which is not in this level' % (did, elsewhere.get('room_id'))
            else:
                why = 'display id %s is not on the Displays sheet' % did
        elif S.PLACEHOLDER_TAG in a.get('tags', []):
            why = 'it carries %s but no %s<id> tag; add its object name to a row\'s actor_name to adopt it' % (S.PLACEHOLDER_TAG, S.DEMO_TAG_PREFIX)
        else:
            continue
        if prune:
            plan.changes.append(Change(level_id, 'actor ' + a['name'], 'delete', 'delete actor', a.get('label'), '(deleted by --prune)', actor=a['name']))
        else:
            plan.reports.append('actor %s ("%s") not managed: %s. Left alone (use --prune to delete).' % (a['name'], a.get('label', ''), why))
    return plan

# ---------------------------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------------------------


def format_table(rows, headers, max_width=60):
    def clip(s):
        s = str(s).replace('\n', '\\n')
        return s if len(s) <= max_width else s[:max_width - 3] + '...'
    rows = [[clip(c) for c in r] for r in rows]
    widths = [len(h) for h in headers]
    for r in rows:
        for i, c in enumerate(r):
            widths[i] = max(widths[i], len(c))
    line = '  '.join(h.ljust(widths[i]) for i, h in enumerate(headers))
    out = [line, '  '.join('-' * w for w in widths)]
    for r in rows:
        out.append('  '.join(c.ljust(widths[i]) for i, c in enumerate(r)))
    return '\n'.join(out)


def format_plan(plans, applied=False):
    lines = []
    total = 0
    for p in plans:
        lines.append('')
        lines.append('== Level %s  (%s)' % (p.level_id, p.map_path))
        for e in p.errors:
            lines.append('  ERROR: ' + e)
        rows = []
        for c in p.changes:
            new = c.new
            if c.kind == 'spawn_display' and isinstance(new, dict):
                new = 'at (%s) yaw %s, label "%s", folder %s' % (fmt_vec3(new['location']), fmt_num(new['yaw']), new['label'], new['folder'])
            rows.append([c.target, c.key, show(c.old), show(new)])
        if rows:
            lines.append(format_table(rows, ['Target', 'Property', 'Old', 'New']))
        else:
            lines.append('  no changes')
        for r in p.reports:
            lines.append('  note: ' + r)
        total += p.change_count
    lines.append('')
    lines.append('%s %d change(s) across %d level(s).' % ('Applied' if applied else 'Would make', total, len(plans)))
    return '\n'.join(lines)

# ---------------------------------------------------------------------------------------------
# Export merge (--export): actor snapshots -> workbook rows
# ---------------------------------------------------------------------------------------------


def _title_regex(fmt):
    if not fmt:
        return None
    out, pos = '', 0
    for m in re.finditer(r'\{(number|title|id)(:[^}]*)?\}', fmt):
        out += re.escape(fmt[pos:m.start()])
        out += {'number': r'(?P<number>\d+)', 'title': r'(?P<title>.*)', 'id': r'(?P<id>.*?)'}[m.group(1)]
        pos = m.end()
    out += re.escape(fmt[pos:])
    return re.compile('^' + out + '$', re.S)


def split_title(text, fmt):
    """Inverse of title_format. Returns (number or None, title) or None if it does not match."""
    rx = _title_regex(fmt)
    if rx is None:
        return (None, text)
    m = rx.match(text or '')
    if not m:
        return None
    gd = m.groupdict()
    return (int(gd['number']) if gd.get('number') else None, gd.get('title', text))


def _style_matches(style, props, title):
    n = 0
    for c, p in S.STYLE_COLUMN_TO_PROP.items():
        v = style.get(c)
        if v is None:
            continue
        if not same_value(S.DISPLAY_PROPS[p], props.get(p), v):
            return -1
        n += 1
    fmt = style.get('title_format')
    if fmt:
        if split_title(title, fmt) is None:
            return -1
        n += 1
    return n


def _cell(kind, v):
    """Canonical value -> workbook cell value."""
    if v is None:
        return None
    if kind == 'textlist':
        return '\n'.join(v) if v else None
    if kind == 'vec3':
        return fmt_vec3(v)
    if kind == 'float':
        return round(float(v), 4)
    return v


def _slug(s):
    s = re.sub(r'[^A-Za-z0-9]+', '', s or '')
    return s or 'Level'


def _records_by_key(records, key):
    return OrderedDict((r[key], r) for r in records if r.get(key) is not None)


def merge_export(tables, snapshots, model=None):
    """tables: {sheet: (headers, records)} of the current workbook (records hold raw cell values).
    snapshots: list of level snapshots, each with 'level_id' (may be None) and 'map_path'.
    Returns ({sheet: [records]}, [report lines]). Only fills new rows and updates cells that are
    already filled; never blanks a cell."""
    report = []
    recs = {s: [dict(r) for r in tables.get(s, ([], []))[1]] for s in S.DATA_SHEETS}
    if model is None:
        full = dict((s, tables.get(s) or ([c.name for c in S.columns(s)], [])) for s in S.DATA_SHEETS)
        model, _ = load_model(full)
    levels = recs['Levels']
    styles = list(model.styles.values())
    sizes = list(model.sizes.values())

    def upd(rec, col, value, what):
        """Update a filled cell if it differs; fill a new row's cell."""
        if value is None:
            return
        cur = rec.get(col)
        if rec.get('_new'):
            rec[col] = value
            return
        if cur is None:
            return
        if _cell_differs(cur, value):
            report.append('%s: %s %s -> %s' % (what, col, show(cur), show(value)))
            rec[col] = value

    for snap in snapshots:
        mp = normalize_asset(snap['map_path'])
        lrec = None
        for r in levels:
            if normalize_asset(r.get('map_path')) == mp or (snap.get('level_id') and r.get('level_id') == snap.get('level_id')):
                lrec = r
                break
        if lrec is None:
            lid = snap.get('level_id') or _slug(mp.rsplit('/', 1)[-1][2:] if mp.rsplit('/', 1)[-1].startswith('L_') else mp.rsplit('/', 1)[-1])
            lrec = {'_new': True, 'level_id': lid, 'map_path': mp}
            levels.append(lrec)
            report.append('Levels: added %s (%s)' % (lid, mp))
        level_id = lrec['level_id']
        room = snap.get('room')
        if snap.get('room_ambiguous') and lrec.get('_new'):
            lrec['room_actor'] = room['name'] if room else None
        if room:
            for c, p in S.LEVEL_COLUMN_TO_PROP.items():
                kind = S.ROOM_ACTOR_PROPS[p]
                upd(lrec, c, _cell(kind, room['props'].get(p)), 'Levels %s' % level_id)
        # rooms
        cur_rooms = [struct_canonical(t, S.ROOM_FIELDS) for t in (room or {}).get('rooms_export', [])]
        room_recs = {}
        for r in recs['Rooms']:
            if r.get('level_id') == level_id and r.get('order') is not None:
                room_recs[int(r['order'])] = r
        spacer = (room or {}).get('props', {}).get('SpacerSize', 0.5)
        loc = tuple((room or {}).get('location') or (0.0, 0.0, 0.0))
        spans, x = [], loc[0]
        for cr in cur_rooms:
            spans.append((x, cr.get('Length', 5)))
            x += (cr.get('Length', 5) + spacer) * S.SEGMENT_CM
        # which room each display is in (by X)
        disp = snap.get('displays', [])

        def room_index(a):
            ax = a['location'][0]
            for i, (sx, L) in enumerate(spans):
                if sx - 1 <= ax <= sx + L * S.SEGMENT_CM + spacer * S.SEGMENT_CM:
                    return i
            if not spans:
                return 0
            return min(range(len(spans)), key=lambda i: abs(spans[i][0] + spans[i][1] * S.SEGMENT_CM / 2 - ax))

        by_room = {}
        for a in disp:
            by_room.setdefault(room_index(a), []).append(a)
        for i, cr in enumerate(cur_rooms):
            rr = room_recs.get(i + 1)
            if rr is None:
                rid = '%s-R%d' % (level_id, i + 1)
                taken = set(r.get('room_id') for r in recs['Rooms'])
                while rid in taken:
                    rid += 'x'
                rr = {'_new': True, 'room_id': rid, 'level_id': level_id, 'order': i + 1}
                fit = _fit_auto(sorted(by_room.get(i, []), key=lambda a: a['location'][0]), spans[i][0], loc)
                if fit:
                    rr.update(fit)
                else:
                    rr['layout'] = 'manual'
                recs['Rooms'].append(rr)
                room_recs[i + 1] = rr
                report.append('Rooms: added %s (Rooms[%d] of %s, layout %s)' % (rid, i, level_id, rr['layout']))
            for c, f in S.ROOM_COLUMN_TO_FIELD.items():
                upd(rr, c, _cell(S.ROOM_FIELDS[f], cr.get(f)), 'Rooms %s' % rr['room_id'])
        # displays
        disp_recs = _records_by_key(recs['Displays'], 'display_id')
        # Object names (BP_DemoDisplay_C_0 ...) repeat from level to level: only adopt rows of this level.
        level_of_room = dict((r.get('room_id'), r.get('level_id')) for r in recs['Rooms'])
        by_actor = dict((r.get('actor_name'), r) for r in recs['Displays']
                        if r.get('actor_name') and level_of_room.get(r.get('room_id')) == level_id)
        for i, actors in sorted(by_room.items()):
            rr = room_recs.get(i + 1)
            room_id = rr['room_id'] if rr else None
            auto = rr is not None and rr.get('layout') == 'auto'
            actors.sort(key=lambda a: a['location'][0])
            for order, a in enumerate(actors, start=1):
                did = _actor_display_id(a)
                drec = disp_recs.get(did) if did else by_actor.get(a['name'])
                props = a.get('props', {})
                title = props.get('Title Text', '')
                if drec is None:
                    best, best_n = None, -1
                    for st in styles:
                        n = _style_matches(st, props, title)
                        if n > best_n:
                            best, best_n = st, n
                    if best_n <= 0:
                        best = None
                    number, ttl = None, title
                    number_from_label = False
                    if best is not None and best.get('title_format'):
                        number, ttl = split_title(title, best['title_format'])
                    if number is None:
                        m = re.match(r'^(\d+)\s+(.*)$', title or '')
                        if m and best is None:
                            number = int(m.group(1))
                        m2 = re.match(r'^(\d+)', a.get('label', ''))
                        if number is None and m2:
                            number = int(m2.group(1))
                            number_from_label = True
                    if not did:
                        base = '%s-%02d' % (level_id, number) if number is not None else '%s-%s' % (level_id, _slug(a['name']))
                        did, k = base, 1
                        while did in disp_recs:
                            k += 1
                            did = '%s-%d' % (base, k)
                    drec = {'_new': True, 'display_id': did, 'room_id': room_id, 'order': order, 'number': number, 'title': ttl}
                    if not _actor_display_id(a):
                        drec['actor_name'] = a['name']
                    if best is not None:
                        drec['style'] = best['style_id']
                    size = None
                    for sz in sizes:
                        if all(same_value('float', props.get(p), sz.get(c)) for c, p in (('width', 'Width'), ('depth', 'Depth'), ('height', 'Height'))):
                            size = sz
                            break
                    if size is not None:
                        drec['size'] = size['size_id']
                    else:
                        for c, p in (('width', 'Width'), ('depth', 'Depth'), ('height', 'Height')):
                            drec[c] = _cell('float', props.get(p))
                    drec['grid_y'] = props.get('GridY')
                    drec['status'] = 'hidden' if a.get('hidden') else ('built' if props.get('PCGDemoGraph') else 'planned')
                    if not auto:
                        drec['x'], drec['y'], drec['z'] = (round(v, 3) for v in a['location'])
                        drec['yaw'] = round(a.get('yaw') or 0.0, 3)
                    if number_from_label:
                        drec['notes'] = 'Imported: the title on the actor carries no station number; number taken from the actor label "%s".' % a.get('label', '')
                    disp_recs[did] = drec
                    recs['Displays'].append(drec)
                    report.append('Displays: added %s (%s, "%s")' % (did, a['name'], title))
                    # fill the content cells below through upd (new row => filled)
                else:
                    did = drec['display_id']
                    st = model.styles.get(drec.get('style'))
                    if drec.get('title') is not None:
                        sp = split_title(title, st.get('title_format') if st else None)
                        if sp is None:
                            report.append('Displays %s: title on the actor %s does not match style %s\'s title_format; title cell left as it is.' % (did, _quote(title), drec.get('style')))
                        else:
                            upd(drec, 'title', sp[1], 'Displays %s' % did)
                            if sp[0] is not None:
                                upd(drec, 'number', sp[0], 'Displays %s' % did)
                    for c, p in (('width', 'Width'), ('depth', 'Depth'), ('height', 'Height'), ('grid_y', 'GridY')):
                        upd(drec, c, _cell(S.DISPLAY_PROPS[p], props.get(p)), 'Displays %s' % did)
                    if not auto:
                        for c, v in zip(('x', 'y', 'z'), a['location']):
                            upd(drec, c, round(v, 3), 'Displays %s' % did)
                        upd(drec, 'yaw', round(a.get('yaw') or 0.0, 3), 'Displays %s' % did)
                    if a.get('hidden') and drec.get('status') != 'hidden':
                        report.append('Displays %s: actor is hidden in game but status is %s.' % (did, drec.get('status')))
                desc = props.get('Description Text')
                upd(drec, 'description', _cell('textlist', tuple(desc)) if desc else None, 'Displays %s' % did)
                upd(drec, 'doc_link', props.get('OfficialDocumentationLink') or None, 'Displays %s' % did)
                upd(drec, 'pcg_graph', props.get('PCGDemoGraph') or None, 'Displays %s' % did)
                # labels
                labels = [struct_canonical(t, S.LABEL_FIELDS) for t in a.get('labels_export', [])]
                for slot, lb in enumerate(labels, start=1):
                    lrow = None
                    for r in recs['Labels']:
                        if r.get('display_id') == did and r.get('slot') is not None and int(r['slot']) == slot:
                            lrow = r
                    vals = dict((c, lb.get(f) or None) for c, f in S.LABEL_COLUMN_TO_FIELD.items())
                    if lrow is None:
                        if not any(vals.values()):
                            continue
                        lrow = {'_new': True, 'display_id': did, 'slot': slot}
                        recs['Labels'].append(lrow)
                        report.append('Labels: added %s slot %d' % (did, slot))
                    for c, v in vals.items():
                        upd(lrow, c, v, 'Labels %s/%d' % (did, slot))
    for s in recs:
        for r in recs[s]:
            r.pop('_new', None)
    return recs, report


def _cell_differs(cur, value):
    if isinstance(value, float) or isinstance(cur, float):
        try:
            return abs(float(cur) - float(value)) > 1e-3
        except (TypeError, ValueError):
            return True
    return str(cur).strip() != str(value).strip()


def _fit_auto(actors, room_start, loc):
    """Try to describe the displays of one room as an auto layout. Returns column values or None."""
    vis = [a for a in actors if not a.get('hidden')]
    if not vis:
        return None
    ys = set(round(a['location'][1], 1) for a in vis)
    yaws = set(round((a.get('yaw') or 0.0) % 360.0, 1) for a in vis)
    zs = set(round(a['location'][2], 1) for a in vis)
    if len(ys) != 1 or len(yaws) != 1 or zs != {round(loc[2], 1)}:
        return None
    yaw = yaws.pop()
    y = ys.pop()
    if abs(yaw - 270.0) < 0.1:
        wall, off = '+Y', y - loc[1]
    elif abs(yaw - 90.0) < 0.1:
        wall, off = '-Y', loc[1] - y
    else:
        return None
    xs = [a['location'][0] for a in vis]
    first = xs[0] - room_start
    spacing = (xs[1] - xs[0]) if len(xs) > 1 else None
    for i in range(1, len(xs)):
        if abs((xs[i] - xs[i - 1]) - spacing) > 1.0:
            return None
    out = {'layout': 'auto', 'wall': wall, 'first_offset': round(first, 3), 'wall_offset': round(off, 3)}
    if spacing is not None:
        out['spacing'] = round(spacing, 3)
    return out

# ---------------------------------------------------------------------------------------------
# CSV snapshots
# ---------------------------------------------------------------------------------------------


def csv_folder_for(workbook_path):
    base = os.path.splitext(os.path.basename(workbook_path))[0]
    return os.path.join(os.path.dirname(os.path.abspath(workbook_path)), base + '_csv')


def write_csv_snapshots(raw_sheets, workbook_path):
    """raw_sheets: {sheet: [[cell, ...], ...]} (xlsx_reader.read_workbook). Writes <Book>_csv/<Sheet>.csv."""
    folder = csv_folder_for(workbook_path)
    if not os.path.isdir(folder):
        os.makedirs(folder)
    written = []
    for name, rows in raw_sheets.items():
        path = os.path.join(folder, re.sub(r'[^A-Za-z0-9_\-]+', '_', name) + '.csv')
        width = max([len(r) for r in rows] + [0])
        with open(path, 'w', newline='', encoding='utf-8') as f:
            w = csv.writer(f, lineterminator='\n')
            for r in rows:
                w.writerow([_csv_cell(c) for c in (list(r) + [None] * (width - len(r)))])
        written.append(path)
    return written


def _csv_cell(v):
    if v is None:
        return ''
    if isinstance(v, bool):
        return 'TRUE' if v else 'FALSE'
    if isinstance(v, float):
        return fmt_num(v)
    return str(v)
