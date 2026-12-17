"""Self-test for the MuseumLayout reader, validation, planning and export merge. Pure Python, no Unreal.

  python test_layout_core.py        (or: python -m unittest test_layout_core -v)
"""

import copy
import io
import os
import sys
import tempfile
import unittest
import zipfile

sys.dont_write_bytecode = True   # keep __pycache__ out of the tool folder
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import layout_core as C  # noqa: E402
import layout_schema as S  # noqa: E402
import xlsx_reader  # noqa: E402

# ---------------------------------------------------------------------------------------------
# A hand-made .xlsx (no openpyxl): sheets deliberately out of order in the rels, shared strings with
# rich text, an inline string, numbers, booleans, a formula string result, blank cells, gaps.
# ---------------------------------------------------------------------------------------------

_WB = '''<?xml version="1.0" encoding="UTF-8"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<sheets><sheet name="ReadMe" sheetId="1" r:id="rId7"/><sheet name="Displays" sheetId="2" r:id="rId3"/></sheets></workbook>'''
_RELS = '''<?xml version="1.0" encoding="UTF-8"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet9.xml"/>
<Relationship Id="rId7" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/xl/worksheets/sheet1.xml"/>
</Relationships>'''
_SST = '''<?xml version="1.0" encoding="UTF-8"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4">
<si><t>display_id</t></si><si><t>title</t></si>
<si><r><rPr><b/></rPr><t>Rich </t></r><r><t xml:space="preserve">Title</t></r></si>
<si><t>line 1
line 2</t></si></sst>'''
_SHEET9 = '''<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>
<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="inlineStr"><is><t>number</t></is></c><c r="D1" t="inlineStr"><is><t>flag</t></is></c><c r="E1" t="inlineStr"><is><t>desc</t></is></c><c r="F1" t="inlineStr"><is><t>calc</t></is></c></row>
<row r="2"><c r="A2" t="inlineStr"><is><t>D-01</t></is></c><c r="B2" t="s"><v>2</v></c><c r="C2"><v>7</v></c><c r="D2" t="b"><v>1</v></c><c r="E2" t="s"><v>3</v></c><c r="F2" t="str"><f>A2&amp;"x"</f><v>D-01x</v></c></row>
<row r="4"><c r="A4" t="inlineStr"><is><t>D-02</t></is></c><c r="C4"><v>2.5</v></c><c r="D4" t="b"><v>0</v></c></row>
<row r="5"><c r="B5"/></row>
</sheetData></worksheet>'''
_SHEET1 = '''<?xml version="1.0" encoding="UTF-8"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>hello</t></is></c></row></sheetData></worksheet>'''


def make_xlsx(path):
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('xl/workbook.xml', _WB)
        z.writestr('xl/_rels/workbook.xml.rels', _RELS)
        z.writestr('xl/sharedStrings.xml', _SST)
        z.writestr('xl/worksheets/sheet9.xml', _SHEET9)
        z.writestr('xl/worksheets/sheet1.xml', _SHEET1)


class ReaderTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp()
        self.path = os.path.join(self.tmp, 'book.xlsx')
        make_xlsx(self.path)

    def test_sheets_by_name_through_rels(self):
        wb = xlsx_reader.read_workbook(self.path)
        self.assertEqual(list(wb), ['ReadMe', 'Displays'])
        self.assertEqual(wb['ReadMe'][0][0], 'hello')

    def test_cell_types(self):
        headers, recs = xlsx_reader.read_tables(self.path)['Displays']
        self.assertEqual(headers, ['display_id', 'title', 'number', 'flag', 'desc', 'calc'])
        self.assertEqual(len(recs), 2)                     # row 3 missing, row 5 blank -> skipped
        r = recs[0]
        self.assertEqual(r['title'], 'Rich Title')         # rich text runs joined
        self.assertEqual(r['number'], 7)
        self.assertIsInstance(r['number'], int)
        self.assertIs(r['flag'], True)
        self.assertEqual(r['desc'], 'line 1\nline 2')
        self.assertEqual(r['calc'], 'D-01x')               # formula string result
        r2 = recs[1]
        self.assertEqual(r2['_row'], 4)
        self.assertEqual(r2['number'], 2.5)
        self.assertIs(r2['flag'], False)
        self.assertIsNone(r2['title'])                     # blank cell

    def test_csv_snapshot(self):
        written = C.write_csv_snapshots(xlsx_reader.read_workbook(self.path), self.path)
        self.assertEqual(len(written), 2)
        with io.open(os.path.join(self.tmp, 'book_csv', 'Displays.csv'), encoding='utf-8') as f:
            text = f.read()
        self.assertIn('D-01,Rich Title,7,TRUE,"line 1\nline 2",D-01x', text)

    def test_column_letters(self):
        for i in (0, 25, 26, 51, 52, 701, 702):
            self.assertEqual(xlsx_reader.column_index(xlsx_reader.column_letters(i)), i)

# ---------------------------------------------------------------------------------------------
# Fixtures: a workbook as tables, and fake actor snapshots
# ---------------------------------------------------------------------------------------------


ROOM_T = ('(RoomName_4_ECF525414A31AB6C81EBD9B349306ACF=NSLOCTEXT("", "5387E89C48ED312C44F8EC8F3EE4EAEC", "PCGUtils | Core Utilities"),'
          'Length_70_F0CC0EC64F66EDBFB0AB1A8828711165=12,Width_71_A71DCDC64CA882B0CDE0F4B18304CB19=40,Height_72_B90D241C439F2BC45E4CC9A25CCEF776=11,'
          'WallDrop_54_BAF4A5F24D211E9E665818B684F048C0=NewEnumerator1,Pillar_31_5247CA9C46719D7B99B0BC97B21CDC60=True,'
          'SubPillar_33_15FAE43D41C8952742EBC3B9F66B6726=True,Roof_56_B995F9E54122D8B02870F3B3481CAAFF=False,'
          'EnclosedLeft_52_7CA68FA74A6B781B63A73EB14156F1B2=True,EnclosedRight_53_D3925E8240931D1CB859E4A08B59B730=True,'
          'RoofDrop_63_CAD3973E4869AFDA6D1AEEB848504CEB=1.500000,LightRoom_60_9E4F32B041C9953AE55358A2976C2366=('
          'Enabled_1_6DC5CA0A4C4722F6B64EFAB1BE136A03=False,IntensityShift_8_CA9C3D6446A53A7F6A308DBC228085E3=0.000000,'
          'Tint_7_3F258498485928389BD349A6CDC2B6DA=(R=0.000000,G=0.000000,B=0.000000,A=0.000000)))')
LABEL_T = ('(LabelText_15_5584CC714D563E7751E39E9CC2CAA3BF="",LabelTextColor_5_81E70BAD444FEDC0F300F68ED26376D7=(R=1.000000,G=1.000000,B=1.000000,A=1.000000),'
           'VertTextAlignment_11_349BFE284E62AEADAE6034B463352CBC=VAlign_Center,WorldSize_14_E5F4740F400F6654B2252A8B9BED03B3=25.000000,'
           'Subtitle_18_CAC949854085028D59516480E2BCFDA4="",DocumentationLink_26_C017F1B549F8DDB06DEA089A98BEB808="")')


def headers(sheet):
    return [c.name for c in S.columns(sheet)]


def rec(sheet, row, **kw):
    r = dict((h, None) for h in headers(sheet))
    r.update(kw)
    r['_row'] = row
    return r


def base_tables():
    return {
        'Levels': (headers('Levels'), [rec('Levels', 2, level_id='Core', map_path='/Game/Examples/CoreUtilities/L_CoreUtilities')]),
        'Rooms': (headers('Rooms'), [rec('Rooms', 2, room_id='Core-R1', level_id='Core', order=1, room_name='PCGUtils | Core Utilities',
                                         length=12, layout='auto', wall='+Y', first_offset=2400, spacing=2600, wall_offset=1800)]),
        'Displays': (headers('Displays'), [
            rec('Displays', 2, display_id='Core-01', room_id='Core-R1', order=1, number=1, title='PCG Actor & Markers', style='Station', size='Station', grid_y=2, status='planned'),
            rec('Displays', 3, display_id='Core-02', room_id='Core-R1', order=2, number=2, title='Splines & Shape Paths', style='Station', size='Station', status='planned'),
        ]),
        'Labels': (headers('Labels'), []),
        'Styles': (headers('Styles'), [rec('Styles', 2, style_id='Station', title_format='{number:02d}  {title}', title_scale=150, text_alignment='Center', text_offset='80, 0, -100')]),
        'Sizes': (headers('Sizes'), [rec('Sizes', 2, size_id='Station', width=22, depth=14, height=6)]),
    }


def display_actor(name, did, title, x, y=1800.0, yaw=-90.0, extra_tags=(), **props):
    p = {'Title Text': title, 'Description Text': (), 'OfficialDocumentationLink': '', 'PCGDemoGraph': '',
         'Width': 22.0, 'Depth': 14.0, 'Height': 6.0, 'GridY': 2, 'Title Scale': 150.0, 'Title Colour': '#FFFFFF',
         'Description Scale': 15.0, 'Description Colour': '#FFFFFF', 'Text Alignment': 'Center', 'Text offset': (80.0, 0.0, -100.0),
         'Number of lines between paragraphs': 2, 'Colour': 'Custom', 'Custom Colour': '#6B6B6B', 'Floor Text': False}
    p.update(props)
    tags = ([S.DEMO_TAG_PREFIX + did] if did else []) + list(extra_tags)
    return {'name': name, 'label': title, 'tags': tags, 'location': [x, y, 0.0], 'yaw': yaw, 'hidden': False,
            'props': p, 'labels_export': [LABEL_T, LABEL_T]}


def base_snapshot():
    return {
        'level_id': 'Core', 'map_path': '/Game/Examples/CoreUtilities/L_CoreUtilities',
        'room': {'name': 'BP_DemoRoom_C_1', 'label': 'BP_DemoRoom', 'tags': [], 'location': [0.0, 0.0, 0.0], 'yaw': 0.0,
                 'props': {'Logo': '/Game/Onboarding/Global/DemoRoom/Meshes/PA_Logo_3D', 'Floor Color': '#8AB8FF',
                           'Room Spacer Color': '#3651C1', 'SpacerSize': 0.5, 'Draw Start Wall': True, 'Draw End Wall': True},
                 'rooms_export': [ROOM_T]},
        'room_default': {'props': {'Logo': '/Game/Onboarding/Global/DemoRoom/Meshes/UELogo', 'Floor Color': '#000000',
                                   'Room Spacer Color': '#1B1B1B', 'SpacerSize': 0.5, 'Draw Start Wall': True, 'Draw End Wall': True},
                         'rooms_export': [ROOM_T.replace('=12,', '=5,')], 'location': [0.0, 0.0, 0.0]},
        'display_default': {'labels_export': [LABEL_T]},
        'displays': [display_actor('BP_DemoDisplay_C_0', 'Core-01', '01  PCG Actor & Markers', 2400.0),
                     display_actor('BP_DemoDisplay_C_1', 'Core-02', '02  Splines & Shape Paths', 5000.0, GridY=2)],
    }


def model_of(tables, asset_exists=None):
    m, issues = C.load_model(tables, asset_exists)
    return m, issues


def simulate_apply(plan, snap):
    """Apply a plan to a fake snapshot the way museum_layout_unreal.apply_plan does to actors."""
    snap = copy.deepcopy(snap)
    by_did = {}
    for a in snap['displays']:
        did = C._actor_display_id(a)
        if did:
            by_did[did] = a
    room_fields, label_fields = {}, {}
    for ch in plan.changes:
        if ch.kind == 'spawn_room':
            snap['room'] = copy.deepcopy(snap['room_default'])
            snap['room'].update({'name': 'BP_DemoRoom_new', 'tags': [S.ROOM_TAG], 'label': 'BP_DemoRoom'})
        elif ch.kind == 'spawn_display':
            v = ch.new
            a = display_actor('Spawned_' + ch.display_id, None, '', v['location'][0], v['location'][1], v['yaw'])
            a['location'] = list(v['location'])
            a['tags'] = [v['tag']]
            a['labels_export'] = list(snap['display_default']['labels_export'])
            snap['displays'].append(a)
            by_did[ch.display_id] = a
    for ch in plan.changes:
        if ch.kind == 'tag':
            a = [x for x in snap['displays'] if x['name'] == ch.actor][0]
            a['tags'].append(ch.new)
            by_did[ch.display_id] = a
        elif ch.kind == 'display_prop':
            by_did[ch.display_id]['props'][ch.key] = ch.new
        elif ch.kind == 'location':
            by_did[ch.display_id]['location'] = list(ch.new)
        elif ch.kind == 'yaw':
            by_did[ch.display_id]['yaw'] = ch.new
        elif ch.kind == 'hidden':
            by_did[ch.display_id]['hidden'] = ch.new
        elif ch.kind == 'room_prop':
            snap['room']['props'][ch.key] = ch.new
        elif ch.kind == 'room_field':
            d = room_fields.setdefault(ch.index, {})
            if ch.key != '(add Rooms element)':
                d[ch.key] = ch.new
        elif ch.kind == 'label_field':
            label_fields.setdefault(ch.display_id, {}).setdefault(ch.index, {})[ch.key.split('.', 1)[1]] = ch.new
        elif ch.kind == 'delete':
            snap['displays'] = [a for a in snap['displays'] if a['name'] != ch.actor]
    arr = snap['room']['rooms_export'] if snap.get('room') else []
    for idx in sorted(room_fields):
        while len(arr) <= idx:
            arr.append(snap['room_default']['rooms_export'][0])
        arr[idx] = C.struct_with_changes(arr[idx], room_fields[idx], S.ROOM_FIELDS)
    for did, slots in label_fields.items():
        la = by_did[did]['labels_export']
        for idx in sorted(slots):
            while len(la) <= idx:
                la.append(snap['display_default']['labels_export'][0])
            la[idx] = C.struct_with_changes(la[idx], slots[idx], S.LABEL_FIELDS)
    return snap


class ValueTests(unittest.TestCase):
    def test_colour_round_trip_is_stable(self):
        for b in range(256):
            h = C.bytes_to_hex(b, b, b)
            self.assertEqual(C.linear_to_hex(*C.hex_to_linear(h)), h)

    def test_known_linear_colour(self):
        # BP_DemoRoom "Floor Color" on the presentation levels
        self.assertEqual(C.linear_to_hex(0.259046, 0.480425, 1.0), '#8BB8FF')

    def test_struct_parse_and_replace(self):
        f = C.struct_canonical(ROOM_T, S.ROOM_FIELDS)
        self.assertEqual(f['RoomName'], 'PCGUtils | Core Utilities')
        self.assertEqual(f['Length'], 12)
        self.assertEqual(f['WallDrop'], 'Partial')
        self.assertEqual(f['LightRoom.Enabled'], False)
        self.assertEqual(f['RoofDrop'], 1.5)
        t2 = C.struct_with_changes(ROOM_T, {'RoomName': 'A "quoted", name', 'Length': 8, 'WallDrop': 'Open', 'LightRoom.Tint': '#FF8000'}, S.ROOM_FIELDS)
        f2 = C.struct_canonical(t2, S.ROOM_FIELDS)
        self.assertEqual(f2['RoomName'], 'A "quoted", name')
        self.assertEqual(f2['Length'], 8)
        self.assertEqual(f2['WallDrop'], 'Open')
        self.assertEqual(f2['LightRoom.Tint'], '#FF8000')
        self.assertIn('NewEnumerator2', t2)
        self.assertEqual(f2['Height'], 11)        # untouched fields kept

    def test_asset_normalisation(self):
        self.assertEqual(C.normalize_asset('/Game/A/B.B'), '/Game/A/B')
        self.assertEqual(C.normalize_asset("PCGGraph'/Game/A/B.B'"), '/Game/A/B')
        self.assertEqual(C.normalize_asset('None'), '')

    def test_title_inverse(self):
        self.assertEqual(C.split_title('01  PCG Actor & Markers', '{number:02d}  {title}'), (1, 'PCG Actor & Markers'))
        self.assertIsNone(C.split_title('TITLE HERE', '{number:02d}  {title}'))


class ValidationTests(unittest.TestCase):
    def issues_for(self, mutate, asset_exists=None):
        t = base_tables()
        mutate(t)
        m, issues = model_of(t, asset_exists)
        return [str(i) for i in issues if i.severity == 'error']

    def test_clean_tables_have_no_errors(self):
        self.assertEqual(self.issues_for(lambda t: None), [])

    def test_duplicate_id(self):
        def mut(t):
            t['Displays'][1].append(rec('Displays', 4, display_id='Core-01', room_id='Core-R1'))
        errs = self.issues_for(mut)
        self.assertEqual(len(errs), 1)
        self.assertIn('Displays row 4, column "display_id": value "Core-01": duplicate id; it is already used on row 2', errs[0])

    def test_unknown_room_and_level(self):
        def mut(t):
            t['Displays'][1][0]['room_id'] = 'Nope'
            t['Rooms'][1][0]['level_id'] = 'Gone'
        errs = self.issues_for(mut)
        self.assertTrue(any('Displays row 2, column "room_id": value "Nope": is not a room_id on sheet Rooms (known: Core-R1)' in e for e in errs), errs)
        self.assertTrue(any('Rooms row 2, column "level_id": value "Gone": is not a level_id on sheet Levels (known: Core)' in e for e in errs), errs)

    def test_bad_enum_lists_allowed_values(self):
        def mut(t):
            t['Displays'][1][0]['status'] = 'done'
        errs = self.issues_for(mut)
        self.assertEqual(errs, ['ERROR: Displays row 2, column "status": value "done": is not allowed; use one of: planned, built, hidden.'])

    def test_missing_asset(self):
        def mut(t):
            t['Displays'][1][0]['pcg_graph'] = '/Game/Nowhere/PCG_Missing'
        errs = self.issues_for(mut, asset_exists=lambda p: p != '/Game/Nowhere/PCG_Missing')
        self.assertEqual(len(errs), 1)
        self.assertIn('column "pcg_graph": value "/Game/Nowhere/PCG_Missing": no asset exists at this path', errs[0])

    def test_each_invariant_reported_separately(self):
        def mut(t):
            r = t['Rooms'][1][0]
            r['wall'] = None
            r['wall_offset'] = None
        errs = self.issues_for(mut)
        self.assertEqual(len(errs), 2)
        self.assertTrue(any('column "wall": is required when layout is auto.' in e for e in errs))
        self.assertTrue(any('column "wall_offset": is required when layout is auto.' in e for e in errs))

    def test_number_needed_by_title_format(self):
        def mut(t):
            t['Displays'][1][0]['number'] = None
        errs = self.issues_for(mut)
        self.assertEqual(len(errs), 1)
        self.assertIn('column "number": is blank but style "Station" has title_format', errs[0])

    def test_bad_types(self):
        def mut(t):
            t['Displays'][1][0]['width'] = 'wide'
            t['Displays'][1][0]['doc_link'] = 'www.example.com'
            t['Styles'][1][0]['title_colour'] = 'white'
            t['Rooms'][1][0]['order'] = 1.5
        errs = self.issues_for(mut)
        self.assertEqual(len(errs), 4, errs)

    def test_duplicate_label_slot_and_room_order(self):
        def mut(t):
            t['Labels'][1].extend([rec('Labels', 2, display_id='Core-01', slot=1, label_text='A'),
                                   rec('Labels', 3, display_id='Core-01', slot=1, label_text='B')])
            t['Rooms'][1].append(rec('Rooms', 3, room_id='Core-R2', level_id='Core', order=1))
        errs = self.issues_for(mut)
        self.assertEqual(len(errs), 2, errs)

    def test_bad_id_characters(self):
        def mut(t):
            t['Displays'][1][0]['display_id'] = 'Core 01'
        errs = self.issues_for(mut)
        self.assertTrue(errs and 'ids may only use letters, digits' in errs[0])


class PlanTests(unittest.TestCase):
    def plan(self, tables=None, snap=None, prune=False):
        m, issues = model_of(tables or base_tables())
        self.assertEqual([str(i) for i in issues if i.severity == 'error'], [])
        return C.plan_level(m, 'Core', snap or base_snapshot(), prune=prune), m

    def test_matching_sheet_gives_zero_changes(self):
        p, _ = self.plan()
        self.assertEqual(p.change_count, 0, C.format_plan([p]))
        self.assertEqual(p.errors, [])

    def test_title_change_is_one_change_with_old_and_new(self):
        t = base_tables()
        t['Displays'][1][0]['title'] = 'Actors and Markers'
        p, _ = self.plan(t)
        self.assertEqual(p.change_count, 1)
        ch = p.changes[0]
        self.assertEqual((ch.key, ch.old, ch.new), ('Title Text', '01  PCG Actor & Markers', '01  Actors and Markers'))

    def test_blank_cell_never_clears(self):
        snap = base_snapshot()
        snap['displays'][0]['props']['OfficialDocumentationLink'] = 'https://example.com/docs'
        snap['displays'][0]['props']['Description Text'] = ('kept',)
        p, _ = self.plan(snap=snap)
        self.assertEqual(p.change_count, 0)

    def test_clear_token_clears(self):
        snap = base_snapshot()
        snap['displays'][0]['props']['OfficialDocumentationLink'] = 'https://example.com/docs'
        t = base_tables()
        t['Displays'][1][0]['doc_link'] = '(clear)'
        p, _ = self.plan(t, snap)
        self.assertEqual([(c.key, c.new) for c in p.changes], [('OfficialDocumentationLink', '')])

    def test_missing_actor_is_spawned_then_converges(self):
        t = base_tables()
        t['Displays'][1].append(rec('Displays', 4, display_id='Core-03', room_id='Core-R1', order=3, number=3, title='Volumes',
                                    style='Station', size='Station', description='Line A\nLine B'))
        snap = base_snapshot()
        p, m = self.plan(t, snap)
        spawns = [c for c in p.changes if c.kind == 'spawn_display']
        self.assertEqual(len(spawns), 1)
        self.assertEqual(tuple(spawns[0].new['location']), (2400 + 2 * 2600, 1800, 0))
        self.assertEqual(spawns[0].new['yaw'], -90.0)
        after = simulate_apply(p, snap)
        p2 = C.plan_level(m, 'Core', after)
        self.assertEqual(p2.change_count, 0, C.format_plan([p2]))

    def test_unlisted_tagged_actor_reported_not_deleted(self):
        snap = base_snapshot()
        snap['displays'].append(display_actor('BP_DemoDisplay_C_9', 'Old-99', 'gone', 9000.0))
        snap['displays'].append(display_actor('BP_DemoDisplay_C_8', None, 'untagged placeholder', 9500.0, extra_tags=[S.PLACEHOLDER_TAG]))
        p, _ = self.plan(snap=snap)
        self.assertEqual(p.change_count, 0)
        self.assertEqual(len(p.reports), 2)
        self.assertTrue(any('display id Old-99 is not on the Displays sheet' in r for r in p.reports))
        p2, _ = self.plan(snap=snap, prune=True)
        self.assertEqual(sorted(c.actor for c in p2.changes if c.kind == 'delete'), ['BP_DemoDisplay_C_8', 'BP_DemoDisplay_C_9'])

    def test_adopt_by_actor_name(self):
        snap = base_snapshot()
        snap['displays'][1]['tags'] = [S.PLACEHOLDER_TAG]
        t = base_tables()
        t['Displays'][1][1]['actor_name'] = 'BP_DemoDisplay_C_1'
        p, m = self.plan(t, snap)
        self.assertEqual([(c.kind, c.new) for c in p.changes], [('tag', 'PCGUtils.Demo.Core-02')])
        self.assertEqual(p.reports, [])
        p2 = C.plan_level(m, 'Core', simulate_apply(p, snap))
        self.assertEqual(p2.change_count, 0)

    def test_duplicate_tag_is_a_level_error(self):
        snap = base_snapshot()
        snap['displays'].append(display_actor('BP_DemoDisplay_C_5', 'Core-01', 'copy', 7000.0))
        p, _ = self.plan(snap=snap)
        self.assertEqual(len(p.errors), 1)
        self.assertIn('2 actors carry the tag PCGUtils.Demo.Core-01', p.errors[0])

    def test_auto_layout_with_spacer_and_alternate(self):
        t = base_tables()
        t['Levels'][1][0]['spacer_size'] = 0.5
        t['Rooms'][1].append(rec('Rooms', 3, room_id='Core-R2', level_id='Core', order=2, length=4, layout='auto', wall='alternate',
                                 first_offset=500, wall_offset=1500))
        t['Displays'][1].extend([rec('Displays', 4, display_id='R2-a', room_id='Core-R2', order=1),
                                 rec('Displays', 5, display_id='R2-b', room_id='Core-R2', order=2),
                                 rec('Displays', 6, display_id='R2-c', room_id='Core-R2', order=3, offset_y=10)])
        m, _ = model_of(t)
        pos = C.auto_positions(m, 'Core', base_snapshot())
        start = 12 * 1000 + 0.5 * 1000            # second room starts after room 1 plus the spacer
        self.assertEqual(pos['R2-a'], ((start + 500, 1500.0, 0.0), -90.0))
        self.assertEqual(pos['R2-b'], ((start + 2000, -1500.0, 0.0), 90.0))      # even spread over 4000 - 2*500
        self.assertEqual(pos['R2-c'], ((start + 3500, 1510.0, 0.0), -90.0))
        p = C.plan_level(m, 'Core', base_snapshot())
        self.assertTrue(any(c.key == '(add Rooms element)' for c in p.changes))

    def test_hidden_status(self):
        t = base_tables()
        t['Displays'][1][1]['status'] = 'hidden'
        t['Displays'][1].append(rec('Displays', 4, display_id='Core-09', room_id='Core-R1', status='hidden', title='later'))
        p, _ = self.plan(t)
        self.assertEqual([(c.kind, c.display_id, c.new) for c in p.changes], [('hidden', 'Core-02', True)])
        self.assertTrue(any('Core-09 is hidden and has no actor; not spawned' in r for r in p.reports))

    def test_room_fields_and_labels(self):
        t = base_tables()
        t['Rooms'][1][0]['wall_drop'] = 'Closed'
        t['Rooms'][1][0]['light_tint'] = '#FF0000'
        t['Labels'][1].append(rec('Labels', 2, display_id='Core-01', slot=3, label_text='Get Actor Data', doc_link='https://example.com/node'))
        snap = base_snapshot()
        p, m = self.plan(t, snap)
        keys = sorted(c.key for c in p.changes)
        self.assertEqual(keys, ['Labels[2].DocumentationLink', 'Labels[2].LabelText', 'LightRoom.Tint', 'WallDrop'])
        p2 = C.plan_level(m, 'Core', simulate_apply(p, snap))
        self.assertEqual(p2.change_count, 0, C.format_plan([p2]))

    def test_missing_room_actor_is_spawned(self):
        snap = base_snapshot()
        snap['room'] = None
        p, m = self.plan(snap=snap)
        self.assertEqual(p.changes[0].kind, 'spawn_room')
        p2 = C.plan_level(m, 'Core', simulate_apply(p, snap))
        self.assertEqual(p2.change_count, 0, C.format_plan([p2]))


class ExportTests(unittest.TestCase):
    def empty_tables(self):
        t = dict((s, (headers(s), [])) for s in S.DATA_SHEETS)
        t['Styles'] = base_tables()['Styles']
        t['Sizes'] = base_tables()['Sizes']
        return t

    def test_export_prefills_then_only_tags_then_zero(self):
        snap = base_snapshot()
        for a in snap['displays']:
            a['tags'] = [S.PLACEHOLDER_TAG]           # the November stations carry no id tag yet
        snap['level_id'] = None
        recs, report = C.merge_export(self.empty_tables(), [snap])
        self.assertEqual(len(recs['Levels']), 1)
        self.assertEqual(recs['Levels'][0]['level_id'], 'CoreUtilities')
        room = recs['Rooms'][0]
        self.assertEqual((room['layout'], room['wall'], room['first_offset'], room['spacing'], room['wall_offset']), ('auto', '+Y', 2400.0, 2600.0, 1800.0))
        ds = recs['Displays']
        self.assertEqual([d['display_id'] for d in ds], ['CoreUtilities-01', 'CoreUtilities-02'])
        self.assertEqual((ds[0]['number'], ds[0]['title'], ds[0]['style'], ds[0]['size']), (1, 'PCG Actor & Markers', 'Station', 'Station'))
        self.assertEqual(ds[0]['actor_name'], 'BP_DemoDisplay_C_0')
        # the merged rows must validate and plan to nothing but the adoption tags
        tables = dict((s, (headers(s), [dict(r, _row=i + 2) for i, r in enumerate(recs[s])])) for s in S.DATA_SHEETS)
        m, issues = model_of(tables)
        self.assertEqual([str(i) for i in issues if i.severity == 'error'], [])
        snap['level_id'] = 'CoreUtilities'
        p = C.plan_level(m, 'CoreUtilities', snap)
        self.assertEqual(sorted(c.kind for c in p.changes), ['tag', 'tag'], C.format_plan([p]))
        p2 = C.plan_level(m, 'CoreUtilities', simulate_apply(p, snap))
        self.assertEqual(p2.change_count, 0, C.format_plan([p2]))

    def test_export_manual_room_and_unmatched_title(self):
        snap = base_snapshot()
        snap['displays'][1]['location'] = [5270.0, -1360.0, 0.0]
        snap['displays'][1]['yaw'] = 90.0
        snap['displays'][1]['label'] = '02_Remesh & Self Union'
        snap['displays'][1]['props']['Title Text'] = 'TITLE HERE'
        snap['displays'][1]['props']['Text Alignment'] = 'Left'
        snap['displays'][1]['props']['Description Text'] = ('- Description HERE', '- bullet here')
        for a in snap['displays']:
            a['tags'] = [S.PLACEHOLDER_TAG]
        recs, _ = C.merge_export(self.empty_tables(), [snap])
        self.assertEqual(recs['Rooms'][0]['layout'], 'manual')
        d2 = recs['Displays'][1]
        self.assertEqual((d2['number'], d2['title'], d2.get('style'), d2['x'], d2['yaw']), (2, 'TITLE HERE', None, 5270.0, 90.0))
        self.assertEqual(d2['description'], '- Description HERE\n- bullet here')
        self.assertIn('number taken from the actor label', d2['notes'])
        tables = dict((s, (headers(s), [dict(r, _row=i + 2) for i, r in enumerate(recs[s])])) for s in S.DATA_SHEETS)
        m, issues = model_of(tables)
        self.assertEqual([str(i) for i in issues if i.severity == 'error'], [])
        p = C.plan_level(m, 'Core', snap)
        self.assertEqual(sorted(c.kind for c in p.changes), ['tag', 'tag'], C.format_plan([p]))

    def test_export_two_levels_with_the_same_object_names(self):
        a = base_snapshot()
        b = base_snapshot()
        for s in (a, b):
            s['level_id'] = None
            for d in s['displays']:
                d['tags'] = [S.PLACEHOLDER_TAG]
        b['map_path'] = '/Game/Examples/DynMesh/L_DynMesh'
        recs, _ = C.merge_export(self.empty_tables(), [a, b])
        ids = [d['display_id'] for d in recs['Displays']]
        self.assertEqual(ids, ['CoreUtilities-01', 'CoreUtilities-02', 'DynMesh-01', 'DynMesh-02'])
        # and a second export of the same levels adds nothing
        tables = dict((s, (headers(s), [dict(r, _row=i + 2) for i, r in enumerate(recs[s])])) for s in S.DATA_SHEETS)
        recs2, _ = C.merge_export(tables, [a, b])
        self.assertEqual(len(recs2['Displays']), 4)

    def test_export_updates_filled_cells_only(self):
        t = base_tables()
        t['Displays'][1][0]['description'] = 'old text'
        snap = base_snapshot()
        snap['displays'][0]['props']['Description Text'] = ('new text',)
        snap['displays'][0]['props']['OfficialDocumentationLink'] = 'https://example.com'
        recs, report = C.merge_export(t, [snap])
        d = recs['Displays'][0]
        self.assertEqual(d['description'], 'new text')      # filled cell updated
        self.assertIsNone(d['doc_link'])                    # blank cell left blank
        self.assertEqual(len(recs['Displays']), 2)


if __name__ == '__main__':
    result = unittest.main(exit=False, verbosity=1).result
    sys.exit(0 if result.wasSuccessful() else 1)
