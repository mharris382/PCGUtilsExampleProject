"""MuseumLayout, Unreal side: sync the museum levels with MuseumLayout.xlsx.

Run inside the PCGUtils example project's editor (embedded Python, standard library only):

  Headless:  UnrealEditor-Cmd.exe PCGUtilsExamples.uproject -run=pythonscript
             -script="<this file> [options]" -unattended -nop4 -nullrhi -nosplash
  In editor: Output Log, Python:  py "<this file>" [options]
  Easiest:   Tools/MuseumLayout/MuseumLayout.ps1 (runs the headless form for you)

Options
  (none)          dry run: validate the workbook and print what would change; touches nothing
  --apply         make the changes (one undo transaction per level in the editor)
  --save          with --apply: save each level that changed
  --prune         with --apply: delete actors that carry a demo tag but are not on the sheet
  --level ID      only this level (repeatable, or comma-separated)
  --export        read the levels and write a JSON snapshot for build_workbook.py --merge
  --maps A,B      with --export: also read these maps that the Levels sheet does not list yet
  --export-out P  where --export writes (default <project>/Saved/MuseumLayout/export.json)
  --workbook P    workbook path (default <project>/MuseumLayout.xlsx)
  --report P      also write the printed plan to this file
"""

import json
import os
import sys
import traceback

sys.dont_write_bytecode = True   # keep __pycache__ out of the tool folder
HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

import unreal  # noqa: E402

import layout_core as C  # noqa: E402
import layout_schema as S  # noqa: E402
import xlsx_reader  # noqa: E402

PROJECT_DIR = os.path.normpath(os.path.join(HERE, '..', '..'))

_les = unreal.get_editor_subsystem(unreal.LevelEditorSubsystem)
_eas = unreal.get_editor_subsystem(unreal.EditorActorSubsystem)
_ues = unreal.get_editor_subsystem(unreal.UnrealEditorSubsystem)

_OUT = []


def log(msg=''):
    for line in str(msg).split('\n'):
        _OUT.append(line)
        unreal.log('[MuseumLayout] ' + line)


def parse_args(argv):
    a = {'apply': False, 'save': False, 'prune': False, 'export': False, 'levels': [], 'maps': [],
         'workbook': os.path.join(PROJECT_DIR, 'MuseumLayout.xlsx'),
         'export_out': os.path.join(PROJECT_DIR, 'Saved', 'MuseumLayout', 'export.json'), 'report': None}
    i = 0
    while i < len(argv):
        t = argv[i]
        if t in ('--apply', '--save', '--prune', '--export'):
            a[t[2:]] = True
        elif t == '--dry-run':
            a['apply'] = False
        elif t in ('--level', '--maps', '--workbook', '--export-out', '--report'):
            i += 1
            v = argv[i]
            if t == '--level':
                a['levels'] += [x for x in v.split(',') if x]
            elif t == '--maps':
                a['maps'] += [x for x in v.split(',') if x]
            else:
                a[t[2:].replace('-', '_')] = v
        else:
            raise SystemExit('Unknown option %s. See the header of museum_layout_unreal.py.' % t)
        i += 1
    return a

# ---------------------------------------------------------------------------------------------
# Reading actors into canonical values
# ---------------------------------------------------------------------------------------------


_classes = {}


def bp_class(path):
    if path not in _classes:
        bp = unreal.load_asset(path)
        if bp is None:
            raise RuntimeError('Blueprint %s is missing.' % path)
        gc = bp.generated_class()
        cdo = unreal.get_default_object(gc)
        _classes[path] = (gc, type(cdo), cdo)
    return _classes[path]


def is_a(actor, gen_class):
    """Blueprint classes are wrapped as their nearest native Python type, so isinstance cannot tell them apart."""
    return unreal.MathLibrary.class_is_child_of(actor.get_class(), gen_class)


def _halign_name(v):
    s = str(v).upper()
    for n in ('LEFT', 'CENTER', 'RIGHT'):
        if n in s:
            return n.capitalize()
    return str(v)


def read_value(obj, name, kind):
    v = obj.get_editor_property(name)
    if kind in ('text', 'str'):
        return str(v)
    if kind == 'textlist':
        return tuple(str(x) for x in v)
    if kind == 'asset':
        return C.normalize_asset(v.get_path_name()) if v is not None else ''
    if kind == 'float':
        return round(float(v), 4)
    if kind == 'int':
        return int(v)
    if kind == 'bool':
        return bool(v)
    if kind == 'fcolor':
        return C.bytes_to_hex(v.r, v.g, v.b, v.a)
    if kind == 'lcolor':
        return C.linear_to_hex(v.r, v.g, v.b, v.a)
    if kind == 'halign':
        return _halign_name(v)
    if kind == 'vec3':
        return (round(v.x, 3), round(v.y, 3), round(v.z, 3))
    if kind == 'rowname':
        return str(v.get_editor_property('row_name'))
    return v


def to_unreal(kind, value, obj=None, name=None):
    if kind == 'text':
        return unreal.Text(value)
    if kind == 'textlist':
        return [unreal.Text(x) for x in value]
    if kind == 'str':
        return value
    if kind == 'asset':
        if not value:
            return None
        a = unreal.load_asset(value)
        if a is None:
            raise RuntimeError('asset %s could not be loaded' % value)
        return a
    if kind == 'float':
        return float(value)
    if kind == 'int':
        return int(value)
    if kind == 'bool':
        return bool(value)
    if kind == 'fcolor':
        r, g, b, a = C.hex_to_bytes(value)
        c = unreal.Color()
        c.r, c.g, c.b, c.a = r, g, b, a
        return c
    if kind == 'lcolor':
        r, g, b, a = C.hex_to_linear(value)
        return unreal.LinearColor(r, g, b, a)
    if kind == 'halign':
        return {'Left': unreal.HorizTextAligment.EHTA_LEFT, 'Center': unreal.HorizTextAligment.EHTA_CENTER,
                'Right': unreal.HorizTextAligment.EHTA_RIGHT}[value]
    if kind == 'vec3':
        return unreal.Vector(*value)
    if kind == 'rowname':
        h = obj.get_editor_property(name)
        h.set_editor_property('row_name', value)
        return h
    return value


def _hidden(actor):
    for n in ('hidden', 'b_hidden'):
        try:
            return bool(actor.get_editor_property(n))
        except Exception:
            pass
    return False


def actor_record(actor, props):
    loc = actor.get_actor_location()
    rec = {'name': actor.get_name(), 'label': actor.get_actor_label(), 'tags': [str(t) for t in actor.tags],
           'folder': str(actor.get_folder_path()), 'location': [round(loc.x, 3), round(loc.y, 3), round(loc.z, 3)],
           'yaw': round(actor.get_actor_rotation().yaw, 3), 'hidden': _hidden(actor), 'props': {}}
    for p, kind in props.items():
        try:
            rec['props'][p] = read_value(actor, p, kind)
        except Exception as e:
            rec.setdefault('read_errors', []).append('%s: %s' % (p, e))
    return rec


def snapshot_level(level_row, level_id):
    room_gc, room_t, room_cdo = bp_class(S.ROOM_CLASS)
    disp_gc, disp_t, disp_cdo = bp_class(S.DISPLAY_CLASS)
    actors = _eas.get_all_level_actors()
    rooms = [a for a in actors if is_a(a, room_gc)]
    snap = {'level_id': level_id, 'map_path': current_map(), 'room': None, 'room_messages': []}
    chosen = None
    want = (level_row or {}).get('room_actor')
    if want:
        hits = [a for a in rooms if a.get_name() == want]
        if hits:
            chosen = hits[0]
        else:
            snap['room_messages'].append('Levels row %s, column "room_actor": value "%s": no BP_DemoRoom with that object name (found: %s).'
                                         % ((level_row or {}).get('_row'), want, ', '.join(a.get_name() for a in rooms) or 'none'))
            snap['room_ambiguous'] = True
    elif len(rooms) == 1:
        chosen = rooms[0]
    elif len(rooms) > 1:
        tagged = [a for a in rooms if S.ROOM_TAG in [str(t) for t in a.tags]]
        if len(tagged) == 1:
            chosen = tagged[0]
        else:
            snap['room_ambiguous'] = True
            snap['room_messages'].append('level %s has %d BP_DemoRoom actors (%s); put the one to drive in the Levels column room_actor.'
                                         % (level_id, len(rooms), ', '.join(a.get_name() for a in rooms)))
            chosen = rooms[0]
    if chosen is not None:
        rec = actor_record(chosen, S.ROOM_ACTOR_PROPS)
        rec['rooms_export'] = [e.export_text() for e in chosen.get_editor_property('Rooms')]
        snap['room'] = rec
    snap['room_default'] = {'props': dict((p, read_value(room_cdo, p, k)) for p, k in S.ROOM_ACTOR_PROPS.items()),
                            'rooms_export': [e.export_text() for e in room_cdo.get_editor_property('Rooms')], 'location': [0.0, 0.0, 0.0]}
    snap['display_default'] = {'labels_export': [e.export_text() for e in disp_cdo.get_editor_property('Labels')]}
    snap['displays'] = []
    for a in actors:
        if is_a(a, disp_gc):
            rec = actor_record(a, S.DISPLAY_PROPS)
            rec['class'] = a.get_class().get_name()
            rec['labels_export'] = [e.export_text() for e in a.get_editor_property('Labels')]
            snap['displays'].append(rec)
    return snap

# ---------------------------------------------------------------------------------------------
# Levels
# ---------------------------------------------------------------------------------------------


def current_map():
    w = _ues.get_editor_world()
    return C.normalize_asset(w.get_outermost().get_name()) if w else ''


def open_level(map_path):
    if current_map() == C.normalize_asset(map_path):
        return True
    return bool(_les.load_level(map_path))

# ---------------------------------------------------------------------------------------------
# Applying a plan
# ---------------------------------------------------------------------------------------------


def _find_actor(name):
    for a in _eas.get_all_level_actors():
        if a.get_name() == name:
            return a
    return None


def apply_plan(plan, snap):
    """Execute one level's plan. Returns (applied_count, [failures])."""
    disp_gc, disp_t, disp_cdo = bp_class(S.DISPLAY_CLASS)
    room_gc, room_t, room_cdo = bp_class(S.ROOM_CLASS)
    failures = []
    applied = 0
    actors_by_display = {}
    room_actor = _find_actor(snap['room']['name']) if snap.get('room') else None

    # spawn first
    for ch in plan.changes:
        try:
            if ch.kind == 'spawn_room':
                room_actor = _eas.spawn_actor_from_class(room_gc, unreal.Vector(0, 0, 0), unreal.Rotator(roll=0, pitch=0, yaw=0))
                room_actor.tags = [unreal.Name(S.ROOM_TAG)]
                room_actor.set_actor_label('BP_DemoRoom')
                applied += 1
            elif ch.kind == 'spawn_display':
                v = ch.new
                a = _eas.spawn_actor_from_class(disp_gc, unreal.Vector(*v['location']), unreal.Rotator(roll=0, pitch=0, yaw=v['yaw']))
                a.tags = [unreal.Name(v['tag'])]
                a.set_actor_label(v['label'])
                a.set_folder_path(v['folder'])
                actors_by_display[ch.display_id] = a
                applied += 1
        except Exception as e:
            failures.append('%s %s: %s' % (ch.target, ch.key, e))

    def display_actor(ch):
        if ch.display_id in actors_by_display:
            return actors_by_display[ch.display_id]
        a = _find_actor(ch.actor) if ch.actor else None
        actors_by_display[ch.display_id] = a
        return a

    # group struct edits so each array is written once
    room_fields, label_fields = {}, {}
    for ch in plan.changes:
        try:
            if ch.kind == 'room_prop':
                room_actor.set_editor_property(ch.key, to_unreal(ch.ptype, ch.new, room_actor, ch.key))
                applied += 1
            elif ch.kind == 'room_field':
                d = room_fields.setdefault(ch.index, {})
                if ch.key != '(add Rooms element)':
                    d[ch.key] = ch.new
                applied += 1
            elif ch.kind == 'tag':
                a = _find_actor(ch.actor)
                tags = list(a.tags) + [unreal.Name(ch.new)]
                a.tags = tags
                actors_by_display[ch.display_id] = a
                applied += 1
            elif ch.kind == 'display_prop':
                a = display_actor(ch)
                a.set_editor_property(ch.key, to_unreal(ch.ptype, ch.new, a, ch.key))
                applied += 1
            elif ch.kind == 'label_field':
                label_fields.setdefault(ch.display_id, {}).setdefault(ch.index, {})[ch.key.split('.', 1)[1]] = ch.new
                applied += 1
            elif ch.kind == 'location':
                display_actor(ch).set_actor_location(unreal.Vector(*ch.new), False, False)
                applied += 1
            elif ch.kind == 'yaw':
                a = display_actor(ch)
                r = a.get_actor_rotation()
                a.set_actor_rotation(unreal.Rotator(roll=r.roll, pitch=r.pitch, yaw=ch.new), False)
                applied += 1
            elif ch.kind == 'hidden':
                display_actor(ch).set_actor_hidden_in_game(bool(ch.new))
                applied += 1
            elif ch.kind == 'delete':
                a = _find_actor(ch.actor)
                if a is not None:
                    _eas.destroy_actor(a)
                applied += 1
        except Exception as e:
            failures.append('%s %s: %s' % (ch.target, ch.key, e))

    if room_fields and room_actor is not None:
        try:
            arr = list(room_actor.get_editor_property('Rooms'))
            default_elem = room_cdo.get_editor_property('Rooms')[0]
            for idx in sorted(room_fields):
                while len(arr) <= idx:
                    arr.append(default_elem.copy())
                elem = arr[idx].copy()
                if room_fields[idx]:
                    elem.import_text(C.struct_with_changes(elem.export_text(), room_fields[idx], S.ROOM_FIELDS))
                arr[idx] = elem
            room_actor.set_editor_property('Rooms', arr)
        except Exception as e:
            failures.append('room fields: %s' % e)
    for did, slots in label_fields.items():
        try:
            a = actors_by_display.get(did) or display_actor(C.Change(None, None, None, None, None, None, display_id=did))
            arr = list(a.get_editor_property('Labels'))
            dl = disp_cdo.get_editor_property('Labels')
            for idx in sorted(slots):
                while len(arr) <= idx:
                    arr.append(dl[0].copy() if len(dl) else arr[-1].copy())
                elem = arr[idx].copy()
                elem.import_text(C.struct_with_changes(elem.export_text(), slots[idx], S.LABEL_FIELDS))
                arr[idx] = elem
            a.set_editor_property('Labels', arr)
        except Exception as e:
            failures.append('labels of %s: %s' % (did, e))
    return applied, failures

# ---------------------------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------------------------


def run(argv):
    args = parse_args(argv)
    wb = args['workbook']
    log('MuseumLayout: workbook %s' % wb)
    if not os.path.isfile(wb):
        log('ERROR: workbook not found: %s' % wb)
        return 2
    raw = xlsx_reader.read_workbook(wb)
    try:
        C.write_csv_snapshots(raw, wb)
    except Exception as e:
        log('warning: could not write the CSV snapshot (%s)' % e)
    tables = dict((name, xlsx_reader.rows_to_records(rows)) for name, rows in raw.items())
    model, issues = C.load_model(tables, asset_exists=lambda p: unreal.EditorAssetLibrary.does_asset_exist(p))
    errors = [i for i in issues if i.severity == 'error']
    for i in issues:
        log(str(i))
    if errors and not args['export']:
        log('%d validation error(s); nothing was read from or written to Unreal.' % len(errors))
        return 1

    level_ids = [l for l in model.levels if not args['levels'] or l in args['levels']]
    for l in args['levels']:
        if l not in model.levels:
            log('ERROR: --level %s is not a level_id on sheet Levels (known: %s).' % (l, ', '.join(model.levels)))
            return 1

    if args['export']:
        snaps = []
        for lid in level_ids:
            mp = model.levels[lid]['map_path']
            if not open_level(mp):
                log('ERROR: could not open %s' % mp)
                continue
            snaps.append(snapshot_level(model.levels[lid], lid))
        for mp in args['maps']:
            if not unreal.EditorAssetLibrary.does_asset_exist(mp) or not open_level(mp):
                log('ERROR: --maps %s: no level at that path.' % mp)
                continue
            snaps.append(snapshot_level(None, None))
        out = args['export_out']
        if not os.path.isdir(os.path.dirname(out)):
            os.makedirs(os.path.dirname(out))
        with open(out, 'w', encoding='utf-8') as f:
            json.dump({'workbook': wb, 'snapshots': snaps}, f, indent=1)
        log('Exported %d level(s) to %s (read only; nothing was changed or saved).' % (len(snaps), out))
        log('Next: python Tools/MuseumLayout/build_workbook.py --merge "%s"' % out)
        return 0

    if args['apply'] and not args['save'] and len(level_ids) > 1:
        log('ERROR: --apply without --save would lose the changes to each level when the next one opens. '
            'Add --save, or pick one level with --level (one of: %s).' % ', '.join(level_ids))
        return 1
    if (args['save'] or args['prune']) and not args['apply']:
        log('ERROR: --save and --prune only work together with --apply.')
        return 1

    plans = []
    total_fail = []
    for lid in level_ids:
        mp = model.levels[lid]['map_path']
        if not open_level(mp):
            log('ERROR: could not open level %s (%s).' % (lid, mp))
            return 1
        snap = snapshot_level(model.levels[lid], lid)
        plan = C.plan_level(model, lid, snap, prune=args['prune'])
        plans.append(plan)
        log(C.format_plan([plan]).rstrip().rsplit('\n', 1)[0])
        if plan.errors:
            log('Level %s has errors; it was not changed.' % lid)
            continue
        if args['apply'] and plan.change_count:
            with unreal.ScopedEditorTransaction('MuseumLayout: apply %s' % lid):
                applied, failures = apply_plan(plan, snap)
            total_fail += failures
            for f in failures:
                log('FAILED: ' + f)
            # read back: a correct apply leaves nothing to do
            after = C.plan_level(model, lid, snapshot_level(model.levels[lid], lid), prune=False)
            residual = [c for c in after.changes if c.kind != 'delete']
            if residual:
                log('Read-back after apply still differs on %d item(s):' % len(residual))
                log(C.format_table([c.row()[1:] for c in residual], ['Target', 'Property', 'Now', 'Wanted']))
                total_fail += ['residual %s %s' % (c.target, c.key) for c in residual]
            else:
                log('Read-back after apply: level %s matches the sheet.' % lid)
            if args['save']:
                ok = _les.save_current_level()
                log('Saved %s: %s' % (mp, ok))
    total = sum(p.change_count for p in plans)
    errs = sum(len(p.errors) for p in plans)
    log('')
    log('%s %d change(s) across %d level(s)%s.' % ('Applied' if args['apply'] else 'Dry run: would make', total, len(plans),
                                                 ', %d level error(s)' % errs if errs else ''))
    if args['report']:
        with open(args['report'], 'w', encoding='utf-8') as f:
            f.write('\n'.join(_OUT) + '\n')
    return 1 if (errs or total_fail) else 0


def main():
    argv = sys.argv[1:]
    env = os.environ.get('MUSEUM_LAYOUT_ARGS')
    if not argv and env:
        argv = env.split()
    try:
        code = run(argv)
    except SystemExit as e:
        log(str(e))
        code = 2
    except Exception:
        log('ERROR: ' + traceback.format_exc())
        code = 3
    log('MuseumLayout exit code %d' % code)
    return code


if __name__ == '__main__':
    main()
