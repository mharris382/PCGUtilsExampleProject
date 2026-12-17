"""The MuseumLayout workbook schema: every sheet, every column, its type, and what it drives in Unreal.

This file is the single source of truth. build_workbook.py writes headers, dropdowns and the
ReadMe sheet from it; layout_core.py parses and validates cells with it. Change a column here,
not in three places.

Column types
  id        stable identifier: letters, digits, '-', '_' (displays use it in an actor tag)
  ref:S     must name an id defined on sheet S
  text      one line of text            multiline  newline-separated lines (one array element each)
  int/float number                       bool       TRUE/FALSE (also yes/no, 1/0)
  enum:L    one of the values in Lists column L
  colour    #RRGGBB or #RRGGBBAA (sRGB, as the colour picker shows hex)
  vec3      three numbers "x, y, z"
  asset     a /Game/... package path (object path also accepted)
  url       a link (any text; checked to start with http:// or https://)

The special cell value (clear) sets a text, multiline, url or asset property to empty / None.
A blank cell always means "leave whatever the actor has".
"""

from collections import OrderedDict

# Blueprint classes and assets the tool works with (paths verified in the example project 2026-12-04).
ROOM_CLASS = '/Game/Onboarding/Global/DemoRoom/Blueprints/BP_DemoRoom'
DISPLAY_CLASS = '/Game/Onboarding/Global/DemoRoom/Blueprints/BP_DemoDisplay'
COLOURWAYS_TABLE = '/Game/Onboarding/Global/DemoRoom/Misc/DT_Colourways'

DEMO_TAG_PREFIX = 'PCGUtils.Demo.'
PLACEHOLDER_TAG = 'PCGUtils.DemoPlaceholder'   # tag on the nine November stations
ROOM_TAG = 'PCGUtils.DemoRoom'
CLEAR = '(clear)'

# One BP_DemoRoom "Length" unit is one 10 m wall segment; rooms in the Rooms array follow each
# other along +X separated by SpacerSize segments. Measured in the scratch level 2026-12-04:
# Length 4 -> instances 0..4000 cm; [4,4] with SpacerSize 0.5 -> second room starts at 4500 cm,
# with SpacerSize 2.0 -> 6000 cm.
SEGMENT_CM = 1000.0

LISTS = OrderedDict([
    ('bool', ['TRUE', 'FALSE']),
    ('status', ['planned', 'built', 'hidden']),
    ('layout', ['auto', 'manual']),
    ('wall', ['+Y', '-Y', 'alternate']),
    # E_EnclosureLevel display names; NewEnumerator0..2 in this order (read from the enum asset).
    ('wall_drop', ['Closed', 'Partial', 'Open']),
    ('text_alignment', ['Left', 'Center', 'Right']),
    # Row names of DT_Colourways (read from the data table 2026-12-04).
    ('panel_colour', ['DefaultGrey', 'Custom', 'DarkBlue', 'MidBlue', 'DarkOrange', 'MidOrange', 'WarningRed', 'Black', 'White']),
])

WALL_DROP_ENUM = {'Closed': 'NewEnumerator0', 'Partial': 'NewEnumerator1', 'Open': 'NewEnumerator2'}


class Col(object):
    def __init__(self, name, type_, doc, writes=None, required=False, width=14, lst=None):
        self.name = name
        self.type = type_
        self.doc = doc
        self.writes = writes      # human-readable Unreal target, or None if the column is not written
        self.required = required
        self.width = width
        self.list = lst           # Lists column used for the dropdown (enum and bool columns)
        if type_.startswith('enum:'):
            self.list = type_.split(':', 1)[1]
        elif type_ == 'bool':
            self.list = 'bool'


SHEETS = OrderedDict()

SHEETS['Levels'] = [
    Col('level_id', 'id', 'Short stable id for a presentation level. Used by Rooms and as the start of display ids.', required=True, width=16),
    Col('map_path', 'asset', 'Level package to load, for example /Game/Examples/DynMesh/L_DynMesh.', 'the level the script opens', required=True, width=44),
    Col('room_actor', 'text', 'Object name of the BP_DemoRoom actor to drive when a level has more than one. Blank: the only BP_DemoRoom in the level (one is spawned at the origin if there is none).', width=18),
    Col('logo', 'asset', 'Static mesh shown as the room logo.', 'BP_DemoRoom.Logo', width=44),
    Col('floor_colour', 'colour', 'Floor colour (hex).', 'BP_DemoRoom."Floor Color"'),
    Col('spacer_colour', 'colour', 'Colour of the spacer between rooms (hex).', 'BP_DemoRoom."Room Spacer Color"'),
    Col('spacer_size', 'float', 'Gap between consecutive rooms, in 10 m segments. Also used to place displays in later rooms.', 'BP_DemoRoom.SpacerSize'),
    Col('draw_start_wall', 'bool', 'Close the start of the first room with a wall.', 'BP_DemoRoom."Draw Start Wall"'),
    Col('draw_end_wall', 'bool', 'Close the end of the last room with a wall.', 'BP_DemoRoom."Draw End Wall"'),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

SHEETS['Rooms'] = [
    Col('room_id', 'id', 'Stable id for a room. Displays name the room they stand in.', required=True, width=18),
    Col('level_id', 'ref:Levels', 'Level the room is in.', required=True, width=16),
    Col('order', 'int', 'Position in the level\'s BP_DemoRoom Rooms array (1 = first room, nearest the origin). Rooms are matched by this, so reordering rows here reorders nothing; change order to move a room.', 'which Rooms[] element the row drives', required=True, width=8),
    Col('room_name', 'text', 'Room title painted on the wall.', 'Rooms[].RoomName', width=30),
    Col('length', 'int', 'Room length in 10 m wall segments. Also sets where later rooms (and their displays) start.', 'Rooms[].Length', width=8),
    Col('width', 'int', 'Room width (Blueprint units; the presentation rooms use 40).', 'Rooms[].Width', width=8),
    Col('height', 'int', 'Room height (Blueprint units; the presentation rooms use 11).', 'Rooms[].Height', width=8),
    Col('wall_drop', 'enum:wall_drop', 'How far the side walls come down.', 'Rooms[]."Wall Drop" (E_EnclosureLevel)', width=10),
    Col('pillar', 'bool', 'Draw pillars.', 'Rooms[].Pillar', width=8),
    Col('sub_pillar', 'bool', 'Draw sub pillars.', 'Rooms[]."Sub  Pillar"', width=10),
    Col('roof', 'bool', 'Draw a roof.', 'Rooms[].Roof', width=8),
    Col('enclosed_left', 'bool', 'Close the left side.', 'Rooms[]."Enclosed Left"', width=12),
    Col('enclosed_right', 'bool', 'Close the right side.', 'Rooms[]."Enclosed Right"', width=12),
    Col('roof_drop', 'float', 'Roof drop.', 'Rooms[]."Roof Drop"', width=10),
    Col('light_enabled', 'bool', 'Turn on the room light.', 'Rooms[]."Light Room".Enabled', width=12),
    Col('light_intensity', 'float', 'Room light intensity shift.', 'Rooms[]."Light Room"."Intensity Shift"', width=12),
    Col('light_tint', 'colour', 'Room light tint (hex).', 'Rooms[]."Light Room".Tint', width=12),
    Col('layout', 'enum:layout', 'auto: the script places this room\'s displays along the wall from the four columns that follow. manual: each display\'s x/y/z/yaw is used (blank = leave where it is).', 'display placement', width=9),
    Col('wall', 'enum:wall', 'auto layout: which side the displays stand on. +Y faces the displays toward -Y (yaw -90), -Y toward +Y (yaw 90), alternate switches side every display.', 'display Y and yaw', width=10),
    Col('first_offset', 'float', 'auto layout: distance in cm from the start of the room to the first display.', 'display X', width=12),
    Col('spacing', 'float', 'auto layout: cm between displays. Blank: spread the displays evenly between first_offset and the same distance from the room end.', 'display X', width=10),
    Col('wall_offset', 'float', 'auto layout: cm from the room centre line to each display\'s origin.', 'display Y', width=12),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

SHEETS['Displays'] = [
    Col('display_id', 'id', 'Stable id, never reused. The script finds the actor by the tag PCGUtils.Demo.<display_id>.', required=True, width=18),
    Col('room_id', 'ref:Rooms', 'Room the display stands in (sets its level and, for auto rooms, its place).', required=True, width=18),
    Col('order', 'int', 'Order within the room; auto layout places displays in this order. Ties break by display_id.', 'placement order', width=8),
    Col('number', 'int', 'Station number, used by the style\'s title_format (for example 01).', 'part of "Title Text"', width=8),
    Col('title', 'text', 'Display title.', 'BP_DemoDisplay."Title Text" (through the style\'s title_format)', width=32),
    Col('description', 'multiline', 'Description; each line (Alt+Enter in Excel) becomes one paragraph.', 'BP_DemoDisplay."Description Text"', width=48),
    Col('doc_link', 'url', 'Official documentation link for the display.', 'BP_DemoDisplay.OfficialDocumentationLink', width=40),
    Col('pcg_graph', 'asset', 'PCG demo graph. Assigned only when filled; the graph contents are never touched.', 'BP_DemoDisplay.PCGDemoGraph', width=44),
    Col('style', 'ref:Styles', 'Formatting preset (Styles sheet).', 'see Styles', width=12),
    Col('size', 'ref:Sizes', 'Panel size preset (Sizes sheet).', 'see Sizes', width=10),
    Col('width', 'float', 'Panel width; overrides the size preset.', 'BP_DemoDisplay.Width', width=8),
    Col('depth', 'float', 'Panel depth; overrides the size preset.', 'BP_DemoDisplay.Depth', width=8),
    Col('height', 'float', 'Panel height; overrides the size preset.', 'BP_DemoDisplay.Height', width=8),
    Col('grid_y', 'int', 'Number of demo areas across the display (the label count follows it).', 'BP_DemoDisplay.GridY', width=8),
    Col('offset_x', 'float', 'auto layout: nudge in cm along the room, added to the computed spot.', 'actor location X', width=9),
    Col('offset_y', 'float', 'auto layout: nudge in cm across the room, added to the computed spot.', 'actor location Y', width=9),
    Col('x', 'float', 'manual layout: world X in cm.', 'actor location X', width=9),
    Col('y', 'float', 'manual layout: world Y in cm.', 'actor location Y', width=9),
    Col('z', 'float', 'manual layout: world Z in cm.', 'actor location Z', width=8),
    Col('yaw', 'float', 'manual layout: yaw in degrees.', 'actor rotation yaw', width=8),
    Col('status', 'enum:status', 'planned / built are for you. hidden hides the actor in game, gives up its auto slot, and is not spawned if missing.', 'Actor Hidden In Game', width=9),
    Col('actor_name', 'text', 'Object name of an existing untagged actor to adopt (filled by --export). Used once: on --apply the actor gets the id tag.', 'adds the id tag', width=22),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

SHEETS['Labels'] = [
    Col('display_id', 'ref:Displays', 'Display the label belongs to.', required=True, width=18),
    Col('slot', 'int', 'Label number on that display (1 = first entry of its Labels array; one label per demo area).', 'which Labels[] element', required=True, width=6),
    Col('label_text', 'text', 'Label text, usually the node name shown in that demo area.', 'Labels[].LabelText', width=30),
    Col('subtitle', 'text', 'Label subtitle.', 'Labels[].Subtitle', width=30),
    Col('doc_link', 'url', 'Documentation link for the node in that area.', 'Labels[].DocumentationLink', width=40),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

SHEETS['Styles'] = [
    Col('style_id', 'id', 'Name of the formatting preset.', required=True, width=12),
    Col('title_format', 'text', 'How number and title become the title text: {number:02d} and {title} are replaced. Blank: the title alone.', 'BP_DemoDisplay."Title Text"', width=20),
    Col('title_scale', 'float', 'Title text size.', 'BP_DemoDisplay."Title Scale"', width=10),
    Col('title_colour', 'colour', 'Title colour (hex).', 'BP_DemoDisplay."Title Colour"', width=12),
    Col('description_scale', 'float', 'Description text size.', 'BP_DemoDisplay."Description Scale"', width=12),
    Col('description_colour', 'colour', 'Description colour (hex).', 'BP_DemoDisplay."Description Colour"', width=12),
    Col('text_alignment', 'enum:text_alignment', 'Text alignment.', 'BP_DemoDisplay."Text Alignment"', width=12),
    Col('text_offset', 'vec3', 'Text offset "x, y, z".', 'BP_DemoDisplay."Text offset"', width=16),
    Col('line_gap', 'int', 'Lines between description paragraphs.', 'BP_DemoDisplay."Number of lines between paragraphs"', width=9),
    Col('panel_colour', 'enum:panel_colour', 'Panel colourway (row of DT_Colourways).', 'BP_DemoDisplay.Colour (row name)', width=12),
    Col('custom_colour', 'colour', 'Panel colour used when panel_colour is Custom (hex).', 'BP_DemoDisplay."Custom Colour"', width=12),
    Col('floor_text', 'bool', 'Show the text on the floor panel.', 'BP_DemoDisplay."Floor Text"', width=10),
    Col('label_size', 'float', 'World size of every label on the display.', 'Labels[].WorldSize', width=10),
    Col('label_colour', 'colour', 'Colour of every label on the display (hex).', 'Labels[].LabelTextColor', width=12),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

SHEETS['Sizes'] = [
    Col('size_id', 'id', 'Name of the panel size preset.', required=True, width=12),
    Col('width', 'float', 'Panel width.', 'BP_DemoDisplay.Width', width=8),
    Col('depth', 'float', 'Panel depth.', 'BP_DemoDisplay.Depth', width=8),
    Col('height', 'float', 'Panel height.', 'BP_DemoDisplay.Height', width=8),
    Col('notes', 'text', 'For you. Never written to Unreal.', width=40),
]

DATA_SHEETS = list(SHEETS.keys())   # sheets the script reads; ReadMe and Lists are generated

KEY_COLUMN = {'Levels': 'level_id', 'Rooms': 'room_id', 'Displays': 'display_id', 'Styles': 'style_id', 'Sizes': 'size_id'}


def columns(sheet):
    return SHEETS[sheet]


def column(sheet, name):
    for c in SHEETS[sheet]:
        if c.name == name:
            return c
    return None


# Canonical property types on the actors, keyed by Blueprint variable name.
DISPLAY_PROPS = OrderedDict([
    ('Title Text', 'text'),
    ('Description Text', 'textlist'),
    ('OfficialDocumentationLink', 'str'),
    ('PCGDemoGraph', 'asset'),
    ('Width', 'float'),
    ('Depth', 'float'),
    ('Height', 'float'),
    ('GridY', 'int'),
    ('Title Scale', 'float'),
    ('Title Colour', 'fcolor'),
    ('Description Scale', 'float'),
    ('Description Colour', 'fcolor'),
    ('Text Alignment', 'halign'),
    ('Text offset', 'vec3'),
    ('Number of lines between paragraphs', 'int'),
    ('Colour', 'rowname'),
    ('Custom Colour', 'lcolor'),
    ('Floor Text', 'bool'),
])

ROOM_ACTOR_PROPS = OrderedDict([
    ('Logo', 'asset'),
    ('Floor Color', 'lcolor'),
    ('Room Spacer Color', 'lcolor'),
    ('SpacerSize', 'float'),
    ('Draw Start Wall', 'bool'),
    ('Draw End Wall', 'bool'),
])

# S_RoomSettings fields, keyed by the stable prefix of their internal names (RoomName_4_<GUID>).
ROOM_FIELDS = OrderedDict([
    ('RoomName', 'text'),
    ('Length', 'int'),
    ('Width', 'int'),
    ('Height', 'int'),
    ('WallDrop', 'enum'),
    ('Pillar', 'bool'),
    ('SubPillar', 'bool'),
    ('Roof', 'bool'),
    ('EnclosedLeft', 'bool'),
    ('EnclosedRight', 'bool'),
    ('RoofDrop', 'float'),
    ('LightRoom.Enabled', 'bool'),
    ('LightRoom.IntensityShift', 'float'),
    ('LightRoom.Tint', 'lcolor'),
])

# S_OnboardingLabel fields.
LABEL_FIELDS = OrderedDict([
    ('LabelText', 'str'),
    ('Subtitle', 'str'),
    ('DocumentationLink', 'str'),
    ('WorldSize', 'float'),
    ('LabelTextColor', 'lcolor'),
])

LEVEL_COLUMN_TO_PROP = OrderedDict([
    ('logo', 'Logo'), ('floor_colour', 'Floor Color'), ('spacer_colour', 'Room Spacer Color'),
    ('spacer_size', 'SpacerSize'), ('draw_start_wall', 'Draw Start Wall'), ('draw_end_wall', 'Draw End Wall'),
])

ROOM_COLUMN_TO_FIELD = OrderedDict([
    ('room_name', 'RoomName'), ('length', 'Length'), ('width', 'Width'), ('height', 'Height'),
    ('wall_drop', 'WallDrop'), ('pillar', 'Pillar'), ('sub_pillar', 'SubPillar'), ('roof', 'Roof'),
    ('enclosed_left', 'EnclosedLeft'), ('enclosed_right', 'EnclosedRight'), ('roof_drop', 'RoofDrop'),
    ('light_enabled', 'LightRoom.Enabled'), ('light_intensity', 'LightRoom.IntensityShift'), ('light_tint', 'LightRoom.Tint'),
])

STYLE_COLUMN_TO_PROP = OrderedDict([
    ('title_scale', 'Title Scale'), ('title_colour', 'Title Colour'), ('description_scale', 'Description Scale'),
    ('description_colour', 'Description Colour'), ('text_alignment', 'Text Alignment'), ('text_offset', 'Text offset'),
    ('line_gap', 'Number of lines between paragraphs'), ('panel_colour', 'Colour'), ('custom_colour', 'Custom Colour'),
    ('floor_text', 'Floor Text'),
])

STYLE_COLUMN_TO_LABEL_FIELD = OrderedDict([('label_size', 'WorldSize'), ('label_colour', 'LabelTextColor')])

LABEL_COLUMN_TO_FIELD = OrderedDict([('label_text', 'LabelText'), ('subtitle', 'Subtitle'), ('doc_link', 'DocumentationLink')])

README_RULES = [
    'A blank cell means "leave whatever the actor has". The script never clears a value because a cell is empty. Type (clear) to empty a text, link or graph on purpose.',
    'The script owns only the properties named in these sheets, plus actor placement for rooms whose layout is auto. It never edits PCG graph contents and assigns pcg_graph only when the cell is filled.',
    'Displays are matched by the actor tag PCGUtils.Demo.<display_id>. Missing actor: spawned. Existing: updated. An actor with a demo tag that the sheet does not list is reported, never deleted (unless you pass --prune).',
    'Dry run is the default: the script prints every create and every change (property, old value, new value) and touches nothing. --apply makes the changes; --save also saves the levels it changed.',
    'Validation runs first and stops on any error, naming the sheet, row, column, offending value and what is allowed.',
    'Running again with no sheet changes reports zero changes.',
    '--export reads the levels and adds or updates rows here, so existing actors can be pulled in instead of retyped. It updates filled cells and adds rows for actors the sheet does not have; it never blanks your cells.',
    'Rooms are elements of one BP_DemoRoom actor per level and are matched by order. Displays and labels are never removed from arrays: the script only adds and updates.',
    'Every run also writes a CSV copy of each sheet to MuseumLayout_csv/ so git shows readable diffs (the .xlsx itself is git-ignored).',
]
