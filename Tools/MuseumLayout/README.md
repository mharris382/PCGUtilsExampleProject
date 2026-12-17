# MuseumLayout

Lays out the museum levels (rooms, demo displays, titles, descriptions, doc links, labels, formatting) from `MuseumLayout.xlsx` at the project root. It replaces `Tools/DemoSetup/scene_plan.json`.

```powershell
.\Tools\MuseumLayout\MuseumLayout.ps1                 # dry run: list every change, touch nothing
.\Tools\MuseumLayout\MuseumLayout.ps1 -Apply -Save    # make the changes, save the changed levels
.\Tools\MuseumLayout\MuseumLayout.ps1 -Export         # pull the levels into the workbook
.\Tools\MuseumLayout\MuseumLayout.ps1 -Check          # validate the workbook only (no Unreal)
```

With the example project open in the editor, run the Unreal side from the Output Log instead: `py "<project>/Tools/MuseumLayout/museum_layout_unreal.py" --apply --save`.

| File | What it is |
|---|---|
| `museum_layout_unreal.py` | Unreal side (embedded Python): dry run, `--apply`, `--save`, `--prune`, `--level`, `--export` |
| `build_workbook.py` | Outside Unreal (needs `openpyxl`): `--init`, `--merge <export.json>`, `--check`, CSV snapshot |
| `layout_schema.py` | Every sheet and column, its type and the Blueprint property it writes |
| `layout_core.py` | Validation, the plan (diff), export merge, CSV snapshot; pure Python |
| `xlsx_reader.py` | Standard-library `.xlsx` reader (Unreal's Python has no openpyxl) |
| `test_layout_core.py` | Self-test: `python test_layout_core.py` |

The guide (columns, rules, workflows, what is verified) is in the Monkey Golf vault: `Monkey Golf Docs/Technical/Guides/Museum Layout Sheet.md`. The workbook's own ReadMe sheet explains every column.
