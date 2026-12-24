---
name: "solidworks-rehearse-replay"
description: "Working out a SolidWorks edit on copies on a second PC, then doing the exact same edit once on the real files on the main PC: writing an edit script that behaves the same on both, what to compare, when to refuse, known traps."
---

# Rehearse on copies, replay on the real files

Two PCs, same SolidWorks version, one GG-SolidWorks-MCP server each. The slow part (trying, measuring, fixing) happens on copies on the second PC. The main PC is only needed for one quick pass of a script that already worked.

Read `solidworks-2025-mcp` first for the API itself.

## When to use it
- A shape change that takes several tries, or while the main PC's SolidWorks is busy or in use.
- Not for a one-line change you can check directly, a drawing, or anything the API cannot do (path mates, mirror "opposite hand").
- Best on single parts. An assembly copy needs every file it references in the same folder layout, and a rebuild can move its mechanisms.

## Workflow
1. **Explore** on copies on the second PC, with any script you like. Nothing of this is replayed.
2. **Write the edit script**: only the final change (next section).
3. **Rehearse** it on a FRESH copy, never on the copy you explored on. Record the starting SHA-256 of every file, features and dimensions changed, volume, mass, box, rebuild errors, mates.
4. **Look at the record**: exactly the features and dimensions you meant? Volume change of the right sign and size? Do the checks that take long now (thin walls, clearances, export for a simulation).
5. **Back up** the real files (dated zip) and close them in SolidWorks.
6. **Replay** once: same script byte for byte, same starting SHA-256. Compare with the rehearsal, save only if equal, else close without saving.
7. **Read back** from the saved file, not from memory.

If the real file or the script changed after the rehearsal, rehearse again. Never adjust the script on the real files.

In the PX2 repo this is `tools/cad_rehearse.py` (`check`, `rehearse TASK-ID edit.py`, `replay TASK-ID edit.py`). It opens, rebuilds, measures, saves and closes around your `edit(root)`.

## Writing the edit script
```python
EDITS = ["Components/Sear.SLDPRT"]          # changed and saved
NEEDS = ["Components/Slots.SLDPRT"]         # loaded with them, never saved
def edit(root):                             # the folder is the only thing that differs between the PCs
    d = open_doc(root + "/" + EDITS[0])
    assert abs(dim(d, "D1@Sketch1")["value_mm"] - 2.0) < 1e-6      # the state you expect to start from
    set_dim(d, "D1@Sketch1", value_mm=2.5)
```
- **Find things by name and check them.** `feature(d, name)`, `dim(d, "D1@Sketch1")`: assert that it exists, its type and its current value. Give each new feature, sketch and dimension a name.
- **Faces and edges have no stable name.** Find them by geometry in the model's own coordinates (`find_edges(d, kind=..., radius_mm=..., feature_name=...)`, `find_faces`) and assert the count: `assert len(es) == 4`. Never by position in a list, by selection order, `SelectByRay`, or a point on the screen (it depends on the view and window size).
- **Pass the document to every helper.** `set_dim(d, ...)`, not the active document: what is active differs between PCs. If a sketch command needs it active, call `activate(d)` first.
- **No absolute path, `..`, home folder, `state[...]`, file access or save** in the script. Build every path from `root`.
- **Set values, don't add to them** (`value_mm=2.5`, not "current + 0.5"): a second run then changes nothing instead of doubling the edit.
- Edit the original sketch or feature instead of stacking a new one on top (`sketch_edit`); new sketches with `sketch_from_intent`. In the rehearsal, run `sketch_quality`, `edit_test` and `patch_audit` (`sw2025/docs/SKETCH_INTENT.md`) and keep their output with the record.
- User-interface names are localised ("Front Plane" / "Plan de face"): use the names in the feature tree of the file, which travel with it.
- Fail loudly: check that each creating call returned a feature, and `whats_wrong(d)` after a risky step.

## What to verify
| Compare | How |
|---|---|
| Starting files | SHA-256 equal on both PCs before anything opens |
| Features, mates, rebuild errors, material, configuration | identical |
| Dimensions, volume, mass, centre of mass, box | equal to rounding (about 0.001 mm; volume 0.01 mm3 or 1e-6 of it) |
| Component positions (assembly) | within 0.001 mm; read `moved` in the record even when it passes |
| Files on disk after | only the edited ones changed |

Only the active configuration is compared. Colours, sketch construction geometry and annotations are not: look at a screenshot if they matter.

## Known traps
- **Same file name, wrong file.** SolidWorks cannot open two documents with one name, and a reference is taken from a document already open before the one beside the copy. Close everything with those names first, and after opening check that every loaded document (`docs()`) lies under `root`.
- **Saving an assembly also saves its changed parts**, wherever they were loaded from.
- **A synced cloud folder on the second PC is the real CAD.** Never open or save there. `SWMCP_DENY_PATHS=<that folder>` in that server's environment refuses saves, exports and `open()` for writing under it. It does not stop `os` or `shutil`, and it compares the path as written (a junction gets past it).
- **`ForceRebuild3` moves flexible mechanisms**: `EditRebuild3` on assemblies. Even that can throw a loosely mated part far away, so compare positions before a save.
- **Files open without a window** on both PCs (server of 2026-12-24 on): pass `d` to every helper, `activate(d)` before raw sketch dimensions. The replay looks the same as the rehearsal with nothing on the screen.
- **`restart_needed`** (an internal fault of SolidWorks): the attempt is void on either PC. Nothing was saved after the fault; compare the files with the backup, restart SolidWorks, rehearse or replay from the start.
- **Interference checks can crash SolidWorks**: 3 crashes after about 11 checks (12-21), cause unknown. Save first, use `clearance()` for a yes/no answer, and run `interference()` last. Keep it out of the edit script.
- **A restarted server loses `state` and running jobs.** Keep results in files.
- **A replay that dies half-way is not started again**: compare the files with the backup first.
- Results are JSON (`{ok, stdout, data, ...}`): read `data` (the script's `result`), don't search the raw text for something you printed; quotes inside are escaped.
- A dialog blocks a script: check `dialogs(modal_only=True)` first, edit inside `quiet()`.
