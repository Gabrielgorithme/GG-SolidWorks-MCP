---
name: "solidworks-2025-mcp"
description: "Working in SolidWorks 2025 through GG-SolidWorks-MCP (sw_ping, sw_run_script, sw_screenshot, sw_api_lookup): checks, API gotchas, safe edit and file-move workflows."
---

# SolidWorks 2025 via GG-SolidWorks-MCP

Server: `GG-SolidWorks-MCP\sw2025\server.py` (pywin32, early binding on sldworks.tlb/swconst.tlb, one dedicated COM thread). Runs on the user's Windows PC. Tools are deferred: load them with ToolSearch `select:mcp__remote-devices__SolidWorks_2025__sw_ping,...__sw_run_script,...__sw_screenshot,...__sw_api_lookup,...__sw_tree,...__sw_job_result`.

- `sw_tree`: one-call audit (components, fixed/flexible, constraint status, mates + entities + errors, What's Wrong, external refs). Use it first for any assembly review.
- Long calls are backgrounded automatically: `sw_run_script`/`sw_tree` return a job id when slow; fetch with ONE `sw_job_result(job_id, wait_s)`, don't poll (`job_id=0` lists pending jobs). A result is returned only once.

## Results and errors
- JSON `{ok, state, job_id, stdout, data, error, sw}`; script `result` returns as `data`; `path=` runs a file. **Read `error.hint`/`error.signature` before retrying.**
- `SWMCP_READONLY=1` refuses saves, exports, edit helpers; `SWMCP_DENY_PATHS` blocks writes there.

## Before any work
1. `get_device_info`: "SolidWorks 2025" must be `announced`.
2. `sw_ping` (lightweight; returns version + active doc). If either fails, tell the user immediately — no silent retries.

## Rules from the user
- Saving is allowed. Never delete files without explicit permission (deleting features/mates/annotations inside a model is fine).
- Never rename files/titles unless explicitly asked. Moving to a folder he names is OK when he asks.
- Before structural changes (mates, references, file moves) make a zip backup of the SW files (e.g. `<project folder>_backup_<date>_SW.zip` next to the project, *.SLDPRT/ASM/DRW only, skip `~$` lock files) and `testzip()` it.

## Drawing and correcting parts (Gabriel, 2026-12-23): read `sw2025/docs/SKETCH_INTENT.md` first
- **Correct the original, don't stack.** Ask which existing sketch makes the wall, then `set_dim` or `sketch_edit` it. A new feature only for a real separate operation. Old patches: `patch_audit`, then the fold recipe (`shape_snapshot`, `sketch_edit`, `fold_delete`, `shape_compare` within 0.001 mm).
- **Draw with `sketch_from_intent`**: relations first, then few NAMED dimensions with round values from a real datum; shared values with `globals_set`; features with `extrude_named`, `revolve_named`, `sweep_named`, `fillet_named`. Never coordinates per point, never `D1`, never 4 decimals without a `why`.
- **Done means shown**: the `sketch_quality` table says "editable yes, agent standard yes" for what you made, `edit_test` passes on three named dimensions, `patch_audit` has no "yes" row of yours. Put all three in the report.

## Windows, crashes, restarts (study of 14 crashes, 2026-12-24)
- **Files open without a window.** `active_doc()` is still the last one opened, also in the next script. `activate(d)` gives a window until the script ends (dimensions need it), `show(d)` leaves one for the user. **Before mates or component changes: `activate(d)`, then select.** The usual calls (`AddMate5`, `ReplaceComponents2`, `AddComponent5`...) give the assembly a window themselves, others (patterns, deleting a mate) do not; fetch components again in each script (those kept from the script before answer None to `GetBox`); SolidWorks died once replacing a component in an assembly without one. Opening a sketch does it too (`sketch_from_intent`, `sketch_edit`, `InsertSketch`, `EditSketch`): without a window SolidWorks opens no sketch and gives no error. `SWMCP_HIDDEN_OPEN=0` turns it off.
- **Close what you open**: `with opened(path) as d:`; a note lists what a script leaves open. `close_own()` closes what scripts opened, never the user's documents.
- **`error.kind = "restart_needed"`**: SolidWorks crashed inside a call and caught it ("The server threw an exception"); five of six such processes died later. Nothing is saved or run any more. Send `close_own()` (or `close_own(discard=True)`) as the whole script, stop, report it. Do not restart it yourself.
- Closing one document and then activating or opening another is fine (66 of 69 times), and so is a SolidWorks open for many hours: neither causes the crashes. Don't add waits or restarts for them.

### Known to crash it (add a line when you find a new one; say how often it happened)
| Call | Seen | Do instead |
|---|---|---|
| STL export of a lofted part with a very fine setting (0.004 mm, 5 deg) | 2 of 2 on one part, 2026-12-27, the second on the saved file (`sldstlu.dll+ea01f`) | STEP of the saved file (`export_step`), meshed outside SolidWorks (gmsh). Do not retry the STL |
| Closing a new part that was never saved | once, 2026-12-27 (`ucrtbase.dll`) | save it under its name first |
| A loop over every face of a big body (surface, area, box per face) | once, one plate, 2026-12-01 | read the faces next to known edges, or work on a STEP |
| Many failed fillet rebuilds in a row (`fillet_reapply` edge by edge) | once, 2026-12-22 | stop after two failures, correct the sketch |
| Interference on the full assembly, several runs in a row | a few, no proof it is the cause (470 of 471 calls went well) | save first, `clearance(asm, a, b)` when a yes or no is enough |
| Deleting model dimensions from an old drawing | once, 2026-12-04 | build a fresh sheet |
| A Parallel mate inside a flexible subassembly (solver loop) | once, 2026-12-03 | mate to the part's own pivot; stop a solve over 60 s |
| `ShowNamedView2` or zoom with `fast=False` (hang) | once | `sw_screenshot` |

**Order that loses nothing:** edit, rebuild, `save_verified`, then exports and checks in a separate script. Never repeat the call that crashed: use another way, and report the call, the document and the module name (Windows event 1000).

## sw_run_script essentials
- Globals: `swApp` (ISldWorks), `active_doc()`, `as_specific(doc)` (IPartDoc / IAssemblyDoc, only for their own methods; GetTitle and SaveAs3 are on `active_doc()`), `cast(obj,"IFeature")`, `C` (swconst), `VARIANT`, `pythoncom`, `state` (dict), `json`, `time`.
- Toolbox first (cad_tools.py): `comp`/`comps`, `feature(doc, name)`, `dim`/`set_dim`, `mass`, `bodies`, `clearance(s)`, `interference`, `sweep` (always restores), `rotate_about`, `reload`, `rename`, `dialogs`/`quiet`, `report`, `save_verified`.
- Preloaded helpers (sw_helpers.py, use them instead of rewriting): `components(asm=None, top_only=False)`, `find_components(key)` (substring on Name2/path — the reliable one), `find_component(key)` (unreliable with full 'sub/comp-1' paths), `comp_doc(comp)`, `docs()`, `features(doc=None, sub=False)`, `mates(asm=None)` (walks folders, lists InPlace mates), `cylinders(comp)`, `coaxial(compA, compB)`, `world_point/world_vector(comp, v)`, `snapshot_positions()` + `compare_positions(before, after)` (list of dicts: composant, deplacement_m, rotation, disparu), `external_refs(doc)`, `whats_wrong(doc)`, `tree(doc)`, `save_dirty(dry_run=False)`, `enum_name(enum, value)`, `with timed("label"):`.
- The server wraps scripts in `swApp.CommandInProgress = True` (measured 32.8 → 6.6 ms per face query, COM round-trip 3.7 → 0.13 ms).
- Python runs ON the Windows machine: `os`, `shutil`, `zipfile`, `json` work on his disk. Use this for file ops and to persist data.
- `state` is lost if a call times out (the server restarts). Persist anything important to JSON in `%TEMP%`.
- Hard limit ~140 s per call (device bridge). A timed-out call may still be running — ping before continuing; only re-run if read-only.
- Fixed-type returns come back typed (`ActiveDoc`, `FirstFeature`, `GetBodies2`...). Still `cast()` object-dependent ones (e.g. `cast(f.GetSpecificFeature2(),"IMate2")`).
- Pure `out` params are dropped and returned in a tuple. **In/out ByRef params must still be passed**: `doc.Save3(1,0,0)` → `(ok, err, warn)`; `swApp.OpenDoc6(path, 2, 1, "", 0, 0)` → `(doc, err, warn)`. A "Type mismatch" error usually means a missing ByRef arg.
- Arrays of COM objects: `VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_DISPATCH, list)`; ints `VT_ARRAY|VT_I4`; doubles `VT_ARRAY|VT_R8`.
- Check signatures with `sw_api_lookup` before guessing (e.g. ISketch has no GetSketchSegmentCount).

## Performance
- Still filter before scanning faces.
- Never scan all faces of a big assembly in one call. Pre-filter components with `comp.GetBox(False,False)` (world AABB, metres) and only scan faces of candidates.
- `comp.GetBodies3(0)` returns `(bodies, info)` → use `[0]`. Faces from these bodies are assembly-context entities usable in mates/selection.

## Useful enums / facts
- `IComponent2.GetConstrainedStatus()`: 2 under, 3 fully, 4 over (1 unknown, 5 no solution). `Solving`: 0 rigid, 1 flexible.
- `GetSuppression2()`: 0 suppressed, 2 resolved.
- Mate `IMate2.Type`: 0 coincident, 1 concentric, 3 parallel, 20 coordinate, 6 angle. InPlace mates don't support IMate2.
- `IMateEntity2.EntityParams` (top-level coords, metres): cylinder = [px,py,pz, dx,dy,dz, r, 0]; plane = point + normal.
- `swFeatureError_e`: 46 mate over-defined, 47 ill-defined (often wrong alignment after changing an entity), 48 broken.
- External refs: `ext.ListExternalFileReferences()` → 9-tuple (model paths, comp paths, feature, type, **status [4]**, ref entity, ...). Status 0 broken, 1 locked, 3 in-context, 4 out-of-context, 5 dangling.
- `IMathTransform.ArrayData`: [R(9), T(3), scale, ...]; world point = p·R (row-vector, R rows at [0:3],[3:6],[6:9]) + T. Directions: p·R only.
- `ISurface.CylinderParams` = origin(3), axis(3), radius; `PlaneParams` = normal(3), point(3).

## Workflows that are proven
### Re-point a mate entity without deleting the mate
```python
d = cast(mateFeat.GetDefinition(), "IConcentricMateFeatureData")  # or IParallelMateFeatureData, ...
ents = list(d.EntitiesToMate); ents[i] = newFace
d.EntitiesToMate = VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_DISPATCH, ents)
mateFeat.ModifyDefinition(d, doc, None); doc.EditRebuild3()
```
If the new face's axis is opposite to the old one (dot = -1) and the mate turns error 47, flip `d.MateAlignment` (0↔1). Find a replacement face by coaxiality (|dot(axis)|≈1 and |(o−P)×D|≈0) and matching diameter.

### Always verify nothing moved
Snapshot `Transform2.ArrayData[:12]` of all components to JSON before; compare after (tol 1e-7). Also check mates in every config (`doc.ShowConfiguration2(name)`, then switch back to the original).

### Rebuild carefully
`ForceRebuild3` re-solves under-defined mechanisms in flexible subassemblies and moves them (e.g. a slider carriage on a path mate). Use `EditRebuild3`. If something moved, `swApp.CloseAllDocuments(True)` and reopen — saved positions come back.

### Move parts to another folder (keep names, keep references)
1. Collect files to move: `swApp.GetDocumentDependencies2(top, True, True, False)` (flat list name, path, name, path...) + `ListExternalFileReferences()[0]` of every open doc (catches derived-part parents like *Stock parts).
2. `swApp.CloseAllDocuments(True)` (save real changes first!).
3. For every SW file in the project tree, record direct deps: `GetDocumentDependencies2(f, False, True, False)` on closed files → map of files referencing moved paths.
4. `shutil.move` each file; then `swApp.ReplaceReferencedDocument(referencingFile, oldPath, newPath)` for each pair (use the referencing file's NEW path if it moved too). This also updates derived/in-context references.
5. Reopen the top assembly with OpenDoc6, check every component path, external ref paths/status, feature + mate errors, transforms.

### Stale in-context references
`cast(doc.Extension,"IModelDocExtension").BreakAllExternalFileReferences2(False)` keeps geometry identical (verify volume via `body.GetMassProperties(1.0)[3]` and `GetBodyBox()`); refs stay listed with status 0 (broken) and no longer update.

### Not doable via API (do it in the UI with computer use — don't hand the user steps)
- Changing which children of a mirrored subassembly are opposite-hand: `IMirrorComponentFeatureData` → `ModifyDefinition` returns False. UI: Edit Mirror Components, step 2, untick "create opposite hand" for fasteners/bearings.
- Path mates (type 15): `AddMate5` can't create them, and their options can't be edited by API (no IPathMateFeatureData). UI: FeatureManager filter box → right-click the mate → Edit Feature. Cancelling a path-mate edit can pop "alignment of the following mates was reversed"; after cancelling, reload from disk.

### Path mates (slider following a groove)
- "Follow the curve and stay flat":
  - Pitch/Yaw = Follow Path, axis = the part's long axis (Y).
  - Roll = Up Vector = the assembly plane whose normal is the plate normal (A. Slider: Right Plane), axis = the part's thickness axis (Z).
  - Path Constraint = Free.
  - An Up Vector plane lying in the path plane fails on arcs ("Path Pitch-Yaw control is not satisfied").
- A path mate on an inserted master sketch is refused. Convert entities into a local sketch in the part and pick the open loop with SelectionManager.
- A path made of a SINGLE LINE behaves as an infinite line. The solver can "flip" a two-pin carriage so one pin is far past the slot end, and no error is shown. Fix: a limit distance mate (`AddMate5` type 5 with Distance and upper ≠ lower) from the pin point to the line's start point.
- Don't extend a path past the real end stop. In a driven assembly the mechanism settles into the extension. Path end = groove end.
- Test travel with a UI drag (computer use).
  - `IDragOperator.DragAsUI` gave flipped, invalid poses.
  - A temporary coincident to a path point on top of the path mate is over-defined.
- A flexible subassembly saved in a bad pose in one config: select it, `CompConfigProperties5(2, 0, True, True, "Default", False, False)` (rigid), rebuild, then the same call with 1 (flexible), rebuild.
- Reload with `reload(doc, discard=True)`. It may open a "Rebuild this document?" dialog that blocks the call: click Rebuild with computer use, then fetch the job result.

### Modal dialogs that freeze a script (the script hangs, sw_screenshot errors, ping says "busy")
- Adding a dimension (`AddDimension2`, `AddHorizontalDimension2`, `AddVerticalDimension2`) opens the **Modify** box and waits forever. Always wrap it: `swApp.SetUserPreferenceToggle(10, False)` (swInputDimValOnCreate) → add dims → set values with `dim.SetSystemValue3(v, 1, None)` → `swApp.SetUserPreferenceToggle(10, True)`.
- `InsertSketch(True)` on a sketch whose feature can't rebuild opens "Cannot rebuild the feature using this sketch". To leave a sketch without that risk: `sm.InsertSketch(False)` (no rebuild), fix the cause, then rebuild.
- `IExtrudeFeatureData2.AccessSelections` / `IDeleteBodyFeatureData.AccessSelections` put the feature in edit/rollback state. Always call `ReleaseSelectionAccess()` in the same script.
- If a call is still running after about 60 s, tell the user right away (likely a dialog) and ask him to click it; don't wait silently.

### Sketch editing by API (proven)
- Edit: `feat.Select2(False,0); doc.EditSketch()`, then `sk = cast(sm.ActiveSketch,"ISketch")`; exit with `sm.InsertSketch(True)`.
- New geometry: `sm.AddToDB = True`, then `CreateLine`, `CreateArc(cx,cy,0, x1,y1,0, x2,y2,0, dir)` (dir 1 = CCW, −1 = CW; endpoints must be at the exact radius, full precision) or `CreateCircleByRadius`, then `sm.AddToDB = False`. True lines and arcs only, never polylines or splines approximating arcs (the user rejects faceted geometry).
- Relations: select the entities, then `doc.SketchAddConstraints("sgSAMELENGTH")` etc. Dimensions between two points: select the points (sketch origin: `ext.SelectByID2("Point1@Origin","EXTSKETCHPOINT",…)`), then `AddHorizontalDimension2`/`AddVerticalDimension2`. Check `sk.GetConstrainedStatus()` (3 = fully defined).
- Hole circles drawn on a construction circle share its centre point, so you can't detach them by deleting relations. Delete the circle and recreate it, and re-add the equal relation and diameter (the diameter dim can live on the deleted circle).
- `ISketchRelationManager.GetRelations(1)` lists dangling relations; `DeleteRelation(rel)` removes one. Error 51 (swSketchErrorExtRefFail) on a sketch usually means a relation to a model edge that changed.
- Read a sketch in model coordinates with `cast(cast(sk.ModelToSketchTransform,"IMathTransform").Inverse(),"IMathTransform").ArrayData`.
- The first time you drive a sketch angle or length, change it in steps and watch for arcs flipping to the major arc (it showed up as a full circle in HandleStock Sketch2 below 42°). Revert at once if it happens.

### Reverting in-memory damage
- Driving dims back and forth can leave a part in a different solution, with new fillet errors and a different volume, even with the same values. `cast(doc.Extension,"IModelDocExtension").ReloadOrReplace(False, doc.GetPathName(), True, True)` reloads the saved file and discards the changes, even while an assembly uses it. Then rebuild the derived parts.
- Never save parts derived from a master you have been experimenting on. `save_dirty()` saves everything dirty, so save in a loop that skips the master and its derived parts. Compare body volumes with a clean reload before saving.

### Derived / mirrored / inserted parts
- A part made with InsertPart (master sketches or bodies) breaks silently when the parent's topology changes. After any cut in a master (e.g. PlateArm), rebuild every child (PlateArm_ M, ArmSpacer) and check `GetErrorCode2()` and that the body exists: ArmSpacer was once saved with **no body**.
- Before trusting a bounding box after a failed rebuild, roll back: `fm.EditRollback(3, "Body-Delete/Keep 1")` lists the bodies before the delete; `fm.EditRollback(1, "")` returns to the end.
- Mirror Components copies that are not opposite-hand keep the orientation chosen when they were created. When the source part's frame changes, they can end up reversed (IgliCoating-2/-3). Fix: suppress them and add real instances mated like the source.

### Moving a mechanism without breaking it
- To check a pose (e.g. the lever at full draw): `sweep(asm, ("transform", arm, pivot_mm, axis), angles_deg, measure)` sets `Transform2` about the pivot (row-vector: R' = R·Q, T' = (T−P)·Q + P), measures, restores and verifies. Don't rebuild in between.
- Interference with volumes: `interference(asm, a, others)` (selection, `IInterferenceDetectionMgr.GetInterferences()`, `Done()`); raw `IInterference.GetInterferenceBody()` vertices are in world coordinates. `Done()` marks the assembly modified (don't save for that). **Crash risk (12-21)**: 3 SolidWorks crashes in ~11 interference runs (also `ToolsCheckInterference2`): save first, prefer `clearance()`. `IBody2.Operations2` intersect on copied bodies returned error 2 (unusable).

### Replace components (keep mates)
Select the instances from the top assembly (`comp.Select4(append, None, False)`), then `asm.ReplaceComponents2(newPath, "Default", False, 0, True)` — replaces only the selected instances, re-attaches mates when topology matches (worked for 3x27 → 3x33 Dowel). It triggers a re-solve: under-defined mechanisms (Slider carriage on path mates, Arm) drift ~0.5–1 mm; report it.

### Interference check between a few components
`r = asm.ToolsCheckInterference2(n, VARIANT(VT_ARRAY|VT_DISPATCH, comps), coincident)` → `(comps, faces)`; comps come in pairs. Pre-select neighbours by overlapping `GetBox` AABBs. Sanity-check with coincident=True (a pin in its hole must show up).

### Insert a component and mate it (in a subassembly)
Activate the subassembly (`swApp.ActivateDoc3("A. Slider.SLDASM", False, 0, 0)`; opening a part with OpenDoc6 makes it the active doc, so re-activate the assembly before asm-only helpers). `asm.AddComponent5(path, 0, "", False, "", x, y, z)`, then select faces with `cast(face,"IEntity").Select4(append, None)` and `asm.AddMate5(type, align, False, 0,0,0,0,0,0,0,0, False, False, 0, 0)` → `(mate, status)`; status 1 = OK. Concentric align 2 (closest); face-to-face coincident align 1 (anti-aligned). Verify position along the axis afterwards.

### Materials and appearances (what works)
- Material: `IPartDoc.SetMaterialPropertyName2(cfg, db, name)` per configuration. db = full path of the .sldmat or its name (`"My Materials"` once its folder is in `swFileLocationsMaterialDatabases`). SW library: `C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\lang\english\sldmaterials\solidworks materials.sldmat` (UTF-16 XML; materials like "6061-T6 (SS)", "Alloy Steel", "POM Acetal Copolymer"). Custom materials: write a UTF-16 .sldmat (classification > material > physicalproperties EX/NUXY/ALPX/DENS/KX/C/SIGXT, shaders pwshader2 path relative to data\graphics\Materials). Check density with `ext.CreateMassProperty()`.
- Applying a material resets the part-level colour to the material colour. Part-level colour (`doc.MaterialPropertyValues`) is NOT display-state specific; body colours are removed with `body.RemoveMaterialProperty(2, None)` (afterwards `MaterialPropertyValues2` returns the effective material colour, not None).
- Assembly component colour IS display-state specific: apply the assembly display state (`cfg.ApplyDisplayState(name)`), then set `comp.MaterialPropertyValues = VARIANT(VT_ARRAY|VT_R8, 9 values)` (works on nested components from the top assembly); remove with `comp.RemoveMaterialProperty2(1, None)` in that display state.
- Dead ends: `ext.GetDisplayStateSetting()` throws ("server threw an exception") even on the active part; `comp.SetMaterialPropertyValues2(…, 3, [DS])` does nothing; `AddDisplayStateSpecificRenderMaterial` with color.p2m adds an entry but doesn't display.
- Verify appearance changes with `sw_screenshot` (zoom with `comp.Select4` + `ViewZoomToSelection`).

### Auditing constraint status
- `GetConstrainedStatus()` is reliable only for components of the ACTIVE document. Audit each subassembly: `ActivateDoc3`, read its top-level components, then `CloseDoc` the window (the doc stays loaded under the top assembly).
- After reopening, flexible subassemblies can read 5 in the non-active config until `ForceRebuild3(True)`. Snapshot transforms before and after to confirm nothing moved.
- Configurations can use different mate sets. Re-walk the mate group after each `ShowConfiguration2` and compare `IsSuppressed()`.
- Mirrored subassembly files (MirrorA. Cam) get the source's pattern/mirror instances as plain, unmated parts.
- Mirror-component instances whose seed is suppressed float silently.

### Save
Prefer `save_verified(doc)` or `save_dirty()`, except right after experimenting on a master part (see "Reverting in-memory damage"). Otherwise loop over `swApp.GetDocuments()` and `Save3(1,0,0)` the ones with `GetSaveFlag()`. If SolidWorks runs low on memory: save often and close part windows you're done with (`swApp.CloseDoc(title)` for visible docs other than the top assembly; this only closes the window).

## Improving the interface
Calls are logged; `sw2025\tools\fluency_report.py` shows failures, retries, helper share. Turn top causes into a hint, a `cad_tools` helper (written twice = belongs there) or a line here, with a test.
