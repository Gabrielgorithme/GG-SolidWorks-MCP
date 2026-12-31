---
name: "solidworks-2025-mcp"
description: "Use for any work in SolidWorks 2025 or later (2027) on Gabriel's own PC through his GG-SolidWorks-MCP server: the PX2 crossbow or any other part or assembly, sketches, dimensions, mates, rebuild errors, clearances, masses, materials, moving CAD files, pictures of the model. Holds the connection check, his CAD rules, the safe edit recipe and the API traps. Not for SolidWorks 2017 at Ambiance Lumière: solidworks-2017-plan-fabrication draws a part there, solidworks-eclate-nomenclature-erp an exploded view."
---

# SolidWorks 2025 and later through GG-SolidWorks-MCP

The server is `GG-SolidWorks-MCP\sw2025\server.py` on Gabriel's main PC (not on his second one). Its tool descriptions already give the result format and the main preloaded helpers. This file holds what they don't say.

## 1. Connection check, before any work

**In Claude Code on that PC** (a PX2 worker, a local session) the tools are `mcp__solidworks__sw_*` or `mcp__SolidWorks_2025__sw_*`: load them with ToolSearch, skip step 1, and start with `sw_ping`. A PX2 worker reports a failure in its result, it does not wait for Gabriel.

**From the cloud or a phone:**
1. `get_device_info`: `SolidWorks 2025` must be `announced` in `localMcpServers`. If it is his second PC, say it is the wrong one.
2. Load the tools in one ToolSearch: `select:mcp__remote-devices__SolidWorks_2025__sw_ping,mcp__remote-devices__SolidWorks_2025__sw_run_script,mcp__remote-devices__SolidWorks_2025__sw_job_result,mcp__remote-devices__SolidWorks_2025__sw_tree,mcp__remote-devices__SolidWorks_2025__sw_screenshot,mcp__remote-devices__SolidWorks_2025__sw_api_lookup`
3. `sw_ping`, then do what its `next` and `hint` say. If it fails, **tell Gabriel immediately**: no silent retries.

No `next` in the answer means a server from before 2026-12-21: results are plain text, `cast()` is needed on every `object` return, and `comp`, `dim`, `set_dim`, `mass`, `clearance`, `interference`, `sweep` and `reload` don't exist. Ask him to update the repository and restart Claude Desktop.

## 2. Gabriel's rules

- Saving is allowed. **Never delete a file** without his explicit permission (deleting features, mates or annotations inside a model is fine).
- **Never rename a file or change a file title** unless he asks. Moving files to a folder he names is fine when he asks.
- **Edit the original sketch or feature, don't stack a patch on it.** Ask which existing sketch makes the wall, and change that one. A separate feature is right only for a real separate machining operation (a drilled or tapped hole, a pocket at another depth, a chamfer pass).
- **Draw what he can edit**: `sketch_from_intent` with relations first, then a few NAMED dimensions with round values (`Hub_R`, `Wall_T`, never `D1` or 4.7439). Before the first sketch, read `references/drawing-and-correcting.md`. Done means shown: `sketch_quality` says "editable yes, agent standard yes", `edit_test` passes on three named dimensions, `patch_audit` has no "yes" row of mine.
- Real lines and tangent arcs only, never splines or polylines standing in for arcs: he rejects faceted geometry.
- On parts he machines, every sketch I create or edit ends fully defined, never auto-dimensioned. Finishing somebody else's under-defined sketch: `sketch_define`, in `references/sketches-and-parts.md`.
- **Leave no rebuild error and no missing constraint.** What the API can't do, do in the UI with computer use; don't hand him steps.
- His SolidWorks runs low on memory: save after each feature, keep at most about 5 document windows open, close the ones I opened.
- A call still running after about 60 s is usually a dialog waiting for a click. Tell him right away, don't wait silently.
- A new API lesson goes into this skill: here if it bites on every job, otherwise in the matching reference file. If it contradicts a line, replace that line.

## 3. The safe edit

```python
print(dialogs(), open_windows())             # dialogs() must be empty
print(backup_zip(r"<CAD folder>", r"<...>_backup_<date>_SW.zip"))   # before structural changes; refuses to overwrite
d = open_doc(path)
state["inv"] = inventory(d)                  # part: features, fillet edges, radii, volume
state["fil"] = fillet_record(d)              # only if a sketch under fillets or chamfers will change
state["pos"] = snapshot_all(asm)             # assembly: every component in every configuration
with quiet():                                # no What's Wrong or Modify window
    ...                                      # set_dim, sketch_define, feature edits
print(fillet_reapply(d, state["fil"]))       # only if edges were lost
print(part_check(d), inventory_diff(state["inv"], inventory(d)))    # every line must be intended
print(nothing_moved(state["pos"], snapshot_all(asm)))               # {} = nothing moved
print(save_verified(d))                      # save BEFORE any export or check on the big assembly
```

- **Order that loses nothing:** edit, rebuild, `save_verified`, then exports, interference and pictures in a separate script. A new part gets its name on disk before its window is closed.
- `backup_zip` does not test the archive: run `zipfile.ZipFile(z).testzip()` on it (None = good). Structural changes are mates, references and file moves.
- **On an assembly use `EditRebuild3`, never `ForceRebuild3`**: it re-solves under-defined mechanisms in flexible subassemblies and moves them. If something moved, `swApp.CloseAllDocuments(True)` and reopen: the saved positions come back. That call drops every unsaved change, his included, so check `docs()` for modified documents first.
- `snapshot_all` and `asm_check` switch configurations, and `part_check` rebuilds, so all three can mark the document as modified. When only reading, use `part_check(d, rebuild=False)`.
- **An assembly whose mates have more than one solution (angle mates, for example): save with `save_watched`.** A rebuild, a configuration change or the save itself can jump a part to the other solution with no error. `ref = watch_places(asm, ["Arm-1", "Sub-1/Lever-1"])` before the first edit, then `save_watched(asm, names, ref)` instead of `save_verified`: it compares the named parts in every configuration. `NOT SAVED` = nothing was written; `SAVED, BUT` = put the backup back. After a move that is meant, read `ref` again.
- Save the documents I meant to change with `save_verified(d)`. `save_dirty()` saves everything that is dirty, including parts derived from a master I was only experimenting on.
- Look at one `sw_screenshot` before calling it done.
- A shape change that will take several tries, or one to prepare while he is using SolidWorks: load `solidworks-rehearse-replay`. The tries happen on copies on the second PC, and the main one gets one pass of the final script.

### Files made in an older SolidWorks

Two PCs may run different versions. A newer SolidWorks opens an older file, converts it in memory and marks it modified at once; saving it makes it unreadable for the older one, **for good**.
- Saving such a file is refused (`error.kind` `old_format`), also by a direct `Save3`, and for an assembly or drawing that uses such parts. Don't look for a way around it: read the file, or work on a copy. Only when the user says the files may be upgraded: `save_verified(d, upgrade=True)`, or `with allow_upgrade():` around a direct call.
- `dirty` on a file marked `converted` doesn't mean somebody edited it. `save_state(d)` says which it is; `real_edit: None` = can't be told.
- `close_own()` and `close_doc(d)` close a file that is only converted. One that was rebuilt, or shown in a window, stays open with the reason (`why_left`): drop it with `discard=True` only if I know that I made no edit worth keeping. So does one a helper edited. But a change made directly by a script to a dimension's name, a colour, the summary information, a cut-list property, a configuration's description or a component's visibility is not noticed, and is lost when the file is closed, also when it closes with its assembly (`notes` names those parts): save a copy first if it matters.
- For the older PC: `check_older_version(d, 2025)` (SolidWorks 2026 SP3 and later) lists what gets in the way, `save_as_older(d, new_path, 2025)` writes a copy to new files, the parts of an assembly included as `<name>_2025`. Not tried on a running SolidWorks 2027 yet: check the result there before relying on it.

## 4. Scripts: what bites

**Calls and results**
- On `ok: false`, read `error.hint` and `error.signature` before retrying. Don't resend a near-copy of the same script.
- After about 50 s a call comes back `state: "running"`: make ONE `sw_job_result(job_id, wait_s=...)` call, don't poll. A result is given once. From the cloud, keep `wait_s` under about 80 s: the bridge to the PC gives up somewhere between 80 and 140 s, and `sw_job_result(0)` then lists what is still running.
- The `state` dict survives between calls and jobs, not a server restart. Write anything important to a JSON file on his disk (`%TEMP%`). Python runs on his Windows PC, so `os`, `shutil` and `zipfile` act on his disk.
- `set_dim` raises when SolidWorks refuses the value (driven, frozen, out of range); nothing has changed then.
- `read_only_server` and `denied_path` errors are guards he set. Don't work around them with `os` or `shutil`.

**Signatures**
- `out` parameters are not passed, `inout` ones are, and both come back in a tuple: `doc.Save3(1, 0, 0)` gives `(ok, err, warn)`, `swApp.OpenDoc6(path, 2, 1, "", 0, 0)` gives `(doc, err, warn)`. "Type mismatch" usually means a missing `inout` argument.
- Arrays: COM objects `VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_DISPATCH, list)`, ints `VT_ARRAY|VT_I4`, doubles `VT_ARRAY|VT_R8`.
- `cast()` is still needed where the type depends on the object: `GetSpecificFeature2`, `GetDefinition`, `GetSelectedObject6`, for example `cast(f.GetSpecificFeature2(), "IMate2")`.
- Check with `sw_api_lookup` before guessing a name.

**Files open without a window** (since 2026-12-24)
- `active_doc()` is still the last one opened, also in the next script. `activate(d)` gives a window until the script ends, `show(d)` leaves one for him.
- Before adding dimensions, mates or component changes: `activate(d)`, then select. Without a window SolidWorks opens no sketch and gives no error, a pattern or a mate deletion can fail, and it died once replacing a component.
- Fetch components again in each script: those kept from the script before answer None to `GetBox`.
- One document per file name, whatever the folder: a copy of `X.SLDPRT` does not open while `X.SLDPRT` is loaded, also by an assembly (error 65536, same title). Close the first, or give the copy another name.
- Close what I open: `with opened(path) as d:`. `close_own()` closes what scripts opened, never his documents.

**Also preloaded, but missing from the tool description** (`print(<name>.__doc__)` shows the usage): `components(asm, top_only)`, `find_components(key)` (substring of name or path), `comp_doc(comp)`, `docs()`, `open_windows()`, `tree(doc)`, `cylinders(comp)`, `coaxial(a, b)`, `world_point` / `world_vector(comp, v)`, `find_faces`, `find_edges`, `snapshot_all` / `nothing_moved`, `whats_wrong(doc)`, `rebuild(doc)`, `external_refs(doc)`, `copy_to_scratch(paths)`, `backup_zip`, `save_state(doc)`, `check_older_version`, `save_as_older`, `dim_input_off()`, `rotate_about`, `with timed("label"):`. A helper I had to write twice belongs in `cad_tools.py`: tell him.

**Use the helper, the raw call is a dead end**

| Don't | Do |
|---|---|
| `doc.FeatureByName(...)` (not on `IModelDoc2`) | `feature(doc, name)` |
| `swApp.ActivateDoc3(...)` (returns a tuple) | `activate(doc_or_title)` |
| `ReloadOrReplace(...)` (fails on its signature) | `reload(doc, discard=True)` |
| `CreateMassProperty()` (reported density 1.0) | `mass(x)` |
| `comp.GetBodies3(0)` (returns `(bodies, info)`) | `bodies(comp)`; geometry is in the part's frame, map points with `world_point(comp, p)` |
| `find_component("sub/comp-1")` (unreliable on full paths) | `comp("sub/comp-1")` |
| `doc.GetTitle()`, `GetPathName()`, `GetConfigurationNames()` on `as_specific(doc)` | call them on `active_doc()` or the document as `open_doc` gave it |
| `GetBodies2`, `GetPartBox` on `active_doc()` | `bodies(d)`, or `as_specific(d).GetBodies2(0, True)` |
| using a lookup's result unchecked (None or a tuple) | `comp` and `dim` raise with the closest names; **`feature(d, name)` returns None** when the name is absent, also when it went with a deleted parent: test it before `.Select2` or `.GetSpecificFeature2` |
| `dim(d, name).SystemValue` (it is a dict, not an API object) | `dim(d, name)["value_mm"]` or `["value_deg"]`; change it with `set_dim` |
| `exec(open(p).read())` for a script kept in a file (an error then names no line) | `sw_run_script(path=p)`, or inside a script `exec(compile(open(p, encoding="utf-8").read(), p, "exec"), globals())` |
| `ISelectionManager` | `ISelectionMgr` |
| `IFace2.FaceInSurfaceSense()` (inverted here) | `find_faces`, `face_info` |

**What freezes or crashes SolidWorks**
- Adding a dimension opens the Modify box and hangs the script: work inside `quiet()` or `dim_input_off()`.
- `InsertSketch(True)` on a sketch whose feature can't rebuild opens "Cannot rebuild the feature using this sketch". Leave it with `sm.InsertSketch(False)`, fix the cause, then rebuild.
- `AccessSelections` on a feature definition puts the feature in rollback: always call `ReleaseSelectionAccess()` in the same script.
- **An STL export of a lofted part crashed it 2 times out of 2** (2026-12-27): export STEP with `export_step` and mesh it outside SolidWorks.
- `interference()` marks the assembly modified: don't save for that. For a yes or no prefer `clearance(asm, a, b)`.
- **After a crash** (`sw_gone`) never repeat the call that did it. **`restart_needed`** means SolidWorks caught an internal fault, and most such processes die later: send `close_own()` as the whole script, stop, report. In both cases read `references/crashes.md`, use another way, and add the new cause to its list.
- Changing the view or zooming from a script can hang SolidWorks (it happened with `fast=False`, and the server warns about `fast=True`). Keep it in a short script of its own, and take pictures with `sw_screenshot`.

**Speed**
- About 4 ms per face. Never scan all faces of a big assembly in one call: filter components first with `comp.GetBox(False, False)` (world box, metres).

**Suppression**
- Suppressing a parent suppresses its children, and `SetSuppression2(1, ...)` brings back only the parent: use action 2. Never measure a feature by suppressing it.

## 5. Codes and conventions

- `IComponent2.GetConstrainedStatus()`: 1 unknown, 2 under, 3 fully, 4 over, 5 no solution. Reliable only for components of the ACTIVE document. `Solving`: 0 rigid, 1 flexible. `GetSuppression2()`: 0 suppressed, 2 resolved.
- `IMate2.Type`: 0 coincident, 1 concentric, 3 parallel, 6 angle, 15 path, 20 coordinate.
- `swFeatureError_e`: 46 over-defined, 47 ill-defined (often a wrong alignment after changing an entity), 48 broken.
- `IMathTransform.ArrayData` = [R(9), T(3), scale, ...], row vectors: world point = p·R + T, direction = p·R, with R's rows at [0:3], [3:6], [6:9].
- `IMateEntity2.EntityParams`, in top-level coordinates and metres: cylinder [point, direction, r, 0], plane [point, normal]. `ISurface.CylinderParams` = origin, axis, radius. `PlaneParams` = **normal first**, then point.

## 6. Read when needed

| File | Read it when |
|---|---|
| `references/drawing-and-correcting.md` | drawing any sketch or part, or changing the shape of one that exists |
| `references/crashes.md` | SolidWorks crashed, hung or says `restart_needed`; before exports, face loops or long checks on a big part or assembly |
| `references/mates-and-assemblies.md` | changing, repairing or adding mates, path mates, replacing or inserting components, posing a mechanism, auditing constraints, mirrored subassemblies |
| `references/sketches-and-parts.md` | editing sketches by API, defining them fully, derived or mirrored parts, surfaces to solid, undoing damage in memory |
| `references/files-and-references.md` | moving CAD files, broken or in-context references |
| `references/materials-and-colours.md` | assigning materials, colours or display states |

For an assembly review, start with `sw_tree(detail="summary")`: it shows only what needs attention.

## 7. Getting better

Gabriel's goal is agents that are fluent in SolidWorks, so each job leaves the next one faster. Every call is logged; `sw2025\tools\fluency_report.py --since <date>` shows the failure rate, the retries and the top causes. From 22 to 27 December 2026: 1 201 scripts, 20 % failed, and 42 % of the failed ones were sent again almost unchanged. A frequent cause becomes a hint in the server, a helper in `cad_tools.py` with its test, or a line here.

That first count stopped at midday on the 27th. Whole days: 22 to 27 December 1 487 scripts, 20.0 % failed, 40 % of those sent again; 28 to 30 December 693 scripts, 9.1 %, 57 %. Compare whole days only.
