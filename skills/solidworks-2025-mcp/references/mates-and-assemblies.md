# Mates and assemblies

## Contents
- Re-point a mate without deleting it
- Insert a component and mate it
- Replace components, keep their mates
- Path mates (slider following a groove)
- Posing a mechanism, clearances
- Auditing constraint status
- Mirrored subassemblies
- What the API can't do

Snapshot with `snapshot_all(asm)` before any change here and compare with `nothing_moved` after. Check the mates in every configuration with `asm_check(asm)`.

## Re-point a mate without deleting it
```python
d = cast(mateFeat.GetDefinition(), "IConcentricMateFeatureData")  # or IParallelMateFeatureData, ...
ents = list(d.EntitiesToMate); ents[i] = newFace
d.EntitiesToMate = VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_DISPATCH, ents)
mateFeat.ModifyDefinition(d, doc, None); doc.EditRebuild3()
```
If the new face's axis is opposite to the old one (dot = -1) and the mate turns error 47, flip `d.MateAlignment` (0↔1). Find a replacement face by coaxiality (|dot(axis)| ≈ 1 and |(o−P)×D| ≈ 0) and matching diameter: `coaxial(comp_a, comp_b)` lists the pairs.

InPlace mates don't support `IMate2`; `mates(asm)` lists them anyway and walks mate folders.

## Insert a component and mate it (in a subassembly)
1. Make the subassembly active: `activate("<name>.SLDASM")`. Opening a part makes the part active, so activate the assembly again before assembly-only helpers.
2. `asm.AddComponent5(path, 0, "", False, "", x, y, z)`.
3. Select the faces with `cast(face, "IEntity").Select4(append, None)`.
4. `asm.AddMate5(type, align, False, 0,0,0,0,0,0,0,0, False, False, 0, 0)` gives `(mate, status)`; status 1 = OK. Concentric: align 2 (closest). Face to face coincident: align 1 (anti-aligned).
5. Check the position along the axis.

## Replace components, keep their mates
Select the instances from the top assembly (`comp.Select4(append, None, False)`), then `asm.ReplaceComponents2(newPath, "Default", False, 0, True)`. It replaces only the selected instances and re-attaches mates when the topology matches (worked for a 3x27 to a 3x33 dowel). It triggers a re-solve: under-defined mechanisms drift about 0.5 to 1 mm. Report it.

## Path mates (slider following a groove)
- "Follow the curve and stay flat": Pitch/Yaw = Follow Path, axis = the part's long axis. Roll = Up Vector = the assembly plane whose normal is the plate normal, axis = the part's thickness axis. Path Constraint = Free. An Up Vector plane lying in the path plane fails on arcs ("Path Pitch-Yaw control is not satisfied").
- A path mate on an inserted master sketch is refused. Convert the entities into a local sketch in the part and pick the open loop with SelectionManager.
- A path made of a SINGLE LINE behaves as an infinite line. The solver can flip a two-pin carriage so one pin is far past the slot end, with no error shown. Fix: a limit distance mate (`AddMate5` type 5 with Distance and upper ≠ lower) from the pin point to the line's start point.
- Don't extend a path past the real end stop: in a driven assembly the mechanism settles into the extension. Path end = groove end.
- Test the travel with a UI drag (computer use). `IDragOperator.Drag` and `DragAsUI` gave flipped poses or moved nothing. A temporary coincident to a path point on top of the path mate is over-defined.
- Read the path mates of a flexible subassembly before adding an orientation mate to it. A Parallel mate between a latch part and a plate once sent the solver into a loop: stop if one solve runs over about 60 s.
- A flexible subassembly saved in a bad pose in one configuration: select it, `CompConfigProperties5(2, 0, True, True, "Default", False, False)` (rigid), rebuild, then the same call with 1 (flexible), rebuild.
- `reload(doc, discard=True)` may open "Rebuild this document?", which blocks the call: click Rebuild with computer use, then fetch the job result.

## Posing a mechanism, clearances
- A pose (for example a lever at full draw): `sweep(asm, ("transform", arm, pivot_mm, axis), angles_deg, measure)` turns the component about the pivot, measures at each step, restores and verifies. Don't rebuild in between.
- By hand: R' = R·Q, T' = (T−P)·Q + P (row vectors), `rotate_about(data, point_m, axis, angle_rad)`. Save the transform to JSON first and check the restored one is within 1e-12.
- `clearance(asm, a, b)` gives the minimum distance with its points, `clearances(asm, a)` sorts the neighbours. `interference(asm, a, others)` gives volumes; read the crash warning in SKILL.md first. With `coincident=True` it also reports touching faces, a good sanity check: a pin in its hole must show up. Raw `IInterference.GetInterferenceBody()` vertices are in world coordinates.
- Raw check between a few components: `asm.ToolsCheckInterference2(n, VARIANT(VT_ARRAY|VT_DISPATCH, comps), coincident)` gives `(comps, faces)`, comps in pairs. Choose the neighbours first by overlapping `GetBox` boxes.
- Faces from `comp.GetBodies3(0)[0]` belong to the assembly: they can be selected for mates.
- `IBody2.Operations2` intersect on copied bodies returned error 2 (unusable).

## Auditing constraint status
- `GetConstrainedStatus()` is reliable only for components of the active document. Audit each subassembly: activate it, read its top-level components, then close the window (the document stays loaded under the top assembly).
- After reopening, flexible subassemblies can read 5 in the non-active configuration until `ForceRebuild3(True)`. This is the one case for that call: snapshot the transforms before and after to confirm nothing moved.
- Configurations can use different mate sets. Walk the mates again after each `ShowConfiguration2` and compare `IsSuppressed()`. Switch back to the original configuration at the end.

## Mirrored subassemblies
- Mirrored subassembly files get the source's pattern and mirror instances as plain, unmated parts.
- Mirror-component instances whose seed is suppressed float silently.
- Copies that are not opposite-hand keep the orientation chosen when they were created. When the source part's frame changes they can end up reversed. Fix: suppress them and add real instances mated like the source.
- **Editing a component mirror:** `AccessSelections`, `ModifyDefinition`, then always `g.ReleaseSelectionAccess()` on the same `g`. Without the release the mirrored parts are never drawn again, also after save and reopen, while `Visible`, `IsHidden`, boxes, places and errors all look right (A. Riser, 22 parts, 26 December 2026). A file saved like that was not cured by any show, rebuild or redefine call: go back to the last version that draws and repeat the edit. Check after such an edit: `len(asm.GetVisibleComponentsInView())` in a window (31 broken, 48 right), or a brightened top view, since black limbs hide on the dark background.
- A mirror component feature rebuilds the mirrored file's mates on every open, so a repair inside that file doesn't last. `IAssemblyDoc.DissolveComponentPattern` turns the copy into an ordinary assembly with its own mates (done on PX2, 2026-12-05).

## What the API can't do
Do these in the UI with computer use:
- Choosing which children of a mirrored subassembly are opposite-hand (`IMirrorComponentFeatureData` then `ModifyDefinition` returns False): Edit Mirror Components, step 2, untick "create opposite hand" for fasteners and bearings.
- Creating a path mate (`AddMate5` can't, type 15) or editing its options (there is no IPathMateFeatureData): FeatureManager filter box, right-click the mate, Edit Feature. Cancelling the edit can pop "alignment of the following mates was reversed": reload from disk after cancelling.
