# Fully defining a sketch with design-intent dimensions

Tool: the `sketch_*` functions of [`sw_helpers.py`](../sw_helpers.py), preloaded in every `sw_run_script`
call (also via `h.`). Nothing in the tool saves. The caller saves, after reading the report.

## The rules (Gabriel)

1. **Design intent, not auto-dimension.** Radii, diameters, slot widths, centre distances, wall
   thicknesses, angles, located from a meaningful datum (origin, pivot centre, an edge). No baseline or
   ordinate chains. Never brute-force auto-dimensioning: `sketch_define` never calls `FullyDefineSketch`.
2. **Keep what exists.** Existing dimensions and relations are never removed. Add as few as possible.
3. **Nothing moves.** No sketch point moves more than 1e-9 m, body volume unchanged.
4. **Zero rebuild errors, red or yellow**, in the part and in every derived child. An old error counts too:
   fix it or report it, never leave it.
5. **Every under-defined sketch ends fully defined, used or not.** `sketch_define` defines unused sketches
   too (no feature depends on them) and never deletes anything. Deleting an unused sketch
   (`sketch_delete_unused`) is not part of the standard workflow: only when the user explicitly asks.
6. **No splines.** Replace them with real lines and tangent arcs (`sketch_spline_redraw`, below).
7. **Edit the original, don't stack patches.** If a shape is wrong, edit the sketch or feature that made it.
   A separate feature is right only for a real separate machining operation (a relief cut after assembly, a
   tapped hole, a chamfer pass), or when the shape belongs to a different master (a derived part's own local
   feature). A second cut that only corrects the first one's sketch is a patch: fold it into that sketch.
8. Not sure whether a sketch is yours to touch, or whether a relation is intended: write "unclear, ask Gabriel".

## One call per part

```python
doc = cast(swApp.OpenDoc6(path, 1, 1, "", 0, 0)[0], "IModelDoc2")      # visible: see pitfalls
kids = sketch_children(doc.GetPathName(), [folder])                     # derived parts (repeat on each kid for grandchildren)
before = sketch_children_snapshot(kids, close=False)
swApp.ActivateDoc3(doc.GetTitle(), False, 0, 0)
rep = sketch_define(doc, describe=True)                                 # relations, then dimensions, then checks
after = sketch_children_compare(before)                                 # rebuild each child, volume, bodies, errors
```

Read `rep` before saving anything:

- `rep["ok"]`: every treated sketch is fully defined, nothing moved, volume same, no error.
- per sketch: `relations_ajoutees`, `cotes_ajoutees` (each with its reason in brackets), `refuse` (what
  SolidWorks rejected), `presque` (near misses, see below), `reste` (segments still free).
- `ignorees`: sketches skipped and why (splines, inherited from a master, suppressed).
- `reconstruction_seule`: what a plain forced rebuild changes before the tool touches anything. If the
  volume changes here, the saved body was stale; it is not the tool.
- `verification`: before/after comparison.

Other calls: `sketch_audit(doc)` (list of under-defined sketches; with `dossiers=[folder]` it also says
`sans_usage`, for information), `sketch_describe(doc, name)` (readable list of dimensions and relations),
`sketch_usage(doc, [folder])` (what each sketch feeds, here and in derived parts).

Options of `sketch_define`: `equal="chain"` (equal radii only inside one closed contour; `"all"` also equal
holes across the sketch; `"none"` off), `align_centres=False`, `datums=[...]` (points to dimension from first),
`snap_um=0.0` (see near misses), `include_unused=True` (default: unused sketches are defined like the others;
`False` only lists them in `sans_usage` / `ignorees` without dimensioning them, using `dossiers` to look for
derived parts).

## Unused sketches (only on explicit request)

If the user asks to remove unused sketches: `sketch_usage(doc, [folder])`, then
`sketch_delete_unused(doc, dossiers=[folder])` (dry run, lists only), then
`sketch_delete_unused(doc, sketches=[...], dossiers=[folder], dry_run=False)` with the names the user approved.
Rebuild and check derived children and assemblies afterwards.

## What the tool adds, in order

Relations first: coincident ends and points on the origin, horizontal/vertical lines, tangent joints,
concentric arcs, perpendicular corners, parallel flanks of an inclined slot, colinear halves of one edge cut
by a single arc, equal radii inside the same contour. Only when the geometry already satisfies it within
1e-9 m; a "nearly" is reported in `presque`, not forced.

Then dimensions, greedily, the roundest value first: slot widths, hole diameters, radii, centres from the
origin or from the previous centre of the same pattern, lengths, angles. Every relation or dimension is
tested: if a point moves, or the dimension comes back driven (redundant), it is undone at once.

## Splines

`sketch_define` never touches a sketch with a spline. Use, one sketch per call:

```python
r = sketch_spline_redraw(doc, "SlotsMidOnly", tol_mm=0.01)
```

It replaces each spline by real lines and tangent arcs (biarcs, never a polyline) within `tol_mm`, then
defines the sketch. The volume changes a little (that is the point of a tolerance) and the old spline face
becomes several faces, so rebuild and check every derived child and the assemblies. `tol_mm` is a design
decision: ask Gabriel. A blob-like spline (MidPocket) gives many arcs with non-round radii; redrawing it by
hand as a simple shape is usually better.

## Pitfalls

- **Dimensions need the part active and visible.** `AddDimension2` throws in a hidden document. Relations
  and reading work hidden. The tool activates the part itself; derived children can stay hidden.
- The tool sets and restores these preferences in `try/finally`: 9 auto relations off, 10 input dimension
  value off (otherwise the Modify box hangs the call), 100 overdefining prompt off, 101 driven by default
  on, 642 scale on first dimension off. After a crash check they are back to True, True, False, True, True.
- `ISketchRelationManager.AddRelation` returns nothing usable: select + `SketchAddConstraints`.
- Segment IDs repeat between lines and arcs: identify a segment by (type, id).
- Saved bodies can be stale: PlateArm changes by -1.163 mm3 and RiserClamp by -0.263 mm3 on a plain forced
  rebuild. Take the baseline after `ForceRebuild3`.
- A derived part opened alone, without its parent in the same folder or its assembly, can fail to rebuild
  (handles, SliderSpacer). Test children with the whole Components folder copied.
- `sketch_usage` cannot see assembly mates or in-context references on a sketch. `PinPathsLocal` in
  SliderBody_OutPlateV2 carries the A. Slider path mates and looks unused. If deletion is ever requested,
  pass such names in `keep=`.
- Near misses (`presque`): a centre 0.4 um off an axis, a radius of 11.250004. The tool dimensions the real
  value and flags it. Rounding or snapping moves geometry, so it is Gabriel's call.
- An isolated sketch point or a free construction line gets a dimension flagged "a supprimer ?": the tool
  dimensions it; ask Gabriel before removing anything.
- Never save a derived child after experimenting on its master; close without saving and reopen.
- A call running over 60 s is probably a modal dialog: stop and tell Gabriel.
