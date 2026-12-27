# Sketches and parts

## Contents
- Defining a sketch fully
- Editing a sketch by API
- Finding faces and edges
- Derived, mirrored and inserted parts
- Surfaces to solid (Knit)
- Undoing damage in memory

## Defining a sketch fully
One call per part, on the visible, active part:
```python
rep = sketch_define(d, describe=True)     # adds relations, then design-intent dimensions, tests each one
```
- Read `rep` before saving: `ok`, then per sketch `cotes_ajoutees` (what was added, with the reason), `refuse`, `presque` (near misses) and `reste` (still free). Nothing in the tool saves.
- It never removes an existing dimension or relation, moves nothing by more than 1e-9 m, and never calls SolidWorks' auto-dimensioning.
- It skips sketches with splines. `sketch_spline_redraw(d, name, tol_mm=0.01)` replaces a spline by lines and tangent arcs; the tolerance is a design decision, so ask him.
- Near misses (a radius of 11.250004) are dimensioned as they are: rounding moves geometry, so it is his call.
- If the part has derived children, compare them: `sketch_children(path, [folder])`, `sketch_children_snapshot(kids)` before, `sketch_children_compare(before)` after.
- Never delete a sketch because it looks unused: assembly mates and in-context references don't show in `sketch_usage`.
- Full method: `sw2025\docs\SKETCH_METHOD.md` in the server's repository.

## Editing a sketch by API
- Enter with `feat.Select2(False, 0); doc.EditSketch()`, then `sk = cast(sm.ActiveSketch, "ISketch")`. Leave with `sm.InsertSketch(True)`.
- New geometry: `sm.AddToDB = True`, then `CreateLine`, `CreateArc(cx,cy,0, x1,y1,0, x2,y2,0, dir)` (dir 1 = CCW, −1 = CW; endpoints at the exact radius, full precision) or `CreateCircleByRadius`, then `sm.AddToDB = False`.
- Relations: select the entities, then `doc.SketchAddConstraints("sgSAMELENGTH")` and so on. (`ISketchRelationManager.AddRelation` returns nothing usable.)
- Dimension between two points: select them (sketch origin: `ext.SelectByID2("Point1@Origin","EXTSKETCHPOINT",…)`), then `AddHorizontalDimension2` or `AddVerticalDimension2` inside `dim_input_off()`, and set the value with `dim.SetSystemValue3(v, 1, None)`. The part must be visible. Check `sk.GetConstrainedStatus()` (3 = fully defined).
- To change an existing dimension, use `set_dim(d, "D1@Sketch1", value_mm=...)`: it rebuilds and puts the old value back if new errors appear.
- Hole circles drawn on a construction circle share its centre point, so deleting relations doesn't detach them. Delete the circle, recreate it, and add the equal relation and diameter again (the diameter dimension can live on the deleted circle).
- `ISketchRelationManager.GetRelations(1)` lists dangling relations; `DeleteRelation(rel)` removes one. Error 51 (swSketchErrorExtRefFail) usually means a relation to a model edge that changed.
- Sketch in model coordinates: `cast(cast(sk.ModelToSketchTransform,"IMathTransform").Inverse(),"IMathTransform").ArrayData`.
- The first time you drive a sketch angle or length, change it in steps and watch for arcs flipping to the major arc. Revert at once if it happens.
- Redrawing a sketch changes face IDs, and every fillet on those faces loses its edges: `fillet_record` before, `fillet_reapply` after.

## Finding faces and edges
They have no stable name. Find them by geometry and assert the count: `find_faces(d, type="cylinder", radius_mm=1.5)`, `find_edges(d, kind="line", along="z", feature_name="...")`. Never by position in a list or by a point on the screen.

`flat_mill_check(d, "all")` lists what a flat end mill can't cut on a plate part.

## Derived, mirrored and inserted parts
- A part made with InsertPart (master sketches or bodies) breaks silently when the parent's topology changes. After any cut in a master, rebuild every child and check `GetErrorCode2()` and that the body exists: one was once saved with **no body**.
- Saved bodies can be stale: take the volume baseline after a rebuild.
- Before trusting a bounding box after a failed rebuild, roll back: `fm.EditRollback(3, "Body-Delete/Keep 1")` lists the bodies before the delete; `fm.EditRollback(1, "")` returns to the end.

## Surfaces to solid (Knit)
Proven on SW 2017, 2026-12-22 (there, `Nothing` replaces `None`):
1. `doc.GetBodies2(1, False)` lists the sheet bodies. Count open edges per body: `edge.GetTwoAdjacentFaces2()` with a None entry = open edge.
2. Several open shells: measure the seam gap first (sample one shell's open edges with `Evaluate`, then `GetClosestPointOn` on the other shell's open edges) to choose the tolerance.
3. Select every sheet body with **mark 1**: `ext.SelectByID2(bodyName, "SURFACEBODY", 0,0,0, append, 1, Nothing, 0)`. With `body.Select2(append, Nothing)` (no mark) the selection succeeds but the knit silently returns None.
4. `fm.InsertSewRefSurface(True, True, False, 1e-5, 1e-5)` = (UseGapFilters, TryToFormSolid, MergeEntities, KnitTolerance, MaxValueForGapRange), in metres.
5. Check: 1 solid body, 0 sheet bodies, 0 open edges, `body.Check3` fault count 0, plausible volume.

## Undoing damage in memory
- Driving dimensions back and forth can leave a part in a different solution, with new fillet errors and a different volume, even with the same values. Test a risky dimension on a copy (`copy_to_scratch([path])`).
- `reload(d, discard=True)` brings the saved file back, even while an assembly uses it. Then rebuild the derived parts.
- Never save parts derived from a master I have been experimenting on (`save_dirty()` would: save in a loop that skips the master and its children). Compare body volumes with a clean reload before saving.
