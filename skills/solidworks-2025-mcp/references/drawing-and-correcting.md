# Drawing and correcting parts so that he can edit them

Rule (Gabriel, 2026-12-23): the person opening the part must understand it and be able to change it. A sketch whose 26 dimensions are called D1 to D26 and read 4.7439 is fully defined and still cannot be edited. A correction goes into the sketch that made the shape, not into a new feature on top.

The helpers are preloaded, take mm and degrees, and none of them saves. `print(sketch_from_intent.__doc__)` gives the full syntax; the longer guide is `sw2025\docs\SKETCH_INTENT.md` in the server's repository.

## Contents
- Changing a part that exists
- Drawing from an empty sketch
- Proving it

## Changing a part that exists
Which existing sketch or feature makes the wall to move? Change that one.
- A value: `set_dim(d, "Hub_R@Sketch_Hub", value_mm=11.5)`.
- A wall: `sketch_edit(d, "Sketch_Hub", remove=[...], points=..., entities=..., dims=...)`.
- Never a boss that fills an earlier cut, a cut that trims an earlier boss, or a second boss beside the first between the same two heights.

`print(patch_audit_table(patch_audit(d)))` lists the features that only correct an earlier one. `yes` = fold it into its sketch. `look` = decide, it may be a real operation.

**Fold recipe, on a copy first:**
```python
d = open_doc(copy); activate(d); rebuild(d)
snap = shape_snapshot(d, keep=mate_faces)        # keep: faces used by mates or derived parts
print(sketch_describe(d, "Sketch2"))             # names of the lines and arcs of the original sketch
sketch_edit(d, "Sketch2", remove=["Line33"], points={...}, entities={...}, relations=[...], dims={...})
print(rebuild(d))                                # [] or stop here
print(fold_delete(d, "Boss_ArmWide"))            # the patch and its sketch; refuses if something hangs on it
print(shape_compare(snap, d))                    # ok = same solid within 0.001 mm; kept_faces_lost must be []
```
- `ok: False`: `reload(d, discard=True)`. Never keep a fold that changed the shape without saying so.
- Fold in the order of the tree, one patch at a time.
- It can't always be folded: the original comes earlier, so later cuts and fillets now act on the added metal. Then change that cut itself, or leave the patch and say why.
- Move the lines of faces that carry mates, don't delete and redraw them.

## Drawing from an empty sketch
1. **Datum**: positions from the origin, the turning axis or the hole that matters.
2. **Relations first** (tangent, equal, concentric, symmetric, `along_x`, `same_y`), dimensions for what is left.
3. **Dimensions people think in**: diameters, radii, widths, walls, angles. Never two coordinates per point.
4. **Names** for dimensions, sketches and features: `Post_D`, `Sketch_Hub`, `Boss_Hub`.
5. **Round values**: 0.05 mm and 0.5 deg. A value that must stay odd (track, bearing fit) gets `why={...}`.
6. **Shared values** once, with `globals_set`, then `"=Plate_T"`.
7. **Few features**: one outline per height, holes of one operation in one sketch.

```python
swApp.NewDocument(swApp.GetUserPreferenceStringValue(C.swDefaultTemplatePart), 0, 0, 0)
d = active_doc()                                 # keep d as it comes, not as_specific(d)
globals_set(d, {"Plate_T": 5})
s = sketch_from_intent(d, "Sketch_Plate", plane_facing(d, "z"),
    points={"A": (-20,-10,0), "B": (20,-10,0), "C": (20,10,0), "D": (-20,10,0), "H": (12,0,0)},   # rough places
    entities={"Front": ("line","A","B"), "Right": ("line","B","C"), "Back": ("line","C","D"), "Left": ("line","D","A"),
              "Diag": ("c-line","A","C"), "Hole": ("circle","H",6)},
    relations=[("along_x","Front"), ("along_x","Back"), ("along_y","Left"), ("along_y","Right"), ("midpoint","O","Diag"), ("same_y","O","H")],
    dims={"Plate_L": ("len","Front",40), "Plate_W": ("len","Right",20), "Hole_D": ("dia","Hole",6), "Hole_X": ("x","O","H",12)})
print(extrude_named(d, s, "Boss_Plate", "=Plate_T", "Plate_T", toward="+z"))
fillet_named(d, "Fillet_Corners", 3, near=[(20,10,2.5), (-20,10,2.5)], radius_name="Corner_R")
# first save under its name, after checking the path is free: d.SaveAs3(path, 0, 0), 0 = OK
```
- Read every return: `status` 3 and `errors` []. An error removes the sketch and names what is free or in conflict: fix that and call again.
- "arc ... flipped" or a tangent on the wrong side: bring the rough points closer to the real place.
- "is not fully defined ... Still free": add the missing relation or dimension, don't fix the point in place.
- The next feature attaches to the first: `refs={"PlateFront": (0,5,0)}` picks the model edge there; `sketch_ref(d, s, "H")` a point of an earlier sketch.
- `revolve_named` and `sweep_named` work the same way. A sweep stops where its edge stops: read the volume.

## Proving it
```python
print(sketch_quality_table(sketch_quality(d)))   # "editable yes, agent standard yes"
print(edit_test(d, [("Plate_L@Sketch_Plate", 45, "+"), ("Hole_D@Sketch_Plate", 7, "-"), ("Plate_T", 6, "+")]))
print(patch_audit_table(patch_audit(d)))         # no "yes" row of mine
```
On an old part, judge only what I created or edited (`sketches=[...]`). All three go in the report.
