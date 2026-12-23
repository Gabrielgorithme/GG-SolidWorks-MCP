# Sketches a person can edit, and corrections made in the original

Rule (Gabriel, 2026-12-23): the person opening the part must understand it and change it. "Fully defined" alone does not give that: a sketch
whose 26 dimensions are called D1 to D26 and read 4.7439 is green and cannot be edited. And a correction goes into the sketch that made the
shape, not into a new feature on top.

Helpers: `sw2025/sketch_intent.py`, preloaded in `sw_run_script`. Lengths in mm, angles in degrees. None of them saves.
`print(sketch_from_intent.__doc__)` gives the full syntax. Finishing somebody else's under-defined sketch is still `sketch_define` (SKETCH_METHOD.md).

## 1. Changing a part that exists: correct the original
Before drawing anything, ask: **which existing sketch or feature makes the wall I want to move?** Change that one.
- A value: `set_dim(d, "Hub_R@Sketch_Hub", value_mm=11.5)`. A wall: `sketch_edit(d, "Sketch_Hub", remove=[...], points=..., entities=..., dims=...)`.
- A new feature is right only for a real separate operation: a drilled or tapped hole, a pocket at another depth, a chamfer pass, a groove.
- Never a boss that fills an earlier cut, a cut that trims an earlier boss, or a second boss between the same two heights beside the first.

`print(patch_audit_table(patch_audit(d)))` lists the features that only correct an earlier one and the sketch each belongs in (`since="2026-11-29"`:
only features made since). `yes` = fold it. `look` = decide: it may be a real operation. It works on a hidden copy, about 2 s per feature.

### Fold recipe (on a copy first)
```python
d = open_doc(copy); activate(d); rebuild(d)
snap = shape_snapshot(d, keep=mate_faces)        # keep: faces used by mates or derived parts
print(sketch_describe(d, "Sketch2"))             # names of the lines and arcs of the ORIGINAL sketch
sketch_edit(d, "Sketch2", remove=["Line33", "Line35"], points={...}, entities={...}, relations=[...], dims={...})
print(rebuild(d))                                # [] or stop here
print(fold_delete(d, "Boss_ArmWide"))            # the patch and its sketch; refuses if something else hangs on it
print(shape_compare(snap, d))                    # ok = same solid within 0.001 mm; kept_faces_lost = [] for the mates
```
- `ok: False`: `reload(d, discard=True)`, nothing was saved. Never keep a fold that changed the shape without saying so.
- Fold in the order of the tree, one patch at a time, and compare after each one. Fillets and trims made on a patch go with it.
- **It cannot always be folded without a change of shape.** The original comes earlier in the tree, so later cuts, grooves and fillets now act on the
  added metal too. A patch that refills an earlier groove, or stands where a later cut passes, is the usual case: change the groove or the cut itself, or
  leave the patch and say why.
- Editing an original that carries mates: keep the faces that carry them (move their lines, don't delete and redraw them).

## 2. Drawing from an empty sketch: say the intent, let SolidWorks compute
1. **Where from?** Positions from the origin, the turning axis or the hole that matters. Put positions shared by several features in one `Sketch_Layout` of points.
2. **Relations first**, dimensions for what is left: tangent, equal, concentric, symmetric, parallel, `along_x`, `same_y`.
3. **Dimensions people think in**: diameters, radii, widths, wall thicknesses, angles. Never two coordinates per outline point.
4. **Names**: `Post_D`, `Hub_R`, `Wall_T`. Name sketches and features too: `Sketch_Hub`, `Boss_Hub`.
5. **Round values**: 0.05 mm and 0.5 deg grid, whole or half millimetres when nothing prevents it. A value that must stay odd (track, bearing fit, coordinate from a model) gets `why={...}`.
6. **Shared values** (plate thickness, groove radius) once, with `globals_set`, then `"=Plate_T"` as the value.
7. **Few features**: one outline per height, holes of one operation in one sketch.

```python
swApp.NewDocument(swApp.GetUserPreferenceStringValue(C.swDefaultTemplatePart), 0, 0, 0)
d = active_doc()                                            # new part; keep d as it comes, not as_specific(d)
TOP = plane_facing(d, "z")                                  # plane names and axes differ between templates
globals_set(d, {"Plate_T": 5})
s = sketch_from_intent(d, "Sketch_Plate", TOP,
    points={"A": (-20, -10, 0), "B": (20, -10, 0), "C": (20, 10, 0), "D": (-20, 10, 0), "H": (12, 0, 0)},     # rough places, x y z of the part
    entities={"Front": ("line", "A", "B"), "Right": ("line", "B", "C"), "Back": ("line", "C", "D"), "Left": ("line", "D", "A"),
              "Diag": ("c-line", "A", "C"), "Hole": ("circle", "H", 6)},
    relations=[("along_x", "Front"), ("along_x", "Back"), ("along_y", "Left"), ("along_y", "Right"), ("midpoint", "O", "Diag"), ("same_y", "O", "H")],
    dims={"Plate_L": ("len", "Front", 40), "Plate_W": ("len", "Right", 20), "Hole_D": ("dia", "Hole", 6), "Hole_X": ("x", "O", "H", 12)})
print(extrude_named(d, s, "Boss_Plate", "=Plate_T", "Plate_T", toward="+z"))
fillet_named(d, "Fillet_Corners", 3, near=[(20, 10, 2.5), (-20, 10, 2.5)], radius_name="Corner_R")
# first save, after checking that the path does not exist: d.SaveAs3(path, 0, 0) (0 = OK); the title changes, close with swApp.CloseDoc(d.GetTitle())
```
- **Holes**: in a new part, holes that go through the plate belong in its outline sketch or in one `Sketch_Holes`, one per screw size. Added later, a hole is its own feature.
- **A wall round a hole** is dimensioned as a wall, so it stays when the hole grows: a point on the circle and one on the outer arc, both `same_x` with the centre, then `"Rim_W": ("y", "Q", "T", 5)`.
- **The next feature attaches to the first**: `refs={"PlateFront": (0, 5, 0)}` picks the model edge there, then `("collinear", "Root", "PlateFront")`. A point of an earlier sketch: `refs={"Post": sketch_ref(d, s, "H")}`.
- Give points as `(x, y, z)` of the part: the result is then the same on every PC. They need only be right to a millimetre or so, not on top of each other.
- Read every return: `status` 3, `errors` []. An error removes the sketch and names what is free or in conflict; fix that and call again.
- A tangent point can land on the wrong side when the rough place is far off: compare the volume with what you expect.
- A sweep goes both ways from its section but stops where the edge stops or turns a corner: read the volume.

A shape that comes from a calculation is rounded BEFORE the final solve, so the drawing and the simulation are the same shape (PX2: `tools/sw/round_outline.py`).
Never round a track, a bore, a bearing fit or a frozen part.

## 3. Prove it, and put it in the report
```python
print(sketch_quality_table(sketch_quality(d)))              # must say "editable yes, agent standard yes"; since=/sketches=[...] on an old part
print(edit_test(d, [("Plate_L@Sketch_Plate", 45, "+"), ("Hole_D@Sketch_Plate", 7, "-"), ("Plate_T", 6, "+")]))   # at least three; a name without @ is a shared value
print(patch_audit_table(patch_audit(d)))                    # no "yes" row that you made
```
`edit_test` changes them one at a time on a copy: no error, still defined, the shape moves ("+" / "-" = the volume change you expect; leave it out for a hole that only
moves), and it comes back.
On an old part, judge what you created or edited (`sketches=[...]`); don't redraw the rest unless that is the task.
