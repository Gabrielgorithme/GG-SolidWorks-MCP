# What crashes SolidWorks, and what to do instead

## Known to crash or freeze it
Add a line for a new cause: the call, how often, the document, the module (Windows event 1000 for SLDWORKS). Correct a count when it happens again.

| Call | Seen | Do instead |
|---|---|---|
| STL export of a lofted part, very fine setting (0.004 mm, 5 deg) | 2 of 2 on one part, 2026-12-27, the second on the saved file (`sldstlu.dll+ea01f`) | `export_step` of the saved file, meshed outside SolidWorks (gmsh). Do not retry the STL |
| `ViewZoomToSelection` with an instance of an edited component mirror selected | once, 2026-12-27 | `ViewZoomtofit2`, crop the picture |
| `ModifyDefinition` of a component mirror whose seed list still names a component an earlier edit removed (a pattern made shorter) | once, 2026-12-27 | edit the mirror first, then the pattern: the same two edits then went through |
| Reading every mate (`mates()`, `IMate2`) of an assembly open in a window, after edits or a configuration change | 2 times, 2026-12-27; the same read without a window was fine 10 times, and 10 to 20 times faster | open hidden for reading, a window only for pictures. For names, suppression and errors walk the MateGroup features |
| Closing without saving after trial edits of component mirrors in a window | once, 2026-12-27, cause not proven | one trial per copy, nothing else open |
| PX2 in a window: handle configuration switched, two 3200 x 2000 `SaveBMP`, then the next call | once, 2026-12-27, cause not proven (3.1 GB private memory, 9200 handles) | one state per opening; take the pictures last, save nothing after |
| Closing a new part that was never saved | once, 2026-12-27 (`ucrtbase.dll`) | save it under its name first |
| A loop over every face of a big body (surface, area, box per face) | once, one plate, 2026-12-01 | read the faces next to known edges, or work on a STEP |
| Opening a big assembly in a visible window | 3 times, 22 to 24 December | leave the hidden opening on (the default) |
| Many failed fillet rebuilds in a row (`fillet_reapply` edge by edge) | once, 2026-12-22 | stop after two failures and correct the sketch |
| Variable fillet from a script (`FeatureFillet3`) with guessed control-point arrays, made and deleted six times in a row | once, 2026-12-27, on the sixth | corner radii only: SolidWorks ignored the control points anyway (0 made). For a radius in the middle of an edge, split the face there (`InsertSplitLineProject`) and give that corner its radius |
| SolidWorks warns "critically low on memory", then exits, even with nothing open | once, 2026-12-27 | the PC is out of memory, not the script: answer No, `close_own()`, save nothing, report it. On that PC Windows Explorer had piled up 23 GB of graphics memory (counter `GPU Process Memory`); restarting it cured it |
| `interference()` on the full assembly, several in a row | a few crashes near it, no proof: 470 of 471 calls went well | save first, `clearance(asm, a, b)` for a yes or no |
| Replacing a component in an assembly without a window | once, 2026-12-24 | `activate(asm)` first |
| Display-state colours (`AddDisplayStateSpecificRenderMaterial`) | once, 2026-12-23 | `comp.MaterialPropertyValues`, in materials-and-colours.md |
| Deleting model dimensions from an old drawing | once, 2026-12-04 | build a fresh sheet |
| A Parallel mate inside a flexible subassembly (endless solve) | once, 2026-12-03 | mate to the part's own pivot; stop a solve over 60 s |
| Closing a big assembly (PX2) after switching a subassembly's configuration in memory, rebuilding and reading its triangles: `CloseDoc` never came back, no dialog, a third of a core busy (hang, killed after 15 min) | once, 2026-12-28 | read triangles from the subassembly opened on its own in that configuration; do this last, after every save |
| `IBody2.GetTessellation` on a part of PX2, or face triangles read right after a rebuild in memory (crash in `slduiu.dll`, then an internal fault with a call that never returns) | twice, 2026-12-28 | read triangles from files opened without a rebuild, `Face2.GetTessTriangles` part by part, or from a STEP; places alone (transforms) read fine |
| Saving a new part under the file name of one a script had just closed, then drawing in it (`sketch_from_intent`, internal fault, `sldappu.dll+3d70f0`); Windows still held the old file | once, 2026-12-30, cause not proven | a new file name for each trial; if the old file cannot be deleted, SolidWorks still holds it |
| `ShowNamedView2` or zoom with `fast=False` (hang) | once | `sw_screenshot` |

## After a crash
1. Never send the same script again, and never start a second SolidWorks while `SLDWORKS.exe` still exists.
2. From the cloud: tell Gabriel. A PX2 worker: the run's watchdog restarts SolidWorks, usually within a minute; check with `sw_ping`.
3. Read back from disk what the last script changed. Whatever was not saved is lost: apply it again, save, and only then go on.
4. Do the step another way, and add the line above.

`error.kind = "restart_needed"` ("The server threw an exception"): SolidWorks survived a fault inside. Five of six such processes died later. Nothing is saved or run any more: send `close_own()` (or `close_own(discard=True)`) as the whole script, stop and report.

## What is not the cause (study of 14 crashes, 21 to 24 December 2026)
There was no single cause. Closing one document and opening another is fine (66 of 69 times), and so is a SolidWorks open for many hours. Don't add waits or restarts for them.
