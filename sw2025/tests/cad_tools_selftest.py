# Self-test of cad_tools.py on COPIES. Run inside sw_run_script, by path:
#   sw_run_script(path=r"<repo>\sw2025\tests\cad_tools_selftest.py", wait_s=290)
# Sources: read-only copies of real parts (never the live files) in the folder given by
# state["selftest_src"] or the server's SWMCP_SELFTEST_SRC; each run copies them to a
# fresh folder under state["selftest_dst"] / SWMCP_SELFTEST_DST (default: the source's
# parent \selftest), opens one or two at a time and closes them. Prints one PASS/FAIL
# line per check and a summary; results also in DST\selftest_result.json.
# The expected numbers are those of the original project's parts as of 2026-12-03.
import json as _j
import os as _o
import time as _t
import traceback as _tb

SRC = state.get("selftest_src") or _o.environ.get("SWMCP_SELFTEST_SRC")
if not SRC:
    raise RuntimeError("set state['selftest_src'] (folder of scr_*.SLDPRT source copies) first")
DST = _o.path.join(state.get("selftest_dst") or _o.environ.get("SWMCP_SELFTEST_DST")
                   or _o.path.join(_o.path.dirname(SRC), "selftest"), "run_" + _t.strftime("%Y%m%d_%H%M%S"))
_o.makedirs(DST, exist_ok=True)
R = []


def check(name, fn):
    t0 = _t.perf_counter()
    try:
        ok, info = fn()
    except Exception:
        ok, info = False, _tb.format_exc()[-600:]
    dl = dialogs()  # a modal window that appeared during the step is a failure of the step
    if dl:
        info = f"DIALOG OPEN AFTER STEP: {dl} | {info}"
    R.append({"check": name, "ok": bool(ok) and not dl, "s": round(_t.perf_counter() - t0, 2),
              "info": str(info)[:400]})
    print(("PASS " if R[-1]["ok"] else "FAIL ") + name + f"  ({R[-1]['s']} s)  " + str(info)[:300])


P = {n: copy_to_scratch([_o.path.join(SRC, "scr_%s.SLDPRT" % n)], DST, prefix="t_")[0]
     for n in ("PlateSliderV3", "Tensioner", "LeftCam_now", "LimbClamp_now")}

# ---- session safety
check("no dialog open at start", lambda: (dialogs() == [], dialogs()))


def _quiet():
    k = (C.swShowErrorsEveryRebuild, C.swInputDimValOnCreate)
    before = [swApp.GetUserPreferenceToggle(x) for x in k]
    with quiet():
        inside = [swApp.GetUserPreferenceToggle(x) for x in k]
    after = [swApp.GetUserPreferenceToggle(x) for x in k]
    return inside == [False, False] and after == before, (before, inside, after)


check("quiet() turns off What's Wrong + Modify dialogs and restores", _quiet)


def _dimoff():
    b = swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate)
    with dim_input_off():
        i = swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate)
    return (not i) and swApp.GetUserPreferenceToggle(C.swInputDimValOnCreate) == b, (b, i)


check("dim_input_off restores the preference", _dimoff)

# ---- plate: open/close, check, selection, flat mill, save, STEP
n_win0 = len(open_windows())
with opened(P["PlateSliderV3"]) as d:
    check("opened() opens the copy", lambda: (d.GetPathName().lower() == P["PlateSliderV3"].lower(), d.GetTitle()))
    check("activate() by path returns IModelDoc2", lambda: (activate(P["PlateSliderV3"]).GetTitle() == d.GetTitle(), ""))
    pc = part_check(d)
    check("part_check: clean, 7075/6061 mass > 0, sketches audited",
          lambda: (pc["clean"] and pc["mass_g"] > 0 and isinstance(pc["underdefined_sketches"], list),
                   {k: pc[k] for k in ("volume_mm3", "mass_g", "material", "underdefined_sketches")}))
    check("feature() + ftype() find Boss-Extrude1", lambda: (ftype(feature(d, "Boss-Extrude1")) == "Extrusion", ""))
    check("find_faces: top plane +z", lambda: (len(find_faces(d, type="plane", normal=(0, 0, 1))) >= 1, ""))
    check("find_edges: lines along z", lambda: (len(find_edges(d, kind="line", along="z")) >= 1, ""))
    fm = flat_mill_check(d)
    check("flat_mill_check PlateSliderV3: tool z, 1 sharp corner FAIL, 2 R1.0 WARN",
          lambda: (fm["tool_axis"] == (0.0, 0.0, 1.0) and fm["counts"] == {"WARN": 2, "FAIL": 1}, fm["counts"]))
    sv = save_verified(d)
    check("save_verified writes the scratch copy", lambda: (sv["ok"] and sv["mtime_changed"] and not sv["dirty"], sv))
    st = export_step(d, _o.path.join(DST, "t_PlateSliderV3.step"))
    check("export_step writes a STEP", lambda: (st["ok"] and st["kb"] > 1, st))
check("opened() closed the copy", lambda: (swApp.GetOpenDocumentByName(P["PlateSliderV3"]) is None
                                            and len(open_windows()) == n_win0, open_windows()))

# ---- Tensioner: fillets and chamfers survive an edit
with opened(P["Tensioner"]) as d:
    inv0 = inventory(d)
    rec = fillet_record(d)
    check("fillet_record: 12 fillets/chamfers", lambda: (len(rec) == 12, [r["feature"] for r in rec]))

    def _drop(name, keep):
        import cad_tools as _ct
        f = feature(d, name)
        _x, data = _ct._fc_data(f)
        data.AccessSelections(d, None)
        es = list(data.Edges)
        data.Edges = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, es[:keep])
        with quiet(check_dialogs=False):
            return f.ModifyDefinition(data, d, None)

    _drop("Chamfer1", 1)
    _drop("Fillet11", 1)
    rebuild(d)
    df = inventory_diff(inv0, inventory(d))
    check("inventory_diff flags the dropped edges",
          lambda: ((not df["clean"]) and any("Chamfer1: edges 4 -> 1" in x for x in df["items"]), df["items"][:3]))
    rep = fillet_reapply(d, rec)
    df2 = inventory_diff(inv0, inventory(d))
    bad = [r for r in rep if r["status"] not in ("unchanged", "repaired")]
    # every feature not fully repaired is reported with its refused edges, and the diff
    # shows nothing else
    check("fillet_reapply: dropped edges back by role; anything not placed is reported",
          lambda: (any(r["feature"] == "Fillet11" and r["status"] == "repaired" for r in rep)
                   and all(r.get("refused_edges") for r in bad)
                   and all(any(b["feature"] in x for b in bad) for x in df2["items"]
                           if "edges" in x or "error" in x),
                   ([(r["feature"], r["status"], r.get("refused_edges")) for r in rep
                     if r["status"] != "unchanged"], df2["items"][:4])))
    # profile edit: redraw the wing boss's long side (new sketch entity, new face IDs)
    v0 = inv0["volume_mm3"]
    ext = cast(d.Extension, "IModelDocExtension")
    ext.SelectByID2("Sketch6", "SKETCH", 0, 0, 0, False, 0, None, 0)
    d.EditSketch()
    sk = cast(d.GetActiveSketch2(), "ISketch")
    seg = [cast(s, "ISketchSegment") for s in sk.GetSketchSegments() if cast(s, "ISketchSegment").GetName() == "Line4"][0]
    ln = cast(seg, "ISketchLine")
    a = cast(ln.GetStartPoint2(), "ISketchPoint")
    b = cast(ln.GetEndPoint2(), "ISketchPoint")
    a, b = (a.X, a.Y), (b.X, b.Y)
    d.ClearSelection2(True)
    seg.Select4(False, None)
    d.EditDelete()
    cast(d.SketchManager, "ISketchManager").CreateLine(a[0], a[1], 0, b[0], b[1], 0)
    d.ClearSelection2(True)
    with quiet(check_dialogs=False):
        cast(d.SketchManager, "ISketchManager").InsertSketch(True)
    ww = rebuild(d)
    check("sketch redraw breaks Fillet11 (the defect to catch)",
          lambda: (any(w["fonction"] == "Fillet11" for w in ww), [w["fonction"] for w in ww]))
    rep = fillet_reapply(d, rec)
    inv3 = inventory(d)
    df3 = inventory_diff(inv0, inv3)
    ww3 = whats_wrong(d)
    check("fillet_reapply after the redraw: Fillet11 repaired, no fillet left in error",
          lambda: (any(r["feature"] == "Fillet11" and r["status"] == "repaired" for r in rep)
                   and not any(w["fonction"].startswith(("Fillet", "Chamfer")) for w in ww3),
                   (inv3["volume_mm3"], v0, [w["fonction"] for w in ww3],
                    [(r["feature"], r["status"]) for r in rep if r["status"] != "unchanged"])))
    check("no What's Wrong window left after the broken rebuilds", lambda: (dialogs() == [], dialogs()))

# ---- the two defects Gabriel found
with opened(P["LeftCam_now"]) as d:
    iv = inventory(d)
    check("LeftCam: inventory shows Fillet4 suppressed (the lost groove fillets)",
          lambda: (iv["features"]["Fillet4"]["suppressed"], iv["features"]["Fillet4"]))
    f = feature(d, "Fillet4")
    with quiet(check_dialogs=False):
        f.SetSuppression2(C.swUnSuppressFeature, C.swAllConfiguration, None)
    rebuild(d)
    iv2 = inventory(d)
    check("LeftCam: unsuppressing Fillet4 brings back the concave R1.49 faces",
          lambda: (iv2["bodies"][0]["concave_radii_mm"].get("1.490", 0) >= 30,
                   iv2["bodies"][0]["concave_radii_mm"].get("1.490")))
with opened(P["LimbClamp_now"]) as d:
    fa = flat_mill_check(d, "all")
    check("LimbClamp: a FAIL on every set-up axis (U-bottom / half-bore not cuttable flat)",
          lambda: (all(v > 0 for v in fa["fails_per_axis"].values()), fa["fails_per_axis"]))

# ---- files
z = _o.path.join(DST, "backup_test.zip")
bz = backup_zip(DST, z)
check("backup_zip zips the CAD files, skips lock files", lambda: (bz["files"] >= 4, bz))


def _nooverwrite():
    try:
        backup_zip(DST, z)
        return False, "overwrote"
    except FileExistsError:
        return True, "refused"


check("backup_zip refuses to overwrite", _nooverwrite)
import cad_tools as _ct
check("timing log written", lambda: (_o.path.exists(_ct.LOG_PATH), _ct.LOG_PATH))
check("no dialog open at the end", lambda: (dialogs() == [], dialogs()))

npass = sum(r["ok"] for r in R)
print(f"\nSELFTEST {npass}/{len(R)} passed, {sum(r['s'] for r in R):.0f} s in checks; folder {DST}")
with open(_o.path.join(DST, "selftest_result.json"), "w", encoding="utf8", newline="\n") as _fh:
    _j.dump(R, _fh, indent=1)
