# Stage-2 check of the agent upgrade against a REAL SolidWorks session, read-only.
#
# Run it through the MCP tool, by path, with an assembly active (a part works too, with
# fewer checks):
#     sw_run_script(path=r"<repo>\sw2025\tests\stage2_readonly_check.py", wait_s=290)
# It changes nothing in the open documents: no save, no rebuild, no dimension change,
# no pose change. It only clears the selection (interference needs one). Interference runs
# last: closing the detection makes SolidWorks flag the assembly as modified (no geometry
# change), so open the assembly read-only, or do not save it afterwards.
# Optional edit checks run ONLY on scratch copies, when you set before the run:
#     state["stage2_scratch_part"] = r"<a .SLDPRT to copy>"     (set_dim, rename, reload)
#     state["stage2_scratch_dir"] = r"<scratch folder>"
# One PASS / FAIL line per check; the summary is also returned in `data`.
#
# Then, with separate tool calls (they test the server, not this script):
#   1. sw_run_script(code="active_doc().FeatureByName('x')")
#        -> ok false, error.kind "wrong_api_name", hint names feature(doc, name)
#   2. sw_run_script(code="cast(active_doc().Extension,'IModelDocExtension').GetWhatsWrongCount(1)")
#        -> error.kind "type_mismatch" (or com argument error) with error.signature filled
#   3. sw_run_script(code="import time; time.sleep(8); print('x')", wait_s=2) -> state "running";
#      sw_job_result(job_id, wait_s=20) -> state "done", stdout "x"
#   4. sw_ping -> next "ok", readonly false; sw_tree() -> data with summary keys;
#      sw_screenshot() -> a JPEG
#   5. With SWMCP_READONLY=1 in the server's env (restart the server): sw_run_script(code=
#      "print(save_verified(active_doc()))") -> error.kind "read_only_server", nothing saved.
import time as _t
import traceback as _tb

_R = []


def _check(name, fn):
    t0 = _t.perf_counter()
    try:
        ok, info = fn()
    except Exception:  # noqa: BLE001
        ok, info = False, _tb.format_exc()[-500:]
    _R.append({"check": name, "ok": bool(ok), "s": round(_t.perf_counter() - t0, 2), "info": str(info)[:300]})
    print(("PASS " if ok else "FAIL ") + name + f"  ({_R[-1]['s']} s)  " + str(info)[:240])


_d = active_doc()
assert _d is not None, "open a document first"
_kind = _d.GetType()
_dirty0 = bool(_d.GetSaveFlag())

# ---- auto-cast
_check("auto-cast: FirstFeature() is IFeature", lambda: (type(_d.FirstFeature()).__name__ == "IFeature",
                                                          type(_d.FirstFeature()).__name__))
_check("auto-cast: GetNextFeature() chain works uncast",
       lambda: (_d.FirstFeature().GetNextFeature().GetTypeName2() is not None, "ok"))
_check("auto-cast: GetDocuments() items typed",
       lambda: (all(type(x).__name__ == "IModelDoc2" for x in swApp.GetDocuments()), len(swApp.GetDocuments())))
_check("auto-cast: SelectionManager property typed",
       lambda: (type(_d.SelectionManager).__name__ == "ISelectionMgr", type(_d.SelectionManager).__name__))
_check("manual cast still works on typed objects",
       lambda: (cast(cast(_d.FirstFeature(), "IFeature"), "IFeature") is not None, "ok"))

# ---- dialogs
_check("dialogs() returns a list of (hwnd, class, title) with .modal",
       lambda: (isinstance(dialogs(), list) and all(hasattr(x, "modal") for x in dialogs()), dialogs()))

# ---- mass, bodies, features
_check("features(doc) non-empty", lambda: (len(features(_d)) > 0, len(features(_d))))
if _kind == 1:
    _m = mass(_d)
    _mp = cast(_d.Extension, "IModelDocExtension").CreateMassProperty2()
    _check("mass(part) equals CreateMassProperty2", lambda: (abs(_m["mass_g"] - _mp.Mass * 1e3) < 1e-6, _m))
    _check("bodies(part) equals GetBodies2", lambda: (
        len(bodies(_d)) == len(cast(_d, "IPartDoc").GetBodies2(0, False) or ()), len(bodies(_d))))

if _kind == 2:
    _all = components(_d)
    _parts = [c for c in _all if c.GetSuppression2() in (2, 3) and not c.GetChildren()
              and comp_doc(c) is not None]
    _check("components resolved parts found", lambda: (len(_parts) >= 2, len(_parts)))
    _a = _parts[0]
    _check("comp(Name2) returns the same component", lambda: (comp(_a.Name2).Name2 == _a.Name2, _a.Name2))
    _short = _a.Name2.split("/")[-1]
    def _seg():
        try:
            return comp(_short).Name2.endswith(_short), comp(_short).Name2
        except LookupError as e:
            return "ambiguous" in str(e), str(e)
    _check("comp(last segment) works or reports ambiguity", _seg)

    def _nf():
        try:
            comp(_short + "zz")
            return False, "no error"
        except LookupError as e:
            return "closest" in str(e), str(e)
    _check("comp(unknown) raises LookupError with closest names", _nf)
    _check("comps(pattern) finds it", lambda: (any(c.Name2 == _a.Name2 for c in comps(_d, _short.split("-")[0])),
                                                len(comps(_d, _short.split("-")[0]))))
    _ma = mass(_a)
    _check("mass(component): frame assembly, mass > 0", lambda: (_ma["frame"] == "assembly" and _ma["mass_g"] > 0, _ma))
    _check("bodies(component) equals GetBodies2", lambda: (len(bodies(_a)) == len(_a.GetBodies2(0) or ()),
                                                           len(bodies(_a))))

    def _frames():
        b2 = [b.GetBodyBox() for b in (_a.GetBodies2(0) or ())]
        r3 = _a.GetBodies3(0)
        b3 = [b.GetBodyBox() for b in ((r3[0] if isinstance(r3, tuple) else r3) or ())]
        return True, {"GetBodies2_box_mm": [round(v * 1e3, 3) for v in b2[0]] if b2 else None,
                      "GetBodies3_box_mm": [round(v * 1e3, 3) for v in b3[0]] if b3 else None,
                      "component_box_mm": [round(v * 1e3, 3) for v in _a.GetBox(False, False)]}
    _check("INFO body frames: GetBodies2 vs GetBodies3 vs component box", _frames)

    _ms = mates(_d)
    _check("mates(asm) walks folders, no cast failure", lambda: (
        isinstance(_ms, list), {"n": len(_ms), "inplace": sum(1 for m in _ms if m["type"] == "inplace"),
                                "in_folders": sum(1 for m in _ms if m.get("folder"))}))
    _near = sorted(_parts[1:], key=lambda c: sum((x - y) ** 2 for x, y in zip(c.GetBox(False, False), _a.GetBox(False, False))))[:3]

    def _clr():
        r = clearance(_d, _a, _near[0])
        raw = _d.ClosestDistance(_a, _near[0])
        raw = raw[0] if isinstance(raw, tuple) else raw
        return abs(r["distance_mm"] - raw * 1e3) < 1e-3, r  # helper rounds to 4 decimals
    _check("clearance(a, b) equals raw ClosestDistance", _clr)
    _check("clearances(a, nearest 3) sorted", lambda: (
        (lambda rows: [x["distance_mm"] for x in rows if x["distance_mm"] is not None] ==
         sorted(x["distance_mm"] for x in rows if x["distance_mm"] is not None))(clearances(_d, _a, _near)),
        clearances(_d, _a, _near)))
# ---- dimensions (read only)
def _first_dim():
    for f in features(_d, sub=True):
        dd = f.GetFirstDisplayDimension()
        if dd is not None:
            dm = cast(dd, "IDisplayDimension").GetDimension()
            return dm.FullName
    return None


_dn = _first_dim() if _kind == 1 else None
if _dn:
    _check("dim(doc, name) reads a value", lambda: ("value_mm" in dim(_d, _dn) or "value_deg" in dim(_d, _dn),
                                                   dim(_d, _dn)))

    def _dnf():
        try:
            dim(_d, "D999@NoSuchSketch")
            return False, "no error"
        except LookupError as e:
            return True, str(e)
    _check("dim(unknown) raises LookupError with closest names", _dnf)

# ---- tree summary
_check("tree() + summary", lambda: (bool(h.tree(_d)), list(h.tree(_d).keys())[:8]))

# ---- nothing changed
_check("active document still not dirtier than before", lambda: (bool(_d.GetSaveFlag()) == _dirty0,
                                                                 bool(_d.GetSaveFlag())))

# ---- interference LAST: SolidWorks marks the assembly modified when the detection closes
if _kind == 2:
    def _intf():
        r = interference(_d, _a, _near)
        sel = cast(_d.SelectionManager, "ISelectionMgr").GetSelectedObjectCount2(-1)
        return isinstance(r["hits"], list) and sel == 0 and r["marked_dirty"] == (not _dirty0 and bool(_d.GetSaveFlag())), r
    _check("interference(a, nearest 3): runs, Done called, selection cleared, marked_dirty reported", _intf)
    _check("interference coincident=True finds at least as much", lambda: (
        len(interference(_d, _a, _near, coincident=True)["hits"]) >= len(interference(_d, _a, _near)["hits"]), ""))

# ---- optional edit checks on a scratch copy only
_src = state.get("stage2_scratch_part")
if _src:
    _dst = state.get("stage2_scratch_dir")
    _p = copy_to_scratch([_src], _dst, prefix="s2_")[0]
    with opened(_p) as _c:
        _dn2 = None
        for f in features(_c, sub=True):
            dd = f.GetFirstDisplayDimension()
            if dd is not None:
                _dn2 = cast(dd, "IDisplayDimension").GetDimension().FullName
                break
        if _dn2:
            _v0 = dim(_c, _dn2)
            _key = "value_mm" if "value_mm" in _v0 else "value_deg"
            _kw = {_key: _v0[_key] * 1.0}
            _check("set_dim on the copy (same value) rebuilds clean", lambda: (set_dim(_c, _dn2, **_kw)["rebuild_ok"], _v0))
        _f = features(_c)[-1]
        _check("rename on the copy", lambda: (rename(_c, _f.Name, _f.Name + "_s2")["ok"], _f.Name))
    _check("scratch copy closed", lambda: (swApp.GetOpenDocumentByName(_p) is None, _p))

_n_ok = sum(1 for r in _R if r["ok"])
print(f"\n{_n_ok}/{len(_R)} passed")
result = {"passed": _n_ok, "total": len(_R), "failed": [r for r in _R if not r["ok"]]}
