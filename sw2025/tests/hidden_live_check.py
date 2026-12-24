"""Live check of sw_hidden: every documented helper on files opened WITHOUT a window, against the same with one.

    .venv\\Scripts\\python tests\\hidden_live_check.py <folder> <a part under it> <an assembly under it> [out.json [words]]

Give COPIES: <folder> is a scratch folder that holds the part, the assembly and all it uses. The part is copied
again for each pass; the assembly is only read, except in memory (closed without saving). Runs THIS checkout's
server code directly, so the installed MCP server is not changed. Refuses to start when a document is open.

SolidWorks gives faces, and clearances of the same size, in an order that changes from run to run, with windows too:
those two lists are sorted. words: only the steps whose name holds one of them (comma between), and the opens.

A third pass, "fresh", runs each step (not those that build on the one before) right after a hidden open: in the pass
"hidden" an earlier step can have given the document a window. HIDDEN_CHECK_PASSES=fresh runs only that one.

Each step is one script, as an agent would send it, first with windows, then without; "same" compares the values.
Exit code 0 = every step ran without a window and gave the same answer; 3 = SolidWorks died (progress.txt in the
hidden_* folder names the step).
"""
import io
import json
import os
import shutil
import sys
import tempfile
import time

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, HERE)

# (name, code). T = {"part", "asm", "tmp", "a", "b"}; `result` is compared between the passes.
PART = [
    ("open_doc, active_doc", "d = open_doc(T['part'])\nassert active_doc().GetPathName() == d.GetPathName()\n"
                             "result = {'window': bool(d.Visible)}"),
    ("next script: active_doc", "d = active_doc()\nresult = [d.GetPathName(), as_specific(d) is not None, len(docs())]"),
    ("features, feature, ftype", "r = [(f.Name, ftype(f)) for f in features()]\nassert feature(active_doc(), r[-1][0]) is not None\nresult = r"),
    ("tree", "t = tree()\nresult = [len(t['fonctions']), t.get('erreurs')]"),
    ("mass, bodies, body_list", "result = [mass(), len(bodies(active_doc())), len(body_list(active_doc()))]"),
    ("find_edges, find_faces, edge_info, face_info",
     "es, fs = find_edges(active_doc()), find_faces(active_doc())\nresult = [len(es), len(fs)]"),
    ("part_check", "result = part_check()"),
    ("inventory, inventory_diff", "a = inventory()\nresult = [len(a), inventory_diff(a, inventory())]"),
    ("flat_mill_check", "r = flat_mill_check()\nresult = [len(r['items']), sorted(str(x) for x in r['items'])]"),
    ("whats_wrong, external_refs", "result = [whats_wrong(), str(external_refs())[:500]]"),
    ("sketch_audit, sketch_describe, sketch_snapshot, sketch_compare",
     "s = sketch_snapshot()\nresult = [str(sketch_audit()), str(sketch_describe()), sketch_compare(s, sketch_snapshot())['ok']]"),
    ("sketch_quality, patch_audit", "q, p = sketch_quality(), patch_audit()\nresult = [sketch_quality_table(q), patch_audit_table(p)]"),
    ("dim, set_dim, back",
     "d = active_doc()\nn = next(x for f in features(d, sub=True) if ftype(f) == 'ProfileFeature' for x in [f'D1@{f.Name}'] if d.Parameter(x) is not None)\n"
     "v = dim(d, n)\nk = 'value_mm' if v.get('value_mm') is not None else 'value_deg'\nw = set_dim(d, n, **{k: v[k] * 1.001})\n"
     "z = set_dim(d, n, **{k: v[k]})\nresult = [n, v[k], z['new'], mass(d)['volume_mm3']]"),
    ("selection: SelectByID2, Select2, clear",
     "d = active_doc()\next = cast(d.Extension, 'IModelDocExtension')\nn = features(d)[-1].Name\nm = cast(d.SelectionManager, 'ISelectionMgr')\n"
     "a = features(d)[-1].Select2(False, 0)\nc1 = m.GetSelectedObjectCount2(-1)\nd.ClearSelection2(True)\n"
     "b = ext.SelectByID2('Point1@Origin', 'EXTSKETCHPOINT', 0, 0, 0, False, 0, None, 0)\nc2 = m.GetSelectedObjectCount2(-1)\n"
     "d.ClearSelection2(True)\nresult = [a, c1, b, c2, m.GetSelectedObjectCount2(-1)]"),
    ("rename", "n = features()[-1].Name\na = rename(active_doc(), n, 'hidden_probe')\nb = rename(active_doc(), 'hidden_probe', n)\nresult = [a['ok'], b['ok']]"),
    ("rebuild, configurations",
     "d = active_doc()\nrebuild(d)\nc = list(d.GetConfigurationNames())\nresult = [c, [bool(d.ShowConfiguration2(x)) for x in c], d.GetSaveFlag()]"),
    ("SaveBMP in a script", "p = T['tmp'] + '/in.bmp'\nactive_doc().SaveBMP(p, 600, 400)\nfrom PIL import Image\n"
                            "e = Image.open(p).convert('L').getextrema()\nresult = {'picture': e[1] - e[0] > 10}"),
    ("save_verified, export_step", "d = active_doc()\nr = save_verified(d)\nx = export_step(d, T['tmp'] + '/out.step')\n"
                                   "result = [bool(r), os.path.getsize(T['tmp'] + '/out.step') > 1000, d.GetSaveFlag()]"),
    ("reload", "d = reload()\nresult = [d.GetPathName(), active_doc().GetPathName(), len(docs())]"),
    ("opened, nested", "shutil = __import__('shutil')\nshutil.copyfile(T['part'], T['b'])\nmain = active_doc().GetPathName()\n"
                       "with opened(T['b']) as b:\n    x = active_doc().GetPathName() == b.GetPathName()\nresult = [x, active_doc().GetPathName() == main, len(docs())]"),
    ("activate gives a window", "d = activate(active_doc())\nresult = [bool(d.Visible), active_doc().GetPathName()]"),
    ("close_doc", "result = [close_doc(active_doc()), len(docs())]"),
]
NEW = [
    ("new part: sketch_from_intent, extrude_named, fillet_named, globals_set",
     "t = swApp.GetUserPreferenceStringValue(C.swDefaultTemplatePart)\nd = cast(swApp.NewDocument(t, 0, 0, 0), 'IModelDoc2')\n"
     "globals_set(d, {'Plate_T': 5})\nplanes = [f.Name for f in features(d) if ftype(f) == 'RefPlane']\n"
     "s = sketch_from_intent(d, 'Sketch_Plate', planes[0], points={'A': (-20, -10, 0), 'B': (20, -10, 0), 'C': (20, 10, 0), 'D': (-20, 10, 0), 'H': (12, 0, 0)},\n"
     " entities={'Front': ('line', 'A', 'B'), 'Right': ('line', 'B', 'C'), 'Back': ('line', 'C', 'D'), 'Left': ('line', 'D', 'A'), 'Diag': ('c-line', 'A', 'C'), 'Hole': ('circle', 'H', 6)},\n"
     " relations=[('along_x', 'Front'), ('along_x', 'Back'), ('along_y', 'Left'), ('along_y', 'Right'), ('midpoint', 'O', 'Diag'), ('same_y', 'O', 'H')],\n"
     " dims={'Plate_L': ('len', 'Front', 40), 'Plate_W': ('len', 'Right', 20), 'Hole_D': ('dia', 'Hole', 6), 'Hole_X': ('x', 'O', 'H', 12)})\n"
     "e = extrude_named(d, s, 'Boss_Plate', '=Plate_T', 'Plate_T', toward='+z')\n"
     "f = fillet_named(d, 'Fillet_Corners', 3, near=[(20, 10, 2.5), (-20, 10, 2.5)], radius_name='Corner_R')\n"
     "err = d.SaveAs3(T['a'], 0, 0)\nresult = [s.get('status') if isinstance(s, dict) else None, mass(d)['volume_mm3'], whats_wrong(d), err]"),
    ("close_own", "result = [len(close_own(discard=True)['not_ours']), len(docs())]"),
    ("edit_test, set_dim on a file opened again",
     "d = open_doc(T['a'])\nr = edit_test(d, [('Plate_L@Sketch_Plate', 44, '+'), ('Hole_D@Sketch_Plate', 7, '-')])\n"
     "set_dim(d, 'Hole_D@Sketch_Plate', value_mm=8)\n"
     "result = [r['ok'], mass(d)['volume_mm3'], active_doc().GetPathName()]"),
    ("sketch on a file opened again: sketch_from_intent, extrude_named cut",
     "d = active_doc()\nplanes = [f.Name for f in features(d) if ftype(f) == 'RefPlane']\n"
     "s = sketch_from_intent(d, 'Sketch_Slot', planes[0], points={'P': (-10, 0, 0)}, entities={'Pin': ('circle', 'P', 4)}, relations=[('same_y', 'O', 'P')],\n"
     " dims={'Pin_D': ('dia', 'Pin', 4), 'Pin_X': ('x', 'O', 'P', 10)})\n"
     "extrude_named(d, s, 'Cut_Pin', cut=True, through=True)\nresult = [mass(d)['volume_mm3'], whats_wrong(d)]"),
    ("fillet_record, fillet_reapply", "d = active_doc()\nr = fillet_record(d)\nx = fillet_reapply(d, r)\nresult = [str(x)[:600], mass(d)['volume_mm3'], whats_wrong(d)]"),
    ("sketch_edit: a second hole in the plate's sketch",
     "d = active_doc()\nr = sketch_edit(d, 'Sketch_Plate', points={'Q': (0, 6)}, entities={'Extra': ('circle', 'Q', 3)}, relations=[('same_x', 'O', 'Q')],\n"
     " dims={'Extra_D': ('dia', 'Extra', 3), 'Extra_Y': ('y', 'O', 'Q', 6)})\nrebuild(d)\nresult = [r['status'], mass(d)['volume_mm3'], whats_wrong(d)]"),
    ("sketch (raw API): opened in one script",
     "d = active_doc()\nd.ClearSelection2(True)\nn = next(f for f in features(d) if ftype(f) == 'RefPlane')\nok = n.Select2(False, 0)\nsm = cast(d.SketchManager, 'ISketchManager')\n"
     "sm.InsertSketch(True)\nresult = [ok, sm.ActiveSketch is not None]"),
    ("sketch (raw API): drawn and closed in the next",
     "d = active_doc()\nsm = cast(d.SketchManager, 'ISketchManager')\na = sm.ActiveSketch is not None\nc = sm.CreateCircleByRadius(0.015, 0.006, 0, 0.001)\nsm.InsertSketch(True)\n"
     "n = features(d)[-1]\nresult = [a, c is not None, sm.ActiveSketch is None, ftype(n)]"),
    ("mirror feature (raw API)",
     "d = active_doc()\ncast(d.Extension, 'IModelDocExtension')\nplanes = [f for f in features(d) if ftype(f) == 'RefPlane']\nd.ClearSelection2(True)\n"
     "planes[2].Select2(False, 2)\nfeature(d, 'Cut_Pin').Select2(True, 1)\n"
     "m = cast(d.FeatureManager, 'IFeatureManager').InsertMirrorFeature2(False, False, False, False, 0)\n"
     "result = [m is not None, mass(d)['volume_mm3'], whats_wrong(d)]"),
    ("sketch_define", "result = str(sketch_define(active_doc()))[:0] + str([s['definition'] if 'definition' in s else None for s in (sketch_audit() if isinstance(sketch_audit(), list) else [])])"),
    ("new assembly: two parts, a mate",
     "save_verified(active_doc())\nt = swApp.GetUserPreferenceStringValue(C.swDefaultTemplateAssembly)\nd = cast(swApp.NewDocument(t, 0, 0, 0), 'IModelDoc2')\n"
     "A = cast(d, 'IAssemblyDoc')\nfor i in range(2):\n    assert A.AddComponent5(T['a'], 0, '', False, '', 0.1 * i, 0, 0) is not None\n"
     "err = d.SaveAs3(T['asm2'], 0, 0)\nresult = [err, len(components(d))]"),
    ("close_own again", "result = [len(close_own(discard=True)['not_ours']), len(docs())]"),
    ("mate and move in an assembly opened again (raw API)",
     "d = open_doc(T['asm2'])\nA = cast(d, 'IAssemblyDoc')\ncs = components(d)\nn = next(ft.Name for ft in features(comp_doc(cs[0])) if ftype(ft) == 'RefPlane')\nd.ClearSelection2(True)\n"
     "ok = [cast(c.FeatureByName(n), 'IFeature').Select2(i > 0, 1) for i, c in enumerate(cs)]\n"
     "m, st = A.AddMate5(0, 2, False, 0, 0, 0, 0, 0, 0, 0, 0, False, False, 0, 0)\nd.EditRebuild3()\nresult = [ok, m is not None, st, len(mates(d)), active_doc().GetPathName()]"),
    ("replace a component, save", "import shutil\nshutil.copyfile(T['a'], T['b'])\nd = active_doc()\nA = cast(d, 'IAssemblyDoc')\nd.ClearSelection2(True)\ncomponents(d)[1].Select4(False, None, False)\n"
     "r = A.ReplaceComponents2(T['b'], '', False, 0, True)\nsave_verified(d)\nresult = [r, sorted(os.path.basename(c.GetPathName()) for c in components(d))]"),
    ("close_own last", "result = [len(close_own(discard=True)['not_ours']), len(docs())]"),
]
ASM = [
    ("open_doc of the assembly", "d = open_doc(T['asm'], readonly=True)\nresult = [d.GetPathName(), len(docs()), active_doc().GetPathName()]"),
    ("components, comps, comp, find_components",
     "cs = components()\nresult = [len(cs), len(comps()), comp(cs[3].Name2).Name2, len(find_components(cs[3].Name2)), comp_doc(cs[3]) is not None]"),
    ("mates, whats_wrong, tree", "t = tree()\nresult = [[(m['name'], str(m['type'])) for m in mates()], whats_wrong(), t['nb_composants']]"),
    ("constraint status", "result = [c.GetConstrainedStatus() for c in components(top_only=True)]"),
    ("asm_check, every configuration", "result = asm_check()"),
    ("snapshot_all, nothing_moved, snapshot_positions, compare_positions",
     "a, p = snapshot_all(), snapshot_positions()\nactive_doc().EditRebuild3()\nresult = [str(nothing_moved(a, snapshot_all()))[:300], len(compare_positions(p, snapshot_positions()))]"),
    ("cylinders, coaxial, world_point", "cs = [c for c in components() if comp_doc(c) is not None and comp_doc(c).GetType() == 1][:6]\nresult = [len(cylinders(c)) for c in cs] + [world_point(cs[0], [0, 0, 0])]"),
    ("mass of a component, of the assembly", "cs = [c for c in components() if comp_doc(c) is not None and comp_doc(c).GetType() == 1]\nresult = [mass(cs[0]), mass(), len(bodies(cs[0]))]"),
    ("clearance, clearances", "cs = [c for c in components() if comp_doc(c) is not None and comp_doc(c).GetType() == 1]\n"
                              "result = [clearance(None, cs[0], cs[1])['distance_mm'], sorted(clearances(None, cs[0], limit=6), key=str)]"),
    ("sweep", "cs = [c for c in components(top_only=True) if comp_doc(c) is not None and comp_doc(c).GetType() == 1]\n"
              "r = sweep(None, ('transform', cs[0], (0, 0, 0), (0, 0, 1)), [0, 1], [('point', cs[0].Name2, (10, 0, 0))])\nresult = r.get('rows') or str(r)[:500]"),
    ("interference", "cs = [c for c in components() if comp_doc(c) is not None and comp_doc(c).GetType() == 1]\nr = interference(None, cs[0])\nresult = [len(r['checked']), r['hits']]"),
    ("selection of components", "d = active_doc()\nm = cast(d.SelectionManager, 'ISelectionMgr')\nr = [c.Select4(i > 0, None, False) for i, c in enumerate(components(top_only=True)[:3])]\nn = m.GetSelectedObjectCount2(-1)\nd.ClearSelection2(True)\nresult = [r, n]"),
    ("SaveBMP of the assembly", "p = T['tmp'] + '/asm.bmp'\nactive_doc().SaveBMP(p, 600, 400)\nfrom PIL import Image\ne = Image.open(p).convert('L').getextrema()\nresult = {'picture': e[1] - e[0] > 10}"),
    ("close_own of the assembly", "r = close_own(discard=True)\nresult = [len(r['not_ours']), len(docs())]"),
]


def main(argv):
    if len(argv) < 3 or not all(os.path.exists(a) for a in argv[:3]):
        print(__doc__)
        return 2
    folder, part, asm = (os.path.abspath(a) for a in argv[:3])
    tmp = tempfile.mkdtemp(prefix="hidden_", dir=folder)
    os.environ["SW_TOOLBOX_LOG"] = os.path.join(tmp, "toolbox.jsonl")
    os.environ["SWMCP_DATA_DIR"] = os.path.join(tmp, "data")
    os.environ["SWMCP_SCRATCH_DIR"] = tmp
    import pythoncom
    import win32api
    import win32process
    import server
    import sw_hidden

    pythoncom.CoInitialize()
    sw = server._get_sw()
    if sw.GetDocuments():
        print("NOT RUN: a document is open")
        return 2

    def memory_mb():
        try:
            h = win32api.OpenProcess(0x1000, False, sw.GetProcessID())
            return round(win32process.GetProcessMemoryInfo(h)["PagefileUsage"] / 2**20)
        except Exception:  # noqa: BLE001 - SolidWorks gone
            return None

    def one(code):
        t = time.perf_counter()
        r = server._run_script(code, True, True, "<hidden_live_check>", io.StringIO())
        try:
            shown = [d.GetTitle() for d in sw_hidden._docs(sw, server._cast) if d.Visible]
        except Exception:  # noqa: BLE001 - SolidWorks gone
            shown = None
        e = r.get("error")
        return {"ok": r["ok"], "s": round(time.perf_counter() - t, 1), "data": r.get("data"), "windows_after": shown,
                "notes": r.get("notes"), "out": r["stdout"][-300:],
                "error": e and f"{e['kind']}: {e['message']} | {e.get('traceback', '')[-400:]}"}

    res, bad, words = {}, [], argv[4].split(",") if len(argv) > 4 else []
    progress = os.path.join(tmp, "progress.txt")
    passes = os.environ.get("HIDDEN_CHECK_PASSES", "window,hidden,fresh").split(",")
    for mode in passes:
        os.environ["SWMCP_HIDDEN_OPEN"] = "0" if mode == "window" else "1"
        d = os.path.join(tmp, mode)
        os.makedirs(d)
        T = {"tmp": d, "asm": asm, "part": os.path.join(d, "probe.SLDPRT"), "a": os.path.join(d, "probe_a.SLDPRT"),
             "b": os.path.join(d, "probe_b.SLDPRT"), "asm2": os.path.join(d, "probe_asm.SLDASM")}
        shutil.copyfile(part, T["part"])
        os.chmod(T["part"], 0o666)
        for name, code in [s for s in PART + ASM + NEW if not words or s[0].startswith(("open_doc", "close_own of"))
                           or any(w in s[0] for w in words)]:                      # NEW last: it adds a mate, the riskiest call here
            if mode == "window" and name.startswith("close_own"):       # no ledger with windows: close all of it
                code = "while docs():\n    swApp.CloseDoc(min(docs(), key=lambda q: -q.GetType()).GetTitle())\nresult = [0, 0]"
            if mode == "fresh":
                if (name, code) in NEW or name.startswith(("open_doc", "close")):
                    continue
                o = "T['asm'], readonly=True" if (name, code) in ASM else "T['part']"
                r = one(f"T = {T!r}\nclose_own(discard=True)\nopen_doc({o})")
                if not r["ok"]:
                    print("open before", name, r["error"])
            code = code.replace("components(", "by_name(").replace("comps(", "by_name(").replace("find_by_name(", "find_components(")
            code = "by_name = lambda *a, **k: sorted(components(*a, **k), key=lambda c: c.Name2)\n" + code
            with open(progress, "a", encoding="utf-8", newline="\n") as fh:      # a crash leaves its step here
                fh.write(f"{time.strftime('%H:%M:%S')} {memory_mb()} MB {mode}: {name}\n")
            r = one(f"T = {T!r}\n" + code)
            if (r["error"] or "").startswith("sw_gone"):
                print(f"SOLIDWORKS IS GONE in the pass '{mode}', step '{name}': {r['error']}")
                return 3
            res.setdefault(name, {})[mode] = r
            try:
                pic = server._screenshot(400, 250)[0] if name in ("features, feature, ftype", "components, comps, comp, find_components") else None
                if pic is not None:
                    r["screenshot_bytes"] = len(pic)
            except Exception as e:  # noqa: BLE001
                r.update(ok=False, error=f"screenshot: {e}")
        for x in sw_hidden._docs(sw, server._cast):              # the pass with windows has no ledger: all are ours
            sw.CloseDoc(x.GetTitle())

    def plain(x, mode):
        return json.dumps(x, default=str, sort_keys=True).replace("\\\\", "/").replace(f"/{mode}/", "/M/").lower()
    for name, r in res.items():
        w = r.get("window")
        for mode in [m for m in r if m != "window"]:
            h = r[mode]                                                        # compared as numbers: -0.0 is 0.0
            same = w is None or json.loads(plain(w["data"], "window")) == json.loads(plain(h["data"], mode))
            verdict = "PASS" if h["ok"] and (same or name.startswith("open_doc, ")) and not h["windows_after"] else \
                      "BOTH FAIL" if not h["ok"] and w and not w["ok"] else "FAIL"
            h["verdict"] = verdict
            if verdict != "PASS":
                bad.append(f"{mode}: {name}")
            print(f"{verdict:9} {mode:6} {name}  {w and w['s']} -> {h['s']} s" + ("" if verdict == "PASS" else
                  f"\n    window: {w and (w['error'] or str(w['data'])[:300])}\n    {mode}: {h['error'] or str(h['data'])[:300]} windows_after {h['windows_after']}"))
    if len(argv) > 3:
        with open(argv[3], "w", encoding="utf-8", newline="\n") as fh:
            json.dump(res, fh, indent=1, default=str)
    print(json.dumps({"steps": len(res), "not_passed": bad}))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
