"""Live check of sw_nodraw, under a minute, on scratch copies of one small part.

    .venv\\Scripts\\python tests\\nodraw_live_check.py <a small .SLDPRT>

Runs THIS checkout's server code directly against the open SolidWorks: the MCP server that
is installed does not have to be changed or restarted. Run it only when no other session uses
SolidWorks and nothing is unsaved (it refuses otherwise; --force skips the job check only).
The part given is copied twice to a temporary folder; only the copies are opened, and they are
closed without saving and deleted. No setting is changed for good.

Output: PASS / FAIL lines, then a JSON line. What matters:
  flags ...       drawing is off for documents opened, activated and uncovered by a close inside
                  a script, and back on after it, also after an exception
  tree ...        a feature renamed while the tree was off shows its new name afterwards
  picture ...     sw_screenshot, and SaveBMP inside a script, give a real picture
  repaints ...    views repainted during the same script, without and with sw_nodraw (counted
                  through the view's own events). INCONCLUSIVE when the first count is 0.
Exit code 0 = no FAIL.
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

SETUP = """
def flags(d):
    fm = d.FeatureManager
    v = cast(d.ActiveView, "IModelView")
    return [bool(v.EnableGraphicsUpdate), bool(fm.EnableFeatureTree), bool(fm.EnableFeatureTreeWindow)]
"""

# the same work with and without sw_nodraw
WORK = SETUP + """
A, B, BMP = state["nd"]["a"], state["nd"]["b"], state["nd"]["bmp"]
out = {}
a = open_doc(A)
out["opened"] = flags(a)
n = state["nd"]["watch"](a)
for _ in range(4):
    a.ForceRebuild3(False)
    for f in features(a)[-3:]:
        f.Select2(False, 0)
    a.ClearSelection2(True)
with opened(B) as b:
    out["opened second"] = flags(b)
out["after close"] = flags(active_doc())
activate(a)
out["activated"] = flags(a)
out["repaints"] = dict(n)
if state["nd"]["full"]:
    f = features(a)[-1]
    f.Name = "nodraw_probe"
    out["bmp"] = bool(a.SaveBMP(BMP, 600, 400))
    out["after SaveBMP"] = flags(a)
result = out
"""


def picture_ok(img):
    lo, hi = img.convert("L").getextrema()
    return hi - lo > 10


def tree_texts(root):
    out, item = [], root.GetFirstChild()
    while item is not None and len(out) < 500:
        out.append(item.Text)
        item = item.GetNext()
    return out


def main(argv):
    if not argv or not argv[0].lower().endswith(".sldprt") or not os.path.isfile(argv[0]):
        print(__doc__)
        return 2
    tmp = tempfile.mkdtemp(prefix="nodraw_")
    os.environ["SW_TOOLBOX_LOG"] = os.path.join(tmp, "toolbox.jsonl")
    import pythoncom
    from PIL import Image
    import server
    import sw_nodraw
    import swmcp_core as core

    pythoncom.CoInitialize()
    sw = server._get_sw()
    h = server._helpers(sw)
    stop = []
    try:
        with open(os.path.join(core.data_dir(), "jobs.json"), encoding="utf-8") as fh:
            if any(j.get("state") in ("running", "queued") for j in json.load(fh).get("jobs", [])):
                stop.append("an MCP script is running")
    except (OSError, ValueError):
        pass
    if "--force" in argv:
        stop = []
    if h.dialogs():
        stop.append(f"a dialog is open: {h.dialogs()}")
    dirty = [d.GetTitle() for d in h.docs() if d.GetSaveFlag()]
    if dirty:
        stop.append(f"unsaved documents: {dirty}")
    if stop:
        print("NOT RUN: " + "; ".join(stop))
        shutil.rmtree(tmp, ignore_errors=True)
        return 2

    nd = {"a": os.path.join(tmp, f"nodraw{os.getpid()}_a.SLDPRT"), "b": os.path.join(tmp, f"nodraw{os.getpid()}_b.SLDPRT"),
          "bmp": os.path.join(tmp, "inside.bmp"), "full": False}
    for k in ("a", "b"):
        shutil.copyfile(argv[0], nd[k])
        os.chmod(nd[k], 0o666)
    sinks, failed, info = [], [], {}

    def watch(doc):
        """Counts the repaint events of the document's view."""
        n = {"repaint": 0, "buffer_swap": 0}

        class Sink(server._state["mod"].DModelViewEvents):
            def OnRepaintNotify(self, paintType=0):
                n["repaint"] += 1

            def OnBufferSwapNotify(self):
                n["buffer_swap"] += 1
        try:
            sinks.append(Sink(server._cast(doc.ActiveView, "IModelView")))
        except Exception as e:  # noqa: BLE001
            n["error"] = str(e)[:120]
        return n

    def unwatch():
        while sinks:
            try:
                sinks.pop().close()
            except Exception:  # noqa: BLE001
                pass

    def check(name, ok, detail=""):
        print(("PASS " if ok else "FAIL ") + name + (f"  {detail}" if detail != "" else ""))
        if not ok:
            failed.append(name)

    def run(code):
        t = time.perf_counter()
        r = server._run_script(code, True, True, "<nodraw_live_check>", io.StringIO())
        r["s"] = round(time.perf_counter() - t, 2)
        return r

    def close_copies():
        unwatch()
        for k in ("a", "b"):
            d = server._cast(sw.GetOpenDocumentByName(nd[k]), "IModelDoc2")
            if d is not None:
                sw.CloseDoc(d.GetTitle())

    def flags(doc):
        fm = doc.FeatureManager
        return [bool(server._cast(doc.ActiveView, "IModelView").EnableGraphicsUpdate),
                bool(fm.EnableFeatureTree), bool(fm.EnableFeatureTreeWindow)]

    nd["watch"] = watch
    server._state["vars"]["nd"] = nd
    begin = sw_nodraw.begin
    try:
        # 1. without sw_nodraw (CommandInProgress only), for comparison
        sw_nodraw.begin = lambda *_a: (lambda: [])
        r0 = run(WORK)
        sw_nodraw.begin = begin
        close_copies()
        check("script without sw_nodraw ran", r0["ok"], r0.get("error") or "")
        # 2. with it
        nd["full"] = True
        r1 = run(WORK)
        check("script with sw_nodraw ran", r1["ok"], r1.get("error") or "")
        d1 = r1.get("data") or {}
        for k in ("opened", "opened second", "after close", "activated", "after SaveBMP"):
            check(f"flags off inside the script: {k}", d1.get(k) == [False] * 3, d1.get(k))
        a = server._cast(sw.GetOpenDocumentByName(nd["a"]), "IModelDoc2")
        check("flags on after the script", a is not None and flags(a) == [True] * 3 and not r1["notes"], r1["notes"] or "")
        if a is not None:
            texts = tree_texts(a.FeatureManager.GetFeatureTreeRootItem2(server.win32com.client.constants.swFeatMgrPaneTop))
            check("tree shows the feature renamed while it was off", any("nodraw_probe" in t for t in texts), texts[-3:])
        # 3. after an exception
        r2 = run(SETUP + "state['nd']['seen'] = flags(open_doc(state['nd']['b']))\n1/0")
        b = server._cast(sw.GetOpenDocumentByName(nd["b"]), "IModelDoc2")
        check("flags after an exception: off, then on",
              nd.get("seen") == [False] * 3 and b is not None and flags(b) == [True] * 3
              and (r2["error"] or {}).get("type") == "ZeroDivisionError", nd.get("seen"))
        # 4. pictures
        data, _title = server._screenshot(600, 400)
        check("picture from sw_screenshot", picture_ok(Image.open(io.BytesIO(data))))
        check("picture from SaveBMP inside the script", os.path.exists(nd["bmp"]) and picture_ok(Image.open(nd["bmp"])))
        n0, n1 = (r0.get("data") or {}).get("repaints"), d1.get("repaints")
        info = {"repaints_without": n0, "repaints_with": n1, "s_without": r0["s"], "s_with": r1["s"]}
        c0, c1 = ((n or {}).get("repaint", 0) + (n or {}).get("buffer_swap", 0) for n in (n0, n1))
        if not c0:
            print(f"INCONCLUSIVE repaints: none counted without sw_nodraw  {info}")
        else:
            check("repaints fewer with sw_nodraw", c1 < c0, f"{c0} -> {c1}")
    finally:
        sw_nodraw.begin = begin
        server._state["vars"].pop("nd", None)
        close_copies()
        shutil.rmtree(tmp, ignore_errors=True)
    print(json.dumps({"failed": failed, **info}))
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
