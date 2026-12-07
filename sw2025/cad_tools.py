"""
CAD toolbox for agents (SolidWorks 2025+, early binding) — loaded by sw_helpers.py.

Every public function is available directly in sw_run_script (like the sketch_* helpers)
and through `h.`. Units: metres and radians in, metres and radians out, except where a
key ends in _mm / _mm3 / _g / _deg. Built from the friction measured in the PX2 CAD runs
(CAD-TOOLS, 2026-12-03): the top items were audit boilerplate (rebuild + What's Wrong +
feature walk + volume, in 9 of 9 tasks), entity finding by geometry, cast/name dead ends
(FeatureByName on IModelDoc2, uncast IFeature, ActivateDoc3 tuple, missing imports),
and two defect kinds that got past the audits (fillets silently dropped by an edit,
profile features a flat end mill cannot cut).

After editing this file, also touch sw_helpers.py (the server only watches that file's
mtime): os.utime(h.__file__).

Each public function appends one line to the call log (JSON lines, see LOG_PATH):
{"t": iso time, "fn": name, "s": seconds, "ok": bool}. Read it with tools that measure
friction (PX2: tools/sw/cad_log_review.py).
"""

import datetime as _dt
import functools
import json
import math
import os
import shutil
import sys
import time
import zipfile
from contextlib import contextmanager

import pythoncom
from win32com.client import VARIANT

__all__ = [
    # namespace conveniences (avoid NameError in scripts)
    "math", "os", "time",
    # session
    "open_doc", "opened", "open_windows", "activate", "close_doc", "feature", "ftype", "body_list",
    "dim_input_off", "quiet", "dialogs", "rebuild", "copy_to_scratch", "backup_zip", "save_verified", "timed_log",
    # checks
    "part_check", "asm_check", "snapshot_all", "nothing_moved",
    # inventory and manufacturability
    "inventory", "inventory_diff", "flat_mill_check",
    # fillets and chamfers that survive an edit
    "fillet_record", "fillet_reapply",
    # geometry
    "edge_info", "face_info", "find_edges", "find_faces",
    # outputs
    "export_step",
]

LOG_PATH = os.environ.get(
    "SW_TOOLBOX_LOG",
    os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                 "GG-SolidWorks-MCP", "toolbox_calls.jsonl"))

_SKIP_TYPES = {
    "CommentsFolder", "FavoriteFolder", "HistoryFolder", "SelectionSetFolder", "SensorFolder",
    "DocsFolder", "DetailCabinet", "SurfaceBodyFolder", "SolidBodyFolder", "MaterialFolder",
    "EqnFolder", "InkMarkupFolder", "EnvFolder", "LiveSectionFolder", "DisplayStateFolder",
    "BlockFolder", "MateReferenceGroupFolder", "OriginProfileFeature", "RefPlane",
    "ProfileFeature", "RefAxis", "CoordSys", "MateGroup", "SketchBlockDef",
}
FILLET_TYPES = {"Fillet", "VarFillet", "FaceFillet", "FullRoundFillet"}
CHAMFER_TYPES = {"Chamfer"}
_SURF = {4001: "plane", 4002: "cylinder", 4003: "cone", 4004: "sphere", 4005: "torus",
         4006: "bspline", 4007: "blend", 4008: "offset", 4009: "extrusion", 4010: "revolve"}
_CURV = {3001: "line", 3002: "circle", 3003: "ellipse", 3004: "intersection", 3005: "bcurve",
         3006: "spline", 3007: "constparam", 3008: "trimmed"}


def _H():
    """The sw_helpers module (bound to swApp / cast / C by the server for each script)."""
    return sys.modules["sw_helpers"]


def _cast(o, name):
    return _H().cast(o, name)


def _log(fn, s, ok):
    try:
        os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
        with open(LOG_PATH, "a", encoding="utf8", newline="\n") as fh:
            fh.write(json.dumps({"t": _dt.datetime.now().isoformat(timespec="seconds"),
                                 "fn": fn, "s": round(s, 3), "ok": ok}) + "\n")
    except OSError:
        pass


def _logged(fn):
    @functools.wraps(fn)
    def w(*a, **k):
        t = time.perf_counter()
        ok = False
        try:
            # every toolbox call runs with the What's Wrong / Modify pop-ups off: a
            # rebuild triggered by ModifyDefinition or ReleaseSelectionAccess on a part
            # with errors opens a What's Wrong window otherwise (seen 12-03)
            with quiet(check_dialogs=False):
                r = fn(*a, **k)
            ok = True
            return r
        finally:
            _log(fn.__name__, time.perf_counter() - t, ok)
    return w


@contextmanager
def timed_log(label):
    """with timed_log("cut slot"): ...  -> prints and logs the block's duration."""
    t = time.perf_counter()
    ok = False
    try:
        yield
        ok = True
    finally:
        s = time.perf_counter() - t
        _log("block:" + label, s, ok)
        print(f"[{label}] {s:.2f} s")


# ================================================================ session
_DOC_TYPES = {".sldprt": 1, ".sldasm": 2, ".slddrw": 3}


@_logged
def open_doc(path, readonly=False, silent=True, config=""):
    """Open a part / assembly / drawing by path (or return it if already open).
    Returns IModelDoc2. Raises with the decoded swFileLoadError_e on failure.
    readonly=True opens read-only (safe for scans of live PX2 files)."""
    H = _H()
    ext = os.path.splitext(path)[1].lower()
    if ext not in _DOC_TYPES:
        raise ValueError(f"unknown document type: {path}")
    d = H.swApp.GetOpenDocumentByName(path)
    if d is not None:
        return _cast(d, "IModelDoc2")
    opts = (H.C.swOpenDocOptions_Silent if silent else 0) | \
           (H.C.swOpenDocOptions_ReadOnly if readonly else 0)
    with quiet(check_dialogs=False):  # opening a part with errors can show What's Wrong
        r = H.swApp.OpenDoc6(path, _DOC_TYPES[ext], opts, config, 0, 0)
    doc, err, warn = (r[0], r[1], r[2]) if isinstance(r, tuple) else (r, 0, 0)
    if doc is None:
        raise RuntimeError(f"OpenDoc6 failed for {path}: error {err} "
                           f"({H.enum_name('swFileLoadError_e', err)}), warning {warn}")
    return _cast(doc, "IModelDoc2")


def open_windows():
    """Titles of the documents open in their own window (Visible), as opposed to the
    components an open assembly loads in memory (docs() lists those too)."""
    H = _H()
    return [d.GetTitle() for d in H.docs() if d.Visible]


MAX_WINDOWS = 5  # Gabriel, 12-03: SolidWorks on this PC runs short of memory


@contextmanager
def opened(path, readonly=False, keep=False):
    """with opened(path_of_a_scratch_copy) as d: ...
    Opens the document (or reuses it if already open) and closes it at the end if this
    block opened it, unless keep=True. Unsaved changes are DISCARDED on close (a
    warning is printed): save inside the block with save_verified(d) if they matter.
    Warns when more than MAX_WINDOWS documents have their own window."""
    H = _H()
    was_open = H.swApp.GetOpenDocumentByName(path) is not None
    d = open_doc(path, readonly=readonly)
    w = open_windows()
    if len(w) > MAX_WINDOWS:
        print(f"WARNING: {len(w)} document windows open (> {MAX_WINDOWS}): {w}. "
              "Close what you are done with.")
    try:
        yield d
    finally:
        if not was_open and not keep:
            if d.GetSaveFlag():
                print(f"WARNING: closing {d.GetTitle()} with unsaved changes (discarded)")
            H.swApp.CloseDoc(d.GetTitle())


@_logged
def activate(doc_or_title):
    """Make a document the active one. Takes an IModelDoc2, a title ("PX2.SLDASM" or "PX2")
    or a path. Returns the activated IModelDoc2 (ActivateDoc3 itself returns a tuple)."""
    H = _H()
    if isinstance(doc_or_title, str):
        name = doc_or_title
        if os.path.sep in name or "/" in name:
            d = H.swApp.GetOpenDocumentByName(name)
            if d is None:
                raise RuntimeError(f"not open: {name}")
            name = _cast(d, "IModelDoc2").GetTitle()
    else:
        name = _cast(doc_or_title, "IModelDoc2").GetTitle()
    r = H.swApp.ActivateDoc3(name, False, H.C.swDontRebuildActiveDoc, 0)
    d = r[0] if isinstance(r, tuple) else r
    if d is None:
        # titles may or may not carry the extension depending on Windows settings
        for dd in H.docs():
            t = dd.GetTitle()
            if t.lower().startswith(os.path.splitext(name)[0].lower()):
                r = H.swApp.ActivateDoc3(t, False, H.C.swDontRebuildActiveDoc, 0)
                d = r[0] if isinstance(r, tuple) else r
                break
    if d is None:
        raise RuntimeError(f"could not activate {name}")
    return _cast(d, "IModelDoc2")


@_logged
def close_doc(doc, only_if_clean=True):
    """Close a document. only_if_clean=True refuses to close one with unsaved changes
    (returns False) instead of silently discarding them."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    if only_if_clean and d.GetSaveFlag():
        return False
    H.swApp.CloseDoc(d.GetTitle())
    return True


def ftype(f):
    """Feature type name, whatever the binding (a late-bound IFeature exposes
    GetTypeName2 as a property: 'str' object is not callable)."""
    f = _cast(f, "IFeature")
    return f.GetTypeName2()


@_logged
def feature(doc, name):
    """Feature by name in a part or an assembly (FeatureByName exists on IPartDoc and
    IAssemblyDoc, NOT on IModelDoc2: the most repeated dead end). Also finds
    sub-features (mates, sketches under a feature). None if absent."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    spec = _cast(d, {1: "IPartDoc", 2: "IAssemblyDoc"}.get(d.GetType(), "IModelDoc2"))
    f = None
    if hasattr(spec, "FeatureByName"):
        f = spec.FeatureByName(name)
    if f is None:
        for x in H.features(d, sub=True):
            if x.Name == name:
                return x
        return None
    return _cast(f, "IFeature")


def body_list(doc, solid=True, visible_only=False):
    """Bodies (IBody2) of a part."""
    H = _H()
    p = _cast(_cast(doc, "IModelDoc2"), "IPartDoc")
    return [_cast(b, "IBody2") for b in
            (p.GetBodies2(H.C.swSolidBody if solid else H.C.swAllBodies, visible_only) or ())]


@contextmanager
def dim_input_off():
    """with dim_input_off(): AddDimension2(...)  -> no 'Modify' dimension dialog
    (swInputDimValOnCreate), restored afterwards. A dialog hangs the script."""
    H = _H()
    k = H.C.swInputDimValOnCreate
    old = H.swApp.GetUserPreferenceToggle(k)
    H.swApp.SetUserPreferenceToggle(k, False)
    try:
        yield
    finally:
        H.swApp.SetUserPreferenceToggle(k, old)


_IGNORED_WINDOW_CLASSES = {"Internet Explorer_Hidden", "IME", "MSCTFIME UI", "tooltips_class32"}


def dialogs():
    """Visible top-level windows of the SolidWorks process other than its main frame:
    modal dialogs ('What's Wrong', 'Modify', save prompts...). [(hwnd, class, title)].
    Empty list = nothing is waiting for a click. A non-empty list means the next API
    call may hang: report it (the user or coordinator closes it), do not click blindly."""
    import win32gui
    import win32process
    H = _H()
    main = _cast(H.swApp.Frame(), "IFrame").GetHWnd()
    _t, pid = win32process.GetWindowThreadProcessId(main)
    out = []

    def cb(w, _x):
        if (w != main and win32gui.IsWindowVisible(w)
                and win32process.GetWindowThreadProcessId(w)[1] == pid
                and win32gui.GetClassName(w) not in _IGNORED_WINDOW_CLASSES):
            out.append((w, win32gui.GetClassName(w), win32gui.GetWindowText(w)))
    win32gui.EnumWindows(cb, None)
    return out


@contextmanager
def quiet(check_dialogs=True):
    """with quiet(): rebuild / edit ...
    Turns off the two preferences that open modal windows during scripted work and
    restores them afterwards:
      swShowErrorsEveryRebuild (77): a rebuild with errors opens a 'What's Wrong' window
        (one per rebuild: they stack; Gabriel closed two by hand on 12-03),
      swInputDimValOnCreate (10): a new dimension opens the 'Modify' box.
    Raises RuntimeError before the block if a dialog is already open, and prints a
    warning if one is open after it. Read errors with whats_wrong() instead."""
    H = _H()
    if check_dialogs:
        pre = dialogs()
        if pre:
            raise RuntimeError(f"SolidWorks has an open dialog, refusing to continue: {pre}")
    keys = (H.C.swShowErrorsEveryRebuild, H.C.swInputDimValOnCreate)
    old = [H.swApp.GetUserPreferenceToggle(k) for k in keys]
    for k in keys:
        H.swApp.SetUserPreferenceToggle(k, False)
    try:
        yield
    finally:
        for k, v in zip(keys, old):
            H.swApp.SetUserPreferenceToggle(k, v)
        if check_dialogs:
            post = dialogs()
            if post:
                print(f"WARNING: dialog open after the block: {post}")


def rebuild(doc=None, force=True):
    """Rebuild without any What's Wrong window, then return whats_wrong()."""
    H = _H()
    d = H._doc(doc)
    with quiet(check_dialogs=False):
        d.ForceRebuild3(False) if force else d.EditRebuild3()
    return H.whats_wrong(d)


@_logged
def copy_to_scratch(paths, dest_dir=r"C:\PX2work\cad_scratch", prefix="scr_"):
    """Copy CAD files to a scratch folder under new names (SolidWorks cannot open two
    documents with the same file name, so a copy of an open part must be renamed).
    Returns the new paths. Copies are made writable."""
    os.makedirs(dest_dir, exist_ok=True)
    out = []
    for p in paths:
        q = os.path.join(dest_dir, prefix + os.path.basename(p))
        shutil.copy2(p, q)
        os.chmod(q, 0o666)
        out.append(q)
    return out


@_logged
def backup_zip(src_dir, zip_path, exts=(".sldprt", ".sldasm", ".slddrw", ".sldmat"),
               skip_dirs=("_backups", "_archive", "_archive_run1")):
    """Zip every CAD file under src_dir (lock files ~$* skipped). Returns
    {zip, files, mb}. Refuses to overwrite an existing zip."""
    if os.path.exists(zip_path):
        raise FileExistsError(zip_path)
    n = 0
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        for root, dirs, files in os.walk(src_dir):
            dirs[:] = [x for x in dirs if x not in skip_dirs]
            for f in files:
                if f.startswith("~$") or os.path.splitext(f)[1].lower() not in exts:
                    continue
                full = os.path.join(root, f)
                z.write(full, os.path.relpath(full, src_dir))
                n += 1
    return {"zip": zip_path, "files": n, "mb": round(os.path.getsize(zip_path) / 1e6, 1)}


@_logged
def save_verified(doc):
    """Save3 silently, then check the file on disk was written and nothing is left dirty.
    Returns {ok, errors, warnings, mtime_changed, dirty}."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    path = d.GetPathName()
    m0 = os.path.getmtime(path) if path and os.path.exists(path) else None
    ok, err, warn = d.Save3(H.C.swSaveAsOptions_Silent, 0, 0)
    m1 = os.path.getmtime(path) if path and os.path.exists(path) else None
    return {"ok": bool(ok) and not err, "errors": err, "warnings": warn,
            "mtime_changed": m0 != m1, "dirty": bool(d.GetSaveFlag())}


# ================================================================ geometry
def _v(a):
    return tuple(float(x) for x in a)


def _sub(a, b):
    return tuple(x - y for x, y in zip(a, b))


def _add(a, b):
    return tuple(x + y for x, y in zip(a, b))


def _mul(a, s):
    return tuple(x * s for x in a)


def _dot(a, b):
    return sum(x * y for x, y in zip(a, b))


def _norm(a):
    return math.sqrt(_dot(a, a))


def _unit(a):
    n = _norm(a)
    return _mul(a, 1.0 / n) if n > 0 else a


def _axis_label(v, tol=1e-6):
    v = _unit(v)
    for i, nm in enumerate("xyz"):
        if abs(abs(v[i]) - 1.0) < tol:
            return nm
    return "oblique"


def _face_feature(face):
    try:
        f = _cast(face.GetFeature(), "IFeature")
        return f.Name if f is not None else "?"
    except Exception:
        return "?"


def _surface(face):
    return _cast(face.GetSurface(), "ISurface")


_FLIP = {}  # body key -> value of FaceInSurfaceSense() that means "face normal = -surface normal"


def _body_key(face):
    try:
        b = _cast(face.GetBody(), "IBody2")
        return (b.Name, round(sum(b.GetBodyBox()), 12))
    except Exception:
        return None


def _sense_flip(face):
    """Calibrate FaceInSurfaceSense on this body. On the PX2 install, False means
    'same as the surface normal' for planes and cylinders, the opposite of what the API
    help says, so the convention is measured on a plane lying on the body's bounding
    box, whose outward normal is known, and cached per body."""
    k = _body_key(face)
    if k in _FLIP:
        return _FLIP[k]
    flip = True  # API help convention: sense False -> reversed
    try:
        b = _cast(face.GetBody(), "IBody2")
        box = b.GetBodyBox()
        for f in b.GetFaces() or ():
            f = _cast(f, "IFace2")
            sf = _surface(f)
            if sf.Identity() != 4001:
                continue
            pp = sf.PlaneParams  # normal (3), root point (3)
            n = _v(pp[0:3])
            for i in range(3):
                if abs(abs(n[i]) - 1.0) > 1e-9:
                    continue
                c = pp[3 + i]
                if abs(c - box[3 + i]) < 1e-9:
                    out = 1.0
                elif abs(c - box[i]) < 1e-9:
                    out = -1.0
                else:
                    continue
                same = (n[i] * out) > 0  # surface normal already points outward
                sense = bool(f.FaceInSurfaceSense())
                # flip = the sense value for which the normal must be reversed
                flip = sense if not same else (not sense)
                _FLIP[k] = flip
                return flip
    except Exception:
        pass
    _FLIP[k] = flip
    return flip


def _face_point_normal(face, near=None):
    """A point on the face and the outward normal there (material behind the normal).
    ISurface.EvaluateAtPoint returns [nx, ny, nz, du(3), dv(3), ...]: normal first."""
    face = _cast(face, "IFace2")
    s = _surface(face)
    if near is None:
        b = face.GetBox()
        near = ((b[0] + b[3]) / 2, (b[1] + b[4]) / 2, (b[2] + b[5]) / 2)
    q = face.GetClosestPointOn(*near)
    p = _v(q[:3])
    ev = s.EvaluateAtPoint(*p)
    n = _unit(_v(ev[0:3]))
    if bool(face.FaceInSurfaceSense()) == _sense_flip(face):
        n = _mul(n, -1.0)
    return p, n


def face_info(face):
    """{type, feature, area_mm2, axis, radius_mm, concave, full, normal} for one face.
    concave: the face curves around empty space (a hole, an internal corner radius)."""
    face = _cast(face, "IFace2")
    s = _surface(face)
    t = _SURF.get(s.Identity(), str(s.Identity()))
    out = {"type": t, "feature": _face_feature(face), "area_mm2": face.GetArea() * 1e6}
    if t == "plane":
        p, n = _face_point_normal(face)
        out["normal"] = tuple(round(x, 6) for x in n)
    elif t == "cylinder":
        cp = s.CylinderParams
        o, a, r = _v(cp[0:3]), _unit(_v(cp[3:6])), cp[6]
        p, n = _face_point_normal(face)
        rad = _sub(p, o)
        rad = _sub(rad, _mul(a, _dot(rad, a)))
        u = face.GetUVBounds()
        out.update({"axis": tuple(round(x, 6) for x in a), "origin": o,
                    "radius_mm": round(r * 1e3, 4), "concave": _dot(rad, n) < 0,
                    "span_deg": round(math.degrees(abs(u[1] - u[0])), 2)})
        out["full"] = out["span_deg"] >= 359.9
    elif t == "torus":
        tp = s.TorusParams  # centre, axis, major, minor
        p, n = _face_point_normal(face)
        a = _unit(_v(tp[3:6]))
        c = _v(tp[0:3])
        rad = _sub(p, c)
        rad = _sub(rad, _mul(a, _dot(rad, a)))
        tube_c = _add(c, _mul(_unit(rad), tp[6]))
        out.update({"axis": tuple(round(x, 6) for x in a), "major_mm": round(tp[6] * 1e3, 4),
                    "radius_mm": round(tp[7] * 1e3, 4),
                    "concave": _dot(_sub(p, tube_c), n) < 0})
    return out


def _edge_mid(edge):
    edge = _cast(edge, "IEdge")
    cp = edge.GetCurveParams2()
    c = _cast(edge.GetCurve(), "ICurve")
    t = (cp[6] + cp[7]) / 2
    try:
        return _v(c.Evaluate2(t, 0)[:3])
    except Exception:
        return _mul(_add(_v(cp[0:3]), _v(cp[3:6])), 0.5)


def _edge_key(edge):
    """(key, key_loose, kind, curve, faces) of an edge: its geometric role, cheap to compute."""
    edge = _cast(edge, "IEdge")
    c = _cast(edge.GetCurve(), "ICurve")
    ident = c.Identity()
    kind = _CURV.get(ident, str(ident))
    d = "-"
    if ident == 3001:
        d = _axis_label(_v(c.LineParams[3:6]))
    elif ident == 3002:
        d = "c" + _axis_label(_v(c.CircleParams[3:6]))
    fl = []
    for f in edge.GetTwoAdjacentFaces2() or ():
        f = _cast(f, "IFace2")
        if f is None:
            continue
        si = _surface(f).Identity()
        fl.append((_face_feature(f), _SURF.get(si, str(si))))
    fl.sort()
    key = "|".join(["%s:%s" % x for x in fl] + [kind, d])
    return key, "|".join(sorted(x[0] for x in fl)), kind, c, fl


def edge_info(edge):
    """{curve, mid, dir|axis, radius_mm, length_mm, faces: [(feature, surface type)], key}.
    `key` is the edge's geometric role (which features' faces it joins, curve kind and
    direction): stable across a sketch edit, unlike edge IDs."""
    edge = _cast(edge, "IEdge")
    key, loose, kind, c, fl = _edge_key(edge)
    cp = edge.GetCurveParams2()
    p0, p1 = _v(cp[0:3]), _v(cp[3:6])
    out = {"curve": kind, "mid": _edge_mid(edge), "faces": fl, "key": key, "key_loose": loose}
    try:
        out["length_mm"] = round(c.GetLength3(cp[6], cp[7]) * 1e3, 4)
    except Exception:
        out["length_mm"] = round(_norm(_sub(p1, p0)) * 1e3, 4)
    if kind == "line":
        out["dir"] = _unit(_v(c.LineParams[3:6]))
    elif kind == "circle":
        cp2 = c.CircleParams
        out["axis"] = _unit(_v(cp2[3:6]))
        out["radius_mm"] = round(cp2[6] * 1e3, 4)
    return out


def find_edges(doc, kind=None, radius_mm=None, near=None, along=None, feature_name=None,
               tol_mm=0.01):
    """Edges of a part's solid bodies filtered by geometry: kind 'line'/'circle',
    radius_mm, near=(x,y,z) in m (sorted by distance), along='x'|'y'|'z' (line direction
    or circle axis), feature_name (one adjacent face made by that feature).
    Returns [(IEdge, edge_info)]."""
    out = []
    for b in body_list(doc):
        for e in b.GetEdges() or ():
            e = _cast(e, "IEdge")
            i = edge_info(e)
            if kind and i["curve"] != kind:
                continue
            if radius_mm is not None and abs(i.get("radius_mm", -1e9) - radius_mm) > tol_mm:
                continue
            if along and not i["key"].endswith(("|" + along, "|c" + along)):
                continue
            if feature_name and feature_name not in (x[0] for x in i["faces"]):
                continue
            out.append((e, i))
    if near is not None:
        out.sort(key=lambda t: _norm(_sub(t[1]["mid"], near)))
    return out


def find_faces(doc, type=None, radius_mm=None, normal=None, feature_name=None, near=None,
               tol_mm=0.01):
    """Faces filtered by surface type ('plane', 'cylinder'...), radius_mm, normal=(x,y,z)
    (planes), feature_name; near=(x,y,z) m sorts by distance. Returns [(IFace2, face_info)]."""
    out = []
    for b in body_list(doc):
        for f in b.GetFaces() or ():
            f = _cast(f, "IFace2")
            i = face_info(f)
            if type and i["type"] != type:
                continue
            if radius_mm is not None and abs(i.get("radius_mm", -1e9) - radius_mm) > tol_mm:
                continue
            if normal is not None and (i["type"] != "plane" or
                                       _dot(i["normal"], _unit(normal)) < 1 - 1e-6):
                continue
            if feature_name and i["feature"] != feature_name:
                continue
            out.append((f, i))
    if near is not None:
        out.sort(key=lambda t: _norm(_sub(_face_point_normal(t[0], near)[0], near)))
    return out


# ================================================================ checks
def _mass(doc):
    d = _cast(doc, "IModelDoc2")
    # CreateMassProperty (IMassProperty) reports density 1.0 on this install, so its
    # Mass equals the volume: use CreateMassProperty2 (material density applied).
    mp = _cast(_cast(d.Extension, "IModelDocExtension").CreateMassProperty2(), "IMassProperty2")
    if mp is None:
        return None, None
    return mp.Volume * 1e9, mp.Mass * 1e3


@_logged
def part_check(doc=None, rebuild=True, sketches=True):  # noqa: F811 (param shadows rebuild())
    """One-call health check of a part (or assembly top level):
    {title, rebuild_ok, whats_wrong, feature_errors, volume_mm3, mass_g, material,
     bodies, underdefined_sketches, dirty}. The block every CAD task rewrote by hand."""
    H = _H()
    d = H._doc(doc)
    out = {"title": d.GetTitle(), "path": d.GetPathName()}
    if rebuild:
        with quiet(check_dialogs=False):
            out["rebuild_ok"] = bool(d.ForceRebuild3(False))
    out["whats_wrong"] = H.whats_wrong(d)
    errs = []
    for f in H.features(d, sub=False):
        e = H._err(f)
        if e:
            errs.append({"feature": f.Name, **e})
    out["feature_errors"] = errs
    vol, mass = _mass(d)
    out["volume_mm3"] = round(vol, 3) if vol is not None else None
    out["mass_g"] = round(mass, 3) if mass is not None else None
    if d.GetType() == H.C.swDocPART:
        p = _cast(d, "IPartDoc")
        out["material"] = p.GetMaterialPropertyName2("", "")[0] or None
        out["bodies"] = len(body_list(d))
        if sketches:
            try:
                out["underdefined_sketches"] = [s.get("esquisse", s) if isinstance(s, dict) else s
                                                for s in H.sketch_audit(d)]
            except Exception as ex:  # the sketch audit never blocks the check
                out["underdefined_sketches"] = f"sketch_audit failed: {ex}"
    out["dirty"] = bool(d.GetSaveFlag())
    out["clean"] = (not out["whats_wrong"] and not errs and out.get("rebuild_ok", True))
    return out


@_logged
def asm_check(asm=None, configs=None, positions=True):
    """Assembly check in each configuration (all by default): What's Wrong, mate errors
    and suppressed mates, component positions. Restores the active configuration.
    Returns {config: {whats_wrong, mate_errors, suppressed_mates, positions}}."""
    H = _H()
    a, d = H._asm(asm)
    cur = _cast(d.GetActiveConfiguration(), "IConfiguration").Name
    names = list(configs or d.GetConfigurationNames() or ())
    out = {}
    try:
        for n in names:
            with quiet(check_dialogs=False):
                if n != _cast(d.GetActiveConfiguration(), "IConfiguration").Name:
                    d.ShowConfiguration2(n)
                d.ForceRebuild3(False)
            ms = H.mates(d)
            out[n] = {
                "whats_wrong": H.whats_wrong(d),
                "mate_errors": [{"mate": m["nom"], **m["erreur"]} for m in ms if m["erreur"]],
                "suppressed_mates": [m["nom"] for m in ms if m["supprimee"]],
                "n_mates": len(ms),
            }
            if positions:
                out[n]["positions"] = H.snapshot_positions(d)
    finally:
        if _cast(d.GetActiveConfiguration(), "IConfiguration").Name != cur:
            d.ShowConfiguration2(cur)
    return out


def snapshot_all(asm=None):
    """Positions of every component in every configuration: {config: {comp: 12 floats}}.
    Take it before an edit, again after, and pass both to nothing_moved()."""
    return {k: v["positions"] for k, v in asm_check(asm).items()}


def nothing_moved(before, after, tol=1e-7):
    """Compare two snapshot_all() results: {config: [moved components]} (only configs
    where something moved or disappeared). Empty dict = nothing moved."""
    H = _H()
    out = {}
    for cfg, b in before.items():
        moved = H.compare_positions(b, after.get(cfg, {}), tol)
        if moved:
            out[cfg] = moved
    return out


# ================================================================ inventory
@_logged
def inventory(doc=None):
    """Feature and face inventory of a part, for a before/after diff:
    {features: {name: {type, suppressed, error, radius_mm|dist_mm, edges}},
     bodies: [{faces: {type: n}, edges, concave_radii_mm: {r: n}, convex_radii_mm}],
     volume_mm3}. Radii are cylinder + torus tube radii, rounded to 0.001 mm."""
    H = _H()
    d = H._doc(doc)
    feats = {}
    for f in H.features(d):
        t = f.GetTypeName2()
        if t in _SKIP_TYPES:
            continue
        rec = {"type": t, "suppressed": bool(f.IsSuppressed()), "error": H._err(f)}
        if t in FILLET_TYPES or t in CHAMFER_TYPES:
            rec.update(_fc_params(d, f))
            rec.pop("edges_info", None)
        feats[f.Name] = rec
    bodies = []
    for b in body_list(d):
        fc, cc, cx = {}, {}, {}
        for face in b.GetFaces() or ():
            i = face_info(face)
            fc[i["type"]] = fc.get(i["type"], 0) + 1
            if "radius_mm" in i:
                r = "%.3f" % i["radius_mm"]
                tgt = cc if i.get("concave") else cx
                tgt[r] = tgt.get(r, 0) + 1
        bodies.append({"faces": fc, "n_faces": b.GetFaceCount(), "edges": b.GetEdgeCount(),
                       "concave_radii_mm": dict(sorted(cc.items())),
                       "convex_radii_mm": dict(sorted(cx.items()))})
    vol, _m = _mass(d)
    return {"title": d.GetTitle(), "features": feats, "bodies": bodies,
            "volume_mm3": round(vol, 3) if vol is not None else None}


def inventory_diff(before, after):
    """What disappeared or changed between two inventory() results. Flags:
    fillet/chamfer feature gone, suppressed, in error, fewer edges, radius changed;
    face types whose count dropped; concave/convex radii that vanished or got fewer.
    Returns {"clean": bool, "items": [str]}."""
    items = []
    fb, fa = before["features"], after["features"]
    for n, r in fb.items():
        if r["type"] not in FILLET_TYPES | CHAMFER_TYPES:
            continue
        a = fa.get(n)
        if a is None:
            items.append(f"{r['type']} {n} disappeared ({r.get('edges')} edges, "
                         f"{r.get('radius_mm', r.get('dist_mm'))} mm)")
            continue
        if a["suppressed"] and not r["suppressed"]:
            items.append(f"{n} is now suppressed")
        if a["error"] and not r["error"]:
            items.append(f"{n} now in error: {a['error']}")
        if (a.get("edges") or 0) < (r.get("edges") or 0):
            items.append(f"{n}: edges {r.get('edges')} -> {a.get('edges')}")
        for k in ("radius_mm", "dist_mm"):
            if r.get(k) is not None and a.get(k) is not None and abs(r[k] - a[k]) > 1e-6:
                items.append(f"{n}: {k} {r[k]} -> {a[k]}")
    for n, r in fb.items():
        a = fa.get(n)
        if a is not None and a["error"] and not r["error"] and r["type"] not in FILLET_TYPES | CHAMFER_TYPES:
            items.append(f"{n} ({r['type']}) now in error: {a['error']}")
    if len(before["bodies"]) != len(after["bodies"]):
        items.append(f"solid bodies {len(before['bodies'])} -> {len(after['bodies'])}")
    for i, (b, a) in enumerate(zip(before["bodies"], after["bodies"])):
        for t, nb in b["faces"].items():
            na = a["faces"].get(t, 0)
            if na < nb:
                items.append(f"body {i}: {t} faces {nb} -> {na}")
        for key, lab in (("concave_radii_mm", "concave"), ("convex_radii_mm", "convex")):
            for r, nb in b[key].items():
                na = a[key].get(r, 0)
                if na < nb:
                    items.append(f"body {i}: {lab} R{r} faces {nb} -> {na}")
    return {"clean": not items, "items": items}


# ================================================================ manufacturability
def _tool_axis(doc):
    """Thickness axis of a plate: the plane normal with the largest total area (both
    senses together). Returns a unit vector."""
    acc = {}
    for b in body_list(doc):
        for f in b.GetFaces() or ():
            f = _cast(f, "IFace2")
            if _surface(f).Identity() != 4001:
                continue
            p, n = _face_point_normal(f)
            k = tuple(round(abs(x), 3) for x in n)
            acc[k] = acc.get(k, 0.0) + f.GetArea()
    k = max(acc, key=acc.get)
    return _unit(k)


@_logged
def flat_mill_check(doc=None, tool_axis=None, r_min_mm=1.1, r_strict_mm=0.6,
                    ignore_features=()):
    """Manufacturability of a part milled lying flat (tool along the thickness):
      FAIL  sharp internal vertical corner (concave line edge along the tool axis),
      FAIL  internal corner radius < r_strict_mm (partial concave cylinder along the axis),
      WARN  internal corner radius < r_min_mm,
      FAIL  concave round NOT along the tool axis that is not a full hole: a 'circle
            between two walls' (slot end, groove bottom seen side-on) a flat end mill
            cannot cut in this set-up,
      INFO  hole along another axis (second set-up / drilling from the side),
      INFO  concave torus (groove corner): needs a form or ball cutter.
    tool_axis: (x,y,z), None = plate normal with the largest area, or "all": runs the
    three part axes and returns {best_axis, fails_per_axis, per_axis} (a part with a
    FAIL on every axis needs a second set-up, a ball / form cutter, or a design change).
    Returns {tool_axis, items: [{level, what, feature, at_mm, radius_mm}], counts}."""
    H = _H()
    d = H._doc(doc)
    if tool_axis == "all":
        res = {ax: flat_mill_check(d, v, r_min_mm, r_strict_mm, ignore_features)
               for ax, v in (("x", (1, 0, 0)), ("y", (0, 1, 0)), ("z", (0, 0, 1)))}
        best = min(res, key=lambda k: (res[k]["counts"].get("FAIL", 0),
                                       res[k]["counts"].get("WARN", 0)))
        return {"title": d.GetTitle(), "best_axis": best,
                "fails_per_axis": {k: v["counts"].get("FAIL", 0) for k, v in res.items()},
                "per_axis": res}
    z = _unit(tool_axis) if tool_axis else _tool_axis(d)
    items = []

    def add(level, what, feat, at=None, r=None):
        if feat in ignore_features:
            return
        items.append({"level": level, "what": what, "feature": feat,
                      "at_mm": tuple(round(x * 1e3, 3) for x in at) if at else None,
                      "radius_mm": r})

    for b in body_list(d):
        for f in b.GetFaces() or ():
            f = _cast(f, "IFace2")
            i = face_info(f)
            if i["type"] == "cylinder" and i["concave"]:
                par = abs(_dot(i["axis"], z)) > 1 - 1e-6
                at = _face_point_normal(f)[0]
                if par:
                    if i["full"]:
                        continue  # drilled / bored hole along the tool
                    if i["radius_mm"] < r_strict_mm - 1e-6:
                        add("FAIL", f"internal corner R{i['radius_mm']} < R{r_strict_mm}",
                            i["feature"], at, i["radius_mm"])
                    elif i["radius_mm"] < r_min_mm - 1e-6:
                        add("WARN", f"internal corner R{i['radius_mm']} < R{r_min_mm} "
                                    f"(needs a mill of Ø{2 * i['radius_mm']:g} or less)",
                            i["feature"], at, i["radius_mm"])
                elif i["full"]:
                    add("INFO", f"hole Ø{2 * i['radius_mm']:g} along {i['axis']}: "
                                "second set-up or side drilling", i["feature"], at, i["radius_mm"])
                else:
                    add("FAIL", f"concave R{i['radius_mm']} round not along the tool axis "
                                "('circle between two walls'): not cuttable by a flat end "
                                "mill in this set-up", i["feature"], at, i["radius_mm"])
            elif i["type"] == "torus" and i.get("concave"):
                add("INFO", f"concave torus R{i['radius_mm']} (groove corner): form or "
                            "ball cutter", i["feature"], _face_point_normal(f)[0], i["radius_mm"])
        for e in b.GetEdges() or ():
            e = _cast(e, "IEdge")
            c = _cast(e.GetCurve(), "ICurve")
            if c.Identity() != 3001:
                continue
            lp = c.LineParams
            if abs(_dot(_unit(_v(lp[3:6])), z)) < 1 - 1e-6:
                continue
            faces = [_cast(x, "IFace2") for x in (e.GetTwoAdjacentFaces2() or ())]
            if len(faces) != 2:
                continue
            p = _edge_mid(e)
            _p1, n1 = _face_point_normal(faces[0], p)
            _p2, n2 = _face_point_normal(faces[1], p)
            if _dot(n1, n2) > 1 - 1e-4:
                continue  # tangent (a radius already)
            eps = 2e-5
            probe = _add(p, _mul(n2, eps))
            q = _v(faces[0].GetClosestPointOn(*probe)[:3])
            if _norm(_sub(q, probe)) < eps * 0.25:
                ang = math.degrees(math.acos(max(-1, min(1, -_dot(n1, n2)))))
                add("FAIL", f"sharp internal corner along the tool axis "
                            f"(walls at {ang:.0f}°), length {_norm(_sub(_v(e.GetCurveParams2()[0:3]), _v(e.GetCurveParams2()[3:6]))) * 1e3:.2f} mm",
                    "/".join(sorted({_face_feature(faces[0]), _face_feature(faces[1])})), p, 0.0)
    counts = {}
    for it in items:
        counts[it["level"]] = counts.get(it["level"], 0) + 1
    return {"title": d.GetTitle(), "tool_axis": tuple(round(x, 4) for x in z),
            "items": items, "counts": counts}


# ================================================================ fillets / chamfers
def _fc_data(f):
    f = _cast(f, "IFeature")
    t = f.GetTypeName2()
    names = ("IChamferFeatureData2",) if t in CHAMFER_TYPES else         ("ISimpleFilletFeatureData2", "IVariableFilletFeatureData2", "IFaceFilletFeatureData2")
    for n in names:
        try:
            return t, _cast(f.GetDefinition(), n)
        except (TypeError, AttributeError):
            continue
    return t, None  # e.g. a variable / face fillet without simple data: recorded by type only


def _fc_params(doc, f, with_edges=False):
    """Radius / distance and edge count of a fillet or chamfer feature (selections
    accessed and released). with_edges adds edges_info (edge_info per edge, in the
    model state just before the feature)."""
    d = _cast(doc, "IModelDoc2")
    t, data = _fc_data(f)
    rec = {"edges": None}
    if data is None:
        return rec
    if t in CHAMFER_TYPES:
        try:
            rec["dist_mm"] = round(data.GetEdgeChamferDistance(0) * 1e3, 6)
            rec["chamfer_type"] = data.Type
            rec["angle_deg"] = round(math.degrees(data.EdgeChamferAngle), 4)
        except Exception:
            pass
    else:
        try:
            rec["radius_mm"] = round(data.DefaultRadius * 1e3, 6)
            rec["fillet_type"] = data.Type
        except Exception:
            rec["data"] = type(data).__name__
    if not hasattr(data, "AccessSelections") or not data.AccessSelections(d, None):
        return rec
    try:
        if not hasattr(data, "Edges"):  # variable-radius fillet: edges not exposed here
            rec["data"] = type(data).__name__
            return rec
        raw = list(data.Edges or ())
        edges = [x for x in (_cast(e, "IEdge") for e in raw) if x is not None]
        rec["edges"] = len(edges)
        if len(edges) < len(raw):
            rec["missing_refs"] = len(raw) - len(edges)
        if t not in CHAMFER_TYPES:
            try:
                rec["faces"] = data.GetFaceCount(1)
            except Exception:
                pass
        if with_edges:
            rec["edges_info"] = [edge_info(e) for e in edges]
            # role completeness: did the feature take every edge of that role?
            allk = {}
            for b in body_list(d):
                for e in b.GetEdges() or ():
                    k = _edge_key(e)[0]
                    allk[k] = allk.get(k, 0) + 1
            rec["role_total"] = allk
    finally:
        data.ReleaseSelectionAccess()
    return rec


@_logged
def fillet_record(doc=None):
    """Record every fillet and chamfer of a part: [{feature, type, radius_mm|dist_mm,
    edges: [{key, mid, curve, length_mm}], complete_keys}]. A key (edge role) is
    'complete' when the feature took every edge of that role in the body: after an
    edit, all edges with that role get the fillet again, however many there are."""
    H = _H()
    d = H._doc(doc)
    out = []
    for f in H.features(d):
        t = f.GetTypeName2()
        if t not in FILLET_TYPES | CHAMFER_TYPES or f.IsSuppressed():
            continue
        p = _fc_params(d, f, with_edges=True)
        ei = p.pop("edges_info", [])
        tot = p.pop("role_total", {})
        per = {}
        for e in ei:
            per[e["key"]] = per.get(e["key"], 0) + 1
        out.append({"feature": f.Name, "type": t, **{k: v for k, v in p.items() if k != "edges"},
                    "n_edges": len(ei),
                    "edges": [{k: e[k] for k in ("key", "key_loose", "mid", "curve", "length_mm")}
                              for e in ei],
                    "complete_keys": sorted(k for k, n in per.items() if tot.get(k) == n)})
    return out


def _match_edges(rec, cand, max_dist):
    """Pick the current edges that play the recorded roles. cand: [[edge, key, loose, mid]]
    (mid computed lazily)."""
    def mid(c):
        if c[3] is None:
            c[3] = _edge_mid(c[0])
        return c[3]
    chosen = {}
    complete = set(rec["complete_keys"])
    for c in cand:
        if c[1] in complete:
            chosen[id(c)] = c[0]
    for r in rec["edges"]:
        if r["key"] in complete:
            continue
        for strict in (True, False):
            pool = [c for c in cand if id(c) not in chosen and
                    (c[1] == r["key"] if strict else c[2] == r["key_loose"])]
            if not pool:
                continue
            c = min(pool, key=lambda c: _norm(_sub(mid(c), r["mid"])))
            if _norm(_sub(mid(c), r["mid"])) <= max_dist:
                chosen[id(c)] = c[0]
                break
    return list(chosen.values())


def _sig(e):
    """Signature of an edge that survives a new AccessSelections (objects do not)."""
    return (_edge_key(e)[0], tuple(round(x, 7) for x in _edge_mid(e)))


def _access_and_match(d, f, rec, max_dist):
    """Roll back to the feature, return (data, current edges, matched edges)."""
    _t, data = _fc_data(f)
    if data is None or not hasattr(data, "Edges") or not data.AccessSelections(d, None):
        return None, [], []
    cur = [x for x in (_cast(e, "IEdge") for e in (data.Edges or ())) if x is not None]  # missing refs come back as None
    cand = []
    for b in body_list(d):
        for e in b.GetEdges() or ():
            e = _cast(e, "IEdge")
            k = _edge_key(e)
            cand.append([e, k[0], k[1], None])
    return data, cur, _match_edges(rec, cand, max_dist)


def _modify(d, f, data, edges):
    data.Edges = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, edges)
    with quiet(check_dialogs=False):
        ok = f.ModifyDefinition(data, d, None)
    if not ok:
        data.ReleaseSelectionAccess()
    return bool(ok)


def _reapply_one(d, rec, max_dist, dry_run):
    f = feature(d, rec["feature"])
    if f is None:
        return {"feature": rec["feature"], "status": "missing feature"}
    data, cur, new = _access_and_match(d, f, rec, max_dist)
    if data is None:
        return {"feature": rec["feature"], "status": "no editable edge data (variable/face fillet)"}
    row = {"feature": rec["feature"], "before": len(cur), "after": len(new), "recorded": rec["n_edges"]}
    cur_s = sorted(_sig(e) for e in cur)
    new_s = [_sig(e) for e in new]
    if not new:
        row["status"] = "no edge found"
    elif sorted(new_s) == cur_s and len(cur) >= rec["n_edges"]:
        row["status"] = "unchanged"
    elif dry_run:
        row["status"] = "would repair"
    else:
        if _modify(d, f, data, new):
            row["status"] = "repaired"
            return row
        # Fallback: SolidWorks sometimes refuses the whole set (seen on a 4-edge chamfer
        # whose edges share vertices). Add the edges one at a time from what is there
        # now, keep each that is accepted, report the rest.
        kept = list(cur_s)
        refused = []
        for sg in new_s:
            if sg in kept:
                continue
            data, cur2, new2 = _access_and_match(d, f, rec, max_dist)
            by = {_sig(e): e for e in list(cur2) + list(new2)}
            want = [by[x] for x in kept + [sg] if x in by]
            if _modify(d, f, data, want):
                kept.append(sg)
            else:
                refused.append(sg[0])
        row["after"] = len(kept)
        row["refused_edges"] = refused
        row["status"] = "repaired" if not refused else (
            "partly repaired" if len(kept) > len(cur_s) else "modify failed")
        return row
    data.ReleaseSelectionAccess()
    return row


@_logged
def fillet_reapply(doc=None, record=None, max_dist_mm=5.0, dry_run=False, passes=2):
    """After a sketch / profile edit, give every recorded fillet and chamfer its edges
    back, matched by role (adjacent features' faces, curve kind, direction) and then
    by nearest position, never by stale IDs. Features that still have all their roles
    are left alone. If SolidWorks refuses the whole edge set, edges are added one at a
    time and the refused ones are listed. A second pass retries what failed (a fillet
    on a chamfer's faces can only be matched once the chamfer is back).
    Returns [{feature, before, after, recorded, status, refused_edges?}] where status
    is 'unchanged', 'repaired', 'partly repaired', 'missing feature', 'no edge found'
    or 'modify failed'. Check afterwards with inventory_diff(inventory before the edit,
    inventory()) and part_check()."""
    H = _H()
    d = H._doc(doc)
    rows = {}
    todo = list(record or [])
    for _p in range(max(1, passes)):
        for rec in todo:
            try:
                rows[rec["feature"]] = _reapply_one(d, rec, max_dist_mm * 1e-3, dry_run)
            except Exception as ex:
                rows[rec["feature"]] = {"feature": rec["feature"], "status": f"error: {ex}"}
        todo = [r for r in todo if rows[r["feature"]]["status"]
                not in ("unchanged", "repaired", "would repair", "missing feature")]
        if not todo or dry_run:
            break
    if not dry_run:
        with quiet(check_dialogs=False):
            d.ForceRebuild3(False)
    return [rows[r["feature"]] for r in (record or [])]


# ================================================================ outputs
@_logged
def export_step(doc, path, ap214=True):
    """Save a copy as STEP (AP214 by default). The open document keeps its own path.
    Returns {ok, errors, warnings, path, kb}."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    H.swApp.SetUserPreferenceIntegerValue(H.C.swStepAP, 214 if ap214 else 203)
    ext = _cast(d.Extension, "IModelDocExtension")
    r = ext.SaveAs3(path, H.C.swSaveAsCurrentVersion,
                    H.C.swSaveAsOptions_Silent | H.C.swSaveAsOptions_Copy, None, None, 0, 0)
    ok, err, warn = r if isinstance(r, tuple) else (r, 0, 0)
    return {"ok": bool(ok) and os.path.exists(path), "errors": err, "warnings": warn,
            "path": path, "kb": round(os.path.getsize(path) / 1024, 1) if os.path.exists(path) else None}
