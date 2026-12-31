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
friction.
"""

import datetime as _dt
import difflib
import functools
import json
import math
import os
import re
import shutil
import sys
import tempfile
import time
import zipfile
from contextlib import contextmanager

import pythoncom
from win32com.client import VARIANT

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in sys.path:
    sys.path.insert(0, _here)
import sw_guard  # noqa: E402
import sw_hidden  # noqa: E402
import sw_version  # noqa: E402
import swmcp_core  # noqa: E402
from sw_version import allow_upgrade  # noqa: E402

__all__ = [
    # namespace conveniences (avoid NameError in scripts)
    "math", "os", "time", "re",
    # session
    "open_doc", "opened", "open_windows", "activate", "close_doc", "close_own", "show", "feature", "ftype", "body_list",
    "dim_input_off", "quiet", "dialogs", "rebuild", "copy_to_scratch", "backup_zip", "save_verified", "timed_log",
    "watch_places", "places_moved", "save_watched", "PlaceMoved",
    "save_state", "allow_upgrade",
    # checks
    "part_check", "asm_check", "snapshot_all", "nothing_moved",
    # inventory and manufacturability
    "inventory", "inventory_diff", "flat_mill_check",
    # fillets and chamfers that survive an edit
    "fillet_record", "fillet_reapply",
    # geometry
    "edge_info", "face_info", "find_edges", "find_faces",
    # outputs
    "export_step", "check_older_version", "save_as_older",
    # agent upgrade 2026-12 (from 5,457 logged calls): lookups, measures, sweeps, results
    "comp", "comps", "dim", "set_dim", "mass", "bodies", "interference", "clearance",
    "clearances", "sweep", "rotate_about", "reload", "rename", "report",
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
         3006: "spline", 3008: "constparam", 3009: "trimmed"}


def _H():
    """The sw_helpers module (bound to swApp / cast / C by the server for each script)."""
    return sys.modules["sw_helpers"]


def _cast(o, name):
    return _H().cast(o, name)


def _log(fn, s, ok, err=None):
    try:
        os.makedirs(os.path.dirname(LOG_PATH), exist_ok=True)
        row = {"t": _dt.datetime.now().isoformat(timespec="seconds"), "fn": fn, "s": round(s, 3), "ok": ok}
        if err is not None:  # exception type and start of the message (asm_check failures were unexplained)
            row["err"] = f"{type(err).__name__}: {str(err)[:160]}"
        with open(LOG_PATH, "a", encoding="utf8", newline="\n") as fh:
            fh.write(json.dumps(row) + "\n")
    except OSError:
        pass


def _logged(fn):
    @functools.wraps(fn)
    def w(*a, **k):
        t = time.perf_counter()
        ok = False
        err = None
        try:
            # every toolbox call runs with the What's Wrong / Modify pop-ups off: a
            # rebuild triggered by ModifyDefinition or ReleaseSelectionAccess on a part
            # with errors opens a What's Wrong window otherwise (seen 12-03)
            with quiet(check_dialogs=False):
                r = fn(*a, **k)
            ok = True
            return r
        except Exception as ex:
            err = ex
            raise
        finally:
            _log(fn.__name__, time.perf_counter() - t, ok, err)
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
    Returns IModelDoc2. Raises with the decoded swFileLoadError_e on failure, and when
    the document is already open in another configuration than `config`.
    readonly=True opens read-only (safe for scans of live project files; no effect on a
    document that is already open)."""
    H = _H()
    if sw_guard.readonly():
        readonly = True  # read-only server: never open a CAD file for writing
    ext = os.path.splitext(path)[1].lower()
    if ext not in _DOC_TYPES:
        raise ValueError(f"unknown document type: {path}")
    d = H.swApp.GetOpenDocumentByName(path)
    if d is not None:
        d = _cast(d, "IModelDoc2")
        now = d.GetActiveConfiguration().Name if config else ""
        if now.lower() != config.lower():
            raise RuntimeError(f"{d.GetTitle()} is already open in configuration '{now}', not '{config}': "
                               f"d.ShowConfiguration2('{config}') switches it")
        return d
    opts = (H.C.swOpenDocOptions_Silent if silent else 0) | \
           (H.C.swOpenDocOptions_ReadOnly if readonly else 0)
    with quiet(check_dialogs=False):  # opening a part with errors can show What's Wrong
        r = H.swApp.OpenDoc6(path, _DOC_TYPES[ext], opts, config, 0, 0)
    doc, err, warn = (r[0], r[1], r[2]) if isinstance(r, tuple) else (r, 0, 0)
    if doc is None:
        other = ""
        if err == 65536:  # swFileWithSameTitleAlreadyOpen: say which file is in the way
            t = os.path.basename(path).lower()
            other = "; already open: " + str([p for p in (x.GetPathName() for x in H.docs())
                                              if os.path.basename(p).lower() == t])
        raise RuntimeError(f"OpenDoc6 failed for {path}: error {err} "
                           f"({H.enum_name('swFileLoadError_e', err)}), warning {warn}{other}")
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
    warning is printed, except when only the opening converted an older file): save inside
    the block with save_verified(d) if they matter.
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
            kind, why = sw_hidden.unsaved(d)
            if kind == sw_version.EDITED:
                print(f"WARNING: closing {d.GetTitle()} with unsaved changes (discarded)")
            elif kind == sw_version.UNKNOWN:
                print(f"WARNING: closing {d.GetTitle()} without saving: {why}")
            elif kind == sw_version.CONVERTED:
                print(f"note: {d.GetTitle()} closed without saving: {why} (not checked: {sw_version.NOT_SEEN})")
            H.swApp.CloseDoc(d.GetTitle())


def _same_title(title, path, name):
    """`name` means this document: its file name or its title, with or without the extension; a drawing's title also
    carries the sheet ("Arm - Sheet1"). Never a mere beginning: "Arm" is not "Arm cover"."""
    def cut(s):
        root, ext = os.path.splitext(s)
        return root if ext in _DOC_TYPES else s
    t, f, n = title.lower(), os.path.basename(path or "").lower(), name.lower()
    if n in (t, f) or (n == cut(n) and n in (cut(t), cut(f))) or (t == cut(t) and t == cut(n) and not f):
        return True
    return not f and t.startswith(cut(n) + " - ")


@_logged
def activate(doc_or_title):
    """Make a document the active one. Takes an IModelDoc2, a title ("Top.SLDASM" or "Top")
    or a path. Returns the activated IModelDoc2 (ActivateDoc3 itself returns a tuple).
    Raises when no open document, or more than one, has that name."""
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
        titles = [dd.GetTitle() for dd in H.docs() if _same_title(dd.GetTitle(), dd.GetPathName(), name)]
        if len(titles) > 1:
            raise LookupError(f"'{name}' is ambiguous: {titles}; give the full title or the path")
        if titles:
            r = H.swApp.ActivateDoc3(titles[0], False, H.C.swDontRebuildActiveDoc, 0)
            d = r[0] if isinstance(r, tuple) else r
    if d is None:
        raise RuntimeError(f"could not activate {name}")
    return _cast(d, "IModelDoc2")


@_logged
def close_doc(doc, only_if_clean=True):
    """Close a document. only_if_clean=True refuses to close one with unsaved changes
    (returns False) instead of silently discarding them. A document from an older SolidWorks
    reads as unsaved from the start: it is closed when nothing but that conversion is found
    in it, and kept, with the reason printed, when a real edit cannot be ruled out."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    if only_if_clean:
        kind, why = sw_hidden.unsaved(d)
        if kind == sw_version.UNKNOWN:
            print(f"close_doc: {d.GetTitle()} kept open: {why}. close_doc(d, only_if_clean=False) drops it.")
        if kind not in (sw_version.CLEAN, sw_version.CONVERTED):
            return False
        if kind == sw_version.CONVERTED:
            print(f"note: {d.GetTitle()} closed without saving: {why} (not checked: {sw_version.NOT_SEEN})")
    H.swApp.CloseDoc(d.GetTitle())
    return True


def save_state(doc=None):
    """What a save or a close of this document means -> {dirty, converted, real_edit, why, would_upgrade}.
    converted: made in an older SolidWorks and only converted in memory; GetSaveFlag is True for that reason alone.
    real_edit: True, False, or None when an edit cannot be told from the conversion (`why` says so).
    would_upgrade: files that a save would write in this version's format, which the older SolidWorks
    can then not open: save_verified refuses it without upgrade=True."""
    d = _H()._doc(doc)
    kind, why = sw_hidden.unsaved(d)
    return {"dirty": bool(d.GetSaveFlag()), "converted": sw_version.converted(d),
            "real_edit": {sw_version.EDITED: True, sw_version.UNKNOWN: None}.get(kind, False), "why": why,
            "would_upgrade": sw_version.would_upgrade(d)}


@_logged
def close_own(discard=False):
    """Close every document scripts opened in this SolidWorks, never another one (it may be the user's). One with
    unsaved changes is left, unless discard=True (nothing is saved). -> {closed, left_unsaved, not_ours}.
    Documents from an older SolidWorks read as unsaved from the start: they are closed too (listed in `converted`) when
    nothing but that conversion is found in them, and left with a reason (`why_left`) when an edit cannot be ruled out.
    `not_checked` lists what a script can have changed directly without that being noticed."""
    H = _H()
    return sw_hidden.close_own(H.swApp, H.cast, discard)


@_logged
def show(doc):
    """Put a document (scripts open files without a window) in a window and leave it there, for the user."""
    H = _H()
    d = _cast(doc, "IModelDoc2")
    sw_hidden.show(H.swApp, H.cast, d)
    return d.GetTitle()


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


_IGNORED_WINDOW_CLASSES = swmcp_core.IGNORED_WINDOW_CLASSES  # kept for old imports


class Dialog(tuple):
    """One dialog: unpacks like the old (hwnd, class, title) tuple, and has
    .hwnd .cls .title .modal (modal = the main frame is disabled, a click is awaited)."""
    def __new__(cls, hwnd, klass, title, modal):
        t = tuple.__new__(cls, (hwnd, klass, title))
        t.hwnd, t.cls, t.title, t.modal = hwnd, klass, title, modal
        return t

    def __repr__(self):
        return f"({self.hwnd}, {self.cls!r}, {self.title!r}, modal={self.modal})"


def _windows_of_sw():
    import win32gui
    import win32process
    H = _H()
    main = _cast(H.swApp.Frame(), "IFrame").GetHWnd()
    _t, pid = win32process.GetWindowThreadProcessId(main)
    wins = []

    def cb(w, _x):
        if w != main and win32gui.IsWindowVisible(w) and win32process.GetWindowThreadProcessId(w)[1] == pid:
            try:
                owner = win32gui.GetWindow(w, 4)  # GW_OWNER
            except Exception:  # noqa: BLE001
                owner = 0
            wins.append({"hwnd": w, "cls": win32gui.GetClassName(w),
                         "title": win32gui.GetWindowText(w), "owner": owner})
    win32gui.EnumWindows(cb, None)
    return wins, main, bool(win32gui.IsWindowEnabled(main))


def dialogs(modal_only=False):
    """Dialogs of the SolidWorks process ('What's Wrong', 'Modify', save prompts...):
    [(hwnd, class, title)] items that also carry .modal. Notification balloons
    (swBalloonTip), the welcome screen and window shadows are not dialogs (they caused
    47 false refusals). Empty list = nothing waits for a click. A modal item means the
    next API call may hang: report it, do not click blindly."""
    wins, main, enabled = _windows_of_sw()
    out = [Dialog(d["hwnd"], d["class"], d["title"], d["modal"])
           for d in swmcp_core.classify_windows(wins, main, enabled)]
    return [d for d in out if d.modal] if modal_only else out


@contextmanager
def quiet(check_dialogs=True):
    """with quiet(): rebuild / edit ...
    Turns off the two preferences that open modal windows during scripted work and
    restores them afterwards:
      swShowErrorsEveryRebuild (77): a rebuild with errors opens a 'What's Wrong' window
        (one per rebuild: they stack; Gabriel closed two by hand on 12-03),
      swInputDimValOnCreate (10): a new dimension opens the 'Modify' box.
    Raises RuntimeError before the block if a MODAL dialog is already open (a
    non-modal one only prints a warning), and warns if one is open after it. Read
    errors with whats_wrong() instead."""
    H = _H()
    if check_dialogs:
        pre = dialogs()
        if any(d.modal for d in pre):
            raise RuntimeError(f"SolidWorks has an open dialog, refusing to continue: {pre}")
        if pre:
            print(f"WARNING: non-modal SolidWorks window open: {pre}")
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
def copy_to_scratch(paths, dest_dir=None, prefix="scr_"):
    """Copy CAD files to a scratch folder under new names (SolidWorks cannot open two
    documents with the same file name, so a copy of an open part must be renamed).
    dest_dir defaults to $SWMCP_SCRATCH_DIR, else <temp>/swmcp_scratch.
    Returns the new paths. Copies are made writable."""
    if isinstance(paths, str):
        paths = [paths]
    dest_dir = dest_dir or os.environ.get("SWMCP_SCRATCH_DIR") or os.path.join(tempfile.gettempdir(), "swmcp_scratch")
    os.makedirs(dest_dir, exist_ok=True)
    out = []
    for p in paths:
        q = os.path.join(dest_dir, prefix + os.path.basename(p))
        sw_guard.check_write(q, "copy_to_scratch")  # a copy never lands in a denied folder
        shutil.copy2(p, q)
        os.chmod(q, 0o666)
        out.append(q)
    return out


@_logged
def backup_zip(src_dir, zip_path, exts=(".sldprt", ".sldasm", ".slddrw", ".sldmat"),
               skip_dirs=("_backups", "_archive", "_archive_run1")):
    """Zip every CAD file under src_dir (lock files ~$* skipped). Returns
    {zip, files, mb}. Refuses to overwrite an existing zip."""
    sw_guard.refuse_if_readonly("backup_zip")
    sw_guard.check_write(zip_path, "backup_zip")
    if os.path.exists(zip_path):
        raise FileExistsError(zip_path)
    n, part = 0, zip_path + ".part"  # a copy that stops half-way must not look like a backup
    try:
        with zipfile.ZipFile(part, "w", zipfile.ZIP_DEFLATED) as z:
            for root, dirs, files in os.walk(src_dir):
                dirs[:] = [x for x in dirs if x not in skip_dirs]
                for f in files:
                    if f.startswith("~$") or os.path.splitext(f)[1].lower() not in exts:
                        continue
                    full = os.path.join(root, f)
                    z.write(full, os.path.relpath(full, src_dir))
                    n += 1
        os.rename(part, zip_path)
    finally:
        if os.path.exists(part):
            os.remove(part)
    return {"zip": zip_path, "files": n, "mb": round(os.path.getsize(zip_path) / 1e6, 1)}


@_logged
def save_verified(doc, upgrade=False):
    """Save3 silently, then check the file on disk was written and nothing is left dirty.
    Returns {ok, errors, warnings, mtime_changed, dirty}. Raises UpgradeRefused, before anything is
    written, when the file (or one the assembly or drawing uses) was made in an older SolidWorks: that
    SolidWorks could not open it any more. upgrade=True goes ahead, only if the user wants it."""
    sw_guard.check_model_write(_cast(doc, "IModelDoc2").GetPathName(), "save_verified")
    H = _H()
    d = _cast(doc, "IModelDoc2")
    path = d.GetPathName()
    if not upgrade:
        sw_version.check_save(d, "save_verified")
    m0 = os.path.getmtime(path) if path and os.path.exists(path) else None
    with allow_upgrade():       # checked just above, or asked for
        ok, err, warn = d.Save3(H.C.swSaveAsOptions_Silent, 0, 0)
    m1 = os.path.getmtime(path) if path and os.path.exists(path) else None
    dirty = bool(d.GetSaveFlag())
    return {"ok": bool(ok) and not err and not (dirty and m0 == m1), "errors": err, "warnings": warn,
            "mtime_changed": m0 != m1, "dirty": dirty}


class PlaceMoved(RuntimeError):
    """A watched component is not where it was (save_watched)."""


@_logged
def watch_places(asm=None, names=()):
    """Places of the named components in every configuration: {config: {Name2: 12 floats}}.
    names as in comp(). Rebuilds with EditRebuild3 (snapshot_all uses ForceRebuild3, which can
    itself move an under-defined mechanism). LookupError if one is missing or suppressed in a
    configuration. The configuration that was active is active again at the end."""
    H = _H()
    _a, d = H._asm(asm)
    names = [names] if isinstance(names, str) else list(names)
    if not names:
        raise ValueError("watch_places: name the components to watch, e.g. ['Arm-1', 'Sub-1/Lever-1']")
    names = [comp(d, n).Name2 for n in names]

    def active():
        return _cast(d.GetActiveConfiguration(), "IConfiguration").Name

    def go(cfg):
        if active() != cfg:
            d.ShowConfiguration2(cfg)
            d.EditRebuild3()
            if active() != cfg:
                raise RuntimeError(f"configuration '{cfg}' could not be activated (active: '{active()}')")

    cur, out = active(), {}
    try:
        for cfg in [cur, *(n for n in d.GetConfigurationNames() if n != cur)]:
            go(cfg)
            out[cfg] = {c.Name2: tuple(float(v) for v in _transform(c)[:12])
                        for c in H.components(d) if c.Name2 in names and c.GetSuppression2() != 0}
            missing = [n for n in names if n not in out[cfg]]
            if missing:
                raise LookupError(f"configuration '{cfg}': watched component missing or suppressed: {missing}")
    finally:
        go(cur)
    return out


def places_moved(before, after, tol_mm=1e-3, tol_deg=1e-3):
    """Compare two watch_places() results: one line per component that stands elsewhere, with the
    distance and the turn. [] = nothing moved. NaN, and anything in only one reading, count as moved."""
    out = [f"configuration '{c}': only in one of the two readings" for c in sorted(set(before) ^ set(after))]
    for cfg in sorted(set(before) & set(after)):
        b, a = before[cfg], after[cfg]
        for n in sorted(set(b) | set(a)):
            if n not in b or n not in a:
                out.append(f"{cfg}, {n}: only in one of the two readings")
                continue
            mm = math.dist(b[n][9:12], a[n][9:12]) * 1e3
            half = math.sqrt(sum((p - q) ** 2 for p, q in zip(b[n][:9], a[n][:9])) / 8)  # sin(turn / 2)
            deg = math.degrees(2 * math.asin(min(half, 1.0)))
            if not (mm <= tol_mm and deg <= tol_deg):  # written so that a NaN counts as moved
                out.append(f"{cfg}, {n}: {mm:.4f} mm, {deg:.4f} deg")
    return out


@_logged
def save_watched(doc, names, ref=None, tol_mm=1e-3, tol_deg=1e-3, upgrade=False):
    """save_verified for an assembly whose mates have more than one solution (angle mates, ...):
    a rebuild, a configuration change or the save can jump a part to another one without any error.
        ref = watch_places(asm, names)      # BEFORE the first edit; again after a move that is meant
        ... edit ...
        save_watched(asm, names, ref)
    Raises PlaceMoved before writing ("NOT SAVED") if a component left ref in any configuration, and
    after writing ("SAVED, BUT") if the save moved one: put the backup back. Without ref only the save
    itself is watched. Returns save_verified's dict (its `dirty` is read right after the save: the
    check that follows switches configurations and can mark the document modified) + watched.
    upgrade: as in save_verified."""
    sw_guard.check_model_write(_cast(doc, "IModelDoc2").GetPathName(), "save_watched")
    if not upgrade:
        sw_version.check_save(_cast(doc, "IModelDoc2"), "save_watched")
    before = watch_places(doc, names)
    bad = places_moved(ref, before, tol_mm, tol_deg) if ref is not None else []
    if bad:
        raise PlaceMoved("NOT SAVED, a watched component is not where it was: " + "; ".join(bad))
    r = save_verified(doc, upgrade)
    if not r["ok"]:
        raise RuntimeError(f"save failed: {r}")
    try:
        bad = places_moved(before, watch_places(doc, names), tol_mm, tol_deg)
    except Exception as ex:
        raise PlaceMoved(f"SAVED, BUT the places could not be read again, check the file: {ex}") from ex
    if bad:
        raise PlaceMoved("SAVED, BUT a watched component moved, put the file back from the backup: " + "; ".join(bad))
    return {**r, "watched": {"components": list(next(iter(before.values()))), "configs": list(before)}}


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
    """Calibrate FaceInSurfaceSense on this body. On the install it was built on, False means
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
    if not dry_run:
        sw_guard.refuse_if_readonly("fillet_reapply")
    H = _H()
    d = H._doc(doc)
    if not dry_run:
        sw_version.note_edited(d, "fillet_reapply")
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
    sw_guard.check_model_write(path, "export_step")
    H = _H()
    d = _cast(doc, "IModelDoc2")
    ext = _cast(d.Extension, "IModelDocExtension")
    was = H.swApp.GetUserPreferenceIntegerValue(H.C.swStepAP)  # the user's own export setting
    H.swApp.SetUserPreferenceIntegerValue(H.C.swStepAP, 214 if ap214 else 203)
    try:
        r = ext.SaveAs3(path, H.C.swSaveAsCurrentVersion,
                        H.C.swSaveAsOptions_Silent | H.C.swSaveAsOptions_Copy, None, None, 0, 0)
    finally:
        H.swApp.SetUserPreferenceIntegerValue(H.C.swStepAP, was)
    ok, err, warn = r if isinstance(r, tuple) else (r, 0, 0)
    return {"ok": bool(ok) and os.path.exists(path), "errors": err, "warnings": warn,
            "path": path, "kb": round(os.path.getsize(path) / 1024, 1) if os.path.exists(path) else None}


def _year():
    return 1992 + int(str(_H().swApp.RevisionNumber()).split(".")[0])  # 33 = 2025


@_logged
def check_older_version(doc=None, version=2025):
    """Can this document be saved for an older SolidWorks (version = a year, one or two before
    the running one)? Writes nothing and shows no dialog. Needs SolidWorks 2026 SP3 or later.
    -> {ok, result, version, incompatibilities, warnings}, each [{message, action, object}]:
    incompatibilities stop the save, warnings say what is lost."""
    H = _H()
    d = H._doc(doc)
    ext = _cast(d.Extension, "IModelDocExtension")
    if not hasattr(ext, "CheckVersionCompatibility"):
        raise RuntimeError("check_older_version needs SolidWorks 2026 SP3 or later (IModelDocExtension.CheckVersionCompatibility); "
                           f"this one is {_year()}")
    back = _year() - int(version)
    if back not in (1, 2):
        raise ValueError(f"version {version}: SolidWorks {_year()} checks {_year() - 1} or {_year() - 2} only")
    st, bad, warn = ext.CheckVersionCompatibility(back, 2, None, None)[:3]  # swSaveToVersion_e, 2 = NeverShow

    def rows(items):
        out = []
        for i in items or ():
            i = _cast(i, "IVersionCompatibilityItem")
            o = i.IncompatibleObject
            out.append({"message": i.Message, "action": i.Action, "object": str(getattr(o, "Name", None) or "") or None})
        return out
    bad = rows(bad)
    return {"ok": st == 0 and not bad, "result": H.enum_name("swVersionCompatibilityResult_e", st), "version": int(version),
            "incompatibilities": bad, "warnings": rows(warn)}


@_logged
def save_as_older(doc, path, version=2025):
    """Write a COPY of the document as a file an older SolidWorks can open (version = its year). The open document and
    its file do not change. Only new files: FileExistsError, before anything is written, when one is already there.
    An assembly or a drawing needs its parts in the old format too: each is written as a new file "<name>_<year>" in the
    folder of `path`, and the copy uses those, not the originals (parts inside the assembly file stay inside it).
    Try check_older_version first where it exists. -> {ok, path, version, saved_version, errors, warnings,
    references: [{from, to, written}]}. ok: every file was written and `path` reads back as that version."""
    H = _H()
    d = H._doc(doc)
    path, code = os.path.abspath(path), 18000 + 1000 * (int(version) - 2025)  # as in ISldWorks.VersionHistory
    if int(version) >= _year():
        raise ValueError(f"version {version} is not older than this SolidWorks ({_year()})")
    title, ext = os.path.splitext(os.path.basename(d.GetPathName()))
    if not title:
        raise ValueError(f"{d.GetTitle()} was never saved: save it first")
    if os.path.splitext(path)[1].lower() != ext.lower():
        raise ValueError(f"{path} must end in {ext}")
    folder = os.path.dirname(path)
    x = _cast(d.Extension, "IModelDocExtension")
    adv = _cast(x.GetAdvancedSaveAsOptions(1 | 2 | 4), "IAdvancedSaveAsOptions")  # virtual, Toolbox and broken references too
    adv.SaveAllAsCopy = True
    adv.SaveAsPreviousVersion = code
    _ids, was, was_in = adv.GetItemsNameAndPath()
    adv.SetPrefixSuffixToAll("", f"_{int(version)}")
    ids, names, dirs = (list(v or ()) for v in adv.GetItemsNameAndPath())
    low = [n.lower() for n in was or ()]                       # a part and its drawing often share the name: whole name first
    top = [i for i, n in enumerate(low) if n == (title + ext).lower()] or [i for i, n in enumerate(low) if n == title.lower()]
    if len(top) != 1:
        raise RuntimeError(f"save_as_older: {title + ext} is named {len(top)} times in the list of files SolidWorks would "
                           f"write, so they cannot be told apart; nothing was written. The list: {list(was or ())}")
    top = top[0]
    # GetItemsNameAndPath may give a translated placeholder for the folder: the real files come from the document
    # (not IModelDocExtension.GetDependencies: see swmcp_core.crash_risk)
    deps = list(H.swApp.GetDocumentDependencies2(d.GetPathName(), True, True, False) or ())
    real = {os.path.basename(f).lower(): f for f in deps[1::2]}
    refs, targets = [], [path]
    for i, n in enumerate(names):
        if i == top:
            names[i], dirs[i] = os.path.basename(path), folder
        elif "^" in n:                      # a virtual component: no file of its own, left out below
            names[i] = None
        else:
            n = n if os.path.splitext(n)[1].lower() in _DOC_TYPES else n + os.path.splitext(was[i])[1]
            names[i], dirs[i] = n, folder
            targets.append(os.path.join(folder, n))
            refs.append({"from": real.get(was[i].lower()) or os.path.join(was_in[i] or "", was[i]), "to": targets[-1]})
    for p in targets:
        sw_guard.check_model_write(p, "save_as_older")
    low = [p.lower() for p in targets]
    twice = sorted({p for p in targets if low.count(p.lower()) > 1})
    if twice:
        raise ValueError(f"two references would get the same file: {twice}")
    there = [p for p in targets if os.path.exists(p)]
    if there:
        raise FileExistsError(f"save_as_older writes new files only; already there: {there}")
    if ids:
        ids, names, dirs = zip(*(row for row in zip(ids, names, dirs) if row[1]))  # None would arrive as the text "None"
        st = adv.ModifyItemsNameAndPath(_array(pythoncom.VT_I4, ids), _array(pythoncom.VT_BSTR, names),
                                        _array(pythoncom.VT_BSTR, dirs))
        if st:
            raise RuntimeError(f"SolidWorks refused the new names: {H.enum_name('swSaveItemsPathError_e', st)}; nothing was written")
    ok, err, warn = x.SaveAs3(path, 0, 1 | 2, None, adv, 0, 0)[:3]  # silent | copy
    for r in refs:
        r["written"] = os.path.exists(r["to"])
    got = sw_version.file_year(path) if os.path.exists(path) else None
    return {"ok": bool(ok) and got is not None and got <= int(version) and all(r["written"] for r in refs), "path": path,
            "version": int(version), "saved_version": got, "errors": err, "warnings": warn, "references": refs}


# ================================================================ agent upgrade (2026-12)
# From 5,457 logged agent calls (12-03..12-21). Each helper replaces an idiom that
# agents rewrote by hand (count of scripts in brackets) and that often failed. They
# return plain dicts in mm / mm3 / g / deg (key suffix says which), and raise
# LookupError with the closest names when something is not found, never return None
# silently. Nothing here saves a file.

def _closest(name, names, n=3):
    names = [x for x in names if x]
    hits = difflib.get_close_matches(name, names, n=n, cutoff=0.4)
    if not hits:
        low = name.lower()
        hits = [x for x in names if low in x.lower()][:n]
    return hits


def _not_found(what, name, names):
    near = _closest(name, list(names))
    return LookupError(f"{what} '{name}' not found; closest: {', '.join(near) if near else '(none)'} "
                       f"(of {len(list(names))})")


def _r(x, k=1e3, nd=4):
    return None if x is None else round(float(x) * k, nd)


def _pt_mm(p):
    return tuple(round(float(v) * 1e3, 4) for v in p)


def comps(asm=None, pattern=None, top_only=False, resolved_only=False):
    """Components of the active (or given) assembly whose Name2 matches `pattern`, a regex
    or a glob like "Bolt*" (case-insensitive, searched anywhere; None or "*" = all):
    comps("Bolt"), comps(asm, "Bolt"), comps("*"). [IComponent2]"""
    if isinstance(asm, str):            # comps("Bolt"): the usual way to call it (21 failures, 12-22..12-27)
        asm, pattern = (pattern if pattern is not None and not isinstance(pattern, str) else None), asm
    H = _H()
    rx = None
    if pattern and pattern != "*":
        try:
            rx = re.compile(pattern, re.I)
        except re.error:                # a glob that is no regex: "*rigger*"
            rx = re.compile(".*".join(re.escape(x) for x in pattern.split("*")), re.I)
    out = []
    for c in H.components(asm, top_only):
        if rx and not rx.search(c.Name2 or ""):
            continue
        if resolved_only and c.GetSuppression2() not in (2, 3):
            continue
        out.append(c)
    return out


def _comp_by_name(asm, key):
    """The component of that exact full name, asked for directly (2027), or None: not there, not this version, or
    SolidWorks found another one than named (then the caller's own search decides, and can say 'ambiguous')."""
    if not re.search(r"-\d+$", key):
        return None
    a, _d = _H()._asm(asm)
    if not hasattr(a, "GetComponentByName2"):
        return None
    try:
        c = _cast(a.GetComponentByName2(key, False), "IComponent2")
        return c if c is not None and c.Name2 == key else None
    except Exception:  # noqa: BLE001
        return None


def comp(name_or_asm=None, name=None):
    """One component by name: comp("Tensioner-1"), comp("A. Slider-1/FrontLock-1"),
    comp(asm, "FrontLock-1"), or comp("FrontLock") when there is one instance.
    Order: exact Name2, then the last path segment(s), case-insensitive, then the
    unique instance '<name>-<n>'. Raises LookupError with the closest names, or with
    the candidates when the name is ambiguous. [379 scripts matched Name2 by hand]"""
    if name is None:
        name, asm = name_or_asm, None
    else:
        asm = name_or_asm
    if not isinstance(name, str):
        return _cast(name, "IComponent2")
    H = _H()
    key = name.replace("\\", "/")
    found = _comp_by_name(asm, key)
    if found is not None:
        return found
    allc = H.components(asm)
    names = [c.Name2 or "" for c in allc]
    low = key.lower()
    tests = (
        lambda n: n == key,
        lambda n: n.endswith("/" + key),
        lambda n: n.lower() == low,
        lambda n: n.lower().endswith("/" + low),
        lambda n: re.fullmatch(re.escape(low) + r"-\d+", n.lower().split("/")[-1]) is not None,
    )
    for t in tests:
        hits = [c for c, n in zip(allc, names) if t(n)]
        if len(hits) == 1:
            return hits[0]
        if len(hits) > 1:
            raise LookupError(f"component '{name}' is ambiguous: {[c.Name2 for c in hits][:8]}; "
                              "give the full path 'Sub-1/Part-1'")
    raise _not_found("component", name, names)


def _dims_of(d):
    """Full names of every dimension of a document (for 'closest' messages)."""
    H = _H()
    out = []
    for f in H.features(d, sub=True):
        try:
            dd = f.GetFirstDisplayDimension()
            while dd is not None:
                dm = _cast(_cast(dd, "IDisplayDimension").GetDimension(), "IDimension")
                if dm is not None:
                    out.append(dm.FullName.split("@")[0] + "@" + f.Name)
                dd = f.GetNextDisplayDimension(dd)
        except Exception:  # noqa: BLE001 - names are only a hint
            continue
    return out


def _dim_obj(d, name):
    dm = _cast(d.Parameter(name), "IDimension")
    if dm is None:
        raise _not_found("dimension", name, _dims_of(d))
    return dm


def _dim_read(dm, name):
    angular = dm.GetType() == 1  # swDimensionParamTypeDoubleAngular
    v = dm.SystemValue
    r = {"name": name, "full_name": dm.FullName,
         "driven": dm.DrivenState == 1, "read_only": bool(dm.ReadOnly)}
    if angular:
        r["value_deg"] = round(math.degrees(v), 6)
    else:
        r["value_mm"] = round(v * 1e3, 6)
    return r


def dim(doc=None, name=None):
    """Read a dimension: dim(d, "D1@Sketch1") ->
    {name, full_name, value_mm | value_deg, driven, read_only}. Raises LookupError with
    the closest names. [355 scripts handled dimensions by hand]"""
    if name is None and isinstance(doc, str):
        doc, name = None, doc
    H = _H()
    d = H._doc(doc)
    return _dim_read(_dim_obj(d, name), name)


def _array(kind, values):
    """A typed array. Some members take a plain list without an error and then answer None or fail (seen on 2027)."""
    return VARIANT(pythoncom.VT_ARRAY | kind, list(values))


def _set_value(dm, name, value, which, names=None):
    """SetSystemValue3, raising with SolidWorks' reason when it refuses the value (names: the configurations of which=3)."""
    names = None if names is None else _array(pythoncom.VT_BSTR, names)
    st = dm.SetSystemValue3(float(value), which, names)
    if st:
        raise RuntimeError(f"SolidWorks refused the value for {name}: "
                           f"{_H().enum_name('swSetValueReturnStatus_e', st)} (status {st})")


def _dim_owner(d, dm, name):
    """The document a dimension belongs to: "D1@Sketch1@Part-1" of an assembly is one of the part's, and has a value in
    each configuration of the part, not of the assembly."""
    if d.GetType() == 1:
        return d
    model = dm.FullName.split("@")[-1]                          # "D1@Sketch1@Part4.Part"
    stem, _, kind = model.rpartition(".")
    for x in [d, *_H().docs()]:
        p = x.GetPathName()
        if (os.path.splitext(os.path.basename(p))[0] or x.GetTitle()).lower() == stem.lower() \
                and x.GetType() == {"part": 1, "assembly": 2, "drawing": 3}.get(kind.lower()):
            return x
    raise RuntimeError(f"{name} belongs to {model}, which is not among the open documents; nothing was changed. "
                       "Open that document and set the dimension there.")


def _note_dim_edited(d, dm, name, what):
    sw_version.note_edited(d, what)
    try:
        sw_version.note_edited(_dim_owner(d, dm, name), what)
    except Exception:  # noqa: BLE001 - its document is not known: the edit itself goes on
        pass


def _values_by_config(d, dm, name):
    """{configuration: value} of a dimension, in SI units. d: the document that holds it."""
    out = {}
    for c in d.GetConfigurationNames() or ():
        v = dm.GetSystemValue3(3, _array(pythoncom.VT_BSTR, [c]))  # swSetValue_InSpecificConfigurations
        v = v[0] if isinstance(v, (tuple, list)) and v else v
        if not isinstance(v, (int, float)):
            raise RuntimeError(f"{name}: its value in configuration {c} could not be read, so it could not be put back "
                               "either; nothing was changed. For a dimension of a component, open that part and set it there.")
        out[c] = v
    return _shared_value(out)


def _shared_value(values):
    """One value shared by every configuration reads as that value in the active one and 0 in the others (seen live in
    SolidWorks 2027): putting those zeros back would be wrong. As soon as one configuration differs, each reads its own."""
    set_ones = [v for v in values.values() if v]
    return dict.fromkeys(values, set_ones[0]) if len(set_ones) == 1 else values


def _err_set(d):
    H = _H()
    return {(e["fonction"], e["code"]) for e in H.whats_wrong(d)}


@_logged
def set_dim(doc=None, name=None, value_mm=None, value_deg=None, value=None, all_configs=False,
            rebuild=True, revert_on_error=True):
    """Set a dimension in this configuration (all_configs=True: all; for a dimension
    of a component, "D1@Sketch1@Part-1", those of the part), rebuild with
    EditRebuild3 (never ForceRebuild3, which re-solves flexible subassemblies) inside
    quiet(), and compare What's Wrong before and after. If the rebuild adds errors and
    revert_on_error, the old value is put back (all_configs: each configuration's own)
    and RuntimeError says which errors. RuntimeError too when SolidWorks refuses the
    value (driven, out of range, frozen feature...).
    value_mm / value_deg, or value in SI units (m, rad).
    Returns {name, old, new, unit, rebuild_ok, new_errors}. Nothing is saved."""
    H = _H()
    d = H._doc(doc)
    sw_guard.refuse_if_readonly("set_dim", d)
    sw_version.refuse_if_frozen(d, "set_dim")
    dm = _dim_obj(d, name)
    angular = dm.GetType() == 1
    if value is None:
        if angular:
            if value_deg is None:
                raise ValueError(f"{name} is an angle: give value_deg")
            value = math.radians(value_deg)
        else:
            if value_mm is None:
                raise ValueError(f"{name} is a length: give value_mm")
            value = value_mm * 1e-3
    old = dm.SystemValue
    own = _dim_owner(d, dm, name) if all_configs else d
    olds = _values_by_config(own, dm, name) if all_configs else None
    unit = "deg" if angular else "mm"
    conv = (lambda v: round(math.degrees(v), 6)) if angular else (lambda v: round(v * 1e3, 6))

    def put_back():
        lost = []
        for c, v in (olds or {None: old}).items():
            try:
                _set_value(dm, name, v, 3 if olds else 1, [c] if olds else None)
            except RuntimeError as ex:  # the other configurations still get theirs
                lost.append(f"{c or 'this configuration'} (was {conv(v)} {unit}): {ex}")
        if lost:
            raise RuntimeError("set_dim could NOT put the old value back in " + "; ".join(lost))
    before = _err_set(d)
    _note_dim_edited(d, dm, name, "set_dim")
    try:
        _set_value(dm, name, value, 2 if all_configs else 1)  # swSetValue_InAllConfigurations / InThisConfiguration
    except RuntimeError:
        if olds and _values_by_config(own, dm, name) != olds:  # taken in some configurations only
            put_back()
        raise
    ok = True
    if rebuild:
        with quiet(check_dialogs=False):
            ok = bool(d.EditRebuild3())
    added = sorted(_err_set(d) - before) if rebuild else []
    res = {"name": name, "old": conv(old), "new": conv(_dim_obj(d, name).SystemValue), "unit": unit,
           "status": 0, "rebuild_ok": ok, "new_errors": [{"feature": f, "code": c} for f, c in added]}
    if added and revert_on_error:
        put_back()
        with quiet(check_dialogs=False):
            d.EditRebuild3()
        back = {c: conv(v) for c, v in olds.items()} if olds else res["old"]
        raise RuntimeError(f"set_dim {name} -> {res['new']} {unit} added rebuild errors {res['new_errors']}; "
                           f"reverted to {back} {unit}. Errors left now: {H.whats_wrong(d)}")
    return res


def _resolve_target(x):
    """(kind, object): 'component' for a component or a component name, else 'doc'."""
    if isinstance(x, str):
        if os.path.splitext(x)[1].lower() in _DOC_TYPES:
            return "doc", open_doc(x, readonly=True)
        return "component", comp(x)
    if x is None:
        return "doc", _H()._doc(None)
    try:
        return "component", _cast(x, "IComponent2")
    except Exception:  # noqa: BLE001
        return "doc", _cast(x, "IModelDoc2")


def mass(x=None):
    """Mass properties of a part, an assembly or a component (object or name):
    {mass_g, volume_mm3, area_mm2, com_mm, density_kg_m3, material, frame}.
    Uses CreateMassProperty2 (CreateMassProperty reported density 1.0, so its mass was
    the volume). For a component the values are its part's, with com_mm in assembly
    coordinates (frame 'assembly'). [398 scripts called GetMassProperties by hand]"""
    H = _H()
    kind, obj = _resolve_target(x)
    c = None
    if kind == "component":
        c = obj
        d = H.comp_doc(c)
        if d is None:
            raise LookupError(f"component '{c.Name2}' has no model loaded (suppressed or lightweight): "
                              "resolve it first (c.SetSuppression2(2))")
    else:
        d = obj
    mp = _cast(_cast(d.Extension, "IModelDocExtension").CreateMassProperty2(), "IMassProperty2")
    if mp is None:
        raise RuntimeError(f"no mass properties for {d.GetTitle()} (no solid body?)")
    com = tuple(mp.CenterOfMass)[:3]
    frame = "part" if d.GetType() == 1 else "assembly"
    if c is not None:
        com = H.world_point(c, com)
        frame = "assembly"
    mat = None
    if d.GetType() == 1:
        try:
            mat = _cast(d, "IPartDoc").GetMaterialPropertyName2("", "")[0] or None
        except Exception:  # noqa: BLE001
            mat = None
    return {"title": d.GetTitle(), "mass_g": _r(mp.Mass, 1e3, 4), "volume_mm3": _r(mp.Volume, 1e9, 3),
            "area_mm2": _r(mp.SurfaceArea, 1e6, 3), "com_mm": _pt_mm(com),
            "density_kg_m3": round(mp.Density, 3), "material": mat, "frame": frame}


def bodies(x=None, solid=True, visible_only=False):
    """Solid (or all) bodies of a part or of a component, as a list of IBody2, whatever
    the API shape (GetBodies3's (bodies, info) tuple, None). Component body geometry is
    in the component's part frame: map points with world_point(comp, p).
    [183 scripts, 17 % failed on the tuple or on None]"""
    H = _H()
    kind, obj = _resolve_target(x)
    btype = H.C.swSolidBody if solid else H.C.swAllBodies
    if kind == "component":
        r = obj.GetBodies2(btype)
    else:
        if obj.GetType() != 1:
            raise ValueError(f"{obj.GetTitle()} is not a part: give a component (bodies('Part-1'))")
        r = _cast(obj, "IPartDoc").GetBodies2(btype, visible_only)
    if isinstance(r, tuple) and r and isinstance(r[0], (tuple, list)):
        r = r[0]
    return [_cast(b, "IBody2") for b in (r or ()) if b is not None]


def _comp_list(names, asm=None):
    return [comp(asm, n) if isinstance(n, str) else _cast(n, "IComponent2") for n in names]


def _box_overlap(b1, b2, pad):
    return all(b1[i] - pad <= b2[i + 3] and b2[i] - pad <= b1[i + 3] for i in range(3))


def _neighbours(a, asm=None, pad_mm=1.0, exclude=()):
    """Resolved part components whose world box overlaps a's box (pad in mm)."""
    ba = a.GetBox(False, False)
    if ba is None:
        raise RuntimeError(f"{a.Name2} has no box (suppressed, lightweight or empty): resolve it first (c.SetSuppression2(2))")
    out = []
    for c in comps(asm):
        if c.Name2 == a.Name2 or c.Name2 in exclude:
            continue
        try:
            if c.GetSuppression2() not in (2, 3) or c.GetChildren():
                continue
            b = c.GetBox(False, False)
        except Exception:  # noqa: BLE001
            continue
        if b is not None and _box_overlap(ba, b, pad_mm * 1e-3):
            out.append(c)
    return out


@_logged
def interference(asm=None, a=None, others=None, coincident=False, sub_as_comp=False, pad_mm=1.0):
    """Interference volumes between component `a` and `others` (names or components;
    None = every resolved part whose box overlaps a's by pad_mm). Runs
    IInterferenceDetectionMgr with the selection, always calls Done() and clears the
    selection, even on error. coincident=True also reports touching faces (sanity
    check: a pin in its hole must show up).
    Returns {checked: [names], hits: [{a, b, volume_mm3}] sorted by volume, marked_dirty}.
    SolidWorks marks the assembly as modified when the detection closes (Done() after
    GetInterferences; measured on SolidWorks 2025 SP5): nothing in the geometry changes,
    but the title gets its '*' and save_dirty() would save it. marked_dirty says when this
    call did that, and a warning is printed.
    Crash risk: on SolidWorks 2025 SP5, three crashes (shortly after the call, once the
    script had ended) followed interference sessions in about 11 tries, with either API
    (this manager or ToolsCheckInterference2); cause not found. Save work first, prefer
    clearance() for a go/no-go, and run this last. [140 scripts, 23 lines each]"""
    H = _H()
    A, d = H._asm(asm)
    ca = comp(asm, a) if isinstance(a, str) else _cast(a, "IComponent2")
    co = _neighbours(ca, asm, pad_mm) if others is None else _comp_list(others, asm)
    hits = []
    try:
        dirty0 = bool(d.GetSaveFlag())
    except Exception:  # noqa: BLE001
        dirty0 = None
    if co:
        d.ClearSelection2(True)
        mgr = None
        with sw_hidden.window(d):  # the detection manager does not exist for a document without a window
            try:
                ca.Select4(False, None, False)
                for c in co:
                    c.Select4(True, None, False)
                mgr = _cast(A.InterferenceDetectionManager, "IInterferenceDetectionMgr")
                mgr.TreatCoincidenceAsInterference = bool(coincident)
                mgr.TreatSubAssembliesAsComponents = bool(sub_as_comp)
                mgr.IncludeMultibodyPartInterferences = False
                mgr.UseTransform = True
                for it in mgr.GetInterferences() or ():
                    it = _cast(it, "IInterference")
                    names = [_cast(x, "IComponent2").Name2 for x in (it.Components or ())]
                    hits.append({"a": names[0] if names else None, "b": names[1] if len(names) > 1 else None,
                                 "volume_mm3": round(it.Volume * 1e9, 4)})
            finally:
                if mgr is not None:
                    mgr.Done()
                d.ClearSelection2(True)
    hits.sort(key=lambda h: -h["volume_mm3"])
    try:
        marked = dirty0 is False and bool(d.GetSaveFlag())
    except Exception:  # noqa: BLE001
        marked = False
    if marked:
        print(f"warning: interference(): SolidWorks marked {d.GetTitle()} as modified (Done() of the detection); "
              "geometry unchanged. Do not save it for this reason.")
    return {"a": ca.Name2, "checked": [c.Name2 for c in co], "hits": hits, "marked_dirty": marked}


def clearance(asm=None, a=None, b=None):
    """Minimum distance between two components (names or objects) with
    IModelDoc2.ClosestDistance on the assembly: {a, b, distance_mm, point_a_mm,
    point_b_mm, interferes}. distance 0 with interferes=True when they touch or
    overlap: then interference() gives the volume. [52 scripts]"""
    H = _H()
    _A, d = H._asm(asm)
    ca = comp(asm, a) if isinstance(a, str) else _cast(a, "IComponent2")
    cb = comp(asm, b) if isinstance(b, str) else _cast(b, "IComponent2")
    r = d.ClosestDistance(ca, cb)
    dist, p1, p2 = (r[0], r[1], r[2]) if isinstance(r, tuple) else (r, None, None)
    if dist is None or dist < 0:
        raise RuntimeError(f"ClosestDistance failed for {ca.Name2} / {cb.Name2} (returned {r!r}): "
                           "are both resolved and do they have solid bodies?")
    return {"a": ca.Name2, "b": cb.Name2, "distance_mm": round(dist * 1e3, 4),
            "point_a_mm": _pt_mm(p1) if p1 else None, "point_b_mm": _pt_mm(p2) if p2 else None,
            "interferes": dist <= 1e-9}


def clearances(asm=None, a=None, others=None, pad_mm=30.0, limit=25):
    """clearance() from `a` to each of `others` (None = resolved parts within pad_mm of
    a's box), sorted ascending: [{b, distance_mm, interferes}]."""
    _H()._asm(asm)
    ca = comp(asm, a) if isinstance(a, str) else _cast(a, "IComponent2")
    co = _neighbours(ca, asm, pad_mm) if others is None else _comp_list(others, asm)
    rows = []
    for c in co:
        try:
            r = clearance(asm, ca, c)
            rows.append({"b": r["b"], "distance_mm": r["distance_mm"], "interferes": r["interferes"]})
        except Exception as ex:  # noqa: BLE001 - one bad pair does not hide the others
            rows.append({"b": c.Name2, "distance_mm": None, "error": str(ex)[:120]})
    rows.sort(key=lambda x: (x["distance_mm"] is None, x["distance_mm"] or 0))
    return rows[:limit]


def _transform(c):
    return list(_cast(_cast(c, "IComponent2").Transform2, "IMathTransform").ArrayData)


def _set_transform(c, data):
    H = _H()
    mu = _cast(H.swApp.GetMathUtility(), "IMathUtility")
    t = _cast(mu.CreateTransform(VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in data])),
              "IMathTransform")
    _cast(c, "IComponent2").Transform2 = t


def rotate_about(data, point_m, axis, angle_rad):
    """A component transform (16 floats, ArrayData order) rotated about a world axis
    through point_m. Row-vector convention of SolidWorks: R' = R.Q, T' = (T-P).Q + P."""
    ux, uy, uz = _unit(tuple(float(v) for v in axis))
    c, s = math.cos(angle_rad), math.sin(angle_rad)
    k = 1 - c
    # rotation matrix acting on column vectors, then transposed for row vectors
    M = [[c + ux * ux * k, ux * uy * k - uz * s, ux * uz * k + uy * s],
         [uy * ux * k + uz * s, c + uy * uy * k, uy * uz * k - ux * s],
         [uz * ux * k - uy * s, uz * uy * k + ux * s, c + uz * uz * k]]
    Q = [[M[j][i] for j in range(3)] for i in range(3)]
    R = [data[0:3], data[3:6], data[6:9]]
    R2 = [[sum(R[i][m] * Q[m][j] for m in range(3)) for j in range(3)] for i in range(3)]
    T = data[9:12]
    P = point_m
    d = [T[i] - P[i] for i in range(3)]
    T2 = [sum(d[m] * Q[m][j] for m in range(3)) + P[j] for j in range(3)]
    return [*R2[0], *R2[1], *R2[2], *T2, *data[12:16]]


def _measure(asm, checks):
    out = {}
    for ch in checks:
        if callable(ch):
            out[getattr(ch, "__name__", "f")] = ch()
            continue
        kind = ch[0]
        if kind == "clearance":
            out[f"clearance {ch[1]}|{ch[2]}"] = clearance(asm, ch[1], ch[2])["distance_mm"]
        elif kind == "interference":
            r = interference(asm, ch[1], ch[2] if len(ch) > 2 else None)
            out[f"interference {ch[1]}"] = round(sum(h["volume_mm3"] for h in r["hits"]), 4)
        elif kind == "point":
            out[f"point {ch[1]}"] = _pt_mm(_H().world_point(comp(asm, ch[1]), [v * 1e-3 for v in ch[2]]))
        else:
            raise ValueError(f"unknown check {ch!r}: use ('clearance', a, b), ('interference', a, others), "
                             "('point', comp, xyz_mm) or a callable")
    return out


@_logged
def sweep(asm=None, driver=None, values=(), measure=(), restore=True, max_steps=200, rebuild=False):
    """Move one thing through a list of values, measure at each step, and ALWAYS put it
    back (in a finally, then verified), even if a step throws.
      driver = ("dim", "D1@Angle3")       values in mm or deg (by the dimension's type)
      driver = ("transform", "Arm-1", axis_point_mm, axis_dir)  values = angles in deg
      driver = ("translate", "Bolt-1", dir)                      values = mm along dir
      measure = [("clearance", a, b), ("interference", a, others), ("point", comp, xyz_mm), callable]
    Dimension steps rebuild with EditRebuild3; transform steps do not rebuild (no
    re-solve) unless rebuild=True. Prints progress every 10 steps (partial output
    survives a backgrounded job).
    Returns {rows: [{value, ...checks}], min: {check: [value, result]}, restored: bool,
    restore_error}. [169 scripts, 17 % failed, some left the model moved]"""
    H = _H()
    _A, d = H._asm(asm) if driver and driver[0] != "dim" else (None, H._doc(asm))
    values = list(values)
    if len(values) > max_steps:
        raise ValueError(f"{len(values)} steps > max_steps={max_steps}")
    kind = driver[0]
    rows, restored, restore_error = [], False, None
    if kind == "dim":
        dm = _dim_obj(d, driver[1])
        angular = dm.GetType() == 1
        old = dm.SystemValue

        def apply(v):
            _set_value(dm, driver[1], math.radians(v) if angular else v * 1e-3, 1)
            with quiet(check_dialogs=False):
                d.EditRebuild3()

        def put_back():
            dm.SetSystemValue3(old, 1, None)
            with quiet(check_dialogs=False):
                d.EditRebuild3()
            return abs(_dim_obj(d, driver[1]).SystemValue - old) < 1e-12
    elif kind in ("transform", "translate"):
        c = comp(asm, driver[1]) if isinstance(driver[1], str) else _cast(driver[1], "IComponent2")
        t0 = _transform(c)

        def apply(v):
            if kind == "transform":
                p = [x * 1e-3 for x in driver[2]]
                _set_transform(c, rotate_about(t0, p, driver[3], math.radians(v)))
            else:
                u = _unit(tuple(float(x) for x in driver[2]))
                t = list(t0)
                for i in range(3):
                    t[9 + i] = t0[9 + i] + u[i] * v * 1e-3
                _set_transform(c, t)
            if rebuild:
                with quiet(check_dialogs=False):
                    d.EditRebuild3()

        def put_back():
            _set_transform(c, t0)
            return max(abs(a - b) for a, b in zip(_transform(c)[:12], t0[:12])) < 1e-12
    else:
        raise ValueError(f"unknown driver {driver!r}: ('dim', name) | ('transform', comp, point_mm, axis) | "
                         "('translate', comp, dir)")
    try:
        for i, v in enumerate(values):
            apply(v)
            row = {"value": v}
            row.update(_measure(asm, measure))
            rows.append(row)
            if i % 10 == 9:
                print(f"sweep {i + 1}/{len(values)}: {row}")
    finally:
        if restore:
            try:
                restored = bool(put_back())
            except Exception as ex:  # noqa: BLE001
                restore_error = f"{type(ex).__name__}: {ex}"
            if not restored:
                print(f"WARNING: sweep could not verify the restore of {driver}: {restore_error}")
    mins = {}
    for r in rows:
        for k, v in r.items():
            if k != "value" and isinstance(v, (int, float)) and (k not in mins or v < mins[k][1]):
                mins[k] = [r["value"], v]
    return {"driver": list(driver), "rows": rows, "min": mins, "restored": restored,
            "restore_error": restore_error}


@_logged
def reload(doc=None, discard=False):
    """Reload a document from disk: close it without saving and open it again with
    open_doc, then re-activate what was active. Refuses when it has unsaved changes
    unless discard=True (the changes are then lost; the file on disk is untouched).
    An older file that was only converted by its opening has nothing to lose.
    Returns the new IModelDoc2. [42 ReloadOrReplace scripts, 29 % failed on the
    signature]"""
    H = _H()
    d = H._doc(doc)
    path = d.GetPathName()
    if not path:
        raise ValueError(f"{d.GetTitle()} was never saved: nothing to reload")
    if not discard:
        kind, why = sw_hidden.unsaved(d)
        if kind not in (sw_version.CLEAN, sw_version.CONVERTED):
            raise RuntimeError(f"{d.GetTitle()} has {why if kind == sw_version.EDITED else 'perhaps unsaved changes (' + why + ')'}: "
                               "reload(doc, discard=True) to drop them")
    act = _cast(H.swApp.ActiveDoc, "IModelDoc2")
    act_path = act.GetPathName() if act is not None else None
    ro = bool(d.IsOpenedReadOnly()) if hasattr(d, "IsOpenedReadOnly") else False
    H.swApp.CloseDoc(d.GetTitle())
    if H.swApp.GetOpenDocumentByName(path) is not None:
        # still loaded by an open assembly: ReloadOrReplace (4 args on IModelDocExtension)
        dd = _cast(H.swApp.GetOpenDocumentByName(path), "IModelDoc2")
        r = _cast(dd.Extension, "IModelDocExtension").ReloadOrReplace(ro, path, True, True)
        nd = dd
        if r not in (0, None):
            print(f"WARNING: ReloadOrReplace returned {r} ({H.enum_name('swComponentReloadError_e', r)})")
        else:
            sw_version.note_opened(nd)
    else:
        nd = open_doc(path, readonly=ro)
    if act_path and act_path.lower() != path.lower():
        try:
            activate(act_path)
        except Exception:  # noqa: BLE001
            pass
    return nd


@_logged
def rename(doc=None, feature_or_name=None, new_name=None):
    """Rename a feature (or mate) taken from the tree: checks the new name is free,
    sets it and reads it back. Setting .Name on the object a create call returned
    failed with 'Type mismatch' 13 times; the tree object works.
    Returns {old, new, ok}."""
    sw_guard.refuse_if_readonly("rename")
    H = _H()
    d = H._doc(doc)
    old = feature_or_name if isinstance(feature_or_name, str) else _cast(feature_or_name, "IFeature").Name
    if feature(d, new_name) is not None:
        raise ValueError(f"a feature named '{new_name}' already exists in {d.GetTitle()}")
    f = feature(d, old)
    if f is None:
        raise _not_found("feature", old, [x.Name for x in H.features(d, sub=True)])
    sw_version.note_edited(d, "rename")
    try:
        f.Name = new_name
    except Exception:  # noqa: BLE001 - late-bound put as a fallback
        from win32com.client import dynamic
        dynamic.Dispatch(f._oleobj_).Name = new_name
    ok = feature(d, new_name) is not None
    return {"old": old, "new": new_name, "ok": ok}


def report(*args, **kv):
    """Print one compact JSON line (floats rounded, COM objects named), e.g.
    report(part_check(d)) or report(gap=clearance(asm, "A-1", "B-1")). Also returns it."""
    obj = kv if not args else (args[0] if len(args) == 1 and not kv else {"args": list(args), **kv})
    s = swmcp_core.dumps(obj)
    print(s)
    return s
