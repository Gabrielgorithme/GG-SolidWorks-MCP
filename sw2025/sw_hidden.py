"""Scripts open files WITHOUT a window (SolidWorks 2025+), and remember what they opened.

Why: of 14 crashes in four days, 5 came while a visible window was being loaded or drawn, 3 of them inside
OpenDoc6 of an assembly. sw_nodraw cannot help there: its flags belong to a document that is not open yet.

During a script (fast=True):
  OpenDoc* / LoadFile*   run between ISldWorks.DocumentVisible(False, type) and (True, type). Parts are hidden
                         too, not only the type opened: an assembly can open a master part in its own window.
  ActiveDoc              a hidden document is never SolidWorks' own active document. After a hidden open it is
                         the document the script means, so ActiveDoc (and active_doc(), and every helper called
                         without a document) returns it, also in the next script. As soon as another window
                         comes to the front (the user clicked it, a script activated it), that one wins.
  ActivateDoc*           shows the window: the script asked for one (dimensions, some sketch commands need it).
                         It is hidden again when the script ends. show(doc) keeps it.
  WINDOW members         (SaveBMP) get a window just for the call; an assembly keeps it until the script ends. Hiding it
                         earlier makes the components a script already holds answer None to GetBox (second PC,
                         2026-12-24), so a search for neighbours would skip parts and say nothing. For the same
                         reason: fetch components again in each script, don't keep them in `state`.
  ClosestDistance        answers -1 until the assembly has had a window once: it gets one and is asked again.
  InterferenceDetectionManager   is None without a window: the assembly gets one until the script ends
                         (interference() gives it back at once).
  ASM_EDIT members       (mates, adding, replacing, mirroring components) show the assembly until the script ends:
                         on 2026-12-24 SolidWorks died (sldasmu.dll) in ReplaceComponents2 on one without a window;
                         the same call with a window had passed. The files such a call loads count as the script's.
  SKETCH_EDIT members    (opening a sketch) likewise: in a document without a window SolidWorks opens no sketch and
                         says nothing. need_window(doc) does the same for a helper that knows its document.
  SaveAs*                a document saved under another name is followed under it.
  CloseDoc               also closes, if unchanged, the parts SolidWorks opened by itself with that document. A part that
                         only the opening converted from an older version counts as unchanged (sw_version).

Off switch: SWMCP_HIDDEN_OPEN=0 in the server's environment (read at each call), or fast=False for one script.

The ledger (opened_docs.json in the data folder) lists what scripts opened in this SolidWorks process, for
close_own() and for a watchdog: a document that is not in it may be the user's and is never closed.
"""
import functools
import json
import os
import time
from contextlib import contextmanager

import sw_version
import swmcp_core as core

PART, ASSEMBLY, DRAWING = 1, 2, 3
OPENERS = ("OpenDoc", "OpenDoc2", "OpenDoc3", "OpenDoc4", "OpenDoc6", "OpenDoc7", "OpenDocSilent",
           "OpenModelConfiguration", "LoadFile", "LoadFile2", "LoadFile3", "LoadFile4")
CREATORS = ("NewDocument", "NewPart", "NewAssembly", "NewDrawing", "NewDrawing2")
ACTIVATORS = ("ActivateDoc", "ActivateDoc2", "ActivateDoc3")
CLOSERS = ("CloseDoc", "QuitDoc", "CloseAllDocuments")
WINDOW = {"IModelDoc2": ("SaveBMP",)}
ASM_EDIT = ("AddComponent", "AddComponent2", "AddComponent4", "AddComponent5", "AddComponents", "AddComponents3",
            "AddMate", "AddMate2", "AddMate3", "AddMate4", "AddMate5", "AddConcentricMateWithTolerance", "AddDistanceMate",
            "CreateMate", "EditMate", "EditMate2", "EditMate3", "EditMate4", "EditConcentricMate", "EditDistanceMate",
            "ReplaceComponents", "ReplaceComponents2", "MirrorComponents", "MirrorComponents2", "MirrorComponents3",
            "CopyWithMates", "CopyWithMates2", "ComponentReload", "ComponentReload2", "MakeIndependent",
            "DissolveSubAssembly", "ReorganizeComponents", "ReorderComponents", "MakeAssemblyFromSelectedComponents",
            "InsertNewPart", "InsertNewPart2", "InsertNewAssembly", "InsertNewVirtualPart", "InsertNewVirtualAssembly",
            "InsertDerivedPattern", "EditPart", "EditPart2", "EditAssembly")
SKETCH_EDIT = {"IModelDoc2": ("EditSketch", "EditSketchOrSingleSketchFeature", "InsertSketch", "InsertSketch2",
                              "Insert3DSketch", "Insert3DSketch2"),
               "ISketchManager": ("InsertSketch", "Insert3DSketch")}
RENAMERS = {"IModelDoc2": ("SaveAs", "SaveAs2", "SaveAs3", "SaveAs4", "SaveAsSilent"),
            "IModelDocExtension": ("SaveAs", "SaveAs2", "SaveAs3", "RenameDocument")}

_installed = {}
_script = None       # the running script's _Run, else None
_front = []          # keys of the documents scripts opened or activated, the current one last
_base = None         # SolidWorks' own active document when _front last changed; another one now: the user switched
_asked = {}          # type -> False while a script itself holds DocumentVisible(False, type)
_shown = set()       # keys kept visible on request (show)
_with = {}           # key opened -> keys of the documents that came with it


def enabled():
    return os.environ.get("SWMCP_HIDDEN_OPEN", "1").strip() != "0"


def _norm(p):
    return os.path.normcase(os.path.normpath(p)) if p and ("\\" in p or "/" in p) else (p or "")


def key(doc):
    """Path, or the title of a document that was never saved."""
    return _norm(doc.GetPathName()) or doc.GetTitle()


def _visible(d):
    try:
        return bool(d.Visible)
    except Exception:  # noqa: BLE001 - closing
        return False


class _Run:
    def __init__(self, sw, cast):
        self.sw, self.cast = sw, cast
        self.opened, self.activated, self.kept, self.converted = [], [], {}, []
        self.windows = {k for k, d in open_keys(sw, cast).items() if _visible(d)}       # before the script


# ---------------------------------------------------------------- what is open
def _docs(sw, cast):
    try:
        return [cast(d, "IModelDoc2") for d in (sw.GetDocuments() or ())]
    except Exception:  # noqa: BLE001
        return []


def open_keys(sw, cast):
    out = {}
    for d in _docs(sw, cast):
        try:
            out[key(d)] = d
        except Exception:  # noqa: BLE001 - closing
            pass
    return out


def _real_active(sw):
    get = _installed.get("ActiveDoc")
    return get(sw) if get else sw.ActiveDoc


def _real_key(sw, cast):
    d = cast(_real_active(sw), "IModelDoc2")
    return key(d) if d is not None else None


def _front_doc(sw, cast):
    """The hidden document the scripts are working on, or None when SolidWorks' own active document counts."""
    while _front:
        d = cast(sw.GetOpenDocumentByName(_front[-1]), "IModelDoc2")
        if d is None:
            _front.pop()
            continue
        if _real_key(sw, cast) != _base:      # another window came to the front since
            return None
        return d
    return None


def _push(sw, cast, k):
    global _base
    if k in _front:
        _front.remove(k)
    _front.append(k)
    _base = _real_key(sw, cast)


# ---------------------------------------------------------------- ledger
def _ledger_path():
    return os.path.join(core.data_dir(), "opened_docs.json")


def _pid(sw):
    try:
        return int(sw.GetProcessID())
    except Exception:  # noqa: BLE001
        return None


def read_ledger(pid):
    """{key: {"t", "shown"}} of this SolidWorks process; empty for another one."""
    try:
        with open(_ledger_path(), encoding="utf-8") as fh:
            r = json.load(fh)
        return r["docs"] if pid is not None and r.get("sw_pid") == pid else {}
    except (OSError, ValueError, KeyError, TypeError):
        return {}


def _write_ledger(pid, rows):
    try:
        p = _ledger_path()
        with open(p + ".tmp", "w", encoding="utf-8", newline="\n") as fh:
            json.dump({"sw_pid": pid, "t": time.time(), "docs": rows}, fh)
        os.replace(p + ".tmp", p)
    except OSError:
        pass


def _ledger_update(sw, cast, add=(), show=None):
    pid, now = _pid(sw), open_keys(sw, cast)
    sw_version.prune(now)
    if pid is None:
        return
    rows = read_ledger(pid)
    for k in add:
        rows.setdefault(k, {"t": time.time(), "shown": False})
    if show in rows:
        rows[show]["shown"] = True
    _write_ledger(pid, {k: v for k, v in rows.items() if k in now})


def describe_docs(sw, cast):
    """[{title, path, dirty, visible, ours}] of every open document. ours = a script opened it and nobody has put
    it in a window since (a visible one that no script left visible may have been taken over by the user).
    converted: True is added to a dirty one that was made in an older SolidWorks and not saved since."""
    return [row for row, _d in _described(sw, cast)]


def _described(sw, cast):
    rows, out = read_ledger(_pid(sw)), []
    for k, d in open_keys(sw, cast).items():
        vis = bool(d.Visible)
        row = {"title": d.GetTitle(), "path": d.GetPathName(), "dirty": bool(d.GetSaveFlag()), "visible": vis,
               "ours": k in rows and (not vis or bool(rows[k].get("shown")))}
        if row["dirty"] and sw_version.converted(d):
            row["converted"] = True
        out.append((row, d))
    return out


def unsaved(d, look=True):
    """sw_version.unsaved, for a document that can also have been in a window: there the user can have edited it."""
    k = key(d)
    if k in _shown or (_visible(d) and not (_script and k in _script.activated and k not in _script.windows)):
        sw_version.forget(k)
    return sw_version.unsaved(d, look)


def close_own(sw, cast, discard=False, look=True):
    """Close the documents scripts opened (never another one). One with unsaved changes only with discard=True, and
    then nothing is saved. -> {closed, left_unsaved, not_ours} (titles). For documents from an older SolidWorks also
    converted (closed without saving: nothing but the conversion was found in them), not_checked (what that does not
    cover) and why_left {title: reason}."""
    closed, unsaved_, converted, why_left, rows = [], [], [], {}, None
    while True:
        if rows is None:                                       # only a real close changes the list
            rows = [x for x in _described(sw, cast) if x[0]["ours"] and x[0]["title"] not in unsaved_ + closed]
            # a drawing or an assembly before what it uses: closing it unloads its parts
            rows.sort(key=lambda x: {".slddrw": 0, ".sldasm": 1}.get(os.path.splitext(x[0]["path"])[1].lower(), 2))
        if not rows:
            break
        r, d = rows.pop(0)
        if r["dirty"] and not discard:
            kind = sw_version.EDITED
            if r.get("converted"):
                kind, why = unsaved(d, look)
                if kind == sw_version.CONVERTED:
                    converted.append(r["title"])
                else:
                    why_left[r["title"]] = why
            if kind != sw_version.CONVERTED:
                unsaved_.append(r["title"])
                continue
        sw.CloseDoc(r["title"])
        closed.append(r["title"])
        rows = None
    _ledger_update(sw, cast)
    left = describe_docs(sw, cast)
    out = {"closed": closed, "left_unsaved": unsaved_, "not_ours": [r["title"] for r in left if not r["ours"]]}
    if converted:
        out.update(converted=converted, not_checked=sw_version.NOT_SEEN)
    if why_left:
        out["why_left"] = why_left
    return out


# ---------------------------------------------------------------- one script
def begin(sw, cast):
    """From here on opens are hidden. Returns end() -> {"left_open": titles the script opened and left open,
    "errors"}, and "converted": titles of the parts from an older SolidWorks that were closed with their assembly.
    Neither raises."""
    global _script
    if _script is not None or not enabled():
        return lambda: {"left_open": [], "errors": []}
    run = _script = _Run(sw, cast)

    def end():
        global _script
        _script = None
        _asked.clear()
        left, errs = [], []
        try:
            now = open_keys(sw, cast)
            ours = read_ledger(_pid(sw))
            for k in reversed(list(dict.fromkeys(reversed(run.activated)))):      # last activated last
                d = now.get(k)
                if d is None or k in _shown or k not in ours:
                    continue
                try:
                    if d.Visible:
                        d.Visible = False
                except Exception as e:  # noqa: BLE001
                    errs.append(f"hide {k}: {type(e).__name__}: {str(e)[:120]}")
            for _ in range(5):      # hiding a window makes SolidWorks bring another one of ours forward: hide that too
                up = [k for k, d in now.items() if k in ours and k not in run.windows and k not in _shown and _visible(d)]
                for k in up:
                    now[k].Visible = False
                if not up:
                    break
            if run.activated and _front:
                _push(sw, cast, _front[-1])
            left = [now[k].GetTitle() for k in dict.fromkeys(run.opened) if k in now]
            left += [t for k, t in run.kept.items() if k in now and k not in run.opened]
            _ledger_update(sw, cast)
        except Exception as e:  # noqa: BLE001 - SolidWorks gone
            errs.append(f"{type(e).__name__}: {str(e)[:120]}")
        return {"left_open": left, "errors": errs, **({"converted": run.converted} if run.converted else {})}
    return end


@contextmanager
def window(doc):
    """The document in a window for the block, then hidden again if it was."""
    global _base
    was, base = True, _base
    try:
        was = bool(doc.Visible)
    except Exception:  # noqa: BLE001
        pass
    if not was:
        doc.Visible = True
        if _script is not None:
            _base = _real_key(_script.sw, _script.cast)
            if doc.GetType() == ASSEMBLY:
                _script.activated.append(key(doc))
                was, base = True, _base                        # end() hides it
    try:
        yield doc
    finally:
        _base = base
        if not was:
            try:
                doc.Visible = False
            except Exception:  # noqa: BLE001
                pass


def _show_until_end(doc):
    run, k = _script, key(doc)
    doc.Visible = True
    run.activated.append(k)
    _push(run.sw, run.cast, k)


def show(sw, cast, doc):
    """Put a document in a window and leave it there after the script."""
    k = key(doc)
    _shown.add(k)
    doc.Visible = True
    _ledger_update(sw, cast, show=k)


# ---------------------------------------------------------------- patches (same pattern as sw_nodraw)
def _first(r):
    return r[0] if isinstance(r, tuple) else r


def _opening(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        run = _script
        if run is None or not enabled():
            return orig(self, *a, **k)
        visible = _installed["DocumentVisible"]
        own = any(v is False for v in _asked.values())     # the script hides its opens itself: not "the active one"
        before = set(open_keys(self, run.cast))
        for t in (PART, ASSEMBLY, DRAWING):
            visible(self, False, t)
        try:
            r = orig(self, *a, **k)
        finally:
            for t in (PART, ASSEMBLY, DRAWING):
                visible(self, _asked.get(t, True), t)
        doc = _first(r)
        if doc is not None and not isinstance(doc, (bool, int)):
            d = run.cast(doc, "IModelDoc2")
            kk, new = key(d), [x for x in open_keys(self, run.cast) if x not in before]
            if kk in new:
                run.opened.append(kk)
                _with[kk] = [x for x in new if x != kk]
            now = open_keys(self, run.cast)
            for x in sorted(new, key=lambda x: x != kk)[:sw_version.MAX_NOTED]:      # the document asked for first
                if x in now and not _visible(now[x]):
                    sw_version.note_opened(now[x], x)
            _ledger_update(self, run.cast, new)
            if not own:
                if d.Visible:                               # it was open in a window already: bring that one forward,
                    _installed["ActivateDoc3"](self, d.GetTitle(), False, 1, 0)    # as an ordinary open does
                _push(self, run.cast, kk)
        return r
    return method


def _creating(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        run = _script
        r = orig(self, *a, **k)
        if run is not None and enabled():
            d = run.cast(_real_active(self), "IModelDoc2")     # a new document keeps its window until the script ends
            if d is not None:
                kk = key(d)
                run.opened.append(kk)
                run.activated.append(kk)
                _ledger_update(self, run.cast, [kk])
                _push(self, run.cast, kk)
        return r
    return method


def _activating(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        run = _script
        r = orig(self, *a, **k)
        d = _first(r)
        if run is not None and enabled() and d is not None and not isinstance(d, (bool, int)):
            kk = key(run.cast(d, "IModelDoc2"))
            run.activated.append(kk)
            _push(self, run.cast, kk)
        return r
    return method


def _closing(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        global _base
        run = _script
        if run is None or not enabled():
            return orig(self, *a, **k)
        if _front and _real_key(self, run.cast) != _base:
            _front.clear()                                     # the user switched windows: their choice stands
        r = orig(self, *a, **k)
        now = open_keys(self, run.cast)
        for kk in [x for x in _with if x not in now]:
            for c in _with.pop(kk):                            # SolidWorks opened these by itself with kk
                d = now.get(c)
                if d is None or c in run.opened or c in _shown or any(c in v for v in _with.values()):
                    continue
                try:
                    kind, why = unsaved(d)
                    if kind in (sw_version.CLEAN, sw_version.CONVERTED):
                        title = d.GetTitle()
                        orig(self, title)
                        run.kept.pop(c, None)
                        if kind == sw_version.CONVERTED:
                            run.converted.append(title)
                    else:
                        run.kept[c] = f"{d.GetTitle()} (came with {os.path.basename(kk)}, kept: {why})"
                except Exception:  # noqa: BLE001
                    pass
        for kk in [x for x in _front if x not in now]:
            _front.remove(kk)
        _base = _real_key(self, run.cast) if _front else None
        _ledger_update(self, run.cast)
        return r
    return method


def _windowed(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        if _script is None or not enabled():
            return orig(self, *a, **k)
        with window(self):
            return orig(self, *a, **k)
    return method


def _measuring(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        r = orig(self, *a, **k)
        if _script is not None and enabled() and (_first(r) or 0) < 0 and not self.Visible:
            with window(self):
                r = orig(self, *a, **k)
        return r
    return method


def _n_selected(run, d):
    try:
        return run.cast(d.SelectionManager, "ISelectionMgr").GetSelectedObjectCount2(-1)
    except Exception:  # noqa: BLE001
        return 0


def need_window(doc):
    """During a script: the document in a window, in front, until the script ends. Returns True if it had none."""
    run = _script
    if run is None or not enabled():
        return False
    d = run.cast(doc, "IModelDoc2")
    if d.Visible:
        return False
    _show_until_end(d)
    _installed["ActivateDoc3"](run.sw, d.GetTitle(), False, 1, 0)      # 1 = no rebuild
    _push(run.sw, run.cast, key(d))
    return True


def _window_for(run, d, what):
    """need_window for a call that works on the selection."""
    n = _n_selected(run, d)
    if need_window(d) and _n_selected(run, d) != n:
        raise RuntimeError(f"{what}: the selection was lost when the document got its window. "
                           "Call activate(d) first, then select, then call it again.")


def _sketching(orig):
    """Opening a sketch. A sketch manager does not tell its document: it is the one the scripts are working on."""
    @functools.wraps(orig)
    def method(self, *a, **k):
        run = _script
        if run is not None and enabled():
            d = run.cast(self, "IModelDoc2") if hasattr(self, "GetPathName") else _front_doc(run.sw, run.cast)
            if d is not None:
                _window_for(run, d, orig.__name__)
        return orig(self, *a, **k)
    return method


def _editing(orig):
    """A change of an assembly: never without a window."""
    @functools.wraps(orig)
    def method(self, *a, **k):
        run = _script
        if run is None or not enabled():
            return orig(self, *a, **k)
        _window_for(run, run.cast(self, "IModelDoc2"), orig.__name__)
        before = set(open_keys(run.sw, run.cast))
        try:
            return orig(self, *a, **k)
        finally:                                               # also after a fault: else they would pass for the user's
            new = [x for x in open_keys(run.sw, run.cast) if x not in before]
            if new:
                _ledger_update(run.sw, run.cast, new)
    return method


def _renaming(orig):
    """First save of a new document, or save under another name: same document, other key."""
    @functools.wraps(orig)
    def method(self, *a, **k):
        global _base
        run = _script
        if run is None or not enabled():
            return orig(self, *a, **k)
        before = set(open_keys(run.sw, run.cast))
        r = orig(self, *a, **k)
        now = set(open_keys(run.sw, run.cast))
        gone, new = before - now, now - before
        if len(gone) == 1 and len(new) == 1:
            old, nk = gone.pop(), new.pop()
            for li in (run.opened, run.activated, _front, *_with.values()):
                li[:] = [nk if x == old else x for x in li]
            if old in _with:
                _with[nk] = _with.pop(old)
            if old in _shown:
                _shown.discard(old)
                _shown.add(nk)
            if _base == old:
                _base = nk
            rows = read_ledger(_pid(run.sw))
            if old in rows:
                rows[nk] = rows.pop(old)
                _write_ledger(_pid(run.sw), rows)
        return r
    return method


def _asking(orig):
    @functools.wraps(orig)
    def method(self, on, kind):
        if _script is not None:
            _asked[kind] = bool(on)
        return orig(self, on, kind)
    return method


def install(mod, cast):
    """Patch the generated wrappers of `mod`, after sw_types and sw_nodraw. Idempotent. Returns the members patched."""
    cls = getattr(mod, "ISldWorks", None)
    if cls is None:
        return []
    if _installed.get("mod") is mod:
        return _installed["done"]
    _installed.clear()
    done, undo = [], []
    todo = [("ISldWorks", m, w) for ms, w in ((OPENERS, _opening), (CREATORS, _creating), (ACTIVATORS, _activating),
                                              (CLOSERS, _closing), (("DocumentVisible",), _asking)) for m in ms]
    todo += [("IAssemblyDoc", m, _editing) for m in ASM_EDIT]
    todo += [(c, m, _sketching) for c, ms in SKETCH_EDIT.items() for m in ms]
    todo += [(c, m, _windowed) for c, ms in WINDOW.items() for m in ms]
    todo += [("IModelDoc2", "ClosestDistance", _measuring)]
    for cname, member, wrap in todo:
        c = getattr(mod, cname, None)
        orig = c.__dict__.get(member) if c is not None else None
        if callable(orig):
            _installed[member] = orig
            setattr(c, member, wrap(orig))
            undo.append((c, member, orig))
            done.append((cname, member))
    for cname, members in RENAMERS.items():
        c = getattr(mod, cname, None)
        for member in members:
            orig = c.__dict__.get(member) if c is not None else None
            if callable(orig):
                setattr(c, member, _renaming(orig))
                undo.append((c, member, orig))
                done.append((cname, member))
    asm = getattr(mod, "IAssemblyDoc", None)
    idm = (getattr(asm, "_prop_map_get_", None) or {}).get("InterferenceDetectionManager")
    if idm and "InterferenceDetectionManager" not in asm.__dict__:
        def manager(self):
            m = self._ApplyTypes_(*idm)
            if m is None and _script is not None and enabled():
                _show_until_end(cast(self, "IModelDoc2"))
                m = self._ApplyTypes_(*idm)
            return m
        asm.InterferenceDetectionManager = property(manager)
        undo.append((asm, "InterferenceDetectionManager", None))
        done.append(("IAssemblyDoc", "InterferenceDetectionManager"))
    prop = cls.__dict__.get("ActiveDoc")
    if isinstance(prop, property):
        get = prop.fget
        undo.append((cls, "ActiveDoc", prop))
    else:
        args = (getattr(cls, "_prop_map_get_", None) or {}).get("ActiveDoc")

        def get(self):
            return self._ApplyTypes_(*args)
        undo.append((cls, "ActiveDoc", None))

    def active(self):
        real = get(self)
        if not _front or not enabled():
            return real
        try:
            return _front_doc(self, cast) or real
        except Exception:  # noqa: BLE001
            return real
    _installed["ActiveDoc"] = get
    cls.ActiveDoc = property(active)
    done.append(("ISldWorks", "ActiveDoc"))
    _installed.update(mod=mod, done=done, undo=undo)
    return done


def uninstall():
    """Undo install() (used by tests)."""
    global _script, _base
    for c, member, orig in reversed(_installed.get("undo", [])):
        if orig is None:
            delattr(c, member)
        else:
            setattr(c, member, orig)
    _installed.clear()
    _front.clear()
    _asked.clear()
    _shown.clear()
    _with.clear()
    _script = _base = None
