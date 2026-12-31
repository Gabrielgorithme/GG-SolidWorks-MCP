"""Documents made in an older SolidWorks: read them freely, never write them in the new format by accident.

SolidWorks converts an older document in memory when it opens it. Nothing is written yet, but GetSaveFlag already
answers True, so the document looks edited; one save then writes it in the running version's format, and the older
SolidWorks can never open it again. The file would be lost for a PC that still runs the older version.

  converted(d)     the document is in that state (IModelDocExtension.IsConverted, or the file's own version history)
  check_save(...)  called before every save (helpers, and the guarded API members of sw_guard): raises UpgradeRefused
  allow_upgrade()  `with allow_upgrade(): ...` lifts it for a block; the helpers take upgrade=True
  unsaved(d)       what closing the document would lose

What a real edit is, as far as it can be known: there is no API that answers it for a converted document. So sw_hidden
calls note_opened(d) right after a script's hidden open: update stamp, features, configurations, custom properties,
equations, material, component places, drawing views. The same reading later means nothing of that changed.
NOT seen by it: what NOT_SEEN lists, and saved views; whatever closes such a document says so. The helpers that edit call
note_edited(d), so their own edits count even there. A rebuild changes the update stamp, so a document that was only
rebuilt cannot be told from an edited one. Every doubt keeps the document open.
"""
import os
import re
from contextlib import contextmanager

CAD = (".sldprt", ".sldasm", ".slddrw", ".sldlfp", ".sldftp", ".prtdot", ".asmdot", ".drwdot")
COPY, REFERENCES = 2, 4          # swSaveAsOptions_Copy, swSaveAsOptions_SaveReferenced
MAX_NOTED = 60                   # documents read after one open; the rest are never closed as "only converted"
CLEAN, CONVERTED, EDITED, UNKNOWN = "clean", "converted", "edited", "unknown"
NOT_SEEN = ("names of dimensions, colours of faces and features, summary information, cut-list properties, "
            "descriptions of configurations, visibility of components, annotation texts, display states")

_state = {"sw": None, "cast": None, "allow": 0, "old": None}
_seen = {}                       # document key -> its reading right after the conversion
_edited = {}                     # document key -> the helper that edited it since it was opened


class UpgradeRefused(RuntimeError):
    """A save that would write an older document in the format of this SolidWorks."""


def bind(sw, cast):
    """Done by the server for each script: an override left open by an earlier one ends here."""
    if _state["sw"] is not sw:
        _seen.clear()
        _edited.clear()
    _state.update(sw=sw, cast=cast, allow=0, old=None)


def _cast(o, name):
    return _state["cast"](o, name) if _state["cast"] else o


def application():
    return _state["sw"]


def as_document(o):
    """o as IModelDoc2, or None when no application is bound."""
    return _state["cast"](o, "IModelDoc2") if _state["cast"] else None


def _ext(d):
    return _cast(d.Extension, "IModelDocExtension")


def _norm(p):
    return os.path.normcase(os.path.normpath(p)) if p else ""


def _is_cad(p):
    return os.path.splitext(p or "")[1].lower() in CAD


def _major(history):
    """Release code of the last save: ("17000[2024/100]", "18000[2025/60]") -> 18000. The last entry, not the highest:
    a file SolidWorks 2027 wrote for 2025 ends with "20000[2026/280]", "18000[2026/280]" and opens in 2025."""
    codes = [int(m.group()) for m in (re.match(r"\s*\d+", str(x)) for x in history or ()) if m]
    return codes[-1] if codes else None


def file_year(path):
    """2025 for a file last saved by SolidWorks 2025, read from the file, or None."""
    try:
        code = _major(_state["sw"].VersionHistory(path))
    except Exception:  # noqa: BLE001
        return None
    return 2025 + (code - 18000) // 1000 if code is not None and code >= 12000 else None


def _older_file(path, d):
    """The file on disk was last saved by an older release than the one that holds document d."""
    try:
        disk, now = _major(_state["sw"].VersionHistory(path)), _major(d.VersionHistory())
    except Exception:  # noqa: BLE001 - no application bound, file gone
        return False
    return disk is not None and now is not None and disk < now


def converted(d):
    """True: opened from an older format and not saved since. A document that was never saved is not concerned.
    The help describes IsConverted for the ACTIVE document, and a document without a window never is: when it says no,
    the version history of the file is compared with that of the open document."""
    try:
        path = d.GetPathName()
    except Exception:  # noqa: BLE001 - closing
        return False
    if not _is_cad(path):
        return False
    try:
        if _ext(d).IsConverted():
            return True
    except Exception:  # noqa: BLE001
        pass
    return _older_file(path, d)


def refuse_if_frozen(d, what):
    """SolidWorks 2027 can freeze a whole model; an edit would then fail without a clear reason. No effect before 2027."""
    try:
        frozen = _ext(d).IsFrozen()
    except Exception:  # noqa: BLE001 - before 2027
        return
    if frozen is True:
        raise RuntimeError(f"{what} refused: {d.GetTitle()} is a frozen model. If the user agrees, unfreeze it first: "
                           "cast(d.Extension, 'IModelDocExtension').UnFreeze(0)")


# ---------------------------------------------------------------- saving
@contextmanager
def allow_upgrade():
    """with allow_upgrade(): doc.Save3(1, 0, 0)   -> the block may write older documents in this SolidWorks' format.
    The older SolidWorks can then no longer open them. Only when the user wants the files upgraded."""
    _state["allow"] += 1
    try:
        yield
    finally:
        _state["allow"] = max(0, _state["allow"] - 1)


def _used_by(d):
    """Paths of the documents an open assembly or drawing uses now. IModelDocExtension.GetDependencies would be one call,
    but in SolidWorks 2027 it answered "Bad variable type" and then faulted (see swmcp_core.crash_risk)."""
    if d.GetType() == 2:
        return {_norm(_cast(c, "IComponent2").GetPathName()) for c in _cast(d, "IAssemblyDoc").GetComponents(False) or ()}
    # GetViews: every sheet. GetFirstView walks the sheet in front only
    used = {_cast(v, "IView").GetReferencedModelName() or ""
            for sheet in _cast(d, "IDrawingDoc").GetViews() or () for v in sheet}
    for p in [p for p in used if p]:
        parts = (_state["sw"].GetDocumentDependencies2(p, True, True, False) or ())[1::2]
        if not parts and p.lower().endswith(".sldasm"):
            raise LookupError(f"no answer about what {p} uses")
        used.update(parts)
    return {_norm(p) for p in used}


def _answer(ask, doubt):
    try:
        return ask()
    except Exception:  # noqa: BLE001
        return doubt


def modified_open(only=lambda d: True):
    """Paths of the open documents that a save could write. Not one opened read-only (Toolbox, a supplier's part):
    SolidWorks does not write it. One that does not say whether it is modified or read-only counts."""
    out = []
    for x in _answer(lambda: _state["sw"].GetDocuments(), None) or ():
        try:
            x = _cast(x, "IModelDoc2")
            path = x.GetPathName()
        except Exception:  # noqa: BLE001 - closing: the others still count
            continue
        if _answer(lambda: x.GetSaveFlag(), True) and not _answer(lambda: x.IsOpenedReadOnly(), False) and only(x):
            out.append(path)
    return out


def old_open():
    """Those of modified_open that were made in an older version."""
    return modified_open(converted) if _state["old"] is None else _state["old"]


@contextmanager
def one_reading():
    """The old open documents are read once for the block (many saves one after the other, nothing opened between)."""
    _state["old"] = old_open()
    try:
        yield
    finally:
        _state["old"] = None


def _references(d):
    """Paths of the open documents this one uses that a save could upgrade with it. In doubt, all the old ones."""
    own = _norm(d.GetPathName())
    old = [p for p in old_open() if _norm(p) != own]
    if not old:
        return []
    try:
        used = _used_by(d)
    except Exception:  # noqa: BLE001 - not readable
        return old
    return [p for p in old if _norm(p) in used] if any(used) else old


def would_upgrade(d, target=None, options=0):
    """Files a save would write in the new format although they were made in an older one. target: the path of a
    save-as (None = the document's own file). options: swSaveAsOptions_e."""
    own = d.GetPathName()
    if target and not _is_cad(target):
        return []                                  # an export
    same = not target or _norm(target) == _norm(own)
    out = []
    if same and converted(d):
        out.append(own)
    elif not same and os.path.exists(target) and _older_file(target, d):
        out.append(target)
    options = options if isinstance(options, int) else 0
    if _state["sw"] is not None and (options & REFERENCES or (not options & COPY and d.GetType() in (2, 3))):
        out += [p for p in _references(d) if p not in out]     # saving an assembly or a drawing can save its parts
    return out


def check_save(d, what, target=None, options=0):
    """Raise UpgradeRefused when this save would upgrade an older file, unless allow_upgrade() is on."""
    if not _state["allow"] and d is not None:
        _refuse(what, would_upgrade(d, target, options))


def check_save_all(what):
    """The same for a call that saves every modified document."""
    if not _state["allow"]:
        _refuse(what, old_open())


def _refuse(what, files):
    if files:
        more = f" and {len(files) - 5} more" if len(files) > 5 else ""
        raise UpgradeRefused(
            f"{what} refused, nothing was written: {', '.join(files[:5])}{more} was made in an older SolidWorks and is "
            "converted in memory only. This save would write it in the format of the running version, and the older "
            "SolidWorks could then no longer open it. If the user wants that: upgrade=True in the saving helpers, or "
            "`with allow_upgrade():` around a direct save.")


# ---------------------------------------------------------------- closing
def _properties(ext, name):
    pm = _cast(ext.CustomPropertyManager(name), "ICustomPropertyManager")
    return [(n, str(pm.Get4(n, False))) for n in pm.GetNames() or ()]


def _look(d):
    """What can be read cheaply of a document's state, or None if a reading failed."""
    try:
        ext, kind = _ext(d), d.GetType()
        fm = _cast(d.FeatureManager, "IFeatureManager")
        configs = list(d.GetConfigurationNames() or ()) if kind != 3 else []
        out = {"update stamp": d.GetUpdateStamp(), "needs rebuild": ext.NeedsRebuild2,
               "features": [_cast(f, "IFeature").Name for f in fm.GetFeatures(False) or ()],
               "configurations": configs,
               "custom properties": [(c, _properties(ext, c)) for c in ["", *configs]]}
        eq = _cast(d.GetEquationMgr(), "IEquationMgr") if kind != 3 else None
        out["equations"] = [eq.Equation(i) for i in range(eq.GetCount())] if eq is not None else []
        if kind == 1:
            part = _cast(d, "IPartDoc")
            out["material"] = [str(part.GetMaterialPropertyName2(c, "")) for c in configs]
            out["part colour"] = str(d.MaterialPropertyValues)
        elif kind == 2:
            comps = [_cast(c, "IComponent2") for c in _cast(d, "IAssemblyDoc").GetComponents(True) or ()]
            out["components"] = [(c.Name2, c.GetPathName(), c.GetSuppression2(), c.ReferencedConfiguration,
                                  str(_cast(c.Transform2, "IMathTransform").ArrayData) if c.Transform2 is not None else None)
                                 for c in comps]
        else:
            views = [_cast(v, "IView") for sheet in _cast(d, "IDrawingDoc").GetViews() or () for v in sheet]
            out["views"] = [(v.GetName2(), str(v.Position), v.ScaleDecimal, v.GetAnnotationCount()) for v in views]
        return out
    except Exception:  # noqa: BLE001
        return None


def note_opened(d, key=None):
    """Right after a script opened d without a window: remember what a document converted by that open looks like."""
    try:
        _edited.pop(key or _norm(d.GetPathName()), None)
        if d.GetSaveFlag() and converted(d):
            seen = _look(d)
            if seen is not None:
                _seen[key or _norm(d.GetPathName())] = seen
    except Exception:  # noqa: BLE001 - a missing note only means that the document is kept open later
        pass


def note_edited(d, what):
    """A helper is about to edit d: what it changes is not always something a reading shows."""
    try:
        _edited[_norm(d.GetPathName())] = what
    except Exception:  # noqa: BLE001 - closing
        pass


def forget(key):
    """Somebody else can have worked on it since (it was in a window)."""
    _seen.pop(key, None)


def prune(open_keys):
    for notes in (_seen, _edited):
        for k in [k for k in notes if k not in open_keys]:
            del notes[k]


def unsaved(d, look=True):
    """(kind, why): what is lost if d is closed without saving. CLEAN and CONVERTED: nothing, as far as can be known.
    EDITED: a real edit. UNKNOWN: converted from an older format, and an edit cannot be ruled out.
    look=False: no reading of the model (a SolidWorks that had a fault)."""
    if not d.GetSaveFlag():
        return CLEAN, ""
    if not converted(d):
        return EDITED, "unsaved changes"
    if _norm(d.GetPathName()) in _edited:
        return EDITED, f"edited by {_edited[_norm(d.GetPathName())]} since it was opened"
    was = _seen.get(_norm(d.GetPathName()))
    if was is None or not look:
        return UNKNOWN, ("converted from an older SolidWorks when it was opened; there is no reading of it from that "
                         "moment to compare with, so a real edit cannot be ruled out")
    now = _look(d)
    if now is None:
        return UNKNOWN, "converted from an older SolidWorks; its state could not be read again"
    diff = [k for k in was if was[k] != now.get(k)]
    if not diff:
        return CONVERTED, "only converted from an older SolidWorks"
    if set(diff) <= {"update stamp", "needs rebuild"}:
        return UNKNOWN, "converted from an older SolidWorks, and rebuilt or edited since it was opened"
    return EDITED, "changed since it was opened: " + ", ".join(diff)
