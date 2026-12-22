"""No viewport and no feature-tree redraw while a script runs (SolidWorks 2025+).

Why: SolidWorks sometimes crashed while it repainted its own window during long scripts
(graphics driver frames, or the feature tree being rebuilt right after CloseDoc). Before,
only the view that was active when the script STARTED was frozen; every document opened or
activated later drew normally.

begin(sw, cast) freezes every document that has a window, install(mod) patches the members
that open, activate, reload or close a document so the one that comes to the front is frozen
too (raw API calls and helpers alike), and the function begin() returns puts everything back.

API members used, from the API help installed with SolidWorks 2025:
  IFeatureManager.EnableFeatureTree        documented: the tree is not updated while False
  IFeatureManager.EnableFeatureTreeWindow  documented: blocks user clicks in that stale tree
  IModelView.EnableGraphicsUpdate          documented only for selections ("refresh the model
                                           view during a selection"); during rebuilds it is
                                           expected to help, not promised
  ISldWorks.CommandInProgress              documented: "reduces the number of updates"
Not covered: the first paint of a window inside OpenDoc6 / ActivateDoc3 itself (the flags
belong to the document, which has no window before), and SolidWorks' other panes.

The three flags belong to the session, not to the file: nothing is saved or left in the user's
settings. Restoring sets them to True whatever they were, so a script also repairs what a
killed server left frozen. SWMCP_FREEZE_TREE=0 leaves the feature tree alone.
"""
import functools
import os

# Members after which another document may be in front, or a document has new COM objects.
SWITCHES = {
    "ISldWorks": ("OpenDoc", "OpenDoc2", "OpenDoc3", "OpenDoc4", "OpenDoc6", "OpenDoc7", "OpenDocSilent",
                  "OpenModelConfiguration", "LoadFile", "LoadFile2", "LoadFile3", "LoadFile4",
                  "NewDocument", "NewPart", "NewAssembly", "NewDrawing", "NewDrawing2", "CreateNewWindow",
                  "ActivateDoc", "ActivateDoc2", "ActivateDoc3",
                  "CloseDoc", "QuitDoc", "CloseAllDocuments", "CloseAndReopen", "CloseAndReopen2"),
    "IModelDocExtension": ("ReloadOrReplace",),
}

_installed = {}
_cur = None  # the running freeze; every COM call is on the server's single COM thread


def tree_enabled():
    return os.environ.get("SWMCP_FREEZE_TREE", "1") != "0"


class _Freeze:
    def __init__(self, sw, cast):
        self.sw, self.cast = sw, cast
        self.switched = False

    # ---- one document. Each flag on its own: one failure never keeps the others from being set.
    @staticmethod
    def _put(obj, name, on, errs):
        try:
            if bool(getattr(obj, name)) != on:
                setattr(obj, name, on)
        except Exception as e:  # noqa: BLE001
            errs.append(f"{name}: {type(e).__name__}: {str(e)[:120]}")

    def set_views(self, doc, on):
        errs = []
        try:
            vs = self.cast(doc.Extension, "IModelDocExtension").GetModelViews()
        except Exception:  # noqa: BLE001
            vs = None
        try:
            for v in vs or [doc.ActiveView]:
                if v is not None:
                    self._put(self.cast(v, "IModelView"), "EnableGraphicsUpdate", on, errs)
        except Exception as e:  # noqa: BLE001
            errs.append(f"views: {type(e).__name__}: {str(e)[:120]}")
        return errs

    def set_tree(self, doc, on):
        errs = []
        try:
            fm = self.cast(doc.FeatureManager, "IFeatureManager")
        except Exception as e:  # noqa: BLE001
            return [f"FeatureManager: {type(e).__name__}: {str(e)[:120]}"]
        if fm is not None:
            for name in ("EnableFeatureTree", "EnableFeatureTreeWindow"):
                self._put(fm, name, on, errs)
        return errs

    def freeze(self, doc):
        """A document that cannot be frozen just draws, as before."""
        if doc is not None:
            self.set_views(doc, False)
            if tree_enabled():
                self.set_tree(doc, False)

    def thaw(self, doc, views=True):
        """Drawing back on; returns the errors."""
        return (self.set_views(doc, True) if views else []) + self.set_tree(doc, True)

    # ---- all documents
    def active(self):
        return self.cast(self.sw.ActiveDoc, "IModelDoc2")

    def docs(self):
        """Fresh pointers each time: one kept from before a CloseDoc must not be used again."""
        try:
            return [self.cast(d, "IModelDoc2") for d in (self.sw.GetDocuments() or ())]
        except Exception:  # noqa: BLE001
            d = self.active()
            return [d] if d is not None else []

    @staticmethod
    def has_window(doc):
        try:
            return bool(doc.Visible)
        except Exception:  # noqa: BLE001
            return True

    def freeze_all(self):
        for d in self.docs():
            if self.has_window(d):
                self.freeze(d)

    def freeze_active(self):
        self.switched = True
        try:
            self.freeze(self.active())
        except Exception:  # noqa: BLE001
            pass

    def thaw_all(self):
        """A document whose window was closed can still be loaded (an open assembly uses it): its
        tree is switched back on too, or it would be dead the next time the user opens it."""
        errs = []
        for d in self.docs():
            window = self.has_window(d)
            if window or self.switched:
                errs += self.thaw(d, views=window)
        return errs


def begin(sw, cast):
    """Freeze every document window. Returns restore() -> list of errors (empty = all back).
    Neither ever raises. A nested begin() does nothing: the outer one restores."""
    global _cur
    if _cur is not None:
        return lambda: []
    f = _cur = _Freeze(sw, cast)
    try:
        f.freeze_all()
    except Exception:  # noqa: BLE001
        pass

    def restore():
        global _cur
        _cur = None  # first: whatever fails below, later calls draw normally
        try:
            return f.thaw_all()
        except Exception as e:  # noqa: BLE001 - SolidWorks gone
            return [f"{type(e).__name__}: {str(e)[:120]}"]
    return restore


def thaw_doc(doc, cast):
    """Drawing back on for one document outside a script (sw_screenshot, after a server was
    killed in the middle of a script). Never raises."""
    if _cur is None and doc is not None:
        _Freeze(None, cast).thaw(doc)


# ---------------------------------------------------------------- patches (same pattern as sw_guard)
def _switching(orig):
    @functools.wraps(orig)
    def method(self, *a, **k):
        try:
            return orig(self, *a, **k)
        finally:  # a failed open can change the front document too
            if _cur is not None:
                _cur.freeze_active()
    return method


def _capturing(orig):
    """SaveBMP inside a script: the view is drawn for the picture, then frozen again."""
    @functools.wraps(orig)
    def method(self, *a, **k):
        f = _cur
        if f is None:
            return orig(self, *a, **k)
        try:
            f.set_views(self, True)
            self.GraphicsRedraw2()  # the frozen view may be out of date
        except Exception:  # noqa: BLE001
            pass
        try:
            return orig(self, *a, **k)
        finally:
            f.freeze(self)
    return method


def install(mod):
    """Patch the generated wrappers of `mod`. Idempotent. Returns the (class, member) patched."""
    done = []
    todo = [(c, m, _switching) for c, ms in SWITCHES.items() for m in ms] + [("IModelDoc2", "SaveBMP", _capturing)]
    for cname, member, wrap in todo:
        cls = getattr(mod, cname, None)
        key = (id(mod), cname, member)
        if cls is None:
            continue
        if key not in _installed:
            orig = cls.__dict__.get(member)
            if not callable(orig):
                continue
            setattr(cls, member, wrap(orig))
            _installed[key] = orig
        done.append((cname, member))
    return done


def uninstall(mod):
    """Undo install() (used by tests)."""
    for (mid, cname, member), orig in list(_installed.items()):
        if mid == id(mod) and getattr(mod, cname, None) is not None:
            setattr(getattr(mod, cname), member, orig)
            del _installed[(mid, cname, member)]
