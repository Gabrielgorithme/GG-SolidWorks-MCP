"""
Server-side write guard: read-only mode and a deny-path list.

  SWMCP_READONLY=1 (or the start flag --readonly)
      Every SolidWorks save, save-as, export and document copy or move call is refused
      (PermissionError with a clear message), and so are the toolbox helpers that
      change or write a model (save_verified, save_watched, save_dirty, export_step, set_dim, rename,
      fillet_reapply, sketch_define, sketch_spline_redraw, sketch_delete_unused,
      backup_zip). open_doc opens read-only. Measuring, reading back and studies that
      restore what they move (sweep) still work; no CAD file is written but the throw-away
      copy a helper works on (patch_audit, edit_test), which it deletes at the end.
      Meant for a second PC that only checks copies.

  SWMCP_DENY_PATHS=<dir1>;<dir2>   (os.pathsep-separated)
      In any mode, no save, save-as, export, copy or Python open() for writing may target
      a file under these folders (e.g. a synced cloud folder that must not be written
      from this machine).

  Older documents
      In any mode, a save that would write a document made in an older SolidWorks in the
      running version's format is refused (sw_version.UpgradeRefused), unless it is inside
      `with allow_upgrade():`.

Enforced at the API level (the generated wrapper methods are patched), not by
scanning the script text, so a renamed variable or a helper cannot get around it by
accident. It is a guard against mistakes, not a sandbox: a script that deliberately
uses os or shutil to write files is not stopped (the client-side check covers that).
"""

import functools
import inspect
import os
import sys

import sw_fault
import sw_version


class ReadOnlyError(PermissionError):
    """Refused because the server runs read-only."""


class DeniedPathError(PermissionError):
    """Refused because the target is under a denied path."""


def _flag():
    return os.environ.get("SWMCP_READONLY", "").strip().lower() in ("1", "true", "yes", "on") \
        or "--readonly" in sys.argv


def readonly():
    return _flag()


def deny_paths():
    raw = os.environ.get("SWMCP_DENY_PATHS", "")
    return [os.path.normcase(os.path.abspath(p.strip())) for p in raw.split(os.pathsep) if p.strip()]


def denied(path):
    """True when `path` is under one of SWMCP_DENY_PATHS."""
    if not path or not isinstance(path, str):
        return False
    p = os.path.normcase(os.path.abspath(path))
    for d in deny_paths():
        if p == d or p.startswith(d.rstrip("\\/") + os.sep):
            return True
    return False


_scratch = set()        # copies a helper made for itself: writing them is not writing the user's files


def allow_scratch(path):
    """A helper's own throw-away copy may be written and edited on a read-only server (never under a denied path)."""
    check_write(path, "scratch copy")
    _scratch.add(os.path.normcase(os.path.abspath(path)))


def end_scratch(path):
    _scratch.discard(os.path.normcase(os.path.abspath(path)))


def is_scratch(path):
    return bool(path) and isinstance(path, str) and os.path.normcase(os.path.abspath(path)) in _scratch


def _path_of(doc):
    try:
        return doc.GetPathName()
    except Exception:  # noqa: BLE001
        return None


def refuse_if_readonly(what, doc=None):
    """doc: the document about to change; a helper's own scratch copy is allowed."""
    if readonly() and not is_scratch(_path_of(doc)):
        raise ReadOnlyError(f"{what} refused: this SolidWorks server is read-only (SWMCP_READONLY). "
                            "Measure and read back only; edits and saves are done on the main PC.")


def check_write(path, what="write"):
    """Raise when writing `path` is not allowed (denied path, in any mode)."""
    if denied(path):
        raise DeniedPathError(f"{what} to {path} refused: the folder is in SWMCP_DENY_PATHS.")


def check_model_write(path, what):
    """A CAD file write (save, save-as, export): refused when read-only or denied."""
    if not is_scratch(path):
        refuse_if_readonly(what)
    check_write(path, what)


# (class, member, how to find the target path): "self" = the document's own path,
# "arg0" = first argument, "arg1" = second argument
API_WRITES = {
    ("IModelDoc2", "Save"): "self", ("IModelDoc2", "Save2"): "self", ("IModelDoc2", "Save3"): "self",
    ("IModelDoc2", "SaveSilent"): "self",
    ("IModelDoc2", "SaveAs"): "arg0", ("IModelDoc2", "SaveAs2"): "arg0", ("IModelDoc2", "SaveAs3"): "arg0",
    ("IModelDoc2", "SaveAs4"): "arg0", ("IModelDoc2", "SaveAsSilent"): "arg0",
    ("IModelDocExtension", "SaveAs"): "arg0", ("IModelDocExtension", "SaveAs2"): "arg0",
    ("IModelDocExtension", "SaveAs3"): "arg0", ("IModelDocExtension", "SaveDeFeaturedFile"): "arg0",
    ("IModelDocExtension", "SavePackAndGo"): "self", ("IModelDocExtension", "RenameDocument"): "self",
    ("IModelDocExtension", "SaveTo3DExperience"): "self",
    ("IPartDoc", "SaveToFile"): "arg0", ("IPartDoc", "SaveToFile2"): "arg0", ("IPartDoc", "SaveToFile3"): "arg0",
    ("IPartDoc", "ExportToDWG"): "arg0", ("IPartDoc", "ExportToDWG2"): "arg0",
    ("IAssemblyDoc", "SaveIsolate"): "self", ("IComponent2", "SaveVirtualComponent"): "arg0",
    ("ISldWorks", "CopyDocument"): "arg1",
    ("ISldWorks", "MoveDocument"): "arg1",
    ("ISldWorks", "ReplaceReferencedDocument"): "arg0",
}

# members that can write an older document in this version's format (sw_version.check_save)
UPGRADES = {"Save", "Save2", "Save3", "SaveSilent", "SaveTo3DExperience",
            "SaveAs", "SaveAs2", "SaveAs3", "SaveAs4", "SaveAsSilent"}

_installed = {}


def _call(orig, a, k):
    """{parameter name: value} of one call, whether given by position or by name."""
    code = inspect.unwrap(orig).__code__
    return {**dict(zip(code.co_varnames[1:code.co_argcount], a)), **k}


def _doc_of(obj):
    """The document a member acts on (an extension and an assembly do not give a path themselves), or None."""
    if hasattr(obj, "GetPathName"):
        return obj
    try:
        d = getattr(obj, "Document", None)
        return d if d is not None else sw_version.as_document(obj)
    except Exception:  # noqa: BLE001
        return None


def _target(self, how, args):
    if how == "self":
        try:
            return self.GetPathName()
        except Exception:  # noqa: BLE001
            return None
    i = int(how[3:])
    return args[i] if len(args) > i and isinstance(args[i], str) else None


def _check_upgrade(self, name, orig, call):
    cname, member = name.split(".")
    if member not in UPGRADES or not cname.startswith("IModelDoc"):
        return
    options = call.get("Options")
    options = options if isinstance(options, int) else 0
    if call.get("SaveAsCopy"):
        options |= sw_version.COPY
    target = call.get(inspect.unwrap(orig).__code__.co_varnames[1]) if member.startswith("SaveAs") else None
    sw_version.check_save(_doc_of(self), name, target, options)


def install(mod):
    """Patch the save / export / copy members of the generated wrappers. Idempotent.
    The check runs at call time, so changing the environment later takes effect."""
    done = []
    for (cname, member), how in API_WRITES.items():
        cls = getattr(mod, cname, None)
        key = (id(mod), cname, member)
        if cls is None:
            continue
        if key in _installed:
            done.append((cname, member))
            continue
        orig = cls.__dict__.get(member)
        if not callable(orig):
            continue

        @functools.wraps(orig)
        def guarded(self, *a, __orig=orig, __how=how, __name=f"{cname}.{member}", **k):
            sw_fault.refuse_if_faulted(__name)
            if readonly() or deny_paths():
                check_model_write(_target(self, __how, a), __name)
            _check_upgrade(self, __name, __orig, _call(__orig, a, k))
            return __orig(self, *a, **k)
        setattr(cls, member, guarded)
        _installed[key] = orig
        done.append((cname, member))
    return done


def uninstall(mod):
    for (mid, cname, member), orig in list(_installed.items()):
        if mid == id(mod) and getattr(mod, cname, None) is not None:
            setattr(getattr(mod, cname), member, orig)
            del _installed[(mid, cname, member)]


def guarded_open(orig_open=open):
    """open() for scripts: writing under a denied path is refused; in read-only mode,
    writing a SolidWorks file is refused too."""
    def _open(file, mode="r", *a, **k):
        if isinstance(file, (str, bytes, os.PathLike)) and any(c in mode for c in "wax+"):
            path = os.fsdecode(file)
            check_write(path, "open for writing")
            if readonly() and os.path.splitext(path)[1].lower() in (".sldprt", ".sldasm", ".slddrw"):
                refuse_if_readonly(f"writing {path}")
        return orig_open(file, mode, *a, **k)
    return _open


def status():
    return {"readonly": readonly(), "deny_paths": len(deny_paths())}
