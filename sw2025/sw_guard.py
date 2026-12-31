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
import sw_hidden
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


# (class, member) -> where the files it writes are named, comma between:
#   "self"  the document's own path          "arg0", "arg1"...  that argument, a path or an array of paths
#   "pack"  what the Pack and Go object says  "data"  the path inside a publishing data object
#   "none"  not known before the call         "?arg1"  a file only when that argument is given (else a mere edit, a print)
#   "img:arg0"  a picture: allowed on a read-only server, never under a denied path
#   "command"  a menu command, looked at only when it is one of SAVE_COMMANDS          "all"  every modified document
API_WRITES = {
    ("IModelDoc2", "Save"): "self", ("IModelDoc2", "Save2"): "self", ("IModelDoc2", "Save3"): "self",
    ("IModelDoc2", "SaveSilent"): "self",
    ("IModelDoc2", "SaveAs"): "arg0", ("IModelDoc2", "SaveAs2"): "arg0", ("IModelDoc2", "SaveAs3"): "arg0",
    ("IModelDoc2", "SaveAs4"): "arg0", ("IModelDoc2", "SaveAsSilent"): "arg0",
    ("IModelDoc2", "SaveBMP"): "img:arg0", ("IModelDoc2", "PrintOut2"): "?arg7",
    ("IModelDoc", "Save"): "self", ("IModelDoc", "Save2"): "self", ("IModelDoc", "SaveSilent"): "self",
    ("IModelDoc", "SaveAs"): "arg0", ("IModelDoc", "SaveAs2"): "arg0", ("IModelDoc", "SaveAs3"): "arg0",
    ("IModelDoc", "SaveAsSilent"): "arg0", ("IModelDoc", "SaveBMP"): "img:arg0", ("IModelDoc", "PrintOut2"): "?arg7",
    ("IModelDocExtension", "SaveAs"): "arg0", ("IModelDocExtension", "SaveAs2"): "arg0",
    ("IModelDocExtension", "SaveAs3"): "arg0", ("IModelDocExtension", "SaveDeFeaturedFile"): "arg0",
    ("IModelDocExtension", "SavePackAndGo"): "pack", ("IModelDocExtension", "RenameDocument"): "self",
    ("IModelDocExtension", "SaveTo3DExperience"): "self", ("IModelDocExtension", "SaveAndFreeze"): "self",
    ("IModelDocExtension", "PublishSTEP242File"): "arg0", ("IModelDocExtension", "PublishSTEP242File2"): "data",
    ("IModelDocExtension", "PublishTo3DPDF"): "data", ("IModelDocExtension", "SaveDraftingStandard"): "arg0",
    ("IModelDocExtension", "CreatePresentation"): "arg0", ("IModelDocExtension", "CreatePresentation2"): "arg0",
    ("IModelDocExtension", "PrintOut"): "?arg5", ("IModelDocExtension", "PrintOut2"): "?arg4",
    ("IModelDocExtension", "PrintOut3"): "?arg4", ("IModelDocExtension", "PrintOut4"): "?arg1",
    ("IModelDocExtension", "IPrintOut2"): "?arg5", ("IModelDocExtension", "IPrintOut3"): "?arg5",
    ("IPartDoc", "SaveToFile"): "none", ("IPartDoc", "SaveToFile2"): "arg0", ("IPartDoc", "SaveToFile3"): "arg0",
    ("IPartDoc", "ExportToDWG"): "arg0", ("IPartDoc", "ExportToDWG2"): "arg0",
    ("IPartDoc", "IExportToDWG"): "arg0", ("IPartDoc", "IExportToDWG2"): "arg0",
    ("IPartDoc", "ExportFlatPatternView"): "arg0",
    ("IAssemblyDoc", "SaveIsolate"): "self", ("IAssemblyDoc", "MakeIndependent"): "arg0",
    ("IAssemblyDoc", "MakeAssemblyFromSelectedComponents"): "arg0",
    ("IAssemblyDoc", "InsertNewPart2"): "arg0", ("IAssemblyDoc", "InsertNewAssembly"): "arg0",
    ("IComponent2", "SaveVirtualComponent"): "arg0",
    ("IFeatureManager", "CreateSaveBodyFeature"): "?arg1,?arg2", ("IFeatureManager", "InsertSaveOutBodies"): "none",
    ("IFeatureManager", "PostSplitBody"): "?arg3", ("IFeatureManager", "PostSplitBody2"): "?arg3",
    ("ISaveBodyFeatureData", "AddSaveBodies"): "?arg1",
    ("ISldWorks", "CopyDocument"): "arg1,arg3", ("ISldWorks", "ICopyDocument"): "arg1,arg4",
    ("ISldWorks", "MoveDocument"): "arg0,arg1,arg2,arg3", ("ISldWorks", "IMoveDocument"): "arg0,arg1,arg3,arg4",
    ("ISldWorks", "ReplaceReferencedDocument"): "arg0", ("ISldWorks", "CheckpointConvertedDocument"): "arg0",
    ("ISldWorks", "CreatePrunedModelArchive"): "arg1", ("ISldWorks", "RunBatchSaveProcess"): "all",
    ("ISldWorks", "RunCommand"): "command", ("IModelDocExtension", "RunCommand"): "command",
    ("IJournalManager", "RunCommand"): "command",
    ("ISldWorks", "SaveSettings"): "arg0", ("ISldWorks", "ExportHoleWizardItem"): "arg1",
    ("ISldWorks", "ExportToolboxItem"): "arg1",
    ("IRayTraceRenderer", "RenderToFile"): "img:arg0",
    ("ITableAnnotation", "SaveAsPDF"): "arg0", ("ITableAnnotation", "SaveAsTemplate"): "arg0",
    ("ITableAnnotation", "SaveAsText"): "arg0", ("ITableAnnotation", "SaveAsText2"): "arg0",
    ("IBomTableAnnotation", "SaveAsExcel"): "arg0", ("IDesignTable", "SaveAsExcelFile"): "arg0",
    ("IDimPatternFeatureData", "ExportToExcel"): "arg0", ("ISheet", "SaveFormat"): "arg0",
    ("ISketchBlockDefinition", "Save"): "arg0", ("IDrawingDoc", "SaveBlock"): "arg0",
    ("IDrawingDoc", "SaveCustomSymbol"): "arg0", ("IDrawingDoc", "SaveLineStyles"): "arg0",
    ("IAnnotation", "SaveStyle"): "arg1", ("IInterferenceDetectionMgr", "ExportResults"): "arg0",
    ("IRoutingSettings", "SaveRoutingSettingsToFile"): "arg0", ("IAdvancedSelectionCriteria", "SaveCriteria"): "arg0",
    ("IFreePointCurveFeatureData", "SavePointsToFile"): "arg0", ("ITablePatternFeatureData", "SavePointsToFile"): "arg0",
    ("IJournalManager", "ExportSwSettings"): "arg0", ("IJournalManager", "WriteJournalToMacro"): "arg0",
}

# members that can write an older document in this version's format (sw_version.check_save)
UPGRADES = {"Save", "Save2", "Save3", "SaveSilent", "SaveTo3DExperience", "SaveAndFreeze",
            "SaveAs", "SaveAs2", "SaveAs3", "SaveAs4", "SaveAsSilent", "CheckpointConvertedDocument"}

# swCommands_e: Save, SaveAll, SaveAs, Save_Comp, SaveWithOptions, SaveLocally
SAVE_COMMANDS, SAVE_ALL = {2, 19, 620, 2118, 3456, 3457}, 19

_installed = {}


def _params(orig):
    code = inspect.unwrap(orig).__code__
    return code.co_varnames[1:code.co_argcount]


def _call(orig, a, k):
    """{parameter name or position: value} of one call, whether given by position or by name."""
    names = _params(orig)
    return {**dict(enumerate(a)), **dict(zip(names, a)), **k, **{names.index(n): v for n, v in k.items() if n in names}}


def _doc_of(obj):
    """The document a member acts on (an extension and an assembly do not give a path themselves), or None."""
    if hasattr(obj, "GetPathName"):
        return obj
    try:
        d = getattr(obj, "Document", None)
        return d if d is not None else sw_version.as_document(obj)
    except Exception:  # noqa: BLE001
        return None


def _paths(v):
    """The path strings in an argument: a string, an array of them, a VARIANT around either."""
    v = getattr(v, "value", v)
    if isinstance(v, (str, os.PathLike)):
        return [os.fspath(v)] if os.fspath(v) else []
    return [p for x in v for p in _paths(x)] if isinstance(v, (list, tuple)) else []


def _pack_targets(pack):
    """Folder or zip of a Pack and Go, and each file name set in it."""
    out = []
    for read in (lambda: pack.GetSaveToName(), lambda: pack.GetDocumentSaveToNames()[1]):
        try:
            out += _paths(read())
        except Exception:  # noqa: BLE001
            pass
    return out


def _saves_all(how, call):
    return how == "all" or (how == "command" and call.get(0) == SAVE_ALL)


def _commanded(self):
    """The documents a menu command can act on: the one of this extension, the one the scripts work on, and the one in
    front in SolidWorks (a document without a window never is)."""
    sw = self if hasattr(self, "GetDocuments") else sw_version.application()
    docs = [_doc_of(self) if sw is not self else None]
    if sw is not None:
        docs += [sw.ActiveDoc, sw_hidden._real_active(sw)]
    return [d for d in docs if d is not None]


def _targets(self, how, call):
    """Paths one part of an API_WRITES entry names."""
    if how == "none":
        return []
    if _saves_all(how, call):
        return sw_version.modified_open()
    if how == "command":
        return _paths([_path_of(d) or "" for d in _commanded(self)])
    if how == "self":
        return _paths(_path_of(_doc_of(self)))
    if how == "pack":
        return _pack_targets(call.get(0))
    if how == "data":
        return _paths(next((getattr(call.get(0), n) for n in ("FilePath", "PublishFileName") if hasattr(call.get(0), n)), None))
    return _paths(call.get(int(how[3:])))


def _check_call(self, hows, name, call):
    for how in hows.split(","):
        image, only_if_given = how.startswith("img:"), how.startswith("?")
        found = _targets(self, how.removeprefix("img:").removeprefix("?"), call)
        if not found and not image and not only_if_given:
            refuse_if_readonly(name)
        for p in found:
            (check_write if image else check_model_write)(p, name)


def _check_upgrade(self, how, name, call):
    cname, member = name.split(".")
    if _saves_all(how, call):
        sw_version.check_save_all(name)
        return
    if how == "command":
        for d in _commanded(self):
            sw_version.check_save(sw_version.as_document(d) or d, name)
        return
    if member not in UPGRADES or cname not in ("IModelDoc", "IModelDoc2", "IModelDocExtension", "ISldWorks"):
        return
    if member == "CheckpointConvertedDocument":     # writes the converted file, even a read-only one
        d = self.GetOpenDocumentByName(call.get(0))
        sw_version.check_save(sw_version.as_document(d) if d is not None else None, name, options=sw_version.COPY)
        return
    options = call.get("Options")
    options = options if isinstance(options, int) else 0
    if call.get("SaveAsCopy"):
        options |= sw_version.COPY
    sw_version.check_save(_doc_of(self), name, call.get(0) if member.startswith("SaveAs") else None, options)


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
            call = _call(__orig, a, k)
            if __how == "command" and call.get(0) not in SAVE_COMMANDS:
                return __orig(self, *a, **k)
            if not __how.startswith("img:"):
                sw_fault.refuse_if_faulted(__name)
            if readonly() or deny_paths():
                _check_call(self, __how, __name, call)
            _check_upgrade(self, __how, __name, call)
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
