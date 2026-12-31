"""
Auto-cast: API members that return an untyped `object` come back already typed.

In the type library many members return `object` (VARIANT/IDispatch without a type).
pywin32 then hands back a late-bound object, on which `f.GetTypeName2()` fails with
"'str' object is not callable" and `f.GetNextFeature()` with "Member not found".
Agents wrote `cast(x.Member(), "IInterface")` thousands of times (Extension 804,
FeatureByName 479, GetStartPoint2 461, GetSurface 386, GetOpenDocumentByName 345,
ActiveDoc 272, ...) and still failed on the ones they forgot.

The table lists only members whose return type is fixed (one interface, or a list of
one interface), each checked against sldworks.tlb (tests/test_autocast.py reads the
generated wrappers of the installed version when they are present) and the API help.
Members a version does not have are skipped (NEWER). Members whose type depends on the
object (GetSpecificFeature2, GetDefinition, GetSelectedObject6...) are not cast:
cast them yourself.

Safety:
  - cast() of an already typed object returns it unchanged, so old scripts that cast
    by hand still work;
  - a failed cast returns the original object (the old behaviour), never raises;
  - set_enabled(False) turns it off for one script; the server does this for scripts
    that read no-argument methods without parentheses (the late-bound style), and
    SWMCP_AUTOCAST=0 turns it off for the whole server.
"""

import functools
import os

# (class, member) -> interface ; "[I...]" = array of that interface ; "(I...)" = tuple whose
# first item is an array of that interface (out-param calls like GetBodies3) ; "<I...>" = tuple
# whose first item is one object of that interface.
AUTO_CAST = {
    # application
    ("ISldWorks", "ActiveDoc"): "IModelDoc2",
    ("ISldWorks", "GetOpenDocumentByName"): "IModelDoc2",
    ("ISldWorks", "GetMathUtility"): "IMathUtility",
    ("ISldWorks", "NewDocument"): "IModelDoc2",
    ("ISldWorks", "GetDocuments"): "[IModelDoc2]",
    ("ISldWorks", "Frame"): "IFrame",
    ("ISldWorks", "ActivateDoc3"): "<IModelDoc2>",
    ("ISldWorks", "GetFirstDocument"): "IModelDoc2",
    ("ISldWorks", "GetModeler"): "IModeler",
    ("ISldWorks", "GetOpenDocSpec"): "IDocumentSpecification",
    # documents
    ("IModelDoc2", "FirstFeature"): "IFeature",
    ("IModelDoc2", "FeatureByPositionReverse"): "IFeature",
    ("IModelDoc2", "Parameter"): "IDimension",
    ("IModelDoc2", "GetActiveConfiguration"): "IConfiguration",
    ("IModelDoc2", "GetConfigurationByName"): "IConfiguration",
    ("IModelDoc2", "GetActiveSketch2"): "ISketch",
    ("IModelDoc2", "SelectionManager"): "ISelectionMgr",
    ("IModelDoc2", "ActiveView"): "IModelView",
    ("IModelDoc2", "AddDimension2"): "IDisplayDimension",
    ("IModelDoc2", "AddHorizontalDimension2"): "IDisplayDimension",
    ("IModelDoc2", "AddVerticalDimension2"): "IDisplayDimension",
    ("IModelDoc2", "AddRadialDimension2"): "IDisplayDimension",
    ("IModelDoc2", "AddDiameterDimension2"): "IDisplayDimension",
    ("IModelDoc2", "AddConfiguration3"): "IConfiguration",
    ("IModelDoc2", "GetFirstAnnotation2"): "IAnnotation",
    ("IModelDoc2", "GetNext"): "IModelDoc2",
    ("IConfiguration", "GetChildren"): "[IConfiguration]",
    ("IPartDoc", "FeatureByName"): "IFeature",
    ("IPartDoc", "FirstFeature"): "IFeature",
    ("IPartDoc", "GetBodies2"): "[IBody2]",
    ("IPartDoc", "FeatureById"): "IFeature",
    ("IAssemblyDoc", "FeatureByName"): "IFeature",
    ("IAssemblyDoc", "GetComponents"): "[IComponent2]",
    ("IAssemblyDoc", "GetEditTarget"): "IModelDoc2",
    ("IAssemblyDoc", "GetComponentByName2"): "IComponent2",
    ("IAssemblyDoc", "GetComponentByID"): "IComponent2",
    ("IAssemblyDoc", "CreateMate"): "IFeature",
    ("IDrawingDoc", "FeatureByName"): "IFeature",
    ("IDrawingDoc", "GetFirstView"): "IView",
    ("IDrawingDoc", "GetCurrentSheet"): "ISheet",
    ("IDrawingDoc", "ActiveDrawingView"): "IView",
    ("IDrawingDoc", "CreateDetailViewAt4"): "IView",
    ("ISheet", "GetViews"): "[IView]",
    ("IView", "GetNextView"): "IView",
    ("IView", "GetBaseView"): "IView",
    ("IView", "GetSketch"): "ISketch",
    ("IView", "GetNotes"): "[INote]",
    ("IView", "GetAnnotations"): "[IAnnotation]",
    ("IView", "GetDisplayDimensions"): "[IDisplayDimension]",
    ("IView", "GetVisibleComponents"): "[IComponent2]",
    ("IModelDocExtension", "CreateMassProperty2"): "IMassProperty2",
    ("IModelDocExtension", "GetAnnotations"): "[IAnnotation]",
    ("IModelDocExtension", "GetAdvancedSaveAsOptions"): "IAdvancedSaveAsOptions",
    # features
    ("IFeature", "GetNextFeature"): "IFeature",
    ("IFeature", "GetFirstSubFeature"): "IFeature",
    ("IFeature", "GetNextSubFeature"): "IFeature",
    ("IFeature", "GetChildren"): "[IFeature]",
    ("IFeature", "GetParents"): "[IFeature]",
    ("IFeature", "GetFaces"): "[IFace2]",
    ("IFeature", "GetAffectedFaces"): "[IFace2]",
    ("IFeature", "Parameter"): "IDimension",
    ("IFeature", "GetFirstDisplayDimension"): "IDisplayDimension",
    ("IFeature", "GetNextDisplayDimension"): "IDisplayDimension",
    ("IFeatureManager", "InsertRefPlane"): "IFeature",
    ("IFeatureManager", "FeatureFillet3"): "IFeature",
    ("IFeatureManager", "GetFeatures"): "[IFeature]",
    ("IFeatureFolder", "GetFeatures"): "[IFeature]",
    ("IBodyFolder", "GetBodies"): "[IBody2]",
    ("IDisplayDimension", "GetDimension"): "IDimension",
    ("IDisplayDimension", "GetAnnotation"): "IAnnotation",
    # components
    ("IComponent2", "GetModelDoc2"): "IModelDoc2",
    ("IComponent2", "GetBody"): "IBody2",
    ("IComponent2", "GetBodies2"): "[IBody2]",
    ("IComponent2", "GetBodies3"): "(IBody2)",
    ("IComponent2", "GetChildren"): "[IComponent2]",
    ("IComponent2", "CustomPropertyManager"): "ICustomPropertyManager",
    # geometry and topology
    ("IBody2", "GetFaces"): "[IFace2]",
    ("IBody2", "GetEdges"): "[IEdge]",
    ("IBody2", "GetVertices"): "[IVertex]",
    ("IBody2", "GetFeatures"): "[IFeature]",
    ("IBody2", "GetFirstFace"): "IFace2",
    ("IBody2", "Copy"): "IBody2",
    ("IFace2", "GetSurface"): "ISurface",
    ("IFace2", "GetFeature"): "IFeature",
    ("IFace2", "GetBody"): "IBody2",
    ("IFace2", "GetNextFace"): "IFace2",
    ("IFace2", "GetEdges"): "[IEdge]",
    ("IFace2", "GetLoops"): "[ILoop2]",
    ("IFace2", "GetFirstLoop"): "ILoop2",
    ("ILoop2", "GetNext"): "ILoop2",
    ("ILoop2", "GetFace"): "IFace2",
    ("ILoop2", "GetEdges"): "[IEdge]",
    ("ILoop2", "GetVertices"): "[IVertex]",
    ("ILoop2", "GetCoEdges"): "[ICoEdge]",
    ("ILoop2", "GetFirstCoEdge"): "ICoEdge",
    ("IEdge", "GetCurve"): "ICurve",
    ("IEdge", "GetStartVertex"): "IVertex",
    ("IEdge", "GetEndVertex"): "IVertex",
    ("IEdge", "GetTwoAdjacentFaces2"): "[IFace2]",
    ("ICoEdge", "GetCurve"): "ICurve",
    ("ICoEdge", "GetEdge"): "IEdge",
    ("ICoEdge", "GetLoop"): "ILoop2",
    ("ICoEdge", "GetNext"): "ICoEdge",
    ("ICoEdge", "GetPartner"): "ICoEdge",
    ("IVertex", "GetAdjacentFaces"): "[IFace2]",
    ("ICurve", "Copy"): "ICurve",
    # sketches
    ("ISketch", "GetSketchSegments"): "[ISketchSegment]",
    ("ISketch", "GetSketchPoints2"): "[ISketchPoint]",
    ("ISketch", "GetSketchContours"): "[ISketchContour]",
    ("ISketch", "GetSketchRegions"): "[ISketchRegion]",
    ("ISketch", "GetSketchPaths"): "[ISketchPath]",
    ("ISketch", "GetSketchSlots"): "[ISketchSlot]",
    ("ISketchManager", "CreateCenterRectangle"): "[ISketchSegment]",
    ("ISketchManager", "CreateCornerRectangle"): "[ISketchSegment]",
    ("ISketchManager", "CreatePolygon"): "[ISketchSegment]",
    ("ISketchRelationManager", "GetRelations"): "[ISketchRelation]",
    ("ISketchRelation", "GetDisplayDimension"): "IDisplayDimension",
    ("ISketchPoint", "GetRelations"): "[ISketchRelation]",
    ("ISketchSegment", "GetRelations"): "[ISketchRelation]",
    ("ISketchSpline", "GetPoints2"): "[ISketchPoint]",
    ("ISketchSegment", "GetCurve"): "ICurve",
    ("ISketchLine", "GetStartPoint2"): "ISketchPoint",
    ("ISketchLine", "GetEndPoint2"): "ISketchPoint",
    ("ISketchArc", "GetStartPoint2"): "ISketchPoint",
    ("ISketchArc", "GetEndPoint2"): "ISketchPoint",
    ("ISketchArc", "GetCenterPoint2"): "ISketchPoint",
    ("ISketchEllipse", "GetStartPoint2"): "ISketchPoint",
    ("ISketchEllipse", "GetEndPoint2"): "ISketchPoint",
    ("ISketchEllipse", "GetCenterPoint2"): "ISketchPoint",
    # math
    ("IMathUtility", "CreatePoint"): "IMathPoint",
    ("IMathUtility", "CreateVector"): "IMathVector",
    ("IMathUtility", "CreateTransform"): "IMathTransform",
    ("IMathTransform", "Inverse"): "IMathTransform",
    ("IMathTransform", "Multiply"): "IMathTransform",
    ("IMathPoint", "MultiplyTransform"): "IMathPoint",
    ("IMathVector", "MultiplyTransform"): "IMathVector",
    ("IMathUtility", "CreateTransformRotateAxis"): "IMathTransform",
    ("IMathPoint", "AddVector"): "IMathPoint",
    ("IMathPoint", "SubtractVector"): "IMathPoint",
    ("IMathPoint", "Subtract"): "IMathVector",
    ("IMathPoint", "Scale"): "IMathPoint",
    ("IMathPoint", "ConvertToVector"): "IMathVector",
    ("IMathVector", "Add"): "IMathVector",
    ("IMathVector", "Subtract"): "IMathVector",
    ("IMathVector", "Cross"): "IMathVector",
    ("IMathVector", "Scale"): "IMathVector",
    ("IMathVector", "ConvertToPoint"): "IMathPoint",
    # interference
    ("IInterferenceDetectionMgr", "GetInterferences"): "[IInterference]",
    ("IInterference", "GetInterferenceBody"): "IBody2",
    ("IInterference", "Components"): "[IComponent2]",
}

# entries SolidWorks 2025 does not have: skipped there
NEWER = {("IAssemblyDoc", "GetComponentByName2")}

_state = {"enabled": os.environ.get("SWMCP_AUTOCAST", "1") != "0", "installed": {}, "cast": None}


def set_enabled(flag):
    """Turn auto-cast on or off (the server toggles it per script). Returns the old value."""
    old = _state["enabled"]
    _state["enabled"] = bool(flag) and os.environ.get("SWMCP_AUTOCAST", "1") != "0"
    return old


def enabled():
    return _state["enabled"]


def _convert(value, target, cast):
    if not _state["enabled"] or value is None:
        return value
    try:
        if target.startswith("["):
            iface = target[1:-1]
            if isinstance(value, (tuple, list)):
                return tuple(_one(v, iface, cast) for v in value)
            return value
        if target.startswith("("):
            iface = target[1:-1]
            if isinstance(value, tuple) and value and isinstance(value[0], (tuple, list)):
                return (tuple(_one(v, iface, cast) for v in value[0]),) + tuple(value[1:])
            if isinstance(value, (tuple, list)) and value and not isinstance(value[0], (tuple, list)):
                return tuple(_one(v, iface, cast) for v in value)
            return value
        if target.startswith("<"):
            iface = target[1:-1]
            return (_one(value[0], iface, cast),) + value[1:] if isinstance(value, tuple) and value else _one(value, iface, cast)
        return _one(value, target, cast)
    except Exception:  # noqa: BLE001 - auto-cast never makes a call fail
        return value


def _one(v, iface, cast):
    if v is None:
        return None
    try:
        return cast(v, iface)
    except Exception:  # noqa: BLE001
        return v


def install(mod, cast):
    """Patch the generated wrapper classes of `mod` (the sldworks gen_py module).
    Idempotent. Returns the list of (class, member) actually patched."""
    _state["cast"] = cast
    done = []
    for (cname, member), target in AUTO_CAST.items():
        cls = getattr(mod, cname, None)
        key = (id(mod), cname, member)
        if cls is None:
            continue
        if key in _state["installed"]:
            done.append((cname, member))
            continue
        orig = cls.__dict__.get(member)
        if callable(orig):
            @functools.wraps(orig)
            def method(self, *a, __orig=orig, __t=target, **k):
                return _convert(__orig(self, *a, **k), __t, _state["cast"])
            setattr(cls, member, method)
            _state["installed"][key] = ("method", orig)
            done.append((cname, member))
            continue
        pmap = getattr(cls, "_prop_map_get_", None) or {}
        if member in pmap:
            args = pmap[member]

            def getter(self, __args=args, __t=target):
                return _convert(self._ApplyTypes_(*__args), __t, _state["cast"])
            setattr(cls, member, property(getter))
            _state["installed"][key] = ("property", None)
            done.append((cname, member))
    return done


def uninstall(mod):
    """Undo install() (used by tests)."""
    for (mid, cname, member), (kind, orig) in list(_state["installed"].items()):
        if mid != id(mod):
            continue
        cls = getattr(mod, cname, None)
        if cls is None:
            continue
        if kind == "method":
            setattr(cls, member, orig)
        else:
            try:
                delattr(cls, member)
            except AttributeError:
                pass
        del _state["installed"][(mid, cname, member)]
