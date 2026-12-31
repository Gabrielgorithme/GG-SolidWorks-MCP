"""
Sketches a person can edit (SolidWorks 2025+), loaded by sw_helpers.py like cad_tools.py.

"Fully defined" is not enough: a sketch with 26 dimensions named D1..D26 worth 4.7439 or 12.0886 is
green and nobody can edit it (Gabriel, 2026-12-23). Here the agent states the intent (lines, arcs,
relations, NAMED dimensions with round values) and SolidWorks computes the coordinates.

    patch_audit(doc)                  reads only: which features only correct an earlier one, and which one
    shape_snapshot / shape_compare    proof that folding a patch into its original changed nothing
    sketch_quality(doc)               reads only: is each sketch editable, is the part, and why not
    sketch_from_intent(doc, ...)      draws one sketch from entities + relations + named dimensions
    sketch_edit(doc, sketch, ...)     corrects an existing sketch in place, with the same words
    fold_delete(doc, feature)         takes out a patch once its original carries the shape
    sketch_ref(doc, sketch, name)     a point or segment of an earlier sketch, to relate a new one to
    globals_set(doc, {name: mm})      shared values; a dimension given as "=Name" is linked to it
    extrude_named / revolve_named / sweep_named / fillet_named / plane_named
    dim_rename(doc, "D1@Sketch1", "Post_D", why=None)   name a dimension, explain an odd value
    edit_test(doc, [(dimension, value)...])             the proof: changes them one by one on a copy

Lengths in mm and angles in degrees everywhere in this file. Nothing here saves the document.
Guide: docs/SKETCH_INTENT.md. After editing this file, touch sw_helpers.py.
"""

import datetime
import math
import os
import re
import sys
import tempfile
import time

import pythoncom
from win32com.client import VARIANT

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in sys.path:
    sys.path.insert(0, _here)
import sw_guard  # noqa: E402
import sw_hidden  # noqa: E402
import sw_version  # noqa: E402

__all__ = ["sketch_quality", "sketch_quality_table", "sketch_from_intent", "sketch_edit", "sketch_ref", "globals_set", "fold_delete",
           "extrude_named", "revolve_named", "sweep_named", "fillet_named", "plane_named", "plane_facing",
           "dim_rename", "edit_test", "patch_audit", "patch_audit_table", "shape_snapshot", "shape_compare"]

GRID_MM, GRID_DEG = 0.05, 0.5          # a value off this grid is "odd"
WHY = "WHY "                           # custom property "WHY <dim>@<feature>" = reason of an odd value
SMALL_MM3 = 0.5                        # a sketched boss or cut under this is a patch
HANDFUL = 5                            # added features before a reason is asked
_DEFAULT_DIM = re.compile(r"^D\d+$")
_DEFAULT_FEAT = re.compile(
    r"^(3DSketch|Sketch|Boss-Extrude|Cut-Extrude|Extrude-Thin|Boss-Extrude-Thin|Revolve|Cut-Revolve|Sweep|Cut-Sweep|Loft|"
    r"Cut-Loft|Fillet|Chamfer|Plane|Axis|Mirror|LPattern|CirPattern|Combine|Shell|Split Line|CompCurve|Draft|Rib|"
    r"Move Face|Body-Move/Copy|Body-Delete/Keep|M\d.* Tapped Hole)\d+$")


def _H():
    return sys.modules["sw_helpers"]


def _cast(o, name):
    return _H().cast(o, name)


# ================================================================ pure logic (tested without SolidWorks)
def is_odd(value, angle=False):
    """True if a value (mm or degrees) is not on the 0.05 mm / 0.5 deg grid."""
    g = GRID_DEG if angle else GRID_MM
    return abs(value - round(value / g) * g) > 1e-4


def judge_sketch(s):
    """Verdict of one sketch from its counts -> (editable, why, agent_ok, agent_why).
    editable: a person can open it and change it. agent_ok: what an agent has to deliver on top
    (names, no fixed geometry, few explained odd values)."""
    why = []
    if s["status"] != 3:
        why.append("not fully defined")
    if s["splines"]:
        why.append("%d spline(s)" % s["splines"])
    if s["odd"]:
        why.append("%d odd value(s) without a reason: %s" % (len(s["odd"]), ", ".join(s["odd"][:4])))
    if s["bare_points"] >= 3:
        why.append("%d outline points placed by two bare coordinates" % s["bare_points"])
    if s["fixed"] and 2 * s["fixed"] >= max(1, s["segments"]):
        why.append("%d of %d entities are only 'fixed'" % (s["fixed"], s["segments"]))
    agent = list(why)
    if s["default_names"]:
        agent.append("%d dimension(s) with a default name (D1...)" % s["default_names"])
    if s["default_sketch_name"]:
        agent.append("default sketch name")
    if s["fixed"] and not any("fixed" in w for w in why):
        agent.append("%d fixed relation(s)" % s["fixed"])
    if len(s["explained"]) > max(6, s["dims"] // 2):
        agent.append("%d of %d values are odd with a reason: round the shape first" % (len(s["explained"]), s["dims"]))
    return not why, why, not agent, agent


def _overlap(a, b):
    return min(a[2], b[2]) - max(a[0], b[0]) > 0 and min(a[3], b[3]) - max(a[1], b[1]) > 0


def place_text(cands, size, segs, boxes):
    """First candidate (x, y) whose text box is clear of the outline points and of the texts already
    placed; else the least bad. size = (w, h). Appends the chosen box to boxes."""
    best = None
    for i, (x, y) in enumerate(cands):
        b = (x - size[0] / 2, y - size[1] / 2, x + size[0] / 2, y + size[1] / 2)
        hit = 3 * sum(_overlap(b, o) for o in boxes)
        hit += min(3, sum(b[0] < px < b[2] and b[1] < py < b[3] for px, py in segs))
        cost = hit + 0.02 * i
        if best is None or cost < best[0]:
            best = (cost, (x, y), b)
        if hit == 0:
            break
    boxes.append(best[2])
    return best[1]


# ================================================================ reading
def _owner(dm):
    p = dm.FullName.split("@")
    return p[0], (p[1] if len(p) > 1 else "")


def _props(d):
    ext = _cast(d.Extension, "IModelDocExtension")
    return _cast(ext.CustomPropertyManager(""), "ICustomPropertyManager")


def _reasons(d):
    pm = _props(d)
    out = {}
    for n in pm.GetNames() or ():
        if n.startswith(WHY):
            r = pm.Get4(n, False)
            out[n[len(WHY):]] = next((x for x in (r if isinstance(r, tuple) else (r,)) if isinstance(x, str) and x), "")
    return out


def _dim_rows(f):
    """Dimensions owned by a feature: [(name, value mm|deg, is angle, driven, type)]."""
    rows, seen = [], set()
    for dd, dm in _H()._sk_dims(f):
        n, o = _owner(dm)
        if o != f.Name or n in seen:
            continue
        seen.add(n)
        ang = dd.Type2 == 3
        rows.append((n, math.degrees(dm.SystemValue) if ang else dm.SystemValue * 1e3, ang, dm.DrivenState == 1, dd.Type2))
    return rows


def _bare_points(sk, pts, segs):
    """Outline points held by a horizontal and a vertical dimension (hole centres, layout points and the origin excluded)."""
    got = {}
    rm = _cast(sk.RelationManager, "ISketchRelationManager")
    for r in rm.GetRelations(0) or ():
        r = _cast(r, "ISketchRelation")
        dd = r.GetDisplayDimension()
        if dd is None:
            continue
        t = _cast(dd, "IDisplayDimension").Type2
        if t not in (11, 12):
            continue
        for e, k in zip(r.GetEntities() or (), r.GetEntitiesType() or ()):
            if k == 2:
                try:
                    got.setdefault(tuple(_cast(e, "ISketchPoint").GetID()), set()).add(t)
                except Exception:  # noqa: BLE001 - a point of the model, not of the sketch
                    pass
    holes = {s["pc"] for s in segs if s["kind"] == "circle"}
    outline = {s.get(k) for s in segs if not s["constr"] for k in ("p0", "p1", "pc")}   # a layout sketch of post centres is fine
    n = 0
    for pid, ts in got.items():
        p = pts.get(pid)
        if p is not None and len(ts) == 2 and pid in outline and pid not in holes and math.hypot(p["x"], p["y"]) > 1e-9:
            n += 1
    return n


def _copy_open(d, tag):
    """The document's current state as a copy in a temp folder, opened hidden. -> (doc, path)."""
    H = _H()
    folder = os.path.join(os.environ.get("SWMCP_SCRATCH_DIR") or tempfile.gettempdir(), "swmcp_scratch")
    os.makedirs(folder, exist_ok=True)
    base = os.path.splitext(d.GetTitle())[0]
    path = os.path.join(folder, "%s_%s_%d.SLDPRT" % (tag, base, int(time.time() * 1000) % 10 ** 9))
    sw_guard.allow_scratch(path)                            # also on a read-only server
    try:
        r = _cast(d.Extension, "IModelDocExtension").SaveAs3(path, 0, 1 | 2, None, None, 0, 0)   # silent | copy
        if not os.path.exists(path):
            raise RuntimeError("copy not written: %s" % (r,))
        H.swApp.DocumentVisible(False, 1)
        try:
            return H.open_doc(path), path
        finally:
            H.swApp.DocumentVisible(True, 1)
    except BaseException:
        sw_guard.end_scratch(path)
        raise


_left = []                                # copies that were still locked when their helper ended


def _copy_close(c, path):
    """Never raises for the file: this runs after the result is ready, and SolidWorks (or a virus scanner) can hold a file for a moment."""
    try:
        _H().swApp.CloseDoc(c.GetTitle())
    finally:
        sw_guard.end_scratch(path)
        _left.append(path)                # the single file _copy_open wrote
        for k in range(5):
            for p in list(_left):
                try:
                    os.remove(p)
                    _left.remove(p)
                except FileNotFoundError:
                    _left.remove(p)
                except OSError:
                    pass
            if path not in _left:
                break
            time.sleep(0.1 * (k + 1))
        if path in _left:
            print("note: scratch copy still locked, removed next time: %s" % path)


def _vol(d):
    return sum(b.GetMassProperties(1.0)[3] for b in _H().body_list(d)) * 1e9


def _spread(d):
    """Second moments of the solid about the part's origin (mm5): they change when a hole only moves, volume and box don't."""
    out = [0.0] * 6
    for b in _H().body_list(d):
        m = b.GetMassProperties(1.0)                       # centre, volume, area, mass, moments about the body's centre of mass (SI)
        c, v = [x * 1e3 for x in m[:3]], m[3] * 1e9
        own = [x * 1e15 for x in m[6:12]]
        r2 = sum(x * x for x in c)
        shift = [v * (r2 - c[0] ** 2), v * (r2 - c[1] ** 2), v * (r2 - c[2] ** 2)]
        for i in range(3):
            out[i] += own[i] + shift[i]
        for i, (a, e) in zip(range(3, 6), ((0, 1), (0, 2), (1, 2))):
            out[i] += abs(own[i]) + v * abs(c[a] * c[e])
    return out


def _box(d):
    bs = [b.GetBodyBox() for b in _H().body_list(d)]
    if not bs:
        return []
    return [round(min(b[i] for b in bs) * 1e3, 3) for i in range(3)] + [round(max(b[i + 3] for b in bs) * 1e3, 3) for i in range(3)]


def _solid_features(d):
    skip = {"ProfileFeature", "3DProfileFeature", "RefPlane", "RefAxis", "CoordSys", "RefPoint", "CompositeCurve", "PLine",
            "OriginProfileFeature", "DetailCabinet"}
    return [f for f in _H().features(d) if not f.GetTypeName2().endswith("Folder") and f.GetTypeName2() not in skip
            and not f.IsSuppressed()]


def _feature_volumes(d):
    """{feature: volume added or removed, mm3}, by moving the rollback bar of a hidden copy."""
    H = _H()
    c, path = _copy_open(d, "vol")
    try:
        fm = _cast(c.FeatureManager, "IFeatureManager")
        out, v0 = {}, 0.0
        with H.quiet(check_dialogs=False):
            for n in [f.Name for f in _solid_features(c)]:
                if not fm.EditRollback(4, n):               # 4 = right after this feature (3 = before it)
                    out[n] = None
                    continue
                v = _vol(c)
                out[n], v0 = round(v - v0, 3), v
        return out
    finally:
        _copy_close(c, path)


def sketch_quality(doc=None, sketches=None, volumes=True, since=None):
    """Can a person edit this part? Reads only; works on a read-only document.
    -> {editable, why, agent_ok, agent_why, totals, sketches: [...], small_features...}.
    editable: fully defined, no spline, no odd value (off 0.05 mm / 0.5 deg) without a reason, outline not
    placed by bare coordinates. agent_ok adds what agent work must have: every dimension, sketch and feature
    named, nothing 'fixed', odd values few and explained (dim_rename(..., why="...")).
    sketches=[names]: judge only these (the ones you touched). since="2026-11-29": only features created since.
    volumes=False skips the feature volumes (they need a hidden copy: about 0.1-0.5 s per feature).
    Print it with sketch_quality_table(q)."""
    H = _H()
    d = H._doc(doc)
    why_of = _reasons(d)
    rows = []

    def judged(f):
        if sketches is not None:
            return f.Name in sketches
        if since:
            try:
                made = datetime.datetime.strptime(str(f.DateCreated).split(" ")[0], "%m/%d/%Y")
            except ValueError:
                return True
            return made >= datetime.datetime.strptime(since, "%Y-%m-%d")
        return True
    for f, parent in H._sk_iter(d):
        if H._sk_is_inherited(f, parent) or not judged(f) or re.search(r"<\d+>$", f.Name):   # <2> = a sketch used twice
            continue
        sk = _cast(f.GetSpecificFeature2(), "ISketch")
        pts, segs = H._sk_read(sk)
        dims = _dim_rows(f)
        odd, expl = [], []
        for n, v, ang, driven, _t in dims:
            if driven or not is_odd(v, ang):
                continue
            reason = why_of.get("%s@%s" % (n, f.Name))
            if reason:
                expl.append("%s=%.4f (%s)" % (n, v, reason))
            else:
                odd.append("%s=%.4f" % (n, v))
        rm = _cast(sk.RelationManager, "ISketchRelationManager")
        fixed = sum(1 for r in rm.GetRelations(0) or () if _cast(r, "ISketchRelation").GetRelationType() == 17)
        s = {"sketch": f.Name, "status": sk.GetConstrainedStatus(), "segments": len(segs),
             "splines": sum(x["kind"] == "spline" for x in segs), "dims": len(dims), "odd": odd, "explained": expl,
             "default_names": sum(bool(_DEFAULT_DIM.match(r[0])) for r in dims),
             "default_sketch_name": bool(_DEFAULT_FEAT.match(f.Name)),
             "bare_points": _bare_points(sk, pts, segs), "fixed": fixed}
        s["editable"], s["why"], s["agent_ok"], s["agent_why"] = judge_sketch(s)
        rows.append(s)
    if sketches is not None:
        missing = set(sketches) - {s["sketch"] for s in rows}
        if missing:
            raise LookupError("no own 2D sketch named %s" % sorted(missing))
    feats = [f for f in _solid_features(d) if sketches is None and judged(f)]
    planes = [f for f in H.features(d) if sketches is None and f.GetTypeName2() == "RefPlane" and judged(f)]
    fdim_odd, fdim_default = [], []
    for f in feats + planes:
        for n, v, ang, driven, _t in _dim_rows(f):
            if driven or ang and abs(v - 360) < 1e-6:
                continue
            if is_odd(v, ang) and not why_of.get("%s@%s" % (n, f.Name)):
                fdim_odd.append("%s@%s=%.4f" % (n, f.Name, v))
            if _DEFAULT_DIM.match(n):
                fdim_default.append("%s@%s" % (n, f.Name))
    small, vols = [], None
    if volumes and sketches is None:
        vols = _feature_volumes(d)
        sketched = {f.Name for f in feats if f.GetTypeName2() not in ("Fillet", "Chamfer", "VarFillet", "CombineBodies", "CosmeticThread")}
        small = ["%s %.3f mm3" % (n, v) for n, v in vols.items() if v is not None and abs(v) < SMALL_MM3 and n in sketched]
    bad = [s["sketch"] for s in rows if not s["editable"]]
    why = []
    if bad:
        why.append("%d of %d sketches not editable" % (len(bad), len(rows)))
    if fdim_odd:
        why.append("%d odd feature value(s): %s" % (len(fdim_odd), ", ".join(fdim_odd[:4])))
    if len(small) > 2:
        why.append("%d patch features under %.1f mm3" % (len(small), SMALL_MM3))
    agent = list(why)
    abad = [s["sketch"] for s in rows if not s["agent_ok"] and s["editable"]]
    if abad:
        agent.append("%d more sketch(es) short of the agent standard: %s" % (len(abad), ", ".join(abad[:4])))
    dn = [f.Name for f in feats if _DEFAULT_FEAT.match(f.Name)]
    if dn:
        agent.append("%d feature(s) with a default name: %s" % (len(dn), ", ".join(dn[:4])))
    if fdim_default:
        agent.append("%d feature dimension(s) with a default name: %s" % (len(fdim_default), ", ".join(fdim_default[:4])))
    if 0 < len(small) <= 2:
        agent.append("patch feature(s): " + ", ".join(small))
    tot = {"sketches": len(rows), "segments": sum(s["segments"] for s in rows), "dims": sum(s["dims"] for s in rows),
           "odd_unexplained": sum(len(s["odd"]) for s in rows) + len(fdim_odd), "odd_explained": sum(len(s["explained"]) for s in rows),
           "default_dim_names": sum(s["default_names"] for s in rows) + len(fdim_default),
           "bare_points": sum(s["bare_points"] for s in rows), "splines": sum(s["splines"] for s in rows),
           "features": len(feats), "small": len(small) if vols is not None else None}
    out = {"part": d.GetTitle(), "editable": not why, "why": why, "agent_ok": not agent, "agent_why": agent,
           "totals": tot, "small_features": small, "sketches": rows}
    if since and len(feats) > HANDFUL:
        out["ask"] = "%d features added since %s: say why it takes more than %d" % (len(feats), since, HANDFUL)
    return out


def sketch_quality_table(q):
    """The result of sketch_quality as a markdown table for a handoff."""
    L = ["**%s: editable %s, agent standard %s.** %s" % (
        q["part"], "yes" if q["editable"] else "NO", "yes" if q["agent_ok"] else "NO", "; ".join(q["agent_why"])),
        "", "| Sketch | Defined | Segments | Dimensions | Odd, no reason | Odd, explained | Bare points | Default names | Editable | Agent standard |",
        "|---|---|---|---|---|---|---|---|---|---|"]
    for s in q["sketches"]:
        L.append("| %s | %s | %d | %d | %d | %d | %d | %d | %s | %s |" % (
            s["sketch"], "yes" if s["status"] == 3 else "no", s["segments"], s["dims"], len(s["odd"]), len(s["explained"]),
            s["bare_points"], s["default_names"], "yes" if s["editable"] else "no", "yes" if s["agent_ok"] else "no"))
    t = q["totals"]
    L += ["", "%(features)d features, %(small)s sketched ones under 0.5 mm3 (None = not measured); %(dims)d sketch dimensions." % t]
    if q.get("ask"):
        L.append(q["ask"])
    return "\n".join(L)


# ================================================================ names, reasons, shared values
def dim_rename(doc, name, new_name=None, why=None):
    """dim_rename(d, "D1@Sketch1", "Post_D"); why="..." records the reason of a value that must stay odd
    (a track, a fit, a frame coordinate) in the part's custom properties, where sketch_quality reads it."""
    sw_guard.refuse_if_readonly("dim_rename")
    d = _H()._doc(doc)
    dm = _cast(d.Parameter(name), "IDimension")
    if dm is None:
        raise LookupError("dimension not found: %s" % name)
    _H()._cad_tools._note_dim_edited(d, dm, name, "dim_rename")
    old, owner = name.split("@")[:2]
    if new_name and new_name != old:
        if d.Parameter("%s@%s" % (new_name, owner)) is not None:
            raise ValueError("%s@%s exists already" % (new_name, owner))
        dm.Name = new_name
    key = "%s@%s" % (new_name or old, owner)
    if why:
        _props(d).Add3(WHY + key, 30, why, 2)               # 30 = text, 2 = replace
    return key


def _eq(d):
    return _cast(d.GetEquationMgr(), "IEquationMgr")


def _globals(d):
    e = _eq(d)
    out = {}
    for i in range(e.GetCount()):
        if e.GlobalVariable(i):
            out[re.match(r'\s*"([^"]+)"', e.Equation(i)).group(1)] = (i, e.Value(i))
    return out


def globals_set(doc, values):
    """Shared values (global variables): globals_set(d, {"Groove_W": 3, "Plate_T": 4.2}). mm.
    Link a dimension to one by giving "=Groove_W" as its value in sketch_from_intent, extrude_named...
    To change one later: globals_set again (it rebuilds)."""
    H = _H()
    d = H._doc(doc)
    sw_guard.refuse_if_readonly("globals_set", d)
    sw_version.refuse_if_frozen(d, "globals_set")
    sw_version.note_edited(d, "globals_set")
    was = H.swApp.ActiveDoc
    H.activate(d)                                           # SetEquation changes nothing in a document that is not the active one
    e = _eq(d)
    for n, v in values.items():
        have, text = _globals(d), '"%s" = %gmm' % (n, v)
        if n in have:
            e.SetEquation(have[n][0], text)                 # SetEquationAndConfigurationOption returns -1 and changes nothing
        elif e.Add2(-1, text, True) < 0:
            raise RuntimeError("global variable refused: " + text)
    H.rebuild(d)
    if was is not None and _cast(was, "IModelDoc2").GetTitle() != d.GetTitle():
        H.activate(_cast(was, "IModelDoc2").GetTitle())
    got = {n: v for n, (_i, v) in _globals(d).items()}
    wrong = {n: got.get(n) for n, v in values.items() if abs((got.get(n) if got.get(n) is not None else 1e9) - v) > 1e-6}
    if wrong:
        raise RuntimeError("global variables did not take their value: %s" % wrong)
    return got


def _value(d, v):
    """A value or "=Global" -> (number, global name or None)."""
    if isinstance(v, str):
        n = v.lstrip("= ").strip('"')
        g = _globals(d)
        if n not in g:
            raise LookupError("no global variable %r (have %s); call globals_set first" % (n, sorted(g)))
        return g[n][1], n
    return float(v), None


def _link(d, key, glob):
    if _eq(d).Add2(-1, '"%s" = "%s"' % (key, glob), True) < 0:
        raise RuntimeError("equation refused: %s = %s" % (key, glob))


def _name_feature_dims(d, f, wanted):
    """wanted: [(value or "=Global", new name)] matched to the feature's own dimensions by value."""
    rows = [r for r in _dim_rows(f) if _DEFAULT_DIM.match(r[0])]
    for v, name in wanted:
        x, g = _value(d, v)
        hit = next((r for r in rows if abs(abs(r[1]) - abs(x)) < 1e-4), None)
        if hit is None:
            raise RuntimeError("%s: no dimension worth %g among %s" % (f.Name, x, rows))
        rows.remove(hit)
        key = dim_rename(d, "%s@%s" % (hit[0], f.Name), name)
        if g:
            _link(d, key, g)


# ================================================================ drawing from intent
_REL = {"horizontal": "sgHORIZONTAL2D", "vertical": "sgVERTICAL2D", "tangent": "sgTANGENT", "concentric": "sgCONCENTRIC",
        "coincident": "sgCOINCIDENT", "equal": "sgSAMELENGTH", "parallel": "sgPARALLEL", "perpendicular": "sgPERPENDICULAR",
        "collinear": "sgCOLINEAR", "coradial": "sgCORADIAL", "midpoint": "sgATMIDDLE", "symmetric": "sgSYMMETRIC",
        "level": "sgHORIZONTALPOINTS2D", "plumb": "sgVERTICALPOINTS2D", "merge": "sgMERGEPOINTS", "pierce": "sgATPIERCE"}
_AXIS_REL = {"along": ("sgHORIZONTAL2D", "sgVERTICAL2D"), "same": ("sgVERTICALPOINTS2D", "sgHORIZONTALPOINTS2D")}
_KINDS = ("dia", "rad", "x", "y", "z", "h", "v", "dist", "len", "angle")


def _known_rel(k):
    return k in _REL or k[:-2] in _AXIS_REL and k[-2:] in ("_x", "_y", "_z")


class _Ref:
    """An entity outside the sketch being drawn (model edge, point or segment of another sketch)."""

    def __init__(self, obj, iface):
        self.obj, self.iface = obj, iface

    def select(self, append):
        return bool(_cast(self.obj, self.iface).Select4(append, None))


def sketch_ref(doc, sketch, name=None, near=None):
    """A point or segment of an existing sketch, for refs={...}. sketch: the result of sketch_from_intent
    (then name = the name you gave it) or a sketch name with near=(x, y) in that sketch's mm (nearest point)."""
    H = _H()
    d = H._doc(doc)
    sname = sketch["sketch"] if isinstance(sketch, dict) else sketch
    f = H.feature(d, sname)
    if f is None:
        raise LookupError("no sketch %r" % sname)
    pts, segs = H._sk_read(_cast(f.GetSpecificFeature2(), "ISketch"))
    if near is not None:
        p = min(pts.values(), key=lambda q: math.hypot(q["x"] * 1e3 - near[0], q["y"] * 1e3 - near[1]))
        return _Ref(p["obj"], "ISketchPoint")
    if not isinstance(sketch, dict):
        raise ValueError("give the result of sketch_from_intent, or near=(x, y)")
    pid = sketch["ids"].get(name)
    if pid is None:
        raise LookupError("%r is not in %s: %s" % (name, sname, sorted(sketch["ids"])))
    if pid in pts:
        return _Ref(pts[pid]["obj"], "ISketchPoint")
    return _Ref(next(s["obj"] for s in segs if s["id"] == pid), "ISketchSegment")


def _nearest_edge(d, p):
    q = [v / 1e3 for v in p]
    best = None
    for b in _H().body_list(d):
        for e in b.GetEdges() or ():
            r = _cast(e, "IEdge").GetClosestPointOn(*q)
            dist = math.dist(r[:3], q) * 1e3
            if best is None or dist < best[0]:
                best = (dist, e, [round(v * 1e3, 3) for v in r[:3]])
    if best is None or best[0] > 0.05:
        raise LookupError("no model edge within 0.05 mm of %s (nearest %s mm%s)" % (p, best and round(best[0], 3), best and
                          ": it passes %s; give that point if it is the edge you mean" % best[2] or ""))
    return _Ref(best[1], "IEntity")


class _Draw:
    """The open sketch: named points and entities, relations, dimensions."""

    def __init__(self, d, plane, edit=None):
        H = _H()
        self.d = d
        sw_hidden.need_window(d)                            # no sketch opens in a document without one
        self.sm = _cast(d.SketchManager, "ISketchManager")
        self.ext = _cast(d.Extension, "IModelDocExtension")
        d.ClearSelection2(True)
        if edit is not None:
            edit.Select2(False, 0)
            d.EditSketch()
        else:
            pf = H.feature(d, plane) if isinstance(plane, str) else plane
            if pf is None:
                raise LookupError("plane not found: %r" % (plane,))
            ok = pf.Select2(False, 0) if isinstance(plane, str) else _cast(pf, "IEntity").Select4(False, None)
            if not ok:
                raise RuntimeError("could not select the plane or face %r" % (plane,))
            self.sm.InsertSketch(True)
        self.sk = _cast(self.sm.ActiveSketch, "ISketch")
        if self.sk is None:
            raise RuntimeError("no sketch opened on %r" % (plane,))
        self.rm = _cast(self.sk.RelationManager, "ISketchRelationManager")
        self.t = tuple(_cast(_cast(self.sk.ModelToSketchTransform, "IMathTransform").Inverse(), "IMathTransform").ArrayData)
        self.pts, self.ents, self.refs, self.rough = {}, {}, {}, {}
        self.kind, self.of = {}, {}
        self.origin = next(("Point1@" + f.Name for f in H.features(d) if f.GetTypeName2() == "OriginProfileFeature"), "Point1@Origin")

    def uv(self, p):
        """mm: (u, v) in the sketch, or (x, y, z) in the part -> metres in the sketch."""
        if len(p) == 2:
            return p[0] / 1e3, p[1] / 1e3
        q = [v / 1e3 - self.t[9 + i] for i, v in enumerate(p)]
        return sum(q[i] * self.t[i] for i in range(3)), sum(q[i] * self.t[3 + i] for i in range(3))

    def model(self, x, y):
        t = self.t
        return tuple(x * t[i] + y * t[3 + i] + t[9 + i] for i in range(3))

    def hv(self, axis):
        """0 if the part's axis runs along the sketch's u, 1 along v. Which way a plane is turned depends on the template."""
        i = "xyz".index(axis)
        for k in (0, 1):
            if abs(abs(self.t[3 * k + i]) - 1) < 1e-6:
                return k
        raise ValueError("the part's %s axis is not along this sketch's axes: use dist, len or angle" % axis)

    def adopt(self, remove=()):
        """An existing sketch: takes out some segments (their dimensions go with them), then names the rest as SolidWorks does:
        "Line3", "Arc38", points "Line3.start", "Line3.end", "Arc38.center"."""
        H = _H()
        _p, segs = H._sk_read(self.sk)
        have = {x["name"]: x for x in segs}
        lost = [n for n in remove if n not in have]
        if lost:
            raise LookupError("no segment %s in this sketch: %s" % (lost, sorted(have)))
        if remove:
            self.d.ClearSelection2(True)
            for n in remove:
                have[n]["obj"].Select4(True, None)
            self.d.EditDelete()
        pts, segs = H._sk_read(self.sk)
        for x in segs:
            self.ents[x["name"]] = x["obj"]
            self.kind[x["name"]] = {"circle": "circle", "arc": "arc", "line": "line"}.get(x["kind"], "other")
            for key, word in (("pc", "center"), ("p0", "start"), ("p1", "end")):
                if x.get(key) is not None:
                    q = pts[x[key]]
                    self.pts["%s.%s" % (x["name"], word)] = q["obj"]
                    self.rough["%s.%s" % (x["name"], word)] = (q["x"], q["y"])
            if x["kind"] == "arc":
                self.of[x["name"]] = ("arc", *("%s.%s" % (x["name"], w) for w in ("center", "start", "end")), "ccw" if x["dir"] == 1 else "cw")

    # ---- entities
    def draw(self, points, entities):
        P = {k: self.uv(v) for k, v in points.items()}
        P.setdefault("O", (0.0, 0.0))
        for n in P:                                         # a rough place for a point that is already there
            if n in self.pts:
                self.pts[n].SetCoords(P[n][0], P[n][1], 0.0)
        P = {**self.rough, **P}
        self.rough = P
        ends = {n: [p] for n, p in self.pts.items()}        # an existing sketch: its points can be used by name

        def need(n, who):
            if n not in P:
                raise LookupError("%s uses point %r, which is not in points" % (who, n))
            return P[n]
        self.sm.AddToDB = True
        try:
            for name, spec in entities.items():
                kind, constr = spec[0].replace("c-", ""), spec[0].startswith("c-")
                if name in P:
                    raise ValueError("%r names both a point and an entity" % name)
                if kind == "line":
                    a, b = need(spec[1], name), need(spec[2], name)
                    s = self.sm.CreateLine(a[0], a[1], 0, b[0], b[1], 0)
                elif kind == "circle":                      # ("circle", centre, rough diameter)
                    c = need(spec[1], name)
                    s = self.sm.CreateCircleByRadius(c[0], c[1], 0, spec[2] / 2e3)
                elif kind == "arc":                         # ("arc", centre, start, end, "ccw" | "cw")
                    turn = 1 if (spec[4] if len(spec) > 4 else "ccw") == "ccw" else -1
                    if len(points.get(spec[1], (0, 0, 0) if spec[1] == "O" and any(len(v) == 3 for v in points.values()) else ())) == 3:
                        turn *= -1 if max(self.t[6:9], key=abs) < 0 else 1
                        spec = (*spec[:4], "ccw" if turn == 1 else "cw")
                    c, a, b = need(spec[1], name), need(spec[2], name), need(spec[3], name)
                    r = (math.dist(c, a) + math.dist(c, b)) / 2
                    e = [(c[0] + r * (p[0] - c[0]) / math.dist(c, p), c[1] + r * (p[1] - c[1]) / math.dist(c, p)) for p in (a, b)]
                    s = self.sm.CreateArc(c[0], c[1], 0, e[0][0], e[0][1], 0, e[1][0], e[1][1], 0, turn)
                elif kind == "point":
                    p = need(spec[1], name)
                    s = self.sm.CreatePoint(p[0], p[1], 0)
                else:
                    raise ValueError("entity %r: %r (line, circle, arc, point; c- in front = construction)" % (name, kind))
                if s is None:
                    raise RuntimeError("SolidWorks refused %s %s" % (name, spec))
                self.kind[name] = kind
                if kind == "point":
                    ends.setdefault(spec[1], []).append(_cast(s, "ISketchPoint"))
                    continue
                g = _cast(s, "ISketchSegment")
                if constr:
                    g.ConstructionGeometry = True
                self.ents[name] = g
                self.of[name] = spec
                if kind == "line":
                    ln = _cast(s, "ISketchLine")
                    pair = [(spec[1], ln.GetStartPoint2()), (spec[2], ln.GetEndPoint2())]
                else:
                    ar = _cast(s, "ISketchArc")
                    pair = [(spec[1], ar.GetCenterPoint2())]
                    if kind == "arc":
                        p0, p1 = ar.GetStartPoint2(), ar.GetEndPoint2()
                        got = _cast(p0, "ISketchPoint")
                        if math.hypot(got.X - e[0][0], got.Y - e[0][1]) > 1e-6:      # a cw arc can come back reversed
                            p0, p1 = p1, p0
                        pair += [(spec[2], p0), (spec[3], p1)]
                for n, p in pair:
                    ends.setdefault(n, []).append(_cast(p, "ISketchPoint"))
        finally:
            self.sm.AddToDB = False
        for n, ps in ends.items():                          # one name = one point
            self.pts[n] = ps[0]
            for p in ps[1:]:
                if tuple(p.GetID()) == tuple(self.pts[n].GetID()):
                    continue
                self.d.ClearSelection2(True)
                self.pts[n].Select4(False, None)
                p.Select4(True, None)
                self.d.SketchAddConstraints("sgMERGEPOINTS")
        if "O" in ends:
            self.relate("coincident", ["O", "ORIGIN"])

    def select(self, names):
        self.d.ClearSelection2(True)
        for i, n in enumerate(names):
            if n == "ORIGIN" or n == "O" and n not in self.pts:
                r = self.ext.SelectByID2(self.origin, "EXTSKETCHPOINT", 0, 0, 0, i > 0, 0, None, 0)
            elif n in self.refs:
                r = self.refs[n].select(i > 0)
            elif n in self.ents:
                r = self.ents[n].Select4(i > 0, None)
            elif n in self.pts:
                r = self.pts[n].Select4(i > 0, None)
            else:
                raise LookupError("%r is not a point, an entity or a ref of this sketch" % n)
            if not r:
                raise RuntimeError("could not select %r (of %s)" % (n, names))

    def relate(self, kind, names):
        n0 = self.rm.GetRelationsCount(0)
        self.select(names)
        code = _REL.get(kind) or _AXIS_REL[kind[:-2]][self.hv(kind[-1])]
        self.d.SketchAddConstraints(code)
        self.d.ClearSelection2(True)
        if self.sk.GetConstrainedStatus() in (4, 5, 6):
            raise RuntimeError("relation %s %s over-defines the sketch: drop it or the relation it repeats" % (kind, names))
        return self.rm.GetRelationsCount(0) > n0

    # ---- geometry now, metres
    def xy(self, n):
        if n in self.pts:
            return self.pts[n].X, self.pts[n].Y
        return (0.0, 0.0) if n in ("O", "ORIGIN") else None

    def line(self, n):
        ln = _cast(self.ents[n], "ISketchLine")
        a, b = _cast(ln.GetStartPoint2(), "ISketchPoint"), _cast(ln.GetEndPoint2(), "ISketchPoint")
        return (a.X, a.Y), (b.X, b.Y)

    def arc(self, n):
        ar = _cast(self.ents[n], "ISketchArc")
        c = _cast(ar.GetCenterPoint2(), "ISketchPoint")
        r = ar.GetRadius()
        if ar.IsCircle():
            return (c.X, c.Y), r, None
        a, b = _cast(ar.GetStartPoint2(), "ISketchPoint"), _cast(ar.GetEndPoint2(), "ISketchPoint")
        t0, t1 = math.atan2(a.Y - c.Y, a.X - c.X), math.atan2(b.Y - c.Y, b.X - c.X)
        sweep = (t1 - t0) % (2 * math.pi) if ar.GetRotationDir() == 1 else -((t0 - t1) % (2 * math.pi))
        return (c.X, c.Y), r, (t0, sweep)

    def sample(self):
        """Points along the drawn outline, for text placement and size."""
        out = []
        for n in self.ents:
            if self.kind[n] == "line":
                a, b = self.line(n)
                out += [(a[0] + (b[0] - a[0]) * k / 24, a[1] + (b[1] - a[1]) * k / 24) for k in range(25)]
            elif self.kind[n] in ("arc", "circle"):
                c, r, sw = self.arc(n)
                t0, s = sw or (0.0, 2 * math.pi)
                out += [(c[0] + r * math.cos(t0 + s * k / 24), c[1] + r * math.sin(t0 + s * k / 24)) for k in range(25)]
        return out or [p for p in (self.xy(n) for n in self.pts)] or [(0.0, 0.0)]

    def anchor(self, n):
        """(middle point, unit direction or None) of a named thing, for text; (None, None) outside the sketch."""
        if n in self.ents and self.kind[n] == "line":
            a, b = self.line(n)
            L = math.dist(a, b) or 1.0
            return ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2), ((b[0] - a[0]) / L, (b[1] - a[1]) / L)
        if n in self.ents:
            return self.arc(n)[0], None
        return self.xy(n), None

    def candidates(self, kind, names, W):
        """Text positions to try, nearest first."""
        st = 0.045 * W
        if kind in ("dia", "rad"):
            c, r, sw = self.arc(names[0])
            t0, s = sw or (math.radians(35), 0.0)
            mid = t0 + s / 2
            angs = [mid + f * s / 2 for f in (0, .5, -.5, .9, -.9)] if sw else [t0 + k * math.pi / 4 for k in range(8)]
            return [(c[0] + q * math.cos(a), c[1] + q * math.sin(a)) for k in range(1, 9) for a in angs for q in (r + k * st, max(r - k * st, 0.2 * r))]
        if kind == "angle":
            o, u, v = self.corner(names)
            b = (u[0] + v[0], u[1] + v[1])
            L = math.hypot(*b) or 1.0
            return [(o[0] + b[0] / L * k * st, o[1] + b[1] / L * k * st) for k in range(2, 16)]
        A = [self.anchor(n) for n in names]
        P = [a[0] for a in A if a[0] is not None] or [(0.0, 0.0)]
        a, b = P[0], P[-1]
        m = ((a[0] + b[0]) / 2, (a[1] + b[1]) / 2)
        if kind == "h":
            lo, hi = min(a[1], b[1]), max(a[1], b[1])
            return [(m[0], y) for k in range(1, 14) for y in (hi + k * st, lo - k * st)]
        if kind == "v":
            lo, hi = min(a[0], b[0]), max(a[0], b[0])
            return [(x, m[1]) for k in range(1, 14) for x in (hi + 1.3 * k * st, lo - 1.3 * k * st)]
        dirs = [x[1] for x in A if x[1] is not None]
        if kind == "len" and dirs:
            n = (-dirs[0][1], dirs[0][0])
        elif dirs:
            n = dirs[0]
        else:
            L = math.dist(a, b) or 1.0
            n = (-(b[1] - a[1]) / L, (b[0] - a[0]) / L)
        return [(m[0] + s * k * st * n[0], m[1] + s * k * st * n[1]) for k in range(1, 14) for s in (1, -1)]

    def corner(self, names):
        """Two lines: their intersection and the unit directions towards each line's middle."""
        for n in names:
            if n not in self.ents or self.kind[n] != "line":
                raise ValueError("an angle needs two lines of this sketch, not %r" % n)
        (a, b), (c, e) = self.line(names[0]), self.line(names[1])
        d1, d2 = (b[0] - a[0], b[1] - a[1]), (e[0] - c[0], e[1] - c[1])
        k = d1[0] * d2[1] - d1[1] * d2[0]
        if abs(k) < 1e-14:
            raise RuntimeError("angle between parallel lines %s" % (names,))
        t = ((c[0] - a[0]) * d2[1] - (c[1] - a[1]) * d2[0]) / k
        o = (a[0] + t * d1[0], a[1] + t * d1[1])
        out = []
        for p, q in ((a, b), (c, e)):
            v = ((p[0] + q[0]) / 2 - o[0], (p[1] + q[1]) / 2 - o[1])
            if math.hypot(*v) < 1e-9:
                v = (q[0] - o[0], q[1] - o[1])
            L = math.hypot(*v)
            out.append((v[0] / L, v[1] / L))
        return o, out[0], out[1]

    def flat(self, kind):
        return ("h", "v")[self.hv(kind)] if kind in ("x", "y", "z") else kind

    def dimension(self, name, kind, names, target):
        """Adds a driving dimension, names it, then drives it to its value."""
        kind = self.flat(kind)
        x, y = self.candidates(kind, names, self.width())[1 if kind == "angle" else 0]
        self.select(names)
        add = {"h": self.d.AddHorizontalDimension2, "v": self.d.AddVerticalDimension2}.get(kind, self.d.AddDimension2)
        dd = add(*self.model(x, y))
        self.d.ClearSelection2(True)
        if dd is None:
            raise RuntimeError("dimension %s (%s %s) refused by SolidWorks: rough points on top of each other, or not measurable that way" % (name, kind, names))
        dd = _cast(dd, "IDisplayDimension")
        dm = _cast(dd.GetDimension2(0), "IDimension")
        if dm.DrivenState == 1:
            raise RuntimeError("dimension %s (%s %s) is redundant: a relation or an earlier dimension already holds it" % (name, kind, names))
        ang = dd.Type2 == 3
        if ang != (kind == "angle"):
            raise RuntimeError("dimension %s came out as type %d, not %s" % (name, dd.Type2, kind))
        if kind in ("dia", "rad") and (dd.Type2 == 6) != (kind == "dia"):
            dd.Diametric = kind == "dia"
        dm.Name = name
        goal = math.radians(target) if ang else target / 1e3
        now = dm.SystemValue
        steps = 1 if abs(goal - now) < (0.2 if ang else 0.25 * max(abs(goal), 1e-3)) else 4
        for k in range(1, steps + 1):                       # a big jump in steps: arcs don't flip
            dm.SetSystemValue3(now + (goal - now) * k / steps, 1, None)
        if abs(dm.SystemValue - goal) > 1e-9 or self.sk.GetConstrainedStatus() in (4, 5, 6):
            raise RuntimeError("dimension %s can't reach %g: conflicts with an earlier relation or dimension" % (name, target))
        return dd

    def width(self):
        S = self.sample()
        return max(max(p[0] for p in S) - min(p[0] for p in S), max(p[1] for p in S) - min(p[1] for p in S), 1e-3)

    def lay_out(self, dims):
        """Moves every dimension text clear of the outline and of the other texts."""
        W, S, boxes = self.width(), self.sample(), []
        for n in sorted(dims, key=lambda k: {"angle": 0, "rad": 1, "dia": 1}.get(dims[k][1], 2)):
            dd, kind, names = dims[n]
            x, y = place_text(self.candidates(self.flat(kind), names, W), (0.011 * W * (len(n) + 8), 0.034 * W), S, boxes)
            _cast(dd.GetAnnotation(), "IAnnotation").SetPosition2(*self.model(x, y))

    def free(self):
        return [n for n, p in self.pts.items() if p.Status == 2] + [n for n, s in self.ents.items() if s.Status == 2]

    def flipped(self):
        """An arc that jumped to its other side while being driven: its name and sweeps, or None."""
        for n in self.ents:
            if self.kind[n] != "arc" or n not in self.of:
                continue
            spec = self.of[n]
            c, a, b = (self.rough[k] for k in spec[1:4])
            turn = 1 if (spec[4] if len(spec) > 4 else "ccw") == "ccw" else -1
            w0 = (turn * (math.atan2(b[1] - c[1], b[0] - c[0]) - math.atan2(a[1] - c[1], a[0] - c[0]))) % (2 * math.pi)
            w1 = abs(self.arc(n)[2][1])
            if abs(w1 - w0) > math.radians(75):
                return "arc %s swept %.0f deg in the rough points and %.0f now: it flipped; bring its rough points closer" % (
                    n, math.degrees(w0), math.degrees(w1))
        return None


def sketch_edit(doc, name, remove=(), points=None, entities=None, relations=(), dims=None, refs=None, why=None):
    """Corrects an EXISTING sketch in place: the way to change a wall instead of stacking a feature on it. remove: segments to take out,
    by SolidWorks name (sketch_describe lists them; their dimensions go with them). The rest of the arguments are those of
    sketch_from_intent; what stays is usable by name: "Line3", "Arc38", points "Line3.start", "Line3.end", "Arc38.center".
    points may also give a rough new place to
    a point that stays ("Arc38.start": (16, 7)): needed when a line has two possible tangent points. Existing dimensions and relations stay. Change a value with set_dim, not here. Ends fully defined or raises: then reload the
    document (reload(doc, discard=True)), the sketch is half edited. Rebuild and read whats_wrong(doc) afterwards."""
    sw_guard.refuse_if_readonly("sketch_edit")
    sw_version.refuse_if_frozen(_H()._doc(doc), "sketch_edit")
    f = _H().feature(_H()._doc(doc), name)
    if f is None:
        raise LookupError("no sketch %r" % name)
    return _draw(doc, name, None, points or {}, entities or {}, relations, dims, refs, why, edit=f, remove=remove)


def sketch_from_intent(doc, name, plane, points, entities, relations=(), dims=None, refs=None, why=None):
    """Draws ONE sketch from its intent and leaves it closed, fully defined and named.

    plane     name of a plane, or a planar face (IFace2).
    points    {"A": (u, v)}  ROUGH places in mm, to the nearest millimetre or so: they only tell SolidWorks which side
              things are on. (x, y, z) = a place in the part instead. "O" is the origin.
    entities  {"Rim": ("arc", centre, start, end, "ccw"|"cw"), "Edge": ("line", a, b), "Bore": ("circle", centre, rough dia),
              "P": ("point", a)}: point names; two entities that use the same point name are joined there.
              "c-line", "c-circle", "c-arc" = construction. ccw / cw: seen in the sketch for (u, v) points, seen from the + side of the
              part's axis for (x, y, z) points (which come out the same whatever the template).
    relations [("tangent", "Edge", "Rim"), ("along_x", "Edge") = a line parallel to the part's X axis, ("same_y", p, q) = two points at
              the same part Y, ("equal", ...), ("symmetric", p, q, axis), ("coincident", point, entity), ("concentric", ...),
              ("collinear", ...), ("coradial", ...), ("midpoint", point, line), ("parallel", ...), ("perpendicular", ...), ("pierce",
              point, edge) = the point where a model edge crosses the sketch plane]  exactly what is meant, nothing twice.
    dims      {"Bore_D": ("dia", "Bore", 10), "Rim_R": ("rad", "Rim", 33), "Post_X": ("x", "O", "Post", 12.5), "Post_Y": ("y", ...),
              "Wall": ("dist", line, line_or_point, 3), "Edge_L": ("len", line, 20), "Ramp_A": ("angle", line, line, 35)}
              x, y, z = measured along the part's axis (a plane's own horizontal depends on the template). Value last; "=Name" links it to a global variable (globals_set). An angle is the one between the two lines
              seen from where they cross.
    refs      {"Post": sketch_ref(...), "Edge0": (x, y, z)}: things outside the sketch, usable in relations and dims; an (x, y, z)
              in the part picks the model edge there.
    why       {"Post_X": "string anchor position from the bow model"}: needed for each value off the 0.05 mm / 0.5 deg grid.

    -> {sketch, status, ids, moved_mm, relations_not_added, free, axes}. Any error removes the sketch and says what to
    change, so the call can simply be repeated."""
    sw_guard.refuse_if_readonly("sketch_from_intent")
    return _draw(doc, name, plane, points, entities, relations, dims, refs, why)


def _draw(doc, name, plane, points, entities, relations, dims, refs, why, edit=None, remove=()):
    H = _H()
    d = H._doc(doc)
    dims, refs, why = dict(dims or {}), dict(refs or {}), dict(why or {})
    if edit is None and H.feature(d, name) is not None:
        raise ValueError("%s exists: edit it (set_dim, sketch_edit) instead of drawing over it" % name)
    vals = {}
    for n, s in dims.items():
        if s[0] not in _KINDS:
            raise ValueError("dimension %s: unknown kind %r (have %s)" % (n, s[0], ", ".join(_KINDS)))
        if _DEFAULT_DIM.match(n):
            raise ValueError("give the dimension a name that says what it is, not %r" % n)
        vals[n] = _value(d, s[-1])
        if is_odd(vals[n][0], s[0] == "angle") and not why.get(n):
            raise ValueError("%s = %g is off the 0.05 mm / 0.5 deg grid: round it, or say why in why={%r: ...}" % (n, vals[n][0], n))
    for r in relations:
        if not _known_rel(r[0]):
            raise ValueError("unknown relation %r (have along_x|y|z, same_x|y|z, %s)" % (r[0], ", ".join(sorted(_REL))))
    sw_version.note_edited(d, "sketch_from_intent" if edit is None else "sketch_edit")
    H._sk_activate(d)
    before = {f.Name for f in H.features(d)}
    restore = H._sk_prefs_on()
    s, err, made, missed, info = None, None, {}, [], {}
    try:
        got = {n: r if isinstance(r, _Ref) else _nearest_edge(d, r) for n, r in refs.items()}
        s = _Draw(d, plane, edit)
        s.refs = got
        if edit is not None:
            s.adopt(remove)
        s.draw(points, entities)
        for r in relations:
            if not s.relate(r[0], list(r[1:])):
                missed.append(" ".join(r))
        for n, spec in dims.items():
            made[n] = (s.dimension(n, spec[0], list(spec[1:-1]), vals[n][0]), spec[0], list(spec[1:-1]))
        s.lay_out(made)
        st = s.sk.GetConstrainedStatus()
        far = max([math.dist(s.rough[n], (p.X, p.Y)) for n, p in s.pts.items()] or [0.0]) * 1e3
        info = {"status": st, "moved_mm": round(far, 2), "relations_not_added": missed, "free": s.free() if st != 3 else [],
                "ids": {**{n: tuple(p.GetID()) for n, p in s.pts.items()},
                        **{n: (g.GetType(),) + tuple(g.GetID()) for n, g in s.ents.items()}},
                "axes": {"u": [round(v, 3) for v in s.t[0:3]], "v": [round(v, 3) for v in s.t[3:6]]}}
        if st != 3:
            raise RuntimeError("%s is not fully defined (status %d). Still free: %s. Relations not added: %s" % (name, st, info["free"], missed))
        flip = s.flipped()
        if flip:
            raise RuntimeError(flip)
    except Exception as ex:  # noqa: BLE001 - raised again below, once the sketch is closed and removed
        err = ex
    finally:
        try:
            d.ClearSelection2(True)
            sm = _cast(d.SketchManager, "ISketchManager")
            if sm.ActiveSketch is not None:
                sm.InsertSketch(err is None)
        finally:
            restore()
    f = edit or next((x for x in H.features(d) if x.Name not in before), None)
    if err is not None:
        if f is not None and edit is None:
            f.Select2(False, 0)
            _cast(d.Extension, "IModelDocExtension").DeleteSelection2(0)
        raise err
    if edit is None:
        f.Name = name
    for n in dims:
        key = "%s@%s" % (n, name)
        if vals[n][1]:
            _link(d, key, vals[n][1])
        if why.get(n):
            dim_rename(d, key, why=why[n])
    return {"sketch": name, **info}


# ================================================================ features with named values
def _finish(d, f, name, dims):
    H = _H()
    if f is None:
        why = H.whats_wrong(d) or "no reason given. A cut that meets no material is refused like this: check toward= and where the sketch " \
            "lies (it is still in the tree). A fillet: try its edges one by one, or a smaller radius"
        raise RuntimeError("%s refused by SolidWorks: %s" % (name, why))
    f = _cast(f, "IFeature")
    f.Name = name
    _name_feature_dims(d, f, dims)
    return {"feature": name, "volume_mm3": round(_vol(d), 3), "bodies": len(H.body_list(d)), "errors": H.whats_wrong(d)}


def _pick_sketch(d, sketch, mark=0):
    n = sketch["sketch"] if isinstance(sketch, dict) else sketch
    f = _H().feature(d, n)
    if f is None:
        raise LookupError("no sketch %r" % n)
    d.ClearSelection2(True)
    f.Select2(False, mark)


def _mark(d, mark):
    sd = _cast(_cast(d.SelectionManager, "ISelectionMgr").CreateSelectData(), "ISelectData")
    sd.Mark = mark
    return sd


def extrude_named(doc, sketch, name, depth_mm=None, depth_name="Depth", cut=False, through=False, back_mm=0, back_name="Depth_Back",
                  flip=False, toward=None):
    """Boss (merged) or cut from the sketch plane. toward="+z", "-x"...: the side depth_mm goes to (without it: along the plane's normal for a
    boss, against it for a cut, flip=True the other way); back_mm goes the other way as well; both may be "=Global". cut=True, through=True: through all, both ways.
    The depth dimensions get the names given. -> {feature, volume_mm3, bodies, errors}: read them."""
    sw_guard.refuse_if_readonly("extrude_named")
    H, d = _H(), _H()._doc(doc)
    sw_version.note_edited(d, "extrude_named")
    fm = _cast(d.FeatureManager, "IFeatureManager")
    if toward:
        n = sketch["sketch"] if isinstance(sketch, dict) else sketch
        if H.feature(d, n) is None:
            raise LookupError("no sketch %r" % n)
        t = _cast(_cast(_cast(H.feature(d, n).GetSpecificFeature2(), "ISketch").ModelToSketchTransform, "IMathTransform").Inverse(), "IMathTransform").ArrayData
        c = t[6 + "xyz".index(toward[-1])] * (-1 if toward[0] == "-" else 1)
        if abs(c) < 0.1:
            raise ValueError("%s is not across the plane of %s" % (toward, n))
        flip = (c < 0) != bool(cut)
    with H.quiet(check_dialogs=False):
        _pick_sketch(d, sketch)
        if through:
            if not cut:
                raise ValueError("through=True is for a cut")
            f = fm.FeatureCut4(False, False, False, 1, 1, 0.01, 0.01, False, False, False, False, 0, 0, False, False, False, False,
                               False, True, True, True, True, False, 0, 0, False, False)
            return _finish(d, f, name, [])
        a, b = _value(d, depth_mm)[0], _value(d, back_mm)[0]
        want = [(depth_mm, depth_name)] + ([(back_mm, back_name)] if b else [])
        if cut:
            f = fm.FeatureCut4(not b, False, flip, 0, 0, a / 1e3, b / 1e3, False, False, False, False, 0, 0, False, False, False, False,
                               False, True, True, True, True, False, 0, 0, False, False)
        else:
            f = fm.FeatureExtrusion3(not b, False, flip, 0, 0, a / 1e3, b / 1e3, False, False, False, False, 0, 0, False, False, False, False,
                                     True, True, True, 0, 0, False)
        return _finish(d, f, name, want)


def revolve_named(doc, sketch, name, cut=False, angle_deg=360, angle_name="Turn", back_deg=0, back_name="Turn_Back", flip=False):
    """Revolves a sketch about its single construction line. Two angles = both ways from the sketch plane."""
    sw_guard.refuse_if_readonly("revolve_named")
    H, d = _H(), _H()._doc(doc)
    sw_version.note_edited(d, "revolve_named")
    fm = _cast(d.FeatureManager, "IFeatureManager")
    with H.quiet(check_dialogs=False):
        _pick_sketch(d, sketch)
        f = fm.FeatureRevolve2(not back_deg, True, False, bool(cut), flip, False, 0, 0, math.radians(angle_deg), math.radians(back_deg), False,
                               False, 0, 0, 0, 0, 0, True, True, True)
        full = abs(angle_deg - 360) < 1e-9
        return _finish(d, f, name, ([] if full else [(angle_deg, angle_name)]) + ([(back_deg, back_name)] if back_deg else []))


def sweep_named(doc, sketch, path_edge, name, cut=True):
    """Sweeps a closed section along a model edge and every edge tangent to it. path_edge: (x, y, z) on the edge, part mm.
    The section's plane must cross that edge; if it crosses it midway, the sweep goes both ways. The path stops where the edge stops or turns a
    corner: read the volume."""
    sw_guard.refuse_if_readonly("sweep_named")
    H, d = _H(), _H()._doc(doc)
    sw_version.note_edited(d, "sweep_named")
    fm = _cast(d.FeatureManager, "IFeatureManager")
    with H.quiet(check_dialogs=False):
        edge = _cast(_nearest_edge(d, path_edge).obj, "IEntity")
        _pick_sketch(d, sketch, 1)
        edge.Select4(True, _mark(d, 4))
        if cut:
            f = fm.InsertCutSwept5(True, True, 0, False, False, 0, 0, False, 0, 0, 0, 0, True, True, 0, True, True, False, False, False, 0, 0)
        else:
            f = fm.InsertProtrusionSwept4(True, True, 0, False, False, 0, 0, False, 0, 0, 0, 0, True, True, True, 0, True, False, 0, 0)
        if f is not None:                                   # the creation call ignores its direction argument
            f = _cast(f, "IFeature")
            q = _cast(f.GetDefinition(), "ISweepFeatureData")
            if q.AccessSelections(d, None):
                q.Direction = 1                             # both ways from the section
                if not f.ModifyDefinition(q, d, None):
                    q.ReleaseSelectionAccess()              # the section is at the end of the path: one way is all there is
        return _finish(d, f, name, [])


def fillet_named(doc, name, radius_mm, near, radius_name="R", tangent=True):
    """Constant fillet on the model edges at the given part points: near=[(x, y, z), ...] mm."""
    sw_guard.refuse_if_readonly("fillet_named")
    H, d = _H(), _H()._doc(doc)
    sw_version.note_edited(d, "fillet_named")
    fm = _cast(d.FeatureManager, "IFeatureManager")
    with H.quiet(check_dialogs=False):
        refs = [_nearest_edge(d, p) for p in near]
        d.ClearSelection2(True)
        for r in refs:
            r.select(True)
        f = fm.FeatureFillet3((1 if tangent else 0) | 2 | 64 | 128, _value(d, radius_mm)[0] / 1e3, 0, 0, 0, 0, 0, None, None, None, None, None, None, None)
        return _finish(d, f, name, [(radius_mm, radius_name)])


def plane_facing(doc, axis):
    """Name of the default plane whose normal is the part's "x", "y" or "z": "Top Plane" faces z in one template and y in another."""
    H, d = _H(), _H()._doc(doc)
    i = "xyz".index(axis)
    for f in H.features(d):
        if f.GetTypeName2() == "RefPlane":
            t = _cast(_cast(f.GetSpecificFeature2(), "IRefPlane").Transform, "IMathTransform").ArrayData
            if abs(abs(t[6 + i]) - 1) < 1e-9 and max(abs(v) for v in t[9:12]) < 1e-12:
                return f.Name
    raise LookupError("no default plane faces %s" % axis)


def plane_named(doc, name, parallel_to, offset_mm=None, through=None, flip=False, offset_name="Offset"):
    """A plane parallel to another one, at a named offset or through a sketch point (through=sketch_ref(...))."""
    sw_guard.refuse_if_readonly("plane_named")
    H, d = _H(), _H()._doc(doc)
    sw_version.note_edited(d, "plane_named")
    fm = _cast(d.FeatureManager, "IFeatureManager")
    with H.quiet(check_dialogs=False):
        base = H.feature(d, parallel_to)
        if base is None:
            raise LookupError("no plane %r" % parallel_to)
        d.ClearSelection2(True)
        base.Select2(False, 0)
        if through is not None:
            _cast(through.obj, through.iface).Select4(True, _mark(d, 1))
            f = fm.InsertRefPlane(1, 0, 4, 0, 0, 0)          # parallel, coincident
            want = []
        else:
            f = fm.InsertRefPlane(8 | (256 if flip else 0), _value(d, offset_mm)[0] / 1e3, 0, 0, 0, 0)
            want = [(offset_mm, offset_name)]
        if f is None:
            raise RuntimeError("plane %s refused" % name)
        f = [x for x in H.features(d) if x.GetTypeName2() == "RefPlane"][-1]
        f.Name = name
        _name_feature_dims(d, f, want)
        return {"plane": name}


# ================================================================ the proof
def edit_test(doc, changes):
    """The proof that a part is editable: on a COPY, one named dimension at a time: change it, rebuild, read errors, volume and box,
    put the value back and check the shape came back. changes: [("Post_D@Sketch_Layout", 9), ("Arm_W@Sketch_Arm", 14, "+")]; the third
    item = the sign the volume change should have ("+", "-" or left out, as for a hole that only moves); a name without @ is a global variable. -> {ok, rows}. The document is not touched."""
    H = _H()
    d = H._doc(doc)
    c, path = _copy_open(d, "edit")
    rows = []
    try:
        H.rebuild(c)
        v0, b0, e0, s0 = _vol(c), _box(c), H.whats_wrong(c), _spread(c)
        near = 1e-6 * max(s0)

        def put(n, val, unit):
            if "@" in n:
                H.set_dim(c, n, revert_on_error=False, **{"value_" + unit: val})
            else:
                globals_set(c, {n: val})
            H.rebuild(c)
        for ch in changes:
            n, val, sign = ch[0], ch[1], (ch[2] if len(ch) > 2 else None)
            if "@" in n:
                r = H.dim(c, n)
                unit = "deg" if "value_deg" in r else "mm"
                old = r["value_" + unit]
            else:
                unit, old = "mm", _value(c, "=" + n)[0]
            try:
                put(n, val, unit)
            except RuntimeError as e:                      # SolidWorks refused the value: nothing moved
                rows.append({"dimension": n, "old": round(old, 4), "new": val, "unit": unit, "errors": [str(e)], "ok": False})
                continue
            err = [e for e in H.whats_wrong(c) if e not in e0]
            v1, b1, s1 = _vol(c), _box(c), _spread(c)
            loose = [f.Name for f, p in H._sk_iter(c) if not H._sk_is_inherited(f, p)
                     and _cast(f.GetSpecificFeature2(), "ISketch").GetConstrainedStatus() != 3]
            put(n, old, unit)
            back = abs(_vol(c) - v0) < 1e-3 and all(abs(x - y) < 1.5e-3 for x, y in zip(_box(c), b0)) \
                and all(abs(x - y) < near for x, y in zip(_spread(c), s0))
            moved = abs(v1 - v0) > 1e-3 or b1 != b0 or any(abs(x - y) > near for x, y in zip(s1, s0))
            rows.append({"dimension": n, "old": round(old, 4), "new": val, "unit": unit, "volume_change_mm3": round(v1 - v0, 2),
                         "box_change_mm": [round(x - y, 3) for x, y in zip(b1, b0)], "shape_moved": moved, "errors": err, "not_defined": loose, "came_back": back,
                         "ok": not err and not loose and moved and back and (sign is None or (v1 > v0) == (sign == "+"))})
        return {"ok": bool(rows) and all(r["ok"] for r in rows) and not e0, "errors_before": e0, "volume_mm3": round(v0, 3), "rows": rows}
    finally:
        _copy_close(c, path)


# ================================================================ stacked patches (rule: correct the original, don't stack)
_CUT, _COMMON = 15902, 15901


def judge_patch(f, earlier, total):
    """Pure logic: does feature f only correct one of the earlier ones? -> None or {corrects, how, sure}.
    f / earlier: {name, kind: boss|cut|fillet|other, add, rem (mm3), axis: unit vector or None, span: (lo, hi) along the axis,
    outline: trims a side wall, on: {earlier name: mm3 of f's change that lies in what that feature added or removed},
    repeats: {earlier name: (n sketch segments on top of its segments, n segments of f)}, parents: names}. total: part volume."""
    by = {e["name"]: e for e in earlier}
    amount = f["add"] + f["rem"]
    if f["kind"] == "fillet":
        hit = [p for p in f["parents"] if by.get(p, {}).get("patch")]
        return {"corrects": hit[0], "how": "fillet or chamfer on an edge of a patch: goes with it", "sure": by[hit[0]].get("sure", "yes")} if hit else None
    if f["kind"] not in ("boss", "cut"):
        return None
    best = max(f["on"].items(), key=lambda kv: kv[1], default=(None, 0.0))
    share = best[1] / amount if amount > 1e-6 else 0.0
    e = by.get(best[0])
    if f["kind"] == "boss" and e and share >= 0.5:
        return {"corrects": e["name"], "how": "boss filling what this cut removed (%.0f %% of it)" % (100 * share), "sure": "yes"}
    if f["kind"] == "cut" and e and share >= 0.5:
        if e["add"] < 0.1 * total:
            turned = f["type"] in ("RevCut", "SweepCut") or bool(f["axis"] and e["axis"] and not _same_axis(f, e))
            return {"corrects": e["name"], "how": "cut trimming what this small boss added (%.0f %% of it)%s" % (
                100 * share, "; other direction: a real operation?" if turned else ""), "sure": "look" if turned else "yes"}
        if f["outline"] and _same_axis(f, e) and f["span"] and e["span"] and f["span"][0] <= e["span"][0] + 1e-3 and f["span"][1] >= e["span"][1] - 1e-3:
            return {"corrects": e["name"], "how": "cut through the full height of this boss, on its outline", "sure": "yes"}
    rep = max(f["repeats"].items(), key=lambda kv: kv[1][0], default=(None, (0, 1)))
    if f["kind"] == "boss":
        same = [x for x in earlier if x["kind"] == "boss" and _same_axis(f, x) and _same_layer(f["span"], x["span"])]
        if same:
            x = max(same, key=lambda e: e["add"])
            return {"corrects": x["name"], "how": "boss between the same two heights as this one: one outline", "sure": "yes"}
    if rep[1][0] >= 2 and rep[1][0] >= 0.3 * rep[1][1] and amount < 0.1 * total:     # a big one is a layer of its own
        return {"corrects": rep[0], "how": "its sketch repeats %d of its %d segments from this feature's sketch" % rep[1], "sure": "look"}
    if amount < SMALL_MM3:
        return {"corrects": best[0] or (f["parents"][0] if f["parents"] else "?"), "how": "changes only %.3f mm3" % amount, "sure": "look"}
    return None


def _same_layer(a, b):
    """Between the same two heights: one end equal, the other within the 0.15 mm a boss is sunk in to merge."""
    if not a or not b:
        return False
    d = sorted(abs(x - y) for x, y in zip(a, b))
    return d[0] < 2e-3 and d[1] < 0.15


def _same_axis(a, b):
    return bool(a["axis"] and b["axis"]) and abs(abs(sum(x * y for x, y in zip(a["axis"], b["axis"]))) - 1) < 1e-6


def _bbox(b):
    return b.GetBodyBox()


def _apart(a, b, pad=1e-7):
    x, y = _bbox(a), _bbox(b)
    return any(x[i] > y[i + 3] + pad or y[i] > x[i + 3] + pad for i in range(3))


def _bodies_op(kind, A, B):
    """Boolean of two lists of temporary bodies (which stay usable). -> (bodies, failures)."""
    bad = 0
    out = []
    for a in A:
        cur = [a]
        if kind == _COMMON:
            for b in B:
                if _apart(a, b):
                    continue
                r, err = _cast(a.Copy(), "IBody2").Operations2(_COMMON, b.Copy(), 0)
                bad += err not in (0, None, NO_HIT)
                out += [_cast(x, "IBody2") for x in r or ()]
            continue
        for b in B:
            nxt = []
            for x in cur:
                if _apart(x, b):
                    nxt.append(x)
                    continue
                r, err = _cast(x.Copy(), "IBody2").Operations2(_CUT, b.Copy(), 0)
                if err not in (0, None):
                    nxt.append(x)
                    bad += err != NO_HIT
                else:
                    nxt += [_cast(y, "IBody2") for y in r or ()]
            cur = nxt
        out += cur
    return out, bad


NO_HIT = 1067                           # swBodyOperationNoIntersect


def _heights(bs, axis):
    """Lowest and highest flat face across the axis (mm); body boxes are too loose for this."""
    hs = []
    for b in bs:
        for f in b.GetFaces() or ():
            q = _cast(_cast(f, "IFace2").GetSurface(), "ISurface")
            if q.IsPlane():
                v = q.PlaneParams                           # normal, then point
                if abs(abs(sum(v[i] * axis[i] for i in range(3))) - 1) < 1e-6:
                    hs.append(sum(v[3 + i] * axis[i] for i in range(3)) * 1e3)
    return (min(hs), max(hs)) if len(hs) > 1 and max(hs) - min(hs) > 1e-6 else None


def _mm3(bs):
    return sum(abs(b.GetMassProperties(1.0)[3]) for b in bs) * 1e9


def _model_segments(sk):
    """The sketch's lines and arcs in part mm: ("line", point, direction, ends) / ("arc", centre, radius, ends), projected on nothing."""
    H = _H()
    pts, segs = H._sk_read(sk)
    t = tuple(_cast(_cast(sk.ModelToSketchTransform, "IMathTransform").Inverse(), "IMathTransform").ArrayData)

    def M(pid):
        x, y = pts[pid]["x"], pts[pid]["y"]
        return tuple((x * t[i] + y * t[3 + i] + t[9 + i]) * 1e3 for i in range(3))
    out = []
    for s in segs:
        if s["constr"] or s["kind"] not in ("line", "arc", "circle"):
            continue
        if s["kind"] == "line":
            out.append(("line", M(s["p0"]), M(s["p1"])))
        else:
            out.append(("arc", M(s["pc"]), s["r"] * 1e3))
    return out, tuple(t[6:9])


def _seg_repeats(a, b, n):
    """Segment a lies on segment b's line or circle, seen along the normal n (both sketches on parallel planes)."""
    def flat(p):
        k = sum(x * y for x, y in zip(p, n))
        return tuple(x - k * y for x, y in zip(p, n))
    if a[0] != b[0]:
        return False
    if a[0] == "arc":
        return math.dist(flat(a[1]), flat(b[1])) < 2e-3 and abs(a[2] - b[2]) < 2e-3
    p, q, u, v = (flat(x) for x in (a[1], a[2], b[1], b[2]))
    L = math.dist(u, v)
    if L < 1e-6 or math.dist(p, q) < 1e-6:
        return False
    e = tuple((y - x) / L for x, y in zip(u, v))

    def off(w):
        w = tuple(x - y for x, y in zip(w, u))
        k = sum(x * y for x, y in zip(w, e))
        return k, math.dist(w, tuple(k * x for x in e))
    (k1, d1), (k2, d2) = off(p), off(q)
    return d1 < 2e-3 and d2 < 2e-3 and min(max(k1, k2), L) - max(min(k1, k2), 0) > 0.05


def patch_audit(doc=None, since=None):
    """Which features only correct an earlier one, and which: the rule is to correct the original sketch, not to stack
    (Gabriel, 2026-12-23). Reads only: works on a hidden copy, feature by feature, comparing the bodies before and after each.
    since="2026-11-29": judge only features created since (the earlier ones are still what they are compared with).
    -> {part, features, patches: [{feature, kind, mm3, corrects, sketch, how, sure, made}], failures}. sure="look": a person decides;
    it may be a real separate operation. Print it with patch_audit_table(a)."""
    H = _H()
    d = H._doc(doc)
    c, path = _copy_open(d, "patch")
    rows, bad = [], 0
    try:
        fm = _cast(c.FeatureManager, "IFeatureManager")
        sk_of = {}
        for s, par in H._sk_iter(c):
            if par is not None:
                sk_of.setdefault(par.Name, s)
        feats = [(f.Name, f.GetTypeName2(), str(f.DateCreated)) for f in _solid_features(c)]
        names = [n for n, _t, _m in feats]
        parents = {}
        for n in names:
            try:
                parents[n] = [_cast(p, "IFeature").Name for p in H.feature(c, n).GetParents() or ()]
            except Exception:  # noqa: BLE001 - some features list no parents
                parents[n] = []
        before = []
        with H.quiet(check_dialogs=False):
            for n, typ, made in feats:
                if not fm.EditRollback(4, n):
                    bad += 1
                    continue
                after = [_cast(b.Copy(), "IBody2") for b in H.body_list(c)]
                add, e1 = _bodies_op(_CUT, after, before)
                rem, e2 = _bodies_op(_CUT, before, after)
                bad += e1 + e2
                va, vr = _mm3(add), _mm3(rem)
                fillet = typ in ("Fillet", "VarFillet", "FaceFillet", "FullRoundFillet", "Chamfer")
                kind = "fillet" if fillet else "other" if typ in ("CombineBodies", "MaterialFolder") else "boss" if va > vr else "cut"
                axis, segs, span = None, [], None
                if n in sk_of and kind in ("boss", "cut"):
                    segs, normal = _model_segments(_cast(sk_of[n].GetSpecificFeature2(), "ISketch"))
                    if typ in ("Extrusion", "ICE", "Boss", "Cut"):
                        k = max(range(3), key=lambda i: abs(normal[i]))        # same sense for all, so heights compare
                        axis = tuple(v if normal[k] > 0 else -v for v in normal)
                        span = _heights(add if kind == "boss" else rem, axis)
                r = {"name": n, "kind": kind, "type": typ, "made": made, "add": va, "rem": vr, "axis": axis, "span": span, "segs": segs,
                     "add_b": add, "rem_b": rem, "parents": [p for p in parents[n] if p in names], "on": {}, "repeats": {}, "outline": False}
                mine = add if kind == "boss" else rem
                for x in rows:
                    theirs = x["rem_b"] if kind == "boss" else x["add_b"]
                    if kind in ("boss", "cut") and mine and theirs:
                        common, e3 = _bodies_op(_COMMON, mine, theirs)
                        bad += e3
                        v = _mm3(common)
                        if v > 1e-6:
                            r["on"][x["name"]] = v
                    if segs and x["segs"] and _same_axis(r, x):
                        k = sum(any(_seg_repeats(a, b, axis) for b in x["segs"]) for a in segs)
                        if k:
                            r["repeats"][x["name"]] = (k, len(segs))
                if kind == "cut" and axis:                  # an outline cut leaves the box of the boss or opens its side: its loop is not inside
                    r["outline"] = bool(r["repeats"])
                rows.append(r)
                before = after
        total = _mm3(before)
        patches = []
        for i, r in enumerate(rows):
            j = judge_patch(r, rows[:i], total)
            if j is None:
                continue
            r["patch"], r["sure"] = True, j["sure"]
            if since:
                try:
                    if datetime.datetime.strptime(r["made"].split(" ")[0], "%m/%d/%Y") < datetime.datetime.strptime(since, "%Y-%m-%d"):
                        continue
                except ValueError:
                    pass
            root = j["corrects"]
            chain = [root]
            while True:                                     # a patch on a patch: name the original too
                k = next((p for p in patches if p["feature"] == chain[-1]), None)
                if k is None or k["corrects"] in chain:
                    break
                chain.append(k["corrects"])
            sk = sk_of.get(chain[-1])
            patches.append({"feature": r["name"], "kind": r["kind"], "mm3": round(r["add"] + r["rem"], 3), "corrects": root,
                            "original": chain[-1], "sketch": sk.Name if sk is not None else None, "how": j["how"], "sure": j["sure"], "made": r["made"]})
        return {"part": d.GetTitle(), "features": len(rows), "volume_mm3": round(total, 3), "patches": patches, "failures": bad,
                "all": [{k: (round(v, 3) if isinstance(v, float) else v) for k, v in r.items() if k in ("name", "kind", "type", "add", "rem", "span", "on", "repeats", "parents")}
                        for r in rows]}
    finally:
        _copy_close(c, path)


def patch_audit_table(a):
    """patch_audit as a markdown table."""
    L = ["**%s: %d features, %d of them only correct an earlier one.**" % (a["part"], a["features"], len(a["patches"])), "",
         "| Feature | mm3 | Corrects | Belongs in | Why | Sure |", "|---|---|---|---|---|---|"]
    for p in a["patches"]:
        L.append("| %s | %.2f | %s | %s | %s | %s |" % (p["feature"], p["mm3"], p["corrects"], p["sketch"] or p["original"], p["how"], p["sure"]))
    if a["failures"]:
        L += ["", "%d body comparisons failed in SolidWorks: read the rows as a minimum." % a["failures"]]
    return "\n".join(L)


def _combine_without(d, f, name):
    """Takes the body made by feature `name` out of a Combine, which otherwise is deleted with it."""
    cb = _cast(f.GetDefinition(), "ICombineBodiesFeatureData")
    if not cb.AccessSelections(d, None):
        raise RuntimeError("cannot open %s" % f.Name)
    ok = False
    try:
        keep, out = [], 0
        for b in cb.BodiesToCombine or ():
            b = _cast(b, "IBody2")
            made = [_cast(_cast(x, "IFace2").GetFeature(), "IFeature").Name for x in b.GetFaces()]
            if made and all(m == name for m in made):
                out += 1
            else:
                keep.append(b)
        if out:
            cb.BodiesToCombine = VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_DISPATCH, keep)
            ok = bool(f.ModifyDefinition(cb, d, None))
            if not ok:
                raise RuntimeError("%s refused its remaining bodies" % f.Name)
    finally:
        if not ok:
            cb.ReleaseSelectionAccess()


def _own_names(f):
    """Names of what a feature absorbed (its sketch)."""
    out, s = set(), _cast(f.GetFirstSubFeature(), "IFeature")
    while s is not None:
        out.add(s.Name)
        s = _cast(s.GetNextSubFeature(), "IFeature")
    return out


def fold_delete(doc, name, with_children=()):
    """Deletes a patch feature and its own sketch, once the original sketch carries the shape. Refuses if other features or sketches hang on
    it, unless they are listed in with_children (deleted too, only if they are patches themselves; a feature takes its own sketch along). A
    Combine that used the patch as a body is not a child to delete: it is given its remaining bodies. -> {deleted, errors}."""
    sw_guard.refuse_if_readonly("fold_delete")
    H = _H()
    d = H._doc(doc)
    sw_version.refuse_if_frozen(d, "fold_delete")
    f = H.feature(d, name)
    if f is None:
        raise LookupError("no feature %r" % name)
    kids = {_cast(c, "IFeature").Name: _cast(c, "IFeature").GetTypeName2() for c in f.GetChildren() or ()}
    goes = set(with_children) | _own_names(f)
    for k in with_children:
        child = H.feature(d, k)
        goes |= _own_names(child) if child is not None else set()
    block = [k for k, t in kids.items() if t != "CombineBodies" and k not in goes]
    if block:
        raise RuntimeError("%s carries %s: move them to the original first, or list them in with_children" % (name, block))
    sw_version.note_edited(d, "fold_delete")
    with H.quiet(check_dialogs=False):
        for k in with_children:
            if H.feature(d, k) is not None:
                fold_delete(d, k)
        for k in [k for k, t in kids.items() if t == "CombineBodies"]:
            _combine_without(d, H.feature(d, k), name)
        d.ClearSelection2(True)
        H.feature(d, name).Select2(False, 0)
        # Absorbed only, not Children (1): something that hangs on it and was not seen must not go with it
        if not _cast(d.Extension, "IModelDocExtension").DeleteSelection2(2):       # swDelete_Absorbed
            raise RuntimeError("SolidWorks refused to delete %s" % name)
        d.ForceRebuild3(False)
    return {"deleted": [name, *with_children], "errors": H.whats_wrong(d)}


def shape_snapshot(doc=None, keep=()):
    """The part's solid bodies as they are now (temporary copies in memory), for shape_compare after a fold. keep: faces (IFace2) that carry
    mates or derived parts: shape_compare says whether each is still the same face for SolidWorks."""
    d = _H()._doc(doc)
    ext = _cast(d.Extension, "IModelDocExtension")
    return {"faces": [ext.GetPersistReference3(f) for f in keep], "bodies": [_cast(b.Copy(), "IBody2") for b in _H().body_list(d)], "volume_mm3": _vol(d), "box_mm": _box(d),
            "features": len(_solid_features(d))}


def _gap(A, B):
    """Largest distance (mm) from the corners and edge points of bodies A to the surface of bodies B, with the point."""
    faces = [(_cast(f, "IFace2"), _cast(f, "IFace2").GetBox()) for b in B for f in b.GetFaces()]
    worst = (0.0, None)
    for b in A:
        for e in b.GetEdges() or ():
            e = _cast(e, "IEdge")
            pr = _cast(e.GetCurveParams3(), "ICurveParamData")
            u0, u1 = pr.UMinValue, pr.UMaxValue
            for k in (0.0, 0.37):
                p = e.Evaluate2(u0 + k * (u1 - u0), 0)[:3]
                best = 1.0
                for f, x in sorted(((f, sum(max(x[i] - p[i], p[i] - x[i + 3], 0) ** 2 for i in range(3)) ** .5) for f, x in faces), key=lambda q: q[1]):
                    if x >= best or best < 1e-7:
                        break
                    q = f.GetClosestPointOn(*p)
                    best = min(best, math.dist(q[:3], p))
                if best * 1e3 > worst[0]:
                    worst = (best * 1e3, tuple(round(v * 1e3, 3) for v in p))
    return worst


def shape_compare(before, doc=None, tol_mm=0.001):
    """Same solid as shape_snapshot? -> {ok, volume_change_mm3, box_change_mm, max_gap_mm, at, features}. max_gap_mm: largest distance
    between the edges of each shape and the surface of the other, both ways."""
    d = _H()._doc(doc)
    now = [_cast(b.Copy(), "IBody2") for b in _H().body_list(d)]
    g = max(_gap(before["bodies"], now), _gap(now, before["bodies"]), key=lambda x: x[0])
    dv = _vol(d) - before["volume_mm3"]
    db = [round(x - y, 4) for x, y in zip(_box(d), before["box_mm"])]
    ext = _cast(d.Extension, "IModelDocExtension")
    lost = []
    for i, r in enumerate(before.get("faces", ())):
        o = ext.GetObjectByPersistReference3(r, 0)
        st = o[1] if isinstance(o, tuple) else 0
        if (o[0] if isinstance(o, tuple) else o) is None or st != 0:
            lost.append(i)
    return {"ok": not lost and g[0] <= tol_mm and max(map(abs, db)) <= tol_mm and abs(dv) < max(0.05, 1e-5 * before["volume_mm3"]) and len(now) == len(before["bodies"]),
            "volume_change_mm3": round(dv, 4), "box_change_mm": db, "max_gap_mm": round(g[0], 5), "at": g[1],
            "kept_faces_lost": lost, "features": (before["features"], len(_solid_features(d)))}
