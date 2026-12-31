"""
Fonctions utilitaires préchargées dans sw_run_script (SolidWorks 2025+, liaison anticipée).

Disponibles directement dans les scripts (ex. find_component("vis")) et via `h.`.
Le module est rechargé automatiquement quand ce fichier change : pas besoin de
redémarrer Claude Desktop pour ajouter une fonction ici.

Toutes les longueurs sont en mètres et les angles en radians (unités de l'API).

Esquisses (fonctions sketch_*, en fin de fichier) : les rendre totalement contraintes avec
des cotes d'intention de conception. Mode d'emploi et règles : docs/SKETCH_METHOD.md.
"""

import math
import os
import re
import time
from contextlib import contextmanager

import pythoncom
from win32com.client import VARIANT

import sw_guard  # lecture seule / chemins interdits (SWMCP_READONLY, SWMCP_DENY_PATHS)
import sw_hidden  # documents ouverts sans fenêtre
import sw_version  # documents d'une version plus ancienne : jamais convertis sur le disque sans accord

__all__ = [
    "docs", "components", "find_component", "find_components", "comp_doc",
    "features", "mates", "whats_wrong", "external_refs",
    "world_point", "world_vector", "cylinders", "coaxial",
    "snapshot_positions", "compare_positions", "save_dirty", "timed", "tree",
    # esquisses (docs/SKETCH_METHOD.md)
    "sketch_audit", "sketch_describe", "sketch_define", "sketch_spline_redraw",
    "sketch_snapshot", "sketch_compare", "sketch_children",
    "sketch_children_snapshot", "sketch_children_compare",
    "sketch_usage", "sketch_delete_unused",
]

# Liés par le serveur à chaque script (voir bind()).
swApp = None
cast = None
C = None
enum_name = None


def bind(sw_app, cast_fn, constants, enum_name_fn):
    global swApp, cast, C, enum_name
    swApp, cast, C, enum_name = sw_app, cast_fn, constants, enum_name_fn
    sw_version.bind(sw_app, cast_fn)


def _doc(doc=None):
    d = cast(doc if doc is not None else swApp.ActiveDoc, "IModelDoc2")
    if d is None:
        raise RuntimeError("Aucun document actif.")
    return d


def _asm(doc=None):
    d = _doc(doc)
    if d.GetType() != C.swDocASSEMBLY:
        raise RuntimeError(f"{d.GetTitle()} n'est pas un assemblage.")
    return cast(d, "IAssemblyDoc"), d


def _arr(values):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in values])


# ---------------------------------------------------------------- documents / composants
def docs():
    """Documents ouverts, typés IModelDoc2."""
    return [cast(d, "IModelDoc2") for d in (swApp.GetDocuments() or ())]


def components(asm=None, top_only=False):
    """Composants (IComponent2) de l'assemblage actif ou donné."""
    a, _ = _asm(asm)
    return [cast(c, "IComponent2") for c in (a.GetComponents(top_only) or ())]


def find_components(key, asm=None):
    """Composants dont le nom (Name2, ex. 'vis-1' ou 'sous-asm-1/vis-2') ou le chemin
    de fichier contient `key` (insensible à la casse)."""
    k = key.lower().replace("/", "\\")
    out = []
    for c in components(asm):
        name = (c.Name2 or "").lower()
        path = (c.GetPathName() or "").lower()
        if k == name or name.endswith("/" + k.replace("\\", "/")) or k in name or k in path:
            out.append(c)
    return out


def find_component(key, asm=None):
    """Premier composant correspondant (correspondance exacte du nom en priorité), ou None."""
    hits = find_components(key, asm)
    exact = [c for c in hits if (c.Name2 or "").lower() == key.lower()]
    return (exact or hits or [None])[0]


def comp_doc(comp):
    """Document (IModelDoc2) d'un composant ; None s'il est supprimé ou allégé."""
    return cast(cast(comp, "IComponent2").GetModelDoc2(), "IModelDoc2")


# ---------------------------------------------------------------- arbre de création
def features(doc=None, sub=False):
    """Fonctions de l'arbre (IFeature), dans l'ordre. sub=True ajoute les sous-fonctions."""
    d = _doc(doc)
    out = []
    f = cast(d.FirstFeature(), "IFeature")
    while f is not None:
        out.append(f)
        if sub:
            s = cast(f.GetFirstSubFeature(), "IFeature")
            while s is not None:
                out.append(s)
                s = cast(s.GetNextSubFeature(), "IFeature")
        f = cast(f.GetNextFeature(), "IFeature")
    return out


def _err(feat):
    code, warn = feat.GetErrorCode2()
    if not code:
        return None
    return {"code": code, "nom": enum_name("swFeatureError_e", code), "avertissement": bool(warn)}


def _mate_walk(group, out, folder=None):
    s = cast(group.GetFirstSubFeature(), "IFeature")
    while s is not None:
        tn = s.GetTypeName2()
        if tn == "FtrFolder":  # mate folders: recurse (41 IMate2 cast failures came from them)
            _mate_walk(s, out, s.Name)
        else:
            try:
                m = cast(s.GetSpecificFeature2(), "IMate2")
            except TypeError:  # InPlace mates and other sub-features without IMate2
                m = None
            ents = []
            if m is not None:
                for i in range(m.GetMateEntityCount()):
                    e = cast(m.MateEntity(i), "IMateEntity2")
                    rc = e.ReferenceComponent
                    ents.append({
                        "composant": rc.Name2 if rc is not None else None,
                        "type": enum_name("swSelectType_e", e.ReferenceType2),
                    })
            typ = enum_name("swMateType_e", m.Type) if m is not None else (
                "inplace" if "InPlace" in tn else tn)
            err = _err(s)
            out.append({
                "nom": s.Name, "type": typ, "supprimee": bool(s.IsSuppressed()), "erreur": err,
                "entites": ents, "feature": s, "mate": m,
                # English keys (same values) for the toolbox style
                "name": s.Name, "suppressed": bool(s.IsSuppressed()), "error": err,
                "entities": ents, "folder": folder, "type_name": tn,
            })
        s = cast(s.GetNextSubFeature(), "IFeature")


def mates(asm=None):
    """Contraintes de l'assemblage : liste de dicts
    {nom, type, supprimee, erreur, entites: [{composant, type}], feature, mate}
    plus les mêmes valeurs en anglais {name, suppressed, error, entities, folder, type_name}.
    Descend dans les dossiers de contraintes ; une contrainte sans IMate2 (InPlace) est
    listée avec type 'inplace' et mate None, au lieu de faire échouer l'appel."""
    _, d = _asm(asm)
    out = []
    for f in features(d):
        if f.GetTypeName2() == "MateGroup":
            _mate_walk(f, out)
    return out


def whats_wrong(doc=None):
    """Liste « Qu'est-ce qui ne va pas ? » : [{fonction, code, nom, avertissement}]."""
    d = _doc(doc)
    ext = cast(d.Extension, "IModelDocExtension")
    if not ext.GetWhatsWrongCount():
        return []
    ok, feats, codes, warns = ext.GetWhatsWrong()
    out = []
    for f, c, w in zip(feats or (), codes or (), warns or ()):
        f = cast(f, "IFeature")
        out.append({"fonction": f.Name if f else None, "code": c,
                    "nom": enum_name("swFeatureError_e", c), "avertissement": bool(w)})
    return out


def external_refs(doc=None):
    """Références externes (contexte d'assemblage, pièces dérivées...) du document."""
    d = _doc(doc)
    ext = cast(d.Extension, "IModelDocExtension")
    if not ext.ListExternalFileReferencesCount():
        return []
    model, comp, feat, dtype, status, ref, featcomp, cfgopt, cfgname = ext.ListExternalFileReferences2()
    keys = ("modele", "composant", "fonction", "type", "statut", "entite", "fonction_composant")
    return [dict(zip(keys, row)) for row in zip(model, comp, feat, dtype, status, ref, featcomp)]


# ---------------------------------------------------------------- géométrie
def _math():
    return cast(swApp.GetMathUtility(), "IMathUtility")


def world_point(comp, xyz):
    """Point exprimé dans le repère du composant -> repère de l'assemblage."""
    p = cast(_math().CreatePoint(_arr(xyz)), "IMathPoint")
    return tuple(cast(p.MultiplyTransform(cast(comp, "IComponent2").Transform2), "IMathPoint").ArrayData)


def world_vector(comp, v):
    """Vecteur (direction) du repère du composant -> repère de l'assemblage."""
    vec = cast(_math().CreateVector(_arr(v)), "IMathVector")
    return tuple(cast(vec.MultiplyTransform(cast(comp, "IComponent2").Transform2), "IMathVector").ArrayData)


def cylinders(comp):
    """Faces cylindriques d'un composant, axes dans le repère de l'assemblage :
    [{face, origine, axe, rayon}]. Les corps d'un composant sont donnés dans le
    repère de sa pièce : la transformation du composant est appliquée ici."""
    comp = cast(comp, "IComponent2")
    out = []
    for b in comp.GetBodies2(C.swSolidBody) or ():
        for f in cast(b, "IBody2").GetFaces() or ():
            face = cast(f, "IFace2")
            s = cast(face.GetSurface(), "ISurface")
            if not s.IsCylinder():
                continue
            p = s.CylinderParams  # (ox, oy, oz, ax, ay, az, r)
            out.append({"face": face, "origine": world_point(comp, p[0:3]),
                        "axe": world_vector(comp, p[3:6]), "rayon": p[6]})
    return out


def _unit(v):
    n = math.sqrt(sum(x * x for x in v))
    return tuple(x / n for x in v)


def coaxial(comp_a, comp_b, tol=1e-5, ang_tol=1e-4):
    """Paires de faces cylindriques coaxiales entre deux composants :
    [(cyl_a, cyl_b, ecart_m)] où cyl_* vient de cylinders()."""
    ca, cb = cylinders(comp_a), cylinders(comp_b)
    out = []
    for a in ca:
        ua = _unit(a["axe"])
        for b in cb:
            ub = _unit(b["axe"])
            cross = (ua[1] * ub[2] - ua[2] * ub[1], ua[2] * ub[0] - ua[0] * ub[2], ua[0] * ub[1] - ua[1] * ub[0])
            if math.sqrt(sum(x * x for x in cross)) > ang_tol:
                continue
            d = tuple(b["origine"][i] - a["origine"][i] for i in range(3))
            t = sum(d[i] * ua[i] for i in range(3))
            dist = math.sqrt(max(0.0, sum(x * x for x in d) - t * t))
            if dist <= tol:
                out.append((a, b, dist))
    return out


# ---------------------------------------------------------------- positions
def snapshot_positions(asm=None):
    """{nom_composant: 12 valeurs de Transform2 (rotation 3x3 + translation)}."""
    return {c.Name2: tuple(c.Transform2.ArrayData)[:12] for c in components(asm) if c.Transform2 is not None}


def compare_positions(before, after, tol=1e-7):
    """Composants qui ont bougé entre deux snapshot_positions :
    [{composant, deplacement_m, rotation}] (rotation = écart max sur la matrice)."""
    out = []
    for name, a in before.items():
        b = after.get(name)
        if b is None:
            out.append({"composant": name, "deplacement_m": None, "rotation": None, "disparu": True})
            continue
        dt = math.sqrt(sum((a[9 + i] - b[9 + i]) ** 2 for i in range(3)))
        dr = max(abs(a[i] - b[i]) for i in range(9))
        if dt > tol or dr > tol:
            out.append({"composant": name, "deplacement_m": dt, "rotation": dr})
    return out


# ---------------------------------------------------------------- enregistrement
def save_dirty(dry_run=False, upgrade=False):
    """Enregistre tous les documents ouverts modifiés et déjà nommés (pièces d'abord,
    puis assemblages, puis mises en plan). À n'utiliser qu'avec l'accord de l'utilisateur.
    dry_run=True liste seulement. Renvoie [{document, ok, erreurs, avertissements}].
    Un fichier d'une version plus ancienne de SolidWorks est « modifié » dès son ouverture : il n'est
    PAS enregistré (ok False, `refus` dit pourquoi), sinon l'ancienne version ne pourrait plus l'ouvrir.
    upgrade=True les enregistre tous au format actuel, seulement si l'utilisateur le demande."""
    if not dry_run:
        sw_guard.refuse_if_readonly("save_dirty")
    order = {C.swDocPART: 0, C.swDocASSEMBLY: 1, C.swDocDRAWING: 2}
    todo = [d for d in docs() if d.GetSaveFlag() and d.GetPathName()]
    todo.sort(key=lambda d: order.get(d.GetType(), 3))
    out = []
    with sw_version.one_reading():  # la liste des documents anciens est lue une seule fois
        for d in todo:
            try:
                if not upgrade:
                    sw_version.check_save(d, "save_dirty")
            except sw_version.UpgradeRefused as e:
                out.append({"document": d.GetPathName(), "ok": None if dry_run else False, "refus": str(e)})
                continue
            if dry_run:
                out.append({"document": d.GetPathName(), "ok": None})
                continue
            with sw_version.allow_upgrade():  # vérifié juste au-dessus, ou demandé
                ok, err, warn = d.Save3(C.swSaveAsOptions_Silent, 0, 0)  # Errors/Warnings sont inout
            out.append({"document": d.GetPathName(), "ok": bool(ok), "erreurs": err, "avertissements": warn})
    return out


@contextmanager
def timed(label="bloc"):
    """with timed("scan"): ...  -> affiche la durée en ms."""
    t = time.perf_counter()
    try:
        yield
    finally:
        print(f"[{label}] {(time.perf_counter() - t) * 1000:.1f} ms")


# ---------------------------------------------------------------- audit
_CONSTRAINED = {1: "inconnu", 2: "sous-contraint", 3: "totalement contraint", 4: "sur-contraint",
                5: "pas de solution", 6: "solution invalide", 7: "résolution auto désactivée"}
_SUPPR = {0: "supprimé", 1: "allégé", 2: "résolu", 3: "résolu", 4: "allégé"}


def tree(doc=None, max_components=500, with_mates=True, with_refs=True):
    """Audit du document en un seul dict (sérialisable en JSON)."""
    d = _doc(doc)
    kind = d.GetType()
    res = {
        "document": {
            "titre": d.GetTitle(), "chemin": d.GetPathName() or None,
            "type": {1: "pièce", 2: "assemblage", 3: "mise en plan"}.get(kind, kind),
            "configuration": cast(d.ConfigurationManager, "IConfigurationManager").ActiveConfiguration.Name
            if kind != C.swDocDRAWING else None,
            "modifie": bool(d.GetSaveFlag()),
            "converti": sw_version.converted(d),  # d'une version plus ancienne, pas encore enregistré
        },
        "erreurs": whats_wrong(d),
    }
    if with_refs:
        try:
            res["references_externes"] = external_refs(d)
        except Exception as e:  # noqa: BLE001
            res["references_externes"] = f"indisponible : {e}"
    if kind == C.swDocASSEMBLY:
        comps = components(d)
        res["nb_composants"] = len(comps)
        lst = []
        for c in comps[:max_components]:
            supp = c.GetSuppression2()
            lst.append({
                "nom": c.Name2,
                "chemin": c.GetPathName(),
                "configuration": c.ReferencedConfiguration,
                "etat": _SUPPR.get(supp, supp),
                "fixe": bool(c.IsFixed()),
                "flexible": c.Solving == C.swComponentFlexibleSolving,
                "contrainte": _CONSTRAINED.get(c.GetConstrainedStatus(), c.GetConstrainedStatus()),
            })
        res["composants"] = lst
        if len(comps) > max_components:
            res["composants_tronques"] = len(comps) - max_components
        if with_mates:
            drop = ("feature", "mate", "name", "suppressed", "error", "entities", "type_name")
            res["contraintes"] = [{k: v for k, v in m.items() if k not in drop
                                   and not (k == "folder" and v is None)} for m in mates(d)]
    elif kind == C.swDocPART:
        res["fonctions"] = [
            {"nom": f.Name, "type": f.GetTypeName2(), "supprimee": bool(f.IsSuppressed()), "erreur": _err(f)}
            for f in features(d)
        ]
    elif kind == C.swDocDRAWING:
        dr = cast(d, "IDrawingDoc")
        sheets = [{"feuille": name} for name in (dr.GetSheetNames() or ())]
        allv = dr.GetViews() or ()  # une liste par feuille : [feuille, vue1, vue2...]
        for i, sheet_views in enumerate(allv):
            if i >= len(sheets):
                break
            vl = []
            for v in list(sheet_views)[1:]:  # le 1er élément est la feuille elle-même
                v = cast(v, "IView")
                vl.append({"vue": v.GetName2(), "modele": v.GetReferencedModelName(),
                           "configuration": v.ReferencedConfiguration})
            sheets[i]["vues"] = vl
        res["feuilles"] = sheets
    return res


# ================================================================== esquisses (sketch_*)
# Esquisses totalement contraintes, avec des cotes d'intention de conception.
# Mode d'emploi : docs/SKETCH_METHOD.md.
#
#   sketch_audit(doc=None)                 -> esquisses sous-contraintes, non heritees
#   sketch_describe(doc, nom)              -> cotes et relations d'une esquisse (liste lisible)
#   sketch_define(doc=None, sketches=None) -> relations + cotes d'intention, une piece par appel
#   sketch_spline_redraw(doc, nom, tol_mm) -> remplace les splines par des lignes et des arcs tangents
#   sketch_snapshot(doc) / sketch_compare(avant, apres) -> verification avant / apres
#   sketch_children(chemin_maitre, dossiers) -> pieces derivees d'un maitre (a reverifier)
#   sketch_children_snapshot(chemins) / sketch_children_compare(avant) -> les derivees, avant / apres
#   sketch_usage(doc, dossiers)            -> a quoi sert chaque esquisse (information)
#   sketch_delete_unused(doc, sketches, dossiers, dry_run) -> supprime des esquisses sans usage,
#                                             seulement sur demande explicite de l'utilisateur
#
# Regles de Gabriel, appliquees par les fonctions :
#   - toute esquisse sous-contrainte se contraint totalement, qu'elle serve ou non ;
#     sketch_define ne supprime jamais rien ;
#   - jamais FullyDefineSketch / cotation automatique en force, jamais de spline
#     (sketch_spline_redraw) ;
#   - aucune erreur de reconstruction apres, ni rouge ni jaune, meme ancienne ('ok' passe a False) ;
#   - on modifie l'esquisse d'origine, on n'empile pas de fonction rustine.
#
# Rien n'est jamais enregistre par ces fonctions : c'est l'appelant qui enregistre,
# apres avoir lu le rapport. Longueurs en metres dans l'API, en mm dans les rapports.

_SK_TOL = 1e-9          # m : en dessous, deux positions sont "les memes" (rien ne doit bouger)
_SK_INHERITED = re.compile(r"-[^<>@]+?(<\d+>)?$")   # Sketch1-HandleStock, Slots-SliderBody_SlotMaster<2>
_SK_STOCK_TYPES = ("Stock", "MirrorStock", "DerivedPart", "MirrorPart")
_SK_REL = {1: "cote distance", 2: "cote angle", 3: "cote rayon", 4: "horizontale", 5: "verticale", 6: "tangente",
           7: "parallele", 8: "perpendiculaire", 9: "coincidente", 10: "concentrique", 11: "symetrique",
           12: "point milieu", 13: "intersection", 14: "egale", 15: "cote diametre", 16: "decalage d'arete",
           17: "fixe", 25: "points alignes horizontalement", 26: "points alignes verticalement",
           27: "colineaire", 28: "coradiale", 32: "arete convertie", 40: "percement", 42: "points fusionnes",
           47: "decalage d'esquisse", 57: "repetition", 73: "rainure", 74: "rainure fixe", 75: "rainures egales"}
_SK_DIMTYPE = {2: "lineaire", 3: "angle", 4: "longueur d'arc", 5: "rayon", 6: "diametre",
               11: "horizontale", 12: "verticale"}
_SK_STATUS = {1: "inconnu", 2: "sous-contrainte", 3: "totalement contrainte", 4: "sur-contrainte",
              5: "pas de solution", 6: "solution invalide", 7: "resolution auto desactivee"}
_SK_KIND = {"sgHORIZONTAL2D": "horizontale", "sgVERTICAL2D": "verticale", "sgTANGENT": "tangente",
            "sgCONCENTRIC": "concentrique", "sgCOINCIDENT": "coincidente", "sgSAMELENGTH": "egale",
            "sgHORIZONTALPOINTS2D": "points alignes horizontalement",
            "sgVERTICALPOINTS2D": "points alignes verticalement", "sgSYMMETRIC": "symetrique",
            "sgPARALLEL": "parallele", "sgPERPENDICULAR": "perpendiculaire", "sgCOLINEAR": "colineaire",
            "sgATMIDDLE": "point milieu", "sgCORADIAL": "coradiale", "sgFIXED": "fixe"}


# ================================================================== lecture
def _sk_iter(doc):
    """(fonction esquisse 2D, fonction parente ou None) pour tout l'arbre, dans l'ordre."""
    out = []
    f = cast(doc.FirstFeature(), "IFeature")
    while f is not None:
        if f.GetTypeName2() == "ProfileFeature":
            out.append((f, None))
        s = cast(f.GetFirstSubFeature(), "IFeature")
        while s is not None:
            if s.GetTypeName2() == "ProfileFeature":
                out.append((s, f))
            s = cast(s.GetNextSubFeature(), "IFeature")
        f = cast(f.GetNextFeature(), "IFeature")
    # une esquisse absorbee sort deux fois (niveau racine et sous sa fonction) : garder celle qui a un parent
    with_parent = set(x.Name for x, par in out if par is not None)
    seen, res = set(), []
    for x, par in out:
        if (par is None and x.Name in with_parent) or x.Name in seen:
            continue
        seen.add(x.Name)
        res.append((x, par))
    return res


def _sk_is_inherited(feat, parent):
    """Esquisse heritee d'une piece maitre (Inserer une piece, symetrie) : non modifiable ici."""
    if parent is not None and parent.GetTypeName2() in _SK_STOCK_TYPES:
        return True
    return bool(_SK_INHERITED.search(feat.Name))


def _sk_read(sk):
    """Lit une esquisse (ISketch) sans la modifier -> (points {id: dict}, segments [dict])."""
    pts = {}

    def reg(p):
        p = cast(p, "ISketchPoint")
        pid = tuple(p.GetID())
        if pid not in pts:
            pts[pid] = {"id": pid, "x": p.X, "y": p.Y, "status": p.Status, "obj": p}
        return pid
    for p in sk.GetSketchPoints2() or ():
        reg(p)
    segs = []
    for s in sk.GetSketchSegments() or ():
        s = cast(s, "ISketchSegment")
        t = s.GetType()
        d = {"id": (t,) + tuple(s.GetID()), "type": t, "name": s.GetName(),
             "constr": bool(s.ConstructionGeometry), "status": s.Status, "obj": s, "len": s.GetLength()}
        if t == 0:
            ln = cast(s, "ISketchLine")
            d.update(kind="line", p0=reg(ln.GetStartPoint2()), p1=reg(ln.GetEndPoint2()))
        elif t == 1:
            arc = cast(s, "ISketchArc")
            circle = bool(arc.IsCircle())
            d.update(kind="circle" if circle else "arc", pc=reg(arc.GetCenterPoint2()),
                     r=arc.GetRadius(), dir=arc.GetRotationDir())
            if circle:
                d.update(p0=None, p1=None)
            else:
                d.update(p0=reg(arc.GetStartPoint2()), p1=reg(arc.GetEndPoint2()))
        else:
            d.update(kind={2: "ellipse", 3: "spline", 4: "text", 5: "parabola"}.get(t, "other"))
        segs.append(d)
    return pts, segs


def _sk_dims(feat):
    """Cotes d'une fonction esquisse : [(IDisplayDimension, IDimension)]."""
    out = []
    d = cast(feat.GetFirstDisplayDimension(), "IDisplayDimension")
    while d is not None:
        out.append((d, cast(d.GetDimension2(0), "IDimension")))
        d = cast(feat.GetNextDisplayDimension(d), "IDisplayDimension")
    return out


def _sk_point_labels(pts, segs):
    """{id point: 'Arc1.centre' / 'Line2.debut' / 'Point(x;y)'} pour des listes lisibles."""
    lab = {}
    for s in segs:
        for key, word in (("pc", "centre"), ("p0", "debut"), ("p1", "fin")):
            pid = s.get(key)
            if pid is not None and pid not in lab and not (s["kind"] == "circle" and key != "pc"):
                lab[pid] = "%s.%s" % (s["name"], word)
    for pid, p in pts.items():
        lab.setdefault(pid, "Point(%.3f;%.3f)" % (p["x"] * 1e3, p["y"] * 1e3))
    return lab


def _sk_rel_entities(rel, lab):
    """Noms lisibles des entites d'une relation (ISketchRelation)."""
    names = []
    types = list(rel.GetEntitiesType() or ())
    ents = list(rel.GetEntities() or ())
    for e, t in zip(ents, types):
        try:
            if t == 2:
                p = cast(e, "ISketchPoint")
                pid = tuple(p.GetID())
                names.append(lab.get(pid, "Point(%.3f;%.3f)" % (p.X * 1e3, p.Y * 1e3)))
            elif t in (3, 4, 5, 6, 7, 9):
                names.append(cast(e, "ISketchSegment").GetName())
            elif t == 14:
                names.append("cote")
            else:
                names.append({1: "sous-esquisse", 10: "plan/face", 11: "cylindre", 13: "surface"}.get(t, "externe"))
        except Exception:  # noqa: BLE001 - entite externe (arete du modele, origine...)
            names.append("externe (modele/origine)")
    return names


def _sk_fmt_value(dm, dd):
    v = dm.SystemValue
    if dd.Type2 == 3:
        return ("%.6f" % math.degrees(v)).rstrip("0").rstrip(".") + " deg"
    return ("%.6f" % (v * 1e3)).rstrip("0").rstrip(".") + " mm"


def _sk_describe_open(feat, sk):
    pts, segs = _sk_read(sk)
    lab = _sk_point_labels(pts, segs)
    rm = cast(sk.RelationManager, "ISketchRelationManager")
    dim_ents = {}
    rels = []
    for r in rm.GetRelations(0) or ():
        r = cast(r, "ISketchRelation")
        t = r.GetRelationType()
        ents = _sk_rel_entities(r, lab)
        dd = r.GetDisplayDimension()
        if dd is not None:
            dm = cast(cast(dd, "IDisplayDimension").GetDimension2(0), "IDimension")
            dim_ents[dm.FullName] = ents
        else:
            rels.append("%s : %s" % (_SK_REL.get(t, "type %d" % t), ", ".join(ents)))
    dims = []
    for dd, dm in _sk_dims(feat):
        dims.append("%s = %s (%s%s) : %s" % (
            dm.FullName.split("@")[0], _sk_fmt_value(dm, dd), _SK_DIMTYPE.get(dd.Type2, "type %d" % dd.Type2),
            ", pilotee" if dm.DrivenState == 1 else "", ", ".join(dim_ents.get(dm.FullName, ["?"]))))
    kinds = {}
    for s in segs:
        k = s["kind"] + (" de construction" if s["constr"] else "")
        kinds[k] = kinds.get(k, 0) + 1
    return {"esquisse": feat.Name, "statut": _SK_STATUS.get(sk.GetConstrainedStatus()),
            "segments": kinds, "cotes": dims, "relations": sorted(rels)}


def sketch_describe(doc=None, nom=None):
    """Cotes et relations d'une esquisse, en clair, pour qu'un concepteur les juge.
    -> {esquisse, statut, segments {type: nombre}, cotes [texte], relations [texte]}.
    nom=None : toutes les esquisses 2D non heritees du document (liste de dicts).
    Lecture seule, l'esquisse n'est pas ouverte."""
    d = _doc(doc)
    out = []
    for f, parent in _sk_iter(d):
        if nom is None and _sk_is_inherited(f, parent):
            continue
        if nom is not None and f.Name != nom:
            continue
        out.append(_sk_describe_open(f, cast(f.GetSpecificFeature2(), "ISketch")))
    if nom is not None:
        if not out:
            raise RuntimeError("Esquisse introuvable : %s" % nom)
        return out[0]
    return out


# ================================================================== audit
def sketch_audit(doc=None, all_sketches=False, dossiers=None):
    """Esquisses 2D sous-contraintes et modifiables du document (les esquisses heritees
    d'une piece maitre sont ignorees : elles se corrigent dans le maitre).
    -> [{esquisse, statut, segments, splines, cotes, supprimee, parent, heritee, sans_usage}]
    all_sketches=True : toutes les esquisses 2D, heritees et contraintes comprises.
    dossiers : dossiers des pieces derivees ; s'il est donne, 'sans_usage' dit si l'esquisse ne
    sert a rien (voir sketch_usage). Information seulement : elle se contraint quand meme."""
    d = _doc(doc)
    unused = set(r["esquisse"] for r in sketch_usage(d, dossiers) if r["sans_usage"]) if dossiers else None
    out = []
    for f, parent in _sk_iter(d):
        sk = cast(f.GetSpecificFeature2(), "ISketch")
        if sk is None:
            continue
        inh = _sk_is_inherited(f, parent)
        st = sk.GetConstrainedStatus()
        if not all_sketches and (inh or st == 3):
            continue
        segs = [cast(s, "ISketchSegment") for s in (sk.GetSketchSegments() or ())]
        real = [s for s in segs if not s.ConstructionGeometry]
        out.append({"esquisse": f.Name, "statut": _SK_STATUS.get(st, st), "segments": len(real),
                    "splines": sum(1 for s in segs if s.GetType() == 3),
                    "points": sk.GetSketchPointsCount2(), "cotes": len(_sk_dims(f)),
                    "supprimee": bool(f.IsSuppressed()), "parent": parent.Name if parent is not None else None,
                    "heritee": inh, "sans_usage": (f.Name in unused) if unused is not None else None})
    return out


# ================================================================== verification avant / apres
def sketch_snapshot(doc=None):
    """Etat d'une piece pour comparer avant / apres (serialisable en JSON) :
    {chemin, esquisses {nom: {statut, points {id: [x, y]}, segments, cotes}}, volumes [m3], erreurs}.
    Les points sont en coordonnees d'esquisse (m)."""
    d = _doc(doc)
    sks = {}
    for f, _parent in _sk_iter(d):
        sk = cast(f.GetSpecificFeature2(), "ISketch")
        if sk is None:
            continue
        pts = {}
        for p in sk.GetSketchPoints2() or ():
            p = cast(p, "ISketchPoint")
            pts["%d,%d" % tuple(p.GetID())] = [p.X, p.Y]
        sks[f.Name] = {"statut": sk.GetConstrainedStatus(), "points": pts,
                       "segments": len(sk.GetSketchSegments() or ()), "cotes": len(_sk_dims(f))}
    vols = []
    if d.GetType() == C.swDocPART:
        for b in cast(d, "IPartDoc").GetBodies2(C.swSolidBody, False) or ():
            vols.append(cast(b, "IBody2").GetMassProperties(1.0)[3])
    errs = set()
    for f in features(d, sub=True):
        code, warn = f.GetErrorCode2()
        if code:
            errs.add("%s: %s%s" % (f.Name, enum_name("swFeatureError_e", code), " (avert.)" if warn else ""))
    try:
        for w in whats_wrong(d):
            errs.add("%s: %s%s" % (w["fonction"], w["nom"], " (avert.)" if w["avertissement"] else ""))
    except Exception:  # noqa: BLE001
        pass
    for name, sk in sks.items():
        if sk["statut"] in (4, 5, 6):
            errs.add("%s: esquisse %s" % (name, _SK_STATUS.get(sk["statut"])))
    return {"chemin": d.GetPathName(), "esquisses": sks, "volumes": sorted(vols), "erreurs": sorted(errs)}


def sketch_compare(avant, apres, tol=_SK_TOL, vol_tol=1e-15):
    """Compare deux sketch_snapshot du meme document.
    -> {ok, deplacement_max_m, esquisses_bougees [{esquisse, deplacement_m}], points_changes [...],
        volume_avant, volume_apres, ecart_volume_m3, nouvelles_erreurs, statuts {nom: (avant, apres)}}
    ok = aucun point deplace de plus de tol, volume identique (vol_tol, m3), et AUCUNE erreur de
    reconstruction apres, rouge ou jaune (avertissement), meme si elle existait deja avant
    (erreurs_avant) : une erreur ancienne se corrige ou se signale, elle ne se laisse pas passer.
    Les esquisses dont le nombre de points a change (redessin de spline) sont listees dans
    points_changes et ne comptent pas dans deplacement_max_m : leur ecart est donne par
    sketch_spline_redraw."""
    moved, changed, statuts = [], [], {}
    dmax = 0.0
    for name, a in avant["esquisses"].items():
        b = apres["esquisses"].get(name)
        if b is None:
            changed.append({"esquisse": name, "disparue": True})
            continue
        if a["statut"] != b["statut"]:
            statuts[name] = (_SK_STATUS.get(a["statut"]), _SK_STATUS.get(b["statut"]))
        if set(a["points"]) != set(b["points"]):
            changed.append({"esquisse": name, "points_avant": len(a["points"]), "points_apres": len(b["points"])})
            continue
        m = 0.0
        for k, (x, y) in a["points"].items():
            x2, y2 = b["points"][k]
            m = max(m, math.hypot(x2 - x, y2 - y))
        dmax = max(dmax, m)
        if m > tol:
            moved.append({"esquisse": name, "deplacement_m": m})
    va, vb = sum(avant["volumes"]), sum(apres["volumes"])
    new_err = [e for e in apres["erreurs"] if e not in avant["erreurs"]]
    # regle de Gabriel : aucune erreur de reconstruction, ni rouge ni jaune (avertissement), nouvelle ou ancienne
    ok = (not moved and abs(vb - va) <= vol_tol and not apres["erreurs"]
          and len(avant["volumes"]) == len(apres["volumes"]))
    return {"ok": ok, "deplacement_max_m": dmax, "esquisses_bougees": moved, "points_changes": changed,
            "volume_avant": va, "volume_apres": vb, "ecart_volume_m3": vb - va,
            "corps": (len(avant["volumes"]), len(apres["volumes"])),
            "nouvelles_erreurs": new_err, "erreurs_apres": list(apres["erreurs"]),
            "erreurs_avant": list(avant["erreurs"]), "statuts": statuts}


def sketch_children(chemin_maitre, dossiers):
    """Pieces et assemblages des dossiers donnes qui referencent directement le fichier maitre
    (pieces derivees, symetriques, contexte). Fichiers fermes ou ouverts. -> [chemins]"""
    target = os.path.normcase(os.path.abspath(chemin_maitre))
    out = []
    for folder in dossiers:
        for name in sorted(os.listdir(folder)):
            if name.startswith("~$") or not name.lower().endswith((".sldprt", ".sldasm")):
                continue
            path = os.path.join(folder, name)
            if os.path.normcase(os.path.abspath(path)) == target:
                continue
            deps = swApp.GetDocumentDependencies2(path, False, True, False) or ()
            if any(os.path.normcase(os.path.abspath(p)) == target for p in deps[1::2]):
                out.append(path)
    return out


def _sk_open_hidden(path):
    """Ouvre une piece sans l'afficher (ou la retrouve si elle est deja ouverte).
    -> (doc, etait_deja_ouverte)"""
    for d in docs():
        if os.path.normcase(d.GetPathName()) == os.path.normcase(path):
            return d, True
    kind = C.swDocASSEMBLY if path.lower().endswith(".sldasm") else C.swDocPART
    swApp.DocumentVisible(False, kind)
    try:
        d, _err, _warn = swApp.OpenDoc6(path, kind, C.swOpenDocOptions_Silent, "", 0, 0)
    finally:
        swApp.DocumentVisible(True, kind)
    d = cast(d, "IModelDoc2")
    if d is None:
        raise RuntimeError("Ouverture impossible : %s" % path)
    return d, False


def sketch_children_snapshot(chemins, close=True):
    """Etat de reference des pieces derivees AVANT de toucher au maitre : chaque piece est ouverte
    sans etre affichee, reconstruite (ForceRebuild3), photographiee (sketch_snapshot), puis refermee
    sans enregistrer si elle n'etait pas deja ouverte. -> {chemin: snapshot} (serialisable en JSON)."""
    out = {}
    for path in chemins:
        d, was_open = _sk_open_hidden(path)
        d.ForceRebuild3(False)
        out[path] = sketch_snapshot(d)
        if close and not was_open:
            swApp.CloseDoc(d.GetTitle())
    return out


def sketch_children_compare(avant, close=True, vol_tol=1e-15):
    """Apres la modification du maitre (encore ouvert, enregistre ou non) : rouvre chaque piece
    derivee de `avant` (sketch_children_snapshot), la reconstruit et compare.
    -> {ok, pieces [{piece, ok, ecart_volume_m3, volume_avant, corps, nouvelles_erreurs,
        esquisses_bougees, points_changes}]}
    ok = aucune erreur de reconstruction (rouge ou jaune, nouvelle ou ancienne), meme nombre de
    corps, volume identique a vol_tol pres (m3).
    Apres un redessin de spline, passer vol_tol = l'ecart de volume accepte.
    Les esquisses heritees dont les points ont change sont listees mais ne font pas echouer."""
    res = []
    for path, a in avant.items():
        d, was_open = _sk_open_hidden(path)
        d.ForceRebuild3(False)
        c = sketch_compare(a, sketch_snapshot(d), vol_tol=vol_tol)
        okc = (not c["erreurs_apres"] and c["corps"][0] == c["corps"][1]
               and abs(c["ecart_volume_m3"]) <= vol_tol)
        res.append({"piece": os.path.basename(path), "ok": okc, "ecart_volume_m3": c["ecart_volume_m3"],
                    "volume_avant": c["volume_avant"], "corps": c["corps"],
                    "nouvelles_erreurs": c["nouvelles_erreurs"], "erreurs_apres": c["erreurs_apres"],
                    "esquisses_bougees": c["esquisses_bougees"], "points_changes": c["points_changes"]})
        if close and not was_open:
            swApp.CloseDoc(d.GetTitle())
    return {"ok": all(r["ok"] for r in res), "pieces": res}


# ================================================================== session d'edition
def _sk_prefs_on():
    """Regle les options qui genent l'ajout de cotes par l'API et renvoie la fonction
    qui les retablit. 10 swInputDimValOnCreate (sinon la boite Modifier fige le script),
    100/101 cotes sur-contraignantes -> pilotees sans question, 9 relations automatiques,
    642 mise a l'echelle a la premiere cote."""
    want = {9: False, 10: False, 100: False, 101: True, 642: False}
    old = {t: swApp.GetUserPreferenceToggle(t) for t in want}
    for t, v in want.items():
        swApp.SetUserPreferenceToggle(t, v)

    def restore():
        for t, v in old.items():
            swApp.SetUserPreferenceToggle(t, v)
    return restore


def _sk_decimals(v_m, angle=False):
    """Nombre de decimales (mm ou degres) necessaires pour ecrire la valeur : 0 = valeur ronde.
    Sert a choisir la reference qui donne la cote la plus "ronde" (intention probable)."""
    v = abs(math.degrees(v_m) if angle else v_m * 1e3)
    for n in range(0, 7):
        if abs(v - round(v, n)) < 1e-6:
            return n
    return 7


class _SkSession:
    """Une esquisse ouverte en edition. Toute relation ou cote ajoutee est verifiee
    (statut, aucun point deplace) et retiree si elle sur-contraint ou deplace quelque chose."""

    def __init__(self, doc, feat, snap=0.0):
        self.doc, self.feat = doc, feat
        self.tol = max(_SK_TOL, snap)        # tolerance des tests geometriques (m)
        self.move_tol = max(_SK_TOL, snap)   # deplacement admis depuis l'ouverture (m)
        self.ext = cast(doc.Extension, "IModelDocExtension")
        self.sm = cast(doc.SketchManager, "ISketchManager")
        self.origin_name = "Point1@Origin"
        for f in features(doc):
            if f.GetTypeName2() == "OriginProfileFeature":
                self.origin_name = "Point1@" + f.Name
                break
        doc.ClearSelection2(True)
        if not feat.Select2(False, 0):
            raise RuntimeError("Selection impossible : %s" % feat.Name)
        doc.EditSketch()
        self.sk = cast(self.sm.ActiveSketch, "ISketch")
        if self.sk is None:
            raise RuntimeError("Edition impossible : %s" % feat.Name)
        self.rm = cast(self.sk.RelationManager, "ISketchRelationManager")
        self.added_rel, self.added_dim, self.rejected = [], [], []
        self.ndim = 0
        self.reload()

    # ---- etat
    def reload(self):
        self.pts, self.segs = _sk_read(self.sk)
        self.lab = _sk_point_labels(self.pts, self.segs)
        self.ref0 = {pid: (p["x"], p["y"]) for pid, p in self.pts.items()}
        t = cast(cast(self.sk.ModelToSketchTransform, "IMathTransform").Inverse(), "IMathTransform").ArrayData
        self.xf = tuple(t)

    def refresh(self):
        """Relit positions et statuts (leger). -> deplacement max depuis l'ouverture (m).
        self.step = deplacement max depuis la lecture precedente (effet de la derniere action)."""
        m = step = 0.0
        for pid, p in self.pts.items():
            o = p["obj"]
            x, y = o.X, o.Y
            step = max(step, math.hypot(x - p["x"], y - p["y"]))
            p["x"], p["y"], p["status"] = x, y, o.Status
            x0, y0 = self.ref0[pid]
            m = max(m, math.hypot(x - x0, y - y0))
        for s in self.segs:
            s["status"] = s["obj"].Status
        self.step = step
        return m

    def _revert(self, n0, before):
        """Annule la derniere action (Annuler de SolidWorks : la geometrie revient exactement) ;
        a defaut, supprime les relations ajoutees et replace les points."""
        self.doc.ClearSelection2(True)
        try:
            self.doc.EditUndo2(1)
        except Exception:  # noqa: BLE001
            pass
        if self.rm.GetRelationsCount(0) > n0:
            self._delete_relations_from(n0)
        self.refresh()
        bad = [pid for pid, p in self.pts.items()
               if math.hypot(p["x"] - before[pid][0], p["y"] - before[pid][1]) > _SK_TOL]
        for pid in bad:
            self.pts[pid]["obj"].SetCoords(before[pid][0], before[pid][1], 0.0)
        if bad:
            self.refresh()

    def restore(self):
        """Remet les points a leur position d'ouverture (apres une tentative qui a bouge)."""
        for pid, p in self.pts.items():
            x0, y0 = self.ref0[pid]
            if math.hypot(p["x"] - x0, p["y"] - y0) > _SK_TOL:
                p["obj"].SetCoords(x0, y0, 0.0)
        return self.refresh()

    def status(self):
        return self.sk.GetConstrainedStatus()

    def xy(self, pid):
        p = self.pts[pid]
        return p["x"], p["y"]

    def to_model(self, x, y):
        r = self.xf
        return (x * r[0] + y * r[3] + r[9], x * r[1] + y * r[4] + r[10], x * r[2] + y * r[5] + r[11])

    def name_of(self, o):
        if isinstance(o, str):
            return "origine"
        if isinstance(o, tuple):
            return self.lab.get(o, str(o))
        return o["name"]

    def _select(self, objs):
        self.doc.ClearSelection2(True)
        ok = True
        for i, o in enumerate(objs):
            if isinstance(o, str):          # "ORIGIN"
                ok = bool(self.ext.SelectByID2(self.origin_name, "EXTSKETCHPOINT", 0, 0, 0, i > 0, 0, None, 0)) and ok
            elif isinstance(o, tuple):      # id de point
                ok = bool(self.pts[o]["obj"].Select4(i > 0, None)) and ok
            else:                           # dict segment
                ok = bool(o["obj"].Select4(i > 0, None)) and ok
        return ok

    def _delete_relations_from(self, n0):
        rels = list(self.rm.GetRelations(0) or ())
        for r in rels[n0:]:
            self.rm.DeleteRelation(cast(r, "ISketchRelation"))

    # ---- actions verifiees
    def rel(self, kind, objs, why):
        """Ajoute une relation ('sgTANGENT'...). Retiree si elle sur-contraint ou deplace un point."""
        n0 = self.rm.GetRelationsCount(0)
        before = {pid: (p["x"], p["y"]) for pid, p in self.pts.items()}
        if not self._select(objs):
            return False
        self.doc.SketchAddConstraints(kind)
        self.doc.ClearSelection2(True)
        names = [self.name_of(o) for o in objs]
        if self.rm.GetRelationsCount(0) <= n0:
            self.rejected.append("relation %s (%s) : non ajoutee par SolidWorks" % (
                _SK_KIND.get(kind, kind), ", ".join(names)))
            return False
        st = self.status()
        self.refresh()
        mv = self.step
        if st in (4, 5, 6) or mv > self.move_tol:
            self._revert(n0, before)
            self.rejected.append("relation %s (%s) : %s" % (
                _SK_KIND.get(kind, kind), ", ".join(names),
                "sur-contraint" if st in (4, 5, 6) else "deplace %.2e m" % mv))
            return False
        self.added_rel.append("%s : %s  [%s]" % (_SK_KIND.get(kind, kind), ", ".join(names), why))
        return True

    def dim(self, mode, objs, pos, why):
        """Ajoute une cote : mode 'H', 'V' (entre points) ou 'A' (automatique : rayon, diametre,
        longueur, distance, angle selon la selection). -> 'ok', 'driven' (redondante, retiree) ou 'fail'."""
        n0 = self.rm.GetRelationsCount(0)
        before = {pid: (p["x"], p["y"]) for pid, p in self.pts.items()}
        if not self._select(objs):
            return "fail"
        x, y, z = self.to_model(*pos)
        try:
            if mode == "H":
                dd = self.doc.AddHorizontalDimension2(x, y, z)
            elif mode == "V":
                dd = self.doc.AddVerticalDimension2(x, y, z)
            else:
                dd = self.doc.AddDimension2(x, y, z)
        except Exception:  # noqa: BLE001
            dd = None
        self.doc.ClearSelection2(True)
        if dd is None:
            return "fail"
        dd = cast(dd, "IDisplayDimension")
        dm = cast(dd.GetDimension2(0), "IDimension")
        st = self.status()
        self.refresh()
        mv = self.step
        if dm.DrivenState == 1 or st in (4, 5, 6) or mv > self.move_tol:
            self._revert(n0, before)
            if mv > self.move_tol:
                self.rejected.append("cote %s : deplace %.2e m" % (why, mv))
            return "driven"
        ang = dd.Type2 == 3
        dec = _sk_decimals(dm.SystemValue, ang)
        self.ndim += 1
        self.added_dim.append("%s = %s (%s) : %s  [%s]%s" % (
            dm.FullName.split("@")[0], _sk_fmt_value(dm, dd), _SK_DIMTYPE.get(dd.Type2, "type %d" % dd.Type2),
            ", ".join(self.name_of(o) for o in objs), why,
            "  << quasi nulle : alignement voulu ? (voir presque / snap_um)" if not ang and abs(dm.SystemValue) < 2e-6
            else ("  << valeur non ronde" if dec > 3 else "")))
        return "ok"

    def close(self, rebuild=True):
        self.doc.ClearSelection2(True)
        self.sm.InsertSketch(bool(rebuild))


# ================================================================== geometrie de l'esquisse
class _SkGeo:
    """Vue geometrique de la session : grappes de points confondus, chaines, tangences."""

    def __init__(self, S):
        self.S = S
        self.tol = S.tol
        P = S.pts
        ids = sorted(P, key=lambda k: (P[k]["x"], P[k]["y"]))
        self.cluster = {}
        clusters = []
        for pid in ids:
            x, y = P[pid]["x"], P[pid]["y"]
            hit = None
            for c in reversed(clusters):
                if x - c["x"] > 2 * self.tol:
                    break
                if math.hypot(x - c["x"], y - c["y"]) <= self.tol:
                    hit = c
                    break
            if hit is None:
                hit = {"x": x, "y": y, "pids": []}
                clusters.append(hit)
            hit["pids"].append(pid)
            self.cluster[pid] = id(hit)
        self.clusters = {id(c): c for c in clusters}
        self.ends = {}      # grappe -> [(segment, 'p0'|'p1')]
        self.centres = {}   # grappe -> [segment]
        self.keypts = []    # points utiles : extremites et centres
        seen = set()
        for s in S.segs:
            if s["kind"] in ("line", "arc"):
                for k in ("p0", "p1"):
                    self.ends.setdefault(self.cluster[s[k]], []).append((s, k))
                    if s[k] not in seen:
                        seen.add(s[k])
                        self.keypts.append(s[k])
            if s["kind"] in ("arc", "circle"):
                self.centres.setdefault(self.cluster[s["pc"]], []).append(s)
                if s["pc"] not in seen:
                    seen.add(s["pc"])
                    self.keypts.append(s["pc"])
        has_spline = any(s["kind"] not in ("line", "arc", "circle") for s in S.segs)
        if not has_spline:  # points d'esquisse libres (positions de percage...)
            for pid in P:
                if pid not in seen:
                    seen.add(pid)
                    self.keypts.append(pid)
        self.keyset = set(self.keypts)
        parent = {s["id"]: s["id"] for s in S.segs}

        def find(a):
            while parent[a] != a:
                parent[a] = parent[parent[a]]
                a = parent[a]
            return a
        for lst in self.ends.values():
            for (s, _k) in lst[1:]:
                parent[find(s["id"])] = find(lst[0][0]["id"])
        self.chain = {s["id"]: find(s["id"]) for s in S.segs}
        self.pchain = {}    # point -> chaine d'un segment qui l'utilise (centre compris)
        for s in S.segs:
            for k in ("p0", "p1", "pc"):
                if s.get(k) is not None:
                    self.pchain.setdefault(s[k], self.chain[s["id"]])

    def dirv(self, s):
        (x0, y0), (x1, y1) = self.S.xy(s["p0"]), self.S.xy(s["p1"])
        n = math.hypot(x1 - x0, y1 - y0)
        return ((x1 - x0) / n, (y1 - y0) / n) if n > 0 else (0.0, 0.0)

    def is_h(self, s):
        (x0, y0), (x1, y1) = self.S.xy(s["p0"]), self.S.xy(s["p1"])
        return abs(y1 - y0) <= self.tol < abs(x1 - x0)

    def is_v(self, s):
        (x0, y0), (x1, y1) = self.S.xy(s["p0"]), self.S.xy(s["p1"])
        return abs(x1 - x0) <= self.tol < abs(y1 - y0)

    def tangent_at(self, a, b, cl):
        """a et b (ligne/arc) se rejoignent a la grappe cl : sont-ils tangents (a self.tol pres) ?"""
        c = self.clusters[cl]
        px, py = c["x"], c["y"]
        if a["kind"] == "line" and b["kind"] == "line":
            return False
        if a["kind"] == "line" or b["kind"] == "line":
            ln, arc = (a, b) if a["kind"] == "line" else (b, a)
            ux, uy = self.dirv(ln)
            cx, cy = self.S.xy(arc["pc"])
            return abs((px - cx) * ux + (py - cy) * uy) <= 2 * self.tol
        (c1x, c1y), (c2x, c2y) = self.S.xy(a["pc"]), self.S.xy(b["pc"])
        v1, v2 = (c1x - px, c1y - py), (c2x - px, c2y - py)
        n = max(math.hypot(*v1), math.hypot(*v2))
        return n > 0 and abs(v1[0] * v2[1] - v1[1] * v2[0]) / n <= 2 * self.tol

    def sweep(self, arc):
        """Angle balaye par un arc (rad, positif)."""
        cx, cy = self.S.xy(arc["pc"])
        (x0, y0), (x1, y1) = self.S.xy(arc["p0"]), self.S.xy(arc["p1"])
        a0, a1 = math.atan2(y0 - cy, x0 - cx), math.atan2(y1 - cy, x1 - cx)
        d = (a1 - a0) if arc["dir"] == 1 else (a0 - a1)
        return d % (2 * math.pi)

    def on_segment(self, pid, s):
        """Le point est-il sur le segment s, strictement entre ses extremites ?"""
        x, y = self.S.xy(pid)
        if s["kind"] == "line":
            (x0, y0), (x1, y1) = self.S.xy(s["p0"]), self.S.xy(s["p1"])
            L = math.hypot(x1 - x0, y1 - y0)
            if L <= 0:
                return False
            ux, uy = (x1 - x0) / L, (y1 - y0) / L
            t = (x - x0) * ux + (y - y0) * uy
            d = abs((x - x0) * uy - (y - y0) * ux)
            return d <= self.tol and 10 * self.tol < t < L - 10 * self.tol
        if s["kind"] in ("arc", "circle"):
            cx, cy = self.S.xy(s["pc"])
            if abs(math.hypot(x - cx, y - cy) - s["r"]) > self.tol:
                return False
            if s["kind"] == "circle":
                return True
            (x0, y0) = self.S.xy(s["p0"])
            a0, a = math.atan2(y0 - cy, x0 - cx), math.atan2(y - cy, x - cx)
            d = ((a - a0) if s["dir"] == 1 else (a0 - a)) % (2 * math.pi)
            eps = 10 * self.tol / max(s["r"], 1e-6)
            return eps < d < self.sweep(s) - eps
        return False


# ================================================================== phase 1 : relations
def _sk_phase_relations(S, G, equal="chain"):
    """Relations dont l'intention est claire dans la geometrie telle qu'elle est (a 1e-9 m) :
    points confondus, origine, horizontale / verticale, tangence aux raccords, concentricite,
    extremite posee sur un autre segment, rayons egaux dans un meme contour (option)."""
    P = S.pts
    lines = [s for s in S.segs if s["kind"] == "line"]
    arcs = [s for s in S.segs if s["kind"] in ("arc", "circle")]

    # 1. points confondus non fusionnes ; point sur l'origine
    for cl, c in G.clusters.items():
        pids = [p for p in c["pids"] if p in G.keyset]
        if not pids:
            continue
        if math.hypot(c["x"], c["y"]) <= G.tol:
            if P[pids[0]]["status"] != 3:
                S.rel("sgCOINCIDENT", [pids[0], "ORIGIN"], "point sur l'origine")
        centre_pids = [s["pc"] for s in G.centres.get(cl, [])]
        uniq_ends = list(dict.fromkeys(p for p in pids if p not in centre_pids))
        for pid in uniq_ends[1:]:
            if P[pid]["status"] != 3 or P[uniq_ends[0]]["status"] != 3:
                S.rel("sgCOINCIDENT", [uniq_ends[0], pid], "extremites confondues")
        uniq_c = list(dict.fromkeys(centre_pids))
        if uniq_c and uniq_ends and (P[uniq_c[0]]["status"] != 3 or P[uniq_ends[0]]["status"] != 3):
            S.rel("sgCOINCIDENT", [uniq_c[0], uniq_ends[0]], "centre sur une extremite")

    # 2. horizontale / verticale
    for s in lines:
        if s["status"] == 3:
            continue
        if G.is_h(s):
            S.rel("sgHORIZONTAL2D", [s], "ligne horizontale")
        elif G.is_v(s):
            S.rel("sgVERTICAL2D", [s], "ligne verticale")

    # 2b. arete interrompue : deux lignes alignees reliees par un seul segment (encoche, bossage)
    done = set()
    for s in S.segs:
        if s["kind"] != "arc":
            continue
        n0 = [t for (t, _k) in G.ends.get(G.cluster[s["p0"]], []) if t["id"] != s["id"] and t["kind"] == "line"]
        n1 = [t for (t, _k) in G.ends.get(G.cluster[s["p1"]], []) if t["id"] != s["id"] and t["kind"] == "line"]
        if len(n0) == 1 and len(n1) == 1 and abs(G.sweep(s) - math.pi) <= 1e-7 and n0[0]["id"] != n1[0]["id"]                 and not (G.is_h(n0[0]) or G.is_v(n0[0])):
            (ux, uy), (vx, vy) = G.dirv(n0[0]), G.dirv(n1[0])
            key = frozenset((n0[0]["id"], n1[0]["id"]))
            if abs(ux * vy - uy * vx) <= 1e-9 and key not in done:
                done.add(key)
                S.rel("sgPARALLEL", [n0[0], n1[0]], "flancs d'une rainure inclinee")
            continue
        for a in n0:
            for b in n1:
                key = frozenset((a["id"], b["id"]))
                if a["id"] == b["id"] or key in done or (a["status"] == 3 and b["status"] == 3):
                    continue
                (ux, uy), (vx, vy) = G.dirv(a), G.dirv(b)
                (ax, ay), (bx, by) = S.xy(a["p0"]), S.xy(b["p0"])
                if abs(ux * vy - uy * vx) <= 1e-9 and abs((bx - ax) * uy - (by - ay) * ux) <= G.tol:
                    done.add(key)
                    S.rel("sgCOLINEAR", [a, b], "meme arete interrompue par %s" % s["name"])

    # 2c. coin droit entre deux lignes inclinees qui se rejoignent (profil tourne)
    for cl, lst in G.ends.items():
        ls = [t for (t, _k) in lst if t["kind"] == "line"]
        for i in range(len(ls)):
            for j in range(i + 1, len(ls)):
                a, b = ls[i], ls[j]
                if a["id"] == b["id"] or (a["status"] == 3 and b["status"] == 3):
                    continue
                if (G.is_h(a) or G.is_v(a)) and (G.is_h(b) or G.is_v(b)):
                    continue
                (ux, uy), (vx, vy) = G.dirv(a), G.dirv(b)
                if abs(ux * vx + uy * vy) * min(a["len"], b["len"]) <= G.tol:
                    S.rel("sgPERPENDICULAR", [a, b], "coin droit")

    # 3. tangence aux raccords
    for cl, lst in G.ends.items():
        for i in range(len(lst)):
            for j in range(i + 1, len(lst)):
                a, b = lst[i][0], lst[j][0]
                if a["id"] == b["id"] or (a["status"] == 3 and b["status"] == 3):
                    continue
                if G.tangent_at(a, b, cl):
                    S.rel("sgTANGENT", [a, b], "raccord tangent")

    # 4. concentricite (centres confondus, points distincts)
    for cl, lst in G.centres.items():
        first = lst[0]
        for s in lst[1:]:
            if s["pc"] != first["pc"] and not (s["status"] == 3 and first["status"] == 3):
                S.rel("sgCONCENTRIC", [first, s], "meme centre")

    # 5. extremite posee sur un autre segment (jonction en T) ; centre sur une ligne de construction
    all_centres = set(s["pc"] for s in arcs)
    for pid in G.keypts:
        if P[pid]["status"] == 3:
            continue
        is_centre = pid in all_centres
        for s in S.segs:
            if s["kind"] not in ("line", "arc", "circle") or pid in (s.get("p0"), s.get("p1"), s.get("pc")):
                continue
            if is_centre and not (s["kind"] == "line" and s["constr"]):
                continue
            if any(G.cluster[pid] == G.cluster[s[k]] for k in ("p0", "p1") if s["kind"] != "circle"):
                continue
            if G.on_segment(pid, s):
                S.rel("sgCOINCIDENT", [pid, s], "centre sur l'axe de construction" if is_centre
                      else "extremite posee sur le segment")

    # 6. rayons egaux dans un meme contour (conges d'un meme profil)
    if equal in ("chain", "all"):
        groups = {}
        for s in arcs:
            if s["kind"] == "circle" and equal != "all":
                continue
            key = (round(s["r"] / G.tol), G.chain[s["id"]] if equal == "chain" else 0)
            groups.setdefault(key, []).append(s)
        for lst in groups.values():
            first = lst[0]
            for s in lst[1:]:
                if s["status"] == 3 and first["status"] == 3:
                    continue
                if G.cluster[s["pc"]] == G.cluster[first["pc"]]:
                    continue  # concentriques et de meme rayon : meme cercle, pas une intention "egale"
                S.rel("sgSAMELENGTH", [first, s], "meme rayon dans le meme contour")


# ================================================================== phase 2 : cotes
class _SkDimPlan:
    """Cotes d'intention, posees de proche en proche a partir de ce qui est deja defini.
    Pour chaque degre de liberte restant on choisit la reference qui donne la valeur la plus
    ronde (origine, centre deja place, arete deja placee) ; une cote redondante revient
    'pilotee' de SolidWorks : elle est retiree aussitot et la direction est notee comme definie."""

    def __init__(self, S, G, align_centres=False, datums=None):
        self.S, self.G = S, G
        self.align = align_centres
        self.datums = [(x * 1e-3, y * 1e-3) for x, y in (datums or [])]
        self.fx, self.fy = set(), set()        # points dont x / y est defini
        self.lx, self.ly = set(), set()        # lignes verticales dont x est defini / horizontales dont y l'est
        self.k = 0
        self.centre_ids = set(s["pc"] for s in S.segs if s["kind"] in ("arc", "circle"))

    # ---- connaissance
    def sync(self):
        S, G = self.S, self.G
        for pid, p in S.pts.items():
            if p["status"] == 3:
                self.fx.add(pid)
                self.fy.add(pid)
        changed = True
        while changed:
            changed = False
            for s in S.segs:
                if s["kind"] != "line":
                    continue
                for test, pk, lk in ((G.is_v, self.fx, self.lx), (G.is_h, self.fy, self.ly)):
                    if not test(s):
                        continue
                    if s["status"] == 3 or s["id"] in lk or s["p0"] in pk or s["p1"] in pk:
                        new = {s["p0"], s["p1"]} - pk
                        if new or s["id"] not in lk:
                            pk |= new
                            lk.add(s["id"])
                            changed = True
            for c in G.clusters.values():
                for known in (self.fx, self.fy):
                    if any(p in known for p in c["pids"]) and not all(p in known for p in c["pids"]):
                        known.update(c["pids"])
                        changed = True

    def off(self):
        self.k += 1
        return 0.003 + 0.002 * (self.k % 5)

    def _is_datum(self, x, y):
        return any(math.hypot(x - dx, y - dy) < 1e-6 for dx, dy in self.datums)

    def refs(self, axis, exclude_cluster=None, chain=None):
        """References possibles pour une cote selon l'axe ('x' : cote horizontale, 'y' : verticale).
        -> [(priorite, objet selectionnable, coordonnee, nom)]"""
        S, G = self.S, self.G
        known_p = self.fx if axis == "x" else self.fy
        out = [(1, "ORIGIN", 0.0, "origine")]
        seen = set()
        for pid in G.keypts:
            cl = G.cluster[pid]
            if pid not in known_p or cl in seen or cl == exclude_cluster:
                continue
            seen.add(cl)
            x, y = S.xy(pid)
            if self._is_datum(x, y):
                pr = -1
            elif pid in self.centre_ids:
                pr = -0.5 if chain is not None and G.pchain.get(pid) == chain else 0
            else:
                pr = 3
            out.append((pr, pid, x if axis == "x" else y, S.lab[pid]))
        known_l = self.lx if axis == "x" else self.ly
        for s in S.segs:
            if s["kind"] == "line" and s["id"] in known_l and not s["constr"]:
                x, y = S.xy(s["p0"])
                out.append((2 if chain is None or G.chain[s["id"]] != chain else 1, s,
                            x if axis == "x" else y, s["name"]))
        return out

    def best(self, axis, value, exclude_cluster=None, chain=None):
        """References triees pour placer `value` (coordonnee x ou y) : valeur la plus ronde, puis
        priorite (repere donne, centre, origine / arete du meme contour, arete, extremite), puis la
        plus proche. -> [(decimales, priorite, |ecart|, objet, ecart, nom)] ; decimales = -1 : ecart nul
        avec l'origine (ou un centre si align_centres) -> relation d'alignement, pas de cote."""
        G = self.G
        c = []
        for pr, obj, v, name in self.refs(axis, exclude_cluster, chain):
            d = value - v
            if abs(d) <= G.tol:
                if isinstance(obj, str):
                    c.append((-1, pr, 0.0, obj, 0.0, name))
                elif self.align and isinstance(obj, tuple) and obj in self.centre_ids:
                    c.append((-1, pr + 1, 0.0, obj, 0.0, name))
                continue
            c.append((min(_sk_decimals(d), 4), pr, abs(d), obj, d, name))   # au-dela de 3 decimales : toutes "non rondes"
        c.sort(key=lambda t: t[:3])
        return c

    # ---- cotes elementaires
    def locate_point(self, pid, why, axes=("x", "y"), force=False):
        S, G = self.S, self.G
        x, y = S.xy(pid)
        for axis in axes:
            known = self.fx if axis == "x" else self.fy
            if not force and (pid in known or S.pts[pid]["status"] == 3):
                continue
            cands = self.best(axis, x if axis == "x" else y, exclude_cluster=G.cluster[pid],
                              chain=G.pchain.get(pid))
            if abs(y if axis == "x" else x) <= G.tol:
                # point sur un axe de l'origine (pivot, axe de symetrie) : il se cote depuis l'origine
                cands.sort(key=lambda t: not isinstance(t[3], str))
            for dec, _pr, _ad, obj, d, name in cands[:1]:
                if dec == -1:
                    kind = "sgVERTICALPOINTS2D" if axis == "x" else "sgHORIZONTALPOINTS2D"
                    S.rel(kind, [pid, obj], "aligne sur " + name)
                    known.add(pid)
                    break
                if isinstance(obj, dict):   # distance point - ligne
                    pos = (x - d / 2, y + self.off()) if axis == "x" else (x + self.off(), y - d / 2)
                    r = S.dim("A", [pid, obj], pos, "%s depuis %s" % (why, name))
                else:
                    ox, oy = (0.0, 0.0) if isinstance(obj, str) else S.xy(obj)
                    if axis == "x":
                        r = S.dim("H", [obj, pid], ((x + ox) / 2, max(y, oy) + self.off()),
                                  "%s depuis %s" % (why, name))
                    else:
                        r = S.dim("V", [obj, pid], (max(x, ox) + self.off(), (y + oy) / 2),
                                  "%s depuis %s" % (why, name))
                if r in ("ok", "driven"):
                    known.add(pid)
            self.sync()

    def locate_line(self, s, why):
        """Place une ligne horizontale ou verticale par une distance a une reference."""
        S, G = self.S, self.G
        v = G.is_v(s)
        axis = "x" if v else "y"
        known = self.lx if v else self.ly
        if s["id"] in known or s["status"] == 3:
            return
        (x0, y0), (x1, y1) = S.xy(s["p0"]), S.xy(s["p1"])
        val = x0 if v else y0
        mx, my = (x0 + x1) / 2, (y0 + y1) / 2
        cands = self.best(axis, val, chain=G.chain[s["id"]])
        cands = [c for c in cands if not (isinstance(c[3], tuple) and c[3] in (s["p0"], s["p1"]))]
        for dec, _pr, _ad, obj, d, name in cands[:1]:
            if dec == -1:
                if isinstance(obj, str):
                    S.rel("sgCOINCIDENT", ["ORIGIN", s], "ligne passant par l'origine")
                known.add(s["id"])
                break
            pos = (mx - d / 2, my + self.off()) if v else (mx + self.off(), my - d / 2)
            r = S.dim("A", [s, obj], pos, "%s depuis %s" % (why, name))
            if r in ("ok", "driven"):
                known.add(s["id"])
        self.sync()

    def radius(self, s):
        S = self.S
        if s["status"] == 3:
            return
        cx, cy = S.xy(s["pc"])
        k = s["r"] * 1.3 + 0.002
        a = math.radians(35 + 25 * (self.k % 4))
        self.k += 1
        S.dim("A", [s], (cx + k * math.cos(a), cy + k * math.sin(a)),
              "diametre du percage" if s["kind"] == "circle" else "rayon")

    def length(self, s, why="longueur"):
        S, G = self.S, self.G
        (x0, y0), (x1, y1) = S.xy(s["p0"]), S.xy(s["p1"])
        ux, uy = G.dirv(s)
        o = self.off()
        return S.dim("A", [s], ((x0 + x1) / 2 - uy * o, (y0 + y1) / 2 + ux * o), why)

    def angle(self, a, b, cl):
        """Cote d'angle entre deux lignes qui se rejoignent a la grappe cl."""
        S, G = self.S, self.G
        c = G.clusters[cl]
        dirs = []
        for s in (a, b):
            far = s["p1"] if G.cluster[s["p0"]] == cl else s["p0"]
            fx, fy = S.xy(far)
            n = math.hypot(fx - c["x"], fy - c["y"])
            dirs.append(((fx - c["x"]) / n, (fy - c["y"]) / n))
        bx, by = dirs[0][0] + dirs[1][0], dirs[0][1] + dirs[1][1]
        n = math.hypot(bx, by)
        if n < 1e-6:
            return "fail"
        k = 0.004 + 0.001 * (self.k % 4)
        self.k += 1
        return S.dim("A", [a, b], (c["x"] + bx / n * k, c["y"] + by / n * k), "angle")

    # ---- deroulement
    def run(self):
        S, G = self.S, self.G
        self.sync()
        lines = [s for s in S.segs if s["kind"] == "line"]
        arcs = [s for s in S.segs if s["kind"] in ("arc", "circle")]

        def dist0(pid):
            return math.hypot(*S.xy(pid))

        def datum_first(pid):
            # reperes donnes, puis points sur un axe de l'origine, puis centres partages, puis du plus proche
            x, y = S.xy(pid)
            return (not self._is_datum(x, y), min(abs(x), abs(y)) > G.tol,
                    -len(G.centres.get(G.cluster[pid], [])), dist0(pid))

        # a. rainures : largeur entre les deux flancs paralleles (plutot que le rayon du bout)
        slot_arcs = set()
        for s in arcs:
            if s["kind"] != "arc" or abs(G.sweep(s) - math.pi) > 1e-7:
                continue
            n0 = [t for (t, _k) in G.ends.get(G.cluster[s["p0"]], []) if t["id"] != s["id"] and t["kind"] == "line"]
            n1 = [t for (t, _k) in G.ends.get(G.cluster[s["p1"]], []) if t["id"] != s["id"] and t["kind"] == "line"]
            if len(n0) == 1 and len(n1) == 1 and n0[0]["id"] != n1[0]["id"]:
                (ux, uy), (vx, vy) = G.dirv(n0[0]), G.dirv(n1[0])
                if abs(ux * vy - uy * vx) <= 1e-9:
                    slot_arcs.add(s["id"])
                    if s["status"] != 3:
                        (ax, ay), (bx, by) = S.xy(s["p0"]), S.xy(s["p1"])
                        cx, cy = S.xy(s["pc"])
                        S.dim("A", [n0[0], n1[0]], (cx, cy), "largeur de rainure")
                        S.refresh()

        # b. diametres des percages, rayons des arcs
        for s in sorted(arcs, key=lambda t: (t["kind"] != "circle", -t["r"])):
            self.radius(s)
        self.sync()

        # c. centres porteurs des contours : bouts de rainure, arcs a raccord non tangent, arcs concentriques
        def primary(s):
            if s["kind"] != "arc":
                return False
            if s["id"] in slot_arcs or len(G.centres.get(G.cluster[s["pc"]], [])) > 1:
                return True
            for k in ("p0", "p1"):
                cl = G.cluster[s[k]]
                others = [t for (t, _k) in G.ends.get(cl, []) if t["id"] != s["id"]]
                if not others or not any(G.tangent_at(s, t, cl) for t in others):
                    return True
            return False
        for s in sorted([t for t in arcs if primary(t)], key=lambda t: datum_first(t["pc"])):
            self.locate_point(s["pc"], "centre de %s" % s["name"])

        # d. lignes horizontales / verticales (axes de construction d'abord)
        hv = [s for s in lines if G.is_h(s) or G.is_v(s)]
        for s in sorted(hv, key=lambda t: (not t["constr"], min(dist0(t["p0"]), dist0(t["p1"])))):
            self.locate_line(s, "position de %s" % s["name"])

        # e. centres des percages (cercles)
        for s in sorted([t for t in arcs if t["kind"] == "circle"], key=lambda t: datum_first(t["pc"])):
            self.locate_point(s["pc"], "centre de %s" % s["name"])

        # f. lignes inclinees : angle avec une ligne voisine si la valeur est ronde
        for s in lines:
            if s["status"] == 3 or G.is_h(s) or G.is_v(s):
                continue
            done = False
            for k in ("p0", "p1"):
                cl = G.cluster[s[k]]
                for (t, _k) in G.ends.get(cl, []):
                    if t["id"] == s["id"] or t["kind"] != "line":
                        continue
                    (ux, uy), (vx, vy) = G.dirv(s), G.dirv(t)
                    ang = math.acos(max(-1.0, min(1.0, abs(ux * vx + uy * vy))))
                    if ang > 1e-6 and _sk_decimals(ang, True) <= 2 and self.angle(s, t, cl) == "ok":
                        done = True
                        break
                if done:
                    break
            self.sync()

        # g. ce qui reste : extremites et centres encore libres (longueur de ligne ou cote H / V la plus ronde)
        for _pass in range(2):
            S.refresh()
            self.sync()
            if S.status() == 3:
                break
            rest = [pid for pid in G.keypts if S.pts[pid]["status"] != 3]
            used = set(G.pchain)
            for pid in sorted(rest, key=dist0):
                x, y = S.xy(pid)
                cl = G.cluster[pid]
                tried_len = set()
                for _try in range(3):
                    if S.pts[pid]["status"] == 3:
                        break
                    cands = []
                    for (t, _k) in G.ends.get(cl, []):
                        if t["kind"] == "line" and t["id"] not in tried_len and pid in (t["p0"], t["p1"]) \
                                and not (G.is_h(t) and pid in self.fx) and not (G.is_v(t) and pid in self.fy):
                            cands.append((_sk_decimals(t["len"]), 0, t["len"], "len", t))
                    for axis, known in (("x", self.fx), ("y", self.fy)):
                        if pid in known:
                            continue
                        b = self.best(axis, x if axis == "x" else y, exclude_cluster=cl)
                        if b:
                            cands.append((b[0][0], 1 + b[0][1], b[0][2], axis, None))
                    if not cands:
                        break
                    cands.sort(key=lambda t: t[:3])
                    what, t = cands[0][3], cands[0][4]
                    if what == "len":
                        tried_len.add(t["id"])
                        self.length(t, "longueur de %s" % t["name"])
                    else:
                        self.locate_point(pid, S.lab[pid] + (
                            "" if pid in used else " (point isole : a supprimer ?)"), axes=(what,))
                    S.refresh()
                    self.sync()

        # h. lignes encore libres alors que leurs extremites sont dites definies (droites de
        #    construction infinies...) : longueur, puis extremites, sans se fier aux statuts
        S.refresh()
        if S.status() != 3:
            for s in lines:
                if s["status"] == 3:
                    continue
                if self.length(s, "longueur de %s" % s["name"]) == "ok" and S.status() == 3:
                    break
                for pid in (s["p0"], s["p1"]):
                    if S.status() != 3 and s["obj"].Status != 3:
                        self.locate_point(pid, S.lab[pid], force=True)
                if S.status() == 3 or s["obj"].Status == 3 or G.is_h(s) or G.is_v(s):
                    continue
                note = " (droite libre : a supprimer ?)" if s["constr"] else ""
                (x0, y0), (x1, y1) = S.xy(s["p0"]), S.xy(s["p1"])
                ref = next((t for t in lines if t["id"] != s["id"] and (G.is_h(t) or G.is_v(t))), None)
                if ref is not None:
                    (rx, ry) = S.xy(ref["p0"])
                    S.dim("A", [s, ref], ((x0 + rx) / 2, (y0 + ry) / 2), "angle de %s avec %s%s" % (
                        s["name"], ref["name"], note))
                if s["obj"].Status != 3:
                    S.dim("A", ["ORIGIN", s], (x0 / 2, y0 / 2), "distance de l'origine a %s%s" % (s["name"], note))


# ================================================================== define : une piece par appel
def _sk_activate(d):
    """Les cotes ne s'ajoutent que dans le document actif et visible."""
    act = swApp.ActiveDoc
    if act is None or sw_hidden.key(cast(act, "IModelDoc2")) != sw_hidden.key(d):  # titre si jamais enregistré
        swApp.ActivateDoc3(d.GetTitle(), False, C.swDontRebuildActiveDoc, 0)


def _sk_near_misses(S, loose=2e-6):
    """Presque-relations : ecarts entre la tolerance stricte et `loose` (m). Ce sont en general des
    coordonnees calculees puis arrondies ; a montrer au concepteur (ou a rattraper avec snap_um)."""
    tol, out = S.tol, []
    P = S.pts
    key = set()
    for s in S.segs:
        for k in ("p0", "p1", "pc"):
            if s.get(k) in P and s["kind"] in ("line", "arc", "circle") and not (s["kind"] == "circle" and k != "pc"):
                key.add(s[k])
    for s in S.segs:
        if s["kind"] == "line":
            (x0, y0), (x1, y1) = S.xy(s["p0"]), S.xy(s["p1"])
            if tol < abs(y1 - y0) <= loose < abs(x1 - x0):
                out.append("%s presque horizontale (ecart %.4f um)" % (s["name"], abs(y1 - y0) * 1e6))
            if tol < abs(x1 - x0) <= loose < abs(y1 - y0):
                out.append("%s presque verticale (ecart %.4f um)" % (s["name"], abs(x1 - x0) * 1e6))
    for pid in key:
        x, y = S.xy(pid)
        for v, axe in ((x, "vertical"), (y, "horizontal")):
            if tol < abs(v) <= loose:
                out.append("%s presque sur l'axe %s de l'origine (ecart %.4f um)" % (S.lab[pid], axe, abs(v) * 1e6))
    ids = sorted(key, key=lambda k: (P[k]["x"], P[k]["y"]))
    for i, a in enumerate(ids):
        for b in ids[i + 1:]:
            if P[b]["x"] - P[a]["x"] > loose:
                break
            d = math.hypot(P[b]["x"] - P[a]["x"], P[b]["y"] - P[a]["y"])
            if tol < d <= loose:
                out.append("%s et %s presque confondus (ecart %.4f um)" % (S.lab[a], S.lab[b], d * 1e6))
    arcs = [s for s in S.segs if s["kind"] == "arc"]
    lines = [s for s in S.segs if s["kind"] == "line"]
    for arc in arcs:
        cx, cy = S.xy(arc["pc"])
        for k in ("p0", "p1"):
            px, py = S.xy(arc[k])
            for ln in lines:
                for kk in ("p0", "p1"):
                    qx, qy = S.xy(ln[kk])
                    if math.hypot(qx - px, qy - py) > loose:
                        continue
                    (x0, y0), (x1, y1) = S.xy(ln["p0"]), S.xy(ln["p1"])
                    L = math.hypot(x1 - x0, y1 - y0)
                    if L <= 0:
                        continue
                    dev = abs((px - cx) * (x1 - x0) / L + (py - cy) * (y1 - y0) / L)
                    if 2 * tol < dev <= loose:
                        out.append("%s presque tangent a %s (ecart %.4f um)" % (arc["name"], ln["name"], dev * 1e6))
    return out


def _sk_define_one(d, feat, equal, align_centres, datums, describe, snap):
    rep = {"esquisse": feat.Name}
    if describe:
        rep["avant"] = _sk_describe_open(feat, cast(feat.GetSpecificFeature2(), "ISketch"))
    S = _SkSession(d, feat, snap)
    try:
        rep["statut_avant"] = _SK_STATUS.get(S.status())
        kinds = set(s["kind"] for s in S.segs)
        near = _sk_near_misses(S)
        G = _SkGeo(S)
        _sk_phase_relations(S, G, equal)
        S.refresh()
        if S.status() != 3:
            _SkDimPlan(S, G, align_centres, datums).run()
        mv = S.refresh()
        st = S.status()
        rep.update(statut=_SK_STATUS.get(st), ok=(st == 3 and mv <= S.move_tol), deplacement_m=mv,
                   relations_ajoutees=S.added_rel, cotes_ajoutees=S.added_dim, refuse=S.rejected,
                   presque=near,
                   reste=[] if st == 3 else ([s["name"] for s in S.segs if s["status"] != 3] +
                                             [S.lab[p] for p in G.keypts if S.pts[p]["status"] != 3])[:16])
        if kinds - {"line", "arc", "circle"}:
            rep["non_gere"] = sorted(kinds - {"line", "arc", "circle"})
    finally:
        S.close(True)
    if describe:
        rep["apres"] = _sk_describe_open(feat, cast(feat.GetSpecificFeature2(), "ISketch"))
    return rep


def sketch_define(doc=None, sketches=None, equal="chain", align_centres=False, datums=None,
                  snap_um=0.0, describe=False, verify=True, dossiers=None, include_unused=True):
    """Contraint totalement les esquisses sous-contraintes d'une piece, avec des relations et des
    cotes d'intention (pas de cotes cartesiennes en serie). Un appel par piece. N'enregistre pas.

    Ce qui est ajoute, dans l'ordre, chaque ajout etant verifie (statut, aucun point deplace de
    plus de 1e-9 m) et retire s'il sur-contraint ou deplace :
      1. relations evidentes dans la geometrie telle qu'elle est : points confondus, point sur
         l'origine, horizontale / verticale, coin droit et flancs paralleles des profils tournes,
         arete interrompue par un arc (colineaire), tangence aux raccords, concentricite, extremite
         posee sur un segment, rayons egaux dans un meme contour ;
      2. cotes : largeur des rainures, diametres / rayons, centres porteurs (pivots sur un axe de
         l'origine d'abord, bouts de rainure) depuis la reference qui donne la valeur la plus ronde
         (origine, centre ou arete deja places, meme contour de preference), lignes par distance a
         une reference, percages, angles ronds, puis longueurs / cotes H-V pour ce qui reste.
    Les cotes et relations existantes sont gardees. FullyDefineSketch n'est jamais appele.

    Par defaut (decision de Gabriel), TOUTES les esquisses sous-contraintes sont contraintes, y
    compris celles qui ne servent a rien (aucune fonction n'en depend) ; sketch_define ne supprime
    jamais rien. Supprimer une esquisse sans usage (sketch_usage, sketch_delete_unused) ne se fait
    que sur demande explicite de l'utilisateur, hors de ce flux.

    sketches       : noms a traiter (defaut : toutes les esquisses de sketch_audit sans spline).
    include_unused : True (defaut) = les esquisses sans usage sont contraintes comme les autres, et
                     sketch_usage n'est pas appele ('sans_usage' est vide). False = elles sont
                     seulement listees dans 'sans_usage' / 'ignorees', sans etre cotees.
    dossiers       : avec include_unused=False seulement : ou chercher les pieces derivees pour
                     savoir si une esquisse sert (defaut : le dossier de la piece).
    equal         : 'chain' (defaut) rayons egaux entre arcs d'un meme contour ; 'all' cercles
                    compris, dans toute l'esquisse ; 'none'.
    align_centres : True -> deux centres alignes recoivent une relation d'alignement au lieu
                    de deux cotes de meme valeur (a n'utiliser que si l'alignement est voulu).
    datums        : [(x_mm, y_mm)] points de reference preferes (pivot, percage maitre), en
                    coordonnees d'esquisse ; ils sont places en premier et preferes comme reference.
    snap_um       : 0 (defaut) = rien ne bouge. > 0 : accepte les presque-relations dont l'ecart est
                    inferieur a snap_um micrometres (la geometrie bouge d'autant, le volume aussi) ;
                    a n'utiliser qu'avec l'accord du concepteur, apres avoir lu la liste 'presque'.
    describe      : True -> listes avant / apres des cotes et relations dans le rapport.
    verify        : compare sketch_snapshot avant / apres (points, volume, erreurs). L'etat "avant"
                    est pris apres une reconstruction forcee ; l'ecart du a cette reconstruction
                    seule est donne dans 'reconstruction_seule' (corps enregistre non a jour).

    -> {document, ok, esquisses [{esquisse, statut_avant, statut, ok, relations_ajoutees,
        cotes_ajoutees, refuse, presque, reste, deplacement_m}], ignorees [...], sans_usage [...],
        reconstruction_seule {...}, verification {...}}
    ok global = toutes les esquisses traitees sont totalement contraintes ET la verification passe.
    Le document doit etre une piece ouverte ; il est active (les cotes l'exigent)."""
    sw_guard.refuse_if_readonly("sketch_define")
    d = _doc(doc)
    if d.GetType() != C.swDocPART:
        raise RuntimeError("sketch_define travaille piece par piece (document : %s)." % d.GetTitle())
    sw_version.note_edited(d, "sketch_define")
    _sk_activate(d)
    snap = max(0.0, float(snap_um)) * 1e-6
    out = {"document": d.GetPathName()}
    before = None
    if verify:
        opened = sketch_snapshot(d)
        d.ForceRebuild3(False)
        before = sketch_snapshot(d)
        c0 = sketch_compare(opened, before)
        out["reconstruction_seule"] = {"ecart_volume_m3": c0["ecart_volume_m3"],
                                       "erreurs": list(before["erreurs"]),
                                       "esquisses_bougees": c0["esquisses_bougees"]}
    targets, skipped = [], []
    wanted = set(sketches) if sketches else None
    if dossiers is None and d.GetPathName():
        dossiers = [os.path.dirname(d.GetPathName())]
    unused = set() if include_unused else set(
        r["esquisse"] for r in sketch_usage(d, dossiers) if r["sans_usage"])
    _sk_activate(d)
    out["sans_usage"] = sorted(unused)
    for f, parent in _sk_iter(d):
        sk = cast(f.GetSpecificFeature2(), "ISketch")
        if sk is None or (wanted is not None and f.Name not in wanted):
            continue
        if f.Name in unused:
            if wanted is not None or sk.GetConstrainedStatus() != 3:
                skipped.append({"esquisse": f.Name,
                                "raison": "sans usage : non cotee (include_unused=False)"})
            continue
        if _sk_is_inherited(f, parent):
            if wanted:
                skipped.append({"esquisse": f.Name, "raison": "heritee d'un maitre : corriger le maitre"})
            continue
        if sk.GetConstrainedStatus() == 3:
            continue
        if f.IsSuppressed():
            skipped.append({"esquisse": f.Name, "raison": "supprimee"})
            continue
        nspl = sum(1 for s in (sk.GetSketchSegments() or ()) if cast(s, "ISketchSegment").GetType() == 3)
        if nspl and wanted is None:
            skipped.append({"esquisse": f.Name, "raison": "%d spline(s) : sketch_spline_redraw d'abord" % nspl})
            continue
        targets.append(f)
    reps = []
    restore = _sk_prefs_on()
    try:
        for f in targets:
            try:
                reps.append(_sk_define_one(d, f, equal, align_centres, datums, describe, snap))
            except Exception as e:  # noqa: BLE001
                reps.append({"esquisse": f.Name, "ok": False, "erreur": repr(e)})
    finally:
        restore()
    d.EditRebuild3()
    out.update(esquisses=reps, ignorees=skipped)
    ok = all(r.get("ok") for r in reps)
    if verify:
        d.ForceRebuild3(False)
        out["verification"] = sketch_compare(before, sketch_snapshot(d), tol=max(_SK_TOL, snap),
                                             vol_tol=1e-15 if snap == 0 else float("inf"))
        ok = ok and out["verification"]["ok"]
    out["ok"] = ok
    return out


# ================================================================== splines -> lignes et arcs tangents
def _sk_biarc(p0, t0, p1, t1):
    """Biarc tangent a t0 en p0 et a t1 en p1 (vecteurs unitaires). -> [primitive, primitive] ou None.
    primitive = ('arc', centre, debut, fin, sens(1 = trigo, -1 = horaire), rayon) ou ('line', debut, fin)."""
    vx, vy = p1[0] - p0[0], p1[1] - p0[1]
    tx, ty = t0[0] + t1[0], t0[1] + t1[1]
    vt = vx * tx + vy * ty
    vv = vx * vx + vy * vy
    den = 2.0 * (1.0 - (t0[0] * t1[0] + t0[1] * t1[1]))
    if den > 1e-12:
        d = (-vt + math.sqrt(vt * vt + den * vv)) / den
    else:
        vt1 = vx * t1[0] + vy * t1[1]
        if abs(vt1) < 1e-15:
            return None
        d = vv / (4.0 * vt1)
    if d <= 0:
        return None
    q0 = (p0[0] + d * t0[0], p0[1] + d * t0[1])
    q1 = (p1[0] - d * t1[0], p1[1] - d * t1[1])
    pm = ((q0[0] + q1[0]) / 2, (q0[1] + q1[1]) / 2)
    out = []
    for (pa, ta, pb, rev) in ((p0, t0, pm, False), (p1, t1, pm, True)):
        nx, ny = -ta[1], ta[0]
        wx, wy = pb[0] - pa[0], pb[1] - pa[1]
        ww = wx * wx + wy * wy
        if ww < 1e-24:
            return None
        if wx * ta[0] + wy * ta[1] <= 0 and not rev:
            return None                      # l'arc partirait en arriere
        if rev and wx * ta[0] + wy * ta[1] >= 0:
            return None
        k = wx * nx + wy * ny
        if abs(k) < 1e-9 * math.sqrt(ww):
            prim = ("line", pa, pb) if not rev else ("line", pb, pa)
        else:
            r = ww / (2.0 * k)
            c = (pa[0] + nx * r, pa[1] + ny * r)
            ccw = 1 if r > 0 else -1
            prim = ("arc", c, pa, pb, ccw, abs(r)) if not rev else ("arc", c, pb, pa, ccw, abs(r))
        out.append(prim)
    return out


def _sk_prim_dist(prim, q):
    """Distance d'un point a une primitive (ligne bornee ou arc borne)."""
    if prim[0] == "line":
        (x0, y0), (x1, y1) = prim[1], prim[2]
        L2 = (x1 - x0) ** 2 + (y1 - y0) ** 2
        t = 0.0 if L2 == 0 else max(0.0, min(1.0, ((q[0] - x0) * (x1 - x0) + (q[1] - y0) * (y1 - y0)) / L2))
        return math.hypot(q[0] - x0 - t * (x1 - x0), q[1] - y0 - t * (y1 - y0))
    _, c, a, b, ccw, r = prim
    a0 = math.atan2(a[1] - c[1], a[0] - c[0])
    sw = ((math.atan2(b[1] - c[1], b[0] - c[0]) - a0) * ccw) % (2 * math.pi)
    aq = ((math.atan2(q[1] - c[1], q[0] - c[0]) - a0) * ccw) % (2 * math.pi)
    if aq <= sw:
        return abs(math.hypot(q[0] - c[0], q[1] - c[1]) - r)
    return min(math.hypot(q[0] - a[0], q[1] - a[1]), math.hypot(q[0] - b[0], q[1] - b[1]))


def _sk_prim_sweep(prim):
    _, c, a, b, ccw, _r = prim
    return ((math.atan2(b[1] - c[1], b[0] - c[0]) - math.atan2(a[1] - c[1], a[0] - c[0])) * ccw) % (2 * math.pi)


def _sk_fit_arcs(Q, T, closed, tol, t_start=None, t_end=None, r_max=2.0, r_min=2e-4):
    """Ajuste une suite de lignes et d'arcs tangents sur les echantillons Q (m) d'une courbe.
    T : tangentes unitaires estimees aux echantillons ; t_start / t_end : tangentes imposees aux
    extremites d'une courbe ouverte (raccord tangent avec le segment voisin).
    Etape 1 : les portions vraiment droites (corde a 0,5 um pres, longueur >= 1 mm) deviennent des lignes,
    leur direction s'impose aux raccords. Etape 2 : entre les lignes, des biarcs tangents, chacun
    etendu le plus loin possible tant que l'ecart aux echantillons reste <= tol.
    -> (primitives, ecart_max_m)"""
    n = len(Q)
    T = [tuple(t) for t in T]
    if not closed:
        if t_start is not None:
            T[0] = t_start
        if t_end is not None:
            T[-1] = t_end

    def idx(i):
        return i % n if closed else i

    def seg_dev(prims, i, j):
        m = 0.0
        for k in range(i + 1, j):
            q = Q[idx(k)]
            m = max(m, min(_sk_prim_dist(p, q) for p in prims))
            if m > tol:
                break
        return m

    # --- etape 1 : portions droites
    tol_line = min(tol / 4, 5e-7)
    last = n if closed else n - 1
    fixed = {}        # indice de debut -> indice de fin (ligne)
    i = 0
    lines = []
    while i < last:
        j, best = i + 1, None
        step = 1
        while j <= last:
            a, b = Q[idx(i)], Q[idx(j)]
            L = math.hypot(b[0] - a[0], b[1] - a[1])
            okk = L > 0 and all(
                abs((Q[idx(k)][0] - a[0]) * (b[1] - a[1]) - (Q[idx(k)][1] - a[1]) * (b[0] - a[0])) / L <= tol_line
                for k in range(i + 1, j))
            if okk:
                best = j
                j += step
            else:
                break
        if best is not None:
            a, b = Q[idx(i)], Q[idx(best)]
            L = math.hypot(b[0] - a[0], b[1] - a[1])
            # la direction doit rester proche des tangentes estimees aux deux bouts (sinon ce n'est qu'une corde)
            u = ((b[0] - a[0]) / L, (b[1] - a[1]) / L)
            if L >= max(1e-3, 20 * tol) and best - i >= 3:
                lines.append((i, best, u))
                i = best
                continue
        i += 1
    for (i0, j0, u) in lines:
        fixed[i0] = (j0, u)
        if not (i0 == 0 and not closed and t_start is not None):
            T[idx(i0)] = u
        if not (j0 == n - 1 and not closed and t_end is not None):
            T[idx(j0)] = u

    # --- etape 2 : parcours ; depart sur la fin d'une ligne si la courbe est fermee
    start = 0
    if closed and lines:
        start = lines[0][1] % n
    prims = []
    i = start
    end = start + n if closed else n - 1
    dev_max = 0.0
    line_at = {a % n if closed else a: (b, u) for a, (b, u) in fixed.items()}
    while i < end:
        key = idx(i)
        if key in line_at:
            jb, u = line_at[key]
            jj = i + ((jb - key) % n if closed else jb - key)
            if jj <= end:
                a, b = Q[idx(i)], Q[idx(jj)]
                # ligne exactement dans la direction u, de a jusqu'a la projection de b : on garde a et b
                prims.append(("line", a, b))
                i = jj
                continue
        # prochaine borne : debut de la prochaine ligne, ou fin
        lim = end
        for k in range(i + 1, end + 1):
            if idx(k) in line_at:
                lim = k
                break
        best = None
        lo, step = i, 1
        while lo < lim:                      # extension galopante, bornee a lim
            j = min(lo + step, lim)
            b2 = _sk_biarc(Q[idx(i)], T[idx(i)], Q[idx(j)], T[idx(j)])
            good = b2 is not None and all(
                p[0] == "line" or (r_min <= p[5] <= r_max and _sk_prim_sweep(p) < 3.3) for p in b2)
            dv = seg_dev(b2, i, j) if good else None
            if good and dv <= tol:
                best = (j, b2, dv)
                lo = j
                step *= 2
            else:
                if j - lo <= 1:
                    break
                step = (j - lo) // 2
        if best is None:                     # rien ne passe : petit pas force, meme hors limites de rayon
            j = i + 1
            b2 = None
            while j <= lim and b2 is None:
                b2 = _sk_biarc(Q[idx(i)], T[idx(i)], Q[idx(j)], T[idx(j)])
                if b2 is None:
                    j += 1
            if b2 is None:
                b2 = [("line", Q[idx(i)], Q[idx(lim)])]
                j = lim
            best = (j, b2, seg_dev(b2, i, j))
        j, b2, dv = best
        dev_max = max(dev_max, dv)
        prims.extend(b2)
        i = j
    # fusion des arcs consecutifs de meme cercle
    merged = []
    for p in prims:
        if merged and p[0] == "arc" and merged[-1][0] == "arc" and p[4] == merged[-1][4] \
                and math.hypot(p[1][0] - merged[-1][1][0], p[1][1] - merged[-1][1][1]) < 1e-9 \
                and abs(p[5] - merged[-1][5]) < 1e-9:
            m = merged[-1]
            merged[-1] = ("arc", m[1], m[2], p[3], m[4], m[5])
        else:
            merged.append(p)
    # ecart reel sur tous les echantillons
    dev = 0.0
    for q in Q:
        dev = max(dev, min(_sk_prim_dist(p, q) for p in merged))
    return merged, dev


def _sk_tangents(Q, closed, w):
    """Tangentes unitaires par corde sur +/- w echantillons."""
    n = len(Q)
    T = []
    for i in range(n):
        if closed:
            a, b = Q[(i - w) % n], Q[(i + w) % n]
        else:
            a, b = Q[max(0, i - w)], Q[min(n - 1, i + w)]
        L = math.hypot(b[0] - a[0], b[1] - a[1])
        T.append(((b[0] - a[0]) / L, (b[1] - a[1]) / L) if L > 0 else (1.0, 0.0))
    return T


def _sk_neighbour_tangent(S, G, pid, travel):
    """Tangente unitaire du segment voisin (ligne ou arc) au point pid, orientee comme `travel`,
    si elle en est a moins de 3 degres (raccord tangent voulu). Sinon None."""
    px, py = S.xy(pid)
    for (t, _k) in G.ends.get(G.cluster[pid], []):
        if t["kind"] == "line":
            u = G.dirv(t)
        else:
            cx, cy = S.xy(t["pc"])
            r = math.hypot(px - cx, py - cy)
            if r <= 0:
                continue
            u = (-(py - cy) / r, (px - cx) / r)
        dot = u[0] * travel[0] + u[1] * travel[1]
        if abs(dot) >= math.cos(math.radians(3.0)):
            return (u[0], u[1]) if dot > 0 else (-u[0], -u[1])
    return None


def sketch_spline_redraw(doc=None, nom=None, tol_mm=0.01, define=True, verify=True, **define_opts):
    """Remplace chaque spline d'une esquisse par de vraies lignes et de vrais arcs tangents entre
    eux (jamais de polyligne), a tol_mm pres, puis contraint l'esquisse (define=True).
    N'enregistre pas. Un appel par esquisse.

    Methode : la spline est echantillonnee sur sa courbe reelle ; les portions droites (0,5 um
    sur 1 mm au moins) deviennent des lignes ; le reste est couvert par des biarcs tangents,
    chacun etendu tant que l'ecart a la spline reste <= tol_mm. Aux extremites d'une spline
    ouverte, la tangente du segment voisin est reprise si elle est a moins de 3 degres, pour
    que le raccord tangent soit exact. Les nouvelles extremites tombent exactement sur les anciennes.

    tol_mm : ecart admis entre l'ancienne spline et le nouveau trace. Plus il est serre, plus il
             y a d'arcs. C'est une decision de conception : le volume de la piece (et de ses
             pieces derivees) change d'environ perimetre x tol x epaisseur au plus.
    define_opts : options de sketch_define (equal, align_centres, datums).

    -> {esquisse, ok, splines, lignes, arcs, ecart_max_mm, rayons_mm (min, max), statut,
        relations_ajoutees, cotes_ajoutees, refuse, reste, verification}
    verification : volume et erreurs avant / apres ; l'esquisse redessinee apparait dans
    'points_changes' (ses points ne sont plus les memes), ce qui est attendu.
    Apres un redessin dans une piece maitre : reconstruire et verifier chaque piece derivee
    (sketch_children, sketch_snapshot, sketch_compare) : les faces issues de la spline sont
    remplacees par plusieurs faces, une reference a l'ancienne face peut se perdre."""
    sw_guard.refuse_if_readonly("sketch_spline_redraw")
    d = _doc(doc)
    if d.GetType() != C.swDocPART:
        raise RuntimeError("sketch_spline_redraw travaille dans une piece.")
    sw_version.note_edited(d, "sketch_spline_redraw")
    _sk_activate(d)
    feat = None
    for f, parent in _sk_iter(d):
        if f.Name == nom:
            if _sk_is_inherited(f, parent):
                raise RuntimeError("%s est heritee d'un maitre : redessiner dans le maitre." % nom)
            feat = f
    if feat is None:
        raise RuntimeError("Esquisse introuvable : %s" % nom)
    tol = float(tol_mm) * 1e-3
    out = {"esquisse": nom, "tol_mm": tol_mm}
    before = None
    if verify:
        d.ForceRebuild3(False)
        before = sketch_snapshot(d)
    restore = _sk_prefs_on()
    try:
        S = _SkSession(d, feat)
        try:
            G = _SkGeo(S)
            splines = [s for s in S.segs if s["kind"] == "spline"]
            out["splines"] = len(splines)
            plans = []
            dev_max, radii = 0.0, []
            for s in splines:
                cv = cast(s["obj"].GetCurve(), "ICurve")
                _ok, t0, t1, closed, _per = cv.GetEndParams()
                n = int(max(200, min(1500, s["len"] / 5e-5)))
                Q, T = [], []
                for i in range(n + 1):
                    e = cv.Evaluate2(t0 + (t1 - t0) * i / n, 1)
                    L = math.hypot(e[3], e[4])
                    Q.append((e[0], e[1]))
                    T.append((e[3] / L, e[4] / L) if L > 0 else (1.0, 0.0))
                ts = te = None
                if closed:
                    Q, T = Q[:-1], T[:-1]
                else:
                    fp = cast(s["obj"], "ISketchSpline").GetPoints2() or ()
                    if fp:
                        ps = tuple(cast(fp[0], "ISketchPoint").GetID())
                        pe = tuple(cast(fp[-1], "ISketchPoint").GetID())
                        if ps in S.pts and math.hypot(S.pts[ps]["x"] - Q[0][0], S.pts[ps]["y"] - Q[0][1]) < 1e-9:
                            ts = _sk_neighbour_tangent(S, G, ps, T[0])
                        if pe in S.pts and math.hypot(S.pts[pe]["x"] - Q[-1][0], S.pts[pe]["y"] - Q[-1][1]) < 1e-9:
                            te = _sk_neighbour_tangent(S, G, pe, T[-1])
                best = None
                for w in (0, 4):
                    Tw = T if w == 0 else _sk_tangents(Q, closed, w)
                    prims, dev = _sk_fit_arcs(Q, Tw, closed, tol, ts, te)
                    if dev <= tol * 1.0001 and (best is None or len(prims) < len(best[0])):
                        best = (prims, dev)
                if best is None:
                    raise RuntimeError("Ajustement impossible pour %s a %.4f mm" % (s["name"], tol_mm))
                plans.append((s, best[0]))
                dev_max = max(dev_max, best[1])
                radii += [p[5] for p in best[0] if p[0] == "arc"]
            # remplacement
            nl = na = 0
            for s, prims in plans:
                S._select([s])
                d.EditDelete()
            S.sm.AddToDB = True
            try:
                for _s, prims in plans:
                    for p in prims:
                        if p[0] == "line":
                            seg = S.sm.CreateLine(p[1][0], p[1][1], 0.0, p[2][0], p[2][1], 0.0)
                            nl += 1
                        else:
                            seg = S.sm.CreateArc(p[1][0], p[1][1], 0.0, p[2][0], p[2][1], 0.0,
                                                 p[3][0], p[3][1], 0.0, p[4])
                            na += 1
                        if seg is None:
                            raise RuntimeError("Creation refusee par SolidWorks : %r" % (p,))
            finally:
                S.sm.AddToDB = False
            d.ClearSelection2(True)
            out.update(lignes=nl, arcs=na, ecart_max_mm=dev_max * 1e3,
                       rayons_mm=(min(radii) * 1e3, max(radii) * 1e3) if radii else None)
            S.reload()
            left = sum(1 for s in S.segs if s["kind"] == "spline")
            if left:
                raise RuntimeError("%d spline(s) non supprimee(s)" % left)
            if define:
                G = _SkGeo(S)
                _sk_phase_relations(S, G, define_opts.get("equal", "chain"))
                S.refresh()
                if S.status() != 3:
                    _SkDimPlan(S, G, define_opts.get("align_centres", False), define_opts.get("datums")).run()
            mv = S.refresh()
            st = S.status()
            out.update(statut=_SK_STATUS.get(st), deplacement_m=mv, relations_ajoutees=S.added_rel,
                       cotes_ajoutees=S.added_dim, refuse=S.rejected,
                       reste=[x["name"] for x in S.segs if x["status"] != 3][:16])
            out["ok"] = (st == 3 or not define) and mv <= _SK_TOL
        finally:
            S.close(True)
    finally:
        restore()
    if verify:
        d.ForceRebuild3(False)
        out["verification"] = sketch_compare(before, sketch_snapshot(d), vol_tol=float("inf"))
        out["ok"] = out["ok"] and not out["verification"]["erreurs_apres"] \
            and not out["verification"]["esquisses_bougees"]
    return out


# ================================================================== esquisses sans usage
def sketch_usage(doc=None, dossiers=None):
    """A quoi sert chaque esquisse 2D non heritee de la piece ?
    -> [{esquisse, statut, enfants [fonctions de cette piece qui en dependent],
         derivees {piece derivee: [fonctions qui dependent de l'esquisse heritee]}, sans_usage}]

    Information : 'sans_usage' = aucune fonction n'en depend, ni ici ni dans une piece derivee.
    Decision de Gabriel : une esquisse sans usage se contraint comme les autres (sketch_define) ;
    on ne la supprime (sketch_delete_unused) que si l'utilisateur le demande explicitement.

    dossiers : dossiers ou chercher les pieces derivees (Inserer une piece, symetrie). Sans cet
    argument, 'derivees' est vide et 'sans_usage' ne vaut que pour la piece elle-meme : pour une
    piece MAITRE (SliderBody_SlotMaster, PlateSliderV3, HandleStock...) il faut le donner, sinon
    des esquisses utilisees par les pieces derivees paraitraient inutiles.
    Limite : une contrainte d'assemblage posee sur l'esquisse (contrainte de trajectoire sur
    PinPathsLocal) ou une reference en contexte ne se voit pas d'ici. Avant de supprimer, verifier
    les assemblages qui utilisent la piece (erreurs de contraintes apres reconstruction)."""
    d = _doc(doc)
    rows = {}
    for f, parent in _sk_iter(d):
        if _sk_is_inherited(f, parent):
            continue
        sk = cast(f.GetSpecificFeature2(), "ISketch")
        kids = [cast(c, "IFeature").Name for c in (f.GetChildren() or ())]
        if parent is not None and parent.Name not in kids:
            kids.append(parent.Name)        # esquisse absorbee par sa fonction
        rows[f.Name] = {"esquisse": f.Name, "statut": _SK_STATUS.get(sk.GetConstrainedStatus()) if sk else None,
                        "enfants": kids, "derivees": {}}
    if dossiers and d.GetPathName():
        todo = sketch_children(d.GetPathName(), dossiers)
        seen = set()
        while todo:                      # tout l'arbre de derivation (derivee d'une derivee comprise)
            path = todo.pop(0)
            if path in seen or not path.lower().endswith(".sldprt"):
                continue
            seen.add(path)
            c, was_open = _sk_open_hidden(path)
            try:
                for f, parent in _sk_iter(c):
                    base = f.Name.rsplit("-", 1)[0]
                    if not _sk_is_inherited(f, parent) or base not in rows:
                        continue
                    kids = [cast(k, "IFeature").Name for k in (f.GetChildren() or ())]
                    if kids:
                        rows[base]["derivees"].setdefault(os.path.basename(path), []).extend(kids)
            finally:
                if not was_open:
                    swApp.CloseDoc(c.GetTitle())
            todo.extend(sketch_children(path, dossiers))
    out = []
    for r in rows.values():
        r["sans_usage"] = not r["enfants"] and not r["derivees"]
        out.append(r)
    return out


def sketch_delete_unused(doc=None, sketches=None, dossiers=None, dry_run=True, keep=()):
    """Supprime des esquisses qui ne servent a rien. Hors du flux standard : seulement sur demande
    explicite de l'utilisateur (par defaut, une esquisse sans usage se contraint, sketch_define).
    N'enregistre pas.

    sketches : noms a supprimer ; None = toutes celles que sketch_usage(doc, dossiers) marque
               sans_usage. Une esquisse dont une fonction depend (ici ou dans une piece derivee)
               est toujours refusee.
    dossiers : comme sketch_usage ; OBLIGATOIRE pour une piece maitre.
    dry_run  : True (defaut) = liste seulement ce qui serait supprime. Pour supprimer vraiment
               (dry_run=False) il faut donner les noms dans `sketches` : pas de suppression en bloc.
    keep     : noms a ne jamais supprimer. Y mettre toute esquisse qui porte une contrainte
               d'assemblage ou une reference en contexte : PinPathsLocal de SliderBody_OutPlateV2
               porte les contraintes de trajectoire d'A. Slider et parait "sans usage" vue de la piece.

    -> {supprimees [...], refusees [{esquisse, raison}], verification {...}}
    verification = sketch_compare avant / apres : volume identique, aucune erreur de reconstruction.
    A faire ensuite par l'appelant : reconstruire les pieces derivees (sketch_children_compare) et
    les assemblages qui utilisent la piece, et verifier qu'aucune contrainte n'a perdu sa reference."""
    if not dry_run:
        sw_guard.refuse_if_readonly("sketch_delete_unused")
    d = _doc(doc)
    usage = {r["esquisse"]: r for r in sketch_usage(d, dossiers)}
    if not dry_run and not sketches:
        raise RuntimeError("Donner les noms a supprimer dans `sketches` (lire d'abord la liste en dry_run).")
    names = list(sketches) if sketches else [n for n, r in usage.items() if r["sans_usage"]]
    todo, refused = [], []
    for n in names:
        r = usage.get(n)
        if n in keep:
            refused.append({"esquisse": n, "raison": "dans keep"})
        elif r is None:
            refused.append({"esquisse": n, "raison": "introuvable ou heritee"})
        elif not r["sans_usage"]:
            refused.append({"esquisse": n, "raison": "utilisee par %s %s" % (r["enfants"], r["derivees"] or "")})
        else:
            todo.append(n)
    out = {"supprimees": [], "refusees": refused, "a_supprimer": todo}
    if dry_run or not todo:
        return out
    sw_version.note_edited(d, "sketch_delete_unused")
    d.ForceRebuild3(False)
    before = sketch_snapshot(d)
    ext = cast(d.Extension, "IModelDocExtension")
    for n in todo:
        f = next((x for x, _p in _sk_iter(d) if x.Name == n), None)
        d.ClearSelection2(True)
        if f is not None and f.Select2(False, 0) and ext.DeleteSelection2(0):
            out["supprimees"].append(n)
        else:
            out["refusees"].append({"esquisse": n, "raison": "suppression refusee par SolidWorks"})
    d.ClearSelection2(True)
    d.ForceRebuild3(False)
    after = sketch_snapshot(d)
    for n in out["supprimees"]:
        before["esquisses"].pop(n, None)
    out["verification"] = sketch_compare(before, after)
    return out


# ---------------------------------------------------------------- boîte à outils CAO (cad_tools.py)
# Ajout CAD-TOOLS (2026-12-03) : fonctions de session, contrôles, inventaire, usinabilité,
# congés et chanfreins qui survivent à une modification. Rechargé avec ce fichier ;
# après une modification de cad_tools.py seul, toucher ce fichier (os.utime).
import importlib as _importlib
import sys as _sys

_here = os.path.dirname(os.path.abspath(__file__))
if _here not in _sys.path:
    _sys.path.insert(0, _here)
import cad_tools as _cad_tools  # noqa: E402

_cad_tools = _importlib.reload(_cad_tools)
for _n in _cad_tools.__all__:
    globals()[_n] = getattr(_cad_tools, _n)
__all__ = __all__ + [n for n in _cad_tools.__all__ if n not in __all__]

# ---------------------------------------------------------------- sketches a person can edit (sketch_intent.py)
# SKETCH-INTENT (2026-12-23): sketch_quality, sketch_from_intent, edit_test... Guide: docs/SKETCH_INTENT.md
import sketch_intent as _sketch_intent  # noqa: E402

_sketch_intent = _importlib.reload(_sketch_intent)
for _n in _sketch_intent.__all__:
    globals()[_n] = getattr(_sketch_intent, _n)
__all__ = __all__ + [n for n in _sketch_intent.__all__ if n not in __all__]
