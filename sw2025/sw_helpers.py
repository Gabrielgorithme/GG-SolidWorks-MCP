"""
Fonctions utilitaires préchargées dans sw_run_script (SolidWorks 2025+, liaison anticipée).

Disponibles directement dans les scripts (ex. find_component("vis")) et via `h.`.
Le module est rechargé automatiquement quand ce fichier change : pas besoin de
redémarrer Claude Desktop pour ajouter une fonction ici.

Toutes les longueurs sont en mètres et les angles en radians (unités de l'API).
"""

import math
import time
from contextlib import contextmanager

import pythoncom
from win32com.client import VARIANT

__all__ = [
    "docs", "components", "find_component", "find_components", "comp_doc",
    "features", "mates", "whats_wrong", "external_refs",
    "world_point", "world_vector", "cylinders", "coaxial",
    "snapshot_positions", "compare_positions", "save_dirty", "timed", "tree",
]

# Liés par le serveur à chaque script (voir bind()).
swApp = None
cast = None
C = None
enum_name = None


def bind(sw_app, cast_fn, constants, enum_name_fn):
    global swApp, cast, C, enum_name
    swApp, cast, C, enum_name = sw_app, cast_fn, constants, enum_name_fn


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


def mates(asm=None):
    """Contraintes de l'assemblage : liste de dicts
    {nom, type, supprimee, erreur, entites: [{composant, type}], feature, mate}."""
    _, d = _asm(asm)
    out = []
    for f in features(d):
        if f.GetTypeName2() != "MateGroup":
            continue
        s = cast(f.GetFirstSubFeature(), "IFeature")
        while s is not None:
            m = cast(s.GetSpecificFeature2(), "IMate2")
            if m is not None:
                ents = []
                for i in range(m.GetMateEntityCount()):
                    e = m.MateEntity(i)
                    rc = e.ReferenceComponent
                    ents.append({
                        "composant": rc.Name2 if rc is not None else None,
                        "type": enum_name("swSelectType_e", e.ReferenceType2),
                    })
                out.append({
                    "nom": s.Name,
                    "type": enum_name("swMateType_e", m.Type),
                    "supprimee": bool(s.IsSuppressed()),
                    "erreur": _err(s),
                    "entites": ents,
                    "feature": s,
                    "mate": m,
                })
            s = cast(s.GetNextSubFeature(), "IFeature")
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
def save_dirty(dry_run=False):
    """Enregistre tous les documents ouverts modifiés et déjà nommés (pièces d'abord,
    puis assemblages, puis mises en plan). À n'utiliser qu'avec l'accord de l'utilisateur.
    dry_run=True liste seulement. Renvoie [{document, ok, erreurs, avertissements}]."""
    order = {C.swDocPART: 0, C.swDocASSEMBLY: 1, C.swDocDRAWING: 2}
    todo = [d for d in docs() if d.GetSaveFlag() and d.GetPathName()]
    todo.sort(key=lambda d: order.get(d.GetType(), 3))
    out = []
    for d in todo:
        if dry_run:
            out.append({"document": d.GetPathName(), "ok": None})
            continue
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
            res["contraintes"] = [{k: v for k, v in m.items() if k not in ("feature", "mate")} for m in mates(d)]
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
