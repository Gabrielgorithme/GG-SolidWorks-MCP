"""
Fonctions utilitaires préchargées dans sw_run_script (SolidWorks 2017, liaison tardive).

Mêmes noms que sw2025/sw_helpers.py. Disponibles directement dans les scripts
(ex. find_component("vis")) et via `h.`. Le module est rechargé automatiquement
quand ce fichier change.

Liaison tardive : les méthodes sans argument passent par g(obj, "Nom") et les
paramètres de sortie par VARIANT(pythoncom.VT_BYREF | ...).
Toutes les longueurs sont en mètres et les angles en radians (unités de l'API).
"""

import math
import time
from contextlib import contextmanager

import pythoncom
from win32com.client import VARIANT

__all__ = [
    "call", "docs", "components", "find_component", "find_components", "comp_doc",
    "features", "mates", "whats_wrong", "external_refs",
    "world_point", "world_vector", "cylinders", "coaxial",
    "snapshot_positions", "compare_positions", "save_dirty", "timed", "tree",
]

# Valeurs swconst utilisées ici (stables depuis longtemps)
DOC_PART, DOC_ASSEMBLY, DOC_DRAWING = 1, 2, 3
SOLID_BODY = 0
SAVE_SILENT = 1
FLEXIBLE = 1

# Liés par le serveur à chaque script (voir bind()).
swApp = None
enum_name = None


def bind(sw_app, enum_name_fn):
    global swApp, enum_name
    swApp, enum_name = sw_app, enum_name_fn


def g(obj, name):
    """Propriété ou méthode sans argument (liaison tardive)."""
    v = getattr(obj, name)
    # Un objet COM renvoyé par une propriété est lui aussi « callable » : ne pas l'appeler.
    return v() if callable(v) and not hasattr(v, "_oleobj_") else v


def call(obj, name, *args):
    """Force un appel de méthode. En liaison tardive, pywin32 essaie d'abord de lire
    `obj.Nom` comme une propriété sans argument ; si la méthode n'a que des paramètres
    VARIANT/objet (CreatePoint, MultiplyTransform, GetWhatsWrong...), SolidWorks accepte
    et renvoie un résultat au lieu d'une méthode, et l'appel suivant échoue."""
    obj._FlagAsMethod(name)
    return getattr(obj, name)(*args)


def _try(fn, default=None):
    try:
        return fn()
    except Exception:
        return default


def _out(vt):
    return VARIANT(pythoncom.VT_BYREF | vt, 0 if vt in (pythoncom.VT_I4, pythoncom.VT_BOOL) else None)


def _doc(doc=None):
    d = doc if doc is not None else swApp.ActiveDoc
    if d is None:
        raise RuntimeError("Aucun document actif.")
    return d


def _asm(doc=None):
    d = _doc(doc)
    if g(d, "GetType") != DOC_ASSEMBLY:
        raise RuntimeError(f"{g(d, 'GetTitle')} n'est pas un assemblage.")
    return d


def _arr(values):
    return VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, [float(v) for v in values])


# ---------------------------------------------------------------- documents / composants
def docs():
    """Documents ouverts."""
    return list(g(swApp, "GetDocuments") or ())


def components(asm=None, top_only=False):
    """Composants de l'assemblage actif ou donné."""
    return list(_asm(asm).GetComponents(top_only) or ())


def find_components(key, asm=None):
    """Composants dont le nom (Name2) ou le chemin contient `key` (insensible à la casse)."""
    k = key.lower().replace("/", "\\")
    out = []
    for c in components(asm):
        name = (g(c, "Name2") or "").lower()
        path = (g(c, "GetPathName") or "").lower()
        if k == name or k in name or k in path:
            out.append(c)
    return out


def find_component(key, asm=None):
    """Premier composant correspondant (nom exact en priorité), ou None."""
    hits = find_components(key, asm)
    exact = [c for c in hits if (g(c, "Name2") or "").lower() == key.lower()]
    return (exact or hits or [None])[0]


def comp_doc(comp):
    """Document d'un composant ; None s'il est supprimé ou allégé."""
    return g(comp, "GetModelDoc2")


# ---------------------------------------------------------------- arbre de création
def features(doc=None, sub=False):
    """Fonctions de l'arbre, dans l'ordre. sub=True ajoute les sous-fonctions."""
    out = []
    f = g(_doc(doc), "FirstFeature")
    while f is not None:
        out.append(f)
        if sub:
            s = g(f, "GetFirstSubFeature")
            while s is not None:
                out.append(s)
                s = g(s, "GetNextSubFeature")
        f = g(f, "GetNextFeature")
    return out


def _err(feat):
    warn = _out(pythoncom.VT_BOOL)
    code = _try(lambda: call(feat, "GetErrorCode2", warn))
    if code is None:
        code = _try(lambda: g(feat, "GetErrorCode"), 0)
        warn = None
    if not code:
        return None
    return {"code": code, "nom": enum_name("swFeatureError_e", code),
            "avertissement": bool(warn.value) if warn is not None else None}


def mates(asm=None):
    """Contraintes de l'assemblage : [{nom, type, supprimee, erreur, entites, feature, mate}]."""
    d = _asm(asm)
    out = []
    for f in features(d):
        if g(f, "GetTypeName2") != "MateGroup":
            continue
        s = g(f, "GetFirstSubFeature")
        while s is not None:
            m = g(s, "GetSpecificFeature2")
            if m is not None and _try(lambda: g(m, "GetMateEntityCount")) is not None:
                ents = []
                for i in range(g(m, "GetMateEntityCount")):
                    e = call(m, "MateEntity", i)
                    rc = g(e, "ReferenceComponent")
                    ents.append({"composant": g(rc, "Name2") if rc is not None else None,
                                 "type": enum_name("swSelectType_e", g(e, "ReferenceType2"))})
                out.append({"nom": g(s, "Name"), "type": enum_name("swMateType_e", g(m, "Type")),
                            "supprimee": bool(g(s, "IsSuppressed")), "erreur": _err(s),
                            "entites": ents, "feature": s, "mate": m})
            s = g(s, "GetNextSubFeature")
    return out


def whats_wrong(doc=None):
    """Liste « Qu'est-ce qui ne va pas ? » : [{fonction, code, nom, avertissement}]."""
    ext = g(_doc(doc), "Extension")
    if not g(ext, "GetWhatsWrongCount"):
        return []
    f, c, w = (_out(pythoncom.VT_VARIANT) for _ in range(3))
    call(ext, "GetWhatsWrong", f, c, w)
    out = []
    for feat, code, warn in zip(f.value or (), c.value or (), w.value or ()):
        out.append({"fonction": g(feat, "Name") if feat is not None else None, "code": code,
                    "nom": enum_name("swFeatureError_e", code), "avertissement": bool(warn)})
    return out


def external_refs(doc=None):
    """Références externes (contexte d'assemblage, pièces dérivées...) du document."""
    d = _doc(doc)
    if not g(d, "ListExternalFileReferencesCount2"):
        return []
    outs = [_out(pythoncom.VT_VARIANT) for _ in range(7)]
    call(d, "ListExternalFileReferences2", *outs)
    keys = ("modele", "composant", "fonction", "type", "statut", "entite", "fonction_composant")
    return [dict(zip(keys, row)) for row in zip(*(o.value or () for o in outs))]


# ---------------------------------------------------------------- géométrie
def world_point(comp, xyz):
    """Point exprimé dans le repère du composant -> repère de l'assemblage."""
    p = call(g(swApp, "GetMathUtility"), "CreatePoint", _arr(xyz))
    return tuple(g(call(p, "MultiplyTransform", g(comp, "Transform2")), "ArrayData"))


def world_vector(comp, v):
    """Vecteur (direction) du repère du composant -> repère de l'assemblage."""
    vec = call(g(swApp, "GetMathUtility"), "CreateVector", _arr(v))
    return tuple(g(call(vec, "MultiplyTransform", g(comp, "Transform2")), "ArrayData"))


def cylinders(comp):
    """Faces cylindriques d'un composant, axes dans le repère de l'assemblage :
    [{face, origine, axe, rayon}]. Les corps d'un composant sont dans le repère
    de sa pièce : la transformation du composant est appliquée ici."""
    out = []
    for b in comp.GetBodies2(SOLID_BODY) or ():
        for face in g(b, "GetFaces") or ():
            s = g(face, "GetSurface")
            if not g(s, "IsCylinder"):
                continue
            p = g(s, "CylinderParams")  # (ox, oy, oz, ax, ay, az, r)
            out.append({"face": face, "origine": world_point(comp, p[0:3]),
                        "axe": world_vector(comp, p[3:6]), "rayon": p[6]})
    return out


def _unit(v):
    n = math.sqrt(sum(x * x for x in v))
    return tuple(x / n for x in v)


def coaxial(comp_a, comp_b, tol=1e-5, ang_tol=1e-4):
    """Paires de faces cylindriques coaxiales entre deux composants : [(cyl_a, cyl_b, ecart_m)]."""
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
    out = {}
    for c in components(asm):
        t = g(c, "Transform2")
        if t is not None:
            out[g(c, "Name2")] = tuple(g(t, "ArrayData"))[:12]
    return out


def compare_positions(before, after, tol=1e-7):
    """Composants qui ont bougé entre deux snapshot_positions : [{composant, deplacement_m, rotation}]."""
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
    """Enregistre les documents modifiés et déjà nommés (pièces, puis assemblages, puis
    mises en plan). À n'utiliser qu'avec l'accord de l'utilisateur. dry_run=True liste seulement."""
    order = {DOC_PART: 0, DOC_ASSEMBLY: 1, DOC_DRAWING: 2}
    todo = [d for d in docs() if g(d, "GetSaveFlag") and g(d, "GetPathName")]
    todo.sort(key=lambda d: order.get(g(d, "GetType"), 3))
    out = []
    for d in todo:
        if dry_run:
            out.append({"document": g(d, "GetPathName"), "ok": None})
            continue
        err, warn = _out(pythoncom.VT_I4), _out(pythoncom.VT_I4)
        ok = call(d, "Save3", SAVE_SILENT, err, warn)
        out.append({"document": g(d, "GetPathName"), "ok": bool(ok),
                    "erreurs": err.value, "avertissements": warn.value})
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
    """Audit du document en un seul dict (sérialisable en JSON). Un champ absent de
    l'API installée vaut None au lieu de faire échouer l'audit."""
    d = _doc(doc)
    kind = g(d, "GetType")
    res = {
        "document": {
            "titre": g(d, "GetTitle"), "chemin": g(d, "GetPathName") or None,
            "type": {1: "pièce", 2: "assemblage", 3: "mise en plan"}.get(kind, kind),
            "configuration": _try(lambda: g(g(g(d, "ConfigurationManager"), "ActiveConfiguration"), "Name"))
            if kind != DOC_DRAWING else None,
            "modifie": bool(g(d, "GetSaveFlag")),
        },
        "erreurs": _try(lambda: whats_wrong(d), "indisponible"),
    }
    if with_refs:
        try:
            res["references_externes"] = external_refs(d)
        except Exception as e:  # noqa: BLE001
            res["references_externes"] = f"indisponible : {e}"
    if kind == DOC_ASSEMBLY:
        comps = components(d)
        res["nb_composants"] = len(comps)
        lst = []
        for c in comps[:max_components]:
            supp = _try(lambda: g(c, "GetSuppression2"))
            status = _try(lambda: g(c, "GetConstrainedStatus"))
            lst.append({
                "nom": g(c, "Name2"),
                "chemin": g(c, "GetPathName"),
                "configuration": _try(lambda: g(c, "ReferencedConfiguration")),
                "etat": _SUPPR.get(supp, supp),
                "fixe": _try(lambda: bool(g(c, "IsFixed"))),
                "flexible": _try(lambda: g(c, "Solving") == FLEXIBLE),
                "contrainte": _CONSTRAINED.get(status, status),
            })
        res["composants"] = lst
        if len(comps) > max_components:
            res["composants_tronques"] = len(comps) - max_components
        if with_mates:
            res["contraintes"] = [{k: v for k, v in m.items() if k not in ("feature", "mate")} for m in mates(d)]
    elif kind == DOC_PART:
        res["fonctions"] = [
            {"nom": g(f, "Name"), "type": g(f, "GetTypeName2"), "supprimee": bool(g(f, "IsSuppressed")),
             "erreur": _err(f)}
            for f in features(d)
        ]
    elif kind == DOC_DRAWING:
        sheets = [{"feuille": n} for n in (g(d, "GetSheetNames") or ())]
        for i, sheet_views in enumerate(g(d, "GetViews") or ()):
            if i >= len(sheets):
                break
            sheets[i]["vues"] = [
                {"vue": g(v, "GetName2"), "modele": g(v, "GetReferencedModelName"),
                 "configuration": _try(lambda: g(v, "ReferencedConfiguration"))}
                for v in list(sheet_views)[1:]  # le 1er élément est la feuille elle-même
            ]
        res["feuilles"] = sheets
    return res
