# -*- coding: utf-8 -*-
"""
eclate_auto.py - chemin rapide « vue éclatée + nomenclature ERP » (SolidWorks 2017, API 25.5)
Reconstruction du 01/12/2026 d'après la description du skill solidworks-eclate-nomenclature-erp
(l'original v1.2 a été supprimé). Chargé automatiquement par le serveur MCP (comme eclate_lib) :
dans sw_run_script, appeler directement  eclate(csv=r"<dossier ou fichier csv>").

Étapes : read, explode, view, drawing, bom, place, balloons, top, note, save.
Rapport : lignes « A REVOIR » (va dans la note du plan) et « ATTENTION » (pour Gabriel).
Contexte gardé dans state["ec"] : reprise avec eclate(start="<étape>"), ec_redo(...), ec_cell(...).
"""
import os, io, csv as _csv, time, math, traceback, re as _re
import pythoncom
from win32com.client import VARIANT

swApp = globals().get("swApp")
state = globals().get("state") if isinstance(globals().get("state"), dict) else {}
import sys as _sys
_LIB = _sys.modules.get("eclate_lib")
if _LIB is None:  # chargement hors serveur : la bibliothèque est à côté de ce fichier
    import types as _types
    _p = os.path.join(os.path.dirname(os.path.abspath(globals().get("__file__", "."))), "eclate_lib.py")
    _LIB = _types.ModuleType("eclate_lib"); _LIB.swApp = swApp
    exec(compile(open(_p, encoding="utf-8").read(), _p, "exec"), _LIB.__dict__)
g, setp, save, getprop, activate = _LIB.g, _LIB.setp, _LIB.save, _LIB.getprop, _LIB.activate
NUL = _LIB.NUL
VERSION = "2.4 (07/12/2026 : vis radiales par trou coaxial, poussoirs par propriétés, contrôle d'alignement, sous-assemblages promus éclatés)"
STAGES = ["read", "match", "explode", "view", "drawing", "bom", "place", "balloons", "top", "note", "save"]
CFG = _LIB.CFG                      # eclate_config.py (local, hors git) : voir eclate_config.example.py
AUTHOR = CFG.AUTHOR
OPTICS = CFG.OPTICS                 # code -> désignation (variantes d'optique interchangeables)
OPTIC_FAMILIES = CFG.OPTIC_FAMILIES
NAMED_VIEW = "ECLATE PLAN"
P_IMG = (0.1571, 0.9705, 0.1829)    # images écran des deux axes transverses
Q_IMG = (-0.6478, 0.2410, -0.7227)
F_IMG = (-0.7454, -0.0049, 0.6666)  # image de la direction de sortie de lumière : snoot à gauche


# ============================================================ outils
def _ec():
    return state.setdefault("ec", {})

_CUR = {"stage": "read"}

def _log(kind, msg):
    _ec().setdefault("report", []).append((kind, msg, _CUR["stage"]))

def _rep(name):
    """Jeton remplacé par le n° d'article courant (la table est renumérotée par AutoBalloon)."""
    return "{rep:" + name + "}"

def _resolve(msg):
    import re
    if "{rep:" not in msg: return msg
    nums = {}
    try:
        dr = _drw(); bt = _table(dr)
        for r, num, base, names in _LIB.bom_rows(bt, _ec()["cfg"]):
            for n in names: nums[n] = num
    except Exception: pass
    return re.sub(r"\{rep:([^}]*)\}", lambda m: nums.get(m.group(1), "?"), msg)

def _v3(a): return [a[0], a[1], a[2]]
def _dot(a, b): return a[0]*b[0] + a[1]*b[1] + a[2]*b[2]
def _sub(a, b): return [a[0]-b[0], a[1]-b[1], a[2]-b[2]]
def _add(a, b, k=1.0): return [a[0]+k*b[0], a[1]+k*b[1], a[2]+k*b[2]]
def _norm(a):
    n = math.sqrt(_dot(a, a)) or 1.0
    return [a[0]/n, a[1]/n, a[2]/n]
def _cross(a, b): return [a[1]*b[2]-a[2]*b[1], a[2]*b[0]-a[0]*b[2], a[0]*b[1]-a[1]*b[0]]

def _box(c):
    try: return c.GetBox(False, False)
    except Exception: return None

def _proj(box, d):
    """(min, max) d'une boîte alignée projetée sur une direction unitaire."""
    vals = [_dot([x, y, z], d) for x in (box[0], box[3]) for y in (box[1], box[4]) for z in (box[2], box[5])]
    return min(vals), max(vals)

def _center(box): return [(box[0]+box[3])/2, (box[1]+box[4])/2, (box[2]+box[5])/2]

def _xform(c):
    try: return list(g(g(c, "Transform2"), "ArrayData"))
    except Exception: return [1, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0, 0, 1]

def _to_world(p, T):
    s = T[12] if len(T) > 12 else 1.0
    return [(p[0]*T[0]+p[1]*T[3]+p[2]*T[6])*s+T[9], (p[0]*T[1]+p[1]*T[4]+p[2]*T[7])*s+T[10], (p[0]*T[2]+p[1]*T[5]+p[2]*T[8])*s+T[11]]

def _dir_to_local(d, T):
    return [d[0]*T[0]+d[1]*T[1]+d[2]*T[2], d[0]*T[3]+d[1]*T[4]+d[2]*T[5], d[0]*T[6]+d[1]*T[7]+d[2]*T[8]]

def _props(c):
    md = g(c, "GetModelDoc2"); out = {}
    if not md: return out
    rc = g(c, "ReferencedConfiguration")
    for cfg in ("", rc):
        try:
            cpm = md.Extension.CustomPropertyManager(cfg)
            for n in (g(cpm, "GetNames") or []):
                v = (getprop(cpm, n) or "").strip()
                if v and (cfg or n not in out): out[n] = v
        except Exception: pass
    out["_path"] = g(md, "GetPathName"); out["_title"] = g(md, "GetTitle")
    return out

def _is_screw(name, props, box):
    n = (name + " " + props.get("_title", "")).upper()
    small = box is not None and max(box[3]-box[0], box[4]-box[1], box[5]-box[2]) < 0.030
    # propriétés fournisseur / ERP : un poussoir à ressort (K0333, CODE ERP POUSS_..., NT « Spring plungers »)
    # n'a pas « POUSS » dans son nom de fichier ; sans cela il est éclaté comme une pièce, en couche axiale
    pt = " ".join(props.get(k, "") for k in ("CODE ERP", "DESIGNATION ERP", "DESIGNATION", "NT")).upper()
    by_props = bool(_re.search(r"\b(VIS|POUSS\w*|PLUNGERS?|BILLE|SCREWS?)\b", pt))
    return small and (n.startswith("VIS") or " VIS " in n or "SCREW" in n or any(k in n for k in CFG.SCREW_LIKE) or n.startswith("BN ")
                     or "POUSS" in n or "BILLE" in n or "PLUNGER" in n or by_props)   # poussoirs à bille : comme des vis

def _comp_by_name(asm, name):
    """Composant de 1er niveau par son Name2 ; un composant imbriqué est trouvé par son Name2 complet
    (« Sous-assemblage-1/Pièce-1 »), tel que SolidWorks le donne."""
    rc = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "GetRootComponent3", True)
    def look(parent):
        for c in (parent.GetChildren or []):
            n2 = g(c, "Name2")
            if n2 == name: return c
            if name.startswith(n2 + "/"):
                r = look(c)
                if r is not None: return r
        return None
    return look(rc)

def _asm():
    e = _ec()
    d = swApp.GetOpenDocumentByName(e["asm_path"]) if e.get("asm_path") else None
    if d is None: raise RuntimeError("assemblage introuvable (ouvrir l'assemblage puis relancer eclate())")
    return d

def _drw():
    e = _ec()
    d = swApp.GetOpenDocumentByName(e["drw_path"]) if e.get("drw_path") else None
    if d is None and e.get("drw_title"):
        for x in (g(swApp, "GetDocuments") or []):
            if g(x, "GetTitle") == e["drw_title"]: d = x
    if d is None: raise RuntimeError("plan introuvable : relancer eclate(start='drawing')")
    return d

def _view(dr):
    v = g(g(dr, "GetFirstView"), "GetNextView")
    while v:
        if g(v, "GetName2") == _ec().get("view_name"): return v
        v = g(v, "GetNextView")
    return g(g(dr, "GetFirstView"), "GetNextView")

def _table(dr):
    for ta in (g(g(dr, "GetFirstView"), "GetTableAnnotations") or []):
        return ta
    return None

def _unfreeze(doc):
    try:
        av = g(doc, "ActiveView"); setp(av, "EnableGraphicsUpdate", True)
    except Exception: pass


# ============================================================ read
def _read_csv(path):
    rows = list(_csv.reader(io.open(path, encoding="cp1252"), delimiter=";"))
    des = next((r[2] for r in rows if r and r[0] == "BOMDES"), "").strip()
    start = next(i for i, r in enumerate(rows) if r and r[0] == "Séq") + 1
    items = []
    for r in rows[start:]:
        if len(r) < 5 or not r[1].strip(): continue
        c = r[1].strip()
        if c.startswith(tuple(CFG.ERP_SKIP_PREFIXES)): continue
        try: q = float(r[4].replace(",", "."))
        except Exception: q = 1.0
        items.append({"code": c, "des": r[2].strip(), "qty": q})
    merged = {}
    for it in items:
        if it["code"] in merged:
            merged[it["code"]]["qty"] += it["qty"]; merged[it["code"]]["dup"] = True
        else: merged[it["code"]] = dict(it)
    return des, merged

def _find_csv(csv, ref):
    if csv and os.path.isfile(csv): return csv
    folder = csv or CFG.ECLATES
    if ref and os.path.isfile(os.path.join(folder, ref + ".csv")): return os.path.join(folder, ref + ".csv")
    cands = [f for f in os.listdir(folder) if f.lower().endswith(".csv")]
    if len(cands) == 1: return os.path.join(folder, cands[0])
    raise RuntimeError(f"export X3 introuvable : REFERENCE de l'assemblage = {ref!r}, {len(cands)} csv dans {folder}")

def st_read(o):
    e = _ec()
    asm = swApp.ActiveDoc
    if asm is None or g(asm, "GetType") != 2:
        if e.get("asm_path"): asm = _asm()
        else: raise RuntimeError("le document actif n'est pas un assemblage")
    e["asm_path"] = g(asm, "GetPathName")
    cfgn = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "Name"); e["cfg"] = cfgn
    fp = {n: getprop(asm.Extension.CustomPropertyManager(""), n) for n in (g(asm.Extension.CustomPropertyManager(""), "GetNames") or [])}
    cp = {n: getprop(asm.Extension.CustomPropertyManager(cfgn), n) for n in (g(asm.Extension.CustomPropertyManager(cfgn), "GetNames") or [])}
    e["designation"] = (cp.get("DESIGNATION") or fp.get("DESIGNATION") or "").strip()
    e["reference"] = (cp.get("REFERENCE") or fp.get("REFERENCE") or "").strip()
    path = _find_csv(o.get("csv"), e["reference"]); e["csv"] = path
    e["x3_des"], e["x3"] = _read_csv(path)
    code = os.path.splitext(os.path.basename(path))[0]
    if not e["reference"] or e["reference"].startswith(tuple(CFG.ARTICLE_PREFIXES)):
        _log("ATTENTION", f"REFERENCE de l'assemblage = {e['reference'] or 'vide'} : n° de plan pris sur le nom du csv ({code})")
        e["reference"] = code
    if not e["designation"]:
        _log("A REVOIR", "Propriété DESIGNATION absente de l'assemblage : titre du cartouche vide")
    for c, it in e["x3"].items():
        if it.get("dup"): _log("A REVOIR", f"{c} listé plusieurs fois dans X3 (QTE totale {it['qty']:g}) -> décision D7")
    # composants de premier niveau
    try: asm.ShowExploded2(False, "")
    except Exception: pass
    for nm in (asm.GetExplodedViewNames2(cfgn) or []):
        try: asm.ShowExploded2(False, nm)
        except Exception: pass
    rc = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "GetRootComponent3", True)
    comps = []
    for c in (rc.GetChildren or []):
        if g(c, "IsSuppressed"): continue
        name = g(c, "Name2"); b = _box(c); p = _props(c)
        kids = [x for x in (c.GetChildren or []) if not g(x, "IsSuppressed")]
        comps.append({"name": name, "box": list(b) if b else None, "props": p, "excluded": bool(c.ExcludeFromBOM),
                      "visible": g(c, "Visible") != 0, "sub": bool(kids),
                      "code": p.get("CODE ERP") or p.get("REFERENCE") or ""})
    names = [x["name"] for x in comps]
    # parasites : vides, doublons de module LED V0 (le récepteur plafond est gardé)
    hide = []; keep = []
    for x in comps:
        up = x["name"].upper()
        if x["box"] is None:
            hide.append(x["name"]); _log("ATTENTION", f"{x['name']} : composant vide, exclu de la nomenclature")
        elif any(k in up for k in CFG.RECEIVER_NAMES):          # récepteur plafond : gardé (vue + nomenclature), écart X3 signalé par l'étape bom
            if x["excluded"]: keep.append(x["name"])
        elif "-V0-" in up and any("-V01-" in n.upper() for n in names):
            hide.append(x["name"]); _log("ATTENTION", f"{x['name']} : module LED V0 en double (V01 présent), masqué et exclu")
        elif not x["visible"] and not x["excluded"]:
            _log("ATTENTION", f"{x['name']} : masqué dans l'assemblage mais compté dans la nomenclature")
    e["hide"] = hide
    for c in (rc.GetChildren or []):
        if g(c, "Name2") in hide and not c.ExcludeFromBOM: setp(c, "ExcludeFromBOM", True)
        if g(c, "Name2") in keep:
            setp(c, "ExcludeFromBOM", False); setp(c, "Visible", 1)
            _log("ATTENTION", f"{g(c, 'Name2')} : récepteur plafond réintégré à la nomenclature (était exclu)")
    for x in comps:
        if x["name"] in keep: x["excluded"] = False
    e["comps"] = [x for x in comps if x["name"] not in hide and x["box"] is not None]
    # axe et sens
    boxes = [x["box"] for x in e["comps"]]
    lo = [min(b[i] for b in boxes) for i in range(3)]; hi = [max(b[i+3] for b in boxes) for i in range(3)]
    ext = [hi[i]-lo[i] for i in range(3)]
    sn0 = [x for x in e["comps"] if any(k in x["name"].upper() for k in ("SNOOT", "FACE AVANT"))]
    snax = None
    if sn0:
        try:
            cy = _cylinders(_comp_by_name(asm, sn0[0]["name"]))
            if cy:
                a_ = max(cy, key=lambda x: x["rayon"])["axe"]
                i_ = max(range(3), key=lambda i: abs(a_[i]))
                if abs(a_[i_]) > 0.99: snax = i_
        except Exception: pass
    if o.get("axis"):
        ax = "XYZ".index(o["axis"].upper())
    elif snax is not None:
        ax = snax
    else:
        srt = sorted(range(3), key=lambda i: -ext[i]); ax = srt[0]
        if ext[srt[1]] > 0.85*ext[srt[0]]:
            raise RuntimeError(f"axe ambigu (étendues X/Y/Z = {[round(v*1000) for v in ext]} mm) : préciser axis='X|Y|Z' "
                               "ou suivre la méthode manuelle (éclaté à deux axes)")
    e["axis"] = "XYZ"[ax]
    mid = [(lo[i]+hi[i])/2 for i in range(3)]
    sn = [x for x in e["comps"] if any(k in (x["name"]+" "+x["props"].get("DESIGNATION ERP", "")+" "+x["props"].get("DESIGNATION", "")).upper()
                                       for k in ("SNOOT", "FACE AVANT"))]
    if o.get("front"):
        sign = 1 if o["front"] == "+" else -1
    elif sn:
        sign = 1 if _center(sn[0]["box"])[ax] >= mid[ax] else -1
    else:
        sign = 1; _log("ATTENTION", "snoot non trouvé : sortie de lumière supposée vers +" + e["axis"] + " (front='-' pour inverser)")
    f = [0.0, 0.0, 0.0]; f[ax] = float(sign); e["f"] = f; e["front"] = "+" if sign > 0 else "-"
    # pièce fixe
    nonscrew = [x for x in e["comps"] if not _is_screw(x["name"], x["props"], x["box"])]
    if o.get("base"):
        cand = [x for x in e["comps"] if o["base"].upper() in x["name"].upper()]
        if not cand: raise RuntimeError(f"base={o['base']!r} : aucun composant ne correspond")
        base = cand[0]
    else:
        def vol(b): return (b[3]-b[0])*(b[4]-b[1])*(b[5]-b[2])
        back = min(_proj(x["box"], f)[0] for x in nonscrew)
        cand = [x for x in nonscrew if _proj(x["box"], f)[0] <= back + 0.003]
        base = max(cand, key=lambda x: vol(x["box"]))
    e["base"] = base["name"]
    _log("INFO", f"axe {e['front']}{e['axis']}, pièce fixe : {base['name']}, {len(e['comps'])} composants, X3 : {len(e['x3'])} articles")



# ============================================================ match (rapprochement CAO -> X3 + questions)
import unicodedata as _ud, re as _re
_STOP = {"DE", "DU", "LA", "LE", "LES", "ET", "POUR", "PLAN", "ASSEMBLAGE", "SPOT", "IP42", "IP44", "IP20", "NR",
         "A2", "A4", "INOX", "GAMME", "MM", "SUR", "MESURE", "PIECE", "SLDPRT", "SLDASM", "TRIM", "TRIMLESS", "FIXE"} | set(CFG.RANGE_NAMES)
_CONCEPTS = [  # (concept, mots déclencheurs)
    ("SNOOT", {"SNOOT", "FACE"}), ("DISSIPATEUR", {"DISSIPATEUR", "HEATSINK", "RADIATEUR"}),
    ("OPTIQUE", {"OPTIQUE", "OPT", "LENS", "LENTILLE", "DARK", "LLC", "REFLECTEUR"}),
    ("SOCKET", {"SOCKET"}), ("HOLDER", {"HOLDER", "SUPPORT"}),
    ("POUSSOIR", {"POUSSOIR", "POUSS", "BILLE", "PLUNGER", "KUGELDRUCKSTUCK"}),
    ("VIS_ST", {"ST", "TETE", "HC", "STHC"}), ("VIS", {"VIS", "SCREW", "BN"}),
    ("GRILLE", {"GRILLE", "NID", "ABEILLE", "HONEYCOMB"}), ("BAGUE", {"BAGUE", "ENTRETOISE", "COMPENSATION"}),
    ("LED", {"PCB", "MODULE", "LED", "XLAMP", "COB"}), ("RECEPTEUR", {"BOX", "STAFF", "RECEPTEUR"}),
    ("CORPS", {"CORPS"}), ("PLAQUE", {"PLAQUE", "PLAQ"}), ("ROTULE", {"ROTULE", "ROT"}), ("PATERE", {"PATERE"}),
    ("ECROU", {"ECROU", "ECR"}), ("TUBE", {"TUBE", "RACCORD", "NIPPLE", "TIGE", "TFIL"}),
]

for _c, _ws in _CONCEPTS:            # références fournisseurs propres à la gamme : eclate_config.CONCEPT_EXTRA
    _ws.update(CFG.CONCEPT_EXTRA.get(_c, ()))

def _words(t):
    t = _ud.normalize("NFKD", t or "").encode("ascii", "ignore").decode().upper()
    t = _re.sub(r"(\d)[,.](\d)", r"\1P\2", t)
    return [w for w in _re.split(r"[^A-Z0-9]+", t) if w and w not in _STOP and not _re.fullmatch(r"\d{1,2}", w) or (w and _re.fullmatch(r"\d{2,3}", w))]

def _feat(texts):
    ws = set(); nums = set(); concepts = set()
    for t in texts:
        for w in _words(t):
            ws.add(w)
            for m in _re.findall(r"(?:M)?(\d+(?:P\d+)?)", w): nums.add(m)
    for c, keys in _CONCEPTS:
        if ws & keys: concepts.add(c)
    if "COB" in ws and "HOLDER" in ws: concepts.add("SOCKET")       # « COB holder » = socket COB
    if "VIS" in concepts and ({"ST", "HC", "STHC"} & ws or "TETE" in ws): concepts.add("VIS_ST")
    if "VIS_ST" in concepts and not ({"VIS", "SCREW"} & ws or "STHC" in ws): concepts.discard("VIS_ST")
    return {"w": ws, "n": nums, "c": concepts}

def _score(a, b):
    sc = 0.0; why = []
    cc = a["c"] & b["c"] - {"VIS"} if ("VIS_ST" in a["c"] or "VIS_ST" in b["c"]) else a["c"] & b["c"]
    if cc: sc += 3 * len(cc); why.append("famille " + "/".join(sorted(cc)))
    if ("VIS_ST" in a["c"]) != ("VIS_ST" in b["c"]) and ("VIS" in a["c"] or "VIS" in b["c"]): sc -= 2
    nn = a["n"] & b["n"]
    if nn: sc += min(2, len(nn)); why.append("cotes " + ",".join(sorted(nn)))
    ww = (a["w"] & b["w"]) - set().union(*[k for _, k in _CONCEPTS])
    if ww: sc += 0.5 * len(ww); why.append("mots " + ",".join(sorted(ww)[:3]))
    return sc, ", ".join(why)

def st_match(o):
    """Rapproche les composants sans code X3 des articles X3 non utilisés. Questions dans state['ec']['questions']."""
    e = _ec(); x3 = e["x3"]; asm = _asm(); answers = o.get("answers") or {}
    used = set(); rows = []
    for x in e["comps"]:
        p = x["props"]; cands = [c for c in (p.get("CODE ERP", ""), p.get("REFERENCE", "")) if c]
        code = next((c for c in cands if c in x3), None)
        if code: used.add(code)
        rows.append({"name": x["name"], "code": code, "cands": cands, "x": x})
    free = {c: it for c, it in x3.items() if c not in used}
    xf = {c: _feat([it["des"], c]) for c, it in free.items()}
    qs = []; auto = {}
    rc = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "GetRootComponent3", True)
    seen = {}
    for rw in rows:
        if rw["code"] or rw["name"] in answers: continue
        x = rw["x"]; p = x["props"]
        fk = p.get("_path") or rw["name"]
        if fk in seen:                                  # même fichier : une seule question pour toutes ses occurrences
            seen[fk].setdefault("also", []).append(rw["name"]); continue
        if any(k in rw["name"].upper() for k in CFG.RECEIVER_NAMES): continue     # règle D3c : pas de question
        texts = [rw["name"], p.get("_title", ""), p.get("DESIGNATION", ""), p.get("Description", ""),
                 p.get("NOM DE LA PIECE", ""), p.get("DESIGNATION ERP", "")]
        fa = _feat(texts)
        sc = sorted(((_score(fa, xf[c]) + (c,)) for c in free), key=lambda t: -t[0])
        best = [t for t in sc if t[0] >= 3][:3]
        # sous-assemblage : ses enfants correspondent-ils à plusieurs articles X3 ?
        kids = []
        if x["sub"]:
            comp = _comp_by_name(asm, rw["name"])
            for k in (comp.GetChildren or []):
                if g(k, "IsSuppressed"): continue
                kp = _props(k); kf = _feat([g(k, "Name2"), kp.get("_title", ""), kp.get("DESIGNATION", ""), kp.get("Description", "")])
                ks = sorted(((_score(kf, xf[c]) + (c,)) for c in free), key=lambda t: -t[0])
                if ks and ks[0][0] >= 3: kids.append((g(k, "Name2"), ks[0][2], ks[0][1]))
        if len({k[1] for k in kids}) >= 2:
            qs.append({"id": f"q{len(qs)+1}", "kind": "promote", "comp": rw["name"],
                       "text": f"{rw['name']} (sous-assemblage) contient " + " ; ".join(f"{k[0]} ≈ {k[1]} {free[k[1]]['des']}" for k in kids)
                               + ". Afficher ses pièces dans la nomenclature (Promouvoir) pour les coder une par une ?",
                       "options": [("promote", "Oui, promouvoir les pièces (modifie l'option du sous-assemblage)")]
                                  + ([(best[0][2], f"Non, une seule ligne = {best[0][2]} {free[best[0][2]]['des']}")] if best else [])
                                  + [(None, "Non, laisser sans code (note sur le plan)")],
                       "kids": {k[0]: k[1] for k in kids}})
            seen[fk] = qs[-1]
            continue
        if not best:
            continue
        top = best[0]; second = best[1][0] if len(best) > 1 else 0
        size_note = ""
        if "VIS" in fa["c"] or "VIS_ST" in fa["c"] or "POUSSOIR" in fa["c"]:
            if not (fa["n"] & xf[top[2]]["n"]): size_note = " (cotes différentes : X3 fait foi ?)"
        sure = top[0] >= 5 and top[0] - second >= 2 and not size_note and not rw["cands"]
        q = {"id": f"q{len(qs)+1}", "kind": "match", "comp": rw["name"], "file_code": ", ".join(rw["cands"]),
             "text": f"{rw['name']} ({p.get('_title','')}) = {top[2]} {free[top[2]]['des']} ?{size_note} [{top[1]}]"
                     + (f" ; le fichier porte {', '.join(rw['cands'])}" if rw["cands"] else ""),
             "options": [(c, f"{c} {free[c]['des']}") for _, _, c in best] + [(None, "Aucun article X3 (note sur le plan)")],
             "sure": sure}
        seen[fk] = q
        if sure and o.get("auto_sure", True): auto[rw["name"]] = top[2]
        else: qs.append(q)
    e["questions"] = qs; e["questions_all"] = e.get("questions_all", []) + qs
    for q in seen.values():
        if q.get("also") and q["comp"] in auto:
            for nm in q["also"]: auto[nm] = auto[q["comp"]]
    e.setdefault("answers", {}).update(answers); e["answers"].update({k: v for k, v in auto.items() if k not in e["answers"]})
    for k, v in auto.items(): _log("INFO", f"rapprochement sûr : {k} = {v}")
    if qs:
        print("QUESTIONS (à poser à Gabriel avant de construire, AskUserQuestion, 4 au plus par appel) :")
        for q in qs:
            n = 1 + len(q.get("also", []))
            print(f"- {q['id']} : {q['text']}" + (f"  (x{n} : {', '.join([q['comp']] + q.get('also', []))})" if n > 1 else ""))
            for v, lab in q["options"]: print(f"     option {v!r} : {lab}")
        print("Puis : eclate(start='explode', answers={'<id question ou nom composant>': '<code X3>' | None | 'promote', ...})")
        raise _Stop()
    _apply_answers(e)

class _Stop(Exception):
    pass

def _write_code(comp, code, des, who):
    """Écrit CODE ERP / DESIGNATION ERP dans le fichier de la pièce s'il n'en a pas ; sinon conflit (D4)."""
    md = g(comp, "GetModelDoc2")
    if md is None: _log("ATTENTION", f"{who} : fichier non chargé, code {code} non écrit"); return False
    cpm = md.Extension.CustomPropertyManager("")
    cur = (getprop(cpm, "CODE ERP") or "").strip()
    if cur and cur != code:
        _log("A REVOIR", f"{_rep(who)} : le fichier {g(md,'GetTitle')} porte {cur}, X3 de ce produit : {code} -> décision D4")
        return False
    if cur == code: return True
    cpm.Add3("CODE ERP", 30, code, 2); cpm.Add3("DESIGNATION ERP", 30, des, 2)
    er = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0); wa = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    ok = md.Save3(1, er, wa)
    _log("ATTENTION", f"{who} : CODE ERP {code} écrit dans {g(md,'GetTitle')}" + ("" if ok else " (NON enregistré)"))
    return True

def _expand_answers(e):
    """Réponses données par id de question (q1...) ou par nom : étendues à toutes les occurrences du même fichier."""
    qs = e.get("questions_all", []); byid = {q["id"]: q for q in qs}; byname = {q["comp"]: q for q in qs}
    out = {}
    for k, v in (e.get("answers") or {}).items():
        q = byid.get(k) or byname.get(k)
        if q:
            for nm in [q["comp"]] + q.get("also", []): out[nm] = v
        else:
            out[k] = v
    e["answers"] = out

def _apply_answers(e):
    _expand_answers(e)
    asm = _asm(); x3 = e["x3"]; done = e.setdefault("applied", [])
    qmap = {q["comp"]: q for q in e.get("questions_all", [])}
    for name, val in (e.get("answers") or {}).items():
        if name in done: continue
        comp = _comp_by_name(asm, name)
        if comp is None: _log("ATTENTION", f"réponse ignorée : composant {name} introuvable"); continue
        if val is None:
            _log("A REVOIR", f"{_rep(name)} ({name}) : aucun article X3 correspondant")
        elif val == "promote":
            q = qmap.get(name, {}); md = g(comp, "GetModelDoc2")
            try:
                cf = md.GetConfigurationByName(g(comp, "ReferencedConfiguration")); setp(cf, "ChildComponentDisplayInBOM", 3)
                save(md); _log("ATTENTION", f"{name} : pièces promues dans la nomenclature (option du sous-assemblage {g(md,'GetTitle')} modifiée)")
            except Exception as ex:
                _log("ATTENTION", f"{name} : promotion impossible ({ex})")
            for kid in (comp.GetChildren or []):
                kc = q.get("kids", {}).get(g(kid, "Name2"))
                if kc and kc in x3: _write_code(kid, kc, x3[kc]["des"], g(kid, "Name2"))
        elif val in x3:
            _write_code(comp, val, x3[val]["des"], name)
        else:
            _log("ATTENTION", f"réponse {name} = {val!r} : code absent de X3, ignoré")
        done.append(name)
    e.setdefault("map", {}).update({k: v for k, v in (e.get("answers") or {}).items() if v and v != "promote"})


# ============================================================ explode
def _plane_normal_to(asm, f):
    ft = g(asm, "FirstFeature")
    while ft:
        if g(ft, "GetTypeName2") == "RefPlane":
            try:
                a = list(g(g(ft, "GetSpecificFeature2"), "Transform").ArrayData)
                n = a[6:9]
                if abs(abs(_dot(n, f)) - 1) < 1e-6: return ft, _dot(n, f) > 0
            except Exception: pass
        ft = g(ft, "GetNextFeature")
    raise RuntimeError("aucun plan de référence normal à l'axe d'éclatement")

def _add_step(asm, cfg, direction_sel, comps, dist, rev, rigid, name):
    asm.ClearSelection2(True)
    direction_sel(1)
    sm = g(asm, "SelectionManager")
    for c in comps:
        sd = g(sm, "CreateSelectData"); sd.Mark = 2; c.Select4(True, sd, False)
    st = cfg.AddExplodeStep(dist, rev, rigid, False)
    asm.ClearSelection2(True)
    if st is None: raise RuntimeError(f"étape « {name} » refusée par SolidWorks")
    try: st.Name = name
    except Exception: pass
    return st

def _expand_promoted(parts, asm):
    """Sous-assemblage affiché en pièces dans la nomenclature (option « Promouvoir ») : ses pièces sont des
    articles séparés, donc des couches séparées de l'éclaté (flexible, ordre d'origine le long de l'axe)."""
    e = _ec(); f = e["f"]; out = []
    for x in parts:
        if not x["sub"]: out.append(x); continue
        c = _comp_by_name(asm, x["name"]); promo = False
        try:
            md = g(c, "GetModelDoc2"); cf = md.GetConfigurationByName(g(c, "ReferencedConfiguration"))
            promo = g(cf, "ChildComponentDisplayInBOM") == 3
        except Exception: pass
        if not promo: out.append(x); continue
        try: setp(c, "Solving", 1)                       # flexible : ses pièces peuvent recevoir leurs propres étapes
        except Exception: pass
        kids = []
        for k in (c.GetChildren or []):
            try:
                if g(k, "IsSuppressed") or g(k, "Visible") == 0: continue
            except Exception: pass
            b = _box(k)
            if b is None: continue
            kids.append({"name": g(k, "Name2"), "box": list(b), "props": _props(k), "excluded": bool(k.ExcludeFromBOM),
                         "visible": True, "sub": bool(k.GetChildren), "code": ""})
        kids.sort(key=lambda y: sum(_proj(y["box"], f)) / 2)
        if len(kids) < 2: out.append(x); continue
        out += kids
        _log("INFO", f"{x['name']} : sous-assemblage promu dans la nomenclature, éclaté en {len(kids)} pièces ({', '.join(k['name'].split('/')[-1][:18] for k in kids)})")
    return out

def _layers(e, o):
    f = e["f"]; base = e["base"]
    comps = [x for x in e["comps"] if x["name"] != base]
    screws = [x for x in comps if _is_screw(x["name"], x["props"], x["box"])]
    parts = [x for x in comps if x not in screws]
    if o.get("order"):
        def key(x):
            for i, k in enumerate(o["order"]):
                if k.upper() in x["name"].upper(): return (i, 0)
            return (len(o["order"]), _proj(x["box"], f)[0])
        parts.sort(key=key)
    else:
        parts.sort(key=lambda x: (_proj(x["box"], f)[0] + _proj(x["box"], f)[1]) / 2)
    parts = _expand_promoted(parts, _asm())
    recv = [p for p in parts if any(k in p["name"].upper() for k in CFG.RECEIVER_NAMES)]   # récepteur plafond : dernière couche, à part
    parts = [p for p in parts if p not in recv] + recv
    layers = [{"items": [p], "name": p["name"].split("/")[-1].split("-")[0].strip()[:30]} for p in parts]
    asm = _asm(); radial = []; cyl_cache = {}
    for s in screws:
        c = _comp_by_name(asm, s["name"]); cyl = []
        try: cyl = [x for x in _cylinders(c)]
        except Exception: pass
        axis_ = max(cyl, key=lambda x: x["rayon"])["axe"] if cyl else f
        cen = _center(s["box"])
        big = max(cyl, key=lambda x: x["rayon"]) if cyl else None
        if big is not None:   # centre de la face de tête, repère assemblage
            try:
                fb = g(big["face"], "GetBox"); T = _xform(c)
                big["centre"] = _to_world([(fb[0]+fb[3])/2, (fb[1]+fb[4])/2, (fb[2]+fb[5])/2], T)
            except Exception:
                big["centre"] = list(big["origine"])
        hosts = [L for L in layers if L["items"][0] not in recv and all(L["items"][0]["box"][i] - 0.002 <= cen[i] <= L["items"][0]["box"][i+3] + 0.002 for i in range(3))]
        host = min(hosts, key=lambda L: (lambda b: (b[3]-b[0])*(b[4]-b[1])*(b[5]-b[2]))(L["items"][0]["box"])) if hosts else None
        if abs(_dot(_norm(axis_), f)) < 0.5:          # vis radiale : suit la pièce dont la paroi porte son trou
            # 1) par la géométrie : pièce ayant un trou coaxial à la vis (pièce fixe et récepteur compris)
            hn = _hole_host(c, s, e, f, [x["name"] for x in screws], cyl_cache)
            if hn is not None:
                host = None if hn == e["base"] else next((L for L in layers if L["items"][0]["name"] == hn), None)
                via = "trou coaxial"
            else:
                # 2) repli par boîtes englobantes (peu fiable : une grosse pièce enveloppante gagne)
                bc = _center(next(x for x in e["comps"] if x["name"] == e["base"])["box"])
                rad = _sub(cen, bc); rad = _norm(_add(rad, f, -_dot(rad, f)))
                ln = max(s["box"][3]-s["box"][0], s["box"][4]-s["box"][1], s["box"][5]-s["box"][2])
                po = _add(cen, rad, 0.4*ln)                 # bout extérieur de la vis
                hw = [L for L in layers if all(
                    L["items"][0]["box"][i] - 0.0005 <= po[i] <= L["items"][0]["box"][i+3] + 0.0005 for i in range(3))]
                if hw: host = min(hw, key=lambda L: (lambda b: (b[3]-b[0])*(b[4]-b[1])*(b[5]-b[2]))(L["items"][0]["box"]))
                via = "boîte englobante"
                _log("ATTENTION", f"{s['name']} : aucun trou coaxial trouvé, rattachée par boîte englobante à "
                                  f"{host['items'][0]['name'] if host else e['base']} (à contrôler)")
            s["host"] = host["items"][0]["name"] if host else e["base"]
            _log("INFO", f"vis radiale {s['name']} -> {s['host']} ({via})")
            if host: host["items"].append(s)
            radial.append(s)
        else:                                          # vis axiale : côté tête, juste après la pièce où la tête est logée
            hd = _head_dir(c, f) or f
            toward_base = _dot(hd, f) < 0
            lo_, hi_ = _proj(s["box"], f)
            hp = _add(cen, f, ((lo_ if toward_base else hi_) - _dot(cen, f)) * 0.95)  # dans la tête
            hosts_h = [L for L in layers if L["items"][0] not in recv and all(L["items"][0]["box"][i] - 0.0002 <= hp[i] <= L["items"][0]["box"][i+3] + 0.0002 for i in range(3))]
            if hosts_h:   # pièce où la tête est logée = la plus petite qui contient la tête
                host = min(hosts_h, key=lambda L: (lambda b: (b[3]-b[0])*(b[4]-b[1])*(b[5]-b[2]))(L["items"][0]["box"]))
            if host is None:
                layers.append({"items": [s], "name": "Vis " + s["name"][:20]}); continue
            i = layers.index(host); key_ = ("vis", i, toward_base)
            ex = next((L for L in layers if L.get("key") == key_), None)
            if ex: ex["items"].append(s)
            else: layers.insert(i if toward_base else i + 1, {"items": [s], "name": "Vis " + host["name"], "key": key_})
    return layers, radial

def _part_cylinders(c, depth=0):
    """Faces cylindriques d'un composant ; pour un sous-assemblage, celles de ses pièces (2 niveaux)."""
    try: out = list(_cylinders(c))
    except Exception: out = []
    for x in out: x["comp"] = c
    if not out and depth < 2:
        for k in (c.GetChildren or []):
            try:
                if g(k, "IsSuppressed"): continue
            except Exception: pass
            out += _part_cylinders(k, depth + 1)
    return out

def _hole_host(c, s, e, f, screw_names, cache):
    """Pièce qui porte le trou d'une vis radiale, trouvée par la géométrie (et non par les boîtes) :
    composant ayant une face cylindrique coaxiale à la vis (|cos| > 0,999, écart d'axe < 0,3 mm) qui
    recouvre la vis le long de son axe. Pièce fixe et récepteur plafond compris. Si la vis traverse
    plusieurs pièces, on garde celle dont le trou va le plus loin vers l'extérieur (côté tête), comme
    la règle « paroi qui porte le trou ». Renvoie le nom du composant de 1er niveau, ou None."""
    cy = _cylinders(c)
    if not cy: return None
    big = max(cy, key=lambda x: x["rayon"]); o = list(big["origine"]); d = _norm(big["axe"])
    bc = _center(next(x for x in e["comps"] if x["name"] == e["base"])["box"])
    rad = _sub(_center(s["box"]), bc); rad = _add(rad, f, -_dot(rad, f))
    if _dot(d, rad) < 0: d = [-d[0], -d[1], -d[2]]      # d orienté vers l'extérieur
    sb = s["box"]
    sp = [_dot(_sub([x, y, z], o), d) for x in (sb[0], sb[3]) for y in (sb[1], sb[4]) for z in (sb[2], sb[5])]
    lo_s, hi_s = min(sp), max(sp)
    best = None
    for x in e["comps"]:
        if x["name"] in screw_names or x["name"] == s["name"] or x["box"] is None: continue
        b = x["box"]
        if any(b[i] > sb[i+3] + 0.001 or b[i+3] < sb[i] - 0.001 for i in range(3)): continue   # boîtes disjointes
        if x["name"] not in cache:
            cc = _comp_by_name(_asm(), x["name"])
            cache[x["name"]] = _part_cylinders(cc) if cc is not None else []
        for h_ in cache[x["name"]]:
            if abs(_dot(_norm(h_["axe"]), d)) < 0.999: continue
            v = _sub(h_["origine"], o); w = _add(v, d, -_dot(v, d))
            if _dot(w, w) > 0.0003**2: continue
            try:   # étendue du trou le long de l'axe (boîte de la face, repère de sa pièce -> assemblage)
                fb = g(h_["face"], "GetBox"); T = _xform(h_["comp"])
                hp = [_dot(_sub(_to_world([px, py, pz], T), o), d) for px in (fb[0], fb[3]) for py in (fb[1], fb[4]) for pz in (fb[2], fb[5])]
                lo_h, hi_h = min(hp), max(hp)
            except Exception:
                lo_h, hi_h = lo_s, hi_s
            if min(hi_h, hi_s) - max(lo_h, lo_s) < 0.0002: continue                  # ne recouvre pas la vis
            score = min(hi_h, hi_s)
            if best is None or score > best[0] + 1e-6: best = (score, x["name"])
    return best[1] if best else None

def _head_dir(c, f):
    """Direction unitaire centre de la vis -> tête (face la plus large perpendiculairement à l'axe),
    indépendante de la position courante (éclatée ou non)."""
    T = _xform(c); best = None; pts_all = []
    for b in (c.GetBodies2(0) or []):
        for fc in (g(b, "GetFaces") or []):
            try:
                fb = g(fc, "GetBox")
                pts = [[x, y, z] for x in (fb[0], fb[3]) for y in (fb[1], fb[4]) for z in (fb[2], fb[5])]
                pts_all += pts
                w = max(math.dist(p, q) for p in pts for q in pts)
                cc = [sum(p[i] for p in pts)/8 for i in range(3)]
                if best is None or w > best[0] + 1e-6: best = (w, cc)
            except Exception: pass
    if not best or not pts_all: return None
    lo = [min(p[i] for p in pts_all) for i in range(3)]; hi = [max(p[i] for p in pts_all) for i in range(3)]
    mid = [(lo[i]+hi[i])/2 for i in range(3)]
    d_local = _sub(best[1], mid)
    R = T[0:9]
    d = [d_local[0]*R[0]+d_local[1]*R[3]+d_local[2]*R[6], d_local[0]*R[1]+d_local[1]*R[4]+d_local[2]*R[7], d_local[0]*R[2]+d_local[1]*R[5]+d_local[2]*R[8]]
    return _norm(d) if _dot(d, d) > 1e-12 else None

def _cylinders(c):
    import sw_helpers
    return sw_helpers.cylinders(c)

def st_explode(o):
    e = _ec(); asm = _asm(); cfgn = e["cfg"]; cfg = asm.GetConfigurationByName(cfgn); f = e["f"]; gap = o.get("gap", 0.020)
    activate(asm)
    names = list(asm.GetExplodedViewNames2(cfgn) or [])
    if names and g(cfg, "GetNumberOfExplodeSteps") and not o.get("rebuild"):
        e["expl"] = names[0]; _log("INFO", f"éclaté existant réutilisé ({names[0]}, {g(cfg, 'GetNumberOfExplodeSteps')} étapes) ; rebuild=True pour le refaire")
        return
    if names:
        asm.ShowExploded2(True, names[0])
        for i in reversed(range(g(cfg, "GetNumberOfExplodeSteps"))):
            cfg.DeleteExplodeStep(g(cfg.GetExplodeStep(i), "Name"))
        _del_lines(asm)
        e["expl"] = names[0]
    else:
        g(asm, "CreateExplodedView")
        names = list(asm.GetExplodedViewNames2(cfgn) or []); e["expl"] = names[-1]
        for i in reversed(range(g(cfg, "GetNumberOfExplodeSteps"))):
            cfg.DeleteExplodeStep(g(cfg.GetExplodeStep(i), "Name"))
    asm.ShowExploded2(True, e["expl"])
    layers, radial = _layers(e, o)
    plane, same = _plane_normal_to(asm, f)
    rev = not same
    base = next(x for x in e["comps"] if x["name"] == e["base"])
    front_end = _proj(base["box"], f)[1]
    moved = {}
    for k, L in enumerate(layers):
        mn = min(_proj(x["box"], f)[0] for x in L["items"]); mx = max(_proj(x["box"], f)[1] for x in L["items"])
        d = max(0.0, front_end + gap - mn)
        comps = [_comp_by_name(asm, x["name"]) for x in L["items"]]
        rigid = any(x["sub"] for x in L["items"])
        before = _box(comps[0])
        _add_step(asm, cfg, lambda m: plane.Select2(True, m), comps, d, rev, rigid, L["name"][:40])
        if k == 0 and d > 0:       # contrôle du sens au premier pas
            after = _box(comps[0]); dd = _proj(after, f)[0] - _proj(before, f)[0]
            if dd < 0:
                cfg.DeleteExplodeStep(g(cfg.GetExplodeStep(g(cfg, "GetNumberOfExplodeSteps")-1), "Name")); rev = not rev
                _add_step(asm, cfg, lambda m: plane.Select2(True, m), comps, d, rev, rigid, L["name"][:40])
        front_end = mx + d
        for x in L["items"]: moved[x["name"]] = d
    lines = []
    for s in radial:
        c = _comp_by_name(asm, s["name"])
        p_rest = _center(_box(c))                     # vis dans son trou (déjà déplacée avec sa pièce)
        cyl = max(_cylinders(c), key=lambda x: x["rayon"])
        r0 = _radial_dist(p_rest, base, f)
        st = _add_step(asm, cfg, lambda m: cyl["face"].Select4(True, _sd(asm, m)), [c], gap, False, False, "Vis radiale " + s["name"][:20])
        if _radial_dist(_center(_box(c)), base, f) < r0:
            cfg.DeleteExplodeStep(g(st, "Name"))
            cyl = max(_cylinders(c), key=lambda x: x["rayon"])
            _add_step(asm, cfg, lambda m: cyl["face"].Select4(True, _sd(asm, m)), [c], gap, True, False, "Vis radiale " + s["name"][:20])
        lines.append((p_rest, _center(_box(c))))       # ligne radiale : trou -> vis éclatée
    # ligne d'axe : de la pièce fixe à la dernière couche
    b = base["box"]; c0 = _center(b); a = _proj(b, f)[1]
    lines.insert(0, (_add(c0, f, a - _dot(c0, f)), _add(c0, f, front_end - _dot(c0, f))))
    try:
        _explode_lines(asm, lines)
    except Exception as ex:
        _log("ATTENTION", f"lignes d'éclatement non tracées ({ex})")
    e["layers"] = [[x["name"] for x in L["items"]] for L in layers]
    try: _check_alignment(e, asm)
    except Exception as ex: _log("ATTENTION", f"contrôle d'alignement vis/trous non réalisé ({ex})")
    _log("INFO", f"éclaté : {len(layers)} couches, {len(radial)} vis radiales, longueur {round(front_end*1000 - _proj(base['box'], f)[0]*1000)} mm")
    save(asm) if o.get("save", True) else None

def _sd(asm, mark):
    sd = g(g(asm, "SelectionManager"), "CreateSelectData"); sd.Mark = mark; return sd

def _radial_dist(p, base, f):
    c = _center(base["box"]); v = _sub(p, c); v = _add(v, f, -_dot(v, f)); return math.sqrt(_dot(v, v))

def _check_alignment(e, asm):
    """Contrôle en fin d'éclaté (position éclatée, géométrie réelle) : chaque vis / poussoir doit rester dans l'axe
    d'un trou ; toute petite pièce à axe radial non reconnue comme vis est signalée (elle serait éclatée en couche axiale)."""
    f = e["f"]; names = [x["name"] for x in e["comps"] if x["box"] is not None]
    screws = {x["name"] for x in e["comps"] if x["box"] is not None and _is_screw(x["name"], x["props"], x["box"])}
    cache = {}
    def cyls(n):
        if n not in cache:
            cc = _comp_by_name(asm, n); cache[n] = _part_cylinders(cc) if cc is not None else []
        return cache[n]
    for x in e["comps"]:
        if x["box"] is None: continue
        b = x["box"]
        if max(b[3]-b[0], b[4]-b[1], b[5]-b[2]) >= 0.030: continue
        cy = cyls(x["name"])
        if not cy: continue
        big = max(cy, key=lambda k: k["rayon"]); d = _norm(big["axe"]); o = big["origine"]
        if x["name"] not in screws:
            if abs(_dot(d, f)) < 0.5:
                _log("ATTENTION", f"{x['name']} : petite pièce à axe radial non reconnue comme vis ou poussoir, éclatée comme une pièce "
                                  "(couche axiale) : probablement hors de l'axe de son trou ; ajouter sa référence à SCREW_LIKE (eclate_config.py)")
            continue
        ok = False
        for n in names:
            if n in screws or n == x["name"]: continue
            for h_ in cyls(n):
                if abs(_dot(_norm(h_["axe"]), d)) < 0.999: continue
                v = _sub(h_["origine"], o); w = _add(v, d, -_dot(v, d))
                if _dot(w, w) <= 0.0003**2: ok = True; break
            if ok: break
        if not ok:
            _log("ATTENTION", f"{x['name']} : après éclatement, aucun trou coaxial trouvé (vis hors de l'axe de son trou ?) : à contrôler sur la vue")

def _explode_lines(asm, segs):
    """Trace des segments dans l'esquisse de lignes d'éclatement (une seule ouverture)."""
    sm = g(asm, "SketchManager")
    _ = getattr(sm, "InsertExplodeLineSketch")         # ouvre l'esquisse de lignes d'éclatement
    try:
        sm.AddToDB = True
        for p0, p1 in segs:
            sm.CreateLine(p0[0], p0[1], p0[2], p1[0], p1[1], p1[2])
        sm.AddToDB = False
    finally:
        _ = getattr(sm, "InsertExplodeLineSketch")     # la referme

def _del_lines(asm):
    """Efface les segments des esquisses de lignes d'éclatement existantes (best effort)."""
    try:
        sm = g(asm, "SketchManager")
        _ = getattr(sm, "InsertExplodeLineSketch")
        sk = g(asm, "GetActiveSketch2")
        segs = list(sk.GetSketchSegments or []) if sk else []
        for s in segs: s.Select4(True, NUL)
        if segs: asm.Extension.DeleteSelection2(0)
        _ = getattr(sm, "InsertExplodeLineSketch")
    except Exception as ex:
        _log("ATTENTION", f"anciennes lignes d'éclatement non effacées ({ex})")


# ============================================================ view
def st_view(o):
    e = _ec(); asm = _asm(); activate(asm)
    ax = "XYZ".index(e["axis"]); s = 1.0 if e["front"] == "+" else -1.0
    u, w = (ax + 1) % 3, (ax + 2) % 3
    rows = [None, None, None]
    rows[u] = list(P_IMG); rows[w] = [s*v for v in Q_IMG]; rows[ax] = [s*v for v in F_IMG]
    mv = g(asm, "ActiveView"); ori = g(mv, "Orientation3"); a = list(g(ori, "ArrayData"))
    a[0:9] = rows[0] + rows[1] + rows[2]
    setp(ori, "ArrayData", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, a)); setp(mv, "Orientation3", ori)
    try: asm.DeleteNamedView(NAMED_VIEW)
    except Exception: pass
    asm.NameView(NAMED_VIEW)
    if o.get("save", True): save(asm)


# ============================================================ drawing
def st_drawing(o):
    e = _ec(); asm = _asm()
    _LIB.set_cfg_props(asm, e["cfg"], {"DESSINATEUR": AUTHOR})
    if e["reference"]:
        cpm = asm.Extension.CustomPropertyManager(e["cfg"])
        if not getprop(cpm, "REFERENCE") and not getprop(asm.Extension.CustomPropertyManager(""), "REFERENCE"):
            cpm.Add3("REFERENCE", 30, e["reference"], 2)
    dr = swApp.NewDocument(_LIB.DRW_TEMPLATE, 0, 0, 0)
    if dr is None: raise RuntimeError("modèle de mise en plan introuvable : " + _LIB.DRW_TEMPLATE)
    e["drw_title"] = g(dr, "GetTitle"); e["drw_path"] = ""
    dr.SetUserPreferenceToggle(196, False)          # esquisses masquées
    v = dr.CreateDrawViewFromModelView3(e["asm_path"], NAMED_VIEW, 0.21, 0.13, 0)
    if v is None: raise RuntimeError("vue non créée (vue nommée ECLATE PLAN absente ?)")
    setp(v, "ReferencedConfiguration", e["cfg"])
    v.ShowExploded(True)
    try: v.SetDisplayMode3(False, 3, False, True)
    except Exception: pass
    try: v.SetDisplayTangentEdges2(2)
    except Exception: pass
    e["view_name"] = g(v, "GetName2")
    if e.get("hide"): _LIB.hide_in_view(v, e["hide"])
    g(dr, "EditRebuild3")


# ============================================================ bom
def st_bom(o):
    e = _ec(); dr = _drw(); v = _view(dr); cfg = e["cfg"]; activate(dr); _unfreeze(dr)
    for ta in (g(g(dr, "GetFirstView"), "GetTableAnnotations") or []):
        f_ = g(g(ta, "BomFeature"), "GetFeature"); dr.ClearSelection2(True); f_.Select2(False, 0); dr.Extension.DeleteSelection2(0)
    bt = v.InsertBomTable4(False, 0.020, 0.287, 1, 2, cfg, _LIB.BOM_TEMPLATE, False, 0, False)
    if bt is None: raise RuntimeError("nomenclature non insérée (modèle : " + _LIB.BOM_TEMPLATE + ")")
    try: bt.SetColumnTitle(4, "QTE")
    except Exception: pass
    x3 = e["x3"]; used = set(); rows = []
    for r in range(1, g(bt, "TotalRowCount")):
        cs = [c for c in (bt.GetComponents2(r, cfg) or []) if not g(c, "IsSuppressed")]
        if not cs: continue
        num = _rep(g(cs[0], "Name2")); p = _props(cs[0]); name = g(cs[0], "Name2")
        cands = [p.get("CODE ERP", ""), p.get("REFERENCE", "")]
        code = next((c for c in cands if c in x3), None) or (e.get("map", {}).get(name) if e.get("map", {}).get(name) in x3 else None)
        try: qty = float((g(bt, "Text", r, 4) or "0").replace(",", "."))
        except Exception: qty = len(cs)
        rows.append({"r": r, "num": num, "name": name, "code": code, "qty": qty})
        if code:
            used.add(code)
            if abs(x3[code]["qty"] - qty) > 1e-6 and not x3[code].get("dup"):
                _log("ATTENTION", f"Rep. {num} ({code}) : QTE CAO {qty:g} / X3 {x3[code]['qty']:g}")
            cell = g(bt, "Text", r, 1) or ""
            if cell.strip() != code:
                if not p.get("CODE ERP") and (p.get("REFERENCE") == code or e.get("map", {}).get(name) == code):
                    _write_code(cs[0], code, x3[code]["des"], name)      # identité sûre ou confirmée : le fichier reçoit son code
                elif name in e.get("map", {}):
                    pass                                                  # conflit déjà signalé (D4)
                elif o.get("x3_write"):
                    setp(bt, "Text", r, 1, code); setp(bt, "Text", r, 2, x3[code]["des"])
                    _log("ATTENTION", f"Rep. {num} : CODE ERP / DESIGNATION ERP écrits dans le fichier {p.get('_title')} (x3_write=True)")
                else:
                    _log("A REVOIR", f"Rep. {num} ({name}) : code ERP absent du fichier (X3 : {code} {x3[code]['des']})")
            # variantes d'optique, COB
            for fam in OPTIC_FAMILIES:
                if code in fam:
                    setp(bt, "Text", r, 3, "\n".join(f"{c} {OPTICS[c]}" for c in fam if c != code))
            if code.startswith("COB_"): setp(bt, "Text", r, 3, "Choisir selon T° Couleur")
        else:
            rows[-1]["cands"] = [c for c in cands if c]
    # code CAO absent de X3 mais même famille qu'un article X3 non utilisé (vis, tige, tube de longueur
    # différente) : X3 fait foi, une seule ligne
    def fam(c): return c.split("_")[0] + "_" + c.split("_")[1] if c.count("_") >= 2 else None
    for rw in rows:
        if rw["code"]: continue
        cands = rw.get("cands", [])
        twin = next((x for x in x3 if x not in used and any(fam(c) and fam(c) == fam(x) for c in cands)), None)
        if twin:
            used.add(twin); rw["code"] = twin
            _log("A REVOIR", f"Rep. {rw['num']} : CAO {cands[0]} ({rw['name']}), X3 {twin} {x3[twin]['des']} -> X3 fait foi")
            if abs(x3[twin]["qty"] - rw["qty"]) > 1e-6:
                _log("ATTENTION", f"Rep. {rw['num']} ({twin}) : QTE CAO {rw['qty']:g} / X3 {x3[twin]['qty']:g}")
        else:
            shown = ", ".join(cands) or "pas de code ERP"
            _log("A REVOIR", f"Rep. {rw['num']} ({rw['name']}) : {shown}" + (" absent de la BOM X3" if cands else ""))
    for c, it in x3.items():
        if c not in used:
            _log("A REVOIR", f"{c} {it['des']} : dans X3, non modélisé -> décision D3")
    for r in range(1, g(bt, "TotalRowCount")):
        if "\n" not in (g(bt, "Text", r, 3) or ""):
            try: bt.SetRowHeight(r, 0.006, 0)
            except Exception: pass
    e["rows"] = rows
    g(dr, "ForceRebuild3", False) if False else dr.ForceRebuild3(False)


# ============================================================ place
def _table_bottom(dr):
    bt = _table(dr)
    if bt is None: return 0.287
    top = g(g(bt, "GetAnnotation"), "GetPosition")[1]
    h = 0.0
    for r in range(g(bt, "TotalRowCount")):
        try: h += bt.GetRowHeight(r)
        except Exception: h += 0.006
    return top - h

def st_place(o):
    e = _ec(); dr = _drw(); v = _view(dr); sh = g(dr, "GetCurrentSheet")
    tb = _table_bottom(dr); best = None
    for num, den in ((1, 1), (2, 3), (1, 2), (1, 3), (1, 5)):
        sh.SetProperties2(8, 12, num, den, True, 0.42, 0.297, True); setp(v, "UseSheetScale", 1); g(dr, "EditRebuild3")
        x0, y0, x1, y1 = g(v, "GetOutline"); w, hh = x1 - x0, y1 - y0
        room_full = tb - 0.024 - 0.012
        ok = w <= 0.396 and (hh <= tb - 0.024 - 0.065 or (w <= 0.200 and hh <= room_full))
        if ok: best = (num, den); break
    if best is None:
        best = (1, 5); _log("ATTENTION", "vue trop grande même à 1:5")
    sh.SetProperties2(8, 12, best[0], best[1], True, 0.42, 0.297, True); setp(v, "UseSheetScale", 1); g(dr, "EditRebuild3")
    x0, y0, x1, y1 = g(v, "GetOutline")
    tx, ty = 0.212 - (x0 + x1) / 2, (tb - 0.024) - y1
    p = list(g(v, "Position")); p[0] += tx; p[1] += ty
    setp(v, "Position", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, p)); g(dr, "EditRebuild3")
    e["scale"] = f"{best[0]}:{best[1]}"; e["tb"] = tb
    _log("INFO", f"échelle {e['scale']}")


# ============================================================ balloons
def st_balloons(o):
    e = _ec(); dr = _drw(); v = _view(dr); activate(dr); _unfreeze(dr)
    n = g(v, "GetFirstNote")
    while n:
        nx = g(n, "GetNext")
        if g(n, "IsBomBalloon"): _LIB._del_note(dr, v, n)
        n = nx
    dr.ClearSelection2(True)
    dr.Extension.SelectByID2(g(v, "GetName2"), "DRAWINGVIEW", 0, 0, 0, False, 0, NUL, 0)
    ab = g(dr, "CreateAutoBalloonOptions")
    for k, val in (("Layout", 3), ("IgnoreMultiple", True), ("InsertMagneticLine", False), ("Style", 1), ("Size", 2), ("UpperTextContent", 1)):
        try: setp(ab, k, val)
        except Exception: pass
    dr.AutoBalloon5(ab); dr.ClearSelection2(True)
    cnt = 0; n = g(v, "GetFirstNote")
    while n:
        if g(n, "IsBomBalloon"): cnt += 1
        n = g(n, "GetNext")
    _log("INFO", f"{cnt} bulles posées par AutoBalloon")


def _top_point(v, comps, vt):
    """Point le plus haut (repère feuille) des pièces visibles des composants."""
    up = [vt[1], vt[4], vt[7]]; best = None
    for c in comps:
        for leaf in _LIB._leaves(c):
            T = _xform(leaf); dl = _norm(_dir_to_local(up, T))
            for b in (leaf.GetBodies2(0) or []):
                try:
                    res = b.GetExtremePoint(dl[0], dl[1], dl[2], 0.0, 0.0, 0.0)
                    if not res or not res[0]: continue
                    pw = _to_world(list(res[1:4]), T); ps = _LIB._mul(pw, vt)
                    if best is None or ps[1] > best[1]: best = (ps[0], ps[1], leaf)
                except Exception: pass
    return best

def st_top(o):
    """Refait chaque bulle avec sa flèche au point le plus haut de la pièce (voie rapide GetVisibleEntities2 + Select4)."""
    e = _ec(); dr = _drw(); v = _view(dr); bt = _table(dr); cfg = e["cfg"]; activate(dr); _unfreeze(dr)
    T0 = time.time(); budget = o.get("budget", 90)
    vt = list(g(g(v, "ModelToViewTransform"), "ArrayData"))
    bo = _LIB._bo(dr.Extension); sm = g(dr, "SelectionManager")
    have = {}; n = g(v, "GetFirstNote")
    while n:
        if g(n, "IsBomBalloon"): have.setdefault(g(n, "GetText"), []).append(n)
        n = g(n, "GetNext")
    done = set(_ec().get("top_done", [])); rest = []
    row_y = (e.get("tb") or _table_bottom(dr)) - 0.012
    for r, num, base, names in _LIB.bom_rows(bt, cfg):
        if num in done: continue
        if time.time() - T0 > budget: rest.append(num); continue
        comps = [x for x in (bt.GetComponents2(r, cfg) or []) if not g(x, "IsSuppressed")]
        tp = _top_point(v, comps, vt); nt = None
        if tp:
            x, y, leaf = tp
            for ed in (v.GetVisibleEntities2(leaf, 1) or [])[:6]:
                dr.ClearSelection2(True)
                sd = g(sm, "CreateSelectData"); setp(sd, "View", v); setp(sd, "X", x); setp(sd, "Y", y)
                if not ed.Select4(False, sd): continue
                cand = dr.Extension.InsertBOMBalloon2(bo)
                if cand is None: continue
                if g(cand, "GetText") == num: nt = cand; break
                _LIB._del_note(dr, v, cand)
        if nt is None:
            nt = _LIB.balloon_one(dr, v, num, comps, vt, time.time() + 12)
        if nt is None: rest.append(num); continue
        for old in have.get(num, []):
            try: _LIB._del_note(dr, v, old)
            except Exception: pass
        g(nt, "GetAnnotation").SetPosition2(0.2, row_y, 0)
        done.add(num)
    _ec()["top_done"] = sorted(done)
    dr.ClearSelection2(True)
    try: _LIB.arrange_row(v, row_y, step=0.015)
    except Exception as ex: _log("ATTENTION", f"rangée de bulles non réalignée ({ex})")
    if rest: _log("ATTENTION", f"bulles non refaites (budget) : {', '.join(rest)} -> eclate(start='top')")
    _log("INFO", f"bulles au point haut : {len(done)} en {time.time()-T0:.0f} s")


# ============================================================ note, save
def st_note(o):
    e = _ec(); dr = _drw(); v = _view(dr)
    lines = [_resolve(x[1]) for x in e.get("report", []) if x[0] == "A REVOIR"]
    sv = g(dr, "GetFirstView"); n = g(sv, "GetFirstNote")
    while n:
        nx = g(n, "GetNext")
        if (g(n, "GetText") or "").startswith("POINTS A REVOIR"):
            dr.ClearSelection2(True); dr.Extension.SelectByID2(f"{g(n,'GetName')}@{g(sv,'GetName2')}", "NOTE", 0, 0, 0, False, 0, NUL, 0)
            dr.Extension.DeleteSelection2(0)
        n = nx
    if not lines: return
    x0, y0, x1, y1 = g(v, "GetOutline")
    h = 0.0045 * (len(lines) + 2)
    pos = (0.232, max(0.064 + h, min(y0 - 0.004, 0.064 + h + 0.03))) if y0 > 0.064 + h else (0.020, 0.012 + h)
    _LIB.note_points(dr, g(g(dr, "GetCurrentSheet"), "GetName"), lines, pos)

def st_save(o):
    e = _ec(); dr = _drw()
    if not o.get("save", True): _log("INFO", "plan non enregistré (save=False)"); return
    if e.get("drw_path") and os.path.isfile(e["drw_path"]):
        save(dr); return
    folder = o.get("out_dir") or os.path.dirname(e["csv"])
    title = e["designation"] or e["reference"]
    base = os.path.join(folder, f"ECLATE {title}.SLDDRW"); path = base; k = 2
    while os.path.exists(path):
        path = base[:-7] + f" ({k}).SLDDRW"; k += 1
    if path != base: _log("ATTENTION", f"{os.path.basename(base)} existe déjà : enregistré sous {os.path.basename(path)}")
    er = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0); wa = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    ok = dr.Extension.SaveAs(path, 0, 1, NUL, er, wa)          # None -> « type ne correspond pas » en 2017
    if not ok: raise RuntimeError(f"SaveAs a échoué (erreur {er.value})")
    e["drw_path"] = path; e["drw_title"] = g(dr, "GetTitle")
    _log("INFO", "enregistré : " + path)


_FUN = {"read": st_read, "match": st_match, "explode": st_explode, "view": st_view, "drawing": st_drawing, "bom": st_bom,
        "place": st_place, "balloons": st_balloons, "top": st_top, "note": st_note, "save": st_save}


# ============================================================ points d'entrée
def _bind_print():
    """Les print du module vont dans la sortie du sw_run_script appelant (et jamais sur la console du serveur)."""
    import sys as _s
    fr = _s._getframe(2)
    p = fr.f_globals.get("print")
    if callable(p): globals()["print"] = p

def eclate(csv=None, start=None, stop=None, rebuild=False, save=True, top=True, axis=None, front=None, base=None,
           order=None, gap=0.020, out_dir=None, x3_write=False, budget=90, quiet=False, answers=None):
    """Pipeline complet. start / stop : nom d'étape (STAGES). Rapport imprimé à la fin."""
    _bind_print()
    o = dict(csv=csv, rebuild=rebuild, save=save, axis=axis, front=front, base=base, order=order, gap=gap,
             out_dir=out_dir, x3_write=x3_write, budget=budget, answers=answers)
    e = _ec()
    if start in (None, "read"):
        keep = {}
        state["ec"] = e = {"report": [], "opts": o}
    else:
        old = e.get("opts", {}); old.update({k: v for k, v in o.items() if v not in (None, False) or k in ("save",)}); o = old; e["opts"] = o
        if answers:
            e.setdefault("answers", {}).update(answers); e["questions"] = []
            _apply_answers(e)
        i0_ = STAGES.index(start)   # les lignes des étapes rejouées sont refaites
        e["report"] = [x for x in e.get("report", []) if STAGES.index(x[2] if len(x) > 2 else "read") < i0_]
    T0 = time.time()
    i0 = STAGES.index(start) if start else 0; i1 = STAGES.index(stop) + 1 if stop else len(STAGES)
    for st in STAGES[i0:i1]:
        if st == "top" and not top: continue
        t = time.time(); _CUR["stage"] = st
        try:
            _FUN[st](o); e.setdefault("times", {})[st] = round(time.time() - t, 1)
        except _Stop:
            e["failed"] = st; _print_report(e, T0); return "questions"
        except Exception as ex:
            e["failed"] = st
            print(f"ÉCHEC à l'étape « {st} » : {ex}\n{traceback.format_exc()}")
            print(f"Corriger puis relancer : eclate(start='{st}')")
            _print_report(e, T0); return False
    e.pop("failed", None)
    _print_report(e, T0)
    return True

def _print_report(e, T0):
    print(f"eclate_auto {VERSION} — {time.time()-T0:.0f} s — " + " ".join(f"{k} {v}s" for k, v in e.get("times", {}).items()))
    for kind in ("INFO", "ATTENTION", "A REVOIR"):
        for x in e.get("report", []):
            if x[0] == kind: print(f"{kind} : {_resolve(x[1])}")

def ec_redo(order=None, front=None, base=None, gap=None, axis=None):
    """Refait l'éclaté (ordre, sens, pièce fixe, écart), la vue nommée, reconstruit le plan existant,
    refait bulles et note, ré-enregistre. Ne crée pas de nouveau plan."""
    _bind_print()
    e = _ec(); o = e.get("opts", {})
    for k, v in (("order", order), ("front", front), ("base", base), ("gap", gap), ("axis", axis)):
        if v is not None: o[k] = v
    o["rebuild"] = True; e["opts"] = o
    e["report"] = [x for x in e.get("report", []) if x[0] == "A REVOIR"]
    T0 = time.time(); _CUR["stage"] = "read"
    try:
        st_read(o); st_explode(o); st_view(o)
        dr = _drw(); v = _view(dr); activate(dr); g(dr, "EditRebuild3")
        e["top_done"] = []
        for st in ("place", "balloons", "top", "note", "save"):
            _FUN[st](o)
    except Exception as ex:
        print(f"ÉCHEC : {ex}\n{traceback.format_exc()}")
    _print_report(e, T0)

def ec_cell(name, variante=None, code=None, des=None):
    """Colonne VARIANTE (libre) de la ligne qui contient le composant `name`.
    code / des écrivent la propriété du FICHIER de la pièce (cellules liées) : seulement avec l'accord de Gabriel."""
    _bind_print()
    e = _ec(); dr = _drw(); bt = _table(dr); cfg = e["cfg"]
    for r, num, base, names in _LIB.bom_rows(bt, cfg):
        if any(name.upper() in n.upper() for n in names):
            if variante is not None:
                setp(bt, "Text", r, 3, variante)
                if "\n" in variante: bt.SetRowHeight(r, 0.0045 * (variante.count("\n") + 1) + 0.0015, 0)
            if code is not None: setp(bt, "Text", r, 1, code)
            if des is not None: setp(bt, "Text", r, 2, des)
            g(dr, "EditRebuild3"); save(dr) if e.get("drw_path") else None
            print(f"Rep. {num} mis à jour"); return True
    print(f"aucune ligne ne contient {name!r}"); return False
