# -*- coding: utf-8 -*-
"""
eclate_lib.py - Bibliotheque pour les vues eclatees de luminaires (SolidWorks 2017, API 25.5)
A charger dans le namespace de chaque sw_run_script (voir INSTALL en bas de fichier).

Toutes les fonctions sont tirees de code qui a fonctionne le 30/11/2026 sur 9 plans.
Principes :
  - une fonction = une etape complete, idempotente, avec budget de temps (< 100 s : le pont coupe a 140 s)
  - jamais de suppression de fichier ; renommage seulement via rename_drawing() (ferme / renomme / rouvre en 3 temps)
  - les lignes de nomenclature sont reperees par leurs composants, jamais par index
"""
import os, time, csv, io
import pythoncom
from win32com.client import VARIANT

swApp = globals().get("swApp")   # deja present si charge par exec() dans le namespace du MCP ; sinon injecte par install()
NUL = VARIANT(pythoncom.VT_DISPATCH, None)
# ---------------------------------------------------------------- configuration locale
# Chemins, conventions maison et codes article : dans eclate_config.py (à côté de ce fichier, hors git).
# Modèle : eclate_config.example.py. Sans eclate_config.py, l'exemple est chargé (chemins fictifs).
def _load_cfg():
    import types
    here = os.path.dirname(os.path.abspath(globals().get("__file__", ".")))
    for n in ("eclate_config.py", "eclate_config.example.py"):
        p = os.path.join(here, n)
        if os.path.isfile(p):
            m = types.ModuleType("eclate_config"); m.__file__ = p
            exec(compile(open(p, encoding="utf-8").read(), p, "exec"), m.__dict__)
            m.IS_EXAMPLE = n != "eclate_config.py"
            return m
    raise RuntimeError("eclate_config.py introuvable à côté de " + here)

CFG = _load_cfg()
BOM_TEMPLATE = CFG.BOM_TEMPLATE
DRW_TEMPLATE = CFG.DRW_TEMPLATE
SHEET_FORMAT = CFG.SHEET_FORMAT
ECLATES = CFG.ECLATES

# ---------------------------------------------------------------- bases late binding
def g(obj, name, *args):
    attr = getattr(obj, name)
    if args: return attr(*args)
    if hasattr(attr, "_oleobj_"): return attr
    return attr() if callable(attr) else attr

def setp(obj, name, *vals):
    d = obj._oleobj_.GetIDsOfNames(name)
    obj._oleobj_.Invoke(d, 0, pythoncom.DISPATCH_PROPERTYPUT, False, *vals)

def save(doc):
    e = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0); w = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    return doc.Save3(1, e, w), e.value, w.value

def getprop(cpm, n):
    v = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, ""); r = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_BSTR, "")
    cpm.Get4(n, False, v, r); return r.value

def activate(doc):
    e = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    swApp.ActivateDoc3(g(doc, "GetTitle"), False, 0, e)

def open_doc(path, typ=3):
    d = swApp.GetOpenDocumentByName(path)
    if d: return d
    e = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0); w = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    return swApp.OpenDoc6(path, typ, 1, "", e, w)

def find_open(basename):
    for d in (g(swApp, "GetDocuments") or []):
        if os.path.basename(g(d, "GetPathName")).upper() == basename.upper(): return d
    return None

# ---------------------------------------------------------------- X3
def read_x3(code):
    """BOM X3 exportee : <ECLATES>\\<code>.csv (cp1252, ';'). Renvoie (designation, [(code, desig, qte)]) ;
    ignore cables, fils, gaines ; regroupe les doublons en les signalant."""
    path = os.path.join(ECLATES, code + ".csv")
    rows = list(csv.reader(io.open(path, encoding="cp1252"), delimiter=";"))
    des = next((r[2] for r in rows if r and r[0] == "BOMDES"), "")
    start = next(i for i, r in enumerate(rows) if r and r[0] == "Séq") + 1
    out = []
    for r in rows[start:]:
        if len(r) < 5 or not r[1]: continue
        c = r[1].strip()
        if c.startswith(tuple(CFG.ERP_SKIP_PREFIXES)): continue
        out.append((c, r[2].strip(), r[4].replace(",", ".")))
    return des.strip(), out

# ---------------------------------------------------------------- lecture d'un plan (rapide, sans GetComponents2 sur les grosses tables)
def read_drawing(dr, with_components=False, cfg=None):
    """Feuilles, vues (modele, config, echelle, contour), tables (texte), cartouche (titre, n°, auteur), notes POINTS A REVOIR.
    with_components=True seulement sur les petits assemblages (sinon > 140 s sur un adaptateur rail detaille)."""
    rep = {"sheets": []}
    cur = g(g(dr, "GetCurrentSheet"), "GetName")
    for sn in g(dr, "GetSheetNames"):
        dr.ActivateSheet(sn); sh = g(dr, "GetCurrentSheet")
        S = {"name": sn, "scale": g(sh, "GetProperties2")[2:4], "format": os.path.basename(g(sh, "GetTemplateName")),
             "propview": g(sh, "CustomPropertyView"), "views": [], "tables": [], "title": {}}
        sv = g(dr, "GetFirstView"); n = g(sv, "GetFirstNote")
        while n:
            pl = g(n, "PropertyLinkedText") or ""; t = g(n, "GetText") or ""
            for k in ("DESIGNATION", "REFERENCE", "DESSINATEUR"):
                if k in pl: S["title"][k] = t
            if t.startswith("POINTS A REVOIR"): S["note"] = t
            n = g(n, "GetNext")
        for ta in (g(sv, "GetTableAnnotations") or []):
            T = []
            for r in range(g(ta, "TotalRowCount")):
                row = [g(ta, "Text", r, c) for c in range(g(ta, "ColumnCount"))]
                if with_components and r and cfg:
                    cs = ta.GetComponents2(r, cfg); row.append([g(x, "Name2") for x in cs] if cs else None)
                if any(row[:2]): T.append(row)
            S["tables"].append(T)
        v = g(sv, "GetNextView")
        while v:
            S["views"].append({"name": g(v, "GetName2"), "model": os.path.basename(g(v, "GetReferencedModelName") or ""),
                               "cfg": g(v, "ReferencedConfiguration"), "scale": g(v, "ScaleDecimal"),
                               "sheetscale": g(v, "UseSheetScale"), "outline_mm": [round(x * 1000) for x in g(v, "GetOutline")]})
            v = g(v, "GetNextView")
        rep["sheets"].append(S)
    dr.ActivateSheet(cur)
    return rep

def asm_components(asm, cfg):
    """Composants de 1er niveau de la config : nom, visible, exclu, REFERENCE/CODE ERP, ChildComponentDisplayInBOM, boite None."""
    orig = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "Name")
    asm.ShowConfiguration2(cfg)
    rc = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "GetRootComponent3", True); out = []
    for ch in rc.GetChildren:
        if g(ch, "IsSuppressed"): continue
        md = g(ch, "GetModelDoc2"); ref = ""; bomch = ""
        if md:
            ref = (getprop(md.Extension.CustomPropertyManager(""), "REFERENCE") or
                   getprop(md.Extension.CustomPropertyManager(g(ch, "ReferencedConfiguration")), "CODE ERP") or "").strip()
            try: bomch = g(md.GetConfigurationByName(g(ch, "ReferencedConfiguration")), "ChildComponentDisplayInBOM")
            except Exception: pass
        out.append({"name": g(ch, "Name2"), "visible": g(ch, "Visible"), "excluded": ch.ExcludeFromBOM, "ref": ref,
                    "bomchild": bomch, "empty": ch.GetBox(False, False) is None,
                    "children": [g(x, "Name2").split("/")[-1] for x in (ch.GetChildren or []) if not g(x, "IsSuppressed")][:6]})
    asm.ShowConfiguration2(orig)
    return out

# ---------------------------------------------------------------- modele
def set_cfg_props(asm, cfg, props, file_level=False):
    """Cartouche : DESIGNATION (= nom de la liste), REFERENCE (= code X3), DESSINATEUR = CFG.AUTHOR.
    Assemblage maitre : niveau config (defaut). Assemblage dedie : file_level=True."""
    c = asm.Extension.CustomPropertyManager("" if file_level else cfg)
    for k, v in props.items(): c.Add3(k, 30, v, 2)
    return {n: getprop(c, n) for n in g(c, "GetNames")}

def exclude(asm, cfg, names):
    """ExcludeFromBOM=True sur des composants de 1er niveau, config par config (doublons V0, sous-ensembles vides, bague option)."""
    orig = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "Name")
    asm.ShowConfiguration2(cfg)
    rc = g(g(g(asm, "ConfigurationManager"), "ActiveConfiguration"), "GetRootComponent3", True); done = []
    for ch in rc.GetChildren:
        if g(ch, "Name2") in names: setp(ch, "ExcludeFromBOM", True); done.append(g(ch, "Name2"))
    asm.ForceRebuild3(False); asm.ShowConfiguration2(orig)
    return done

def hide_in_view(view, names):
    rdc = g(view, "RootDrawingComponent"); done = []
    for dc in (rdc.GetChildren or []):
        if g(g(dc, "Component"), "Name2") in names: setp(dc, "Visible", False); done.append(g(g(dc, "Component"), "Name2"))
    return done

# ---------------------------------------------------------------- feuille
def fix_sheet(dr, sheet, num, den):
    """Echelle de feuille = echelle des vues ; vues a l'echelle de la feuille ; fond de plan recent ; esquisses masquees."""
    dr.ActivateSheet(sheet); sh = g(dr, "GetCurrentSheet")
    if "iso2768" not in g(sh, "GetTemplateName").lower():
        sh.SetTemplateName(SHEET_FORMAT); sh.ReloadTemplate(False)
    sh.SetProperties2(8, 12, num, den, True, 0.42, 0.297, True)
    v = g(g(dr, "GetFirstView"), "GetNextView")
    while v: setp(v, "UseSheetScale", 1); v = g(v, "GetNextView")
    dr.SetUserPreferenceToggle(196, False)
    g(dr, "EditRebuild3")
    return g(sh, "CustomPropertyView")   # si != vue de la feuille (feuille 2+) : reglage manuel, voir skill

def link_title(dr):
    """Remplace un titre saisi en dur dans le fond de plan par le lien $PRPSHEET:"DESIGNATION"."""
    dr.EditTemplate(); sv = g(dr, "GetFirstView"); n = g(sv, "GetFirstNote"); done = False
    while n:
        pl = g(n, "PropertyLinkedText") or ""; t = g(n, "GetText") or ""
        if "$PRP" not in pl and t.startswith(tuple(CFG.RANGE_NAMES)) and len(t) < 60:
            n.SetText('<FONT name="Century Gothic" size=16PTS>$PRPSHEET:"DESIGNATION"'); done = True
        n = g(n, "GetNext")
    dr.EditSheet(); return done

# ---------------------------------------------------------------- nomenclature
def new_bom(dr, view, cfg, dissolve_prefixes=()):
    """Supprime la table de la feuille, insere la table ERP (Niveau sup.), passe en indentee + dissout les sous-ensembles
    dont le nom commence par un des prefixes (ex. 'PATERE GAMME X 42'), titre QTE."""
    sv = g(dr, "GetFirstView")
    for ta in (g(sv, "GetTableAnnotations") or []):
        f = g(g(ta, "BomFeature"), "GetFeature"); dr.ClearSelection2(True); f.Select2(False, 0); dr.Extension.DeleteSelection2(0)
    bt = view.InsertBomTable4(False, 0.020, 0.287, 1, 2, cfg, BOM_TEMPLATE, False, 0, False)
    if dissolve_prefixes:
        bf = g(bt, "BomFeature"); setp(bf, "TableType", 3); setp(bf, "NumberingTypeOnIndentedBOM", 2)
        bf.SetConfigurations(True, VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BOOL, [True]), VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_BSTR, [cfg]))
        g(dr, "EditRebuild3")
        for r in range(1, g(bt, "TotalRowCount")):
            cs = [x for x in (bt.GetComponents2(r, cfg) or []) if not g(x, "IsSuppressed")]
            if cs and any(g(cs[0], "Name2").startswith(p) for p in dissolve_prefixes): bt.Dissolve(r); break
    bt.SetColumnTitle(4, "QTE"); g(dr, "EditRebuild3")
    return bt

def bom_rows(bt, cfg):
    """[(row, n°, base du composant, [noms])] - base = nom sans '-n' ni chemin."""
    out = []
    for r in range(1, g(bt, "TotalRowCount")):
        cs = [x for x in (bt.GetComponents2(r, cfg) or []) if not g(x, "IsSuppressed")]
        if not cs: continue
        names = [g(x, "Name2") for x in cs]
        out.append((r, g(bt, "Text", r, 0), names[0].split("/")[-1].rsplit("-", 1)[0], names))
    return out

def fill_bom(dr, bt, cfg, mapping, qty=None):
    """mapping {base composant: (code, designation, variante)} ; qty {base: 'n'} pour imposer la QTE X3.
    Renvoie (lignes non reconnues, bases du mapping non trouvees)."""
    seen = []; unknown = []
    for r, num, base, names in bom_rows(bt, cfg):
        if base in mapping:
            code, des, var = mapping[base]
            setp(bt, "Text", r, 1, code); setp(bt, "Text", r, 2, des); setp(bt, "Text", r, 3, var)
            if qty and base in qty: setp(bt, "Text", r, 4, qty[base])
            if "\n" not in var: bt.SetRowHeight(r, 0.006, 0)
            seen.append(base)
        else: unknown.append((num, base))
    g(dr, "EditRebuild3")
    return unknown, [b for b in mapping if b not in seen]

# ---------------------------------------------------------------- bulles
def _mul(p, A):
    R = A[0:9]; t = A[9:12]; s = A[12] if len(A) > 12 else 1.0
    return [(p[0]*R[0]+p[1]*R[3]+p[2]*R[6])*s+t[0], (p[0]*R[1]+p[1]*R[4]+p[2]*R[7])*s+t[1], (p[0]*R[2]+p[1]*R[5]+p[2]*R[8])*s+t[2]]

def _leaves(c):
    ch = [x for x in (c.GetChildren or []) if not g(x, "IsSuppressed")]
    if not ch: return [c] if (g(c, "Visible") != 0 and c.GetBox(False, False) is not None) else []
    out = []
    for x in ch: out += _leaves(x)
    return out

def _probe(part, vt):
    b = part.GetBox(False, False)
    cs = [_mul([x, y, z], vt) for x in (b[0], b[3]) for y in (b[1], b[4]) for z in (b[2], b[5])]
    x0 = min(c[0] for c in cs); x1 = max(c[0] for c in cs); y1 = max(c[1] for c in cs); y0 = min(c[1] for c in cs)
    out = []; y = y1
    while y > y0 and len(out) < 60:
        for f in (0.5, 0.35, 0.65): out.append((x0 + f*(x1 - x0), y))
        y -= 0.0007
    return out

def _bo(ext):
    bo = g(ext, "CreateBalloonOptions"); setp(bo, "Style", 1); setp(bo, "Size", 2); setp(bo, "UpperTextContent", 1); return bo

def _del_note(dr, view, nt):
    dr.ClearSelection2(True)
    dr.Extension.SelectByID2(f"{g(nt, 'GetName')}@{g(view, 'GetName2')}", "NOTE", 0, 0, 0, False, 0, NUL, 0)
    dr.Extension.DeleteSelection2(0)

def balloon_one(dr, view, num, comps, vt, deadline):
    """Point le plus haut par sonde (SelectByID2 + texte = n°), puis repli sur les aretes visibles (View.SelectEntity).
    Valide toujours par le texte de la bulle."""
    ext = dr.Extension; bo = _bo(ext); parts = []
    for c in comps: parts += _leaves(c)
    for p in parts:
        for (x, y) in _probe(p, vt):
            if time.time() > deadline: return None
            dr.ClearSelection2(True)
            if not ext.SelectByID2("", "EDGE", x, y, 0, False, 0, NUL, 0): continue
            nt = ext.InsertBOMBalloon2(bo)
            if nt is None: continue
            if g(nt, "GetText") == num: return nt
            _del_note(dr, view, nt)
    for p in parts:
        for ed in (view.GetVisibleEntities2(p, 1) or [])[:15]:
            if time.time() > deadline: return None
            dr.ClearSelection2(True)
            if not view.SelectEntity(ed, False): continue
            nt = ext.InsertBOMBalloon2(bo)
            if nt is None: continue
            if g(nt, "GetText") == num: return nt
            _del_note(dr, view, nt)
    return None

def balloons(dr, view, bt, cfg, asm, expl, budget=90, per_item=15, autoballoon=True):
    """Sequence complete, idempotente (saute les n° deja bullonnes). 1er appel : autoballoon=True (renumerote la table
    gauche->droite puis efface les bulles). Rappeler avec autoballoon=False tant que 'reste' n'est pas vide.
    L'assemblage doit etre dans la config de la vue ; il est mis eclate puis replie."""
    T0 = time.time(); asm.ShowExploded2(True, expl); activate(dr)
    if autoballoon:
        dr.Extension.SelectByID2(g(view, "GetName2"), "DRAWINGVIEW", 0, 0, 0, False, 0, NUL, 0)
        ab = g(dr, "CreateAutoBalloonOptions")
        for k, val in (("Layout", 3), ("IgnoreMultiple", True), ("InsertMagneticLine", False), ("Style", 1), ("Size", 2), ("UpperTextContent", 1)):
            setp(ab, k, val)
        dr.AutoBalloon5(ab)
    have = {}; n = g(view, "GetFirstNote")
    while n:
        nx = g(n, "GetNext")
        if g(n, "IsBomBalloon"):
            if autoballoon: _del_note(dr, view, n)
            else: have[g(n, "GetText")] = 1
        n = nx
    vt = list(g(g(view, "ModelToViewTransform"), "ArrayData")); ok = []; ko = []
    for r, num, base, names in bom_rows(bt, cfg):
        if num in have: continue
        if time.time() - T0 > budget: ko.append(num); continue
        comps = [x for x in (bt.GetComponents2(r, cfg) or []) if not g(x, "IsSuppressed")]
        nt = balloon_one(dr, view, num, comps, vt, min(time.time() + per_item, T0 + budget + 15))
        (ok if nt else ko).append(num)
    asm.ShowExploded2(False, expl); dr.ClearSelection2(True); save(dr)
    return {"ok": ok, "reste": ko, "s": round(time.time() - T0, 1)}

def arrange_row(view, row_y, split_y=None, left_x=0.040, right_x=None, step=0.014, xmin=0.026, xmax=0.395):
    """Rangee au-dessus : chaque bulle au-dessus de son point d'accroche (x croissant, pas mini 'step').
    split_y : les bulles dont l'accroche est sous split_y (branche patere d'un eclate a deux axes) vont en colonne
    a gauche (left_x) ou a droite (right_x), triees par hauteur. Bulles statiques ('n' sans lien) : non deplacees."""
    bal = {}; n = g(view, "GetFirstNote")
    while n:
        if g(n, "IsBomBalloon"):
            a = g(n, "GetAnnotation"); lp = a.GetLeaderPointsAtIndex(0); bal[g(n, "GetText")] = (a, lp[3], lp[4])
        n = g(n, "GetNext")
    up = [k for k in bal if split_y is None or bal[k][2] > split_y]; low = [k for k in bal if k not in up]
    order = sorted(up, key=lambda k: bal[k][1]); xs = []; prev = xmin - step
    for k in order:
        x = max(bal[k][1], prev + step, xmin); xs.append(x); prev = x
    if xs and xs[-1] > xmax: xs = [x - (xs[-1] - xmax) for x in xs]
    for k, x in zip(order, xs): bal[k][0].SetPosition2(x, row_y, 0)
    y = split_y or 0
    for k in sorted(low, key=lambda k: -bal[k][2]):
        bal[k][0].SetPosition2(right_x or left_x, y, 0); y -= 0.013
    return {k: round(x*1000) for k, x in zip(order, xs)}

def static_balloon(dr, view, text, offset=(-0.010, 0.004)):
    """Bulle statique (option exclue : bague, adaptateur long...) accrochee au bord haut de la vue de piece.
    SetText ne marche pas sur une bulle existante : supprimer puis recreer."""
    ext = dr.Extension; n = g(view, "GetFirstNote")
    while n: _del_note(dr, view, n); n = g(view, "GetFirstNote")
    o = g(view, "GetOutline"); x0, y0, x1, y1 = o; y = y1; hit = False
    while y > y0 and not hit:
        for f in (0.5, 0.4, 0.6, 0.3, 0.7):
            dr.ClearSelection2(True)
            if ext.SelectByID2("", "EDGE", x0 + f*(x1 - x0), y, 0, False, 0, NUL, 0): hit = True; break
        y -= 0.0005
    nt = dr.InsertNote(text); nt.SetBalloon(1, 2); g(nt, "GetAnnotation").SetPosition2(x0 + offset[0], y1 + offset[1], 0)
    dr.ClearSelection2(True); return hit

# ---------------------------------------------------------------- note POINTS A REVOIR (methode anti-plantage)
HEAD = "POINTS A REVOIR (décisions : Excel planning vues éclatées,\nonglet « Décisions à prendre ») :\n"

def note_points(dr, sheet, lines, pos):
    """lines = ['Rep. 3 : bague ... -> décision D1', ...]. 3 temps enregistres : insertion courte sur la FEUILLE
    (ActivateSheet + EditSheet, sinon la note part dans la vue active), position + police, texte complet."""
    dr.ActivateSheet(sheet); dr.EditSheet(); dr.ClearSelection2(True)
    sv = g(dr, "GetFirstView"); n = g(sv, "GetFirstNote"); t = None
    while n:
        if (g(n, "GetText") or "").startswith("POINTS A REVOIR"): t = n
        n = g(n, "GetNext")
    if t is None:
        dr.InsertNote("POINTS A REVOIR"); save(dr)
        n = g(sv, "GetFirstNote")
        while n:
            if g(n, "GetText") == "POINTS A REVOIR": t = n
            n = g(n, "GetNext")
    a = g(t, "GetAnnotation"); a.SetPosition2(pos[0], pos[1], 0)
    tf = a.GetTextFormat(0); tf.TypeFaceName = "Arial"; tf.CharHeight = 0.0025; tf.Bold = False; a.SetTextFormat(0, False, tf); save(dr)
    t.SetText(HEAD + "\n".join("- " + l for l in lines)); g(dr, "EditRebuild3"); save(dr)
    return True

# ---------------------------------------------------------------- fichiers
def rename_drawing(old, new):
    """3 temps, a appeler en 3 sw_run_script separes si le plan est lourd (un CloseDoc a deja bloque > 140 s) :
    1) save + CloseDoc ; 2) os.rename (si cible absente) ; 3) open_doc(new)."""
    d = swApp.GetOpenDocumentByName(old)
    if d: save(d); swApp.CloseDoc(g(d, "GetTitle"))
    if swApp.GetOpenDocumentByName(old) is None and os.path.exists(old) and not os.path.exists(new): os.rename(old, new)
    return os.path.exists(new)

def snap(dr):
    dr.ViewZoomTo2(0, 0, 0, 0.42, 0.297, 0); g(dr, "GraphicsRedraw2")

# ---------------------------------------------------------------- INSTALL
def install(ns):
    """Dans un sw_run_script :  exec(open(r'<dossier outils>\\eclate_lib.py', encoding='utf-8').read()); install(globals())
    Mieux : l'importer dans server.py pour qu'il soit present dans chaque script et survive aux redemarrages."""
    global swApp
    swApp = ns["swApp"]
    if ns is not globals():
        import sys
        ns.update(g=g, setp=setp, save=save, getprop=getprop, NUL=NUL, L=sys.modules.get(__name__))
