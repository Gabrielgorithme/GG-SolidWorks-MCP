"""
SolidWorks MCP - serveur pour SolidWorks 2025 et versions suivantes (API COM via pywin32).

Différence principale avec sw2017 : liaison anticipée (early binding). Les
enveloppes Python sont générées depuis sldworks.tlb / swconst.tlb de la version
installée, donc :
  - méthodes et propriétés sont distinguées correctement (plus besoin de g()),
  - les paramètres ByRef reviennent dans un tuple (valeur de retour, sorties...),
  - les constantes swconst sont disponibles (C.swDocPART, ...),
  - sw_api_lookup lit les signatures exactes de l'API installée.

Outils :
  - sw_ping        : vérifie que SolidWorks répond (appel léger)
  - sw_run_script  : exécute du Python avec `swApp` (ISldWorks typé) déjà connecté
  - sw_job_result  : résultat d'un script trop long, passé en tâche de fond
  - sw_tree        : audit du document actif en un appel (JSON)
  - sw_screenshot  : capture de la vue du document actif (PNG)
  - sw_api_lookup  : signatures d'une interface / valeurs d'une énumération

Vitesse : chaque script tourne avec swApp.CommandInProgress = True et le
rafraîchissement graphique de la vue active coupé (mode fast, par défaut).
SolidWorks ne redessine plus l'interface après chaque appel : ~10x plus rapide
hors processus. Tout est rétabli dans un finally, même si le script plante.

Tâches de fond : un appel qui dépasse `wait_s` secondes (50 par défaut) rend la
main avec un numéro de tâche au lieu de dépasser le délai du pont Claude <-> PC.
Le script continue ; sw_job_result(id) récupère la sortie.

Tous les appels COM passent par un seul thread dédié (COM initialisé une fois),
donc les tâches s'exécutent l'une après l'autre, dans l'ordre d'envoi.
"""

import asyncio
import importlib
import io
import itertools
import json
import os
import sys
import tempfile
import threading
import time
import traceback
import winreg
from concurrent.futures import ThreadPoolExecutor

import pythoncom
import win32com.client
from win32com.client import gencache

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import sw_helpers  # noqa: E402

MIN_MAJOR = 33  # SolidWorks 2025 = révision 33.x
LIBID_SLDWORKS = "{83A33D31-27C5-11CE-BFD4-00400513BB57}"
LIBID_SWCONST = "{4687F359-55D0-4CD3-B6CF-2EB42C11F989}"
DEFAULT_WAIT_S = 50  # le pont Claude <-> PC coupe vers 80-140 s

_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize,
                               thread_name_prefix="sw-com")
_lookup_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize,
                                      thread_name_prefix="sw-lookup")
_state = {"swApp": None, "mod": None, "major": None, "vars": {}, "helpers_mtime": None}
_tls = threading.local()


# ---------------------------------------------------------------- bibliothèques de types
def _registered_versions(libid):
    """Versions (major, minor) d'une bibliothèque de types enregistrée (clés en hexa)."""
    out = []
    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "TypeLib\\" + libid) as k:
            i = 0
            while True:
                try:
                    name = winreg.EnumKey(k, i)
                except OSError:
                    break
                i += 1
                try:
                    ma, mi = name.split(".")
                    out.append((int(ma, 16), int(mi, 16)))
                except ValueError:
                    pass
    except OSError:
        pass
    return sorted(out)


def _pick_version(libid, major=None):
    vers = _registered_versions(libid)
    if not vers:
        raise RuntimeError(f"Bibliothèque de types {libid} non enregistrée : SolidWorks est-il installé ?")
    if major is not None:
        same = [v for v in vers if v[0] == major]
        if same:
            return same[-1]
    return vers[-1]


def _typelibs():
    """ITypeLib sldworks + swconst, chargées une fois par thread (objets COM liés au thread)."""
    tl = getattr(_tls, "tlbs", None)
    if tl is None:
        major = _state["major"]
        tl = {}
        for key, libid in (("sldworks", LIBID_SLDWORKS), ("swconst", LIBID_SWCONST)):
            ma, mi = _pick_version(libid, major)
            tl[key] = pythoncom.LoadRegTypeLib(libid, ma, mi, 0)
        _tls.tlbs = tl
    return tl


def _load_typelibs(major=None):
    """Génère (une fois, en cache gen_py) les enveloppes sldworks + swconst et
    renvoie le module sldworks. Choisit la version qui correspond au SolidWorks lancé."""
    if _state["mod"] is not None:
        return _state["mod"]
    ma, mi = _pick_version(LIBID_SLDWORKS, major)
    mod = gencache.EnsureModule(LIBID_SLDWORKS, 0, ma, mi, bForDemand=False)
    if mod is None:
        raise RuntimeError("Génération des enveloppes sldworks.tlb impossible.")
    cma, cmi = _pick_version(LIBID_SWCONST, major)
    gencache.EnsureModule(LIBID_SWCONST, 0, cma, cmi, bForDemand=False)
    _state["mod"] = mod
    return mod


_enum_cache = {}


def _enum_name(enum, value):
    """Nom symbolique d'une valeur d'énumération swconst (ex. swMateType_e, 1 -> swMateCONCENTRIC)."""
    table = _enum_cache.get(enum)
    if table is None:
        table = {}
        ti = _find_typeinfo(enum)
        if ti is not None:
            attr = ti.GetTypeAttr()
            for i in range(attr.cVars):
                vd = ti.GetVarDesc(i)
                table.setdefault(vd.value, ti.GetNames(vd.memid)[0])
        _enum_cache[enum] = table
    return table.get(value, value)


def _cast(obj, name):
    """Convertit un objet COM vers l'interface typée `name` (ex. "IPartDoc").
    Équivalent de (PartDoc)swModel en C#. Renvoie None si obj est None."""
    if obj is None:
        return None
    mod = _state["mod"] or _load_typelibs()
    cls = getattr(mod, name, None)
    if cls is None or not hasattr(cls, "CLSID"):
        raise AttributeError(f"Interface inconnue dans sldworks.tlb : {name}")
    if type(obj) is cls:
        return obj
    disp = obj._oleobj_ if hasattr(obj, "_oleobj_") else obj
    try:
        return cls(disp.QueryInterface(cls.CLSID, pythoncom.IID_IDispatch))
    except pythoncom.com_error as e:
        raise TypeError(f"L'objet ne supporte pas {name} ({e.args[1]})") from None


def _g(obj, name):
    """Compatibilité sw2017 : lit une propriété ou appelle une méthode sans argument."""
    v = getattr(obj, name)
    # Un objet COM renvoyé par une propriété est lui aussi « callable » : ne pas l'appeler.
    return v() if callable(v) and not hasattr(v, "_oleobj_") else v


# ---------------------------------------------------------------- connexion
def _get_sw():
    """Se connecte au SolidWorks déjà ouvert (n'en lance jamais un nouveau)."""
    sw = _state["swApp"]
    if sw is not None:
        try:
            sw.RevisionNumber()
            return sw
        except Exception:
            _state["swApp"] = None
    try:
        raw = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception as e:
        raise RuntimeError(
            "SolidWorks introuvable dans la table des objets COM actifs (" + repr(e) + "). "
            "SolidWorks est-il ouvert ? S'il tourne en administrateur et pas Claude Desktop "
            "(ou l'inverse), Windows les isole l'un de l'autre."
        )
    rev = _g(raw, "RevisionNumber")
    major = int(str(rev).split(".")[0])
    _state["major"] = major
    _load_typelibs(major)
    sw = _cast(raw, "ISldWorks")
    _state["swApp"] = sw
    return sw


def _active_doc():
    """Document actif typé IModelDoc2 (ou None)."""
    return _cast(_get_sw().ActiveDoc, "IModelDoc2")


def _doc_as_specific(doc):
    """Renvoie le document typé selon son genre : IPartDoc, IAssemblyDoc ou IDrawingDoc."""
    if doc is None:
        return None
    d = _cast(doc, "IModelDoc2")
    kind = {1: "IPartDoc", 2: "IAssemblyDoc", 3: "IDrawingDoc"}.get(d.GetType())
    return _cast(d, kind) if kind else d


def _helpers(sw):
    """Recharge sw_helpers.py s'il a changé, puis le relie à la session."""
    global sw_helpers
    path = os.path.join(HERE, "sw_helpers.py")
    mtime = os.path.getmtime(path)
    if _state["helpers_mtime"] is not None and mtime != _state["helpers_mtime"]:
        sw_helpers = importlib.reload(sw_helpers)
    _state["helpers_mtime"] = mtime
    sw_helpers.bind(sw, _cast, win32com.client.constants, _enum_name)
    return sw_helpers


# ---------------------------------------------------------------- mode rapide
def _fast_on(sw):
    """CommandInProgress + vue active figée. Renvoie la fonction qui rétablit tout."""
    sw.CommandInProgress = True
    view = doc = None
    try:
        doc = _active_doc()
        if doc is not None:
            view = _cast(doc.ActiveView, "IModelView")
            if view is not None:
                view.EnableGraphicsUpdate = False
    except Exception:
        view = None

    def restore():
        if view is not None:
            try:
                view.EnableGraphicsUpdate = True
            except Exception:
                pass
        try:
            sw.CommandInProgress = False
        except Exception:
            pass
        if doc is not None:
            try:
                doc.GraphicsRedraw2()
            except Exception:
                pass
    return restore


# ---------------------------------------------------------------- tâches
_jobs = {}
_job_ids = itertools.count(1)


def _safe(fn):
    """Renvoie l'erreur complète en texte au lieu d'un message générique."""
    def wrapper(*a):
        try:
            return fn(*a)
        except Exception:
            return "ERREUR :\n" + traceback.format_exc()
    return wrapper


def _busy():
    """Tâche en cours d'exécution sur le thread COM, ou None."""
    for jid, j in _jobs.items():
        if j["fut"].running():
            return jid, j
    return None


def _start_job(label, fn, *args):
    out = io.StringIO()
    jid = next(_job_ids)
    fut = _executor.submit(_safe(fn), *args, out)
    _jobs[jid] = {"fut": fut, "out": out, "t0": time.monotonic(), "label": label}
    return jid


def _tail(text, n=3000):
    return text if len(text) <= n else "…(début coupé)…\n" + text[-n:]


async def _wait_job(jid, wait_s):
    job = _jobs.get(jid)
    if job is None:
        return f"Tâche {jid} inconnue : déjà lue, ou serveur redémarré depuis."
    fut = job["fut"]
    if not fut.done():
        try:
            await asyncio.wait_for(asyncio.shield(asyncio.wrap_future(fut)), timeout=max(0.0, wait_s))
        except (asyncio.TimeoutError, TimeoutError):
            elapsed = time.monotonic() - job["t0"]
            if fut.running():
                etat = f"toujours en cours après {elapsed:.0f} s"
            else:
                b = _busy()
                etat = "en attente" + (f" derrière la tâche {b[0]}" if b else "")
            partial = job["out"].getvalue()
            return (f"[tâche {jid}] {job['label']} : {etat}. SolidWorks continue ; "
                    f"appeler sw_job_result({jid}) pour la suite."
                    + (f"\n--- sortie partielle ---\n{_tail(partial)}" if partial else ""))
    del _jobs[jid]
    return fut.result()


async def _submit(label, fn, *args, wait_s=DEFAULT_WAIT_S):
    return await _wait_job(_start_job(label, fn, *args), wait_s)


def _jobs_summary():
    if not _jobs:
        return "Aucune tâche en cours ou non lue."
    now = time.monotonic()
    lines = []
    for jid, j in _jobs.items():
        f = j["fut"]
        etat = "terminée (non lue)" if f.done() else ("en cours" if f.running() else "en attente")
        lines.append(f"  {jid} : {j['label']} - {etat}, {now - j['t0']:.0f} s")
    return "Tâches :\n" + "\n".join(lines)


# ---------------------------------------------------------------- ping
def _ping(_out=None):
    sw = _get_sw()
    rev = sw.RevisionNumber()
    warn = ""
    if _state["major"] < MIN_MAJOR:
        warn = (f"\nATTENTION : révision {rev} < {MIN_MAJOR} (SolidWorks 2025). "
                "Utiliser plutôt le serveur sw2017 pour cette version.")
    doc = _active_doc()
    if doc is None:
        active = "aucun document actif"
    else:
        types = {1: "pièce", 2: "assemblage", 3: "mise en plan"}
        t = doc.GetType()
        active = f"{doc.GetTitle()} ({types.get(t, t)}) - {doc.GetPathName() or '(non enregistré)'}"
    return f"SolidWorks {rev} répond (liaison anticipée). Document actif : {active}{warn}"


# ---------------------------------------------------------------- script
def _run_script(code, fast, out):
    sw = _get_sw()
    h = _helpers(sw)

    def _print(*a, sep=" ", end="\n", **_k):
        out.write(sep.join(str(x) for x in a) + end)

    ns = {
        "__name__": "__swmcp__",
        "swApp": sw,
        "sw": _state["mod"],
        "C": win32com.client.constants,
        "cast": _cast,
        "active_doc": _active_doc,
        "as_specific": _doc_as_specific,
        "enum_name": _enum_name,
        "h": h,
        "json": json,
        "win32com": win32com,
        "pythoncom": pythoncom,
        "VARIANT": win32com.client.VARIANT,
        "state": _state["vars"],
        "g": _g,
        "print": _print,
    }
    ns.update({name: getattr(h, name) for name in h.__all__})
    h.print = _print  # timed() et autres helpers écrivent dans la même sortie
    restore = _fast_on(sw) if fast else None
    try:
        exec(compile(code, "<sw_script>", "exec"), ns)
    except Exception:
        out.write("\n--- ERREUR ---\n" + traceback.format_exc())
    finally:
        if restore:
            restore()
    return out.getvalue() or "(script terminé, aucune sortie)"


def _tree(max_components, with_mates, with_refs, out):
    sw = _get_sw()
    h = _helpers(sw)
    restore = _fast_on(sw)
    try:
        res = h.tree(None, max_components, with_mates, with_refs)
    finally:
        restore()
    return json.dumps(res, ensure_ascii=False, indent=1, default=str)


# ---------------------------------------------------------------- screenshot
def _screenshot(width: int, height: int):
    from PIL import Image as PILImage

    doc = _active_doc()
    if doc is None:
        raise RuntimeError("Aucun document actif.")
    tmp = os.path.join(tempfile.gettempdir(), "swmcp2025_capture.bmp")
    if os.path.exists(tmp):
        os.remove(tmp)
    ok = doc.SaveBMP(tmp, width, height)
    if not ok or not os.path.exists(tmp):
        raise RuntimeError("SaveBMP a échoué.")
    buf = io.BytesIO()
    PILImage.open(tmp).save(buf, format="PNG")
    return buf.getvalue()


# ---------------------------------------------------------------- api lookup
_VT = {
    pythoncom.VT_EMPTY: "void", pythoncom.VT_I2: "short", pythoncom.VT_I4: "int",
    pythoncom.VT_R4: "float", pythoncom.VT_R8: "double", pythoncom.VT_BSTR: "string",
    pythoncom.VT_DISPATCH: "object", pythoncom.VT_BOOL: "bool", pythoncom.VT_VARIANT: "VARIANT",
    pythoncom.VT_UNKNOWN: "IUnknown", pythoncom.VT_I1: "char", pythoncom.VT_UI1: "byte",
    pythoncom.VT_UI2: "ushort", pythoncom.VT_UI4: "uint", pythoncom.VT_I8: "long",
    pythoncom.VT_UI8: "ulong", pythoncom.VT_INT: "int", pythoncom.VT_UINT: "uint",
    pythoncom.VT_HRESULT: "HRESULT", pythoncom.VT_VOID: "void", pythoncom.VT_DATE: "date",
}
_PARAMFLAG_FIN = 1
_PARAMFLAG_FOUT = 2
_PARAMFLAG_FOPT = 16


def _type_name(ti, tdesc):
    if isinstance(tdesc, int):
        return _VT.get(tdesc, f"VT{tdesc}")
    vt, inner = tdesc[0], tdesc[1] if len(tdesc) > 1 else None
    if vt == pythoncom.VT_PTR:
        inner_name = _type_name(ti, inner)
        # pointeur vers une interface : afficher simplement le nom de l'interface
        return inner_name if isinstance(inner, tuple) and inner[0] == pythoncom.VT_USERDEFINED else inner_name + "*"
    if vt == pythoncom.VT_SAFEARRAY:
        return _type_name(ti, inner) + "[]"
    if vt == pythoncom.VT_USERDEFINED:
        try:
            return ti.GetRefTypeInfo(inner).GetDocumentation(-1)[0]
        except Exception:
            return "userdefined"
    return _VT.get(vt, f"VT{vt}")


def _find_typeinfo(name):
    low = name.lower()
    for lib in _typelibs().values():
        for i in range(lib.GetTypeInfoCount()):
            if lib.GetDocumentation(i)[0].lower() == low:
                return lib.GetTypeInfo(i)
    return None


def _describe(ti, contains):
    attr = ti.GetTypeAttr()
    name, doc = ti.GetDocumentation(-1)[:2]
    lines = [f"{name}" + (f" - {doc}" if doc else "")]
    if attr.typekind == pythoncom.TKIND_ENUM:
        for i in range(attr.cVars):
            vd = ti.GetVarDesc(i)
            vname = ti.GetNames(vd.memid)[0]
            if contains.lower() in vname.lower():
                lines.append(f"  {vname} = {vd.value}")
        return "\n".join(lines)
    kinds = {pythoncom.INVOKE_FUNC: "", pythoncom.INVOKE_PROPERTYGET: "[get] ",
             pythoncom.INVOKE_PROPERTYPUT: "[set] ", pythoncom.INVOKE_PROPERTYPUTREF: "[setref] "}
    seen = set()
    for i in range(attr.cFuncs):
        fd = ti.GetFuncDesc(i)
        names = ti.GetNames(fd.memid)
        fname = names[0]
        if fname in ("QueryInterface", "AddRef", "Release", "GetTypeInfoCount",
                     "GetTypeInfo", "GetIDsOfNames", "Invoke"):
            continue
        if contains.lower() not in fname.lower():
            continue
        key = (fname, fd.invkind)
        if key in seen:
            continue
        seen.add(key)
        params = []
        for j, a in enumerate(fd.args):
            pname = names[j + 1] if j + 1 < len(names) else f"p{j}"
            flags = a[1]
            p = f"{_type_name(ti, a[0])} {pname}"
            if flags & _PARAMFLAG_FOUT and flags & _PARAMFLAG_FIN:
                p = "inout " + p
            elif flags & _PARAMFLAG_FOUT:
                p = "out " + p
            if flags & _PARAMFLAG_FOPT:
                p = "[opt] " + p
            params.append(p)
        ret = _type_name(ti, fd.rettype[0])
        hidden = " (obsolète/caché)" if fd.wFuncFlags & pythoncom.FUNCFLAG_FHIDDEN else ""
        lines.append(f"  {kinds.get(fd.invkind, '')}{ret} {fname}({', '.join(params)}){hidden}")
    return "\n".join(lines)


def _api_lookup(interface: str, contains: str):
    if interface:
        ti = _find_typeinfo(interface)
        if ti is None:
            return f"'{interface}' introuvable. Appeler sw_api_lookup('', '{interface}') pour chercher par nom."
        return _describe(ti, contains)
    if not contains:
        return "Donner une interface (ex. 'IModelDocExtension') ou un texte à chercher dans les noms."
    hits = []
    low = contains.lower()
    for libname, lib in _typelibs().items():
        for i in range(lib.GetTypeInfoCount()):
            n = lib.GetDocumentation(i)[0]
            if low in n.lower():
                hits.append(f"{n}  ({libname})")
    return "\n".join(hits[:300]) or "Aucun type ne contient ce texte."


# ---------------------------------------------------------------- serveur MCP
def _build_server():
    from mcp.server.mcpserver import MCPServer, Image

    mcp = MCPServer("solidworks-2025")

    @mcp.tool()
    async def sw_ping() -> str:
        """Appel léger : vérifie que SolidWorks (2025+) répond et donne le document actif.
        À appeler avant tout travail. Répond tout de suite si une tâche occupe SolidWorks."""
        b = _busy()
        if b:
            jid, j = b
            return (f"SolidWorks occupé par la tâche {jid} ({j['label']}, "
                    f"{time.monotonic() - j['t0']:.0f} s). sw_job_result({jid}) pour la suivre.")
        return await _submit("ping", _ping, wait_s=20)

    @mcp.tool()
    async def sw_run_script(code: str, fast: bool = True, wait_s: int = DEFAULT_WAIT_S) -> str:
        """Exécute du code Python dans le contexte SolidWorks 2025+ (API COM, liaison anticipée).

        Variables disponibles dans le script :
          swApp          : ISldWorks typé, connecté à la session ouverte
          active_doc()   : document actif typé IModelDoc2 (ou None)
          as_specific(d) : d typé IPartDoc / IAssemblyDoc / IDrawingDoc selon son genre
          cast(obj, "IFeature") : conversion vers une interface typée (comme un cast C#).
                           Les méthodes renvoyant `object` donnent un objet non typé :
                           le caster avant usage, ex. cast(doc.Extension, "IModelDocExtension")
          C              : constantes swconst (C.swDocPART, C.swSaveAsCurrentVersion...)
          enum_name("swMateType_e", 1) : nom d'une valeur d'énumération
          sw             : module des enveloppes sldworks (classes I*)
          VARIANT, pythoncom : paramètres typés / tableaux (ex. VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8, [...]))
          state          : dict persistant entre deux appels (et entre tâches)
          json           : module json
        Fonctions utilitaires (sw_helpers.py, aussi via h.) :
          docs(), components(asm=None, top_only=False), find_component(cle), find_components(cle),
          comp_doc(comp), features(doc=None, sub=False), mates(asm=None), whats_wrong(doc=None),
          external_refs(doc=None), world_point(comp, xyz), world_vector(comp, v), cylinders(comp),
          coaxial(comp_a, comp_b, tol=1e-5), snapshot_positions(), compare_positions(avant, apres),
          save_dirty(dry_run=False), timed("label") (with), tree(doc=None)
        Esquisses (mode d'emploi : docs/SKETCH_METHOD.md ; rien n'est enregistré) :
          sketch_audit(doc=None)                  : esquisses sous-contraintes modifiables
          sketch_describe(doc, nom)               : cotes et relations d'une esquisse, en clair
          sketch_define(doc=None, sketches=None)  : relations + cotes d'intention, une pièce par appel
          sketch_spline_redraw(doc, nom, tol_mm)  : splines -> lignes et arcs tangents, puis contraint
          sketch_snapshot(doc) / sketch_compare(avant, apres) : vérification avant / après
          sketch_children(chemin_maitre, dossiers) : pièces dérivées d'un maître
          sketch_children_snapshot(chemins) / sketch_children_compare(avant) : dérivées avant / après
          sketch_usage(doc, dossiers)             : à quoi sert chaque esquisse (information)
          sketch_delete_unused(doc, sketches, dossiers, dry_run=True) : seulement sur demande explicite
        Règle esquisses : toute esquisse doit finir totalement contrainte, avec des cotes
        d'intention de conception, via sketch_define (même une esquisse sans usage ; ne rien
        supprimer). Jamais de cotation automatique en force (FullyDefineSketch...). Pas de
        spline : la remplacer avec sketch_spline_redraw.
        Les méthodes s'appellent avec des parenthèses : doc.GetTitle(). Paramètres ByRef :
        `out` -> ne pas les passer ; `inout` -> passer une valeur (ex. 0). Les deux reviennent
        dans un tuple (retour, sortie1, ...) : ok, err, warn = doc.Save3(C.swSaveAsOptions_Silent, 0, 0).
        Vérifier une signature avec sw_api_lookup avant de l'utiliser. Unités API : m, rad.

        fast=True (défaut) : CommandInProgress + vue figée pendant le script (~10x plus rapide),
          rétablis à la fin. Mettre fast=False si le script doit voir l'écran se mettre à jour
          (ex. SaveBMP dans le script).
        wait_s : au-delà, l'appel rend la main avec un numéro de tâche ; le script continue
          et sw_job_result(id) donne la suite. Les scripts passent l'un après l'autre.
        Le code s'exécute au niveau module. Utiliser print() pour renvoyer des résultats.
        Éviter tout ce qui ouvre une boîte de dialogue modale.
        Ne pas enregistrer de document sans accord de l'utilisateur.
        """
        return await _submit("script", _run_script, code, fast, wait_s=wait_s)

    @mcp.tool()
    async def sw_job_result(job_id: int = 0, wait_s: int = DEFAULT_WAIT_S) -> str:
        """Résultat d'une tâche passée en fond (sw_run_script ou sw_tree trop long).
        Attend jusqu'à wait_s secondes. job_id=0 : liste les tâches en cours ou non lues.
        Un résultat n'est rendu qu'une fois."""
        if not job_id:
            return _jobs_summary()
        return await _wait_job(job_id, wait_s)

    @mcp.tool()
    async def sw_tree(max_components: int = 500, with_mates: bool = True, with_refs: bool = True,
                      wait_s: int = DEFAULT_WAIT_S) -> str:
        """Audit du document actif en un appel, en JSON :
        - assemblage : composants (chemin, configuration, état résolu/allégé/supprimé, fixe,
          flexible, statut de contrainte), contraintes avec leurs entités et erreurs,
        - pièce : fonctions de l'arbre avec erreurs,
        - mise en plan : feuilles et vues avec modèle référencé,
        - toujours : liste « Qu'est-ce qui ne va pas ? » et références externes."""
        return await _submit("sw_tree", _tree, max_components, with_mates, with_refs, wait_s=wait_s)

    @mcp.tool()
    async def sw_screenshot(width: int = 1600, height: int = 1000) -> Image:
        """Capture PNG de la fenêtre du document actif (pièce, assemblage ou mise en plan)."""
        b = _busy()
        if b:
            raise RuntimeError(f"SolidWorks occupé par la tâche {b[0]} : réessayer après sw_job_result({b[0]}).")
        loop = asyncio.get_running_loop()
        data = await loop.run_in_executor(_executor, _screenshot, width, height)
        return Image(data=data, format="png")

    @mcp.tool()
    async def sw_api_lookup(interface: str = "", contains: str = "") -> str:
        """Lit l'API SolidWorks réellement installée (sldworks.tlb + swconst.tlb).
        Fonctionne même pendant qu'une tâche occupe SolidWorks.

        - interface="IModelDocExtension"           : toutes les méthodes/propriétés avec signatures
        - interface="IModelDocExtension", contains="Save" : seulement les membres contenant "Save"
        - interface="swDocumentTypes_e"           : valeurs d'une énumération
        - interface="", contains="Explode"        : noms d'interfaces/énumérations contenant "Explode"
        Paramètres `out` : ne pas les passer. `inout` : passer une valeur (ex. 0).
        Les deux reviennent dans le tuple de retour en Python."""
        loop = asyncio.get_running_loop()
        return await loop.run_in_executor(_lookup_executor, _safe(_api_lookup), interface, contains)

    return mcp


def _prepare():
    """Pré-génère les enveloppes (appelé par install.bat) : évite l'attente au premier appel."""
    pythoncom.CoInitialize()
    _load_typelibs()
    print("Enveloppes sldworks/swconst générées dans", gencache.GetGeneratePath())


if __name__ == "__main__":
    if "--prepare" in sys.argv:
        _prepare()
    else:
        _build_server().run()  # transport stdio
