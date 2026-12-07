"""
SolidWorks MCP - serveur pour SolidWorks 2017 (API COM via pywin32, liaison tardive).

Outils :
  - sw_ping        : vérifie que SolidWorks répond (appel léger)
  - sw_run_script  : exécute du Python avec `swApp` (ISldWorks) déjà connecté
  - sw_job_result  : résultat d'un script trop long, passé en tâche de fond
  - sw_tree        : audit du document actif en un appel (JSON)
  - sw_screenshot  : capture de la vue du document actif (PNG)
  - sw_api_lookup  : signatures de l'API installée (lit sldworks.tlb, sans liaison anticipée)

Vitesse : chaque script tourne avec swApp.CommandInProgress = True et le
rafraîchissement graphique de la vue active coupé (mode fast, par défaut).
Tout est rétabli dans un finally, même si le script plante.

Tâches de fond : un appel qui dépasse `wait_s` secondes (50 par défaut) rend la
main avec un numéro de tâche ; le script continue et sw_job_result(id) récupère
la sortie.

Tous les appels COM passent par un seul thread dédié (COM initialisé une fois),
ce qui évite les problèmes d'appartement COM entre appels successifs.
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
import win32com.client.dynamic

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)
import sw_helpers  # noqa: E402

LIBID_SLDWORKS = "{83A33D31-27C5-11CE-BFD4-00400513BB57}"
LIBID_SWCONST = "{4687F359-55D0-4CD3-B6CF-2EB42C11F989}"
DEFAULT_WAIT_S = 50  # le pont Claude <-> PC coupe vers 80-140 s

_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize,
                               thread_name_prefix="sw-com")
_lookup_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize,
                                      thread_name_prefix="sw-lookup")
_state = {"swApp": None, "major": None, "vars": {}, "helpers_mtime": None}
_tls = threading.local()


def _g(obj, name):
    """Lit une propriété/méthode sans argument (pywin32 en liaison tardive
    expose parfois une méthode comme propriété)."""
    v = getattr(obj, name)
    # Un objet COM renvoyé par une propriété est lui aussi « callable » : ne pas l'appeler.
    return v() if callable(v) and not hasattr(v, "_oleobj_") else v


def _get_sw():
    """Se connecte au SolidWorks déjà ouvert (n'en lance jamais un nouveau)."""
    sw = _state["swApp"]
    if sw is not None:
        try:
            _g(sw, "RevisionNumber")
            return sw
        except Exception:
            _state["swApp"] = None
    try:
        # Liaison tardive forcée : sinon pywin32 utiliserait les enveloppes typées du cache
        # gen_py partagé (générées par sw2025 sur le même PC) et le comportement changerait.
        unk = pythoncom.GetActiveObject("SldWorks.Application")
        sw = win32com.client.dynamic.Dispatch(unk.QueryInterface(pythoncom.IID_IDispatch))
    except Exception as e:
        raise RuntimeError(
            "SolidWorks introuvable dans la table des objets COM actifs (" + repr(e) + "). "
            "SolidWorks est-il ouvert ? S'il tourne en administrateur et pas Claude Desktop "
            "(ou l'inverse), Windows les isole l'un de l'autre."
        )
    try:
        _state["major"] = int(str(_g(sw, "RevisionNumber")).split(".")[0])
    except Exception:
        pass
    _state["swApp"] = sw
    return sw


# ---------------------------------------------------------------- bibliothèques de types (lecture seule)
def _registered_versions(libid):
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


def _typelibs():
    """ITypeLib sldworks + swconst de la version lancée (ou la plus récente), par thread."""
    tl = getattr(_tls, "tlbs", None)
    if tl is None:
        tl = {}
        for key, libid in (("sldworks", LIBID_SLDWORKS), ("swconst", LIBID_SWCONST)):
            vers = _registered_versions(libid)
            if not vers:
                raise RuntimeError(f"Bibliothèque de types {libid} non enregistrée.")
            same = [v for v in vers if v[0] == _state["major"]]
            ma, mi = (same or vers)[-1]
            tl[key] = pythoncom.LoadRegTypeLib(libid, ma, mi, 0)
        _tls.tlbs = tl
    return tl


def _find_typeinfo(name):
    low = name.lower()
    for lib in _typelibs().values():
        for i in range(lib.GetTypeInfoCount()):
            if lib.GetDocumentation(i)[0].lower() == low:
                return lib.GetTypeInfo(i)
    return None


_enum_cache = {}


def _enum_name(enum, value):
    """Nom symbolique d'une valeur d'énumération swconst (ex. swMateType_e, 1 -> swMateCONCENTRIC)."""
    table = _enum_cache.get(enum)
    if table is None:
        table = {}
        try:
            ti = _find_typeinfo(enum)
            if ti is not None:
                attr = ti.GetTypeAttr()
                for i in range(attr.cVars):
                    vd = ti.GetVarDesc(i)
                    table.setdefault(vd.value, ti.GetNames(vd.memid)[0])
        except Exception:
            pass
        _enum_cache[enum] = table
    return table.get(value, value)


def _helpers(sw):
    """Recharge sw_helpers.py s'il a changé, puis le relie à la session."""
    global sw_helpers
    mtime = os.path.getmtime(os.path.join(HERE, "sw_helpers.py"))
    if _state["helpers_mtime"] is not None and mtime != _state["helpers_mtime"]:
        sw_helpers = importlib.reload(sw_helpers)
    _state["helpers_mtime"] = mtime
    sw_helpers.bind(sw, _enum_name)
    return sw_helpers


# ---------------------------------------------------------------- bibliothèques éclatés
# Modules chargés dans chaque sw_run_script (rechargés s'ils changent). Copie à côté de server.py
# en priorité (installée avec le serveur), sinon dossiers partagés listés dans la variable
# d'environnement SW_ECLATE_DIRS (séparés par « ; »). Chaque dossier contient aussi son eclate_config.py.
ECLATE_MODULES = ["eclate_lib", "eclate_auto"]
ECLATE_DIRS = [HERE] + [d for d in os.environ.get("SW_ECLATE_DIRS", "").split(";") if d.strip()]
_eclate = {}   # nom -> {"mod", "path", "mtime"} ; "err" -> dernier message


def _eclate_mods(sw):
    """Charge / recharge eclate_lib puis eclate_auto. Ne bloque jamais un script : un module
    qui ne se charge pas est ignoré et son erreur gardée dans _eclate["err"]."""
    import types
    mods, errs = [], []
    for name in ECLATE_MODULES:
        path = next((os.path.join(d, name + ".py") for d in ECLATE_DIRS if os.path.isfile(os.path.join(d, name + ".py"))), None)
        if path is None:
            errs.append(f"{name}.py introuvable ({' ; '.join(ECLATE_DIRS)})")
            continue
        try:
            mtime = os.path.getmtime(path)
            cur = _eclate.get(name)
            if cur is None or cur["path"] != path or cur["mtime"] != mtime or (name != ECLATE_MODULES[0] and _eclate.get("_reloaded")):
                with open(path, encoding="utf-8") as f:
                    src = f.read()
                mod = types.ModuleType(name)
                mod.__file__ = path
                mod.swApp = sw
                mod.state = _state["vars"]
                sys.modules[name] = mod
                exec(compile(src, path, "exec"), mod.__dict__)
                _eclate[name] = {"mod": mod, "path": path, "mtime": mtime}
                if name == ECLATE_MODULES[0]:
                    _eclate["_reloaded"] = True
            m = _eclate[name]["mod"]
            m.swApp = sw
            m.state = _state["vars"]
            mods.append(m)
        except Exception:
            _eclate.pop(name, None)
            errs.append(f"{name}.py ne se charge pas :\n" + traceback.format_exc())
    _eclate["_reloaded"] = False
    _eclate["err"] = "\n".join(errs) or None
    return mods


# ---------------------------------------------------------------- mode rapide
def _fast_on(sw):
    """CommandInProgress + vue active figée. Renvoie la fonction qui rétablit tout."""
    sw.CommandInProgress = True
    view = doc = None
    try:
        doc = sw.ActiveDoc
        if doc is not None:
            view = _g(doc, "ActiveView")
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
    rev = _g(sw, "RevisionNumber")
    doc = sw.ActiveDoc
    if doc is None:
        active = "aucun document actif"
    else:
        types = {1: "pièce", 2: "assemblage", 3: "mise en plan"}
        t = _g(doc, "GetType")
        active = f"{_g(doc, 'GetTitle')} ({types.get(t, t)}) - {_g(doc, 'GetPathName')}"
    return f"SolidWorks {rev} répond. Document actif : {active}"


# ---------------------------------------------------------------- script
def _run_script(code, fast, out):
    sw = _get_sw()
    h = _helpers(sw)

    def _print(*a, sep=" ", end="\n", **_k):
        out.write(sep.join(str(x) for x in a) + end)

    ns = {
        "__name__": "__swmcp__",
        "swApp": sw,
        "win32com": win32com,
        "pythoncom": pythoncom,
        "VARIANT": win32com.client.VARIANT,
        "Nothing": win32com.client.VARIANT(pythoncom.VT_DISPATCH, None),
        "state": _state["vars"],
        "g": _g,
        "h": h,
        "enum_name": _enum_name,
        "json": json,
        "print": _print,
    }
    ns.update({name: getattr(h, name) for name in h.__all__})
    h.print = _print
    mods = _eclate_mods(sw)
    for m in mods:
        # fonctions publiques (le g de eclate_lib accepte aussi des arguments : g(table, "Text", r, c))
        ns.update({k: v for k, v in vars(m).items()
                   if not k.startswith("_") and callable(v) and getattr(v, "__module__", "") == m.__name__})
    if mods:
        ns.update(L=mods[0], NUL=mods[0].NUL)
        if len(mods) > 1:
            ns["EA"] = mods[1]
    else:
        ns["L"] = None
    if _eclate.get("err"):
        out.write("[avertissement] " + _eclate["err"] + "\n")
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

    sw = _get_sw()
    doc = sw.ActiveDoc
    if doc is None:
        raise RuntimeError("Aucun document actif.")
    tmp = os.path.join(tempfile.gettempdir(), "swmcp_capture.bmp")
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
        return inner_name if isinstance(inner, tuple) and inner[0] == pythoncom.VT_USERDEFINED else inner_name + "*"
    if vt == pythoncom.VT_SAFEARRAY:
        return _type_name(ti, inner) + "[]"
    if vt == pythoncom.VT_USERDEFINED:
        try:
            return ti.GetRefTypeInfo(inner).GetDocumentation(-1)[0]
        except Exception:
            return "userdefined"
    return _VT.get(vt, f"VT{vt}")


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

    mcp = MCPServer("solidworks")

    @mcp.tool()
    async def sw_ping() -> str:
        """Appel léger : vérifie que SolidWorks répond et donne le document actif.
        À appeler avant tout travail. Répond tout de suite si une tâche occupe SolidWorks."""
        b = _busy()
        if b:
            jid, j = b
            return (f"SolidWorks occupé par la tâche {jid} ({j['label']}, "
                    f"{time.monotonic() - j['t0']:.0f} s). sw_job_result({jid}) pour la suivre.")
        return await _submit("ping", _ping, wait_s=20)

    @mcp.tool()
    async def sw_run_script(code: str, fast: bool = True, wait_s: int = DEFAULT_WAIT_S) -> str:
        """Exécute du code Python dans le contexte SolidWorks (API COM, SolidWorks 2017).

        Variables disponibles dans le script :
          swApp     : objet ISldWorks connecté à la session ouverte
          VARIANT   : win32com.client.VARIANT (pour les paramètres ByRef / tableaux typés)
          pythoncom : pour les types VT_* (ex. pythoncom.VT_BYREF | pythoncom.VT_I4)
          state     : dict persistant entre deux appels (garder des références, résultats...)
          g(obj, nom): lit une propriété/méthode sans argument (pywin32 expose parfois
                      une méthode comme propriété : g(doc, 'GetTitle'))
          Nothing   : à passer à la place de None quand l'API attend un objet (Callout,
                      ExportData, SelectData...), sinon « Type mismatch » en liaison tardive
          enum_name("swMateType_e", 1) : nom d'une valeur d'énumération ; json
        Fonctions utilitaires (sw_helpers.py, aussi via h.) :
          call(obj, "Methode", *args) : force un appel de méthode (si obj.Methode(...) échoue
                      avec 'Member not found' ou "'bool' object is not callable"),
          docs(), components(asm=None, top_only=False), find_component(cle), find_components(cle),
          comp_doc(comp), features(doc=None, sub=False), mates(asm=None), whats_wrong(doc=None),
          external_refs(doc=None), world_point(comp, xyz), world_vector(comp, v), cylinders(comp),
          coaxial(comp_a, comp_b, tol=1e-5), snapshot_positions(), compare_positions(avant, apres),
          save_dirty(dry_run=False), timed("label") (with), tree(doc=None)
        Éclatés (eclate_lib.py, eclate_auto.py, installés à côté du serveur, rechargés si modifiés) :
          eclate(csv=r"<dossier ou .csv X3>") : chemin rapide complet (assemblage actif -> plan),
            puis ec_redo(order=, front=, base=, gap=), ec_cell(nom, variante=...), eclate(start="top") ;
          g(obj, nom, *args), setp, save, getprop, open_doc, activate, read_x3, read_drawing,
          asm_components, set_cfg_props, exclude, hide_in_view, fix_sheet, link_title, new_bom,
          bom_rows, fill_bom, balloons, arrange_row, static_balloon, note_points,
          rename_drawing, snap ; NUL = objet vide ; modules : L (eclate_lib), EA (eclate_auto).
        Vérifier qu'une méthode existe dans l'API 2017 avec sw_api_lookup. Unités API : m, rad.

        fast=True (défaut) : CommandInProgress + vue figée pendant le script (beaucoup plus
          rapide), rétablis à la fin. fast=False si le script doit voir l'écran se mettre à jour.
        wait_s : au-delà, l'appel rend la main avec un numéro de tâche ; le script continue
          et sw_job_result(id) donne la suite. Les scripts passent l'un après l'autre.
        Le code s'exécute au niveau module (pas de fonction run obligatoire).
        Utiliser print() pour renvoyer des résultats. Les exceptions sont renvoyées
        avec leur traceback. Éviter tout ce qui ouvre une boîte de dialogue modale.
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
        - assemblage : composants (chemin, configuration, état, fixe, flexible, statut de
          contrainte), contraintes avec leurs entités et erreurs,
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
        """Lit l'API SolidWorks installée (sldworks.tlb + swconst.tlb) : utile pour vérifier
        qu'une méthode existe en 2017. Fonctionne même pendant qu'une tâche occupe SolidWorks.

        - interface="IModelDocExtension"           : toutes les méthodes/propriétés avec signatures
        - interface="IModelDocExtension", contains="Save" : seulement les membres contenant "Save"
        - interface="swDocumentTypes_e"           : valeurs d'une énumération
        - interface="", contains="Explode"        : noms d'interfaces/énumérations contenant "Explode"
        En liaison tardive, les paramètres `out`/`inout` se passent avec
        VARIANT(pythoncom.VT_BYREF | type, valeur) et se lisent ensuite dans .value."""
        loop = asyncio.get_running_loop()
        return await loop.run_in_executor(_lookup_executor, _safe(_api_lookup), interface, contains)

    return mcp


if __name__ == "__main__":
    _build_server().run()  # transport stdio
