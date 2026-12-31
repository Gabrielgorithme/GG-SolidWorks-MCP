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
  - sw_screenshot  : capture de la vue du document actif (JPEG 1000 px par défaut)
  - sw_api_lookup  : signatures d'une interface / valeurs d'une énumération

Résultats (mise à jour 2026-12, d'après 5 457 appels d'agents) : sw_run_script,
sw_job_result, sw_tree et sw_ping rendent un JSON compact {ok, state, stdout, data,
error, sw, ...} avec isError quand ok est faux. Une erreur porte une classe, la ligne,
un conseil (hint) et, pour une erreur d'argument ou de nom, la signature tirée de la
bibliothèque de types (swmcp_core.classify). Les retours `object` à type fixe sont
typés automatiquement (sw_types.AUTO_CAST). Sortie plafonnée, le reste dans un fichier.

Vitesse : chaque script tourne avec swApp.CommandInProgress = True, sans redessin des
vues ni de l'arbre de création, y compris pour les documents ouverts ou activés par le
script (mode fast, par défaut ; sw_nodraw.py).
SolidWorks ne redessine plus l'interface après chaque appel : ~10x plus rapide
hors processus. Tout est rétabli dans un finally, même si le script plante.

Tâches de fond : un appel qui dépasse `wait_s` secondes (SWMCP_DEFAULT_WAIT_S, 50 par
défaut pour le pont de Claude Desktop ; 290 conviennent à Claude Code) rend la main
avec un numéro de tâche (state "running").
Le script continue ; sw_job_result(id) récupère la sortie.

Tous les appels COM passent par un seul thread dédié (COM initialisé une fois),
donc les tâches s'exécutent l'une après l'autre, dans l'ordre d'envoi.
"""

import asyncio
import difflib
import importlib
import io
import itertools
import json
import os
import re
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
import sw_calllog  # noqa: E402
import sw_fault  # noqa: E402
import sw_guard  # noqa: E402
import sw_helpers  # noqa: E402
import sw_hidden  # noqa: E402
import sw_nodraw  # noqa: E402
import sw_types  # noqa: E402
import sw_version  # noqa: E402
import swmcp_core as core  # noqa: E402

MIN_MAJOR = 33  # SolidWorks 2025 = révision 33.x
LIBID_SLDWORKS = "{83A33D31-27C5-11CE-BFD4-00400513BB57}"
LIBID_SWCONST = "{4687F359-55D0-4CD3-B6CF-2EB42C11F989}"
DEFAULT_WAIT_S = core.default_wait_s()  # 50 par défaut (pont Claude Desktop) ; SWMCP_DEFAULT_WAIT_S pour Claude Code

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
    sw_types.install(mod, _cast)  # retours `object` à type fixe : rendus déjà typés
    sw_guard.install(mod)  # enregistrements / exports : refusés en lecture seule ou sous SWMCP_DENY_PATHS
    sw_nodraw.install(mod)  # documents ouverts / activés / fermés par un script : pas de redessin
    sw_hidden.install(mod, _cast)  # documents ouverts sans fenêtre (SWMCP_HIDDEN_OPEN=0 : comme avant)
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
def _wanted_major():
    """SWMCP_SW_MAJOR (2025 or 33, 2027 or 35): the only SolidWorks this server may use. None = whichever is open."""
    v = os.environ.get("SWMCP_SW_MAJOR", "").strip()
    if not v:
        return None
    if not v.isdigit():
        raise RuntimeError(f"SWMCP_SW_MAJOR={v!r} is not a SolidWorks version (write 2025 or 2027).")
    return int(v) - 1992 if int(v) > 2000 else int(v)


def _running_sw():
    """Every SolidWorks that is open, as (object, revision, process id), each process once.
    With several versions installed the plain "SldWorks.Application" belongs to only one of them
    (2025 + 2027: to 2027), so the numbered names are tried as well."""
    found, seen, err = [], set(), None
    for progid in [f"SldWorks.Application.{n}" for n in range(MIN_MAJOR, MIN_MAJOR + 10)] + ["SldWorks.Application"]:
        try:
            raw = win32com.client.GetActiveObject(progid)
            rev = str(_g(raw, "RevisionNumber"))
        except Exception as e:  # noqa: BLE001  not installed, or not open
            err = e
            continue
        try:
            key = int(_g(raw, "GetProcessID"))
        except Exception:  # noqa: BLE001
            key = rev
        if key not in seen:
            seen.add(key)
            found.append((raw, rev, key))
    if not found:
        raise RuntimeError(
            "SolidWorks introuvable dans la table des objets COM actifs (" + repr(err) + "). "
            "SolidWorks est-il ouvert ? S'il tourne en administrateur et pas Claude Desktop "
            "(ou l'inverse), Windows les isole l'un de l'autre."
        )
    return found


def _pick_running(found):
    """(object, revision) of the one to use. Two versions open and none chosen: refuse, because a file
    saved in the newer one can no longer be opened in the older one."""
    want, names = _wanted_major(), ", ".join(rev for _, rev, _ in found)
    if want is not None:
        found = [f for f in found if int(f[1].split(".")[0]) == want]
        if not found:
            raise RuntimeError(f"SWMCP_SW_MAJOR={want}, but the SolidWorks that is open is {names}. Open the right one.")
    if len({f[1].split(".")[0] for f in found}) > 1:
        raise RuntimeError(f"Two versions of SolidWorks are open ({names}). Close one, or set SWMCP_SW_MAJOR "
                           "(2025 or 2027) for this server.")
    return found[0][0], found[0][1]


def _get_sw():
    """Se connecte au SolidWorks déjà ouvert (n'en lance jamais un nouveau)."""
    sw = _state["swApp"]
    if sw is not None:
        try:
            sw.RevisionNumber()
            return sw
        except Exception:
            _state["swApp"] = None
    raw, rev = _pick_running(_running_sw())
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
    """CommandInProgress, et plus aucun redessin (vues, arbre) pour tous les documents, même ceux
    que le script ouvre (sw_nodraw). Renvoie la fonction qui rétablit tout ; elle rend la liste
    des erreurs de rétablissement."""
    sw.CommandInProgress = True
    thaw = sw_nodraw.begin(sw, _cast)
    end_hidden = sw_hidden.begin(sw, _cast)

    def restore():
        errs = thaw()
        h = end_hidden()  # après thaw : une fenêtre refermée doit redevenir normale si on la rouvre
        errs = errs + h["errors"]
        restore.left_open, restore.converted = h["left_open"], h.get("converted")
        try:
            sw.CommandInProgress = False
        except Exception:
            pass
        try:
            doc = _active_doc()  # le document actif de départ a pu être fermé par le script
            if doc is not None and doc.Visible:
                doc.GraphicsRedraw2()
        except Exception:
            pass
        return errs
    restore.left_open, restore.converted = [], None
    return restore


def _alive(sw, pid):
    """The SolidWorks the script started with still answers: same process, no internal fault known."""
    return pid is not None and _sw_pid(sw) == pid and not sw_fault.current(pid)


def _sw_pid(sw):
    try:
        return int(sw.GetProcessID())
    except Exception:  # noqa: BLE001
        return None


_CLOSE_ONLY = re.compile(r"\s*(result\s*=\s*)?close_own\(\s*((discard\s*=\s*)?(True|False))?\s*\)\s*")


def _restart_error(reason, line=None):
    return {"kind": "restart_needed", "type": "InternalFault", "line": line, "code": None, "signature": None,
            "message": f"SolidWorks had an internal fault: {reason}",
            "hint": "SolidWorks crashed inside a call and caught it; it often dies later. The script was stopped and "
                    "nothing more is saved or run in this SolidWorks. Close what scripts opened with close_own() "
                    "(close_own(discard=True) drops unsaved changes) as the only line of a script, then stop and report "
                    "restart_needed. Never restart it yourself while a document that is not yours is open."}


def _fault(sw, pid, reason):
    """Après un défaut interne : ferme ce que les scripts ont ouvert et qui n'est pas modifié, n'enregistre rien,
    et l'écrit pour le chien de garde et les autres serveurs (restart_needed.json)."""
    sw_fault.record(pid, reason, docs=None)  # d'abord : si SolidWorks meurt ci-dessous, la trace existe
    closed, docs = None, None
    try:
        closed = sw_hidden.close_own(sw, _cast, look=False)
        docs = sw_hidden.describe_docs(sw, _cast)
    except Exception:  # noqa: BLE001
        pass
    sw_fault.record(pid, reason, docs=docs, closed=closed)
    return {"closed": closed, "docs": docs}


# ---------------------------------------------------------------- tâches
# Chaque tâche rend un dict (ok, stdout, error, data, sw, notes) ; _wait_job en fait
# l'enveloppe unique décrite dans swmcp_core.envelope. Une tâche ne lève jamais.
_jobs = {}
_job_ids = itertools.count(1)


def _jobs_file():
    """jobs.json : tâches en cours, lisible par un chien de garde même si le thread COM
    est bloqué (un script figé par une boîte de dialogue ne peut pas être interrompu)."""
    try:
        rows = []
        for jid, j in _jobs.items():
            f = j["fut"]
            rows.append({"job_id": jid, "label": j["label"], "t_start": j["t_wall"],
                         "state": "done" if f.done() else ("running" if f.running() else "queued"),
                         "first_line": j.get("first_line")})
        p = os.path.join(core.data_dir(), "jobs.json")
        with open(p + ".tmp", "w", encoding="utf-8", newline="\n") as fh:
            json.dump({"server_pid": os.getpid(), "t": time.time(), "jobs": rows}, fh)
        os.replace(p + ".tmp", p)
    except Exception:  # noqa: BLE001 - la tenue du fichier ne doit jamais gêner une tâche
        pass


def _safe(fn):
    """Pour les appels texte (sw_api_lookup) : l'erreur complète en texte."""
    def wrapper(*a):
        try:
            return fn(*a)
        except Exception:
            return "ERREUR :\n" + traceback.format_exc()
    return wrapper


def _guard(fn):
    """Corps de tâche : une exception devient un dict d'erreur classée, jamais une levée."""
    def wrapper(*a):
        try:
            return fn(*a)
        except BaseException as e:  # noqa: BLE001 - SystemExit and the like too: what leaves the worker is never answered
            tb = traceback.format_exc()
            err = _restart_error(str(e)) if isinstance(e, sw_fault.InternalFault) else core.classify(type(e).__name__, str(e), tb, signatures=_member_signatures, members=_members)
            if err["kind"] == "script_error":
                err["kind"] = "server_error"
            err["traceback"] = core.short_traceback(tb)
            return {"ok": False, "stdout": "", "error": err}
    return wrapper


def _busy():
    """Tâche en cours d'exécution sur le thread COM, ou None."""
    for jid, j in _jobs.items():
        if j["fut"].running():
            return jid, j
    return None


_TOOL_OF = {"script": "sw_run_script", "sw_tree": "sw_tree", "ping": "sw_ping"}


def _log_call(tool, env, elapsed_s, code=None, helper_names=(), waits=0):
    """Journal des appels (sw_calllog) : jamais d'exception."""
    try:
        sw_calllog.record(tool, env, elapsed_s, code, sw_calllog.helpers_used(code, helper_names) if code else (),
                          waits, sw_guard.readonly())
    except Exception:  # noqa: BLE001
        pass


def _start_job(label, fn, *args, first_line=None, code=None):
    out = io.StringIO()
    jid = next(_job_ids)
    fut = _executor.submit(_guard(fn), *args, out)
    _jobs[jid] = {"fut": fut, "out": out, "t0": time.monotonic(), "t_wall": time.time(), "label": label,
                  "first_line": first_line, "code": code, "waits": 0}
    fut.add_done_callback(lambda _f: _jobs_file())
    _jobs_file()
    return jid


def _tail(text, n=3000):
    return text if len(text) <= n else "…(début coupé)…\n" + text[-n:]


def _finish(jid, job, r):
    """Résultat d'une tâche terminée -> enveloppe (sortie plafonnée, le reste dans un fichier)."""
    stdout = r.get("stdout")
    if stdout is None:
        stdout = job["out"].getvalue()
    capped, cut = core.cap_text(stdout)
    out_file = core.spill(stdout, f"job{jid}") if cut else None
    data = r.get("data")
    if data is not None:
        txt = core.dumps(data)
        if len(txt) > core.max_output_chars():
            out_file = core.spill(txt, f"job{jid}_data")
            data = {"truncated": True, "chars": len(txt), "file": out_file}
    env = core.envelope(r.get("ok", True), capped, r.get("error"), "done", jid,
                        time.monotonic() - job["t0"], data, r.get("sw"), r.get("notes"), out_file, cut)
    _log_call(_TOOL_OF.get(job["label"], job["label"]), env, time.monotonic() - job["t0"], job.get("code"),
              r.get("helper_names") or (), job.get("waits", 0))
    return env


async def _wait_job(jid, wait_s):
    job = _jobs.get(jid)
    if job is None:
        return core.envelope(False, state="unknown_job", job_id=jid, error={
            "kind": "unknown_job", "type": None, "message": f"job {jid} unknown",
            "hint": "Already read (a result is given once), or the server restarted. sw_job_result(0) lists jobs."})
    fut = job["fut"]
    if not fut.done():
        try:
            await asyncio.wait_for(asyncio.shield(asyncio.wrap_future(fut)), timeout=max(0.0, wait_s))
        except (asyncio.TimeoutError, TimeoutError):
            elapsed = time.monotonic() - job["t0"]
            job["waits"] = job.get("waits", 0) + 1
            b = _busy()
            state = "running" if fut.running() else "queued"
            note = (f"still running after {elapsed:.0f} s; SolidWorks keeps going. Call sw_job_result({jid}, "
                    f"wait_s=...) for the rest" if state == "running" else
                    f"queued behind job {b[0] if b else '?'}; call sw_job_result({jid})")
            return core.envelope(True, _tail(job["out"].getvalue()), None, state, jid, elapsed, notes=[note])
    del _jobs[jid]
    _jobs_file()
    return _finish(jid, job, fut.result())


async def _submit(label, fn, *args, wait_s=None, first_line=None, code=None):
    return await _wait_job(_start_job(label, fn, *args, first_line=first_line, code=code),
                           DEFAULT_WAIT_S if wait_s is None else wait_s)


def _jobs_summary():
    now = time.monotonic()
    rows = []
    for jid, j in _jobs.items():
        f = j["fut"]
        rows.append({"job_id": jid, "label": j["label"], "age_s": round(now - j["t0"]),
                     "state": "done_unread" if f.done() else ("running" if f.running() else "queued")})
    return {"ok": True, "jobs": rows}


# ---------------------------------------------------------------- état après un appel
def _sw_state(h=None):
    """Document actif et boîtes de dialogue après un script (jamais d'exception)."""
    st = {}
    try:
        doc = _active_doc()
        st["active_doc"] = doc.GetTitle() if doc is not None else None
        st["active_dirty"] = bool(doc.GetSaveFlag()) if doc is not None else None
        if st["active_dirty"] and sw_version.converted(doc):
            st["active_converted"] = True  # d'une version plus ancienne : « modifié » ne veut pas dire édité
    except Exception:  # noqa: BLE001
        st["active_doc"] = None
    try:
        h = h or _helpers(_get_sw())
        st["dialogs"] = [{"title": d.title, "class": d.cls, "modal": d.modal} for d in h.dialogs()]
    except Exception:  # noqa: BLE001
        st["dialogs"] = None
    return st


# ---------------------------------------------------------------- ping
_DOC_KIND = {1: "part", 2: "assembly", 3: "drawing"}


def _ping(_out=None):
    sw = _get_sw()
    rev = sw.RevisionNumber()
    doc = _active_doc()
    active = None
    if doc is not None:
        active = {"title": doc.GetTitle(), "type": _DOC_KIND.get(doc.GetType(), doc.GetType()),
                  "path": doc.GetPathName() or None, "dirty": bool(doc.GetSaveFlag())}
        if active["dirty"] and sw_version.converted(doc):
            active["converted"] = True
    st = _sw_state()
    nxt, hint = core.ping_next(True, dialogs=st.get("dialogs") or [])
    known = sw_fault.current(_sw_pid(sw))
    if known:
        nxt, hint = "restart_needed", _restart_error(known.get("reason"))["hint"]
    r = {"ok": True, "running": True, "revision": rev, "binding": "early", "active_doc": active,
         "dialogs": st.get("dialogs"), "hidden_open": sw_hidden.enabled(), "autocast": sw_types.enabled(), "default_wait_s": DEFAULT_WAIT_S,
         **sw_guard.status(),
         "next": nxt, "hint": hint}
    if (_state["major"] or MIN_MAJOR) < MIN_MAJOR:
        r["warning"] = f"revision {rev} < {MIN_MAJOR} (SolidWorks 2025): use the sw2017 server for this version"
    return {"ok": True, "stdout": "", "data": r}


# ---------------------------------------------------------------- script
def _run_script(code, fast, autocast, filename, out):
    risk = core.crash_risk(code)
    if risk:
        return {"ok": False, "stdout": "", "error": risk}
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
        "open": sw_guard.guarded_open(),
    }
    ns.update({name: getattr(h, name) for name in h.__all__})
    h.print = _print  # timed() et autres helpers écrivent dans la même sortie
    try:
        h._cad_tools.print = _print  # report(), sweep() : même sortie
    except AttributeError:
        pass
    notes = []
    pid = _sw_pid(sw)
    known = sw_fault.current(pid)
    if known and not _CLOSE_ONLY.fullmatch(code):
        return {"ok": False, "stdout": "", "error": _restart_error(f"{known.get('reason')} (at {known.get('at')})"),
                "sw": _sw_state(h)}
    use_ac = bool(autocast) and not core.late_bound_style(code)
    if autocast and not use_ac:
        notes.append("auto-cast off for this script: it reads a method without parentheses (late-bound style)")
    old_ac = sw_types.set_enabled(use_ac)
    restore = _fast_on(sw) if fast else None
    err = None
    unwatch = sw_fault.watch(None if known else pid, filename)
    try:
        exec(compile(code, filename, "exec"), ns)
    except SystemExit as e:  # sys.exit() and sys.exit(0): the script's own end; a text or another code: it gave up
        if e.code not in (None, 0):
            tb = traceback.format_exc()
            line = core.script_line(tb, filename)
            err = {"kind": "script_exit", "type": "SystemExit", "line": line, "code": core.code_line(code, line) or None,
                   "message": f"the script ended itself with: {e.code}"[:500], "signature": None,
                   "hint": "The script stopped on purpose at this line: what comes after it was not done. To end early without an "
                           "error: sys.exit() without a value, and print what there is to say.",
                   "traceback": core.short_traceback(tb, filename)}
    except (Exception, sw_fault.InternalFault) as e:  # noqa: BLE001
        tb = traceback.format_exc()
        if isinstance(e, sw_fault.InternalFault) or (sw_fault.is_fault(e) and sw_fault.enabled()):
            err = _restart_error(str(e), core.script_line(tb, filename))
        else:
            err = core.classify(type(e).__name__, str(e), tb, code, filename,
                                signatures=_member_signatures, members=_members, alive=lambda: _alive(sw, pid))
        err["traceback"] = core.short_traceback(tb, filename)
    finally:
        fault = unwatch()
        errs = restore() if restore else None
        if errs:
            notes.append("drawing not fully switched back on (the next script tries again): " + "; ".join(errs[:3]))
        left = getattr(restore, "left_open", None)
        if left and not fault:
            notes.append(f"this script left {len(left)} document(s) open: {left[:8]}. Close them when done: "
                         "`with opened(path) as d:`, close_doc(d), or close_own()")
        gone = getattr(restore, "converted", None)
        if gone:
            more = f" and {len(gone) - 20} more" if len(gone) > 20 else ""
            notes.append(f"closed without saving with the assembly or drawing that used them, because only the opening converted them "
                         f"from an older SolidWorks: {gone[:20]}{more} (not checked: {sw_version.NOT_SEEN})")
        sw_types.set_enabled(old_ac)
    if known:  # close_own() seul : la liste pour le chien de garde est refaite
        sw_fault.record(pid, known.get("reason"), docs=sw_hidden.describe_docs(sw, _cast))
    elif fault or (err or {}).get("kind") == "restart_needed":
        reason, line = fault or (err["message"], err["line"])
        err = _restart_error(reason, line)
        err["code"] = core.code_line(code, line) or None
        err["after_fault"] = _fault(sw, pid, reason)
    data = ns.get("result")
    if not isinstance(data, (dict, list, tuple, str, int, float, bool)):
        data = None
    else:
        data = core.jsonable(data)
    return {"ok": err is None, "stdout": out.getvalue(), "error": err, "data": data,
            "sw": _sw_state(h), "notes": notes or None, "helper_names": list(getattr(h, "__all__", ()))}


def _tree(max_components, with_mates, with_refs, detail, out):
    sw = _get_sw()
    h = _helpers(sw)
    restore = _fast_on(sw)
    try:
        res = h.tree(None, max_components, with_mates, with_refs)
    finally:
        restore()
    if detail != "full":
        res = core.tree_summary(res)
    return {"ok": True, "stdout": "", "data": core.jsonable(res)}


# ---------------------------------------------------------------- screenshot
def _screenshot(width: int, height: int, fmt: str = "jpeg", quality: int = 75):
    from PIL import Image as PILImage

    doc = _active_doc()
    if doc is None:
        raise RuntimeError("Aucun document actif.")
    tmp = os.path.join(tempfile.gettempdir(), "swmcp2025_capture.bmp")
    if os.path.exists(tmp):
        os.remove(tmp)
    with sw_hidden.window(doc):  # un document ouvert sans fenêtre en reçoit une pour la photo
        sw_nodraw.thaw_doc(doc, _cast)
        ok = doc.SaveBMP(tmp, width, height)
    if not ok or not os.path.exists(tmp):
        raise RuntimeError("SaveBMP a échoué.")
    buf = io.BytesIO()
    img = PILImage.open(tmp)
    if fmt == "png":
        img.save(buf, format="PNG")
    else:
        img.convert("RGB").save(buf, format="JPEG", quality=int(quality))
    return buf.getvalue(), doc.GetTitle()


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


_sig_cache = {}


def _member_signatures(name, limit=3):
    """Signatures du membre `name` (nom exact) dans toutes les interfaces, pour les joindre
    à une erreur de type ou de nom : l'agent n'a plus besoin d'un sw_api_lookup séparé."""
    if not name:
        return None
    if name in _sig_cache:
        return _sig_cache[name]
    hits = []
    pat = re.compile(r"\b" + re.escape(name) + r"\(")
    for lib in _typelibs().values():
        for i in range(lib.GetTypeInfoCount()):
            ti = lib.GetTypeInfo(i)
            try:
                if ti.GetTypeAttr().typekind == pythoncom.TKIND_ENUM:
                    continue
                if not any(ti.GetNames(ti.GetFuncDesc(k).memid)[0] == name
                           for k in range(ti.GetTypeAttr().cFuncs)):
                    continue
                lines = _describe(ti, name).splitlines()
                own = [ln.strip() for ln in lines[1:] if pat.search(ln)]
                if own:
                    hits.append(lines[0].split(" - ")[0] + ": " + "; ".join(own))
            except Exception:  # noqa: BLE001
                continue
            if len(hits) >= limit:
                break
    res = "\n".join(hits) or None
    _sig_cache[name] = res
    return res


def _members(interface):
    """Noms des membres d'une interface (pour 'noms les plus proches')."""
    ti = _find_typeinfo(interface)
    if ti is None:
        return []
    attr = ti.GetTypeAttr()
    names = {ti.GetNames(ti.GetFuncDesc(k).memid)[0] for k in range(attr.cFuncs)}
    return sorted(names)


def _all_type_names():
    return [lib.GetDocumentation(i)[0] for lib in _typelibs().values() for i in range(lib.GetTypeInfoCount())]


def _api_lookup(interface: str, contains: str):
    if interface:
        ti = _find_typeinfo(interface)
        if ti is None:
            near = difflib.get_close_matches(interface, _all_type_names(), n=5, cutoff=0.6)
            return (f"'{interface}' introuvable." + (f" Noms proches : {', '.join(near)}." if near else "")
                    + f" Chercher par nom : sw_api_lookup('', '{interface}').")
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
def _result(env, raw=False):
    """Enveloppe -> CallToolResult : texte JSON compact, isError quand ok est faux."""
    from mcp_types import CallToolResult, TextContent
    try:
        text = core.render_text(env) if raw else json.dumps(env, ensure_ascii=False, default=str)
    except Exception as e:  # noqa: BLE001 - l'enveloppe elle-même ne lève jamais
        env = {"ok": False, "state": "done", "error": {"kind": "server_error", "message": repr(e)[:300]}}
        text = json.dumps(env)
    return CallToolResult(content=[TextContent(type="text", text=text)], is_error=not env.get("ok", False))


SCRIPT_DOC = """Run Python inside SolidWorks 2025+ (COM, early binding). Returns JSON:
{ok, state, job_id, elapsed_s, stdout, data, error:{kind, line, code, message, hint, signature, traceback},
 sw:{active_doc, active_dirty, dialogs}, notes}. isError is set when ok is false.
Read error.hint first: it names the fix (right API name, signature of the method, helper to use).

Give `code`, or `path` to a .py file (preferred for long scripts: tracebacks name the file).
Set a variable `result = {...}` to return structured data in `data` (rounded, JSON-safe).
stdout is capped (SWMCP_MAX_OUTPUT, 20k chars): the full text goes to `output_file`.

HELPERS FIRST (all preloaded, units in key suffixes: _mm, _mm3, _g, _deg):
  comp(name) / comps(pattern)            exact component lookup, LookupError with closest names
  feature(doc, name) (None if absent), features(doc), ftype(f), mates(asm)  (mates skips folders, lists InPlace)
  dim(doc, "D1@Sketch1")["value_mm"|"value_deg"] / set_dim(doc, name, value_mm=|value_deg=)  rebuild + revert on new errors
  mass(doc_or_comp), bodies(doc_or_comp)
  interference(asm, a, others=None), clearance(asm, a, b), clearances(asm, a)
  sweep(asm, driver, values, measure)    pose / dimension sweep, ALWAYS restored and verified
  part_check, asm_check, inventory, inventory_diff, flat_mill_check, fillet_record / fillet_reapply
  open_doc, opened(path), activate, close_doc, reload(doc), rename(doc, f, new), quiet(), dialogs()
  close_own() closes what scripts opened; show(doc) leaves a document in a window for the user
  save_verified(doc) (only after a backup; never save without the user's agreement), export_step
  A file made in an older SolidWorks reads dirty as soon as it is open. Saving it is REFUSED (error.kind "old_format"):
  the older version could not open it any more. upgrade=True, or `with allow_upgrade():` around a direct save, only
  if the user wants it. save_state(doc) tells conversion from a real edit
  ref = watch_places(asm, names) before an edit, save_watched(asm, names, ref) to save: raises if a named
  part jumped in any configuration (assemblies whose mates have several solutions, e.g. angle mates)
  report(obj) prints one compact JSON line. Sketches: sketch_* (docs/SKETCH_METHOD.md).
Globals: swApp, active_doc(), as_specific(d), cast(obj,"IFeature"), C (swconst), enum_name, VARIANT,
pythoncom, state (dict kept between calls; the namespace itself is fresh each call), json, math, os, re, time.
Auto-cast: members with a fixed `object` return type (FirstFeature, Extension-like getters, GetSurface,
GetComponents, GetBodies2, GetFaces, ...) come back typed; cast() by hand still works.
Methods need parentheses: doc.GetTitle(). ByRef: `out` params are not passed, `inout` are (e.g. 0);
both come back in a tuple: ok, err, warn = doc.Save3(1, 0, 0). API units: m, rad.
fast=True (default): CommandInProgress + no redraw of views and feature trees, also for documents the
script opens or activates (~10x faster), restored at the end. SaveBMP still works.
Files open WITHOUT a window; active_doc() is still the last one opened. activate(d) gives a window until
the script ends. Close what you open: a note lists what is left. error.kind "restart_needed": see its hint, stop.
wait_s: after that the call returns state "running" + job_id; the script goes on; sw_job_result(job_id)
collects it. Default from SWMCP_DEFAULT_WAIT_S (50 s; 290 suits Claude Code). Scripts run one at a time.
Avoid anything that opens a modal dialog. raw=True returns the old plain-text form."""


def _build_server():
    from mcp.server.mcpserver import MCPServer, Image
    from mcp_types import CallToolResult

    mcp = MCPServer("solidworks-2025")

    def _wait(w):
        return DEFAULT_WAIT_S if w is None or w <= 0 else float(w)

    @mcp.tool()
    async def sw_ping() -> CallToolResult:
        """Light check that SolidWorks 2025+ answers. JSON: {ok, running, revision, active_doc:{title,
        type, path, dirty, converted}, dialogs, next, hint}. converted (only when true): made in an older
        SolidWorks, dirty for that reason; saving it would upgrade the file. `next` is one of ok | busy_wait | dialog_open |
        restart_needed | sw_not_running: do what `hint` says. Answers at once while a job holds SolidWorks."""
        b = _busy()
        if b:
            jid, j = b
            busy = {"job_id": jid, "label": j["label"], "age_s": round(time.monotonic() - j["t0"])}
            nxt, hint = core.ping_next(True, busy=busy)
            return _result({"ok": True, "running": True, "busy": busy, "next": nxt, "hint": hint})
        env = await _submit("ping", _ping, wait_s=20)
        if env.get("state") != "done":
            return _result({"ok": True, "running": True, "next": "busy_wait", "job_id": env.get("job_id"),
                            "hint": f"SolidWorks did not answer within 20 s; sw_job_result({env.get('job_id')})"})
        if env.get("data") is None and env.get("error"):
            nxt, hint = core.ping_next(False, error_kind=env["error"].get("kind"))
            return _result({"ok": False, "running": False, "next": nxt, "hint": hint, "error": env["error"]})
        return _result(env["data"] if env.get("data") else env)

    @mcp.tool(description=SCRIPT_DOC)
    async def sw_run_script(code: str = "", path: str = "", fast: bool = True, wait_s: float = 0,
                            raw: bool = False, autocast: bool = True) -> CallToolResult:
        filename = "<sw_script>"

        def _refuse(kind, message, hint):
            env = core.envelope(False, error={"kind": kind, "message": message, "hint": hint})
            _log_call("sw_run_script", env, 0, code or None)
            return _result(env, raw)
        if path and code:
            return _refuse("bad_arguments", "both code and path", "give code or path, not both")
        if path:
            try:
                code, filename = core.read_script(path)
            except Exception as e:  # noqa: BLE001
                return _refuse("file_not_found", str(e), "give an absolute path to a .py file")
        if not code.strip():
            return _refuse("bad_arguments", "empty script", "give code or path")
        first = next((ln.strip() for ln in code.splitlines() if ln.strip()), "")[:120]
        env = await _submit("script", _run_script, code, fast, autocast, filename,
                            wait_s=_wait(wait_s), first_line=first, code=code)
        return _result(env, raw)

    @mcp.tool()
    async def sw_job_result(job_id: int = 0, wait_s: float = 0, raw: bool = False) -> CallToolResult:
        """Result of a job that outlived wait_s (sw_run_script or sw_tree): same JSON as sw_run_script.
        Waits up to wait_s (default SWMCP_DEFAULT_WAIT_S). job_id=0 lists running / unread jobs.
        A result is given once."""
        if not job_id:
            return _result(_jobs_summary())
        return _result(await _wait_job(job_id, _wait(wait_s)), raw)

    @mcp.tool()
    async def sw_tree(detail: str = "summary", max_components: int = 500, with_mates: bool = True,
                      with_refs: bool = True, wait_s: float = 0) -> CallToolResult:
        """Audit of the active document in one call, JSON in `data`.
        detail="summary" (default): counts plus only what needs attention (What's Wrong, features or
        mates in error, components not fully defined, broken references).
        detail="full": every component (path, config, state, fixed, flexible, constraint status),
        every mate with its entities and error, part features, drawing sheets and views."""
        env = await _submit("sw_tree", _tree, max_components, with_mates, with_refs, detail,
                            wait_s=_wait(wait_s))
        return _result(env)

    @mcp.tool()
    async def sw_screenshot(max_side: int = 1000, width: int = 0, height: int = 0,
                            format: str = "jpeg", quality: int = 75) -> Image:
        """Picture of the active document window (SaveBMP), JPEG 1000 px wide by default (cheaper than
        the old 1600x1000 PNG). width/height override max_side; format="png" for exact colours.
        Change the view in SolidWorks before, not in a fast=True script (hang risk)."""
        b = _busy()
        if b:
            raise RuntimeError(f"SolidWorks busy with job {b[0]}: call sw_job_result({b[0]}) first.")
        w = int(width) if width else int(max_side)
        hh = int(height) if height else int(round(w * 0.625))
        fmt = "png" if str(format).lower() == "png" else "jpeg"
        loop = asyncio.get_running_loop()
        t0 = time.monotonic()
        try:
            data, _title = await loop.run_in_executor(_executor, _screenshot, w, hh, fmt, quality)
        except Exception as e:  # noqa: BLE001
            _log_call("sw_screenshot", core.envelope(False, error={"kind": "screenshot_failed", "type": type(e).__name__,
                                                                    "message": str(e)}), time.monotonic() - t0)
            raise
        _log_call("sw_screenshot", {"ok": True, "sw": {"active_doc": _title}}, time.monotonic() - t0)
        return Image(data=data, format=fmt)

    @mcp.tool()
    async def sw_api_lookup(interface: str = "", contains: str = "") -> str:
        """Lit l'API SolidWorks réellement installée (sldworks.tlb + swconst.tlb).
        Fonctionne même pendant qu'une tâche occupe SolidWorks.

        - interface="IModelDocExtension"           : toutes les méthodes/propriétés avec signatures
        - interface="IModelDocExtension", contains="Save" : seulement les membres contenant "Save"
        - interface="swDocumentTypes_e"           : valeurs d'une énumération
        - interface="", contains="Explode"        : noms d'interfaces/énumérations contenant "Explode"
        Paramètres `out` : ne pas les passer. `inout` : passer une valeur (ex. 0).
        Les deux reviennent dans le tuple de retour en Python.
        Une erreur de sw_run_script joint déjà la signature de la méthode en cause (error.signature)."""
        loop = asyncio.get_running_loop()
        t0 = time.monotonic()
        text = await loop.run_in_executor(_lookup_executor, _safe(_api_lookup), interface, contains)
        _log_call("sw_api_lookup", {"ok": not str(text).startswith("ERREUR :")}, time.monotonic() - t0)
        return text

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
