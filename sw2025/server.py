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
  - sw_screenshot  : capture de la vue du document actif (PNG)
  - sw_api_lookup  : signatures d'une interface / valeurs d'une énumération

Tous les appels COM passent par un seul thread dédié (COM initialisé une fois).
"""

import asyncio
import io
import os
import sys
import tempfile
import traceback
import winreg
from concurrent.futures import ThreadPoolExecutor

import pythoncom
import win32com.client
from win32com.client import gencache

MIN_MAJOR = 33  # SolidWorks 2025 = révision 33.x
LIBID_SLDWORKS = "{83A33D31-27C5-11CE-BFD4-00400513BB57}"
LIBID_SWCONST = "{4687F359-55D0-4CD3-B6CF-2EB42C11F989}"

_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize)
_state = {"swApp": None, "mod": None, "tlbs": {}, "major": None, "vars": {}}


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
    _state["tlbs"] = {
        "sldworks": pythoncom.LoadRegTypeLib(LIBID_SLDWORKS, ma, mi, 0),
        "swconst": pythoncom.LoadRegTypeLib(LIBID_SWCONST, cma, cmi, 0),
    }
    _state["mod"] = mod
    return mod


def _cast(obj, name):
    """Convertit un objet COM vers l'interface typée `name` (ex. "IPartDoc").
    Équivalent de (PartDoc)swModel en C#. Renvoie None si obj est None."""
    if obj is None:
        return None
    mod = _state["mod"] or _load_typelibs()
    cls = getattr(mod, name, None)
    if cls is None or not hasattr(cls, "CLSID"):
        raise AttributeError(f"Interface inconnue dans sldworks.tlb : {name}")
    disp = obj._oleobj_ if hasattr(obj, "_oleobj_") else obj
    try:
        return cls(disp.QueryInterface(cls.CLSID, pythoncom.IID_IDispatch))
    except pythoncom.com_error as e:
        raise TypeError(f"L'objet ne supporte pas {name} ({e.args[1]})") from None


def _g(obj, name):
    """Compatibilité sw2017 : lit une propriété ou appelle une méthode sans argument."""
    v = getattr(obj, name)
    return v() if callable(v) else v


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


async def _run(fn, *args):
    loop = asyncio.get_running_loop()
    return await loop.run_in_executor(_executor, fn, *args)


def _safe(fn):
    """Renvoie l'erreur complète en texte au lieu d'un message générique."""
    def wrapper(*a):
        try:
            return fn(*a)
        except Exception:
            return "ERREUR :\n" + traceback.format_exc()
    return wrapper


# ---------------------------------------------------------------- ping
def _ping():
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
def _run_script(code: str):
    sw = _get_sw()
    out = io.StringIO()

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
        "win32com": win32com,
        "pythoncom": pythoncom,
        "VARIANT": win32com.client.VARIANT,
        "state": _state["vars"],
        "g": _g,
        "print": _print,
    }
    try:
        exec(compile(code, "<sw_script>", "exec"), ns)
    except Exception:
        out.write("\n--- ERREUR ---\n" + traceback.format_exc())
    return out.getvalue() or "(script terminé, aucune sortie)"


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
_PARAMFLAG_FOUT = 2
_PARAMFLAG_FOPT = 16


def _type_name(ti, tdesc):
    if isinstance(tdesc, int):
        return _VT.get(tdesc, f"VT{tdesc}")
    vt, inner = tdesc[0], tdesc[1] if len(tdesc) > 1 else None
    if vt == pythoncom.VT_PTR:
        return _type_name(ti, inner) + "*"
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
    for lib in _state["tlbs"].values():
        for i in range(lib.GetTypeInfoCount()):
            if lib.GetDocumentation(i)[0].lower() == low:
                return lib.GetTypeInfo(i)
    return None


def _describe(ti, contains):
    attr = ti.GetTypeAttr()
    name, doc = ti.GetDocumentation(-1)[:2]
    lines = [f"{name}" + (f" — {doc}" if doc else "")]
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
            if flags & _PARAMFLAG_FOUT:
                p = "out " + p
            if flags & _PARAMFLAG_FOPT:
                p = "[opt] " + p
            params.append(p)
        ret = _type_name(ti, fd.rettype)
        hidden = " (obsolète/caché)" if fd.wFuncFlags & pythoncom.FUNCFLAG_FHIDDEN else ""
        lines.append(f"  {kinds.get(fd.invkind, '')}{ret} {fname}({', '.join(params)}){hidden}")
    return "\n".join(lines)


def _api_lookup(interface: str, contains: str):
    _get_sw()
    if interface:
        ti = _find_typeinfo(interface)
        if ti is None:
            return f"'{interface}' introuvable. Appeler sw_api_lookup('', '{interface}') pour chercher par nom."
        return _describe(ti, contains)
    if not contains:
        return "Donner une interface (ex. 'IModelDocExtension') ou un texte à chercher dans les noms."
    hits = []
    low = contains.lower()
    for libname, lib in _state["tlbs"].items():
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
        À appeler avant tout travail."""
        return await _run(_safe(_ping))

    @mcp.tool()
    async def sw_run_script(code: str) -> str:
        """Exécute du code Python dans le contexte SolidWorks 2025+ (API COM, liaison anticipée).

        Variables disponibles dans le script :
          swApp          : ISldWorks typé, connecté à la session ouverte
          active_doc()   : document actif typé IModelDoc2 (ou None)
          as_specific(d) : d typé IPartDoc / IAssemblyDoc / IDrawingDoc selon son genre
          cast(obj, "IFeature") : conversion vers une interface typée (comme un cast C#).
                           Les méthodes renvoyant `object` donnent un objet non typé :
                           le caster avant usage, ex. cast(doc.Extension, "IModelDocExtension")
          C              : constantes swconst (C.swDocPART, C.swSaveAsCurrentVersion...)
          sw             : module des enveloppes sldworks (classes I*)
          VARIANT, pythoncom : paramètres typés / tableaux (ex. VARIANT(pythoncom.VT_ARRAY|pythoncom.VT_R8, [...]))
          state          : dict persistant entre deux appels
          g(obj, nom)    : compatibilité sw2017 (inutile avec les objets typés)
        Les méthodes s'appellent avec des parenthèses : doc.GetTitle(). Les paramètres ByRef
        (out) ne se passent pas : ils reviennent dans un tuple (retour, sortie1, ...).
        Vérifier une signature avec sw_api_lookup avant de l'utiliser.
        Le code s'exécute au niveau module. Utiliser print() pour renvoyer des résultats.
        Éviter tout ce qui ouvre une boîte de dialogue modale.
        Ne pas enregistrer de document sans accord de l'utilisateur.
        """
        return await _run(_safe(_run_script), code)

    @mcp.tool()
    async def sw_screenshot(width: int = 1600, height: int = 1000) -> Image:
        """Capture PNG de la fenêtre du document actif (pièce, assemblage ou mise en plan)."""
        data = await _run(_screenshot, width, height)
        return Image(data=data, format="png")

    @mcp.tool()
    async def sw_api_lookup(interface: str = "", contains: str = "") -> str:
        """Lit l'API SolidWorks réellement installée (sldworks.tlb + swconst.tlb).

        - interface="IModelDocExtension"           : toutes les méthodes/propriétés avec signatures
        - interface="IModelDocExtension", contains="Save" : seulement les membres contenant "Save"
        - interface="swDocumentTypes_e"           : valeurs d'une énumération
        - interface="", contains="Explode"        : noms d'interfaces/énumérations contenant "Explode"
        Les paramètres marqués `out` reviennent dans le tuple de retour en Python."""
        return await _run(_safe(_api_lookup), interface, contains)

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
