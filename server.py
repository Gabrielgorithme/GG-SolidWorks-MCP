"""
SolidWorks MCP - serveur minimal pour SolidWorks 2017 (API COM via pywin32).

Outils :
  - sw_ping        : vérifie que SolidWorks répond (appel léger)
  - sw_run_script  : exécute du Python avec `swApp` (ISldWorks) déjà connecté
  - sw_screenshot  : capture de la vue du document actif (PNG)

Tous les appels COM passent par un seul thread dédié (COM initialisé une fois),
ce qui évite les problèmes d'appartement COM entre appels successifs.
"""

import asyncio
import io
import os
import tempfile
import traceback
from concurrent.futures import ThreadPoolExecutor

import pythoncom
import win32com.client
from mcp.server.mcpserver import MCPServer, Image

mcp = MCPServer("solidworks")

_executor = ThreadPoolExecutor(max_workers=1, initializer=pythoncom.CoInitialize)
_state = {"swApp": None, "vars": {}}  # vars : espace persistant entre scripts


def _g(obj, name):
    """Lit une propriété/méthode sans argument (pywin32 en liaison tardive
    expose parfois une méthode comme propriété)."""
    v = getattr(obj, name)
    return v() if callable(v) else v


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
        sw = win32com.client.GetActiveObject("SldWorks.Application")
    except Exception as e:
        raise RuntimeError(
            "SolidWorks introuvable dans la table des objets COM actifs (" + repr(e) + "). "
            "SolidWorks est-il ouvert ? S'il tourne en administrateur et pas Claude Desktop "
            "(ou l'inverse), Windows les isole l'un de l'autre."
        )
    _state["swApp"] = sw
    return sw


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
    rev = _g(sw, "RevisionNumber")
    doc = sw.ActiveDoc
    if doc is None:
        active = "aucun document actif"
    else:
        types = {1: "pièce", 2: "assemblage", 3: "mise en plan"}
        t = _g(doc, "GetType")
        active = f"{_g(doc, 'GetTitle')} ({types.get(t, t)}) - {_g(doc, 'GetPathName')}"
    return f"SolidWorks {rev} répond. Document actif : {active}"


@mcp.tool()
async def sw_ping() -> str:
    """Appel léger : vérifie que SolidWorks répond et donne le document actif.
    À appeler avant tout travail."""
    return await _run(_safe(_ping))


# ---------------------------------------------------------------- script
def _run_script(code: str):
    sw = _get_sw()
    out = io.StringIO()

    def _print(*a, sep=" ", end="\n", **_k):
        out.write(sep.join(str(x) for x in a) + end)

    ns = {
        "__name__": "__swmcp__",
        "swApp": sw,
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


@mcp.tool()
async def sw_run_script(code: str) -> str:
    """Exécute du code Python dans le contexte SolidWorks (API COM, SolidWorks 2017).

    Variables disponibles dans le script :
      swApp     : objet ISldWorks connecté à la session ouverte
      VARIANT   : win32com.client.VARIANT (pour les paramètres ByRef / tableaux typés)
      pythoncom : pour les types VT_* (ex. pythoncom.VT_BYREF | pythoncom.VT_I4)
      state     : dict persistant entre deux appels (garder des références, résultats...)
      g(obj, nom): lit une propriété/méthode sans argument (pywin32 expose parfois
                  une méthode comme propriété : g(doc, 'GetTitle'))
    Le code s'exécute au niveau module (pas de fonction run obligatoire).
    Utiliser print() pour renvoyer des résultats. Les exceptions sont renvoyées
    avec leur traceback. Éviter tout ce qui ouvre une boîte de dialogue modale.
    Ne pas enregistrer de document sans accord de l'utilisateur.
    """
    return await _run(_safe(_run_script), code)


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


@mcp.tool()
async def sw_screenshot(width: int = 1600, height: int = 1000) -> Image:
    """Capture PNG de la fenêtre du document actif (pièce, assemblage ou mise en plan)."""
    data = await _run(_screenshot, width, height)
    return Image(data=data, format="png")


if __name__ == "__main__":
    mcp.run()  # transport stdio
