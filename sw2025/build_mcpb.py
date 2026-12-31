"""Génère manifest.json et solidworks-2025.mcpb pour Claude Desktop.

À lancer depuis ce dossier avec le Python du venv (install.bat le fait déjà) :
    .venv\\Scripts\\python.exe build_mcpb.py

Le manifest utilise des chemins absolus vers le python.exe du venv et vers
server.py de CE dossier : le fichier .mcpb est donc propre à la machine où il
a été généré (ne pas le partager tel quel).

Nom de l'extension : "SolidWorks 2025", distinct de l'extension sw2017
("SolidWorks"), pour que les deux puissent être installées côte à côte.
"""
import json
import os
import zipfile

here = os.path.dirname(os.path.abspath(__file__))
python_exe = os.path.join(here, ".venv", "Scripts", "python.exe")
server = os.path.join(here, "server.py")

if not os.path.isfile(python_exe):
    raise SystemExit("python.exe du venv introuvable : lance d'abord install.bat")

manifest = {
    "manifest_version": "0.3",
    "name": "solidworks-2025",
    "display_name": "SolidWorks 2025",
    "version": "3.0.0",
    "description": "Pilotage de SolidWorks 2025+ via l'API COM en liaison anticipée "
                   "(script Python, ping, capture, recherche dans l'API).",
    "author": {"name": "Gabrielgorithme"},
    "server": {
        "type": "python",
        "entry_point": "server.py",
        "mcp_config": {"command": python_exe, "args": [server]},
    },
    "tools": [
        {"name": "sw_ping", "description": "Vérifie que SolidWorks répond"},
        {"name": "sw_run_script", "description": "Exécute un script Python sur l'API SolidWorks"},
        {"name": "sw_screenshot", "description": "Capture de la vue active"},
        {"name": "sw_job_result", "description": "Résultat d'un script passé en tâche de fond"},
        {"name": "sw_tree", "description": "Audit du document actif en un appel (JSON)"},
        {"name": "sw_api_lookup", "description": "Signatures de l'API SolidWorks installée"},
    ],
}

manifest_path = os.path.join(here, "manifest.json")
with open(manifest_path, "w", encoding="utf-8") as f:
    json.dump(manifest, f, indent=2, ensure_ascii=False)

out = os.path.join(here, "solidworks-2025.mcpb")
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.write(manifest_path, "manifest.json")
    z.write(server, "server.py")
    for mod in ("sw_helpers.py", "cad_tools.py", "sketch_intent.py", "swmcp_core.py", "sw_types.py", "sw_guard.py", "sw_nodraw.py", "sw_hidden.py", "sw_fault.py", "sw_version.py", "sw_calllog.py"):
        z.write(os.path.join(here, mod), mod)

print("Généré :", out)
print("Installation : Claude Desktop > Paramètres > Extensions > Paramètres avancés >")
print("  section Extension Developer > Install Extension… > choisir solidworks-2025.mcpb")
