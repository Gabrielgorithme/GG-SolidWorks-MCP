"""Génère manifest.json et solidworks.mcpb pour Claude Desktop.

À lancer depuis ce dossier avec le Python du venv (install.bat le fait déjà) :
    .venv\\Scripts\\python.exe build_mcpb.py

Le manifest utilise des chemins absolus vers le python.exe du venv et vers
server.py de CE dossier : le fichier .mcpb est donc propre à la machine où il
a été généré (ne pas le partager tel quel).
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
    "name": "solidworks",
    "display_name": "SolidWorks",
    "version": "1.1.0",
    "description": "Pilotage de SolidWorks via l'API COM (script Python, ping, capture).",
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

out = os.path.join(here, "solidworks.mcpb")
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    z.write(manifest_path, "manifest.json")
    z.write(server, "server.py")
    z.write(os.path.join(here, "sw_helpers.py"), "sw_helpers.py")
    for extra in ("eclate_lib.py", "eclate_auto.py", "eclate_config.py", "eclate_config.example.py"):   # bibliothèques éclatés, chargées par le serveur
        if os.path.isfile(os.path.join(here, extra)):
            z.write(os.path.join(here, extra), extra)

print("Généré :", out)
print("Installation : Claude Desktop > Paramètres > Extensions > Paramètres avancés >")
print("  section Extension Developer > Install Extension… > choisir solidworks.mcpb")
