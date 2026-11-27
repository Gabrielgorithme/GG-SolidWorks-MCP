"""Alternative : ajoute le serveur 'solidworks' à claude_desktop_config.json (avec sauvegarde).

Ne sert que si ta version de Claude Desktop lit ce fichier. Sur le poste de
développement (Claude Desktop installé en MSIX), il était ignoré : utiliser
l'extension .mcpb générée par build_mcpb.py (voir README.md).
"""
import glob
import json
import os
import shutil
import sys
import time

here = os.path.dirname(os.path.abspath(__file__))
python_exe = os.path.join(here, ".venv", "Scripts", "python.exe")
server = os.path.join(here, "server.py")

candidates = [os.path.join(os.environ["APPDATA"], "Claude")]
candidates += glob.glob(os.path.join(os.environ["LOCALAPPDATA"], "Packages", "Claude_*",
                                     "LocalCache", "Roaming", "Claude"))
dirs = [d for d in candidates if os.path.isdir(d)] or [candidates[0]]

for d in dirs:
    os.makedirs(d, exist_ok=True)
    cfg_path = os.path.join(d, "claude_desktop_config.json")
    cfg = {}
    if os.path.exists(cfg_path):
        with open(cfg_path, encoding="utf-8") as f:
            txt = f.read().strip()
        cfg = json.loads(txt) if txt else {}
        backup = cfg_path + time.strftime(".backup-%Y%m%d-%H%M%S")
        shutil.copy2(cfg_path, backup)
        print("Sauvegarde :", backup)
    cfg.setdefault("mcpServers", {})["solidworks"] = {"command": python_exe, "args": [server]}
    with open(cfg_path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)
    print("Config mise à jour :", cfg_path)
    print("Serveurs déclarés :", ", ".join(cfg["mcpServers"].keys()))
