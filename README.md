# GG-SolidWorks-MCP

Serveurs MCP pour piloter SolidWorks depuis Claude Desktop, par l'API COM de Windows (pywin32).

Principe commun : au lieu d'un catalogue d'outils figés, un outil exécute du Python avec SolidWorks déjà connecté. Claude écrit lui-même les appels d'API nécessaires (vue éclatée, mise en plan, nomenclature, propriétés personnalisées…).

## Quelle version ?

| Dossier | SolidWorks | Liaison COM | Extension Claude Desktop |
|---|---|---|---|
| [`sw2017/`](sw2017/README.md) | 2017 (et versions proches) | tardive (late binding) | `SolidWorks` |
| [`sw2025/`](sw2025/README.md) | 2025 et suivantes | anticipée (early binding, `sldworks.tlb`) | `SolidWorks 2025` |

Chaque dossier est autonome : son propre `server.py`, son `install.bat` et son `.venv`. Les deux extensions ont des noms différents et peuvent être installées côte à côte. Les outils communs (`sw_ping`, `sw_run_script`, `sw_screenshot`) gardent le même nom dans les deux versions.

Installation : voir le README du dossier choisi.

L'état du dépôt avant la séparation est marqué par le tag `sw2017-v1`.

## Sécurité

`sw_run_script` exécute du code arbitraire avec les droits de ta session, comme une macro lancée à la main. Serveurs locaux (stdio) uniquement : ne pas les exposer sur un réseau.

## Licence

MIT, voir [LICENSE](LICENSE). Libre d'utilisation, de copie et de modification.
