# GG-SolidWorks-MCP

Serveurs MCP pour piloter SolidWorks depuis Claude Desktop, par l'API COM de Windows (pywin32).

Principe commun : au lieu d'un catalogue d'outils figés, un outil exécute du Python avec SolidWorks déjà connecté. Claude écrit lui-même les appels d'API nécessaires (vue éclatée, mise en plan, nomenclature, propriétés personnalisées…).

## Quelle version ?

| Dossier | SolidWorks | Liaison COM | Extension Claude Desktop |
|---|---|---|---|
| [`sw2017/`](sw2017/README.md) | 2017 (et versions proches) | tardive (late binding) | `SolidWorks` |
| [`sw2025/`](sw2025/README.md) | 2025 et suivantes | anticipée (early binding, `sldworks.tlb`) | `SolidWorks 2025` |

Chaque dossier est autonome : son propre `server.py`, son `sw_helpers.py`, son `install.bat` et son `.venv`. Les deux extensions ont des noms différents et peuvent être installées côte à côte.

Les deux versions ont les mêmes outils et les mêmes fonctions utilitaires dans les scripts :

- `sw_ping`, `sw_run_script`, `sw_job_result`, `sw_tree`, `sw_screenshot`, `sw_api_lookup` ;
- un mode fast (`CommandInProgress`, environ 18 à 27 fois plus rapide hors processus) ;
- des tâches de fond pour les scripts longs.

Seule l'écriture des appels COM diffère : objets typés en 2025, liaison tardive en 2017.

Installation : voir le README du dossier choisi.

L'état du dépôt avant la séparation est marqué par le tag `sw2017-v1`.

## Sécurité

`sw_run_script` exécute du code arbitraire avec les droits de ta session, comme une macro lancée à la main. Serveurs locaux (stdio) uniquement : ne pas les exposer sur un réseau.

## Licence

MIT, voir [LICENSE](LICENSE). Libre d'utilisation, de copie et de modification.
