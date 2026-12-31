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

Seule l'écriture des appels COM diffère : objets typés en 2025 et suivantes, liaison tardive en 2017.

Installation : voir le README du dossier choisi.

L'état du dépôt avant la séparation est marqué par le tag `sw2017-v1`.

## Skills Claude

Le dossier [`skills/`](skills/) contient les skills qui apprennent à Claude à se servir de ces serveurs (un dossier par skill, avec son `SKILL.md`). Ils s'ajoutent comme skills dans Claude (dossier zippé ou import du `SKILL.md`).

| Skill | Version | Usage |
|---|---|---|
| [`solidworks-eclate-nomenclature-erp`](skills/solidworks-eclate-nomenclature-erp/SKILL.md) | sw2017 | Mise en plan éclatée d'un luminaire : vue éclatée, nomenclature aux codes ERP, bulles (chemin rapide `eclate()`) |
| [`solidworks-2017-plan-fabrication`](skills/solidworks-2017-plan-fabrication/SKILL.md) | sw2017 | Plan de fabrication d'une pièce pour un sous-traitant : vues, coupes, cotation |
| [`solidworks-2025-mcp`](skills/solidworks-2025-mcp/SKILL.md) | sw2025 | Travailler dans SolidWorks 2025 et suivantes : vérifications, pièges de l'API, contraintes, déplacement de fichiers |
| [`solidworks-rehearse-replay`](skills/solidworks-rehearse-replay/SKILL.md) | sw2025 | Mettre au point une modification sur des copies (second PC), puis la rejouer une fois à l'identique sur les vrais fichiers |

Les skills sont génériques : chemins, codes article et conventions d'entreprise sont dans `sw2017/eclate_config.py` (local, hors git).

## Sécurité

`sw_run_script` exécute du code arbitraire avec les droits de ta session, comme une macro lancée à la main. Serveurs locaux (stdio) uniquement : ne pas les exposer sur un réseau.

## Licence

MIT, voir [LICENSE](LICENSE). Libre d'utilisation, de copie et de modification.
