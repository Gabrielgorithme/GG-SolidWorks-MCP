# sw2017 : serveur MCP pour SolidWorks 2017

Serveur MCP pour piloter **SolidWorks 2017** (et probablement les versions proches) depuis Claude Desktop, par l'API COM de Windows (pywin32, liaison tardive). Pour SolidWorks 2025 et plus, voir [sw2025](../sw2025/README.md).

Principe : au lieu d'un catalogue d'outils figés, un outil qui exécute du Python avec SolidWorks déjà connecté. Claude écrit lui-même les appels d'API nécessaires (vue éclatée, mise en plan, nomenclature, propriétés personnalisées…), comme avec un outil « script » dans Fusion.

## Outils

| Outil | Rôle |
|---|---|
| `sw_ping` | Appel léger : vérifie que SolidWorks répond et donne le document actif. Répond tout de suite si une tâche occupe SolidWorks. |
| `sw_run_script(code, fast=True, wait_s=50)` | Exécute du Python au niveau module (variables et fonctions ci-dessous). Les erreurs reviennent avec leur traceback. |
| `sw_job_result(job_id, wait_s=50)` | Suite d'un script passé en tâche de fond. `job_id=0` liste les tâches. |
| `sw_tree(max_components=500, with_mates, with_refs)` | Audit du document actif en un appel (JSON). |
| `sw_screenshot(width, height)` | Capture PNG du document actif (`SaveBMP`). |
| `sw_api_lookup(interface, contains)` | Lit `sldworks.tlb` / `swconst.tlb` installés : signatures exactes de l'API 2017, valeurs des énumérations. Fonctionne même pendant une tâche. |

Le serveur se connecte au SolidWorks **déjà ouvert** (`GetActiveObject`) et n'en lance jamais un. Tous les appels COM passent par un thread unique.

L'extension garde le nom `SolidWorks` : les skills qui appellent `…SolidWorks__sw_run_script` continuent de fonctionner.

## Vitesse : mode fast

Par défaut, chaque script tourne avec `swApp.CommandInProgress = True` et le rafraîchissement graphique de la vue active coupé. Les deux sont rétablis dans un `finally`, même si le script plante. Passer `fast=False` si le script doit voir l'écran se mettre à jour.

Mesure faite avec ce serveur en liaison tardive sur SolidWorks 2025 (pas de SolidWorks 2017 disponible pour le test), sur un balayage des faces d'un assemblage : **63 ms → 2,3 ms par face**.

## Tâches de fond

Si un script dépasse `wait_s` secondes (50 par défaut), l'appel rend la main avec un numéro de tâche et la sortie partielle, au lieu de dépasser le délai du pont Claude ↔ PC (80 à 140 s). Avant, ce dépassement redémarrait le serveur et effaçait `state`. Le script continue, et `sw_job_result(id)` donne la suite. Les scripts passent l'un après l'autre.

## Variables et fonctions dans `sw_run_script`

| Nom | Contenu |
|---|---|
| `swApp` | objet `ISldWorks` (liaison tardive) connecté à la session ouverte |
| `g(obj, "Nom")` | lit une propriété ou appelle une méthode sans argument |
| `call(obj, "Methode", *args)` | force un appel de méthode (voir particularités) |
| `Nothing` | à passer à la place de `None` quand l'API attend un objet |
| `VARIANT`, `pythoncom` | paramètres ByRef et tableaux typés |
| `enum_name("swMateType_e", 1)` | nom d'une valeur d'énumération |
| `state` | dict persistant entre deux appels (et entre tâches) |
| `json`, `print()` | sérialisation, sortie |

Fonctions utilitaires préchargées ([sw_helpers.py](sw_helpers.py), aussi accessibles via `h.`). Ce sont les mêmes noms que dans sw2025 :

`docs()`, `components(asm=None, top_only=False)`, `find_component(cle)`, `find_components(cle)`, `comp_doc(comp)`, `features(doc=None, sub=False)`, `mates(asm=None)`, `whats_wrong(doc=None)`, `external_refs(doc=None)`, `world_point(comp, xyz)`, `world_vector(comp, v)`, `cylinders(comp)`, `coaxial(comp_a, comp_b, tol=1e-5)`, `snapshot_positions()`, `compare_positions(avant, apres)`, `save_dirty(dry_run=False)` (seulement avec l'accord de l'utilisateur), `timed("label")`, `tree(doc=None)`.

Voir le [README sw2025](../sw2025/README.md#variables-et-fonctions-dans-sw_run_script) pour le détail de chaque fonction. Le module est rechargé automatiquement quand `sw_helpers.py` change.

## Éclatés : vue éclatée + nomenclature ERP (`eclate_lib.py`, `eclate_auto.py`)

Chemin rapide « assemblage ouvert -> plan éclaté avec nomenclature aux codes ERP » pour des luminaires de type spot. Les deux modules sont chargés dans chaque `sw_run_script` (et rechargés s'ils changent) :

- `eclate(csv=r"<dossier ou .csv>")` : enchaîne read, match, explode, view, drawing, bom, place, balloons, top, note, save à partir de l'export BOM de l'ERP ;
- reprise : `eclate(start="<étape>", answers={...})`, `ec_redo(...)`, `ec_cell(...)` ;
- briques de `eclate_lib` : `read_x3`, `asm_components`, `set_cfg_props`, `exclude`, `fix_sheet`, `new_bom`, `fill_bom`, `balloons`, `rename_drawing`… ; modules accessibles par `L` (eclate_lib) et `EA` (eclate_auto).

Le rapport sépare « A REVOIR » (écrit en note sur le plan) et « ATTENTION » (pour l'utilisateur).

**Configuration** : tout ce qui est propre à une entreprise (chemins des modèles et de l'export ERP, auteur du cartouche, noms de gamme, préfixes des codes article, références fournisseurs, familles d'optiques) est dans `eclate_config.py`, à côté de `server.py`. Ce fichier n'est pas versionné : copier [`eclate_config.example.py`](eclate_config.example.py) en `eclate_config.py` et le remplir. Sans lui, l'exemple est chargé et les chemins fictifs échouent.

Pour une copie partagée des modules sur un autre dossier (lecteur réseau), le lister dans la variable d'environnement `SW_ECLATE_DIRS` (séparateur `;`) ; ce dossier doit contenir son propre `eclate_config.py`.

## Installation (Windows)

Prérequis : SolidWorks installé, Python 3.12 (lanceur `py`), Claude Desktop.

1. Clone ou copie ce dépôt sur un disque **local** (pas un lecteur réseau).
2. Double-clique `sw2017\install.bat` : il crée `.venv`, installe `mcp>=2,<3`, `pywin32` et `pillow`, puis génère `solidworks.mcpb`.
3. Dans Claude Desktop : Paramètres > Extensions > Paramètres avancés > section *Extension Developer* > *Install Extension…* > choisir `solidworks.mcpb`. (L'emplacement exact du menu varie selon la version de l'application.)
4. Ouvre SolidWorks, puis demande à Claude de tester la connexion (`sw_ping`).

Modifier `server.py` ne demande pas de réinstaller l'extension (elle pointe sur le fichier du dossier) : redémarrer Claude Desktop depuis l'icône de la barre des tâches suffit. Modifier `sw_helpers.py` ne demande même pas de redémarrage.

`register.py` est une alternative qui écrit dans `claude_desktop_config.json`. Sur le poste de développement (Claude Desktop installé en MSIX), ce fichier était ignoré : seule l'extension `.mcpb` a fonctionné.

## Particularités connues (liaison tardive)

- **Méthodes sans argument** : pywin32 les expose parfois comme des propriétés (`RevisionNumber`, `GetTitle`, `GetType`…). Utiliser `g(obj, "Nom")`, qui gère les deux cas.
- **Méthodes à paramètres VARIANT ou objet** (`CreatePoint`, `MultiplyTransform`, `GetWhatsWrong`, `Select4`, `EditRebuild3`…) : pywin32 essaie d'abord de les lire comme une propriété, et SolidWorks accepte. On obtient alors `'Member not found'` ou `'bool' object is not callable`. Utiliser `call(obj, "Methode", args...)`.
- **`None` pour un objet** : passer `Nothing` au lieu de `None` (ex. `SelectByID2(..., Nothing, 0)`), sinon « Type mismatch ».
- **Paramètres ByRef** (`out` / `inout` dans `sw_api_lookup`) : les passer avec `VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)`, puis lire `.value`.
- **Liaison tardive forcée** : le serveur n'utilise jamais les enveloppes typées du cache `gen_py`, même si sw2025 les a générées sur le même PC. Le comportement est donc identique sur tous les postes.
- **API 2017** : vérifier qu'une méthode existe dans cette version avec `sw_api_lookup`.
- **Droits** : SolidWorks et Claude Desktop doivent tourner avec le même niveau de droits (tous deux en administrateur ou tous deux non), sinon Windows les isole et la connexion échoue.
- **SDK MCP v2** : `FastMCP` a été renommé `MCPServer` (`from mcp.server.mcpserver import MCPServer`). Le code ne tourne pas avec `mcp` 1.x.

## État des tests

- Sur SolidWorks 2017 (version interne 25.5.0), avant ces changements : connexion et lecture de la session par `sw_run_script`.
- Le 2026-11-29, ce serveur a été testé en liaison tardive sur **SolidWorks 2025** :
  - fonctions appelées directement sur une pièce et un assemblage de test : `sw_ping`, `sw_run_script` (normal et fast), `sw_tree` (assemblage et pièce), `sw_api_lookup`, et toutes les fonctions utilitaires sauf l'enregistrement réel de `save_dirty` ;
  - par le protocole MCP : tâches de fond et `sw_tree` sur un assemblage réel.
- Correction trouvée par ces tests : `g()` appelait à tort les objets COM renvoyés par une propriété (`g(doc, "Extension")` échouait avec « Member not found »).
- Pas encore testé : les nouveautés sur un vrai SolidWorks 2017, et `sw_screenshot`. Certaines méthodes récentes peuvent manquer en 2017 : `sw_tree` met alors le champ concerné à `null` au lieu d'échouer.

## Sécurité

`sw_run_script` exécute du code arbitraire avec les droits de ta session, comme une macro lancée à la main. Serveur local (stdio) uniquement : ne pas l'exposer sur un réseau.

## Licence

MIT, voir [LICENSE](../LICENSE). Libre d'utilisation, de copie et de modification.
