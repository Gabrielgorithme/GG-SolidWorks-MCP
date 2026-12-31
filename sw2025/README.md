# sw2025 : serveur MCP pour SolidWorks 2025 et suivants

Serveur MCP pour piloter **SolidWorks 2025+** (révision 33.x et plus) depuis Claude Desktop, par l'API COM de Windows (pywin32).

Même principe que [sw2017](../sw2017/README.md) : Claude écrit lui-même les appels d'API dans un script Python. La différence est la **liaison anticipée** (early binding). Les enveloppes Python sont générées depuis `sldworks.tlb` et `swconst.tlb` de la version installée. Le serveur choisit la bibliothèque de types qui correspond au SolidWorks lancé, donc il suit les versions 2026 et suivantes sans modification.

## Outils

| Outil | Rôle |
|---|---|
| `sw_ping` | Appel léger : SolidWorks répond-il, document actif (titre, type, chemin, modifié, `converted` s'il vient d'une version plus ancienne), boîtes de dialogue, et `next` (`ok`, `busy_wait`, `close_dialog`, `sw_not_running`) avec une phrase d'aide. Répond tout de suite si une tâche occupe SolidWorks. |
| `sw_run_script(code="", path="", fast=True, wait_s=0, raw=False, autocast=True)` | Exécute du Python avec SolidWorks connecté (variables et fonctions ci-dessous). `path` exécute un fichier `.py` (les numéros de ligne des erreurs renvoient au fichier). `wait_s=0` = valeur par défaut du serveur. |
| `sw_job_result(job_id=0, wait_s=0, raw=False)` | Suite d'un script passé en tâche de fond. `job_id=0` liste les tâches. |
| `sw_tree(detail="summary", max_components=500, with_mates, with_refs)` | Audit du document actif en un appel. `summary` : compteurs et seulement ce qui est à voir ; `full` : tout. |
| `sw_screenshot(max_side=1000, format="jpeg", quality=75)` | Capture du document actif, JPEG réduit par défaut (`format="png"` pour le PNG). |
| `sw_api_lookup(interface, contains)` | Lit l'API réellement installée : signatures d'une interface, valeurs d'une énumération, ou recherche de noms. Propose les noms proches si l'interface n'existe pas. Fonctionne même pendant une tâche. |

## Résultat des outils

`sw_run_script`, `sw_job_result`, `sw_tree` et `sw_ping` rendent un JSON compact, et marquent l'appel en erreur (`isError`) quand `ok` est faux :

```json
{"ok": false, "state": "done", "job_id": 7, "elapsed_s": 0.4, "stdout": "...",
 "error": {"kind": "wrong_api_name", "type": "AttributeError", "line": 3,
           "code": "f = d.FeatureByName('Fillet1')",
           "message": "...", "hint": "FeatureByName is on IPartDoc / IAssemblyDoc: use feature(doc, name) ...",
           "signature": null, "traceback": "..."},
 "sw": {"active_doc": "Asm.SLDASM", "active_dirty": false, "dialogs": []},
 "notes": ["..."], "data": {"gap_mm": 1.25}}
```

- `ok` : le nom du champ est stable (des clients s'y fient).
- `state` : `done`, `running` (encore en cours après `wait_s`, appeler `sw_job_result(job_id)`), `queued`, `unknown_job`.
- `data` : la variable `result` du script, si elle est sérialisable en JSON (flottants arrondis à 6 décimales). Les clés des fonctions utilitaires disent leur unité (`_mm`, `_mm3`, `_g`, `_deg`).
- `error.kind` : `wrong_api_name`, `type_mismatch` (avec `signature`, la signature installée des méthodes de la ligne), `cast_failed`, `none_result`, `tuple_result`, `late_bound`, `member_not_found`, `not_found` (avec les noms proches), `wrong_arguments`, `dialog_open`, `sw_gone`, `read_only`, `read_only_server`, `denied_path`, `old_format`, `module_missing`, `name_error`, `syntax_error`, `script_exit` (le script s'est arrêté lui-même par `sys.exit("raison")` ou un code non nul ; `sys.exit()` et `sys.exit(0)` restent `ok`), `script_error`... ; `hint` dit quoi faire ensuite.
- Sortie plafonnée à `SWMCP_MAX_OUTPUT` caractères (début + fin gardés) ; la sortie complète est écrite dans le fichier `output_file`, `truncated: true`.
- `raw=True` rend l'ancien texte (`--- ERREUR ---` + trace).

Rejoué sur les 495 scripts en échec du journal d'appels des agents (deux semaines), 82 % reçoivent une classe précise ou une fonction utilitaire à utiliser au lieu d'un simple « erreur du script ».

## Typage automatique

Les membres que l'API déclare `object` mais qui rendent toujours la même interface (`ActiveDoc`, `FirstFeature`, `GetNextFeature`, `FeatureByName` des pièces et assemblages, `GetBodies2`, `GetFaces`, `GetSurface`, `GetModelDoc2`, `SelectionManager`, les créateurs de `IMathUtility`, `GetInterferences`... environ 150, voir [sw_types.py](sw_types.py)) reviennent déjà typés. `cast()` reste valable et sans effet sur un objet déjà typé. Désactivé pour un script écrit en style « liaison tardive » (méthodes lues sans parenthèses, comme `f.GetTypeName2`), par `autocast=False`, ou pour tout le serveur par `SWMCP_AUTOCAST=0`. `Extension`, `FeatureManager` et `SketchManager` sont déjà typés par la bibliothèque (leur `cast()` est inutile mais sans effet). Les retours dont le type dépend de l'objet (`GetSpecificFeature2` → `IMate2` ou autre, `GetDefinition`, `GetSelectedObject6`) se passent toujours par `cast()`.

## Vitesse : mode fast

Par défaut, chaque script tourne avec `swApp.CommandInProgress = True` et sans redessin : vues (`IModelView.EnableGraphicsUpdate = False`) et arbre de création (`IFeatureManager.EnableFeatureTree` et `EnableFeatureTreeWindow = False`) de tous les documents affichés, y compris ceux que le script ouvre, active ou recharge ([sw_nodraw.py](sw_nodraw.py)). Tout est rétabli dans un `finally`, même si le script plante ; si un rétablissement échoue, `notes` le dit et le script suivant réessaie. Limites : l'aide de l'API ne garantit `EnableGraphicsUpdate` que pour les sélections, et la première image d'une fenêtre que `OpenDoc6` vient d'ouvrir est quand même dessinée.

**Fichiers ouverts sans fenêtre** (`sw_hidden.py`, coupé par `SWMCP_HIDDEN_OPEN=0` ou `fast=False`). Pendant un script, `OpenDoc*` et `LoadFile*` n'affichent rien ; `active_doc()` et `swApp.ActiveDoc` rendent quand même le dernier document ouvert, aussi au script suivant, sauf si l'utilisateur a mis une autre fenêtre devant. `activate(d)` donne une fenêtre jusqu'à la fin du script, `SaveBMP`, `sw_screenshot` et `interference()` le temps de l'appel, les appels qui modifient un assemblage (`AddMate5`, `ReplaceComponents2`... : `ASM_EDIT`) jusqu'à la fin du script, `show(d)` pour de bon. Un script qui laisse un document ouvert le dit dans `notes` ; `close_own()` ferme ce que les scripts ont ouvert et rien d'autre.

**Défaut interne** (`sw_fault.py`, coupé par `SWMCP_FAULT_STOP=0`). « The server threw an exception » (-2147417851) arrête le script même sous un `except`, n'enregistre plus rien, rend `error.kind = "restart_needed"` et écrit `restart_needed.json` dans `SWMCP_DATA_DIR`. Tant que SolidWorks n'a pas redémarré, seul `close_own()` est exécuté.

Vérification sur SolidWorks ouvert, avec des copies : `tests/hidden_live_check.py`.

Mesure sur SolidWorks 2025 SP5, avec un balayage des faces d'un assemblage (`GetArea` + `IsCylinder` par face) :

| Mode | Temps par face |
|---|---|
| `fast=False` | 74 ms |
| `fast=True` (défaut) | 4,1 ms (environ 18x plus rapide) |

Passer `fast=False` si le script doit voir l'écran ou l'arbre se mettre à jour. Un `SaveBMP` dans le script fonctionne dans les deux modes (la vue est redessinée pour l'image, puis coupée de nouveau). `tests/nodraw_live_check.py` vérifie le tout sur une copie d'une pièce.

## Tâches de fond

Le pont entre Claude et le PC coupe l'attente au bout d'un délai fixé par le client (80 à 140 s par défaut, réglable avec `MCP_TOOL_TIMEOUT`). Si un script dépasse `wait_s` secondes (défaut : `SWMCP_DEFAULT_WAIT_S`, 50 s), l'appel rend la main avec `state: "running"`, le numéro de tâche et la sortie partielle. Le script continue dans SolidWorks, et `sw_job_result(job_id, wait_s=...)` attend la suite (un seul appel, pas de boucle de `sw_ping`).

- Les scripts passent l'un après l'autre : un script envoyé pendant une tâche attend son tour (`state: "queued"`).
- `sw_ping` répond immédiatement `next: "busy_wait"` au lieu d'attendre.
- Un résultat n'est rendu qu'une fois. Les tâches en cours sont aussi écrites dans `jobs.json` du dossier de données.
- Un script bloqué (boîte de dialogue modale, boucle infinie) ne peut pas être interrompu : il faut fermer la boîte dans SolidWorks ou redémarrer Claude Desktop.

Pour des agents, régler le client et le serveur ensemble, par exemple `MCP_TOOL_TIMEOUT=300000` et `SWMCP_DEFAULT_WAIT_S=290` : un calcul de 4 minutes tient alors en un seul appel.

## Réglages (variables d'environnement)

| Variable | Défaut | Rôle |
|---|---|---|
| `SWMCP_DEFAULT_WAIT_S` | 50 | attente par défaut de `sw_run_script` / `sw_job_result` |
| `SWMCP_MAX_OUTPUT` | 20000 | plafond de la sortie rendue (caractères) |
| `SWMCP_DATA_DIR` | `%LOCALAPPDATA%\GG-SolidWorks-MCP` | `jobs.json`, sorties complètes, journal des fonctions |
| `SWMCP_AUTOCAST` | 1 | `0` coupe le typage automatique |
| `SWMCP_FREEZE_TREE` | 1 | `0` laisse l'arbre de création se redessiner pendant les scripts |
| `SWMCP_HIDDEN_OPEN` | 1 | `0` : les scripts ouvrent les fichiers dans une fenêtre, comme avant (`sw_hidden.py`) |
| `SWMCP_FAULT_STOP` | 1 | `0` : un défaut interne de SolidWorks redevient une erreur ordinaire (`sw_fault.py`) |
| `SWMCP_SCRATCH_DIR` | `%TEMP%\swmcp_scratch` | dossier par défaut de `copy_to_scratch` |
| `SWMCP_SW_MAJOR` | vide | `2025` ou `2027` : le seul SolidWorks que ce serveur utilise. Vide : celui qui est ouvert ; si deux versions sont ouvertes, le serveur refuse |
| `SWMCP_READONLY` | 0 | `1` (ou l'option `--readonly`) : serveur en lecture seule, voir plus bas |
| `SWMCP_DENY_PATHS` | vide | dossiers (séparés par `;`) où rien ne doit être écrit |
| `SWMCP_CALL_LOG` | 1 | `0` coupe le journal des appels |
| `SWMCP_LOG_DIR` | `<SWMCP_DATA_DIR>\logs` | dossier du journal (un fichier par jour) |
| `SWMCP_LOG_MAX_MB` | 20 | taille maximale d'un fichier du journal avant rotation (5 gardés) |
| `SWMCP_SESSION_TAG` | vide | étiquette recopiée dans chaque ligne (une par tâche CAO, posée par l'orchestrateur) |

## Lecture seule et dossiers interdits

Avec `SWMCP_READONLY=1` (ou `server.py --readonly`), le serveur refuse (sauf pour la copie jetable sur laquelle `patch_audit` et `edit_test` travaillent), avec `error.kind = "read_only_server"` :

- tous les enregistrements, « enregistrer sous », exports et copies de documents de l'API (`Save*`, `SaveAs*`, `Extension.SaveAs*`, `SaveToFile*`, `ExportToDWG*`, `SavePackAndGo`, `CopyDocument`, `MoveDocument`...), interceptés dans les enveloppes générées, quel que soit le script ;
- les fonctions qui modifient ou écrivent un modèle : `save_verified`, `save_watched`, `save_dirty`, `export_step`, `backup_zip`, `set_dim`, `rename`, `fillet_reapply`, `sketch_define`, `sketch_spline_redraw`, `sketch_delete_unused`, celles de `sketch_intent.py` sauf `sketch_quality`, `patch_audit`, `edit_test` et `shape_*` (leurs modes `dry_run` restent permis) ;
- `open()` d'un fichier SolidWorks en écriture.

`open_doc` ouvre alors toujours en lecture seule. Les mesures, la relecture et `sweep` (qui remet tout en place et ne reconstruit pas) restent disponibles. `SWMCP_DENY_PATHS` s'applique dans tous les modes : aucun enregistrement, export, copie ou `open()` en écriture sous ces dossiers (`error.kind = "denied_path"`). C'est une protection contre les erreurs, pas un bac à sable : un script qui écrit exprès par `os` ou `shutil` n'est pas arrêté.

## Fichiers d'une version plus ancienne

SolidWorks convertit un fichier plus ancien en mémoire dès son ouverture. Rien n'est écrit, mais le document est marqué « modifié » ; un enregistrement l'écrirait au format de la version en cours, et **l'ancienne version ne pourrait plus jamais l'ouvrir**. [sw_version.py](sw_version.py) :

- **Enregistrer est refusé** (`error.kind = "old_format"`, le message nomme le fichier) : `save_verified`, `save_watched`, `save_dirty` et tout enregistrement direct (`Save3`, `SaveAs3` sur le même fichier, `CheckpointConvertedDocument`, les commandes de menu Enregistrer / Enregistrer sous / Enregistrer tout par `RunCommand`...), y compris un assemblage ou un plan qui utilise des pièces ouvertes et converties (celles ouvertes en lecture seule, comme la Toolbox, ne comptent pas : SolidWorks ne les écrit pas). Un document neuf, une copie sous un autre nom et un export ne sont pas concernés.
- **Passer outre**, seulement si l'utilisateur veut convertir ses fichiers : `save_verified(d, upgrade=True)`, `save_dirty(upgrade=True)`, ou `with allow_upgrade():` autour d'un appel direct.
- **Fermer** : `close_own`, `close_doc` et `reload` ferment un document seulement converti, et le disent. Aucune API ne distingue une conversion d'une vraie modification : le serveur compare avec une lecture faite à l'ouverture (fonctions, configurations, propriétés, équations, matériau, positions des composants, vues). Un doute (document reconstruit, ou montré dans une fenêtre) laisse le document ouvert, avec la raison, et aussi tout document modifié par une fonction utilitaire (`set_dim`, `dim_rename`, `rename`...). **Pas comparés** : noms de cotes, couleurs de faces et de fonctions, résumé du fichier, propriétés de liste de pièces soudées, descriptions de configurations, visibilité des composants, textes d'annotations, états d'affichage ; une telle modification faite directement par un script est perdue à la fermeture. `notes` nomme les pièces converties qui se ferment avec leur assemblage.
- `save_state(d)` rend `{dirty, converted, real_edit, why, would_upgrade}`. `sw_ping` et `sw` portent `converted` / `active_converted`, `sw_tree` porte `converti`.

## SolidWorks 2027

Le même serveur sert pour 2025 et pour 2027. Un membre d'API absent de la version installée est ignoré, ou donne un message clair. Ce qui suit vient de l'aide et de la bibliothèque de types de 2027 ; **rien n'a encore été essayé sur un SolidWorks 2027 en marche** :

- `comp("Sous-1/Piece-1")` demande d'abord le nom exact à SolidWorks (`GetComponentByName2`), puis parcourt la liste comme avant ;
- `check_older_version(d, 2025)` (2026 SP3 et suivantes) dit ce qui empêche ou dégrade un enregistrement pour une version plus ancienne, sans boîte de dialogue ;
- `save_as_older(d, chemin, 2025)` écrit une copie pour une version plus ancienne, seulement dans des fichiers neufs ; les pièces d'un assemblage y sont écrites à côté sous le nom `<nom>_2025` ;
- un modèle figé (`SaveAndFreeze`) refuse `set_dim`, `sketch_edit`, `fold_delete` et `globals_set` avec un message clair.

## Variables et fonctions dans `sw_run_script`

| Nom | Contenu |
|---|---|
| `swApp` | `ISldWorks` typé, connecté à la session ouverte |
| `active_doc()` | document actif typé `IModelDoc2` (ou `None`) |
| `as_specific(doc)` | le document typé `IPartDoc`, `IAssemblyDoc` ou `IDrawingDoc` selon son genre |
| `cast(obj, "IFeature")` | conversion vers une interface typée, comme `(Feature)obj` en C# |
| `C` | constantes swconst : `C.swDocPART`, `C.swSaveAsCurrentVersion`… |
| `enum_name("swMateType_e", 1)` | nom d'une valeur d'énumération (`swMateCONCENTRIC`) |
| `sw` | module des enveloppes (classes `I*`) |
| `VARIANT`, `pythoncom`, `json` | paramètres typés et tableaux, sérialisation |
| `state` | dict persistant entre deux appels (et entre tâches) |
| `g(obj, nom)` | compatibilité avec les scripts sw2017 |

Fonctions utilitaires préchargées ([sw_helpers.py](sw_helpers.py), aussi accessibles via `h.`) :

| Fonction | Rôle |
|---|---|
| `docs()` | documents ouverts |
| `components(asm=None, top_only=False)` | composants (`IComponent2`) de l'assemblage |
| `find_component(cle)` / `find_components(cle)` | recherche par nom (`vis-1`, `sous-asm-1/vis-2`) ou chemin de fichier |
| `comp_doc(comp)` | document d'un composant |
| `features(doc=None, sub=False)` | fonctions de l'arbre |
| `mates(asm=None)` | contraintes avec type, état, erreur et entités (composant, type d'entité) |
| `whats_wrong(doc=None)` | liste « Qu'est-ce qui ne va pas ? » |
| `external_refs(doc=None)` | références externes |
| `world_point(comp, xyz)` / `world_vector(comp, v)` | repère du composant → repère de l'assemblage |
| `cylinders(comp)` | faces cylindriques avec origine, axe (repère assemblage) et rayon |
| `coaxial(comp_a, comp_b, tol=1e-5)` | paires de faces cylindriques coaxiales entre deux composants |
| `snapshot_positions()` / `compare_positions(avant, apres)` | photo des positions et liste des composants qui ont bougé |
| `save_dirty(dry_run=False, upgrade=False)` | enregistre les documents modifiés et nommés (pièces, puis assemblages, puis plans), sauf ceux d'une version plus ancienne. Seulement avec l'accord de l'utilisateur. |
| `timed("label")` | `with timed("scan"): ...` affiche la durée |
| `tree(doc=None)` | le dict renvoyé par `sw_tree` |
| `patch_audit`, `sketch_edit`, `fold_delete`, `sketch_quality`, `sketch_from_intent`, `edit_test`, ... | corriger l'esquisse d'origine au lieu d'empiler, dessiner des esquisses modifiables à la main : voir [docs/SKETCH_INTENT.md](docs/SKETCH_INTENT.md) |
| `sketch_audit`, `sketch_define`, `sketch_spline_redraw`, `sketch_describe`, ... | esquisses totalement contraintes avec des cotes d'intention : voir [docs/SKETCH_METHOD.md](docs/SKETCH_METHOD.md) |

Boîte à outils pour agents ([cad_tools.py](cad_tools.py), préchargée aussi) : chaque fonction remplace un bout de code que les agents réécrivaient à la main dans des centaines de scripts. Les noms ou objets sont acceptés partout ; une recherche ratée lève `LookupError` avec les noms les plus proches.

| Fonction | Rend |
|---|---|
| `comp(nom)` / `comps(asm, motif)` | un composant (nom exact, dernier segment, insensible à la casse, instance unique ; ambiguïté signalée) / ceux dont le nom correspond au motif |
| `dim(doc, "D1@Esquisse1")` / `set_dim(doc, nom, value_mm=..., value_deg=...)` | `{value_mm ou value_deg, driven, read_only}` / change, reconstruit (`EditRebuild3` sous `quiet()`), annule si de nouvelles erreurs apparaissent (`all_configs=True` : chaque configuration retrouve sa valeur), lève une erreur si SolidWorks refuse la valeur ; n'enregistre pas |
| `mass(x)` | `{mass_g, volume_mm3, area_mm2, com_mm, density_kg_m3, material, frame}` pour pièce, assemblage ou composant |
| `bodies(x)` | les corps (`IBody2`), quelle que soit la forme du retour de l'API |
| `interference(asm, a, autres)` | `{hits: [{a, b, volume_mm3}], checked, marked_dirty}` ; `Done()` et la désélection toujours faits. SolidWorks marque l'assemblage modifié à la fermeture de la détection (géométrie inchangée) : ne pas l'enregistrer pour cette raison. Trois plantages de SolidWorks 2025 SP5 ont suivi des détections d'interférence (sur environ 11 essais, avec cette API ou `ToolsCheckInterference2`), cause non trouvée : enregistrer son travail avant, préférer `clearance()` pour un oui/non, l'appeler en dernier |
| `clearance(asm, a, b)` / `clearances(asm, a)` | distance minimale `distance_mm` avec les points / triée vers les voisins |
| `sweep(asm, driver, valeurs, mesures)` | balayage d'une cote ou d'une pose avec mesures à chaque pas ; remise en place garantie (`finally`) et vérifiée (`restored`) |
| `rotate_about(t, point_m, axe, angle_rad)` | transformée de composant tournée autour d'un axe du monde |
| `reload(doc, discard=False)` | recharge depuis le disque (refuse si modifié, sauf `discard=True`) |
| `rename(doc, fonction_ou_nom, nouveau)` | renomme par l'objet de l'arbre, vérifie |
| `dialogs()` / `quiet()` | vraies boîtes de dialogue seulement (`.modal`) ; les bulles de notification ne comptent plus / préférences silencieuses pendant une reconstruction |
| `watch_places(asm, noms)` puis `save_watched(asm, noms, ref)` | `save_verified` pour un assemblage dont les contraintes ont plusieurs solutions (contraintes d'angle...) : positions des composants nommés lues dans toutes les configurations avant la modification, puis comparées avant et après l'enregistrement. Lève `PlaceMoved` si l'un a sauté (`NOT SAVED` : rien n'est écrit ; `SAVED, BUT` : remettre la sauvegarde) |
| `save_state(doc)`, `allow_upgrade()` | converti ou vraiment modifié ? / autorise l'écriture au format actuel (voir « Fichiers d'une version plus ancienne ») |
| `check_older_version(doc, 2025)`, `save_as_older(doc, chemin, 2025)` | enregistrer pour une version plus ancienne (voir « SolidWorks 2027 ») |
| `report(...)` | une ligne JSON compacte |
| `open_doc`, `opened`, `copy_to_scratch`, `backup_zip`, `save_verified`, `export_step`, `part_check`, `inventory`, `fillet_*`... | voir le guide de la boîte à outils et les docstrings |

Le module est rechargé automatiquement quand `sw_helpers.py` change : ajouter une fonction ne demande pas de redémarrer Claude Desktop.

Exemple :

```python
asm = active_doc()
avant = snapshot_positions()
for m in mates():
    if m["erreur"]:
        print(m["nom"], m["type"], m["erreur"]["nom"], m["entites"])
print(coaxial(find_component("axe"), find_component("palier")))
```

## Différences avec sw2017

- **Méthodes et propriétés** : elles sont distinguées par la bibliothèque de types. On écrit `doc.GetTitle()` avec parenthèses, et `g()` n'est plus nécessaire.
- **Paramètres ByRef** : `sw_api_lookup` les marque `out` ou `inout`.
  - `out` : ne pas les passer.
  - `inout` : passer une valeur, par exemple `0`.
  - Dans les deux cas, ils reviennent dans un tuple : `ok, err, warn = doc.Save3(C.swSaveAsOptions_Silent, 0, 0)`.
- **Objets non typés** : l'API SolidWorks déclare beaucoup de retours comme `object`. Ceux dont le type est fixe sont typés automatiquement (voir plus haut) ; ceux dont le type dépend de l'objet (`GetSpecificFeature2`, `GetSelectedObject6`…) se passent par `cast(obj, "INom")`. SolidWorks ne fournit pas l'info de type à l'exécution, donc pywin32 ne peut pas le faire seul. Les retours déclarés avec une interface précise (`Transform2` → `IMathTransform`, `AddMate5` → `IMate2`) sont typés directement.
- **Nom de l'extension** : `SolidWorks 2025`, distinct de `SolidWorks` (sw2017). Les deux peuvent être installées côte à côte, et les noms d'outils sont les mêmes.

## Installation (Windows)

Prérequis : SolidWorks 2025 ou plus récent, Python 3.12 (lanceur `py`), Claude Desktop.

1. Clone ce dépôt sur un disque **local** (pas un lecteur réseau).
2. Double-clique `sw2025\install.bat`. Il crée `.venv`, installe `mcp>=2,<3`, `pywin32`, `pillow` et `numpy`, pré-génère les enveloppes COM (`server.py --prepare`), puis génère `solidworks-2025.mcpb`.
3. Dans Claude Desktop : Paramètres > Extensions > Paramètres avancés > section *Extension Developer* > *Install Extension…* > choisir `solidworks-2025.mcpb`.
4. Ouvre SolidWorks, puis demande à Claude de tester la connexion (`sw_ping`).

Modifier `server.py` ne demande pas de réinstaller l'extension : redémarrer Claude Desktop suffit. Modifier `sw_helpers.py` ou `cad_tools.py` ne demande même pas de redémarrage.

Après une mise à jour majeure de SolidWorks (ex. 2025 → 2026), relancer `install.bat` pour générer les enveloppes de la nouvelle version. Sinon, elles sont générées au premier appel, en quelques secondes.

## Particularités connues

- **Droits** : SolidWorks et Claude Desktop doivent tourner avec le même niveau de droits.
- **Noms localisés** : `SelectByID2` attend les noms affichés dans la langue de l'interface (« Plan de face » ou « Front Plane »).
- **Cache gen_py** : les enveloppes sont dans `%LOCALAPPDATA%\Temp\gen_py`. En cas d'erreur étrange après une mise à jour, supprimer ce dossier puis relancer `server.py --prepare`.

## Améliorer l'interface

Le serveur écrit une ligne JSON par appel terminé ([sw_calllog.py](sw_calllog.py)) : outil, durée, `ok`, `error.kind`, indice joint ou non, fonctions utilitaires et membres d'API utilisés, empreinte et nombre de lignes du script, titre du document actif (jamais de chemin), mode lecture seule, nombre de retours « encore en cours ». Pour un échec seulement : la ligne fautive et le message, plafonnés, chemins réduits à leur dernier élément. Le texte des scripts n'est pas gardé.

La boucle, à la fin de chaque série de travaux :

1. Journal : rien à faire, le serveur l'écrit (`SWMCP_SESSION_TAG` par tâche si possible).
2. Rapport : `python tools\fluency_report.py --since AAAA-MM-JJ` (texte en une minute, `--json` pour les chiffres).
3. Choisir les premières causes : échecs sans indice précis (lignes les plus fréquentes), relances quasi identiques, membres d'API les plus utilisés hors fonctions utilitaires.
4. Pour chacune, un indice dans `swmcp_core.classify`, une fonction dans `cad_tools.py` ou une ligne du skill, avec son test.
5. Tests, puis push.

Trois chiffres à suivre d'une série à l'autre : taux d'échec des scripts, appels par tâche CAO, part des scripts qui utilisent au moins une fonction utilitaire. Référence 2026-12-03 .. 12-21 (extraite des transcriptions, `--legacy`) : 10,8 % d'échecs, médiane de 60 appels par tâche CAO, 38 % des échecs suivis d'une relance quasi identique.

## Tests

Sans SolidWorks (COM simulé), en quelques secondes, avec le Python de `.venv` :

```
.venv\Scripts\python -m unittest discover -s tests -p "test_*.py"
```

`test_core` (classement des erreurs, sortie, filtre des fenêtres), `test_autocast` (table de typage, vérifiée contre la bibliothèque de types installée si elle est là), `test_guard` (lecture seule, dossiers interdits), `test_version` (fichiers d'une version plus ancienne), `test_nodraw` (redessin coupé puis rétabli, même après une erreur), `test_helpers_mock` (recherche de composants, remise en place de `sweep`, `interference`), `test_server_offline` (enveloppe, tâches de fond, plafond de sortie, script par chemin, journal), `test_calllog` (journal : rotation, interrupteur, jamais d'exception, pas de chemin ; rapport sur un journal synthétique).

Avec SolidWorks et un document ouvert, sans rien modifier : `sw_run_script(path=r"...\sw2025\tests\stage2_readonly_check.py", wait_s=290)`, puis les appels décrits en tête de ce fichier.

## État des tests

Testé le 2026-11-29 sur SolidWorks 2025 SP5 Student Edition (révision 33.5.0) :

- Fonctions du serveur appelées directement, sur une pièce et un assemblage de test (bloc percé + goupille, contrainte concentrique ajoutée par l'API) et une mise en plan :
  - `sw_ping` ;
  - `sw_run_script` en mode normal et fast ;
  - `sw_tree` sur assemblage, pièce et mise en plan ;
  - `sw_screenshot` ;
  - `sw_api_lookup` ;
  - toutes les fonctions utilitaires sauf l'enregistrement réel de `save_dirty`, testé seulement en `dry_run`.
- Le repère des corps de composants a été vérifié : ils sont dans le repère de la pièce, et `world_point` / `cylinders` appliquent `Transform2` une seule fois.
- Par le protocole MCP (stdio) : tâches de fond (rendu après `wait_s`, sortie partielle, file d'attente, `sw_ping` et `sw_api_lookup` pendant une tâche, résultat lu une seule fois) et `sw_tree` en lecture sur un assemblage réel de 202 composants.

Pas encore testé :

- tout ce qui est propre à SolidWorks 2027 et aux fichiers d'une version plus ancienne (deux sections plus haut) : vérifié seulement avec COM simulé et contre la bibliothèque de types de 2027 ;
- le chargement de l'extension `.mcpb` dans Claude Desktop ;
- `whats_wrong` et `external_refs` sur un document qui a vraiment des erreurs ou des références externes ;
- `compare_positions` quand un composant a bougé.
