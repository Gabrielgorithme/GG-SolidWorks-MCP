# sw2025 : serveur MCP pour SolidWorks 2025 et suivants

Serveur MCP pour piloter **SolidWorks 2025+** (révision 33.x et plus) depuis Claude Desktop, par l'API COM de Windows (pywin32).

Même principe que [sw2017](../sw2017/README.md) : Claude écrit lui-même les appels d'API dans un script Python. La différence est la **liaison anticipée** (early binding). Les enveloppes Python sont générées depuis `sldworks.tlb` et `swconst.tlb` de la version installée. Le serveur choisit la bibliothèque de types qui correspond au SolidWorks lancé, donc il suit les versions 2026 et suivantes sans modification.

## Outils

| Outil | Rôle |
|---|---|
| `sw_ping` | Appel léger : vérifie que SolidWorks répond et donne le document actif. Répond tout de suite si une tâche occupe SolidWorks. |
| `sw_run_script(code, fast=True, wait_s=50)` | Exécute du Python au niveau module avec SolidWorks connecté (variables et fonctions ci-dessous). |
| `sw_job_result(job_id, wait_s=50)` | Suite d'un script passé en tâche de fond. `job_id=0` liste les tâches. |
| `sw_tree(max_components=500, with_mates, with_refs)` | Audit du document actif en un appel (JSON). |
| `sw_screenshot(width, height)` | Capture PNG du document actif (`SaveBMP`). |
| `sw_api_lookup(interface, contains)` | Lit l'API réellement installée : signatures d'une interface, valeurs d'une énumération, ou recherche de noms. Fonctionne même pendant une tâche. |

## Vitesse : mode fast

Par défaut, chaque script tourne avec `swApp.CommandInProgress = True` et le rafraîchissement graphique de la vue active coupé (`IModelView.EnableGraphicsUpdate = False`). SolidWorks ne redessine plus l'interface ni l'arbre après chaque appel. Les deux réglages sont rétablis dans un `finally`, même si le script plante.

Mesure sur SolidWorks 2025 SP5, avec un balayage des faces d'un assemblage (`GetArea` + `IsCylinder` par face) :

| Mode | Temps par face |
|---|---|
| `fast=False` | 74 ms |
| `fast=True` (défaut) | 4,1 ms (environ 18x plus rapide) |

Passer `fast=False` si le script doit voir l'écran se mettre à jour, par exemple pour un `SaveBMP` dans le script.

## Tâches de fond

Le pont entre Claude et le PC coupe l'attente au bout de 80 à 140 s. Au-delà, le serveur était redémarré et `state` perdu. Désormais, si un script dépasse `wait_s` secondes (50 par défaut), l'appel rend la main avec un numéro de tâche et la sortie partielle. Le script continue dans SolidWorks, et `sw_job_result(id)` donne la suite.

- Les scripts passent l'un après l'autre : un script envoyé pendant une tâche attend son tour.
- `sw_ping` répond immédiatement « occupé par la tâche N » au lieu d'attendre.
- Un résultat n'est rendu qu'une fois.
- Un script bloqué (boîte de dialogue modale, boucle infinie) ne peut pas être interrompu : il faut fermer la boîte dans SolidWorks ou redémarrer Claude Desktop.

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
| `save_dirty(dry_run=False)` | enregistre les documents modifiés et nommés (pièces, puis assemblages, puis plans). Seulement avec l'accord de l'utilisateur. |
| `timed("label")` | `with timed("scan"): ...` affiche la durée |
| `tree(doc=None)` | le dict renvoyé par `sw_tree` |
| `sketch_audit`, `sketch_define`, `sketch_spline_redraw`, `sketch_describe`, ... | esquisses totalement contraintes avec des cotes d'intention : voir [docs/SKETCH_METHOD.md](docs/SKETCH_METHOD.md) |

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
- **Objets non typés** : l'API SolidWorks déclare beaucoup de retours comme `object` (`ActiveDoc`, `Extension`, `FeatureManager`…). Ils reviennent non typés et il faut les passer par `cast(obj, "INom")`. SolidWorks ne fournit pas l'info de type à l'exécution, donc pywin32 ne peut pas le faire seul. Les retours déclarés avec une interface précise (`Transform2` → `IMathTransform`, `AddMate5` → `IMate2`) sont typés directement.
- **Nom de l'extension** : `SolidWorks 2025`, distinct de `SolidWorks` (sw2017). Les deux peuvent être installées côte à côte, et les noms d'outils sont les mêmes.

## Installation (Windows)

Prérequis : SolidWorks 2025 ou plus récent, Python 3.12 (lanceur `py`), Claude Desktop.

1. Clone ce dépôt sur un disque **local** (pas un lecteur réseau).
2. Double-clique `sw2025\install.bat`. Il crée `.venv`, installe `mcp>=2,<3`, `pywin32` et `pillow`, pré-génère les enveloppes COM (`server.py --prepare`), puis génère `solidworks-2025.mcpb`.
3. Dans Claude Desktop : Paramètres > Extensions > Paramètres avancés > section *Extension Developer* > *Install Extension…* > choisir `solidworks-2025.mcpb`.
4. Ouvre SolidWorks, puis demande à Claude de tester la connexion (`sw_ping`).

Modifier `server.py` ne demande pas de réinstaller l'extension : redémarrer Claude Desktop suffit. Modifier `sw_helpers.py` ne demande même pas de redémarrage.

Après une mise à jour majeure de SolidWorks (ex. 2025 → 2026), relancer `install.bat` pour générer les enveloppes de la nouvelle version. Sinon, elles sont générées au premier appel, en quelques secondes.

## Particularités connues

- **Droits** : SolidWorks et Claude Desktop doivent tourner avec le même niveau de droits.
- **Noms localisés** : `SelectByID2` attend les noms affichés dans la langue de l'interface (« Plan de face » ou « Front Plane »).
- **Cache gen_py** : les enveloppes sont dans `%LOCALAPPDATA%\Temp\gen_py`. En cas d'erreur étrange après une mise à jour, supprimer ce dossier puis relancer `server.py --prepare`.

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

- le chargement de l'extension `.mcpb` dans Claude Desktop ;
- `whats_wrong` et `external_refs` sur un document qui a vraiment des erreurs ou des références externes ;
- `compare_positions` quand un composant a bougé.
