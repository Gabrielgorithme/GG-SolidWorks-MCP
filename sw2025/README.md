# sw2025 : serveur MCP pour SolidWorks 2025 et suivants

Serveur MCP pour piloter **SolidWorks 2025+** (révision 33.x et plus) depuis Claude Desktop, par l'API COM de Windows (pywin32).

Même principe que [sw2017](../sw2017/README.md) : Claude écrit lui-même les appels d'API dans un script Python. La différence est la **liaison anticipée** (early binding). Les enveloppes Python sont générées depuis `sldworks.tlb` et `swconst.tlb` de la version installée. Le serveur choisit la bibliothèque de types qui correspond au SolidWorks lancé, donc il suit les versions 2026 et suivantes sans modification.

## Outils

| Outil | Rôle |
|---|---|
| `sw_ping` | Appel léger : vérifie que SolidWorks répond et donne le document actif. |
| `sw_run_script(code)` | Exécute du Python au niveau module avec SolidWorks connecté (variables ci-dessous). |
| `sw_screenshot(width, height)` | Capture PNG du document actif (`SaveBMP`). |
| `sw_api_lookup(interface, contains)` | Lit l'API réellement installée : signatures d'une interface, valeurs d'une énumération, ou recherche de noms. |

Variables disponibles dans `sw_run_script` :

| Nom | Contenu |
|---|---|
| `swApp` | `ISldWorks` typé, connecté à la session ouverte |
| `active_doc()` | document actif typé `IModelDoc2` (ou `None`) |
| `as_specific(doc)` | le document typé `IPartDoc`, `IAssemblyDoc` ou `IDrawingDoc` selon son genre |
| `cast(obj, "IFeature")` | conversion vers une interface typée, comme `(Feature)obj` en C# |
| `C` | constantes swconst : `C.swDocPART`, `C.swSaveAsCurrentVersion`… |
| `sw` | module des enveloppes (classes `I*`) |
| `VARIANT`, `pythoncom` | paramètres typés et tableaux |
| `state` | dict persistant entre deux appels |
| `g(obj, nom)` | compatibilité avec les scripts sw2017 |

Exemple :

```python
doc = active_doc()
ext = cast(doc.Extension, "IModelDocExtension")
cpm = cast(ext.CustomPropertyManager(""), "ICustomPropertyManager")
ret, val, resolved, was_resolved, linked = cpm.Get6("Matiere", False)
print(val)
```

## Différences avec sw2017

- **Méthodes et propriétés** : elles sont distinguées par la bibliothèque de types. On écrit `doc.GetTitle()` avec parenthèses, et `g()` n'est plus nécessaire.
- **Paramètres ByRef** : on ne les passe pas. Ils reviennent dans un tuple `(retour, sortie1, sortie2, …)`. `sw_api_lookup` les marque `out`.
- **Objets non typés** : l'API SolidWorks déclare beaucoup de retours comme `object` (`ActiveDoc`, `Extension`, `FeatureManager`…). Ils reviennent non typés et il faut les passer par `cast(obj, "INom")`. SolidWorks ne fournit pas l'info de type à l'exécution, donc pywin32 ne peut pas le faire seul.
- **Nom de l'extension** : `SolidWorks 2025`, distinct de `SolidWorks` (sw2017). Les deux peuvent être installées côte à côte, et les noms d'outils sont les mêmes.

## Installation (Windows)

Prérequis : SolidWorks 2025 ou plus récent, Python 3.12 (lanceur `py`), Claude Desktop.

1. Clone ce dépôt sur un disque **local** (pas un lecteur réseau).
2. Double-clique `sw2025\install.bat`. Il crée `.venv`, installe `mcp>=2,<3`, `pywin32` et `pillow`, pré-génère les enveloppes COM (`server.py --prepare`), puis génère `solidworks-2025.mcpb`.
3. Dans Claude Desktop : Paramètres > Extensions > Paramètres avancés > section *Extension Developer* > *Install Extension…* > choisir `solidworks-2025.mcpb`.
4. Ouvre SolidWorks, puis demande à Claude de tester la connexion (`sw_ping`).

Modifier `server.py` ne demande pas de réinstaller l'extension : redémarrer Claude Desktop suffit.

Après une mise à jour majeure de SolidWorks (ex. 2025 → 2026), relancer `install.bat` pour générer les enveloppes de la nouvelle version. Sinon, elles sont générées au premier appel, en quelques secondes.

## Particularités connues

- **Durée** : le pont entre Claude et le PC coupe l'attente au bout d'environ 80 s, mais le script continue de tourner dans SolidWorks. Découper les opérations longues.
- **Droits** : SolidWorks et Claude Desktop doivent tourner avec le même niveau de droits.
- **Noms localisés** : `SelectByID2` attend les noms affichés dans la langue de l'interface (« Plan de face » ou « Front Plane »).
- **Cache gen_py** : les enveloppes sont dans `%LOCALAPPDATA%\Temp\gen_py`. En cas d'erreur étrange après une mise à jour, supprimer ce dossier puis relancer `server.py --prepare`.

## État des tests

Testé le 2026-11-29 sur SolidWorks 2025 SP5 Student Edition (révision 33.5.0), en appelant les fonctions du serveur directement :

- `sw_ping` : sans document et avec une pièce active.
- `sw_run_script` : création d'une pièce, esquisse, extrusion (`FeatureExtrusion3`), `as_specific` → `IPartDoc`, `GetBodies2`, propriétés personnalisées (`Add3`, `Get6` avec sorties ByRef en tuple), fermeture sans enregistrer.
- `sw_screenshot` : PNG correct.
- `sw_api_lookup` : interfaces, énumérations, recherche.

Pas encore testé : le chargement de l'extension `.mcpb` dans Claude Desktop, les assemblages et les mises en plan.
