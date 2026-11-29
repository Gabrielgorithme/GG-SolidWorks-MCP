# sw2017 : serveur MCP pour SolidWorks 2017

Serveur MCP minimal pour piloter **SolidWorks 2017** (et probablement les versions proches) depuis Claude Desktop, par l'API COM de Windows (pywin32). Pour SolidWorks 2025 et plus, voir [sw2025](../sw2025/README.md).

Principe : au lieu d'un catalogue d'outils figés, un outil qui exécute du Python avec SolidWorks déjà connecté. Claude écrit lui-même les appels d'API nécessaires (vue éclatée, mise en plan, nomenclature, propriétés personnalisées…), comme avec un outil « script » dans Fusion.

## Outils

| Outil | Rôle |
|---|---|
| `sw_ping` | Appel léger : vérifie que SolidWorks répond et donne le document actif. |
| `sw_run_script(code)` | Exécute du Python au niveau module. Variables fournies : `swApp` (ISldWorks), `VARIANT`, `pythoncom`, `state` (dict persistant entre deux appels), `g(obj, nom)`, `print()`. Les erreurs reviennent avec leur traceback. |
| `sw_screenshot(width, height)` | Capture PNG du document actif (`SaveBMP`). |

Le serveur se connecte au SolidWorks **déjà ouvert** (`GetActiveObject`) et n'en lance jamais un. Tous les appels COM passent par un thread unique.

## Installation (Windows)

Prérequis : SolidWorks installé, Python 3.12 (lanceur `py`), Claude Desktop.

1. Clone ou copie ce dépôt sur un disque **local** (pas un lecteur réseau).
2. Double-clique `sw2017\install.bat` : il crée `.venv`, installe `mcp>=2,<3`, `pywin32` et `pillow`, puis génère `solidworks.mcpb`.
3. Dans Claude Desktop : Paramètres > Extensions > Paramètres avancés > section *Extension Developer* > *Install Extension…* > choisir `solidworks.mcpb`. (L'emplacement exact du menu varie selon la version de l'application.)
4. Ouvre SolidWorks, puis demande à Claude de tester la connexion (`sw_ping`).

Modifier `server.py` ne demande pas de réinstaller l'extension (elle pointe sur le fichier du dossier) : redémarrer Claude Desktop depuis l'icône de la barre des tâches suffit.

`register.py` est une alternative qui écrit dans `claude_desktop_config.json`. Sur le poste de développement (Claude Desktop installé en MSIX), ce fichier était ignoré : seule l'extension `.mcpb` a fonctionné.

## Particularités connues

- **Liaison tardive pywin32** : certaines méthodes sans argument sont exposées comme des propriétés (`RevisionNumber`, `GetTitle`, `GetType`…). Utiliser `g(obj, "Nom")`, qui gère les deux cas. Les paramètres en sortie (ByRef) passent par `VARIANT(pythoncom.VT_BYREF | ..., ...)`.
- **API 2017** : vérifier qu'une méthode existe dans cette version avant de l'utiliser.
- **Durée** : le pont entre Claude et le PC coupe l'attente au bout d'environ 80 s, mais le script continue de tourner dans SolidWorks. Découper les opérations longues et vérifier l'état réel avant de relancer.
- **Droits** : SolidWorks et Claude Desktop doivent tourner avec le même niveau de droits (tous deux en administrateur ou tous deux non), sinon Windows les isole et la connexion échoue.
- **SDK MCP v2** : `FastMCP` a été renommé `MCPServer` (`from mcp.server.mcpserver import MCPServer`). Le code ne tourne pas avec `mcp` 1.x.

## État des tests

- `sw_run_script` : vérifié sur SolidWorks 2017 (version interne 25.5.0), connexion et lecture de la session.
- `sw_ping` : une première version échouait (`'str' object is not callable`) ; corrigée avec `g()`, mais cette correction n'a pas été retestée sur SolidWorks.
- `sw_screenshot` : jamais testé.

## Sécurité

`sw_run_script` exécute du code arbitraire avec les droits de ta session, comme une macro lancée à la main. Serveur local (stdio) uniquement : ne pas l'exposer sur un réseau.

## Licence

MIT, voir [LICENSE](../LICENSE). Libre d'utilisation, de copie et de modification.
