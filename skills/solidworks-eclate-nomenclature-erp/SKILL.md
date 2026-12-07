---
name: "solidworks-eclate-nomenclature-erp"
description: "Créer la mise en plan éclatée d'un luminaire (spot) dans SolidWorks 2017 (vue éclatée, nomenclature aux codes ERP, bulles) via GG-SolidWorks-MCP sw2017."
---

# Éclaté + nomenclature ERP — SolidWorks 2017

Objectif : à partir d'un assemblage de luminaire et de sa BOM ERP X3 (code article → désignation, sans quantités), produire
`<ECLATES>\ECLATE <PRODUIT>.SLDDRW` : vue isométrique éclatée horizontale, nomenclature en haut liée aux codes ERP, bulles en rangée.
Les chemins et conventions propres à l'entreprise (`<ECLATES>` = dossier des éclatés et des exports ERP, modèles, auteur, noms de gamme, codes article, références fournisseurs, optiques) sont dans `sw2017/eclate_config.py` (local, hors git ; modèle : `eclate_config.example.py`).
Références : les plans éclatés déjà validés de la gamme (un avec variantes optiques et COB, un avec options).
Méthode validée sur six plans : spots sur patère, sur rail, trimless ; dont une patère radiale (éclaté à deux axes) et une patère perroquet (deux axes dont un à 45°, vue « aplatie » §6.1).
Suivi : Excel « Planning vues éclatées » (onglets Planning, Inventaire éclatés, Décisions à prendre), voir §8. Exports BOM X3 : `<ECLATES>\<code>.csv` (cp1252, `;`, composants après la ligne d'en-tête « Séq »).

Réponds en français. L'utilisateur corrige franchement : sois direct, pas de réponses floues. Travaille efficacement sur les produits similaires (un script = une étape complète).

## CHEMIN RAPIDE — `eclate_auto.py` (à utiliser en premier, prime sur la suite en cas de contradiction)
Demande type : « fais cette éclatée, fichier ouvert » + un dossier contenant l'export X3 (`<code>.csv`). L'assemblage du luminaire est le document actif dans SolidWorks.
Tout le pipeline est dans `eclate_auto.py` (v2.4 du 07/12/2026 ; v2.0 reconstruite le 01/12/2026, testé sur un spot trimless : 16 s de bout en bout, plan complet). Il est installé avec le serveur MCP (`sw2017\eclate_auto.py`, à côté de `eclate_lib.py` et `eclate_config.py`) et chargé automatiquement dans chaque `sw_run_script` : `eclate`, `ec_redo` et `ec_cell` sont déjà définis, aucun fichier à copier ni `exec` à faire. Ne rien réécrire à la main. Si `eclate` n'est pas défini (ancien serveur), le dire tout de suite à l'utilisateur : il faut redémarrer l'extension SolidWorks.

### Déroulé : 3 ou 4 tours d'outils, pas de liste de tâches
1. ToolSearch, un seul appel : `select:mcp__remote-devices__SolidWorks__sw_ping,mcp__remote-devices__SolidWorks__sw_run_script,mcp__remote-devices__SolidWorks__sw_screenshot,mcp__remote-devices__SolidWorks__sw_job_result`.
2. Dans le même tour : `sw_ping` et `sw_run_script` avec exactement :
```python
eclate(csv=r"<dossier donné par l'utilisateur>")
```
   Réponse « tâche N toujours en cours » : `sw_job_result(N)`. Si `sw_ping` échoue : le dire tout de suite, ne rien relancer.
   **Si la sortie commence par `QUESTIONS`** (le script s'est arrêté après l'étape `match`, rien n'est construit) : poser ces questions à l'utilisateur avec AskUserQuestion (une question par `qN`, 4 au plus par appel, options = celles imprimées, l'option recommandée en premier ; si l'optique ou les cotes diffèrent, le dire dans la question). Puis, dans un seul `sw_run_script` : `eclate(start="explode", answers={"q1": "POUSS_3_4_A", "q2": None, "q3": "promote"})` (valeurs : code X3, `None` = aucun article, `"promote"` = afficher les pièces du sous-assemblage). Une réponse « autre » de l'utilisateur : passer le code qu'il donne.
3. `sw_screenshot` (une seule capture), puis bilan en quelques lignes : fichier enregistré, lignes « A REVOIR » et « ATTENTION » du rapport, et ce qui paraît faux sur la capture. Rien d'autre.
Ne pas lire le CSV, le dossier ni l'assemblage avant : le script lit tout et son rapport suffit. Ne pas poser d'autre question que celles imprimées par le script.

### Rapprochement (étape `match`)
- Code sûr (CODE ERP ou REFERENCE du fichier = code X3) : appliqué sans question ; si le fichier n'a que la REFERENCE, le script lui écrit CODE ERP / DESIGNATION ERP et l'enregistre.
- Composant sans code X3 : le script le compare aux articles X3 non utilisés (familles : snoot = face avant, Dark/LLC = optique, COB holder = socket, références fournisseurs de poussoirs (`CONCEPT_EXTRA`) = poussoir, VIS HC = vis sans tête…, cotes, mots) et pose une question par fichier (toutes ses occurrences ensemble). Sous-assemblage dont les pièces correspondent à plusieurs articles X3 : question « promouvoir ».
- Réponse = code : écrit dans le fichier s'il n'a pas de CODE ERP ; s'il porte déjà un autre code (pièce partagée), fichier inchangé et note « décision D4 ». Réponse `None` : note « aucun article X3 ».
- Récepteur plafond (`RECEIVER_NAMES`), articles X3 sans candidat, codes de fichier absents de X3 : pas de question, ligne dans la note.

### Ce que fait `eclate()`
Étapes : `read` (X3, composants, propriétés, axe et sens de sortie), `explode` (couches à 20 mm depuis la pièce fixe ; vis et poussoirs à bille axiaux juste au-delà de la pièce où leur tête est logée, côté tête, pour qu'ils sortent entièrement de ce qu'ils traversent ; vis et poussoirs radiaux avec la pièce qui porte leur trou, trouvée par la géométrie (face cylindrique coaxiale à la vis, écart d'axe < 0,3 mm, qui la recouvre ; pièce fixe et récepteur plafond compris ; si la vis traverse plusieurs pièces, celle dont le trou va le plus loin vers l'extérieur ; repli par boîte englobante signalé en ATTENTION ; une ligne INFO « vis radiale X -> pièce » par vis), puis étape radiale sur leur propre axe ; récepteur plafond en dernière couche ; lignes : axe + une ligne par vis radiale), `view` (vue nommée ECLATE PLAN, snoot à gauche), `drawing` (A3, récepteur plafond gardé dans la vue et la nomenclature, signalé absent de X3), `bom` (table ERP, rapprochement X3, variantes d'optique connues, lignes à 6 mm), `place` (plus grande échelle qui tient, vue centrée sous la table), `balloons` (AutoBalloon en rangée), `top` (flèche au point le plus haut de chaque pièce), `note` (POINTS A REVOIR sur le plan), `save` (`ECLATE <DESIGNATION>.SLDDRW` dans le dossier du CSV, jamais d'écrasement).
Si l'assemblage a déjà des étapes d'éclaté, elles sont réutilisées (`rebuild=True` pour les refaire).
Options : `rebuild`, `save=False`, `top=False`, `axis="X|Y|Z"`, `front="+|-"`, `base="texte"`, `order=["texte", ...]`, `gap=0.020`, `out_dir`, `x3_write`.

### Corriger après la capture (les fonctions sont rechargées par le serveur à chaque appel ; le contexte reste dans `state["ec"]`)
- Ordre des couches, sens (snoot à droite), pièce fixe, écart : `ec_redo(order=[...], front="-", base="...", gap=...)`. Refait l'éclaté et la vue nommée, reconstruit le plan existant, refait bulles et note, ré-enregistre. Ne pas recréer de plan.
- Étape en échec : le rapport donne l'étape et la trace ; corriger puis `eclate(start="<étape>")`.
- Bulles restantes (budget dépassé) : `eclate(start="top")`.
- Colonne VARIANTE (libre) : `ec_cell("nom composant", variante="...")`.

### Limites : hors de ces cas, suivre les sections manuelles plus bas
- Un seul axe, aligné sur X, Y ou Z. Éclaté à deux axes (patère radiale, perroquet) : le script s'arrête sur « axe ambigu ».
- Sous-assemblage promu dans la nomenclature (option « Promouvoir », réponse `promote`) : ses pièces sont éclatées une par une (flexible, ordre le long de l'axe, `_expand_promoted`) ; un sous-assemblage acheté sur une seule ligne reste un bloc rigide.
- Regroupements à dissoudre et options remplaçant une pièce (bague / grille) : non traités, à faire à la main après.
- Lignes : axe + vis radiales ; pas de ligne pour les vis axiales.
- Axe pris sur le cylindre du snoot (sinon plus grande étendue de l'assemblage ; `axis=` pour forcer).

### Faits vérifiés les 30/11, 01/12 et 07/12/2026 (SW 2017)
- Rattachement des vis radiales par boîte englobante (v2.0) : faux. Sur un spot trimless, les 4 vis radiales sont parties avec le snoot alors que 3 poussoirs sont taraudés dans le récepteur plafond et la vis HC dans le dissipateur (pièce fixe) ; vis décalées de leurs trous après éclaté. v2.1 : trou coaxial. Contrôle : axe de la vis contre la face cylindrique coaxiale de sa pièce, écart 0 attendu en position éclatée.
- Poussoirs à ressort (K0333) non reconnus comme vis : leur nom de fichier n'a pas « POUSS » et `SCREW_LIKE` ne les listait pas ; éclatés en couches axiales, ils sortaient hors de leurs trous radiaux. v2.2 : `_is_screw` lit aussi CODE ERP, DESIGNATION ERP, DESIGNATION et NT (mots VIS, POUSS…, PLUNGER, BILLE, SCREW). v2.3 : contrôle `_check_alignment` en fin d'éclaté : ATTENTION si une vis ou un poussoir n'a plus de trou coaxial, ou si une petite pièce à axe radial n'est pas reconnue comme vis (ajouter sa référence à `SCREW_LIKE`). À lire dans le rapport avant de valider un plan.
- `Extension.SaveAs(chemin, 0, 1, None, err, warn)` : « Le type ne correspond pas » en 2017 ; passer `NUL` (corrigé dans `st_save` v2.1).
- **Une cellule de nomenclature liée à une propriété (colonnes CODE ERP, DESIGNATION ERP) écrit la propriété du FICHIER du composant**, en mémoire ; l'API 2017 ne sait pas rompre le lien. La règle « code X3 dans la cellule, fichier inchangé » n'est donc pas réalisable par l'API. Par défaut `eclate()` n'écrit pas ces cellules et signale l'écart dans la note ; `x3_write=True` les écrit en connaissance de cause (propriété de la pièce de bibliothèque modifiée si la pièce est enregistrée ensuite). Ne pas utiliser `ec_cell(code=..., des=...)` sans accord de l'utilisateur.
- `Save3` et `SaveAs` silencieux n'enregistrent pas les pièces référencées modifiées en mémoire.
- Le mode rapide du serveur fige la vue du document actif au début du script : sur un plan, `AutoBalloon5` et les sélections échouent. `eclate_auto` dégèle la vue (`ActiveView.EnableGraphicsUpdate = True`).
- `SelectByID2("", "EDGE", x, y, ...)` sur un plan coûte 1,2 s par appel. Voie rapide (0,1 s) : arête de `View.GetVisibleEntities2(comp, 1)` + `Select4(False, sd)` avec `sd.View = vue` et `sd.X, sd.Y` en coordonnées FEUILLE : la flèche arrive exactement à ce point.
- Point le plus haut d'une pièce : `body.GetExtremePoint` dans la direction « haut de feuille » `(M[1], M[4], M[7])` de `ModelToViewTransform`.
- `AutoBalloon5` exige la vue sélectionnée (`SelectByID2(nom_vue, "DRAWINGVIEW", ...)`).
- Écrire un fichier puis `device_commit_files` moins de 20 s après peut envoyer l'ancienne version : attendre, puis vérifier le contenu côté PC.

Mode démo : seulement les questions imprimées par le script ; deux captures au plus ; une phrase par étape ; en cas d'échec ou de délai dépassé, le dire et passer au plan B (plan fini déjà ouvert).

## 0. Démarrage rapide — bibliothèque `eclate_lib.py`
La bibliothèque contient le code qui a fonctionné sur la revue du 30/11/2026 (9 plans). Toujours préférer ses fonctions à du code réécrit :
- lecture : `read_x3`, `read_drawing`, `asm_components` ;
- modèle : `set_cfg_props`, `exclude`, `hide_in_view` ;
- feuille : `fix_sheet`, `link_title` ;
- nomenclature : `new_bom`, `bom_rows`, `fill_bom` ;
- bulles : `balloons`, `arrange_row`, `static_balloon` ;
- fin : `note_points`, `rename_drawing`, `snap`.

Chargement : le serveur la charge dans chaque script (`L` et toutes ses fonctions sont présents). Copie partagée possible : un dossier listé dans la variable d'environnement `SW_ECLATE_DIRS` (avec son propre `eclate_config.py`).

### Enchaînement standard (un appel par étape)
1. `sw_ping`, puis lecture : X3, composants, plan existant. Si l'assemblage a déjà une vue éclatée cohérente, la réutiliser.
2. Modèle : exclusions, propriétés de configuration, vue, `fix_sheet`, `link_title`.
3. `new_bom`, puis `fill_bom(mapping)`.
4. `balloons(autoballoon=True)`, puis `balloons(autoballoon=False)` tant que `reste` n'est pas vide.
5. `arrange_row`, `note_points`, `save`.
6. Une seule capture finale ; une capture intermédiaire seulement après la création de la vue.

### Rythme
- Les règles déjà tranchées (§3, décisions D1 à D7 de l'Excel) s'appliquent sans poser de question.
- Le bilan à l'utilisateur ne contient que les cas nouveaux.
- Annoncer chaque étape en une phrase.
- Si un appel échoue ou dépasse 100 s : le dire immédiatement, ne pas relancer un script qui crée des objets, relire l'état en lecture seule.

### Pièges 2017 confirmés le 30/11
- `CustomPropertyView` d'une feuille ne se règle pas par l'API : réglage manuel par l'utilisateur. Pas de prise de contrôle du PC de travail.
- `TableAnnotation.Sort` est absent.
- `SetText` est sans effet sur une bulle : supprimer la bulle puis la recréer.
- Avant `InsertNote`, faire `ActivateSheet` puis `EditSheet`, sinon la note part dans la vue.
- `ExcludeFromBOM` est propre à chaque configuration.
- `GetComponents2` dépasse 140 s sur un adaptateur rail détaillé : lire seulement le texte de la table.
- Pour fermer, renommer et rouvrir un plan lourd, faire trois appels séparés.
- Ne fermer un plan qu'après « suivant ».

## Règles absolues
- **Enregistrer** des documents : autorisé. **Supprimer un fichier** : jamais sans accord explicite. Supprimer des annotations ou fonctions dans un document (bulles, étapes d'éclatement, lignes d'esquisse) : autorisé.
- Avant tout travail : test de connexion (§1). Échec ou délai dépassé → le dire immédiatement, ne pas relancer un script qui crée des objets ; au retour, relire l'état (lecture seule) puis compléter seulement ce qui manque.
- Ne jamais écraser une propriété existante différente sans le signaler. Vérifier qu'un fichier n'existe pas avant `SaveAs`.
- **Ne jamais renommer un fichier ni modifier son titre** sans instruction explicite. On ne fait qu'ajouter des propriétés. Dans le doute sur l'identité d'une pièce, saisir le code dans la cellule du plan plutôt que dans le fichier.
- Viser l'API SolidWorks 2017 (rév. 25.5). Vérifier une méthode dans `sldworks.tlb` avant de l'utiliser (§1.4). Absent en 2017 : AddExplodeStep2, AddRadialExplodeStep, Expand/Collapse de nomenclature, déplacement du point d'attache d'une bulle.
- Le pont coupe l'attente à ~140 s mais le script continue. Tout script long doit avoir un **budget de temps** et être **idempotent** (sauter ce qui existe déjà).

## 1. Connexion et outillage
Outils : `mcp__remote-devices__SolidWorks__sw_ping`, `sw_run_script(code)`, `sw_screenshot(width,height)` (charger via ToolSearch).
`state` est perdu quand le serveur redémarre (KeyError 'g') : relancer l'amorçage et retrouver plan/vue/table (`swApp.ActiveDoc`, `GetFirstView`→`GetNextView`, `GetTableAnnotations`).

### 1.1 Amorçage
```python
def g(obj, name, *args):            # méthodes sans argument exposées comme propriétés en late binding
    attr = getattr(obj, name)
    if args: return attr(*args)
    if hasattr(attr, "_oleobj_"): return attr      # objet COM : ne PAS l'appeler
    return attr() if callable(attr) else attr
def setp(obj, name, *vals):          # put de propriété fiable
    d = obj._oleobj_.GetIDsOfNames(name)
    obj._oleobj_.Invoke(d, 0, pythoncom.DISPATCH_PROPERTYPUT, False, *vals)
def save(doc):
    e = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0); w = VARIANT(pythoncom.VT_BYREF | pythoncom.VT_I4, 0)
    return doc.Save3(1, e, w), e.value, w.value
NUL = VARIANT(pythoncom.VT_DISPATCH, None)
state.update(g=g, setp=setp, save=save, NUL=NUL)
print(g(swApp, "RevisionNumber"), g(swApp.ActiveDoc, "GetPathName") if swApp.ActiveDoc else None)
```
Activer un document : `swApp.ActivateDoc3(titre, False, 0, VARIANT(byref I4))`.

### 1.2 Pièges late binding (pywin32)
- Exposés comme propriétés (passer par `g`) : GetTitle, GetPathName, GetType, GetDocuments, ConfigurationManager, ActiveConfiguration, ActiveView, GetChildren, Name2, ReferencedConfiguration, IsSuppressed, GetModelDoc2, Transform2, GetSurface, GetCurve, IsCone, IsCylinder, IsCircle, CylinderParams, CircleParams, GetFaces, GetStartVertex, GetEndVertex, GetPoint, GetBox (face), FirstFeature, GetNextFeature, SelectionManager, CreateSelectData, CreateAutoBalloonOptions, CreateBalloonOptions, EditRebuild3, GetSpecificFeature2, ViewZoomtofit2, GraphicsRedraw2, GetActiveSketch2.
- **`SketchManager.InsertExplodeLineSketch` est une propriété : un `getattr` ouvre l'esquisse, un second la ferme.**
- `MathUtility.CreatePoint/CreateTransform` échouent → calcul à la main `p' = p·R + t` (ArrayData : R [0:9], t [9:12], échelle [12], mètres). Pour une orientation : modifier l'ArrayData d'un MathTransform existant.
- `IExplodeStep.GetComponentXform` renvoie un tuple.
- Puts de propriétés de vue de plan (`UseSheetScale`, `ScaleRatio`) ignorés → échelle de la FEUILLE.
- Références de composants périmées d'une session à l'autre → reparcourir l'assemblage.
- `Annotation.Select3` échoue ; sélectionner une note par `SelectByID2(f"{note.GetName}@{nom_vue}", "NOTE", 0,0,0, True, 0, NUL, 0)`.
- Pas de numpy côté serveur.
- Propriétés : `Get4/Get5` exigent des sorties byref : `v=VARIANT(VT_BYREF|VT_BSTR,""); r=VARIANT(VT_BYREF|VT_BSTR,""); cpm.Get4(nom,False,v,r)` → `r.value`. `GetNames` passe par `g`.
- Étendue vraie d'une pièce dans une direction quelconque (axes obliques, boîtes trop larges) : `body.GetExtremePoint(dx,dy,dz,0.0,0.0,0.0)` renvoie `(ok,x,y,z)` en coordonnées pièce (direction convertie dans le repère pièce, point ramené par `Transform2`).
- Étapes d'éclatement : `st._FlagAsMethod("GetComponentName","GetNumOfComponents")` puis `st.GetComponentName(j)`.
- `NameView` n'écrase pas une vue nommée existante : `asm.DeleteNamedView(nom)` d'abord.
- `View.GetOutline` peut rester faux après changement d'orientation : boîte de la vue = extrêmes (`GetExtremePoint` le long des axes feuille) projetés par `ModelToViewTransform`.
- `TableAnnotation.RowHidden` est inexploitable (lecture fausse, écriture qui masque d'autres lignes) : ne pas l'utiliser ; les lignes vides de fin ont une hauteur nulle.
- En mise en plan, `GetSelectedObjectsComponent4` renvoie None : ne pas s'en servir pour valider une sélection.

### 1.3 Énumérations (swconst 2017)
swDisplayMode_e 3 = ombré ; swBomType_e 1 pièces / 2 niveau sup. / 3 indentée ; swChildComponentInBOMOption_e **1 Masquer, 2 Afficher, 3 Promouvoir** ; swBalloonLayoutType_e 3 = haut ; swBalloonStyle_e 1 = circulaire ; swBalloonFit_e 2 = 2 car. ; swTableColumnTypes_e 201 n° pièce, 202 n° article, 203 qté ; swBalloonTextContent_e 1 = n° article ; type de sélection 12 = silhouette.

### 1.4 Vérifier une méthode 2017
`pythoncom.LoadTypeLib(r"C:\Program Files\SOLIDWORKS Corp\SOLIDWORKS\sldworks.tlb")` (swconst.tlb pour les énums) → GetTypeInfo(i) → GetFuncDesc(j) → GetNames(memid)[0].

## 2. Lire le produit (un seul script)
1. Comparer le document actif aux désignations X3.
2. Configurations (`GetConfigurationNames`) et vues éclatées existantes. Si plusieurs configs proches (« 90° » / « 90° + TIGE ») : activer chacune et **lister les différences de suppression** avant de choisir (« + TIGE » = autre version).
3. Parcours récursif : nom, fichier, config référencée, supprimé, ExcludeFromBOM, **Visible**, boîte (peut être None), option enfants en nomenclature, propriétés `REFERENCE`, `NOM DE LA PIECE`, `Description`, `DESIGNATION`, `CODE ERP`, `DESIGNATION ERP` (fichier + config).
4. **Les composants masqués comptent quand même dans la nomenclature.** Repérer : composants masqués (utiles à réafficher ou parasites à exclure), doublons (2 modules LED), sous-assemblages vides, propriétés contradictoires (REFERENCE d'un autre produit, Description recopiée).
5. Sans BOM X3 : la demander tout de suite et avancer sur ce qui n'en dépend pas.
6. **Confirmer la configuration avant tout travail** : la config active n'est pas forcément la bonne (ex. « axial droit » ouverte pour une patère radiale). Comparer ses pièces à X3 (plaque axiale vs radiale…) ; en cas d'écart, demander laquelle utiliser. Une config peut contenir des restes d'autres versions (patère d'encastrement, 2e plaque, écrou d'une autre version) : les lister et proposer « exclure + masquer dans la vue » (sans les supprimer du modèle, et sans les éclater).

## 3. Rapprochement ERP — STOP utilisateur
Tableau (SendUserMessage) : fichier SW | qté | code ERP | confiance | justification, + liste de ce que je fais par défaut. Puis AskUserQuestion (4 max) pour les douteux. Quantités SolidWorks font foi. Rien n'est écrit avant validation. Les points « à régler à la fin » restent sans code et sont rappelés au récapitulatif.
- Sûre : REFERENCE = code, Description = désignation, CODE ERP déjà écrit (pièces communes à la gamme).
- Probable : géométrie (boîte triée, rayon de tête) + élimination + nom de fichier (vis_fhc_m4-8 → code ERP de la vis TFHC M4x8).
- Douteuse : variante différente (LED, optique, Casambi/DALI), longueur différente, article absent d'un côté.

Décisions maison :
- Sous-assemblages ACHETÉS (rotule, COB, adaptateur rail) = 1 ligne. Regroupements (gamme rotule, moteur optique, optique + holder…) = à dissoudre.
- Récepteur plafond (`RECEIVER_NAMES`) : gardé dans la vue et la nomenclature (réintégré s'il était exclu), dernière couche de l'éclaté, signalé « absent de la BOM X3 » dans la note (décision D3c). Sous-assemblage vide, doublons, vis d'une autre version : exclus (+ masqués dans la vue).
- Poussoirs à bille (POUSS…, références de `SCREW_LIKE`) : traités comme des vis (radiaux ou axiaux selon leur axe).
- Option remplaçant une pièce (entretoise BAGUE COMP. 3MM / grille) : visible à côté, exclue, citée en VARIANTE de la pièce remplacée, bulle au numéro de cette pièce.
- Optique : ligne principale = optique modélisée ; autres faisceaux en VARIANTE (un par ligne, `\n`) si l'utilisateur donne les codes. COB : VARIANTE « Choisir selon T° Couleur ».
- Variante ERP disponible en config d'un sous-assemblage (module LED) : proposer de basculer.
- Composant qui *représente* un article sans l'être (connecteur générique pour le connecteur COB acheté) : code/désignation saisis dans la **cellule du plan**, pas dans le fichier. **Avant d'écrire dans un fichier, vérifier que son nom et ses dimensions correspondent exactement à la désignation ERP** (fichier « … M2x6 » ≠ VIS M2.5x6 ; vis HC M3x4 ≠ VIS ST 3x3 ; CHC M3x16 ≠ TF M3x25 ; longueur 7,5 ≠ 8) : sinon c'est une représentation → cellule. Propriété écrite à tort : `cpm.Delete2(nom)` puis save.
- **Conflit entre produits** : si le fichier porte déjà un `CODE ERP` différent de celui de ce produit (ex. un même tube M10x1 codé différemment pour le rail et pour la patère), **ne pas modifier le fichier** : saisir le code de ce produit dans la cellule du plan. Pour les éclatés, seule l'apparence de la pièce compte.
- Familles d'optiques interchangeables : `OPTICS` / `OPTIC_FAMILIES` de `eclate_config.py`.
- Câbles non modélisés : ignorés. Articles ERP non modélisés (écrous, tige, tube) : « à ajouter en CAO à la fin » sauf avis contraire.
- **Longueur différente entre CAO et X3 (vis, tige, tube) : X3 fait foi** (la BOM X3 est souvent initiée par la production). Code et désignation X3 dans la cellule du plan, fichier inchangé, pas de question ni de point à revoir.
- Propriété du fichier incohérente avec le code ERP (ex. REFERENCE d'une autre version de la pièce) : garder le code ERP sur le plan **sans modifier les propriétés** du fichier, et le signaler en note (décision D4).
- Article à option de longueur sans codes (tige de patère perroquet) : code X3 existant en ligne principale, VARIANTE « Longueur en option », renvoi en note à la décision D2.

## 4. Préparation du modèle
- Activer la config choisie : `asm.ShowConfiguration2(nom)` (rotule droite / tout coaxial ; rail E et patère axiale : « ROTULE RADIALE 90° »).
- `setp(comp, "Visible", 1)` ; `setp(comp, "ReferencedConfiguration", cfg)` ; `setp(comp, "ExcludeFromBOM", True)` **sur le composant vu depuis l'assemblage qui le possède** (imbriqué : passer par le sous-assemblage, config active) ; contrôler config par config.
- Sous-assemblage acheté sur une ligne : `ChildComponentDisplayInBOM = 1` dans SON fichier, seulement la config utilisée si les autres sont d'autres articles ; enregistrer.
- Pièces à éclater dans des regroupements imbriqués : `setp(comp, "Solving", 1)` (flexible) avant les étapes.
- Données ERP : `cpm.Add3("CODE ERP", 30, code, 2); cpm.Add3("DESIGNATION ERP", 30, des, 2)` puis save. Niveau fichier, sauf configs = articles différents (vis, LED) → niveau config. Lire avant d'écrire ; `IsOpenedReadOnly` ; ne pas toucher Description / nom de remplacement ; retirer les espaces de fin de X3.
- Cartouche : propriétés **de l'assemblage** `DESIGNATION` (TITRE) et `REFERENCE` (No. DE PLAN = code X3 du produit). Assemblage dédié au produit : niveau fichier. **Assemblage maître multi-produits** (beaucoup de configs) : écrire **au niveau de la configuration** utilisée (`CustomPropertyManager(cfg)`), pour ne pas changer le cartouche des autres plans.

## 5. Vue éclatée
- Axe : centres des boîtes. Plan normal à l'axe : les noms varient (« Plan de face » ou « Face », « Dessus », « Droite »…) → parcourir les fonctions `RefPlane` et lire leur normale (`GetSpecificFeature2.Transform`, ArrayData[6:9]).
- Sens de sortie de la lumière : il peut être vers −axe (ex. snoot à Z−) → empiler vers −axe (`ReverseDir` True, `d = max_couche − (min_précédent − écart)`) et, dans la vue nommée, inverser la ligne de l'axe (+0.7454, 0.0049, −0.6666) et une autre ligne pour garder det = +1.
- Vis : axe = plus grand cylindre (`CylinderParams[3:6]`) ; tête = face la plus large perpendiculairement à l'axe (une tête fraisée est un cône). Vis axiale : couche juste après la plus petite pièce qui contient sa tête, côté tête. Vis radiale : avec la pièce qui a un trou coaxial à la vis, jamais par boîte englobante (une pièce enveloppante comme le snoot contient le bout de toutes les vis ; la pièce fixe et le récepteur plafond peuvent porter le trou). Vis radiales (M4 patère→étrier, axe ⊥ axe principal) et pièces radiales (passe-fil) : identifier par l'axe du cylindre.
```python
g(asm, "CreateExplodedView")   # + étape vide « Chaîne1 » → cfg.DeleteExplodeStep("Chaîne1")
asm.ShowExploded2(True, nom_vue)
plane.Select2(True, 1)                                   # direction, marque 1
sd = g(selmgr, "CreateSelectData"); sd.Mark = 2; comp.Select4(True, sd, False)   # composants, marque 2
st = cfg.AddExplodeStep(dist_m, rev, rigide, False); st.Name = "Plaque"   # rigide=True : sous-assemblage acheté
```
- Couches dans l'ordre de montage depuis la pièce fixe (adaptateur rail, étrier, BOX…) vers la sortie de lumière : `déplacement = fin_précédente + écart − min_couche`, **écart 20 mm** (8-10 : pièces mal discernées). COB avant connecteur (le connecteur le bride), support d'optique avant optique.
- Pièces fixées à une couche (vis radiales, passe-fil) : dans la couche de leur pièce, puis étape radiale dédiée (une par sens, 20 mm). Directions quelconques (3 vis à 120°) : direction = leur propre face cylindrique ; vérifier que le rayon augmente, sinon refaire l'étape avec `ReverseDir` inversé. Option : couche de la pièce remplacée + étape latérale (60-80 mm) **vers une zone libre de la vue** (pas vers le bas si ça allonge la vue).
- **Éclaté à deux axes** (patère radiale : patère/rotule sur un axe, spot sur l'autre) : 1) le long de l'axe de fixation, depuis la pièce fixe (support) : patère, rotule, puis **tout le bloc spot en une étape** ; le dégagement du bloc se calcule sur la seule pièce située au-dessus de la rotule (plaque radiale), pas sur tout le bloc ; écart 15 mm sur cet axe si la place manque. 2) le long de l'axe du spot, la pièce qui reçoit la rotule (plaque) reste fixe : vis arrière vers l'arrière, le reste vers l'avant. Lignes : un axe par direction.
- **Composant ajouté après coup** (l'utilisateur réactive une tige supprimée) : il n'a aucune étape et reste noyé dans l'assemblage. Lui donner sa couche à sa place dans l'ordre de montage : supprimer toutes les étapes et lignes, tout recréer, vérifier, enregistrer ; côté plan, reconstruire, recentrer la vue, refaire les cellules propres au produit et **toute la séquence de bulles §6.4**.
- Vérifier que chaque pièce s'est déplacée de la valeur prévue (boîtes avant/après).
- Pas de modification de distance en 2017 : pour re-espacer, supprimer étapes (ordre inverse) et lignes, recréer.
- Lignes : `sm = g(asm,"SketchManager"); _ = getattr(sm,"InsertExplodeLineSketch"); sm.AddToDB = True; sm.CreateLine(...m); sm.AddToDB = False; _ = getattr(sm,"InsertExplodeLineSketch")`.
  Axe (fixe → début du snoot éclaté) ; vis axiales : pointe éclatée → taraudage dans la pièce réceptrice éclatée ; vis radiales : ligne **coudée** (radiale jusqu'à la paroi éclatée, puis vers le taraudage de la pièce fixe) ; pièce radiale : segment vers son logement ; pas de ligne pour une option. Effacer : ouvrir l'esquisse, `seg.Select4(True, NUL)`, `Extension.DeleteSelection2(0)`.
- Enregistrer l'assemblage.

## 6. Mise en plan
Modèle : `DRW_TEMPLATE` ; nomenclature : `BOM_TEMPLATE` (table avec colonnes CODE ERP / DESIGNATION ERP) ; fond de plan : `SHEET_FORMAT` — tous dans `eclate_config.py`.

### 6.1 Orientation : vue nommée
```python
mv = g(asm, "ActiveView"); ori = g(mv, "Orientation3"); a = list(g(ori, "ArrayData"))
a[0:9] = [0.1571, 0.9705, 0.1829,  -0.6478, 0.2410, -0.7227,  -0.7454, -0.0049, 0.6666]   # axe spot = Z (+Z snoot → gauche), Y = transverse penté
setp(ori, "ArrayData", VARIANT(pythoncom.VT_ARRAY | pythoncom.VT_R8, a)); setp(mv, "Orientation3", ori)
asm.NameView("ECLATE PLAN"); save(asm)
```
Lignes = images des axes modèle X, Y, Z ; axe du spot → (−0.7454, −0.0049, ±…) ; det = +1. Adapter si l'axe du spot n'est pas Z.
Axe du spot = Y (snoot +Y à gauche), fixation = Z vers le bas de la feuille : `[0.6478, -0.2410, 0.7227,  -0.7454, -0.0049, 0.6666,  -0.1571, -0.9705, -0.1829]`. Axe Z avec snoot vers −Z : `[0.1571, 0.9705, 0.1829,  0.6478, -0.2410, 0.7227,  0.7454, 0.0049, -0.6666]`.
**Éclaté à deux axes non parallèles** (patère perroquet : axe spot Z, axe de fixation à 45° dans le plan XZ) : avec l'iso maison les deux branches s'écartent trop en hauteur (seul 1:5 tient). Vue « aplatie » : bissectrice b des deux branches horizontale vers la gauche, nb = normale à b dans le plan des branches, sx = −b, sy = cos t·nb + sin t·Y, sd = sx × sy, t ≈ 65° ; lignes de la matrice = (X·sx, X·sy, X·sd), (Y·…), (Z·…). Sur la patère perroquet : 1:2, ~200 × 115 mm, toutes les pièces lisibles.
Contours magenta dans la vue = esquisses de composants (même masqués) → `dr.SetUserPreferenceToggle(196, False)` (swDisplaySketches), à faire dès la création du plan.
```python
dr = swApp.NewDocument(drwdot, 0, 0, 0)
v = dr.CreateDrawViewFromModelView3(asm_path, "ECLATE PLAN", 0.21, 0.13, 0)
v.ReferencedConfiguration = cfg; v.ShowExploded(True); v.SetDisplayMode3(False, 3, False, True); v.SetDisplayTangentEdges2(2)
```
Vérifier `ModelToViewTransform`. Masquer dans la vue : `RootDrawingComponent` → enfants → `dc.Visible = False`.

### 6.2 Échelle et position
- Échelle de la FEUILLE : `sheet.SetProperties2(8, 12, num, den, True, 0.42, 0.297, True)` ; mesurer `GetOutline` à 1:1, 2:3, 1:2 ; largeur utile ≈ 396 mm ; la zone sous la rangée de bulles va jusqu'à 62 mm **côté droit seulement** (cartouche) ; un débordement à gauche (option sous la vue) est acceptable. Prendre la plus grande qui tient et contrôler à l'écran.
- Position : `v.Position` = origine de la vue → décaler par (cible − centre de GetOutline) ; centre x ≈ 212 mm ; haut de vue = bas de table − 24 mm.

### 6.3 Nomenclature
```python
bt = v.InsertBomTable4(False, 0.020, 0.287, 1, 2, cfg, modele, False, 0, False)
bf = g(bt, "BomFeature"); setp(bf, "TableType", 3); setp(bf, "NumberingTypeOnIndentedBOM", 2)
bf.SetConfigurations(True, VARIANT(VT_ARRAY|VT_BOOL, [True]), VARIANT(VT_ARRAY|VT_BSTR, [cfg]))   # TableType=3 change la config !
```
- S'il n'y a **aucun regroupement à dissoudre** (sous-ensembles achetés déjà en « Masquer »), rester en « Niveau sup. » (type 2) : pas de changement de config, pas de Dissolve.
- Dissoudre en boucle les regroupements restants : `bt.Dissolve(ligne)` (indentée), relire après chaque dissolution.
- En dernier : `bt.SetColumnTitle(4, "QTE")`, `bt.SetRowHeight(r, 0.006, 0)`.
- `TotalRowCount` (RowCount ignore les lignes masquées) ; lignes vides de fin = artefacts sans effet.
- **Repérer une ligne par ses composants** (`GetComponents2(r, cfg)`), jamais par index : l'ordre change à chaque reconstruction et à la pose des bulles. Les saisies de cellules (`setp(bt, "Text", r, c, txt)`) suivent leur composant.

### 6.4 Bulles — flèche au point LE PLUS HAUT de chaque pièce (exigence utilisateur)
1. `AutoBalloon5` (Layout 3, Style 1, Size 2, IgnoreMultiple) : donne la **numérotation gauche→droite** et les emplacements de la rangée. Relever {n° → position} (et celle de la bulle « * » de l'option), puis supprimer toutes les bulles (sélection par nom + `DeleteSelection2`).
2. Pour chaque ligne : composants (`GetComponents2`), dépliés jusqu'aux pièces ; pour les articles multiples, prendre l'exemplaire le plus haut.
   - **Pièce simple (≤ 300 faces)** : point exact = max de la projection feuille sur les arêtes visibles `v.GetVisibleEntities2(pièce, 1)` ; cercle → centre + r·u (u = direction « haut de feuille » `(R[1], R[4], R[7])` projetée dans le plan du cercle), arête droite → sommets ; coordonnées pièce → assemblage par `Transform2` (reflète l'éclaté), → feuille par `ModelToViewTransform`.
   - **Pièce complexe (> 300 faces, ex. grille nid d'abeille, connecteur)** : ne pas lister ses arêtes (trop lent) ; sonder depuis le haut de sa boîte projetée, pas de 0,7 mm, x à 50/35/65 % de sa largeur.
   - **Corps principal seulement** : si la pièce a plusieurs corps, ne garder que les points dans la boîte de son plus gros corps (`GetBodyBox`), et sonder dans cette boîte (sinon la flèche du connecteur part sur un fil).
   - Poser : essayer les ~8 points exacts du plus haut au plus bas, puis la sonde : `SelectByID2("", "EDGE", x, y, …)` + `ext.InsertBOMBalloon2(bo)` (bo = `CreateBalloonOptions`, Style 1, Size 2, UpperTextContent 1). **Valider par le texte de la bulle = n° de l'article** : la sélection par point prend l'entité au premier plan, donc ce test garantit que la flèche arrive sur une partie VISIBLE de la bonne pièce. Sinon effacer la bulle et passer au point suivant. **Jamais de repli `arête.Select4`** : il accroche la flèche sur une partie cachée (flèches arrivées sur la patère au premier plan).
   - En dépliant jusqu'aux pièces, ignorer les composants masqués (`Visible` = 0) et ceux dont `GetBox` vaut None (sinon plantage). Garder la fonction dans `state` ; la redéfinir après un redémarrage du serveur.
   - Replacer la bulle à l'emplacement relevé : `g(nt, "GetAnnotation").SetPosition2(x, y, 0)`.
3. Option exclue : même recherche du point haut sur l'option, `dr.InsertNote(n° pièce remplacée)`, `nt.SetBalloon(1, 2)`, à l'emplacement de l'ancienne « * » (numéro statique).
4. Script idempotent (sauter les n° déjà bullonnés), budget ~45 s par appel, rappeler jusqu'à complétion. Ne PAS boucler `GetVisibleEntities2` sur un gros sous-assemblage (adaptateur rail > 140 s).
5. Contrôle : bulles 1..N + option, aucune flèche dans le vide. La ligne pointillée fléchée le long de la rangée est la ligne magnétique (non imprimée).
6. **Les bulles se posent en dernier** : déplacer la vue déplace aussi ses bulles (elles peuvent finir sur la table) → après tout repositionnement ou changement d'éclaté, refaire toute la séquence.
7. AutoBalloon peut intervertir deux emplacements : réattribuer les emplacements relevés par x croissant aux n° 1..N pour garder une rangée lue de gauche à droite.
8. Pièces lentes (module LED détaillé, support de lentille) : jusqu'à ~85 s chacune ; prévoir 2-3 appels.

### 6.5 Enregistrement
`g(dr, "Extension").SaveAs(r"<ECLATES>\ECLATE <PRODUIT>.SLDDRW", 0, 1, NUL, err, warn)` après `os.path.exists` ; ensuite `save(dr)`.

## 7. Contrôle final et récapitulatif
- Capture `dr.ViewZoomTo2(0, 0, 0, 0.42, 0.297, 0)` + `sw_screenshot` : table, bulles, cartouche (titre, n°, échelle), **rien de la vue sous le cartouche** (contrôler l'image, pas seulement `GetOutline`), pas de contours magenta, pièces bien séparées.
- Récapitulatif : fichiers enregistrés, modifications de modèles à effet hors du produit, points en suspens, propriétés incohérentes repérées.

## 8. Points à revoir, décisions à prendre, inventaire
- **Tout ce qui demande une revue manuelle va en note directement sur le plan SW** : bloc « POINTS A REVOIR » (Arial 2,5 mm) dans une zone libre de la feuille, une ligne par point avec le n° de repère de la nomenclature (à recaler après les bulles, la numérotation change). Ne pas y mettre ce qui suit la règle « X3 fait foi » (longueurs).
- **Choix généraux** (cas qui dépassent un plan) : ne pas trancher seul. Les inscrire dans l'onglet « Décisions à prendre » de l'Excel de suivi (N° Dn, sujet, constat, cas rencontrés avec code produit et repère, options possibles ; colonnes Décision / Responsable / Date laissées vides pour la réunion vues éclatées), et dans la note du plan renvoyer au numéro : « … -> décision D1 ». En-tête de la note : « POINTS A REVOIR (décisions : Excel planning vues éclatées, onglet « Décisions à prendre ») ».
- Décisions ouvertes au 30/11/2026 : D1 gestion des variantes dans la BOM X3 (bague/grille, optiques, COB, adaptateurs court/long) ; D2 options de longueur (tige, rallonge) ; D3 articles non modélisés (drivers, câbles, petites pièces) ; D4 propriétés CAO incohérentes avec le code ERP ; D5 un plan par code ou plusieurs variantes par plan ; D6 plans à l'ancien format ; D7 écarts probables côté X3. Un nouveau cas général → nouvelle ligne Dn.
- Après chaque plan : mettre à jour l'onglet « Inventaire éclatés » (statut, fichier, feuille, assemblage, config, cartouche, incohérences SW/X3, points à revoir avec renvoi Dn).