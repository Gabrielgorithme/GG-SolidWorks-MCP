---
name: "solidworks-2017-plan-fabrication"
description: "Faire le plan de fabrication (définition pour sous-traitant) d'une pièce dans SolidWorks 2017 via GG-SolidWorks-MCP sw2017."
---

# Plan de fabrication pièce — SolidWorks 2017

Objectif : un plan **au moins aussi lisible et aussi rapide que celui de l'utilisateur** (environ 5 min, 6 à 8 appels pour une pièce simple).
Références : un plan de la pièce de révolution de référence à deux feuilles :
- **Feuille2** = version de l'utilisateur (mise en page et style à suivre) ;
- **Feuille1** = version Claude refaite avec ce skill (11 min, 14 appels).

Réponds dans la langue de l'utilisateur. Décider la mise en page **avant** de créer quoi que ce soit, pas d'exploration en cours de route.
Amorçage, pièges du late binding, règles d'enregistrement, interdiction de supprimer ou renommer des fichiers : voir `solidworks-eclate-nomenclature-erp` §1. La version 25.5 correspond à **SW 2017**, pas à 2025. Un `save` qui renvoie l'avertissement 4 est normal.

## 1. Lire et classer (1 script, lecture seule)
- **Couper la saisie de cote à la création** : `swApp.SetUserPreferenceToggle(10, False)` (swInputDimValOnCreate). Sinon `AddDimension2` ouvre la boîte « Modifier » et bloque le script, et l'utilisateur doit cliquer ✓.
- Propriétés : `cpm.Get4(n, False, VARIANT byref BSTR, VARIANT byref BSTR)` (Get5 échoue). Lire aussi le corps, la boîte et les plans déjà existants.
- Faces du corps (`CylinderParams` : origine, axe, rayon ; aire / 2πr = longueur ; `PlaneParams`) → **classement des formes** :
  - cylindres coaxiaux à l'axe principal : à placer dans la **coupe le long de l'axe** ;
  - cylindres d'axe radial (taraudage, passage de câble) : à placer dans une **coupe perpendiculaire à l'axe** à leur hauteur, ou dans une **vue projetée** qui les voit de face ;
  - cylindres parallèles à l'axe hors de l'axe (perçages, encoche) et congés de collerette : visibles dans la coupe perpendiculaire (qui regarde vers la collerette) ;
  - plans hors révolution (méplat) : distance à l'axe.
  
  Les cotes des fonctions servent à vérifier les valeurs, pas à coter. Noter, pour chaque forme, un point **sur son arête** et son centre : ce sont eux qui serviront à sélectionner.
- Questions (AskUserQuestion, 4 au maximum) : destinataire (sous-traitant ou usinage interne), matière (propriété MATIERE ou matériau SW incohérent), dossier d'enregistrement, tolérances (ISO 2768 m seule ou cotes fonctionnelles).

## 2. Vues (1 script, puis 1 capture)
Modèle : le `.drwdot` A3 ISO 2768 m de l'utilisateur (son dossier de modèles). Dès la création : `dr.SetUserPreferenceToggle(196, False)`.
A3, **échelle 1:1** dès que la pièce fait moins de ~80 mm (sinon 1:2 ou 2:1). Plus de vues plutôt que plus grandes.

Mise en page type pièce de révolution (centres en mm, validés sur la pièce de référence) :
```
                 [dessus 190,248]
[K-K 87,164] [face *Face 190,164] [droite 282,164] [J-J 362,164]
                 [dessous 190,76]
```
```python
sh.SetProperties2(8,12,1,1,True,0.42,0.297,True)
vf = dr.CreateDrawViewFromModelView3(part, "*Face", 0.190, 0.164, 0)   # si échelle ≠ 1 : setp(vf,"ScaleDecimal",1.0)
def proj(x, y):
    dr.ClearSelection2(True); ext.SelectByID2(vf.GetName2, "DRAWINGVIEW", 0,0,0, False, 0, NUL, 0)
    return dr.CreateUnfoldedViewAt3(x, y, 0, False)
def section(v, p1, p2, x, y, lab):   # p1, p2 en coordonnées feuille
    dr.ActivateView(v.GetName2); sm = dr.SketchManager
    a = tosk(v, *p1); b = tosk(v, *p2)          # tosk = ((X-pos_x)/éch, (Y-pos_y)/éch), GetXform
    sm.AddToDB = True; l = sm.CreateLine(a[0],a[1],0,b[0],b[1],0); sm.AddToDB = False
    dr.ClearSelection2(True); l.Select4(False, NUL)
    return dr.CreateSectionViewAt5(x, y, 0, lab, 0, NUL, 0)
```
- Vues projetées : la position décide de la direction (projection européenne). Ne garder que celles qui montrent quelque chose (vue du dessus = passage de câble 10 R2).
- Coupe K-K : ligne verticale ±45 mm au centre de la vue de face.
- Coupe J-J : ligne verticale dans la vue de droite à `m2s(vr, (0, 0, z_trou))`. Elle montre le trou radial dans sa vraie direction et les formes de la collerette, dans la même orientation que la vue de face. Elle remplace les coupes alignées, absentes de l'API 2017 (`IsAligned` reste False), et les coupes pivotées ou recadrées.
- Coordonnées d'esquisse d'une vue : `((X − pos_x)/éch, (Y − pos_y)/éch)` avec `pos_x, pos_y, éch = v.GetXform`, puis rotation de −v.Angle si la vue est pivotée. Des coordonnées de feuille directes placent les lignes hors de la pièce, et la coupe sort sans hachures.
- `m2s(v, p)` : `ModelToViewTransform.ArrayData` → R[0:9], t[9:12], échelle [12] ; feuille = p·R·éch + t (p en mètres).
- Déplacer une vue : `setp(v, "Position", VARIANT(VT_ARRAY|VT_R8, [x, y]))`. Le cadre A3 est à x = 20 mm.
- `dr.EditDelete` ne supprime rien → `SelectByID2(nom, "DRAWINGVIEW")` + `Extension.DeleteSelection2(0)`, puis relister les vues. Une coupe supprimée laisse sa ligne de coupe orpheline (`v.GetSectionLines`, `GetSectionView` vaut None) → `SelectByID2("Ligne de coupeN", "SECTIONLINE")` + Delete.
- Si un recadrage est vraiment nécessaire : 4 lignes **sans** AddToDB (pour que les extrémités fusionnent), les sélectionner, puis `v.Crop` (s'exécute comme une propriété). Rotation de vue : `setp(v, "Angle", rad)`.
- Créer toutes les vues, enregistrer, puis faire **une** capture. Valider la mise en page avec l'utilisateur si elle diffère du modèle.

### Mise en page type équerre ou tôle pliée (validée en 4 appels)
- Face (`*Face`) au centre (130,165) ; vue projetée au-dessus (130,245) = face de la semelle (oblongs, chanfreins) ; vue projetée à droite (225,165) = profil en L (épaisseurs, R intérieur et extérieur, longueur) ; isométrique ombrée en haut à droite (335,215), `ScaleDecimal` 1. Pas de coupe nécessaire si tout débouche.
- Dans le script des vues, imprimer `m2s` de l'origine et de +10 mm sur x, y et z pour chaque vue : ça donne l'orientation réelle des vues projetées avant de coter. La lecture des faces peut se tromper sur quelle partie est la semelle (la vue isométrique tranche).
- Arcs et oblongs : sélectionner l'arc d'extrémité = cote à son centre, donc les chaînes d'oblongs se font de centre à centre (5 / 8 / 14 / 8) et l'écartement est l'entraxe (60).
- Chanfreins d'angle : note « 2 x 45° (x2) » avec ligne de repère sur l'arête du chanfrein. Taraudages : note « M3 (x3) à 120° » sur l'arête du trou, et entraxe depuis l'arc extérieur concentrique.
- Toléré par l'utilisateur : quelques textes à replacer à la main (chaînes serrées). Ne pas multiplier les passes de retouche.

## 3. Cotation (1 script, puis 1 retouche)
- **Ne pas importer les cotes du modèle** (InsertModelAnnotations) : elles ramènent des cotes de construction, avec des lignes de rappel qui ne s'accrochent à rien. Seulement des cotes de dessin sur les arêtes, comme l'utilisateur.
- **Fonction D(clé, vue, candidats, type, xtexte, ytexte, attendu, préfixe, suffixe, précision)**, en un seul script pour toutes les cotes :
  1. `ViewZoomTo2` sur le contour de la vue (+4 mm) **avant** de sélectionner. La tolérance de sélection est en pixels : en vue complète de la feuille, 8 cotes sur 23 ont accroché la mauvaise arête.
  2. Pour chaque jeu de points candidat : `SelectByID2("", "EDGE", m2s…)`, puis `dr.ActivateView`, puis `AddDimension2`, `AddHorizontalDimension2`, `AddVerticalDimension2`, `AddDiameterDimension2` ou `AddRadialDimension2`.
  3. **Valider la valeur contre l'attendu.** Si elle est fausse, supprimer la cote (`SelectByID2(f"{ann.GetName}@{vue}", "DIMENSION")`, jamais par position) et essayer le candidat suivant (symétrique en bas, autre z, etc.).
  
  Toujours fournir des coordonnées de texte réelles, jamais 0. `Annotation.Select3` échoue.
- Points de sélection : **sur l'arête, à ≥ 1 mm de toute autre arête** (trou Ø3,2 sous la collerette, rainure, marche de 1 mm…), sinon la sélection prend l'arête voisine. Les arêtes courtes (paroi de 1,7 mm entre rainure et lamage) se visent en leur milieu exact.
- **Silhouettes** : les génératrices d'un cylindre vu de côté ne sont pas des EDGE (`SelectByID2` échoue). Le contour d'un trou radial est une courbe d'intersection (type 3004) que SolidWorks refuse de coter. Pour positionner un trou radial dans une vue de côté :
  1. `CreatePoint` en esquisse (AddToDB) au centre calculé ;
  2. sélectionner le point par `Select4` et l'arête circulaire de bout prise dans `v.GetVisibleEntities2(NUL, 1)` ;
  3. `AddVerticalDimension2` ou `AddHorizontalDimension2`.
  
  Point libre = pas de boîte « Rendre la cote pilotée ? », qui apparaît quand on cote un point déjà contraint.
- Un arc sélectionné cote à **son centre** : positionner encoches et perçages depuis l'arc extérieur concentrique. Points d'arc : centre + r·(direction vers la matière retirée). Congé entre un méplat et un cercle : direction du centre vers le coin méplat/cercle.
- Angle : 2 axes d'esquisse (`CreateCenterLine`, AddToDB) dans la coupe perpendiculaire (axe vertical et axe du trou) + AddDimension2.
- Trou vu en coupe longitudinale : sélectionner ses 2 génératrices, puis `dr.InsertCenterLine2` (propriété), et coter `CENTERLINE` ↔ arête.
- Taraudage : sélectionner une arête du trou (axe du trou ± rayon de perçage), puis `dr.InsertNote("M4")` crée une note avec ligne de repère.
- Style de l'utilisateur :
  - Ø en coupe = cote verticale entre génératrices + `SetText(1, "<MOD-DIAM>")` (un préfixe écrase le Ø s'il n'est pas remis) ;
  - longueurs **en chaîne** dans l'ordre d'usinage (50 / 8,5 / 3,5) + longueur totale au-dessus ;
  - quantité en suffixe `SetText(2, " (x3) équirépartis")` ;
  - rayons `R` ;
  - `SetPrecision3(2, -1, -1, -1)` pour les cotes non rondes.
- **Placement des textes** (`GetAnnotation.SetPosition2`) : le texte d'une cote verticale est horizontal et centré sur sa ligne de cote. Prévoir ≥ 10 mm entre deux Ø parallèles, ou mettre les Ø intérieurs **dans l'alésage**. Garder les cotes internes à l'alésage (profondeur 15) à distance des textes Ø. Ne pas poser un texte sur une zone hachurée.
- Placements : partir des positions du plan de référence (relevées avec `GetAnnotation.GetPosition`) plutôt que de les inventer ; chaîne au-dessus de la vue, totale encore au-dessus, Ø en dehors du contour, texte à au moins 10 mm des autres.
- **Checklist de complétude** (à cocher dans le récapitulatif) :
  - tous les Ø intérieurs et extérieurs ;
  - toutes les longueurs et profondeurs (lamage, alésage, rainure) ;
  - chaque trou : Ø, position (entraxe, angle, position axiale), quantité ;
  - méplats, encoches, congés ;
  - formes radiales : largeur, rayons, profondeur ;
  - longueur totale.

## 4. Finition et contrôle
- Notes (`dr.EditSheet`, puis InsertNote en (26, 60) mm) : arêtes vives cassées 0,2 x 45° maxi, taraudage débouchant, finition.
- **Auteur** : le nom de l'utilisateur en texte fixe dans son modèle A3/A4. **Toujours prendre le modèle dans son dossier** : d'autres dossiers peuvent avoir des fichiers du même nom qui affichent le DESSINATEUR de la pièce. Vérifier dans le cartouche après création. Si un vieux dessin affiche un autre nom : `dr.EditTemplate`, note dont `PropertyLinkedText` contient `DESSINATEUR` → `'<FONT size=8PTS>NOM P.'`, puis `dr.EditSheet`. Ne jamais modifier la pièce pour ça.
- Cartouche : lit `$PRPSHEET` DESIGNATION (TITRE), Finish/Finition, MATIERE, REFERENCE, DESSINATEUR, DATE. NOM DE LA PIECE et FINITION/PEINTURE ne remontent pas : proposer d'ajouter DESIGNATION et Finition à la pièce (ajout seulement).
- Captures : `ViewZoomTo2(-0.01, 0, 0, 0.43, 0.297, 0)`. La fenêtre coupe la droite de la feuille, donc faire une 2e capture zoomée sur la droite. Corriger les chevauchements en **un seul** passage de `SetPosition2`.
- Vérifier :
  - aucune ligne de rappel dans le vide ;
  - rien sur le cartouche ou hors du cadre ;
  - aucune cote en double ;
  - checklist complète.
  
  Enregistrer (`save`) après chaque étape.