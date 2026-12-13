# Réunion 1 — Rapport du « gardien de la méthode du prof »

Sources vérifiées : sujet (.docx), Conclusion (.docx), Chapitre 1 (.pdf), corrigé fil rouge parties 1-2 (`0da57d2b…`), corrigé partie 3 (`00878d3f…`, abrégé **P3**), fichiers bruts Machines/Réparations, base d'examen (`27c0c0e0…`). Analyse faite sur le XML décompressé et avec openpyxl. Aucun fichier source modifié.

---

## 1. La « méthode du prof », extraite des fichiers (avec preuves)

### 1.1 Structure du classeur (P3, `xl/workbook.xml`)
- Ordre des onglets : `Reporting` | `Calculs intermédiaires` | `Locations` (base enrichie) | `Client` | `Machines` | `Réparations` ; l'ancien onglet `TCD` est **masqué** (state="hidden").
- Couleurs d'onglet : Reporting = thème accent4, Calculs intermédiaires = vert (FF92D050), Locations = thème 3.
- Zone d'impression définie sur le reporting : `Reporting!$C$1:$T$41`. Quadrillage masqué sur le reporting (`showGridLines="0"`).
- **Indice très fort sur le corrigé de l'examen lui-même** : la base d'examen garde une liaison externe vers `Corrigé_examen_COBUPRO.xlsx`, dont les onglets s'appellent `Produits, Clients, Reporting commercial, Calculs intermédiaires, Ventes (2), Commercial (2)` (`xl/externalLinks/externalLink1.xml`). Le prof a donc fait **exactement** la structure de P3 : un onglet « Calculs intermédiaires » + un onglet « Reporting commercial ». Il a aussi retouché `Commercial`, d'où « Commercial (2) ».
- **Deuxième indice** : la base contient le nom défini `Source = DECALER(#REF!;;;NBVAL(#REF!);NBVAL(#REF!))` (global et local à Questions). Le corrigé du prof utilise donc une **plage nommée dynamique DECALER/NBVAL** comme source des TCD, et **pas un Tableau Excel**.

### 1.2 Base de données : plage simple, pas de Tableau Excel
- Aucun `xl/tables/*.xml` dans les deux corrigés. La source des caches est une plage fixe : `<worksheetSource ref="A1:W471" sheet="Locations"/>` (P3, pivotCacheDefinition3), et `A1:G471 sheet="base de données"` dans le corrigé 1-2.
- Un filtre automatique est posé sur les bases (`_FilterDatabase Locations!$A$1:$W$471`).
- Les en-têtes sont en clair, sur une ligne, sans fusion.

### 1.3 Nettoyage (brut → corrigé)
- Machines brut : `Prix d'achat` = **texte** "5000.00" sur les 470 lignes. Dans P3, la colonne D d'origine est **conservée** et une nouvelle colonne `E "Prix d'achat 2"` est ajoutée : nombres saisis en **valeurs** (470 entiers, pas de formule), format `#,##0.00`. C'est la méthode : **garder la colonne brute et ajouter une colonne convertie à côté**.
- Les tables de référence sont enrichies sur place : `Client!D2 =GAUCHE(C2;2)` (département) et `Machines!F2 =SOMME.SI(Réparations!C:C;Machines!A2;Réparations!D:D)`.
- Le Chapitre 1 et la Conclusion (étape 2) demandent : « Pas de titres intermédiaires, de sous totaux, de lignes vides ou de cellules fusionnées » et des « types cohérents ».

### 1.4 Enrichissement : formules exactes de P3 (`Locations`, ligne 2)
| Col | Intitulé | Formule (version FR) |
|---|---|---|
| J | compteur de clients par agent | `=SI(NB.SI.ENS($G$2:G2;G2;$F$2:F2;F2)=1;1;0)` |
| K | Nom client | `=SIERREUR(RECHERCHEV($G2;Client!$A$1:$D$110;2;FAUX);"Non renseigné")` |
| L | Département client | `=SIERREUR(RECHERCHEV($G2;Client!$A$1:$D$110;4;FAUX);"Non renseigné")` |
| M | Marque machine | `=RECHERCHEV(H2;Machines!$A$1:$F$471;2;FAUX)` |
| N | Type de marque | `=SI(OU(M2="HYSTER";M2="MITSUB");"Marque concessionnaire";"Autre marque")` |
| O | Durée location | `=STXT(D2;6;2)` |
| P | date de fin | `=MOIS.DECALER(C2;O2)` |
| Q | durée restante | `=(ANNEE(P2)-2026)*12+MOIS(P2)-10` |
| R/S | Loyers restants / encaissés | `=Q2*I2` / `=I2*O2-R2` |
| T/U | prix d'achat / Réparations | `RECHERCHEV(...;5;FAUX)` / `=SI(E2="FU";RECHERCHEV(...;6;FAUX);0)` |
| V/W | Marge / Marge bénéficiaire | `=S2-T2-U2` / `=SI(V2>=0;"oui";"non")` |

Ce qu'on en retient : le prof utilise RECHERCHEV(…;FAUX) sur une plage absolue **qui inclut la ligne d'en-tête**, souvent enveloppée dans `SIERREUR(…;"Non renseigné")`, ainsi que SI, OU, STXT, GAUCHE, ANNEE, MOIS, MOIS.DECALER, SOMME.SI et NB.SI.ENS en plage croissante (le « compteur »). **Aucun INDEX/EQUIV, RECHERCHEX ni NOMBREVALEUR** n'apparaît dans les corrigés. Les dates sont découpées par **colonnes formules** (ANNEE/MOIS) : il n'y a **aucun regroupement de dates** dans les TCD (pas de `fieldGroup` dans les caches). Les constantes sont écrites en dur dans les formules (2026, 10, 0,3).

### 1.5 TCD : réglages vérifiés dans le XML
**TCD du Reporting** (P3 pivotTable4/5/6) et TCD des parties 1-2 :
- `showDrill="0"` : boutons développer/réduire masqués ; `showDataTips="0"` : info-bulles masquées ; `showHeaders="0"` : en-têtes / légendes des champs masqués. Le Chapitre 1 p.29 le dit : « Les boutons développer/réduire, les info-bulles contextuelles et les légendes des champs ont été décochées ».
- `useAutoFormatting` absent sur les 12 TCD : « ajuster automatiquement la largeur des colonnes » est **décoché** (consigne du Chap.1 p.35).
- `missingCaption="0"` : cellules vides affichées **0** (pivot4 de P3, pivot2/3 du corrigé 1-2).
- `rowGrandTotals="0"` : total général supprimé sur certains tableaux (TCD commerciaux de P3, client du corrigé 1-2).
- Style **`PivotStyleMedium12`** sur tous les TCD visibles, `PivotStyleMedium7` sur les TCD de Calculs intermédiaires. Les TCD qui restent en coulisses gardent en-têtes et boutons.
- Disposition compacte par défaut. **Forme tabulaire** (`compact="0" outline="0"`) dès qu'il y a 2 champs en lignes (TCD client × commercial du corrigé 1-2, et Chap.1 p.37 « mettez le tableau sous forme tabulaire »).
- **Champs de valeur renommés** (« Loyer / mois », « Nb contrats », « Loyer moyen », « % CA », « Rang »), au format `#,##0 "€"` (numFmt 164, monétaire sans décimale) ou `0.00%`. Petit piège : le nom d'un champ de valeur ne peut pas être identique au nom du champ source, d'où « Loyer / mois » face à « Loyer mensuel », ou l'espace en tête dans « ␣Loyers à encaisser ».
- **Éléments renommés dans le TCD** : `<item n="Contrat économique" x="0"/>` (EC → libellé clair, Chap.1 p.34).
- **% du total** : `showDataAs="percentOfCol"` (« % CA »).
- **Rang** : champ de valeur affiché en `pivotShowAs="rankDescending"` (« Rang du plus grand au plus petit »), avec Nom client comme champ de base.
- **Top** : filtre de valeur sur le champ en lignes, `<top10 val="10"/>` (Top 10, P3 pivot6) ou `<top10 percent="1" val="80"/>` (80 %, corrigé 1-2). Il est toujours combiné à un **tri décroissant** (`sortType="descending"` + `autoSortScope` sur la valeur).
- **Champs calculés** : `formula="0.3*'Loyer mensuel'"`, `'Loyers restants'+'Loyers encaissés'`.
- **Comptage de valeurs distinctes** (« Nb clients ») : **somme de la colonne compteur** NB.SI.ENS, et non un « nombre de ».

### 1.6 Onglet « Calculs intermédiaires » et KPI
- On y trouve 3 TCD (pivot7/8/9) : **un TCD KPI sans champ en lignes** (H5:K6, 4 valeurs) et les **TCD sources des graphiques** (Type de marque > Marque ; Département trié décroissant).
- KPI : 3 **ellipses** posées sur le Reporting avec `textlink` vers les cellules du TCD KPI (`'Calculs intermédiaires'!$J$6`, `$I$6`, `$K$6`), c'est-à-dire une **référence directe à la cellule**, sans LIREDONNEESTABCROISDYNAMIQUE. Le libellé du KPI est saisi dans une cellule au-dessus (I7 « Loyers Totaux », M7, Q7).
- Le KPI de marge utilise la **somme de la colonne Marge de la base** (fld 21), pas un champ calculé.

### 1.7 Graphiques, segments, mise en forme
- Graphiques **croisés** construits sur les TCD de *Calculs intermédiaires* puis posés sur le Reporting : `chart1` = secteurs (pieChart) « % loyer mensuel par marque », `chart2` = **barres horizontales** groupées (`barDir="bar"`) « Origine des clients (en loyer mensuel) » avec **étiquettes de données** (`showVal=1`). Un titre est placé dans chaque graphique. Pas de graphique combiné dans les corrigés.
- **Segments** : `Agence` et `Marge bénéficiaire`, chacun connecté aux **6 TCD** (3 du Reporting et 3 de Calculs intermédiaires, y compris le TCD KPI) via `slicerCachePivotTable` ; style `SlicerStyleLight4`. Comme tous les TCD partagent un seul cache (cache 3), un segment peut piloter tout le reporting.
- **Titres en formes** : un rectangle-bandeau titre (accent4 lumMod 75 %, 18 pt) et des rectangles sous-titres par bloc (accent4, 12 pt), comme le demande le Chap.1 p.29 (« un titre à chaque tableau grâce à une simple insertion de forme et de texte »). Palette **monochrome** construite sur une seule couleur de thème (accent4 = orange/or du thème Office ; le Chap.1 montre une version verte).

---

## 2. Revue du plan v1, point par point

### Diagnostic
| Point | Verdict | Commentaire |
|---|---|---|
| Granularité 1 ligne = 1 commande = 1 produit | CONFORME | Vérifié : 1 488 lignes valides et 1 488 n° de commande uniques. C'est l'étape 1 de la boucle « Comprendre ». À **écrire** dans le classeur (cellule de commentaire ou réponse), car le prof l'attend. |
| « 18 sous-totaux + 1 total » = 19 lignes | **À CORRIGER** | Il y a en réalité **17 sous-totaux (P001→P017) + 1 « total génétal » = 18 lignes** (lignes 93, 166, …, 1506, 1507). 1 506 − 18 = 1 488. |
| PU en texte (1 493 textes / 13 nombres) | CONFORME | Vérifié. Aucun espace parasite ni virgule. Formats rencontrés : 99.99, 999.9, 9999.99… |
| Dates en numéros de série | CONFORME | Il suffit d'un format Date courte. |
| Objectif C002A = 99 999,99999 | CONFORME | À corriger en 100 000 (avec une note), ou laisser puisque l'affichage est identique ; mieux vaut corriger, pour la « cohérence ». |
| Lien externe + nom « Source » en #REF! | CONFORME (suppression) | **Mais** voir l'Enrichissement : il faut **recréer** `Source` correctement, et non simplement le supprimer. |
| Période 01/2025 → 10/2026 | CONFORME | Ajouter : 2026 = 10 mois **et** objectif 2026 annuel, d'où un taux de réalisation 2026 non comparable tel quel. |

**Pièges supplémentaires trouvés :**
1. **Les lignes de sous-total servent de contrôle de cohérence** : leur dernière valeur égale exactement le CA du produit, et le total vaut **CA = 1 665 368,92 € et Qté = 5 891**. Après nettoyage, la somme de la colonne CA retombe exactement sur ce montant (vérifié). Il faut l'afficher comme « contrôle » dans Calculs intermédiaires : c'est le critère « cohérence / absence d'erreurs grossières » du barème.
2. **Les 80 clients achètent tous dans les 3 régions** (80/80 clients sont multi-régions). La région est celle du **commercial**, pas celle du client. Il faut le dire dans les interprétations (Q2a, Q4b).
3. **Aucune ligne orpheline** : tous les produits, clients et commerciaux trouvent leur correspondance. Aucun PU n'est inférieur au prix d'achat, aucun doublon. Les quantités prennent les valeurs {1, 2, 3, 5, 10, 15, 20}.
4. L'onglet `Commercial` contient seulement 9 commerciaux (3 par région), avec des lignes vides jusqu'à 21.
5. Le TCD affichera un `#DIV/0!` pour le taux de réalisation si l'objectif vaut 0 dans une case : régler l'option TCD « pour les valeurs d'erreur afficher : – ».

### Nettoyage
| Point | Verdict | Version « prof » |
|---|---|---|
| Supprimer les 18 lignes de sous-totaux et total | CONFORME | Filtre automatique sur « sous-total* », sélection, suppression des lignes. |
| PU via `=NBVAL(G2;".")` | **ERREUR BLOQUANTE** | `NBVAL` = NB.VAL/COUNTA : la formule renverrait 1 ou 2, pas le prix. La fonction voulue est **`=NOMBREVALEUR(G2;".")`**, qui fonctionne aussi pour les 13 cellules déjà numériques. Méthode prof : garder G brut et ajouter une colonne « Prix unitaire HT 2 » (même logique que « Prix d'achat 2 »). Le prof a converti en valeurs, mais la consigne exige « gardez les formules », donc formule = ÉCART ACCEPTABLE et préférable. Variante plus « cours » mais dépendante des paramètres régionaux : `=SUBSTITUE(G2;".";",")*1`. Je recommande NOMBREVALEUR. |
| Tableau Excel `T_Ventes` | **À AJUSTER** | Les corrigés n'ont **aucun Tableau Excel**, et le corrigé d'examen utilise `Source = DECALER(...;NBVAL;NBVAL)`. Version prof : laisser une plage simple + nom défini **`Source =DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1))`** comme source du TCD (ou plage fixe A1:Xn). Le Tableau Excel aurait en plus transformé les formules en références structurées (`[@Date]`), loin de la forme `$G$2:G2` du prof, et rendu le compteur NB.SI.ENS en plage croissante maladroit. |

### Enrichissement
| Colonne | Verdict | Remarque / forme prof |
|---|---|---|
| Année `=ANNEE(A2)`, Mois `=MOIS(A2)` | CONFORME | Pas de regroupement de dates dans le TCD : c'est exactement la méthode prof. Pour l'affichage, **renommer les éléments 1…12 en Janv…Déc dans le TCD** (comme EC → « Contrat économique »), ou garder les numéros. Éviter TEXTE(A2;"mmm"), qui trie par ordre alphabétique. |
| Produit, Famille, Prix d'achat (RECHERCHEV FAUX) | CONFORME | Forme exacte : `=SIERREUR(RECHERCHEV($D2;Produits!$A$1:$D$18;2;FAUX);"Non renseigné")`, avec plage absolue incluant l'en-tête. |
| Nom client RECHERCHEV | CONFORME | Même forme. |
| Segment client INDEX/EQUIV | ÉCART ACCEPTABLE | INDEX/EQUIV n'apparaît pas dans les corrigés. Cette colonne n'est pas exigée par le sujet, mais elle est utile pour Q3b/Q4b. Soit on la garde (fonction standard, défendable), soit, version prof, on ajoute dans `Clients` une colonne D = `=A2` pour rester en RECHERCHEV (le prof enrichit lui aussi ses tables de référence). À décider. |
| Nom commercial RECHERCHEV | CONFORME | |
| Région SI imbriqués + DROITE | CONFORME | Proche du `SI(OU(...))` du prof. Prévoir une dernière branche « Non renseigné » plutôt qu'un « sinon » implicite qui classe tout le reste en Champagne-Ardenne. |
| CA HT, Coût d'achat, Marge | CONFORME | Ce sont les « indicateurs » du barème. Contrôle : ΣCA = 1 665 368,92. |
| Objectif 2026 dans Commercial (×1,1) | CONFORME | C'est cohérent avec « Commercial (2) » chez le prof. Option : mettre le +10 % dans une cellule paramètre. |
| Objectif en une seule colonne `SI(NB.SI.ENS(...)=1; SI(Année...);0)` | **À AJUSTER (forme)** | Bonne logique de granularité, et c'est bien la méthode du « compteur » de P3. Le sujet demande toutefois littéralement « une colonne permettant de calculer **l'objectif annuel applicable** à chaque commercial », et le barème note le « respect de la granularité des objectifs ». Version prof en 3 colonnes lisibles : (1) **Objectif annuel applicable** `=SI(Année=2025;RECHERCHEV(E2;Commercial!$A$1:$D$10;3;FAUX);RECHERCHEV(E2;Commercial!$A$1:$D$10;4;FAUX))` sur toutes les lignes ; (2) **Compteur commercial/année** `=SI(NB.SI.ENS($E$2:E2;E2;$I$2:I2;I2)=1;1;0)` (copie conforme de la colonne J de P3) ; (3) **Objectif (1 fois/an)** `=compteur*objectif applicable`, seule colonne sommée dans le TCD. Le correcteur reconnaîtra immédiatement le compteur. |

**Oubli possible** : prévoir « **Nb commandes** » (nombre de N_Commande) et « **Panier moyen** » (moyenne du CA) dans un TCD. C'est le réflexe du Chap.1 (« Nb contrats », « Loyer moyen »), et c'est la clé de Q4b : la Champagne-Ardenne compte 292 lignes contre 564 (Alsace) et 632 (Lorraine), avec un panier de 937 € contre ~1 160 €, et un mix plus orienté Mobilier/Fournitures, d'où un taux de marque de 38,6 % à 41,1 %.

### Analyse (TCD)
| Point | Verdict | Remarque |
|---|---|---|
| Un seul cache, Calculs intermédiaires + Reporting commercial | CONFORME | C'est indispensable pour connecter les segments à tout le reporting, et c'est la structure même du corrigé d'examen. Le plan doit préciser la répartition à la manière du prof : **sur Calculs intermédiaires** le TCD KPI, la source du graphique mensuel, la source du graphique Top 10 clients et un TCD de projection ; **sur Reporting** le TCD Famille et le TCD Commercial affichés directement, avec en-têtes et boutons masqués. |
| TCD KPI sans lignes + textlink | CONFORME | Forme exacte du prof : formes (ellipses ou rectangles arrondis) avec `='Calculs intermédiaires'!$X$n` et libellé en cellule ou en forme. Taux de marque = champ calculé `Marge/'CA HT'` dans ce même TCD. |
| Graphique 1 : Année > Mois, CA + Marge, **combiné** histogramme + courbe | ÉCART ACCEPTABLE | Le prof n'utilise pas de graphique combiné dans les corrigés, mais c'est défendable pour la lisibilité. **Ne pas mettre la marge sur un axe secondaire** : cela fausse la lecture CA/marge. Un histogramme groupé CA + Marge sur un seul axe est l'option la plus « cours ». Option bonus Chap.1 : un « % du total de la colonne » pour objectiver la saisonnalité. |
| TCD 2 Famille : CA, Marge, Taux de marque en champ calculé | CONFORME | Il faut un champ calculé et non une moyenne des taux. Renommer les valeurs (« CA HT » → « Chiffre d'affaires », etc.) en évitant les collisions de noms. |
| TCD/graphique 3 : Top 10 clients, filtre Top 10 + tri décroissant, barres | CONFORME | C'est le `top10 val=10` + `sortType=descending` du prof. Le Rang en « Afficher les valeurs » est la signature du prof, mais il **ne doit pas entrer dans le TCD source du graphique** (il deviendrait une série). Option : un petit TCD Top 10 avec Rang sur le reporting, ou rien. Barres horizontales : cocher « abscisses en ordre inverse » pour avoir le n°1 en haut. Ajouter des étiquettes de données, comme chart2 du prof. |
| TCD 4 Région > Commercial : CA, Objectif, Taux de réalisation (champ calculé) + MFC | CONFORME, avec ajustements | Mettre en **forme tabulaire** (2 champs en lignes, Chap.1 p.37). **Garder les sous-totaux par région et le total général** : ils répondent directement à Q4a (« homogène selon les régions ? »). Valeurs d'erreur → « – ». La MFC n'apparaît pas dans les corrigés, c'est un ÉCART ACCEPTABLE et un bonus de lisibilité. |
| Segments Année + Région sur TOUS les TCD | CONFORME | C'est le `slicerCachePivotTable` ×6 du prof, KPI compris. **Exception** : le TCD de projection (s'il y en a un) ne doit **pas** être connecté. |
| Options TCD | À AJOUTER explicitement au plan | Sur les TCD visibles : showDrill=0, showDataTips=0, showHeaders=0, autofit décoché, cellules vides = 0, style Medium (une seule couleur), format `#,##0 "€"` et `0,0 %`. |

### Reporting
- Titres en formes : CONFORME. À préciser : un bandeau titre, puis un rectangle sous-titre par bloc, une palette monochrome d'une seule couleur de thème, le quadrillage masqué, la zone d'impression définie, la couleur d'onglet et le zoom adapté à l'écran.
- Il est sain de masquer les boutons de champ des graphiques croisés (lisibilité sur grand écran).

### Interprétation
- Onglet Questions : il y a **8 questions** (1a, 1b, 2a, 2b, 3a, 3b, 4a, 4b), dans 2 zones de texte (« Constat, interprétation » à gauche, « Analyse complémentaire » à droite). Le plan ne mentionne pas 3b ni 4b explicitement : à couvrir.
- Q1b projection, en deux méthodes : CONFORME et pertinent. Calcul **hors segments** : soit SOMME.SI.ENS sur la base, soit un TCD Année × Mois **non connecté**. Ordres de grandeur que j'ai vérifiés : 2025 = 870 812 € ; janv–oct 2025 = 731 357 € ; janv–oct 2026 = 794 556 € (+8,6 %). Saisonnière ≈ 946 000 €, prorata ×12/10 ≈ 953 500 €. Nov–déc 2025 pèsent 16,0 % du CA 2025, contre 16,7 % au prorata : il y a peu de saisonnalité, et les deux méthodes sont proches. C'est une bonne remarque de limite.
- Chiffres-clés pour Q4a (à recouper après construction) : objectifs 2025 = 900 000 € pour un CA de 870 812 €, soit **96,8 %**. Alsace 109 %, Lorraine 104 %, **Champagne-Ardenne 61 %** (objectifs 215 k€, CA 131,9 k€). Les objectifs 2026 sont annuels alors que le CA porte sur 10 mois : comparer à 10/12 de l'objectif, ou le signaler.
- Q2a : Informatique est 1ʳᵉ en CA **et** en marge dans chaque région et chaque année, mais son taux de marque est le plus bas (~35,6 %). Fournitures est le plus haut (~60-63 %) mais pèse moins de 5 % du CA.
- Q3a : Top 3 en 2025 = Entreprise Laurent, Agence Centrale, Expert Bâtiment ; en 2026 = Cabinet Girard, Groupe Petit, Expert Conseil (pas d'ex-aequo au 10ᵉ rang).

### Outil (EPPlus)
- ÉCART ACCEPTABLE techniquement, avec deux réserves de méthode : (1) le sujet prévient qu'un devoir « entièrement réalisé par l'IA sera détecté ». Le fichier doit être **ouvert, actualisé et enregistré dans Excel** par l'étudiant, qui doit pouvoir refaire chaque manipulation ; (2) un fichier produit par code a une signature (métadonnées, caches sans enregistrements, `refreshOnLoad`). Il faut le repasser par Excel et vérifier propriétés, segments, textlinks et graphiques après réouverture.
- Rappel : fichier nommé `Nom1_Prénom1&Nom2_Prénom2.xlsx`, aucune valeur collée à la place des formules.

---

## 3. Décisions demandées (par priorité)
1. **Corriger la conversion du PU** : `NOMBREVALEUR(G2;".")` (et non NBVAL) dans une colonne ajoutée « Prix unitaire HT » ; garder G brut.
2. **Abandonner le Tableau Excel** au profit d'une plage simple + nom dynamique `Source = DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1))` comme source du cache unique. C'est la méthode du corrigé d'examen.
3. **Objectif en 3 colonnes** (objectif annuel applicable / compteur NB.SI.ENS / objectif 1 fois par an) au lieu d'une seule formule imbriquée.
4. **Corriger le décompte** : 18 lignes de sous-totaux/total (et non 19). Ajouter une **cellule de contrôle** ΣCA = 1 665 368,92 € et ΣQté = 5 891.
5. **Options des TCD visibles** à la manière du prof : boutons, info-bulles et en-têtes masqués, autofit décoché, vides = 0, erreurs = « – », valeurs renommées, `#,##0 €`. **Forme tabulaire + sous-totaux région** pour le TCD commercial.
6. Graphique mensuel : **un seul axe** (histogramme groupé, ou combiné sans axe secondaire).
7. Top 10 : pas de « Rang » dans la source du graphique, ordre inverse des catégories, étiquettes de données.
8. Ajouter **Nb commandes / Panier moyen** (Chap.1) pour nourrir Q4b ; projection 1b calculée **hors segments**.
9. Segment client : garder INDEX/EQUIV, ou passer en RECHERCHEV via une colonne ajoutée dans Clients ? Ou supprimer la colonne ?
10. Couvrir les **8 questions** (dont 3b et 4b) et signaler la non-comparabilité de l'objectif 2026 (10 mois).
