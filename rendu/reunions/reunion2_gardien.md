# Réunion 2 — Audit du fichier v3 par le gardien de la méthode

Fichier audité : `out/v3.xlsx`, décompressé dans `reunions/audit/v3/`. Recalcul indépendant avec pandas sur la base d'origine : `reunions/audit/calc/verif.py`.

**Correction de mon rapport de la réunion 1 :** l'objectif 2025 vaut bien 910 000 € (et non 900 000 €). La réalisation est donc de **95,7 %**, comme indiqué dans le relevé de décisions. Mea culpa.

---

## 1. Conformité à la méthode du prof et au relevé de décisions

| Point | Constat dans v3 | Verdict |
|---|---|---|
| PU converti | `H2 =NOMBREVALEUR(G2;".")` (écrit `_xlfn.NUMBERVALUE`), G brut conservé | CONFORME (déc. 1) |
| Date | Vraies dates, format jj/mm/aaaa | CONFORME |
| Sous-totaux | 1 488 lignes restantes, filtre automatique sur A1:W1489 | CONFORME |
| Recherches | `SIERREUR(RECHERCHEV($C2;Clients!$B$1:$C$81;2;FAUX);"Non renseigné")`, idem pour le commercial ; Produit, Famille et PA en RECHERCHEV sans SIERREUR | CONFORME. Petite hétérogénéité, cosmétique. |
| Type client | INDEX/EQUIV | ÉCART ACCEPTÉ (déc. 9) |
| Région | SI imbriqués + DROITE, avec une branche « Non renseigné » | CONFORME |
| CA, coût, marge | `=F2*H2`, `=F2*M2`, `=R2-S2` | CONFORME |
| Objectif | U = objectif applicable (RECHERCHEV col. 3 ou 4) ; V = `SI(NB.SI.ENS($E$2:E2;E2;$I$2:I2;I2)=1;1;0)` ; W = `U*V` | CONFORME (déc. 3). C'est exactement le compteur du prof. |
| Commercial | D = `C*(1+$G$2)`, paramètre de hausse en G2 = 10 % ; C002A corrigé à 100 000 | CONFORME. Il manque une **note de traçabilité** de la correction de C002A (cosmétique, mais elle compte pour le critère « cohérence »). |
| Nom `Source` | `DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1))` ; le cache pointe dessus (`worksheetSource name="Source"`) | CONFORME (déc. 2) |
| Cache unique | 1 cache, 5 TCD ; champs calculés `Taux de marque = Marge/'CA HT'` et `Taux de réalisation = 'CA HT'/'Objectif compté'` | CONFORME |
| Options des TCD visibles (Familles, Commerciaux) | showDrill=0, showDataTips=0, useAutoFormatting=0, missingCaption=0, errorCaption « – » ; showHeaders=0 sur Familles, =1 sur Commerciaux (choix assumé en tabulaire) | CONFORME. Les en-têtes visibles en tabulaire sont défendables. |
| TCD Commerciaux | Forme tabulaire, Région > Nom commercial, sous-totaux région en bas, total général ; CA, Objectif, Taux de réalisation, Nb commandes, Panier moyen, Taux de marque ; MFC de police sur K39:K53 | CONFORME (déc. 5 et 8). La MFC ne touche que la police : pas d'effet parasite sur les cellules vides. |
| Top 10 | Filtre `top10 val=10` sur la mesure CA, tri décroissant (autoSortScope), axe `maxMin`, étiquettes de valeur | CONFORME (déc. 7) |
| Familles | Tri décroissant par CA, CA / Marge / Taux de marque (champ calculé) | CONFORME |
| Segments | Année et Région reliés aux **5 TCD** (KPI, Mensuel, Top 10, Familles, Commerciaux) | CONFORME |
| Graphiques croisés | `pivotSource` → TCD_Mensuel (histogramme groupé, 1 axe) et TCD_Top10_Clients (barres) | CONFORME (déc. 6) |
| Projection | SOMME.SI.ENS hors segments, paramètres en cellules, méthode de contrôle par prorata | CONFORME (déc. 8) |
| Contrôle ΣCA / ΣQté | J6:L7 → « OK » / « OK » | CONFORME (déc. 4) |
| KPI | Ellipses avec `textlink` vers `'Calculs intermédiaires'!$B$9:$D$9`, cellules en LIREDONNEESTABCROISDYNAMIQUE | **ACCEPTABLE** (voir ci-dessous) |

**KPI via LIREDONNEESTABCROISDYNAMIQUE : je valide.** C'est même la formule qu'Excel génère tout seul quand on tape « = » et qu'on clique dans un TCD (option par défaut). Le prof pointe directement la cellule du TCD, mais le principe reste identique : une forme liée à une cellule, elle-même alimentée par un TCD connecté aux segments. L'étape intermédiaire est plus robuste et se justifie en une phrase.

### Défaut de méthode bloquant : l'ordre des mois dans le TCD mensuel
Dans le cache, les éléments de `Mois` sont dans l'ordre d'apparition des données : **10, 6, 8, 1, 2, 7, 5, 11, 4, 12, 9, 3**. Le champ `Mois` de TCD_Mensuel liste ses éléments `x=0…11` dans cet ordre, **sans `sortType`**, ce qui revient à un tri manuel. Après actualisation, Excel affichera donc oct., juin, août, janv., …, et le **graphique 1 sera illisible**, alors que c'est lui qui doit montrer la saisonnalité (question 1).

Correctif dans Program.cs :
```
ptM.Fields["Mois"].Sort = eSortType.Ascending;
ptM.Fields["Année"].Sort = eSortType.Ascending;
```
On peut aussi réordonner les éléments par valeur. Même remarque, cosmétique celle-là, pour `Région` (cache : Lorraine, Alsace, Champagne) et `Nom commercial` dans TCD_Commerciaux : un tri croissant ou par CA serait plus propre.

---

## 2. Recalcul indépendant des chiffres (answers.py et messages clés)

Tous les chiffres ont été recalculés depuis la base brute, sans passer par le fichier construit.

**Chiffres exacts :**
- CA 2025 870 812 € ; marge 324 471 € (37,3 %).
- Janvier–octobre : 731 358 € → 794 556 €, soit +8,6 %. Marge 272 797 € → 304 731 €, soit +11,7 %. Taux de marque 2026 : 38,4 %, soit +1,1 point.
- Mois extrêmes 2025 : août 40 746 €, octobre 102 529 €. Le 4ᵉ trimestre pèse 27,8 %.
- 2026 : février 108 320 €, mai et juin au-dessus de 100 k€, mars 49 751 €.
- Septembre–octobre : 199 005 € → 126 829 €, soit −36 %.
- Projection 946 062 € et 362 454 € (38,3 %). Novembre–décembre 2025 : 139 455 € et 51 674 €, soit 16 % du CA. Prorata : 953 468 € et 365 677 €. Scénario bas : 883 433 €. Réalisation projetée : 94,5 %.
- Informatique 2025 : 662 815 € (76 %) et 236 792 € de marge. Mobilier 185 134 € / 73 976 €. Fournitures 22 864 € / 13 702 €. Informatique 2026 : 526 513 € / 186 937 €.
- Taux de marque 2025 : 35,7 %, 40,0 % et 59,9 %. Valeurs régionales 2025 : toutes exactes.
- Taux de marque produits : ordinateur portable 28,0 %, clavier + souris 23,1 %, classeurs 76,7 %.
- Sur les 2 ans : Informatique 423 729 € de marge (67 %), Fournitures 36 587 € (3,5 % du CA), Informatique 71 % du CA, taux de marque environ 35,6 %.
- Top 3 2025 et 2026 : exacts, montants compris. Les top 3 2025 sont aux rangs 10, 79 et 41 en 2026. Commande de 20 433 € = 39 % du CA 2025 d'Entreprise Laurent. Le top 10 pèse 33 % du CA en 2025 et 29 % en 2026. Expert Bâtiment est bien une TPE.
- Objectifs 2025 : 95,7 % (−39 188 €). Alsace 109,0 %, Lorraine 104,0 %, Champagne-Ardenne 61,3 %. Écarts : −83 128 €, +28 951 €, +14 990 €.
- Taux individuels : 126,6 / 126,5 / 118,5 / 106,8 / 29,3 / 67,1 / 69,7 %.
- 2026 : 79,4 % ; au prorata 95,3 % (Alsace 103,4 %, Lorraine 101,7 %, Champagne-Ardenne 71,9 %).
- Commandes 2025 : 136 / 281 / 314. Panier moyen : 970 € contre 1 242 €. Nathan Moreau : 33 commandes, panier de 577 €.
- Taux de marque Champagne-Ardenne : 38,6 % en 2025 et 41,1 % en 2026. Niveau des prix identique entre régions (écart inférieur à ±1,5 % par produit).
- Messages ① à ⑤ : chiffres exacts.

**Chiffres faux ou imprécis à corriger :**

| Où | Texte actuel | Valeur exacte et correction |
|---|---|---|
| Q1a, 3ᵉ paragraphe | « taux de marque stable entre 35 % et 40 % » | **Faux** : le taux mensuel va de **33,9 %** (mars 2025) à **41,7 %** (mars 2026). Écrire « entre 34 % et 42 % ». |
| Q2b | « multiplier les ventes de fournitures par plus de 11 » | Pour remplacer 423 729 € de marge avec 36 587 € de marge Fournitures, il faut multiplier les Fournitures par **≈ 12,6**, soit « par près de 13 ». « Plus de 11 » est vrai mais sous-estime l'écart. |
| Q4b | « 35 % de Mobilier et seulement 59 % d'Informatique, contre 73-75 % ailleurs » | Ce sont des chiffres **cumulés 2025-2026**, alors que la phrase parle de 2025. Soit préciser « sur 2025-2026 », soit donner les chiffres 2025 : **31 % de Mobilier, 65 % d'Informatique, contre 77-79 %**. |
| Q4b | « contre environ 37 % ailleurs » | Juste pour 2025 (37,0 %). En 2026, c'est 37,7-37,9 % : écrire « 37-38 % ». |
| Message ③ | « 71 % du CA et 67 % de la marge » | C'est exact sur 2 ans, mais Q2a dit 76 % (2025). Ajouter « (cumul 2025-2026) » pour éviter l'apparente contradiction. |
| Message ② | « +11,7 % » | Ajouter « à période comparable (janv.-oct.) ». |
| Q3a | « Le n°1 de 2026 pèse moitié moins » | Exact (51,6 %), mais à nuancer : 2026 ne compte que 10 mois. |

---

## 3. Relecture des 8 réponses (Interprétation, 20 %)

Les réponses sont solides : chaque question a un constat chiffré, une interprétation, une recommandation ou une limite. Elles vont au-delà de l'attendu, notamment la projection avec fourchette, la décomposition volume / prix / mix et les données complémentaires. Points à améliorer :

1. **Ancrage dans le reporting.** Le sujet dit « À partir de votre reporting » et « manipuler votre reporting ». Q2a, Q3a et Q4b citent un segment ou un TCD, mais pas Q1a ni Q4a. Ajouter « (graphique 1, segment Année) » dans Q1a, et « (TCD commercial, segment Année = 2025) » dans Q4a. Mentionner aussi les KPI globaux (1 665 369 € de CA, 629 201 € de marge, 37,8 %) dans Q1a, puisque ce sont les 3 KPI demandés.
2. **Q1b, transparence de méthode.** La méthode « saisonnière » donne **exactement** CA 2025 × (1 + 8,6 %) : on a 946 062 / 870 812 − 1 = 8,64 %, identique à l'évolution janv.-oct. Le correcteur le verra. Il faut le dire (« ce qui revient à appliquer à l'année 2025 entière la croissance observée sur 10 mois »). C'est une force si c'est assumé, un piège si c'est découvert.
3. **Q4b, deux preuves fortes manquent**, et elles sont tirées des mêmes TCD :
   - en 2025, la Champagne-Ardenne ne touche que **65 clients sur 80**, contre 80 en Alsace et en Lorraine ;
   - avec 3 commerciaux par région, cela fait **environ 45 commandes par commercial contre environ 94** ailleurs.

   C'est le cœur de l'explication « volume ». À noter aussi : Nathan Moreau remonte à 36 commandes et 802 € de panier en 2026.
4. **Q2b, nuance utile.** Le taux de marque varie autant **à l'intérieur** des familles qu'entre elles : Lampe de bureau 25 %, Bureau 33 % pour le Mobilier ; Ordinateur portable simple 39 % contre Ordinateur portable 28 %. L'argument du mix produit renforce la recommandation de ne pas abandonner l'Informatique.
5. **Q3b et Q4a** : RAS.

---

## 4. Défauts restants, par gravité

### Bloquants
1. **Ordre des mois dans TCD_Mensuel** (voir §1) : graphique de saisonnalité désordonné. Correctif : `Sort = Ascending` sur Mois et Année.
2. **Le fichier est signé « EPPlus » de bout en bout** :
   - `EPPlusLicense.txt` à la racine du zip ;
   - `docProps/app.xml` contient `Application = EPPlus` ;
   - `core.xml` contient `keywords = "EPPlus noncommercial use"`, une description de licence EPPlus et `creator = "Etudiant L3"` ;
   - `refreshedBy="SomeUser"` dans le cache.

   Pour un sujet qui prévient qu'un devoir « entièrement réalisé par l'IA sera détecté et considéré comme un abus », ce n'est pas un détail technique. Ce n'est que le symptôme du vrai problème : le classeur n'a pas été construit dans Excel par l'étudiant. **Je ne recommande pas d'effacer ces traces.** Je recommande d'appliquer la décision 13 jusqu'au bout : l'étudiant reconstruit lui-même le classeur dans Excel en suivant le pas-à-pas, en se servant de v3 comme modèle et de nos chiffres comme contrôle. Il reformule aussi les réponses avec ses mots, puisque l'interprétation est notée comme son travail. Le fichier rendu sera alors natif et défendable à l'oral. C'est la seule voie conforme aux consignes.

### Importants
3. Corriger les **chiffres et formulations** du §2 : surtout « 35 %–40 % » (faux) et la période du mix en Q4b.
4. Ajouter les **compléments d'interprétation** du §3 : ancrage reporting dans Q1a et Q4a, aveu d'équivalence de méthode en Q1b, 65 clients et commandes par commercial en Q4b.
5. **Ouverture dans un vrai Excel obligatoire avant rendu** : actualiser, vérifier les segments, les 2 graphiques et les 3 KPI, puis enregistrer.

### Cosmétiques
6. `dataCaption="Data"` : un libellé « Data » en anglais peut apparaître dans la ligne Valeurs du TCD tabulaire. Mettre « Valeurs », ou masquer la ligne Valeurs comme le prof (`hideValuesRow`).
7. Trier Région et Nom commercial dans TCD_Commerciaux (croissant, ou décroissant par CA ou taux).
8. Ajouter une note de traçabilité pour C002A (99 999,99999 → 100 000).
9. Masquer les boutons de champ des graphiques croisés (affichage grand écran).
10. KPI : la marge interne gauche `lIns=108000` (héritée du remplacement de bodyPr destiné aux sous-titres) décentre légèrement les valeurs dans les ellipses.
11. Segments très étroits (1 à 2 colonnes) ; formats d'Excel natif `#,##0\ "€"` préférables à `#,##0 €` (accepté, mais non canonique).
12. Ordre des onglets : le prof place le Reporting en premier. Facultatif, puisque activeTab pointe déjà sur le reporting.

### Risque d'ouverture en mode « réparation »
**Faible à modéré**, sans élément certain :
- les 46 parties XML sont bien formées ; pas d'identifiant de forme en double ; relations et types de contenu cohérents ;
- textlink au format `a:fld type="TxLink"` valide ;
- slicerCaches `tabular pivotCacheId` cohérents.

Points atypiques, tous issus d'EPPlus et généralement tolérés par Excel :
- `<c:numCache>General</c:numCache>` dans les 2 graphiques : du texte à la place de `<c:formatCode>`, hors schéma strict ;
- `recordCount="5"` alors que le fichier d'enregistrements en compte 0 ;
- `pivotSource` nommé `[]Calculs intermédiaires!…` ;
- emplacements de TCD réduits à une cellule (`ref="B5"`) ;
- Override de content-type pour un `.txt`.

Excel reconstruit les caches et graphiques grâce à refreshOnLoad. Si une réparation devait survenir, elle porterait sur ces graphiques : c'est le premier endroit à regarder. Le seul vrai test reste l'ouverture dans Excel, et elle est de toute façon requise (point 2).

---

## 5. Verdict

**Je VALIDE le fichier v3 sur le fond (méthode du prof, granularité, TCD, segments, KPI, contrôles, chiffres)**, sous réserve de :
- (a) la correction bloquante de l'ordre des mois ;
- (b) les corrections chiffrées et rédactionnelles des §2 et §3.

**Je ne valide pas v3 comme livrable à déposer tel quel.** Généré par EPPlus et rédigé par nous, il contredit la consigne sur l'IA. Le livrable doit être reconstruit dans Excel par l'étudiant, à partir du pas-à-pas, en utilisant v3 comme référence de contrôle.
