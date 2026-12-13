---
title: "Examen COBUPRO — Tuto étape par étape"
subtitle: "Reconstruire le classeur dans Excel en se servant du fichier de référence"
---

# Avant de commencer

**Fichiers nécessaires**

- `Base_examen_COBUPRO.xlsx` : le fichier du prof. **C'est lui que tu transformes.**
- `COBUPRO_reference.xlsx` : le fichier de référence. **Tu le gardes ouvert à côté et tu compares, sans rien copier-coller de lui** (sauf le texte des réponses, que tu reformules).

**Mise en place**

1. Fais une copie de `Base_examen_COBUPRO.xlsx` et renomme-la `Nom1_Prénom1&Nom2_Prénom2.xlsx` (avec vos vrais noms).
2. Ouvre les deux fichiers, puis *Affichage › Afficher côte à côte*.
3. Enregistre (Ctrl+S) après chaque grande étape.

**Conventions du tuto**

- Les formules sont écrites pour **Excel en français** : séparateur `;`, noms de fonctions en français.
- ✅ = point de contrôle : compare avec la valeur indiquée **ou** avec la même cellule du fichier de référence.
- Pour tirer une formule vers le bas : sélectionne la cellule, puis **double-clic sur le petit carré en bas à droite** de la cellule.

---

# Étape 1 — Nettoyer le classeur

## 1.1 Supprimer le lien externe et le nom cassé

1. *Données › Modifier les liens* (Excel 365 : *Données › Requêtes et connexions › Liens de classeur*) › sélectionne le lien › **Rompre le lien** › confirmer.
2. *Formules › Gestionnaire de noms* › sélectionne **Source** (il affiche #REF!) › **Supprimer** › Fermer.

✅ À la réouverture, Excel ne propose plus de « mettre à jour les liens ».

## 1.2 Supprimer les 18 lignes de sous-totaux / total (onglet Ventes)

1. Clique dans A1 › *Données › Filtrer* (si le filtre n'est pas déjà actif).
2. Flèche du filtre de la colonne **Date** › décoche tout › coche uniquement **(Vides)** › OK.
3. Il reste 18 lignes (« sous-total P001 » … « sous-total P017 » et « total génétal »).
4. Sélectionne ces lignes par leurs **numéros de ligne** (à gauche) › clic droit › **Supprimer la ligne**.
5. Flèche du filtre Date › **Effacer le filtre**.

✅ La dernière ligne de données est la **ligne 1489** (Ctrl+Fin pour vérifier).

## 1.3 Formater les dates

1. Sélectionne la colonne **A** (clic sur la lettre A).
2. *Accueil › Nombre* › liste déroulante › **Date courte**.

✅ A2 affiche **31/10/2025**.

## 1.4 Corriger l'objectif de Sarah Richard (onglet Commercial)

1. Clique sur **C5** et tape `100000`, puis Entrée.
2. En **F4**, tape : `C5 : 99 999,99999999999 € dans l'export, arrondi à 100 000 € (défaut d'arrondi de saisie).` (police en italique gris).

---

# Étape 2 — Onglet Commercial : objectif 2026

1. **D1** : `Objectif commercial 2026`
2. **F2** : `Hausse uniforme des objectifs 2026 :` — **G2** : `10%`
3. **D2** : `=C2*(1+$G$2)` › tire jusqu'à **D10**.
4. Sélectionne **C2:D10** › *Accueil › Format Monétaire* (€, 0 décimale : bouton « Réduire les décimales » ×2).
5. En-têtes **A1:D1** : gras, fond bleu foncé, texte blanc. Ajuste les largeurs de colonnes.

✅ D2 = **121 000 €**, D3 = **148 500 €**, D10 = **77 000 €**. La somme de D2:D10 vaut **1 001 000 €**.

---

# Étape 3 — Onglet Ventes : ajouter les colonnes

## 3.1 Les titres (ligne 1)

Tape exactement ces titres :

| H | I | J | K | L | M | N | O |
|---|---|---|---|---|---|---|---|
| PU HT | Année | Mois | Produit | Famille | Prix d'achat unitaire | Nom client | Type client |

| P | Q | R | S | T | U | V | W |
|---|---|---|---|---|---|---|---|
| Nom commercial | Région | CA HT | Coût d'achat | Marge | Objectif annuel applicable | Compteur objectif | Objectif compté |

## 3.2 Les formules (ligne 2, puis tirer vers le bas)

Tape chaque formule en ligne 2, puis **double-clic sur la poignée** pour la recopier jusqu'à la ligne 1489.

| Cellule | Formule |
|---|---|
| H2 | `=NOMBREVALEUR(G2;".")` |
| I2 | `=ANNEE(A2)` |
| J2 | `=MOIS(A2)` |
| K2 | `=RECHERCHEV($D2;Produits!$A$1:$D$18;2;FAUX)` |
| L2 | `=RECHERCHEV($D2;Produits!$A$1:$D$18;3;FAUX)` |
| M2 | `=RECHERCHEV($D2;Produits!$A$1:$D$18;4;FAUX)` |
| N2 | `=SIERREUR(RECHERCHEV($C2;Clients!$B$1:$C$81;2;FAUX);"Non renseigné")` |
| O2 | `=SIERREUR(INDEX(Clients!$A$1:$A$81;EQUIV($C2;Clients!$B$1:$B$81;0));"Non renseigné")` |
| P2 | `=SIERREUR(RECHERCHEV($E2;Commercial!$A$1:$D$10;2;FAUX);"Non renseigné")` |
| Q2 | `=SI(DROITE($E2;1)="A";"Alsace";SI(DROITE($E2;1)="B";"Lorraine";SI(DROITE($E2;1)="C";"Champagne-Ardenne";"Non renseigné")))` |
| R2 | `=F2*H2` |
| S2 | `=F2*M2` |
| T2 | `=R2-S2` |
| U2 | `=SI(I2=2025;RECHERCHEV($E2;Commercial!$A$1:$D$10;3;FAUX);RECHERCHEV($E2;Commercial!$A$1:$D$10;4;FAUX))` |
| V2 | `=SI(NB.SI.ENS($E$2:E2;E2;$I$2:I2;I2)=1;1;0)` |
| W2 | `=U2*V2` |

⚠️ Pour V2, respecte bien les `$` : `$E$2:E2` (le début est bloqué, la fin ne l'est pas).

## 3.3 Les formats

- **H, M, R, S, T, U, W** : *Format Monétaire* (2 décimales).
- Titres **A1:G1** : fond bleu foncé, texte blanc, gras.
- Titres **H1:W1** : fond bleu plus clair, texte blanc, gras (pour montrer les colonnes ajoutées).
- Ligne 1 : *Renvoyer à la ligne automatiquement*.
- Clique en A2 › *Affichage › Figer les volets › Figer la ligne supérieure*.
- Remets le filtre sur toute la ligne 1 : *Données › Filtrer*.

✅ **Ligne 2** : H2 = 776,56 € · I2 = 2025 · J2 = 10 · K2 = Ordinateur portable simple · L2 = Informatique · M2 = 489,61 € · N2 = Groupe Muller · O2 = ETI · P2 = Camille Martin · Q2 = Lorraine · R2 = 3 882,80 € · S2 = 2 448,05 € · T2 = 1 434,75 € · U2 = 135 000 € · V2 = 1 · W2 = 135 000 €

✅ Aucune cellule ne contient #N/A ou #VALEUR! : filtre chaque nouvelle colonne pour vérifier.

✅ **Somme de la colonne W = 1 911 000 €** (910 000 € pour 2025 + 1 001 000 € pour 2026).

---

# Étape 4 — Créer le nom dynamique « Source »

1. *Formules › Gestionnaire de noms › Nouveau*.
2. Nom : `Source`
3. Fait référence à : `=DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1))`
4. OK › Fermer.

✅ Tape `Source` dans la **Zone Nom** (à gauche de la barre de formule) puis Entrée : la plage **A1:W1489** est sélectionnée.

---

# Étape 5 — Créer les deux nouveaux onglets

1. Clique sur le **+** en bas de l'écran : crée **Reporting commercial**, puis **Calculs intermédiaires**.
2. Ordre des onglets : Ventes · Produits · Clients · Commercial · **Reporting commercial** · **Calculs intermédiaires** · Questions (déplace-les en les faisant glisser).
3. Couleur d'onglet (clic droit › *Couleur d'onglet*) : Reporting = bleu foncé, Calculs intermédiaires = vert clair.
4. Sur ces deux onglets : *Affichage* › décoche **Quadrillage**.

---

# Étape 6 — Calculs intermédiaires : les TCD cachés

## 6.1 TCD KPI (cellule B5)

1. Onglet Calculs intermédiaires › clique en **B5**.
2. *Insertion › Tableau croisé dynamique* › Tableau/Plage : `Source` › **Feuille de calcul existante** : `'Calculs intermédiaires'!$B$5` › OK.
3. **Créer les 2 champs calculés** (une seule fois pour tout le classeur) : clique dans le TCD › *Analyse du tableau croisé dynamique › Champs, éléments et jeux › Champ calculé*.
   - Nom : `Taux de marque` — Formule : `=Marge/'CA HT'` › **Ajouter**.
   - Nom : `Taux de réalisation` — Formule : `='CA HT'/'Objectif compté'` › **Ajouter** › OK.
4. Dans la liste des champs, mets en **Valeurs** : `CA HT`, `Marge`, `Taux de marque`.
5. Pour chaque valeur : clic droit › *Paramètres des champs de valeurs* :
   - Somme de CA HT › Nom personnalisé : `Chiffre d'affaires` › *Format de nombre* › Monétaire, 0 décimale.
   - Somme de Marge › `Marge commerciale` › Monétaire, 0 décimale.
   - Somme de Taux de marque › `Taux de marque (%)` › Pourcentage, 1 décimale.
6. Nomme le TCD : *Analyse du tableau croisé dynamique* › case **Nom du tableau croisé dynamique** (à gauche) : `TCD_KPI`.

✅ B6 = **1 665 369 €** · C6 = **629 201 €** · D6 = **37,8 %**

## 6.2 Cellules reliées aux KPI (B8:D9)

1. **B8** : `Valeurs affichées dans les ellipses KPI du reporting :`
2. **B9** : tape `=` puis **clique sur la cellule du TCD** qui contient le CA (B6) › Entrée. Excel écrit tout seul `=LIREDONNEESTABCROISDYNAMIQUE("Chiffre d'affaires";$B$5)`.
3. Fais de même en **C9** (clic sur la marge) et en **D9** (clic sur le taux de marque).
4. B9:C9 en Monétaire 0 décimale, D9 en Pourcentage 1 décimale, le tout en gras et encadré.

✅ B9:D9 = 1 665 369 € · 629 201 € · 37,8 %

⚠️ Si Excel écrit `=B6` au lieu de LIREDONNEESTABCROISDYNAMIQUE : *Analyse du TCD › Options* (flèche) › coche **Générer GetPivotData**, puis recommence.

## 6.3 TCD mensuel (cellule B13)

1. Sélectionne tout le TCD_KPI › **Ctrl+C** › clique en **B13** › **Ctrl+V**. Copier le TCD garantit que tous les TCD partagent le même cache, ce qui est indispensable pour les segments.
2. Dans la copie : renomme le TCD `TCD_Mensuel`. Retire `Taux de marque (%)` des valeurs.
3. Mets en **Lignes** : `Année`, puis `Mois` en dessous.
4. Clique sur une année › *Données › Trier de A à Z*. Clique sur un mois › *Trier du plus petit au plus grand*.
5. **B12** : `TCD CA et marge par mois → graphique 1`.

✅ La 1re ligne de 2025 (mois 1) = **74 181 €** de CA. Les mois vont de 1 à 12 pour 2025, puis de 1 à 10 pour 2026, dans l'ordre.

## 6.4 TCD top 10 clients (cellule F13)

1. Copie le TCD_KPI de la même façon › colle en **F13** › renomme le TCD `TCD_Top10_Clients`.
2. Garde seulement `Chiffre d'affaires` en valeurs.
3. Mets `Nom client` en **Lignes**.
4. Flèche du filtre des étiquettes de lignes › *Filtres s'appliquant aux valeurs › 10 premiers* › **10 Premiers Éléments** par Chiffre d'affaires › OK.
5. Même flèche › *Options de tri supplémentaires* › **Descendant (Z à A) par Chiffre d'affaires**.
6. **F12** : `TCD Top 10 clients (10 premiers + tri décroissant) → graphique 2`.

✅ Sans filtre, le n°1 est **Entreprise Laurent** et le TCD affiche 10 clients.

## 6.5 Contrôle de la base (I4:L7)

| Cellule | Contenu |
|---|---|
| I4 | `Contrôle de la base nettoyée` (gras) |
| I5 / J5 / K5 / L5 | `Indicateur` / `Base` / `Ligne « total » de l'export` / `Contrôle` |
| I6 | `Σ CA HT` |
| J6 | `=SOMME(Ventes!R:R)` |
| K6 | `1665368,92` |
| L6 | `=SI(ARRONDI(J6-K6;2)=0;"OK";"Écart")` |
| I7 | `Σ Quantités` |
| J7 | `=SOMME(Ventes!F:F)` |
| K7 | `5891` |
| L7 | `=SI(J7=K7;"OK";"Écart")` |

✅ L6 et L7 affichent **OK**.

## 6.6 Tableau de projection 2026 (I9:O23)

1. **I9** : `Projection fin 2026 (calcul hors segments — SOMME.SI.ENS sur la base)` (gras).
2. **Ligne 10**, de I à O : `Mois` · `CA 2025` · `CA 2026` · `Marge 2025` · `Marge 2026` · `CA 2026 projeté` · `Marge 2026 projetée`.
3. **I11 à I22** : les nombres 1 à 12.
4. Formules en ligne 11, à tirer jusqu'à la ligne 22 :

| Cellule | Formule |
|---|---|
| J11 | `=SOMME.SI.ENS(Ventes!$R:$R;Ventes!$I:$I;2025;Ventes!$J:$J;$I11)` |
| K11 | `=SOMME.SI.ENS(Ventes!$R:$R;Ventes!$I:$I;2026;Ventes!$J:$J;$I11)` |
| L11 | `=SOMME.SI.ENS(Ventes!$T:$T;Ventes!$I:$I;2025;Ventes!$J:$J;$I11)` |
| M11 | `=SOMME.SI.ENS(Ventes!$T:$T;Ventes!$I:$I;2026;Ventes!$J:$J;$I11)` |
| N11 | `=SI($I11<=$J$28;K11;J11*(1+$J$31))` |
| O11 | `=SI($I11<=$J$28;M11;L11*(1+$J$32))` |

5. **I23** : `Total`. **J23** : `=SOMME(J11:J22)`, à tirer vers la droite jusqu'à O23.
6. Format Monétaire 0 décimale sur J11:O23, ligne 10 en en-tête bleu, ligne 23 en gras, bordures.

## 6.7 Paramètres et résultats (I27:L39)

| Cellule | Texte (col. I) | Formule (col. J) | col. K | col. L |
|---|---|---|---|---|
| 27 | `Paramètres et résultats de la projection` | | | |
| 28 | `Dernier mois connu en 2026` | `=MOIS(MAX(Ventes!A:A))` | | |
| 29 | `CA janv. → dernier mois 2025` | `=SOMME.SI.ENS(J11:J22;I11:I22;"<="&J28)` | `Marge` | `=SOMME.SI.ENS(L11:L22;I11:I22;"<="&J28)` |
| 30 | `CA janv. → dernier mois 2026` | `=SOMME.SI.ENS(K11:K22;I11:I22;"<="&J28)` | `Marge` | `=SOMME.SI.ENS(M11:M22;I11:I22;"<="&J28)` |
| 31 | `Évolution du CA (même période)` | `=J30/J29-1` | | |
| 32 | `Évolution de la marge (même période)` | `=L30/L29-1` | | |
| 33 | `Projection retenue (méthode saisonnière) : CA` | `=N23` | `Marge` | `=O23` |
| 34 | `Taux de marque projeté` | `=L33/J33` | | |
| 35 | `Méthode de contrôle (prorata ×12/10) : CA` | `=J30*12/J28` | `Marge` | `=L30*12/J28` |
| 36 | `Évolution projetée du CA vs 2025` | `=J33/J23-1` | | |
| 37 | `Objectif 2026 (annuel, 9 commerciaux)` | `=SOMME(Commercial!D2:D10)` | | |
| 38 | `Taux de réalisation projeté fin 2026` | `=J33/J37` | | |
| 39 | `Réalisation à fin oct. vs objectif au prorata (10/12)` | `=J30/(J37*J28/12)` | | |

Montants en Monétaire 0 décimale, taux (J31, J32, J34, J36, J38, J39) en Pourcentage 1 décimale.

✅ J28 = **10** · J29 = 731 358 € · J30 = 794 556 € · J31 = **8,6 %** · J32 = **11,7 %** · J23 = **870 812 €** · **J33 = 946 062 €** · **L33 = 362 454 €** · J34 = 38,3 % · J35 = 953 468 € · L35 = 365 677 € · J37 = 1 001 000 € · J38 = 94,5 % · J39 = 95,3 %

---

# Étape 7 — Reporting commercial : préparer la feuille

1. Largeurs de colonnes (clic droit sur la lettre › *Largeur de colonne*) :

| A | B | C | D | E | F | G | H | I à N | O |
|---|---|---|---|---|---|---|---|---|---|
| 2 | 22 | 14 | 14 | 14 | 3 | 19 | 17 | 13 | 2 |

2. Sélectionne **A1:O75** › couleur de remplissage **gris-bleu très clair**.
3. *Affichage* › Zoom **85 %**.

---

# Étape 8 — Les 2 TCD visibles du reporting

## 8.1 TCD Familles (cellule B37)

1. Copie un TCD de Calculs intermédiaires › colle en **B37** du Reporting › renomme le TCD `TCD_Familles`.
2. **Lignes** : `Famille`. **Valeurs** : `Chiffre d'affaires` · `Marge commerciale` · `Taux de marque (%)` (mêmes noms et formats qu'en 6.1).
3. Tri : flèche › *Options de tri supplémentaires* › **Descendant par Chiffre d'affaires**.

✅ Sans filtre : Informatique 1 189 327 € / 423 729 € / 35,6 % · Mobilier 416 975 € / 168 886 € / 40,5 % · Fournitures 59 067 € / 36 587 € / 61,9 %

## 8.2 TCD Commerciaux (cellule G37)

1. Copie-colle un TCD en **G37** › renomme le TCD `TCD_Commerciaux`.
2. **Lignes** : `Région`, puis `Nom commercial` en dessous.
3. **Valeurs**, dans cet ordre :

| Champ | Synthèse | Nom personnalisé | Format |
|---|---|---|---|
| CA HT | Somme | `Chiffre d'affaires` | € 0 déc. |
| Objectif compté | Somme | `Objectif CA` | € 0 déc. |
| Taux de réalisation | Somme | `Taux de réalisation (%)` | % 1 déc. |
| N_Commande | **Nombre** | `Nb commandes` | nombre 0 déc. |
| CA HT (2e fois) | **Moyenne** | `Panier moyen` | € 0 déc. |
| Taux de marque | Somme | `Taux de marque (%)` | % 1 déc. |

4. *Création › Disposition du rapport › **Afficher sous forme tabulaire***.
5. *Création › Sous-totaux › **Afficher tous les sous-totaux au bas du groupe***.
6. *Création › Totaux généraux › Activé pour les lignes et les colonnes*.
7. Tri : Région et Nom commercial **de A à Z**.

✅ Avec le segment Année = 2025 (étape 9) : Alsace 348 951 € / 320 000 € / **109,0 %** · Champagne-Ardenne 131 872 € / 215 000 € / **61,3 %** · Lorraine 389 990 € / 375 000 € / **104,0 %** · Total 870 812 € / 910 000 € / **95,7 %**

## 8.3 Options à appliquer sur CHAQUE TCD (les 5)

Clic droit dans le TCD › *Options du tableau croisé dynamique* :

- Onglet **Disposition et mise en forme** :
  - décoche *Ajuster automatiquement la largeur des colonnes lors de la mise à jour* ;
  - coche *Pour les valeurs d'erreur, afficher* : `–` ;
  - coche *Pour les cellules vides, afficher* : `0`.
- Onglet **Affichage**, pour les 2 TCD du Reporting uniquement :
  - décoche *Afficher les boutons Développer/Réduire* ;
  - décoche *Afficher les info-bulles contextuelles* ;
  - décoche *Afficher les légendes des champs et les listes déroulantes de filtres* (sauf pour TCD_Commerciaux, où l'on garde les en-têtes Région / Nom commercial).

*Création › Styles de tableau croisé dynamique* : choisis **un seul style bleu** et applique-le aux 5 TCD.

## 8.4 Mise en forme conditionnelle du taux de réalisation

1. Sélectionne la colonne **Taux de réalisation** du TCD_Commerciaux (K39:K53).
2. *Accueil › Mise en forme conditionnelle › Règles de mise en surbrillance des cellules* :
   - **Inférieur à** `0,8` › format personnalisé : police **rouge foncé, gras** ;
   - **Entre** `0,8` et `0,99999` › police **orange, gras** ;
   - **Supérieur ou égal à** (*Autres règles*) `1` › police **verte, gras**.
3. Notes sous les tableaux (police 9, italique, gris) :
   - **B54** : `Taux de marque = marge / CA HT (champ calculé sur les sommes).`
   - **G54** : `Taux de réalisation : vert ≥ 100 % • orange 80-100 % • rouge < 80 %.`
   - **G55** : `2026 : objectif annuel mais données arrêtées au 31/10 (10 mois) → un rythme conforme correspond à 83,3 %.`

---

# Étape 9 — Les segments Année et Région

1. Clique dans **TCD_Familles** › *Analyse du tableau croisé dynamique › Insérer un segment* › coche **Année** et **Région** › OK.
2. Clic droit sur le segment Année › **Connexions de rapport** › coche les **5 TCD** (TCD_KPI, TCD_Mensuel, TCD_Top10_Clients, TCD_Familles, TCD_Commerciaux) › OK.
3. Même chose pour le segment Région.
4. *Segment › Styles de segments* : un style bleu foncé.
5. Place les segments **en haut à gauche** (lignes 5 à 11) : Année (≈ 150 × 130 px) et Région à sa droite (≈ 190 × 130 px).

✅ Clique sur **2025** : B9:D9 de Calculs intermédiaires affichent **870 812 € · 324 471 € · 37,3 %**. Clique sur **2026** : **794 556 € · 304 731 € · 38,4 %**. Efface le filtre (icône entonnoir barré) pour revenir au total.

---

# Étape 10 — Les 2 graphiques croisés dynamiques

## 10.1 Graphique 1 : CA et marge par mois

1. Clique dans **TCD_Mensuel** › *Analyse du tableau croisé dynamique › Graphique croisé dynamique* › **Histogramme groupé** › OK.
2. Clic droit sur le graphique › **Couper** › va sur le Reporting › clique en **B14** › **Coller**.
3. Redimensionne-le pour qu'il occupe **B14 à E32**.
4. Titre : `CA HT et marge par mois`. Légende en haut. Axe vertical : *Mise en forme de l'axe › Nombre* › Monétaire 0 décimale.
5. *Analyse du graphique croisé dynamique › Boutons de champ › **Masquer tout***.

## 10.2 Graphique 2 : Top 10 clients

1. Clique dans **TCD_Top10_Clients** › *Graphique croisé dynamique* › **Barres groupées** › OK.
2. Coupe-colle-le sur le Reporting en **G14**, et redimensionne-le jusqu'à **N32**.
3. Titre : `Top 10 clients — CA HT`. Supprime la légende.
4. Clic droit sur l'**axe vertical** (les noms) › *Mise en forme de l'axe* › coche **Abscisses en ordre inverse** (le n°1 passe en haut).
5. *Création de graphique › Ajouter un élément › Étiquettes de données › Bord extérieur*.
6. *Boutons de champ › Masquer tout*.

✅ Avec le segment Année = 2025, le top 3 en haut est **Entreprise Laurent (52 897 €), Agence Centrale (37 862 €), Expert Bâtiment (28 372 €)**. Avec 2026 : **Cabinet Girard (27 295 €), Groupe Petit (24 542 €), Expert Conseil (24 435 €)**.

---

# Étape 11 — Titres, KPI et messages (formes)

Toutes les formes se créent par *Insertion › Formes*. Pour le texte : clic dans la forme et saisie.

## 11.1 Bandeau titre (lignes 1 à 3, de B à N)

- Rectangle bleu foncé, sans contour.
- Ligne 1 : `COBUPRO — Reporting commercial 2025-2026` (22 pt, gras, blanc).
- Ligne 2 : `Performance par mois, famille de produits, client, commercial et région • données au 31/10/2026 • filtrer avec les segments Année et Région` (11 pt, bleu très clair).

## 11.2 Sous-titres de blocs (rectangles bleus, 12 pt, gras, blanc, hauteur ≈ 0,8 cm)

| Position | Texte |
|---|---|
| ligne 12, de B à E | `1. Performance globale — CA et marge par mois` |
| ligne 12, de G à N | `3. Analyse client — Top 10 clients selon le CA` |
| ligne 34, de B à E | `2. Analyse produit — CA, marge et taux de marque par famille` |
| ligne 34, de G à N | `4. Analyse commerciale et géographique — réalisation des objectifs` |
| ligne 56, de B à N | `5. Messages clés pour le comité de direction (lecture toutes régions)` |

## 11.3 Les 3 KPI (lignes 5 à 10, à droite des segments)

Pour chaque KPI :

1. Un **rectangle bleu foncé** (libellé, blanc, 12 pt, gras) : `Chiffre d'affaires HT` / `Marge commerciale` / `Taux de marque`.
2. En dessous, une **ellipse** blanche à contour bleu (épaisseur 2,5 pt).
3. Sélectionne l'ellipse (clic sur son **bord**, pas dans le texte) › dans la **barre de formule**, tape :
   - 1re ellipse : `='Calculs intermédiaires'!$B$9`
   - 2e ellipse : `='Calculs intermédiaires'!$C$9`
   - 3e ellipse : `='Calculs intermédiaires'!$D$9`
   puis Entrée.
4. Texte de l'ellipse : 22 pt, gras, bleu foncé, centré horizontalement et verticalement.

✅ Clique sur 2025 dans le segment : les ellipses passent à **870 812 € · 324 471 € · 37,3 %**.

## 11.4 Encadré Messages clés (lignes 57 à 70, de B à N)

Rectangle blanc à contour bleu clair, texte bleu foncé 11 pt, aligné à gauche et en haut. Recopie-y les 5 messages de l'encadré du fichier de référence, **en les reformulant avec tes mots**.

---

# Étape 12 — Onglet Questions

1. Clique dans la grande zone de texte de gauche, juste **sous la question 1(a)**, et rédige ta réponse. Fais de même pour 2(a), 3(a), 4(a).
2. Fais de même dans la zone de droite pour 1(b), 2(b), 3(b), 4(b).
3. Pour chaque réponse : lis celle du fichier de référence, **garde les chiffres**, réécris le texte **avec tes mots** et plus court si possible.
4. Avant d'écrire chaque réponse, fais la manipulation correspondante dans ton reporting :

| Question | Manipulation |
|---|---|
| 1(a) | Segment Année = 2025 puis 2026 › lire les KPI et le graphique mensuel |
| 1(b) | Lire Calculs intermédiaires J33, L33, J35 |
| 2(a) | Segment Année = 2025 › TCD Familles ; puis segment Région, une région à la fois |
| 2(b) | TCD Familles (taux de marque) |
| 3(a) | Segment Année = 2025 puis 2026 › graphique Top 10 |
| 3(b) | Graphique Top 10 sur les deux années |
| 4(a) | Segment Année = 2025 › TCD Commerciaux (sous-totaux par région) |
| 4(b) | Segment Région = Champagne-Ardenne › Nb commandes, Panier moyen, Taux de marque |

5. Agrandis les zones de texte si le texte dépasse : tire la poignée du bas.

---

# Étape 13 — Finitions et vérification finale

1. *Données › **Actualiser tout***.
2. Efface les filtres des deux segments.
3. Reporting › *Mise en page* : **Paysage**, *Ajuster* : 1 page en largeur × 1 page en hauteur, zone d'impression **A1:O72**.
4. Laisse l'onglet **Reporting commercial** sélectionné à l'ouverture (clic dessus avant d'enregistrer).
5. Liste de contrôle finale :

| ✅ | Contrôle |
|---|---|
| ☐ | Ventes : 1 488 lignes de données, aucun #N/A |
| ☐ | Calculs intermédiaires L6 et L7 = OK |
| ☐ | Sans filtre : KPI = 1 665 369 € / 629 201 € / 37,8 % |
| ☐ | Segment 2025 : KPI = 870 812 € / 324 471 € / 37,3 %, réalisation totale 95,7 % |
| ☐ | Les 2 segments pilotent les 5 TCD (tester chaque segment) |
| ☐ | Graphique mensuel dans l'ordre 1 → 12 |
| ☐ | Top 10 : n°1 en haut |
| ☐ | Boutons de champ masqués sur les 2 graphiques |
| ☐ | 8 réponses rédigées avec tes mots |
| ☐ | Fichier nommé `Nom1_Prénom1&Nom2_Prénom2.xlsx` |

6. **Ctrl+S** › rendu sur Arche.
