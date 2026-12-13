# Plan v1 (agent principal — priorité : efficacité) — Examen COBUPRO

## Diagnostic de la base (Ventes, 1506 lignes brutes)
- Granularité : 1 ligne = 1 commande = 1 produit (1488 n° de commande uniques sur 1488 lignes valides).
- Pièges trouvés :
  1. 18 lignes « sous-total Pxxx » + 1 « total génétal » intercalées (date/client/commercial vides, PU = "799.31   360490.72").
  2. Prix_Unitaire_HT stocké en TEXTE avec point décimal ("776.56") — 1493 textes, 13 nombres.
  3. Colonne Date = numéros de série (entiers) : à formater en date.
  4. Objectif de C002A = 99999,99999999 (arrondi à 100 000).
  5. Lien externe vers "Corrigé_examen_COBUPRO.xlsx" + nom défini "Source" en #REF! → à supprimer.
- Période : 01/01/2025 → 31/10/2026 (2026 = 10 mois seulement).

## Nettoyage
- Supprimer les 19 lignes de sous-totaux/total.
- PU : convertir en nombre dans une nouvelle colonne via formule =NBVAL(G2;".") (indépendant des paramètres régionaux) ; garder G brut.
- Mettre la base sous forme de Tableau Excel (T_Ventes) pour que les TCD s'étendent automatiquement.

## Enrichissement (colonnes formules dans Ventes)
Année =ANNEE(A2) | Mois =MOIS(A2) | Produit, Famille, Prix d'achat unitaire (RECHERCHEV FAUX sur Produits)
Nom client (RECHERCHEV), Segment client (INDEX/EQUIV car Segment à gauche de l'ID)
Nom commercial (RECHERCHEV) | Région =SI(DROITE(E2;1)="A";"Alsace";SI(DROITE(E2;1)="B";"Lorraine";"Champagne-Ardenne"))
CA HT = Qté × PU | Coût d'achat = Qté × PA | Marge = CA − Coût
Objectif annuel : dans Commercial, colonne « Objectif 2026 » = Objectif 2025 × 1,1 ; dans Ventes, colonne « Objectif » qui ne porte l'objectif qu'une seule fois par couple (commercial, année) :
  =SI(NB.SI.ENS($E$2:E2;E2;$Année$2:Année2;Année2)=1; SI(Année=2025;RECHERCHEV(obj2025);RECHERCHEV(obj2026)); 0)
  (même logique que le « compteur » NB.SI.ENS du corrigé fil rouge partie 3).

## Analyse : 1 seul cache TCD (même source) → onglet « Calculs intermédiaires » + onglet « Reporting commercial »
- TCD KPI (pas de lignes) : CA, Marge, Taux de marque (champ calculé = Marge/CA) → zones de texte liées (textlink) sur le reporting, comme dans le corrigé.
- TCD/graphique 1 : lignes Année > Mois ; valeurs CA + Marge → graphique croisé combiné (histogramme CA + courbe marge).
- TCD 2 : lignes Famille ; valeurs CA, Marge, Taux de marque (champ calculé Marge/CA, pas moyenne des taux ligne à ligne).
- TCD/graphique 3 : lignes Nom client ; CA ; filtre Top 10 sur CA ; tri décroissant ; graphique barres.
- TCD 4 : lignes Région > Nom commercial ; CA, Objectif, Taux de réalisation (champ calculé CA/Objectif) + mise en forme conditionnelle.
- Segments Année et Région connectés à TOUS les TCD (connexions de rapport).
- Titres en formes, mise en forme pro « grand écran ».

## Interprétation
- Onglet Questions : réponses rédigées dans les zones prévues, chiffrées.
- Projection 2026 (Q1b) : méthode saisonnière = CA réel janv–oct 2026 + (CA nov–déc 2025 × taux d'évolution janv–oct 2026/2025), comparée au prorata simple ×12/10 ; idem marge. Calculs en formules dans Calculs intermédiaires.

## Outil
Génération via EPPlus (.NET) : vrais TCD, champs calculés, segments, graphiques croisés, actualisation à l'ouverture.
