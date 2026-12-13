# Examen COBUPRO : pas-à-pas pour refaire et défendre le fichier

> Le sujet autorise l'IA « comme assistance » mais sanctionne un devoir « entièrement réalisé par celle-ci ». **Reconstruis le classeur dans Excel en suivant les étapes 1 à 5 de ce guide.** Le fichier `COBUPRO_reference.xlsx` sert de **référence de contrôle** : comparer tes chiffres, tes formules et tes TCD aux siens. Reformule ensuite les réponses avec tes mots, puis enregistre ton propre fichier sous le nom `Nom1_Prénom1&Nom2_Prénom2.xlsx`. (Le fichier de référence a été généré par programme, ses propriétés le montrent.)

## 0. Ouvrir le fichier
1. Ouvre le fichier dans Excel (Windows ou Mac, version 2016 ou plus récente). Les TCD sont recalculés automatiquement à l'ouverture.
2. Si un bandeau « Mode protégé » apparaît, clique sur **Activer la modification**. Fais ensuite *Données › Actualiser tout*, puis enregistre.
3. Vérifie : les KPI affichent 1 665 369 € / 629 201 € / 37,8 % quand aucun filtre n'est actif. Avec le segment Année = 2025, ils affichent 870 812 € / 324 471 € / 37,3 %.

## 1. Comprendre la donnée (granularité)
- Onglet Ventes : **1 ligne = 1 commande d'un produit** (1 488 numéros de commande pour 1 488 lignes). Une SOMME de CA est donc juste, et un NB de N_Commande donne un nombre de commandes.
- Période : du 01/01/2025 au 31/10/2026. **2026 ne couvre que 10 mois** : il faut en tenir compte pour les objectifs et la projection.

## 2. Structurer / nettoyer (qualité de la base, 3 pts)
| Piège trouvé | Correction | Où |
|---|---|---|
| 17 lignes « sous-total Pxxx » et 1 ligne « total génétal » au milieu des données | supprimées (filtre sur Code_Produit commençant par « sous-total » / « total », puis suppression des lignes) | Ventes |
| Prix unitaire stocké en **texte** avec un point (« 776.56 ») | nouvelle colonne **PU HT** `=NOMBREVALEUR(G2;".")`, colonne G brute conservée (comme « Prix d'achat 2 » du corrigé) | Ventes H |
| Dates affichées en nombres (45961…) | format Date courte | Ventes A |
| Objectif de Sarah Richard = 99 999,99999999 € | arrondi à 100 000 € | Commercial C5 |
| Lien externe vers un autre classeur + nom « Source » en #REF! | lien rompu, nom recréé correctement | Données › Modifier les liens / Gestionnaire de noms |

**Contrôle** (Calculs intermédiaires I5:L7) : la somme du CA de la base nettoyée (1 665 368,92 €) et la somme des quantités (5 891) sont égales à la ligne « total » de l'export → rien n'a été perdu.

## 3. Enrichir (5 pts) : colonnes ajoutées dans Ventes
| Col. | Titre | Formule (ligne 2, à tirer vers le bas) |
|---|---|---|
| H | PU HT | `=NOMBREVALEUR(G2;".")` |
| I | Année | `=ANNEE(A2)` |
| J | Mois | `=MOIS(A2)` |
| K | Produit | `=RECHERCHEV($D2;Produits!$A$1:$D$18;2;FAUX)` |
| L | Famille | `=RECHERCHEV($D2;Produits!$A$1:$D$18;3;FAUX)` |
| M | Prix d'achat unitaire | `=RECHERCHEV($D2;Produits!$A$1:$D$18;4;FAUX)` |
| N | Nom client | `=SIERREUR(RECHERCHEV($C2;Clients!$B$1:$C$81;2;FAUX);"Non renseigné")` |
| O | Type client | `=SIERREUR(INDEX(Clients!$A$1:$A$81;EQUIV($C2;Clients!$B$1:$B$81;0));"Non renseigné")` (le segment est à **gauche** de l'ID, RECHERCHEV ne peut pas le chercher) |
| P | Nom commercial | `=SIERREUR(RECHERCHEV($E2;Commercial!$A$1:$D$10;2;FAUX);"Non renseigné")` |
| Q | Région | `=SI(DROITE($E2;1)="A";"Alsace";SI(DROITE($E2;1)="B";"Lorraine";SI(DROITE($E2;1)="C";"Champagne-Ardenne";"Non renseigné")))` |
| R | CA HT | `=F2*H2` |
| S | Coût d'achat | `=F2*M2` |
| T | Marge | `=R2-S2` |
| U | Objectif annuel applicable | `=SI(I2=2025;RECHERCHEV($E2;Commercial!$A$1:$D$10;3;FAUX);RECHERCHEV($E2;Commercial!$A$1:$D$10;4;FAUX))` |
| V | Compteur objectif | `=SI(NB.SI.ENS($E$2:E2;E2;$I$2:I2;I2)=1;1;0)` |
| W | Objectif compté | `=U2*V2` |

- Onglet Commercial : colonne D **Objectif 2026** `=C2*(1+$G$2)` avec G2 = 10 %.
- **Pourquoi 3 colonnes pour l'objectif ?** L'objectif est annuel et par commercial, alors que la base est à la commande. Si on le recopiait sur chaque ligne, le TCD le sommerait autant de fois qu'il y a de commandes. Le compteur NB.SI.ENS (même technique que le « compteur de clients par agent » du fil rouge partie 3) ne garde l'objectif **qu'une fois par couple (commercial, année)**. C'est le point « respect de la granularité des données et des objectifs » du barème.
- **Nom dynamique « Source »** (*Formules › Gestionnaire de noms*) : `=DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1))`. Tous les TCD utilisent `Source` : si on ajoute des lignes, il suffit d'actualiser.

## 4. Analyser (4 pts) : TCD, un seul cache
Tous les TCD sont créés sur la source `Source`. Ils partagent donc le même cache, ce qui permet de relier les segments à tous.

**Champs calculés** (*Analyse du TCD › Champs, éléments et jeux › Champ calculé*) :
- Taux de marque = `=Marge/'CA HT'` → calculé sur les **sommes**, pas comme une moyenne des taux ligne par ligne. Le sujet précise : « se calcule en fonction du prix de vente ».
- Taux de réalisation = `='CA HT'/'Objectif compté'`.

| TCD | Feuille | Lignes | Valeurs |
|---|---|---|---|
| TCD_KPI | Calculs intermédiaires B5 | – | Chiffre d'affaires, Marge commerciale, Taux de marque (%) |
| TCD_Mensuel → graphique 1 | Calculs intermédiaires B13 | Année, Mois | CA, Marge |
| TCD_Top10_Clients → graphique 2 | Calculs intermédiaires F13 | Nom client (filtre *10 premiers* sur le CA + tri décroissant) | CA |
| TCD_Familles | Reporting B37 | Famille (tri décroissant CA) | CA, Marge, Taux de marque |
| TCD_Commerciaux | Reporting G37 | Région, Nom commercial (forme **tabulaire**, sous-totaux par région) | CA, Objectif, Taux de réalisation, Nb commandes (NB de N_Commande), Panier moyen (MOYENNE du CA), Taux de marque |

Options appliquées aux TCD visibles, comme dans le cours (chap. 1, p. 27-38) : valeurs renommées, format `# ##0 €` / `0,0 %`, boutons développer/réduire, info-bulles et étiquettes de champs masqués, **ajustement automatique de la largeur des colonnes décoché**, cellules vides = 0, erreurs = « – ».

**Segments** Année et Région : *Insertion › Segment*, puis *clic droit › Connexions de rapport* et cocher les **5 TCD** (KPI compris).

**KPI** : 3 ellipses liées à des cellules (sélectionner l'ellipse, taper `=` dans la barre de formule, puis cliquer la cellule). Les cellules B9:D9 de Calculs intermédiaires contiennent `=LIREDONNEESTABCROISDYNAMIQUE("Chiffre d'affaires";$B$5)`, etc. Les KPI suivent donc les segments.

**Tri** : dans TCD_Mensuel, trier Année et Mois en ordre croissant (sinon le graphique 1 suit l'ordre des données). Dans TCD_Commerciaux, trier Région et Nom commercial de A à Z.

**Style** : *Création › Styles de tableau croisé dynamique* → un seul style, d'une seule couleur, sur tous les TCD (chap. 1).

**Graphiques croisés** : histogramme groupé CA + marge par mois (axe Année > Mois) ; barres Top 10 avec axe vertical en « catégories en ordre inverse » pour avoir le n°1 en haut, et étiquettes de données. Sur chaque graphique : *Analyse du graphique croisé dynamique › Boutons de champ › Masquer tout*.

## 5. Piloter (reporting, 4 pts)
Bandeau titre, sous-titre par bloc, KPI, segments à gauche, quadrillage masqué. Mise en forme conditionnelle du taux de réalisation : vert ≥ 100 %, orange 80-100 %, rouge < 80 %. Encadré « Messages clés ». Zone d'impression paysage sur une page.

**Projection 2026** (Calculs intermédiaires I9:O39, en SOMME.SI.ENS, volontairement **hors segments**) : réel janv.–oct. 2026 + nov.–déc. 2025 × (1 + évolution janv.–oct.). Résultat : ≈ 946 k€ de CA et 362 k€ de marge. Contrôle par le prorata ×12/10 : 953 k€.

## 6. Interpréter (4 pts)
Les réponses sont dans l'onglet bleu **Questions**. Pour chacune, refais la manipulation du segment indiquée (ex. Année = 2025 pour le top 3 2025, Région = Champagne-Ardenne pour 2b et 4b) et **reformule avec tes mots**.
