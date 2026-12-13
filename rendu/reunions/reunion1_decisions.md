# Réunion 1 — relevé de décisions (accord agent principal / gardien de la méthode)
1. PU : colonne ajoutée « PU HT » =NOMBREVALEUR(G2;".") ; G brut conservé (comme « Prix d'achat 2 »). ACCORD.
2. Source des TCD : plage simple + nom dynamique Source =DECALER(Ventes!$A$1;0;0;NBVAL(Ventes!$A:$A);NBVAL(Ventes!$1:$1)) (méthode prof) au lieu du Tableau Excel. ACCORD (même bénéfice d'actualisation, conforme au corrigé).
3. Objectif : 3 colonnes (Objectif annuel applicable / Compteur NB.SI.ENS / Objectif compté 1 fois) ; seule la 3e est sommée. ACCORD.
4. Cellule de contrôle ΣCA=1 665 368,92 € et ΣQté=5 891 (ligne « total génétal » supprimée). 18 lignes supprimées. ACCORD.
5. Options TCD du prof (boutons/info-bulles/en-têtes masqués, vides=0, erreurs « – », formats #,##0 €, noms parlants) ; TCD commercial en forme tabulaire avec sous-totaux région + total. ACCORD.
6. Graphique mensuel : histogramme groupé CA + marge, un seul axe. ACCORD.
7. Top 10 : filtre Top 10 + tri décroissant + axe en ordre inversé + étiquettes. ACCORD (j'abandonne mon astuce du tri croissant).
8. Ajouts dans le TCD commercial : Nb commandes et Panier moyen (sert Q4b). Projection 1b en SOMME.SI.ENS hors segments dans Calculs intermédiaires. ACCORD.
9. Type client : conservé avec INDEX/EQUIV (Segment à gauche de l'ID, RECHERCHEV impossible) → ÉCART ACCEPTABLE, utile pour Q3b.
10. Mois : MOIS() numérique (robuste quelle que soit la langue d'Excel), Année via ANNEE(). ACCORD.
11. Q4 2026 : le TCD compare le CA à l'objectif annuel (consigne) ; la réponse signale le biais 10 mois/12 et donne le taux au prorata (95,3 %).
12. Correction chiffrée : taux de réalisation 2025 = 870 812 / 910 000 = 95,7 % (et non 96,8 %).
13. Livrable complémentaire : pas-à-pas pour que l'étudiant sache refaire/justifier chaque étape et doive ouvrir-actualiser-enregistrer dans Excel.
