# Spécification des Besoins Métier (BRD)

**Projet :** `Moroccan-SME-Financial-Performance-Analytics`  
**Version :** 1.0  
**Destinataires :** Direction financière, contrôleurs de gestion, auditeurs internes, analystes crédit et recruteurs Data/Finance

---

## 1. Questions métier clés à résoudre

Le produit analytique final doit permettre de répondre, en moins de 3 clics dans Power BI et via des requêtes SQL reproductibles, aux questions suivantes :

1. **Performance & Rentabilité :** quelles PME génèrent une croissance rentable du `CA HT` entre `2023` et `2025`, et comment se répartit la `Valeur Ajoutée (VA)` entre le personnel (`617`), l'État (`616` + `IS/CM`) et l'entreprise (`EBE`/`CAF`) ?
2. **Qualité du bénéfice vs Cash :** quelles entreprises affichent un `Résultat Net` positif tout en dégradant leur `Trésorerie Nette (TN)` à cause du `BFR` (effet ciseau sur `3111` Stocks ou `3421` Clients) ?
3. **Risque de liquidité et délais de paiement :** quelles PME dépassent des seuils critiques de `DSO` (ex. `> 90 jours`) ou dépendent fortement des découverts bancaires (`5541`) malgré un `Current Ratio` apparemment rassurant ?
4. **Solvabilité et levier financier :** quel est l'impact des investissements (`CapEx`) financés par dette (`1481`) sur le `Gearing`, l'autonomie financière et la capacité de remboursement (`1481 / CAF`) ?
5. **Pression fiscale réelle :** quelles PME basculent sous la **Cotisation minimale (`6705`)** et quel est leur taux effectif d'imposition apparent `(6701 + 6705) / RAI` ?
6. **Comparaison sectorielle :** comment se positionne chaque PME par rapport à la médiane et à la moyenne de son secteur (`Commerce`, `Industrie`, `Services`) ?

---

## 2. Exigences fonctionnelles (`FR`)

| ID | Exigence fonctionnelle | Priorité | Critère d'acceptation |
|---|---|---|---|
| **FR-01** | Filtrage dynamique multi-critères | Haute | Slicers `Exercice` (`2023–2025`), `Secteur`, `PME`, `Forme juridique`, `Profil scénario` actifs sur toutes les pages |
| **FR-02** | Reconstruction fidèle du Bilan fonctionnel (CGNC) | Haute | Agrégation dynamique depuis les comptes de base `M1`–`M5` (`FRNG`, `BFR`, `TN = TA - TP`) sans double comptage |
| **FR-03** | Cascade `CPC` et `ESG` (`TFR` + `CAF`) | Haute | Affichage complet d'`ESG01` à `ESG11`, réconciliation `CAF01 = CAF02` et `Autofinancement` |
| **FR-04** | Diagnostic du cycle d'exploitation (`BFR` / Cash) | Haute | Calcul de `DSO`, `DPO`, `DIO` (`NULL` en `Services`), `CCC`, et pont `FRNG - BFR = TN` |
| **FR-05** | Suivi de l'endettement et de la solvabilité | Haute | Calcul `Autonomie financière`, `Gearing brut/net`, `Solvabilité générale`, `1481 / CAF` |
| **FR-06** | Analyse fiscale `IS` vs `Cotisation minimale` | Moyenne | Mise en évidence des 6 cas `6705`, suivi des acomptes (`3453`/`4453`) et encours `TVA` (`3455`/`4455`) |
| **FR-07** | Comparaison inter-exercices (`YoY`) & sectorielle | Haute | Écarts absolus (`MAD`) et relatifs (`%`) `2024 vs 2023` et `2025 vs 2024` ; `NULL` géré proprement pour `2023` |
| **FR-08** | Système d'alertes financières (Scoring de risque) | Moyenne | Drapeaux visuels automatiques (*Sain*, *Sous surveillance*, *Tension liquidité*) basés sur `TN`, `Gearing`, `DSO`, `RN` |
| **FR-09** | Export d'audit comptable exploitable | Haute | Classeur Excel généré automatiquement contenant les tableaux de synthèse et la matrice `PASS`/`FAIL` (`VAL01`–`VAL11`) |

---

## 3. Exigences non fonctionnelles (`NFR`)

| ID | Catégorie | Exigence |
|---|---|---|
| **NFR-01** | **Intégrité comptable** | Tolérance maximale `0,01 MAD` sur `VAL01` à `VAL10` et `0,05 MAD` sur les contrôles `TVA` (`VAL11`). Aucune valeur aberrante (`NaN`, division par zéro non protégée). |
| **NFR-02** | **Déterminisme** | Génération 100 % reproductible (aucun tirage aléatoire non figé). |
| **NFR-03** | **Sécurité / Confidentialité** | Données 100 % synthétiques ; aucune information d'identification réelle ou secret de connexion en clair dans Git (`.env` ignoré). |
| **NFR-04** | **Performance & Modélisation** | Modèle en étoile propre dans Power BI (`Dim_Company`, `Dim_Year`, tables de faits reliées par `entreprise_id` et `exercice`) sans relations `many-to-many`. |
| **NFR-05** | **Maintenabilité** | Séparation nette des scripts Python (`data_generation/`, `data_cleaning/`, `validation/`), scripts SQL numérotés et conventions de nommage `snake_case`. |
| **NFR-06** | **Lisibilité financière** | Formatage monétaire cohérent (`kMAD` ou `MDH` dans les visuels, `MAD` exact en base), ratios en `%` (1 décimale) ou `jours` (entiers). |

---

## 4. Personas utilisateurs et cas d'usage

- **Directeur Financier / Dirigeant de PME :** suivre l'évolution `CA → EBE → RN → TN` et anticiper un besoin de financement bancaire ou de recouvrement client.
- **Analyste Crédit / Banquier :** évaluer rapidement le couple risque/solvabilité (`Autonomie`, `Gearing`, `1481 / CAF`, poids des `6311`, `TN`) avant renouvellement de ligne de découvert (`5541`) ou crédit d'investissement (`1481`).
- **Auditeur Interne / Contrôleur Financier :** vérifier la piste d'audit complète (`VAL01`–`VAL11`), repérer les dérives de charges (`6125`/`6171`) et la cohérence `IS`/`TVA`.

---

## 5. Règles de gestion structurantes

1. **Unité de base unique :** tous les fichiers CSV et tables SQL stockent les montants en **dirhams marocains exacts (`MAD`)**, arrondis à 2 décimales (`DECIMAL(18,2)`).
2. **Comptes de base uniquement (`Leaf Accounts`) :** interdiction d'insérer des lignes de sous-totaux dans `bilan_actif.csv`, `bilan_passif.csv` et `cpc.csv`.
3. **Gestion de la première année (`2023`) :** tout indicateur nécessitant une moyenne bilancielle (`ROA`, `ROE`) ou une variation (`YoY`, `ΔBFR`, `CFO/CFI/CFF`) retourne explicitement **`NULL`** en `2023` (jamais `0`).
4. **Dénominateur nul ou négatif :** toute division potentiellement nulle (`DIO` en `Services`, `Taux de marge commerciale` hors `Commerce`, `Dettes/CAF` si `CAF <= 0`) est protégée (`NULL` + libellé d'état explicite en DAX/SQL).
5. **Cohérence fiscale `6701`/`6705` :** exclusion mutuelle stricte (`6701 * 6705 = 0`) sur chaque couple `(entreprise_id, exercice)`.

---

## 6. Architecture cible des pages Power BI (5 pages)

1. **Executive Overview :** KPI globaux du portefeuille (`CA`, `EBE`, `RN`, `CAF`, `TN`, `BFR`), répartition sectorielle et statut de santé des 10 PME.
2. **Rentabilité & ESG (`CPC / TFR`) :** cascade `VA → EBE → RE → RN`, marges comparées par secteur et évolution `2023–2025`.
3. **Bilan Fonctionnel, BFR & Trésorerie :** équilibre `FRNG - BFR = TN`, `DSO / DPO / DIO / CCC` et alerte *Current Ratio trompeur* (`SME002`, `SME009`).
4. **Structure Financière, Dette & Fiscalité :** `Autonomie`, `Gearing`, `1481 / CAF`, poids des `IS` vs `CM (6705)` et suivi `TVA` (`3455`/`4455`).
5. **Fiche Entreprise & Qualité d'Audit :** vue 360° d'une PME sélectionnée + synthèse de contrôle `VAL01`–`VAL11` (`PASS` / `0,00 MAD` écart).