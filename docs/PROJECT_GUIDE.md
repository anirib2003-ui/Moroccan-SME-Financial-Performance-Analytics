# PROJECT GUIDE — Moroccan SME Financial Performance Analytics

Documentation technique, comptable et analytique du projet **Moroccan-SME-Financial-Performance-Analytics** (exercices **2023–2025**, devise : **MAD**). Pour la vue d'ensemble, voir [`README.md`](../README.md).

---

## 1. Contexte métier & Référentiel marocain

L'objectif est de fournir un dispositif de pilotage financier et d'audit interne conforme aux exigences comptables et fiscales marocaines :

* **Norme comptable :** Plan Comptable Général Marocain (**PCGM / CGNC**), avec séparation stricte des données de **stock** (`Bilan Actif`, `Bilan Passif`) et des données de **flux** (`CPC`, `ESG`).
* **Cadre fiscal intégré :** Impôt sur les Sociétés progressif selon la **Loi de Finances 2023 (LF 2023)**, **Cotisation Minimale (compte `6705`)** et **TVA**.
* **Périmètre analytique :** 10 PME réparties sur 3 secteurs (`Industrie` : 3 · `Commerce` : 4 · `Services` : 3) et 10 profils financiers contrastés, sur 3 exercices (`2023`, `2024`, `2025`).

Documents complémentaires du dossier `docs/` : [`project_charter.md`](project_charter.md) · [`business_requirements.md`](business_requirements.md) · [`accounting_data_model_cgnc.md`](accounting_data_model_cgnc.md) · [`data_dictionary.md`](data_dictionary.md) · [`kpi_specification.md`](kpi_specification.md).

---

## 2. Pipeline de données & Architecture SQL Server (`Moroccan_SME_Performance_DB`)

### Pipeline Python (`python/`) & traçabilité (`data/`, `reports/`)
1. `python/data_generation/generate_sme_datasets.py` → génération des 6 CSV bruts dans `data/raw/` (`dim_company`, `bilan_actif`, `bilan_passif`, `cpc`, `esg`, `flux_capitaux_annexe`).
2. `python/data_cleaning/clean_and_prepare.py` → nettoyage et préparation dans `data/processed/` (avec `audit_report_phase02.xlsx`).
3. `python/validation/validate_and_freeze.py` → gel des données finales (`data/final/`, `data/processed/phase03_frozen_manifest.json`) et export de `reports/phase03_quality_audit_report.xlsx`.
4. `python/etl/load_to_sqlserver.py` → chargement vers SQL Server (`.\SQLEXPRESS`).

### Scripts SQL (`sql/`) & objets de la base
Scripts exécutés dans l'ordre : `sql/database/01_create_database.sql` → `sql/tables/02_create_tables.sql` → `sql/views/03_create_kpi_views.sql` → `sql/analysis/04_audit_and_analysis.sql`.

La base locale **`Moroccan_SME_Performance_DB`** (`.\SQLEXPRESS`) repose sur **8 objets** (6 tables et 2 vues analytiques) :

| Objet SQL | Type | Rôle & principaux champs documentés |
|---|---|---|
| `dim_company` | Dimension | Référentiel des 10 PME : `entreprise_id`, `raison_sociale`, `secteur`, `profil_scenario` |
| `dim_year` | Dimension | Axe temporel (`2023`, `2024`, `2025`) : `exercice` |
| `bilan_actif` | Fait (Stock) | Actif CGNC : `masse_cgnc`, `code_compte`, `libelle_compte`, `montant_brut`, `amortissements`, `montant_net` |
| `bilan_passif` | Fait (Stock) | Passif CGNC : `rubrique_bilan`, `masse_cgnc`, `code_compte`, `libelle_compte`, `montant_net` |
| `cpc` | Fait (Flux) | Compte de Produits et Charges : `section_cpc`, `code_compte`, `libelle_compte`, `montant_ht` |
| `esg` | Fait (Flux) | État des Soldes de Gestion (TFR & CAF) : `tableau_esg`, `code_solde`, `libelle_solde`, `montant_mad`, `ordre_esg` |
| `vw_financial_kpis` | Vue | KPI pré-calculés et drapeaux d'alerte : `ca_ht`, `bfr`, `bfr_jours_ca`, `autonomie_financiere_pct`, `capacite_remb_caf`, `alerte_perte_nette`, `alerte_tn_negative`, `alerte_dso_eleve` |
| `vw_sql_audit_val01_val11` | Vue | Journal d'audit automatisé (règles `VAL01`–`VAL11`) : `entreprise_id`, `exercice`, `regle`, `statut`, `ecart_mad`, `tolerance_mad` |

---

## 3. Modélisation sémantique Power BI & Couche DAX / TMDL

### Schéma en étoile (`powerbi/Moroccan_SME_Performance.pbix`)
* **12 relations actives `1:*`** reliant `dim_company` et `dim_year` aux tables/vues de faits.
* **Direction de filtrage croisé :** `Unique` (des dimensions vers les faits uniquement).
* **Intégrité des agrégations :** sommation automatique (`Σ`) désactivée sur les attributs numériques de dimension (`exercice`, identifiants) et segment `exercice` configuré en **`Sélection simple`** afin d'interdire le cumul d'états de patrimoine (`Bilan`, `FRNG`, `BFR`, `Trésorerie Nette`) sur plusieurs exercices.

### Mesures DAX (`_Mesures` — 53 mesures via TMDL)
Les mesures déterministes sont centralisées dans `_Mesures` et réparties dans **6 dossiers fonctionnels** :

* **Synthèse exécutive & Rentabilité (dossier `01`) :** `Total CA HT`, `Total EBE`, `Marge EBE %`, `Total RN`, `Marge Nette %`, `Total CAF`, `ROE %`
* **`02 - Marges & Benchmark` :** mesures de marges et comparaison aux moyennes sectorielles (`Marge EBE % Secteur`)
* **`03 - Bilan & Liquidite` (13 mesures) :** `Autonomie Financiere %`, `BFR`, `Cash Ratio`, `Current Ratio`, `Dette Nette`, `Dette Nette / EBE`, `Ecart Actif Passif`, `FRNG`, `Gearing Brut %`, `Quick Ratio`, `Total Actif Net`, `Total Passif Net`, `Tresorerie Nette`
* **`04 - Cycle & Cash-Flow` (9 mesures) :** `CCC (jours)`, `DIO (jours)`, `DPO (jours)`, `DSO (jours)`, `Total CAPEX`, `Total CFF`, `Total CFI`, `Total CFO`, `Total FCF`
* **`05 - Detail CGNC` :** mesures d'analyse détaillée des états CGNC
* **`06 - Alertes & Audit` :** indicateurs de suivi des contrôles SQL (`Nb Tests Audit`, `Nb Tests FAIL`) et des alertes de risque (`Nb Alertes Perte Nette`, `Nb Alertes TN Neg`, `Nb Alertes DSO Eleve`)

---

## 4. Réconciliation comptable & financière complète (Exercice 2025)

### A. Passage CPC → Résultat Net (`Page 02`)

| Section CPC | Montant (MAD) |
|---|---:|
| Exploitation — Produits | 267 280 000,00 |
| Exploitation — Charges | 241 830 000,00 |
| Financier — Produits | 155 500,00 |
| Financier — Charges | 3 655 500,00 |
| Impôts sur les résultats | 4 600 625,00 |
| Non courant — Produits | 0,00 |
| Non courant — Charges | 0,00 |
| **Total Produits** | **267 435 500,00** |
| **Total Charges + Impôts** | **250 086 125,00** |
| **Résultat Net calculé (`Produits - Charges`)** | **17 349 375,00** |

* **Vérification `Marge Nette %` :** `17 349 375 / 266 800 000 = 6,50%` → **`6,5%`** affiché sur la carte KPI.
* **Vérification `ROE %` :** `17 349 375 / 86 209 125 = 20,12%` → **`20,1%`** affiché sur les pages `01` et `03`.

### B. Équilibre du Bilan & Solvabilité (`Page 03`)

| Masse / Rubrique | Brut (MAD) | Amort./Prov. (MAD) | Net (MAD) |
|---|---:|---:|---:|
| **Actif — `M2`** (Actif immobilisé) | 122 944 000,00 | 45 574 000,00 | 77 370 000,00 |
| **Actif — `M3`** (Actif circulant HT) | 104 904 283,33 | 0,00 | 104 904 283,33 |
| **Actif — `M5`** (Trésorerie — Actif)* | 11 686 947,91 | 0,00 | 11 686 947,91 |
| **Total Actif** | **239 535 231,24** | **45 574 000,00** | **193 961 231,24** |
| **Passif — Capitaux propres** | — | — | **86 209 125,00** |
| **Passif — CP assimilés** | — | — | **0,00** |
| **Total Passif Net** | — | — | **193 961 231,24** |
| **Écart Actif − Passif** | — | — | **0,00** |

*\*Montant `M5` déduit et vérifié exactement par différence : `193 961 231,24 - 77 370 000,00 - 104 904 283,33 = 11 686 947,91 MAD`.*

* **Vérification `Autonomie Financière %` :** `86 209 125,00 / 193 961 231,24 = 44,45%` → **`44,4%`**.
* **Équilibre financier fonctionnel :** `FRNG (58M) - BFR (55M) = Trésorerie Nette (3M)`.
* **Liquidité générale :** `Current Ratio = 2,00`.

### C. Cycle d'exploitation & Cash-Flow par PME (`Page 05`, Exercice 2025)

| PME | DSO (j) | DIO (j) | DPO (j) | CCC (j) | CFO (MAD) | CFI (MAD) | CAPEX (MAD) | FCF (MAD) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Atlas Distribution** | 44,6 | 63,1 | 45,3 | 62,4 | 2 830 058 | -900 000 | 900 000 | 1 930 058 |
| **Atlas Industrie** | 56,3 | 111,7 | 72,6 | 95,4 | 7 100 181 | -3 000 000 | 3 000 000 | 4 100 181 |
| **Conseil Plus Maroc** | 148,5 | — | 83,7 | 64,8 | 1 342 358 | -900 000 | 900 000 | 442 358 |
| **Digital Solutions Maroc** | 60,5 | — | 60,1 | 0,4 | 2 494 383 | -500 000 | 500 000 | 1 994 383 |
| **Maghreb Agro** | 59,2 | 104,3 | 68,6 | 94,9 | 4 504 313 | -1 500 000 | 1 500 000 | 3 004 313 |
| **Maghreb Trading** | 80,0 | 86,1 | 48,9 | 117,2 | -1 589 464 | -1 400 000 | 1 400 000 | -2 989 464 |
| **Maroc Services Pro** | 56,3 | — | 83,8 | -27,5 | 1 317 028 | -300 000 | 300 000 | 1 017 028 |
| **Rif Commerce** | 41,3 | 66,0 | 55,5 | 51,8 | 1 420 590 | -400 000 | 400 000 | 1 020 590 |
| **Souss Manufacturing** | 61,2 | 132,1 | 62,0 | 131,3 | 1 001 417 | -500 000 | 500 000 | 501 417 |
| **Souss Market** | 46,4 | 145,5 | 49,7 | 142,2 | -125 209 | -200 000 | 200 000 | -325 209 |
| **Total / Moyenne** | **65,4** | **101,3** | **63,0** | **73,3** | **20 295 655** | **-9 600 000** | **9 600 000** | **10 695 655** |

* **Formule `CCC` vérifiée sur chaque ligne :** `DSO + DIO - DPO = CCC` (avec `DIO = 0` pour les 3 sociétés de Services).
* **Démonstration de la moyenne `DIO` :** `708,8 / 7 = 101,26 j` (`101,3 j` affiché pour les 7 entreprises stockistes) contre `708,8 / 10 = 70,88 j` sur le portefeuille complet ; d'où `65,43 + 70,88 - 63,02 = 73,29 j` (**`73,3 j`** exact).
* **Formule `FCF` vérifiée sur chaque ligne :** `FCF = CFO + CFI = CFO - CAPEX` (`20 295 655 - 9 600 000 = 10 695 655 MAD`, soit **`11M`** arrondi sur la carte KPI). Deux PME affichent un FCF négatif en 2025 : **Maghreb Trading** (`-2 989 464 MAD`) et **Souss Market** (`-325 209 MAD`).

---

## 5. Audit SQL (`VAL01`–`VAL11`) & Alertes financières (`Page 04`)

* **Validation globale (`2023–2025`) :** **280 contrôles** exécutés via `vw_sql_audit_val01_val11`, **`0 FAIL`**.
* **Vue filtrée `2025` :** **`110` tests** (`10 PME × 11 règles VAL01–VAL11`), **`0 FAIL`**, `Ecart Actif Passif = 0,00 MAD`.
* **Synthèse des alertes `2025` :**
  * `Nb Alertes Perte Nette` : **`0`**
  * `Nb Alertes TN Neg` : **`4`** (cohérent avec les 4 soldes de Trésorerie Nette négatifs observés dans la synthèse Cash-Flow)
  * `Nb Alertes DSO Eleve` : **`1`** (**Conseil Plus Maroc** présente un DSO de **`148,5 jours`**, nettement supérieur à la deuxième valeur du portefeuille, Maghreb Trading à `80,0 j`)

---

## 6. Guide de lecture des captures actuelles (`assets/1.png`–`5.png`)

1. **Page `02` (`ESG` & `CPC`) :** les sous-totaux automatiques (`569 015 500,00` dans `ESG` et `517 521 625,00` dans `CPC`) cumulent des agrégats non additifs (sous-totaux `TFR`/`CAF` et `Produits + Charges`) — lire les lignes de détail par section/tableau.
2. **Page `03` (`Évolution FRNG, BFR & Trésorerie Nette`) :** la série `Trésorerie Nette` (`3M`) est tracée sur un axe secondaire (`2M–4M`), ce qui la positionne visuellement à mi-hauteur face à `55M`/`58M` ; lire la valeur numérique réelle (`3M`).
3. **Page `04` (`Journal d'Audit SQL`) :** la ligne `Total` additionne les tolérances unitaires (`tolerance_mad`) ; chaque contrôle doit être lu individuellement au niveau `(raison_sociale, exercice, regle)`.
4. **Séries historiques `2023–2025` :** les graphiques d'évolution sont filtrés sur l'exercice sélectionné (`2025`) dans ces captures statiques ; dans le fichier `.pbix`, la désactivation des interactions du segment `exercice` ou le changement d'année permet de comparer `2023`, `2024` et `2025`.

---

## 7. Points clés pour la présentation en entretien technique

1. **Rigueur comptable avant la visualisation :** modèle fondé sur le CGNC/PCGM et la LF 2023, distinction stock/flux (`Sélection simple` sur `exercice`), et réconciliation au dirham près (`Actif = Passif = 193 961 231,24 MAD`).
2. **Qualité de données automatisée :** intégration native d'une vue d'audit SQL (`vw_sql_audit_val01_val11`) exposée dans le rapport Power BI (`280` contrôles, `0 FAIL`).
3. **Capacité de diagnostic financier :** croisement des pages `01` à `05` permettant de relier les alertes de risque (`TN négative = 4`, `DSO élevé = 1`) à leurs causes opérationnelles (`Conseil Plus Maroc` à `148,5 j` de DSO, `Souss Market` à `145,5 j` de DIO et `142,2 j` de CCC, `Maghreb Trading` à `-2 989 464 MAD` de FCF).