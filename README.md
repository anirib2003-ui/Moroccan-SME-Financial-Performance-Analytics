# Moroccan SME Financial Performance Analytics (CGNC | LF 2023)

Projet analytique décisionnel **end-to-end** (Python · SQL Server · Modélisation en étoile · DAX/TMDL · Power BI) dédié au pilotage de la performance financière, de l'équilibre bilanciel, du cycle d'exploitation et du contrôle d'audit comptable d'un portefeuille de **10 PME marocaines** sur les exercices **2023–2025**.

Le modèle respecte le **Code Général de la Normalisation Comptable (CGNC / PCGM)** ainsi que la fiscalité marocaine applicable (**IS progressif LF 2023**, **Cotisation Minimale — compte `6705`**, **TVA**) et intègre une traçabilité qualité complète (`audit_report_phase02.xlsx`, `phase03_quality_audit_report.xlsx`, `phase03_frozen_manifest.json`) ainsi qu'un contrôle d'audit SQL automatisé (**280 tests `VAL01`–`VAL11`, `0 FAIL`**).

---

## Chiffres clés du portefeuille (Exercice 2025)

| Indicateur | Valeur (2025) | Détail / Vérification |
|---|---:|---|
| **Chiffre d'affaires HT** | **267M MAD** | `266 800 000,00 MAD` (`+11,4%` vs N-1) |
| **EBE / Marge EBE %** | **37M MAD** | `13,7%` du CA HT |
| **Résultat Net / Marge Nette %** | **17M MAD** | `17 349 375,00 MAD` (`6,5%` du CA HT) |
| **CAF (Capacité d'Autofinancement)** | **28M MAD** | Ressource interne d'autofinancement |
| **ROE %** | **20,1%** | `17 349 375 / 86 209 125` |
| **Total Actif Net = Total Passif Net** | **193 961 231,24 MAD** | Écart Actif/Passif : **`0,00 MAD`** |
| **FRNG / BFR / Trésorerie Nette** | **58M / 55M / 3M MAD** | `FRNG - BFR = Trésorerie Nette` |
| **Current Ratio / Autonomie Financière** | **2,00 / 44,4%** | Capitaux propres : `86 209 125,00 MAD` |
| **Cash-Flow (CFO / CFI / FCF)** | **20,30M / -9,60M / 10,70M MAD** | `FCF = CFO + CFI` (`10 695 655 MAD`) |
| **Cycle Cash (DSO / DIO / DPO / CCC)** | **65,4 / 101,3* / 63,0 / 73,3 j** | `*DIO` sur les 7 PME avec stocks (`70,9 j` sur 10 PME) |
| **Audit SQL & Alertes (2025)** | **110 tests / `0 FAIL`** | `0` perte nette · `4` TN négatives · `1` DSO élevé |

---

## Aperçu du tableau de bord Power BI (5 pages)

### 01 — Synthèse Exécutive (`assets/1.png`)
Vue direction générale regroupant les KPI clés (`CA HT`, `EBE`, `Marge EBE %`, `RN`, `ROE %`, `Trésorerie Nette`), le classement des PME par EBE et la comparaison de chaque **Marge EBE %** à sa moyenne sectorielle (`Industrie`, `Commerce`, `Services`).

![Synthèse Exécutive](assets/1.png)

### 02 — Performance & ESG (`assets/2.png`)
Analyse du **Compte de Produits et Charges (CPC)** et de l'**État des Soldes de Gestion (TFR & CAF)** selon le référentiel CGNC, avec évolution `CA HT`, `EBE` et `Marge EBE %`.

![Performance & ESG](assets/2.png)

### 03 — Bilan, Liquidité & Solvabilité (`assets/3.png`)
Suivi de l'équilibre financier structurel (`FRNG`, `BFR`, `Trésorerie Nette`), des ratios de liquidité/solvabilité (`Current Ratio`, `Autonomie Financière %`, `ROE %`) et des matrices détaillées **Bilan Actif** (`Brut`, `Amortissements`, `Net`) et **Bilan Passif** équilibrées au dirham près (`193 961 231,24 MAD`).

![Bilan, Liquidité & Solvabilité](assets/3.png)

### 04 — Audit Comptable & Alertes de Risque (`assets/4.png`)
Tableau de contrôle interne combinant le résultat des règles SQL **`VAL01`–`VAL11`** (`110` contrôles sur 2025, `0 FAIL`, écart Actif/Passif `0,00 MAD`) et la matrice des alertes financières (`Perte nette = 0`, `TN négative = 4`, `DSO élevé = 1`).

![Audit & Alertes](assets/4.png)

### 05 — Cycle d'Exploitation, BFR & Cash-Flow (`assets/5.png`)
Décomposition du **Cash Conversion Cycle** (`DSO`, `DIO`, `DPO`, `CCC`) par PME et rapprochement avec les flux de trésorerie (`CFO`, `CFI`, `CFF`, `CAPEX`, `FCF`) et la `CAF`.

![Cycle & Cash-Flow](assets/5.png)

---

## Portefeuille des 10 PME modélisées (Exercice 2025)

| PME | Secteur | Profil scénario | CA HT (MAD) | CCC (j) | FCF (MAD) |
|---|---|---|---:|---:|---:|
| **Atlas Distribution** | Commerce | Benchmark sain | 32 600 000 | 62,4 | 1 930 058 |
| **Atlas Industrie** | Industrie | Capitalistique rentable | 49 000 000 | 95,4 | 4 100 181 |
| **Conseil Plus Maroc** | Services | Rentable mais BFR lourd | 19 800 000 | 64,8 | 442 358 |
| **Digital Solutions Maroc** | Services | Cash Cow digitale | 12 400 000 | 0,4 | 1 994 383 |
| **Maghreb Agro** | Industrie | Expansion par dette | 38 500 000 | 94,9 | 3 004 313 |
| **Maghreb Trading** | Commerce | Croissance tendue BFR | 51 000 000 | 117,2 | -2 989 464 |
| **Maroc Services Pro** | Services | Profil volatil | 6 400 000 | -27,5 | 1 017 028 |
| **Rif Commerce** | Commerce | Redressement (Turnaround) | 17 800 000 | 51,8 | 1 020 590 |
| **Souss Manufacturing** | Industrie | Pression salariale et énergie | 22 800 000 | 131,3 | 501 417 |
| **Souss Market** | Commerce | Surstockage et érosion de marge | 16 500 000 | 142,2 | -325 209 |
| **Total / Moyenne** | **3 secteurs** | **10 PME (2023–2025)** | **266 800 000** | **73,3** | **10 695 655** |

*Note : la valeur `CA HT` de Souss Market (`16 500 000 MAD`) correspond exactement au solde entre le total affiché (`266 800 000 MAD`) et la somme des 9 autres lignes.*

---

## Architecture technique

* **Pipeline Python (`python/`) :**
  * `data_generation/generate_sme_datasets.py` — génération des états financiers synthétiques (`data/raw/`)
  * `data_cleaning/clean_and_prepare.py` — préparation et nettoyage (`data/processed/`)
  * `validation/validate_and_freeze.py` — validation qualité, gel des données (`phase03_frozen_manifest.json`, `data/final/`) et export du rapport d'audit (`reports/phase03_quality_audit_report.xlsx`)
  * `etl/load_to_sqlserver.py` — chargement vers SQL Server (`.\SQLEXPRESS`)
* **Base de données SQL Server (`sql/`) :** instance locale `.\SQLEXPRESS`, base `Moroccan_SME_Performance_DB`, **8 objets** (`dim_company`, `dim_year`, `bilan_actif`, `bilan_passif`, `cpc`, `esg`, `vw_financial_kpis`, `vw_sql_audit_val01_val11`), avec fichier annexe `flux_capitaux_annexe.csv` conservé dans `data/`.
* **Modèle Power BI (`powerbi/Moroccan_SME_Performance.pbix`) :** schéma en étoile avec **12 relations actives `1:*`** (filtrage croisé `Unique` depuis les dimensions, sommation `Σ` désactivée sur les attributs numériques de dimension).
* **Couche sémantique :** **53 mesures DAX déterministes** importées via **TMDL** dans `_Mesures`, organisées en **6 dossiers fonctionnels**.
* **Contrôle qualité :** **280 tests SQL d'audit** validés sur `2023–2025` (`0 FAIL` sur les règles `VAL01`–`VAL11`).

---

## Documentation du projet (`docs/`)

* [`project_charter.md`](docs/project_charter.md) — cadrage, objectifs et périmètre du projet
* [`business_requirements.md`](docs/business_requirements.md) — exigences métier et analytiques
* [`accounting_data_model_cgnc.md`](docs/accounting_data_model_cgnc.md) — modélisation comptable CGNC
* [`data_dictionary.md`](docs/data_dictionary.md) — dictionnaire des données
* [`kpi_specification.md`](docs/kpi_specification.md) — spécifications et formules des KPI
* [`PROJECT_GUIDE.md`](docs/PROJECT_GUIDE.md) — synthèse technique, réconciliation comptable 2025 et guide de lecture du rapport Power BI

---

## Notes méthodologiques & limites de lecture

1. **Interprétation du `DIO` (`101,3 j` vs `CCC = 73,3 j`) :** les 3 PME de **Services** (`Conseil Plus Maroc`, `Digital Solutions Maroc`, `Maroc Services Pro`) n'ayant pas de stocks, leur `DIO` est vide. La moyenne `DIO` affichée (`101,3 j`) porte donc sur les **7 PME** détenant des stocks (`708,8 / 7`), alors que la moyenne sur les 10 PME (`70,9 j`) vérifie exactement `65,4 + 70,9 - 63,0 = 73,3 j`.
2. **Non-additivité de certains totaux matriciels :** sur les captures actuelles des pages `02` et `04`, la ligne `Total` des matrices `ESG`, `CPC` (qui additionne produits et charges stockés en valeurs positives) et `Journal d'Audit SQL` (somme des tolérances) ne représente pas un agrégat comptable ; le détail ligne par ligne fait foi.
3. **Filtre d'exercice (`Sélection simple`) :** afin d'éviter la sommation de stocks comptables sur plusieurs années, le segment `exercice` fonctionne en sélection unique (captures prises sur `2025`).

---

## Structure du dépôt

```text
Moroccan-SME-Financial-Performance-Analytics/
├── assets/                                   # Captures Power BI (1.png à 5.png)
├── data/
│   ├── raw/                                  # 6 CSV bruts (bilan, cpc, dim_company, esg, flux_capitaux_annexe)
│   ├── processed/                            # CSV traités, audit_report_phase02.xlsx & phase03_frozen_manifest.json
│   └── final/                                # 6 CSV finaux validés et gelés
├── docs/
│   ├── accounting_data_model_cgnc.md
│   ├── business_requirements.md
│   ├── data_dictionary.md
│   ├── kpi_specification.md
│   ├── project_charter.md
│   └── PROJECT_GUIDE.md
├── notebooks/                                # Notebooks d'exploration
├── powerbi/
│   └── Moroccan_SME_Performance.pbix         # Rapport Power BI & modèle sémantique
├── python/
│   ├── data_generation/
│   │   └── generate_sme_datasets.py
│   ├── data_cleaning/
│   │   └── clean_and_prepare.py
│   ├── validation/
│   │   └── validate_and_freeze.py
│   └── etl/
│       └── load_to_sqlserver.py
├── reports/
│   └── phase03_quality_audit_report.xlsx     # Rapport qualité Phase 03
├── sql/
│   ├── database/
│   │   └── 01_create_database.sql
│   ├── tables/
│   │   └── 02_create_tables.sql
│   ├── views/
│   │   └── 03_create_kpi_views.sql
│   └── analysis/
│       └── 04_audit_and_analysis.sql
├── .gitignore
├── README.md
└── requirements.txt