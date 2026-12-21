# Dictionnaire de Données (Data Dictionary)

**Projet :** `Moroccan-SME-Financial-Performance-Analytics`  
**Version :** 1.0  
**Format source (`data/raw/` → `data/final/`) :** CSV UTF-8, séparateur virgule (`,`), point décimal (`.`), montants en `MAD` (2 décimales)  
**Cible SQL Server :** base `Moroccan_SME_Performance_DB` (`VARCHAR`, `INT`, `DECIMAL(18,2)`)

---

## 1. Vue d'ensemble des 6 tables

| Table / Fichier | Rôle | Clé primaire (PK) | Clé étrangère (FK) | Lignes |
|---|---|---|---|---:|
| `dim_company.csv` | Dimension PME | `(entreprise_id)` | — | **10** |
| `bilan_actif.csv` | Fait Stock Actif (`M2, M3, M5`) | `(entreprise_id, exercice, code_compte)` | `entreprise_id → dim_company` | **540** |
| `bilan_passif.csv` | Fait Stock Passif (`M1, M4, M5`) | `(entreprise_id, exercice, code_compte)` | `entreprise_id → dim_company` | **540** |
| `cpc.csv` | Fait Flux CPC (`6 & 7`, HT) | `(entreprise_id, exercice, code_compte)` | `entreprise_id → dim_company` | **1 320** |
| `esg.csv` | Table dérivée (`TFR + CAF`) | `(entreprise_id, exercice, code_solde)` | `entreprise_id → dim_company` | **450** |
| `flux_capitaux_annexe.csv` | Fait Flux annexe | `(entreprise_id, exercice)` | `entreprise_id → dim_company` | **30** |

*Note de modélisation Power BI :* une table de dimension calendrier simplifiée `Dim_Year` (`2023`, `2024`, `2025`) sera générée côté SQL/Power BI pour filtrer simultanément les 5 tables de faits sans relations circulaires.

---

## 2. `dim_company.csv` (10 lignes)

| Colonne | Type SQL | Null | Description | Valeurs autorisées / Exemple |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant unique de la PME (**PK**) | `SME001` à `SME010` |
| `raison_sociale` | `NVARCHAR(100)` | Non | Nom commercial fictif | `Atlas Distribution` |
| `secteur` | `NVARCHAR(30)` | Non | Secteur d'activité principal | `Commerce`, `Industrie`, `Services` |
| `forme_juridique` | `VARCHAR(10)` | Non | Forme sociale marocaine | `SARL`, `SA` |
| `ville` | `NVARCHAR(50)` | Non | Ville d'implantation au Maroc | `Casablanca`, `Tanger`, `Agadir`, `Fès`, `Rabat`, `Marrakech` |
| `effectif` | `INT` | Non | Nombre moyen de salariés | Entier `> 0` (`16` à `110`) |
| `profil_scenario` | `NVARCHAR(120)` | Non | Étiquette narrative du scénario simulé | Ex. `Benchmark sain`, `Croissance tendue BFR` |

---

## 3. `bilan_actif.csv` (540 lignes : 10 PME × 3 ans × 18 comptes)

| Colonne | Type SQL | Null | Description | Contrainte / Règle |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant PME (**PK, FK**) | `SME001`–`SME010` |
| `exercice` | `INT` | Non | Année fiscale de clôture au `31/12` (**PK**) | `2023`, `2024`, `2025` |
| `code_compte` | `VARCHAR(10)` | Non | Numéro de compte CGNC (**PK**) | `2111` à `5161` (18 comptes fixes) |
| `libelle_compte` | `NVARCHAR(120)` | Non | Intitulé officiel du compte CGNC | Ex. `Matériel et outillage` |
| `code_amort_prov` | `VARCHAR(10)` | Oui | Compte d'amortissement (`28xx`) ou provision (`29xx`/`39xx`) | Ex. `28332`, `3942`, ou `NULL` si non applicable |
| `masse_cgnc` | `VARCHAR(5)` | Non | Masse du Bilan actif CGNC | `M2`, `M3`, `M5` |
| `rubrique_bilan` | `NVARCHAR(60)` | Non | Sous-rubrique fonctionnelle de regroupement | `Immo. en non-valeurs`, `Immo. incorporelles`, `Immo. corporelles`, `Immo. financières`, `Stocks`, `Créances AC`, `TVP`, `Trésorerie-Actif` |
| `montant_brut` | `DECIMAL(18,2)` | Non | Valeur brute d'entrée en `MAD` | `>= 0` |
| `amortissements` | `DECIMAL(18,2)` | Non | Cumul des amortissements en `MAD` | `>= 0` (`0` pour `M3`, `M5`, `2313`, `2486`) |
| `provisions` | `DECIMAL(18,2)` | Non | Provisions pour dépréciation en `MAD` | `>= 0` |
| `montant_net` | `DECIMAL(18,2)` | Non | Valeur nette comptable en `MAD` | `= montant_brut - amortissements - provisions` |

---

## 4. `bilan_passif.csv` (540 lignes : 10 PME × 3 ans × 18 comptes)

| Colonne | Type SQL | Null | Description | Contrainte / Règle |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant PME (**PK, FK**) | `SME001`–`SME010` |
| `exercice` | `INT` | Non | Année fiscale de clôture au `31/12` (**PK**) | `2023`, `2024`, `2025` |
| `code_compte` | `VARCHAR(10)` | Non | Numéro de compte CGNC (**PK**) | `1111` à `5541` (18 comptes fixes) |
| `libelle_compte` | `NVARCHAR(120)` | Non | Intitulé officiel du compte CGNC | Ex. `Emprunts auprès des établ. de crédit` |
| `masse_cgnc` | `VARCHAR(5)` | Non | Masse du Bilan passif CGNC | `M1`, `M4`, `M5` |
| `rubrique_bilan` | `NVARCHAR(60)` | Non | Sous-rubrique fonctionnelle | `Capitaux propres`, `CP assimilés`, `Dettes de financement`, `Prov. durables`, `Passif circulant HT`, `Trésorerie-Passif` |
| `montant_net` | `DECIMAL(18,2)` | Non | Solde net au `31/12` en `MAD` | `>= 0`, sauf `1161` et `1191` signés (`±`) |

---

## 5. `cpc.csv` (1 320 lignes : 10 PME × 3 ans × 44 comptes)

| Colonne | Type SQL | Null | Description | Valeurs / Convention |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant PME (**PK, FK**) | `SME001`–`SME010` |
| `exercice` | `INT` | Non | Année fiscale (**PK**) | `2023`, `2024`, `2025` |
| `code_compte` | `VARCHAR(10)` | Non | Numéro de compte CGNC (**PK**) | Classes `6` et `7` (44 comptes fixes) |
| `libelle_compte` | `NVARCHAR(120)` | Non | Intitulé officiel CGNC | Ex. `Ventes de marchandises au Maroc` |
| `section_cpc` | `NVARCHAR(40)` | Non | Section réglementaire du CPC | `Exploitation - Produits`, `Exploitation - Charges`, `Financier - Produits`, `Financier - Charges`, `Non courant - Produits`, `Non courant - Charges`, `Impôts sur les résultats` |
| `nature_flux_esg` | `VARCHAR(25)` | Non | Étape TFR associée | `Ventes_March`, `Achats_March`, `Production`, `Consommation`, `Subv_Expl`, `Impots_Taxes`, `Personnel`, `Autres_Expl`, `Dot_Repr_Expl`, `Financier`, `Non_Courant`, `Impot_IS` |
| `nature_caf` | `VARCHAR(20)` | Non | Traitement dans la CAF additive | `Cash`, `Stock`, `Durable (+)`, `Durable (-)`, `Circulant`, `Cession (-)`, `Subv. (-)`, `VNA (+)` |
| `sens_tfr` | `INT` | Non | Multiplicateur algébrique de contribution au RN | `+1` pour produits (`7xxx`), `-1` pour charges (`6xxx`) |
| `montant_ht` | `DECIMAL(18,2)` | Non | Montant annuel hors TVA en `MAD` | `>= 0` sauf `7132` (`SF - SI`), `6114` (`SI - SF`) et `61241` (`SI - SF`) signés (`±`) |

---

## 6. `esg.csv` (450 lignes : 10 PME × 3 ans × 15 soldes — dérivée)

| Colonne | Type SQL | Null | Description | Valeurs / Règle |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant PME (**PK, FK**) | `SME001`–`SME010` |
| `exercice` | `INT` | Non | Année fiscale (**PK**) | `2023`, `2024`, `2025` |
| `ordre_esg` | `INT` | Non | Ordre d'affichage réglementaire | `1` à `15` |
| `tableau_esg` | `VARCHAR(10)` | Non | Sous-tableau ESG | `TFR` (`1–11`), `CAF` (`12–15`) |
| `code_solde` | `VARCHAR(10)` | Non | Identifiant technique du solde (**PK**) | `ESG01`–`ESG11`, `CAF01`–`CAF04` |
| `libelle_solde` | `NVARCHAR(100)` | Non | Intitulé officiel du solde | Ex. `Valeur Ajoutée (VA)`, `CAF — Méthode additive` |
| `montant_mad` | `DECIMAL(18,2)` | Non | Valeur calculée depuis `cpc.csv` et `flux_capitaux_annexe.csv` | Signé (`±`) |

---

## 7. `flux_capitaux_annexe.csv` (30 lignes : 10 PME × 3 ans)

| Colonne | Type SQL | Null | Description | Contrainte |
|---|---|:---:|---|---|
| `entreprise_id` | `VARCHAR(10)` | Non | Identifiant PME (**PK, FK**) | `SME001`–`SME010` |
| `exercice` | `INT` | Non | Année fiscale (**PK**) | `2023`, `2024`, `2025` |
| `capex_ht` | `DECIMAL(18,2)` | Non | Acquisitions brutes d'immobilisations HT de l'exercice | `>= 0` (`NULL` ou `0` non requis ; référence pour `2024–2025`) |
| `nouvelles_subventions_1311` | `DECIMAL(18,2)` | Non | Subventions d'investissement encaissées durant l'exercice | `>= 0` |
| `aug_capital` | `DECIMAL(18,2)` | Non | Augmentations de capital en numéraire (`SME004` en `2024`) | `>= 0` |
| `nouveaux_emprunts_1481` | `DECIMAL(18,2)` | Non | Tirages d'emprunts bancaires MLT (`1481`) | `>= 0` |
| `remboursements_1481` | `DECIMAL(18,2)` | Non | Remboursements en capital d'emprunts MLT (`1481`) | `>= 0` |
| `dividendes_verses` | `DECIMAL(18,2)` | Non | Dividendes effectivement versés en `t` (affectation de `RN_{t-1}`) | `>= 0` |
| `acomptes_is` | `DECIMAL(18,2)` | Non | Total des acomptes provisionnels IS versés en `t` | `>= 0` |
| `tva_immo_differee` | `DECIMAL(18,2)` | Non | TVA récupérable sur immobilisations non encore imputée au `31/12` | `>= 0` (`300 000,00` uniquement pour `SME006` en `2024`) |

---

## 8. Conventions de qualité

- **Encodage :** `UTF-8` sans caractères corrompus (accents français préservés).
- **Valeurs manquantes :** uniquement dans `code_amort_prov` (comptes non amortissables/provisionnés) et lors du calcul de ratios temporels (`2023` pour `ROA`/`ROE`/`YoY`, `Services` pour `DIO`).
- **Traçabilité :** les tables `data/raw/` ne sont jamais modifiées manuellement ; toute transformation ou contrôle passe par `python/data_cleaning/` et `python/validation/` vers `data/processed/` puis `data/final/`.