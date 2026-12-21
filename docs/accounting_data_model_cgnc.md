# Modèle de données comptables marocain (CGNC)

**Projet :** `Moroccan-SME-Financial-Performance-Analytics`  
**Phase :** Phase 01 — Étape 4.1 (Architecture comptable, fiscale et règles d'audit)  
**Référentiel :** Code Général de la Normalisation Comptable (CGNC — Loi n° 9-88)  
**Périmètre :** 10 PME marocaines fictives (`SME001` à `SME010`) — Exercices `2023`, `2024`, `2025` (30 observations société-année) — Devise : `MAD`

---

## 1. Principes d'architecture

1. **Format long (`Tidy Data`) et comptes de base uniquement (`Leaf Accounts`) :** aucun sous-total agrégé (`Total Actif`, `Financement permanent`, `EBE`, `Total Produits`) n'est stocké dans les tables de faits afin d'éviter tout double comptage dans SQL Server et Power BI.
2. **Séparation stricte Stock / Flux :**
   - **Stock (situations au 31/12) :** `bilan_actif.csv` et `bilan_passif.csv`.
   - **Flux (cumul annuel HT) :** `cpc.csv` et `flux_capitaux_annexe.csv`.
   - **Table dérivée :** `esg.csv` est recalculée à 100 % à partir de `cpc.csv` et des dividendes (`flux_capitaux_annexe.csv`).
3. **Séparation indicateurs comptables / ratios financiers :** les agrégats comptables sont exprimés en `MAD` ; les ratios de rentabilité (`ROA`, `ROE`) utilisent des moyennes annuelles `(N + N-1) / 2` pour `2024` et `2025`, et restent `NULL` en `2023` (absence de bilan de clôture `2022`).

### Inventaire des fichiers cibles (`data/raw/`)

| Fichier | Nature | Grain | Comptes / Lignes par PME-an | Total lignes |
|---|---|---|---:|---:|
| `dim_company.csv` | Dimension | 1 ligne / PME | — | **10** |
| `bilan_actif.csv` | Fait Stock (M2, M3, M5) | PME × Exercice × Compte | 18 | **540** |
| `bilan_passif.csv` | Fait Stock (M1, M4, M5) | PME × Exercice × Compte | 18 | **540** |
| `cpc.csv` | Fait Flux (Classes 6 & 7, HT) | PME × Exercice × Compte | 44 | **1 320** |
| `esg.csv` | Table dérivée (TFR + CAF) | PME × Exercice × Solde | 15 | **450** |
| `flux_capitaux_annexe.csv` | Fait Flux annexe | PME × Exercice | 1 | **30** |

---

## 2. Portefeuille des 10 PME (`dim_company.csv`)

Colonnes : `entreprise_id`, `raison_sociale`, `secteur`, `forme_juridique`, `ville`, `effectif`, `profil_scenario`.

| ID | Entreprise fictive | Secteur | Scénario financier simulé (2023–2025) |
|---|---|---|---|
| `SME001` | Atlas Distribution | Commerce | Benchmark sain : croissance régulière, marges maîtrisées, trésorerie confortable |
| `SME002` | Maghreb Trading | Commerce | Croissance agressive : gonflement des stocks (`3111`) et créances (`3421`), TN négative en 2025 |
| `SME003` | Souss Market | Commerce | Surstockage & érosion de marge : baisse du CA, `CM (6705)` en 2025, tension de liquidité |
| `SME004` | Rif Commerce | Commerce | Redressement (*Turnaround*) : perte 2023, augmentation de capital 2024, retour aux bénéfices 2025 |
| `SME005` | Atlas Industrie | Industrie | Capitalistique rentable : immobilisations lourdes, effet de levier positif, `Dettes/CAF` maîtrisé |
| `SME006` | Maghreb Agro | Industrie | Expansion par endettement (2024) : CapEx lourd financé par emprunt `1481`, TVA immo différée `+300 kMAD` |
| `SME007` | Souss Manufacturing | Industrie | Pression salariale et énergétique (`6125`/`6171`) : baisse d'EBE, `CM (6705)` en 2024–2025, TN négative |
| `SME008` | Digital Solutions Maroc | Services | *Cash Cow* digitale : stocks nuls, forte VA/ROE, placements TVP (`3506`) |
| `SME009` | Conseil Plus Maroc | Services | Rentable mais BFR lourd : retards de paiement clients (`DSO > 120 j`) tirant la TN vers le négatif |
| `SME010` | Maroc Services Pro | Services | Profil volatil : perte en 2024 (`CM 6705`), rebond en 2025 par maîtrise des charges |

---

## 3. Structure du Bilan Actif (`bilan_actif.csv`)

Colonnes : `entreprise_id`, `exercice`, `code_compte`, `libelle_compte`, `code_amort_prov`, `masse_cgnc`, `rubrique_bilan`, `montant_brut`, `amortissements`, `provisions`, `montant_net`.  
Règle de ligne : `montant_net = montant_brut - amortissements - provisions`.

| Masse | Compte | Intitulé officiel CGNC | Compte amort./prov. | Rubrique | Usage sectoriel |
|---|---|---|---|---|---|
| M2 | `2111` | Frais de constitution | `2811` | Immo. en non-valeurs | Faible / PME récentes |
| M2 | `2220` | Brevets, marques, droits et valeurs similaires | `2822` | Immo. incorporelles | Licences et logiciels (`Services`) |
| M2 | `2313` | Terrains bâtis (non amortissables) | `2930` | Immo. corporelles | `Industrie` / grands `Commerce` |
| M2 | `2321` | Bâtiments | `28321` | Immo. corporelles | Usines, entrepôts |
| M2 | `2332` | Matériel et outillage | `28332` | Immo. corporelles | Dominant en `Industrie` |
| M2 | `2340` | Matériel de transport | `2834` | Immo. corporelles | `Commerce` / `Industrie` |
| M2 | `2355` | Matériel informatique et de bureau | `28355` | Immo. corporelles | Dominant en `Services` |
| M2 | `2486` | Dépôts et cautionnements versés | — | Immo. financières | Cautions loyers / contrats |
| M3 | `3111` | Marchandises | `3911` | Stocks | `Commerce` uniquement (`0` ailleurs) |
| M3 | `3121` | Matières premières | `3912` | Stocks | `Industrie` uniquement |
| M3 | `3151` | Produits finis | `3915` | Stocks | `Industrie` uniquement |
| M3 | `3421` | Clients (TTC) | `3942` | Créances AC | Tous — base `DSO` |
| M3 | `3455` | État — TVA récupérable | — | Créances AC | Tous (régime des encaissements) |
| M3 | `3453` | Acomptes sur impôts sur les résultats (IS) | — | Créances AC | Excédent d'acomptes après compensation |
| M3 | `3491` | Charges constatées d'avance | — | Créances AC | `~0,4 %` du CA HT |
| M3 | `3506` | Bons de caisse et TVP | `3950` | TVP | PME excédentaires (`SME008`) |
| M5 | `5141` | Banques (soldes débiteurs) | — | Trésorerie-Actif | Tous |
| M5 | `5161` | Caisses | — | Trésorerie-Actif | Tous |

---

## 4. Structure du Bilan Passif (`bilan_passif.csv`)

Colonnes : `entreprise_id`, `exercice`, `code_compte`, `libelle_compte`, `masse_cgnc`, `rubrique_bilan`, `montant_net`.

| Masse | Compte | Intitulé officiel CGNC | Rubrique | Signe | Rôle analytique |
|---|---|---|---|---|---|
| M1 | `1111` | Capital social | Capitaux propres | >= 0 | Capital souscrit |
| M1 | `1140` | Réserve légale | Capitaux propres | >= 0 | `5 %` du bénéfice jusqu'à `10 %` de `1111` |
| M1 | `1152` | Réserves facultatives | Capitaux propres | >= 0 | Bénéfices mis en réserve |
| M1 | `1161` | Report à nouveau | Capitaux propres | Signé (`±`) | Bénéfices/pertes reportés |
| M1 | `1191` | Résultat net de l'exercice | Capitaux propres | Signé (`±`) | Lié à `CPC` et `ESG11` |
| M1 | `1311` | Subventions d'investissement reçues | CP assimilés | >= 0 | Hors CP stricts, inclus dans FP |
| M1 | `1481` | Emprunts auprès des établ. de crédit | Dettes de financement | >= 0 | Base `Gearing` et `Dettes/CAF` |
| M1 | `1511` | Provisions pour litiges (durables > 1 an) | Prov. durables | >= 0 | Lié à `61955`/`65955`/`71955` |
| M4 | `4411` | Fournisseurs (TTC) | Passif circulant HT | >= 0 | Tous — base `DPO` |
| M4 | `4432` | Rémunérations dues au personnel | Passif circulant HT | >= 0 | `0` à `0,25` mois de `6171` |
| M4 | `4441` | CNSS | Passif circulant HT | >= 0 | `6174 / 12` (mois de décembre) |
| M4 | `4453` | État — Impôts sur les résultats (IS) | Passif circulant HT | >= 0 | Reliquat `IS - Acomptes` |
| M4 | `4455` | État — TVA facturée | Passif circulant HT | >= 0 | `3421 / 6` (encaissements) |
| M4 | `4452` | État — Impôts, taxes et assimilés | Passif circulant HT | >= 0 | `~0,5 % × 6171 + 0,25 × 6161` |
| M4 | `4491` | Produits constatés d'avance | Passif circulant HT | >= 0 | `~3 %` du CA HT (`Services`) |
| M4 | `4501` | Autres provisions risques & charges (CT) | Passif circulant HT | >= 0 | Provisions circulantes |
| M5 | `5520` | Crédits d'escompte / trésorerie | Trésorerie-Passif | >= 0 | Financements bancaires CT |
| M5 | `5541` | Banques (soldes créditeurs / découverts) | Trésorerie-Passif | >= 0 | Indicateur de tension de trésorerie |

---

## 5. Structure du CPC (`cpc.csv` — 44 comptes HT)

Colonnes : `entreprise_id`, `exercice`, `code_compte`, `libelle_compte`, `section_cpc`, `nature_flux_esg`, `nature_caf`, `sens_tfr`, `montant_ht`.

### A. Exploitation (31 comptes : 8 produits + 23 charges)

- **Produits (`71`) :** `7111` (Ventes de marchandises), `7121` (Ventes de biens produits), `7124` (Ventes de services produits), `7132` (Variation stocks biens produits : `SF - SI`), `7161` (Subventions d'exploitation), `7188` (Autres produits d'exploitation), `71955` (Reprises prov. durables — `CAF (-)`), `7196` (Reprises prov. actif circulant — `Circulant`).
- **Charges (`61`) :** `6111` (Achats de marchandises), `6114` (Var. stocks marchandises : `SI - SF`), `6121` (Achats matières premières), `61241` (Var. stocks matières premières : `SI - SF`), `6125` (Achats non stockés : eau, élec., carburant), `6126` (Travaux, études et prestations), `6131` (Locations), `6133` (Entretien et réparations), `6134` (Assurances), `6136` (Honoraires), `6142` (Transports), `6144` (Publicité), `6145` (Poste et télécoms), `6147` (Services bancaires), `6161` (Impôts et taxes directs), `6171` (Rémunérations personnel), `6174` (Charges sociales), `6182` (Pertes créances irrécouvrables), `6191` (Dot. amort. non-valeurs — `CAF (+)`), `6192` (Dot. amort. incorporelles — `CAF (+)`), `6193` (Dot. amort. corporelles — `CAF (+)`), `61955` (Dot. prov. durables — `CAF (+)`), `6196` (Dot. prov. actif circulant — `Circulant`).

### B. Financier, Non courant & Impôts (13 comptes)

- **Financier :** `7381` (Intérêts et produits assimilés), `7331` (Gains de change), `6311` (Intérêts emprunts et dettes), `6331` (Pertes de change), `6394` (Dot. prov. TVP — `Circulant`).
- **Non courant :** `7513` (Produits de cession immo. corp. — `CAF (-)`), `7577` (Reprises subv. d'investissement — `CAF (-)`), `7588` (Autres produits non courants), `6513` (VNA immo. corp. cédées — `CAF (+)`), `6583` (Pénalités et amendes), `65955` (Dot. non courantes prov. durables — `CAF (+)`).
- **Impôts sur les résultats :** `6701` (IS), `6705` (Cotisation minimale annuelle).

---

## 6. Structure de l'ESG (`esg.csv` — table dérivée)

Colonnes : `entreprise_id`, `exercice`, `ordre_esg`, `tableau_esg` (`TFR` / `CAF`), `code_solde`, `libelle_solde`, `montant_mad`.

| Ordre | Tableau | Code | Solde | Formule exacte |
|---:|---|---|---|---|
| 1 | TFR | `ESG01` | Marge brute sur ventes en l'état | `7111 - (6111 + 6114)` |
| 2 | TFR | `ESG02` | Production de l'exercice | `(7121 + 7124) + 7132` |
| 3 | TFR | `ESG03` | Consommation de l'exercice | `(6121 + 61241 + 6125 + 6126) + (6131 + 6133 + 6134 + 6136 + 6142 + 6144 + 6145 + 6147)` |
| 4 | TFR | `ESG04` | Valeur Ajoutée (VA) | `ESG01 + ESG02 - ESG03` |
| 5 | TFR | `ESG05` | EBE / IBE | `ESG04 + 7161 - 6161 - (6171 + 6174)` |
| 6 | TFR | `ESG06` | Résultat d'exploitation (RE) | `ESG05 + (7188 + 71955 + 7196) - (6182 + 6191 + 6192 + 6193 + 61955 + 6196)` |
| 7 | TFR | `ESG07` | Résultat financier (RF) | `(7381 + 7331) - (6311 + 6331 + 6394)` |
| 8 | TFR | `ESG08` | Résultat courant (RC) | `ESG06 + ESG07` |
| 9 | TFR | `ESG09` | Résultat non courant (RNC) | `(7513 + 7577 + 7588) - (6513 + 6583 + 65955)` |
| 10 | TFR | `ESG10` | Résultat avant impôts (RAI) | `ESG08 + ESG09` |
| 11 | TFR | `ESG11` | Résultat net de l'exercice (RN) | `ESG10 - (6701 + 6705)` |
| 12 | CAF | `CAF01` | CAF — Méthode additive | `ESG11 + (6191 + 6192 + 6193 + 61955 + 65955) - 71955 - 7577 - 7513 + 6513` |
| 13 | CAF | `CAF02` | CAF — Méthode soustractive | `ESG05 + 7188 - 6182 + 7196 - 6196 + 7381 + 7331 - 6311 - 6331 - 6394 + 7588 - 6583 - (6701 + 6705)` |
| 14 | CAF | `CAF03` | Dividendes distribués (en `t`) | issu de `flux_capitaux_annexe.csv` |
| 15 | CAF | `CAF04` | Autofinancement | `CAF01 - CAF03` |

---

## 7. Hypothèses fiscales marocaines (LF 2023 & TVA)

1. **Trajectoire IS (LF 2023 — bénéfice fiscal < 100 MDH, hypothèse `Résultat Fiscal = RAI`) :**

| Tranche de bénéfice fiscal (`MAD`) | 2023 | 2024 | 2025 |
|---|---:|---:|---:|
| `0` à `300 000` | 12,50 % | 15,00 % | 17,50 % |
| `300 001` à `1 000 000` | 20,00 % | 20,00 % | 20,00 % |
| `> 1 000 000` — Industrie | 24,50 % | 23,00 % | 21,50 % |
| `> 1 000 000` — Commerce / Services | 28,25 % | 25,50 % | 22,75 % |

   *Note méthodologique :* application pédagogique en barème progressif par tranches avec report déficitaire tracé pour `SME004` (`-460 kMAD` en 2023, imputé à hauteur de `300` en 2024 et `160` en 2025) et `SME010` (`-260 kMAD` en 2024, imputé en 2025).

2. **Cotisation minimale (`6705`) :** taux normal `0,25 %` avec plancher `3 000 MAD` sur la base `CA HT + 7161 + 7188 + 7381 + 7331 + 7577 + 7588`. Si `CM > IS_théorique`, comptabilisation exclusive en `6705` (`6701 = 0`) ; sinon en `6701` (`6705 = 0`).
3. **Compensation acomptes IS (`3453` / `4453`) :**
   - `4453 = max(0, (6701 + 6705) - Acomptes_IS)`
   - `3453 = max(0, Acomptes_IS - (6701 + 6705))`
4. **TVA (régime des encaissements, taux uniforme `20 %`) :**
   - `4455 = 3421 / 6`
   - `3455 = 4411 / 6` *(majoré de `+300 000 MAD` de TVA récupérable sur immobilisations pour `SME006` en `2024` uniquement, apurée en `2025`)*.

---

## 8. Flux annexes (`flux_capitaux_annexe.csv`) & Règles d'audit (`VAL01`–`VAL11`)

Colonnes de `flux_capitaux_annexe.csv` : `entreprise_id`, `exercice`, `capex_ht`, `nouvelles_subventions_1311`, `aug_capital`, `nouveaux_emprunts_1481`, `remboursements_1481`, `dividendes_verses`, `acomptes_is`, `tva_immo_differee`.

| Code | Contrôle d'audit obligatoire | Tolérance | Périmètre |
|---|---|---:|---|
| `VAL01` | `SUM(Actif Net) - SUM(Passif) = 0` | `0,01 MAD` | 2023–2025 |
| `VAL02` | `RN_CPC = ESG11 = Compte 1191 (Passif)` | `0,01 MAD` | 2023–2025 |
| `VAL03` | `Net = Brut - Amort - Prov` & `ΔImmo_Net = capex_ht - 6513 - (6191 + 6192 + 6193)` | `0,01 MAD` | Lignes (tous) / Δ (2024–2025) |
| `VAL04` | `Δ3111_Brut = -6114` ; `Δ3121_Brut = -61241` ; `Δ3151_Brut = +7132` | `0,01 MAD` | 2024–2025 |
| `VAL05` | `Δ1511 = (61955 + 65955) - 71955` | `0,01 MAD` | 2024–2025 |
| `VAL06` | `CP_t = CP_{t-1} + RN_t - dividendes_verses_t + aug_capital_t` | `0,01 MAD` | 2024–2025 |
| `VAL07` | `1481_t = 1481_{t-1} + nouveaux_emprunts_1481_t - remboursements_1481_t` | `0,01 MAD` | 2024–2025 |
| `VAL08` | `FRNG - BFR = (5141 + 5161) - (5520 + 5541) = TN` | `0,01 MAD` | 2023–2025 |
| `VAL09` | `CAF01 (additive) = CAF02 (soustractive)` | `0,01 MAD` | 2023–2025 |
| `VAL10` | `ΔTN = (CAF01 - ΔBFR) + (7513 - capex_ht) + (aug_capital + nouvelles_subventions_1311 + Δ1481 - dividendes_verses)` | `0,01 MAD` | 2024–2025 |
| `VAL11` | `6701 × 6705 = 0` ; `6701 + 6705 >= 3 000 MAD` ; `|4455 - 3421/6| <= 0,05` ; `|3455 - (4411/6 + tva_immo_differee)| <= 0,05` ; `4453 - 3453 = (6701 + 6705) - acomptes_is` | exact / `0,05 MAD` | 2023–2025 |