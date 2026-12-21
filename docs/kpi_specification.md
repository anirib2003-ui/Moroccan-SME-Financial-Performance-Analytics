# Spécification des Indicateurs et Ratios (KPI Specification)

**Projet :** `Moroccan-SME-Financial-Performance-Analytics`  
**Version :** 1.0  
**Principe directeur :** séparation stricte entre **agrégats comptables absolus (`MAD`)** et **ratios financiers analytiques (`%`, `x`, `jours`, `ans`)**. Aucun ratio n'est stocké dans les tables brutes ; tous sont calculés dynamiquement en **SQL (vues)** et **Power BI (DAX)**.

---

## 1. Agrégats comptables de base (`MAD`)

### A. Compte de Produits et Charges & ESG

| Code KPI | Indicateur | Formule exacte (comptes CGNC / codes ESG) | Remarque |
|---|---|---|---|
| `AGG_CA` | Chiffre d'affaires HT | `7111 + 7121 + 7124` | Base des marges et du `DSO` |
| `AGG_MB` | Marge brute (ventes en l'état) | `ESG01` = `7111 - (6111 + 6114)` | Non nul pour `Commerce` |
| `AGG_PROD` | Production de l'exercice | `ESG02` = `7121 + 7124 + 7132` | `Industrie` et `Services` |
| `AGG_CONS` | Consommation de l'exercice | `ESG03` = `(6121 + 61241 + 6125 + 6126) + Σ(6131..6147)` | Charges externes + matières |
| `AGG_VA` | Valeur Ajoutée (VA) | `ESG04` = `ESG01 + ESG02 - ESG03` | Richesse créée brute |
| `AGG_EBE` | EBE (ou IBE si négatif) | `ESG05` = `ESG04 + 7161 - 6161 - (6171 + 6174)` | Proxy cash opérationnel avant dotations |
| `AGG_RE` | Résultat d'exploitation | `ESG06` | Performance opérationnelle après dot./repr. |
| `AGG_RF` | Résultat financier | `ESG07` = `(7381 + 7331) - (6311 + 6331 + 6394)` | Coût net du financement |
| `AGG_RC` | Résultat courant | `ESG08` = `ESG06 + ESG07` | Performance récurrente |
| `AGG_RNC` | Résultat non courant | `ESG09` | Éléments exceptionnels |
| `AGG_RAI` | Résultat avant impôts | `ESG10` = `ESG08 + ESG09` | Base fiscale pédagogique |
| `AGG_IMP` | Charge d'impôts (IS / CM) | `6701 + 6705` | Un seul compte actif (`6701 × 6705 = 0`) |
| `AGG_RN` | Résultat net (RN) | `ESG11` = `ESG10 - (6701 + 6705)` = `1191` | Lien exact `CPC ↔ ESG ↔ Passif` |
| `AGG_CAF` | Capacité d'autofinancement | `CAF01` (additive) = `CAF02` (soustractive) | Audit `VAL09` |
| `AGG_AF` | Autofinancement | `CAF04` = `CAF01 - dividendes_verses` | Ressource interne conservée |

### B. Équilibre fonctionnel du Bilan (`MAD`)

| Code KPI | Indicateur | Formule exacte (comptes CGNC `montant_net`) |
|---|---|---|
| `BAL_AI` | Actif immobilisé net | `Σ(Masse M2)` |
| `BAL_CP` | Capitaux propres stricts | `1111 + 1140 + 1152 + 1161 + 1191` |
| `BAL_FP` | Financement permanent | `BAL_CP + 1311 + 1481 + 1511` |
| `BAL_AC` | Actif circulant HT (avec TVP) | `Σ(Masse M3)` *(incluant `3506`)* |
| `BAL_PC` | Passif circulant HT | `Σ(Masse M4)` |
| `BAL_FRNG` | Fonds de roulement net global | `BAL_FP - BAL_AI` |
| `BAL_BFR` | Besoin en fonds de roulement | `BAL_AC - BAL_PC` *(variante hors `3506` possible en analyse cash)* |
| `BAL_TA` | Trésorerie-Actif | `5141 + 5161` |
| `BAL_TP` | Trésorerie-Passif | `5520 + 5541` |
| `BAL_TN` | Trésorerie nette | `BAL_TA - BAL_TP` = `BAL_FRNG - BAL_BFR` *(audit `VAL08`)* |
| `BAL_TOT` | Total Actif / Total Passif | `BAL_AI + BAL_AC + BAL_TA` = `BAL_FP + BAL_PC + BAL_TP` |
| `BAL_DTOT` | Dettes totales | `1481 + 1511 + BAL_PC + BAL_TP` |

---

## 2. Ratios financiers et formules de calcul

> **Règle d'agrégation DAX / SQL :** ne jamais moyenner des ratios annuels pré-calculés. Toujours calculer **`SUM(numérateur) / SUM(dénominateur)`** (ratio pondéré), avec gestion sécurisée du dénominateur nul (`NULLIF` en SQL, `DIVIDE(..., BLANK())` en DAX).

### A. Croissance et Rentabilité

| Code | Indicateur | Formule | Unité | Règle `2023` / Cas limites |
|---|---|---|---|---|
| `KPI_CA_YOY` | Croissance du CA | `(CA_t - CA_{t-1}) / CA_{t-1}` | `%` | `NULL` en `2023` |
| `KPI_RN_YOY` | Croissance du RN | `(RN_t - RN_{t-1}) / ABS(RN_{t-1})` | `%` | `NULL` en `2023` ; annoter les retournements de signe (`SME004`, `SME010`) |
| `KPI_MB_PCT` | Taux de marge commerciale | `ESG01 / 7111` | `%` | `NULL` si `7111 = 0` (`Industrie`, `Services`) |
| `KPI_VA_PCT` | Taux de valeur ajoutée | `ESG04 / CA_HT` | `%` | Comparer intra-secteur |
| `KPI_EBE_PCT` | Marge d'EBE | `ESG05 / CA_HT` | `%` | Mesure la rentabilité opérationnelle cash |
| `KPI_RE_PCT` | Marge d'exploitation | `ESG06 / CA_HT` | `%` | Après amortissements et provisions |
| `KPI_RN_PCT` | Marge nette | `ESG11 / CA_HT` | `%` | Rentabilité finale |
| `KPI_ROA` | ROA (*Return on Assets*) | `ESG11_t / ((Total_Actif_t + Total_Actif_{t-1}) / 2)` | `%` | **`NULL` en `2023`** (moyenne bilancielle requise) |
| `KPI_ROE` | ROE (*Return on Equity*) | `ESG11_t / ((CP_t + CP_{t-1}) / 2)` | `%` | **`NULL` en `2023`** ; alerte si `CP` moyen `<= 0` |
| `KPI_FF_EBE` | Poids des intérêts / EBE | `6311 / ESG05` | `%` | `NULL` (ou alerte critique) si `ESG05 <= 0` |

### B. Structure financière et Solvabilité

| Code | Indicateur | Formule | Unité | Seuil de lecture indicatif |
|---|---|---|---|---|
| `KPI_AUTO_FIN` | Autonomie financière (globale) | `BAL_CP / BAL_TOT` | `%` | Sains si `>= 30 %` ; vigilance si `< 20 %` |
| `KPI_AUTO_FP` | Autonomie financière (capitaux permanents) | `BAL_CP / BAL_FP` | `%` | Référence bancaire classique `>= 50 %` |
| `KPI_GEAR_B` | Gearing brut (Endettement MLT / CP) | `1481 / BAL_CP` | `%` | Confort `< 100 %` ; élevé `> 150 %` |
| `KPI_GEAR_N` | Gearing net | `(1481 + BAL_TP - BAL_TA) / BAL_CP` | `%` | Négatif = trésorerie excédentaire nette (`SME008`) |
| `KPI_SOLV` | Solvabilité générale | `BAL_TOT / BAL_DTOT` | `x` | Minimum sain `> 1,20x` |
| `KPI_DET_CAF` | Capacité de remboursement | `1481 / CAF01` | `ans` | Confort `< 3 ans` ; tendu `3–4 ans` ; alerte `> 4 ans` (`NULL` si `CAF01 <= 0`) |

### C. Liquidité et Cycle d'exploitation (`BFR`)

| Code | Indicateur | Formule | Unité | Cas limites / Hypothèse |
|---|---|---|---|---|
| `KPI_CR` | Current Ratio (Liquidité générale) | `(BAL_AC + BAL_TA) / (BAL_PC + BAL_TP)` | `x` | À croiser **obligatoirement** avec `TN` (cas `SME002`) |
| `KPI_QR` | Quick Ratio (Liquidité réduite) | `(BAL_AC - Stocks_Net + BAL_TA) / (BAL_PC + BAL_TP)` | `x` | Mesure la liquidité hors stocks |
| `KPI_CASH_R` | Cash Ratio (Liquidité immédiate) | `BAL_TA / (BAL_PC + BAL_TP)` | `x` | Trésorerie réellement disponible CT |
| `KPI_BFR_J` | BFR en jours de CA | `(BAL_BFR / CA_HT) × 360` | `jours` | Comparaison inter-exercices du poids BFR |
| `KPI_DSO` | DSO (délai moyen clients) | `(3421_Brut / (CA_HT × 1,20)) × 360` | `jours` | Cohérent avec TVA `20 %` (`4455 = 3421/6`) |
| `KPI_DPO` | DPO (délai moyen fournisseurs) | `(4411 / Achats_Charges_Ext_TTC) × 360` | `jours` | `Achats_Charges_Ext_TTC = (6111 + 6121 + 6125 + 6126 + Σ6131..6147) × 1,20` |
| `KPI_DIO` | DIO (rotation des stocks) | `Commerce : (3111_Brut / (6111 + 6114)) × 360` <br> `Industrie : ((3121_Brut + 3151_Brut) / (6121 + 61241)) × 360` | `jours` | **`NULL` pour `Services`** (stocks nuls) |
| `KPI_CCC` | Cycle de conversion de trésorerie | `KPI_DSO + COALESCE(KPI_DIO, 0) - KPI_DPO` | `jours` | Négatif ou bas = favorable au cash |

### D. Indicateurs fiscaux et répartition de la VA

| Code | Indicateur | Formule | Unité | Rôle analytique |
|---|---|---|---|---|
| `KPI_TEI` | Taux effectif d'imposition apparent | `(6701 + 6705) / ESG10` | `%` | `NULL` ou tag `Déficit / CM` si `ESG10 <= 0` |
| `KPI_FLAG_CM` | Indicateur Cotisation minimale | `1` si `6705 > 0`, sinon `0` | Booléen | Repère les exercices en plancher fiscal |
| `KPI_PART_PERS` | Part personnel dans la VA | `(6171 + 6174) / ESG04` | `%` | Mesure l'intensité salariale (`SME007`) |
| `KPI_PART_ETAT` | Part État dans la VA | `(6161 + 6701 + 6705) / ESG04` | `%` | Pression fiscale globale |
| `KPI_PART_ENT` | PartAutofinancement dans la VA | `CAF04 / ESG04` | `%` | Capacité de réinvestissement interne |

---

## 3. Matrice de scoring de santé financière (Power BI)

Règle simple, transparente et explicable en entretien (*0 à 4 points d'alerte* sur l'exercice sélectionné) :

| Critère d'alerte | Condition | Points |
|---|---|---:|
| Trésorerie nette tendue | `BAL_TN < 0` | `+1` |
| Rentabilité nette négative ou CM | `ESG11 <= 0` ou `6705 > 0` | `+1` |
| Endettement élevé | `KPI_GEAR_B > 150 %` ou `KPI_DET_CAF > 4 ans` | `+1` |
| Dérapage clients | `KPI_DSO > 90 jours` | `+1` |

- **`0 point`** → **Sain** (`Vert`)  
- **`1 point`** → **Sous surveillance** (`Orange`)  
- **`>= 2 points`** → **Risque / Tension** (`Rouge`)

---

## 4. Rappel des contrôles d'audit associés (`VAL01`–`VAL11`)

Aucun KPI ne doit être exposé dans Power BI si l'un des 11 contrôles (`VAL01` équilibre Bilan, `VAL02` unicité RN, `VAL03` amortissements/CapEx, `VAL04` stocks/CPC, `VAL05` provisions durables, `VAL06` variation CP, `VAL07` variation emprunts, `VAL08` `FRNG - BFR = TN`, `VAL09` `CAF01 = CAF02`, `VAL10` réconciliation `ΔTN = CFO + CFI + CFF`, `VAL11` règles `IS/CM/TVA`) affiche le statut `FAIL`.