-- =============================================================================
-- Moroccan SME Financial Performance Analytics
-- Phase 04 (2/2) — Vues analytiques CGNC, KPIs Power BI et Audit SQL VAL01–VAL11
-- Base cible : Moroccan_SME_Performance_DB (.\SQLEXPRESS)
-- =============================================================================

USE Moroccan_SME_Performance_DB;
GO

-- -----------------------------------------------------------------------------
-- 1. Vue : dbo.vw_bilan_synthese
--    Agrégation des masses du Bilan Actif/Passif et équilibre fonctionnel
-- -----------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.vw_bilan_synthese AS
WITH a AS (
    SELECT
        entreprise_id,
        exercice,
        SUM(CASE WHEN masse_cgnc = 'M2' THEN montant_net ELSE 0 END) AS m2_immo_net,
        SUM(CASE WHEN masse_cgnc = 'M3' THEN montant_net ELSE 0 END) AS m3_actif_circulant,
        SUM(CASE WHEN masse_cgnc = 'M5' THEN montant_net ELSE 0 END) AS m5_tresorerie_actif,
        SUM(montant_net) AS total_actif,
        SUM(CASE WHEN code_compte IN ('3111', '3121', '3151') THEN montant_brut ELSE 0 END) AS stocks_brut,
        SUM(CASE WHEN code_compte IN ('3111', '3121', '3151') THEN montant_net ELSE 0 END) AS stocks_net,
        SUM(CASE WHEN code_compte = '3111' THEN montant_brut ELSE 0 END) AS s3111_brut,
        SUM(CASE WHEN code_compte = '3121' THEN montant_brut ELSE 0 END) AS s3121_brut,
        SUM(CASE WHEN code_compte = '3151' THEN montant_brut ELSE 0 END) AS s3151_brut,
        SUM(CASE WHEN code_compte = '3421' THEN montant_brut ELSE 0 END) AS clients_3421,
        SUM(CASE WHEN code_compte = '3455' THEN montant_net ELSE 0 END) AS tva_recup_3455,
        SUM(CASE WHEN code_compte = '3453' THEN montant_net ELSE 0 END) AS acompte_is_3453,
        SUM(CASE WHEN code_compte = '3506' THEN montant_net ELSE 0 END) AS tvp_3506,
        MAX(ABS(montant_net - (montant_brut - amortissements - provisions))) AS max_ecart_ligne_actif
    FROM dbo.bilan_actif
    GROUP BY entreprise_id, exercice
),
p AS (
    SELECT
        entreprise_id,
        exercice,
        SUM(CASE WHEN masse_cgnc = 'M1' THEN montant_net ELSE 0 END) AS m1_financement_perm,
        SUM(CASE WHEN masse_cgnc = 'M4' THEN montant_net ELSE 0 END) AS m4_passif_circulant,
        SUM(CASE WHEN masse_cgnc = 'M5' THEN montant_net ELSE 0 END) AS m5_tresorerie_passif,
        SUM(montant_net) AS total_passif,
        SUM(CASE WHEN code_compte IN ('1111', '1140', '1152', '1161', '1191') THEN montant_net ELSE 0 END) AS capitaux_propres,
        SUM(CASE WHEN code_compte = '1191' THEN montant_net ELSE 0 END) AS p1191_rn,
        SUM(CASE WHEN code_compte = '1481' THEN montant_net ELSE 0 END) AS dettes_fin_1481,
        SUM(CASE WHEN code_compte = '1511' THEN montant_net ELSE 0 END) AS prov_durables_1511,
        SUM(CASE WHEN code_compte = '4411' THEN montant_net ELSE 0 END) AS fournisseurs_4411,
        SUM(CASE WHEN code_compte = '4453' THEN montant_net ELSE 0 END) AS dette_is_4453,
        SUM(CASE WHEN code_compte = '4455' THEN montant_net ELSE 0 END) AS tva_facturee_4455
    FROM dbo.bilan_passif
    GROUP BY entreprise_id, exercice
)
SELECT
    a.entreprise_id,
    a.exercice,
    a.m2_immo_net,
    a.m3_actif_circulant,
    a.m5_tresorerie_actif,
    a.total_actif,
    p.m1_financement_perm,
    p.m4_passif_circulant,
    p.m5_tresorerie_passif,
    p.total_passif,
    p.capitaux_propres,
    p.p1191_rn,
    p.dettes_fin_1481,
    p.prov_durables_1511,
    CAST(p.m1_financement_perm - a.m2_immo_net AS DECIMAL(18, 2)) AS frng,
    CAST(a.m3_actif_circulant - p.m4_passif_circulant AS DECIMAL(18, 2)) AS bfr,
    CAST(a.m5_tresorerie_actif - p.m5_tresorerie_passif AS DECIMAL(18, 2)) AS tn,
    a.stocks_brut,
    a.stocks_net,
    a.s3111_brut,
    a.s3121_brut,
    a.s3151_brut,
    a.clients_3421,
    a.tva_recup_3455,
    a.acompte_is_3453,
    a.tvp_3506,
    p.fournisseurs_4411,
    p.dette_is_4453,
    p.tva_facturee_4455,
    a.max_ecart_ligne_actif
FROM a
INNER JOIN p
    ON a.entreprise_id = p.entreprise_id
   AND a.exercice = p.exercice;
GO

-- -----------------------------------------------------------------------------
-- 2. Vue : dbo.vw_esg_pivot
--    Pivot des 15 soldes ESG + agrégats clés issus du CPC
-- -----------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.vw_esg_pivot AS
WITH e AS (
    SELECT
        entreprise_id,
        exercice,
        SUM(CASE WHEN code_solde = 'ESG01' THEN montant_mad ELSE 0 END) AS esg01_marge_brute,
        SUM(CASE WHEN code_solde = 'ESG02' THEN montant_mad ELSE 0 END) AS esg02_production,
        SUM(CASE WHEN code_solde = 'ESG03' THEN montant_mad ELSE 0 END) AS esg03_consommation,
        SUM(CASE WHEN code_solde = 'ESG04' THEN montant_mad ELSE 0 END) AS esg04_va,
        SUM(CASE WHEN code_solde = 'ESG05' THEN montant_mad ELSE 0 END) AS esg05_ebe,
        SUM(CASE WHEN code_solde = 'ESG06' THEN montant_mad ELSE 0 END) AS esg06_re,
        SUM(CASE WHEN code_solde = 'ESG07' THEN montant_mad ELSE 0 END) AS esg07_rf,
        SUM(CASE WHEN code_solde = 'ESG08' THEN montant_mad ELSE 0 END) AS esg08_rc,
        SUM(CASE WHEN code_solde = 'ESG09' THEN montant_mad ELSE 0 END) AS esg09_rnc,
        SUM(CASE WHEN code_solde = 'ESG10' THEN montant_mad ELSE 0 END) AS esg10_rai,
        SUM(CASE WHEN code_solde = 'ESG11' THEN montant_mad ELSE 0 END) AS esg11_rn,
        SUM(CASE WHEN code_solde = 'CAF01' THEN montant_mad ELSE 0 END) AS caf01_additive,
        SUM(CASE WHEN code_solde = 'CAF02' THEN montant_mad ELSE 0 END) AS caf02_soustractive,
        SUM(CASE WHEN code_solde = 'CAF03' THEN montant_mad ELSE 0 END) AS caf03_dividendes,
        SUM(CASE WHEN code_solde = 'CAF04' THEN montant_mad ELSE 0 END) AS caf04_autofinancement
    FROM dbo.esg
    GROUP BY entreprise_id, exercice
),
c AS (
    SELECT
        entreprise_id,
        exercice,
        SUM(CASE WHEN code_compte IN ('7111', '7121', '7124') THEN montant_ht ELSE 0 END) AS ca_ht,
        SUM(CASE WHEN code_compte IN ('6111', '6114') THEN montant_ht ELSE 0 END) AS achats_revendus_march,
        SUM(CASE WHEN code_compte IN ('6121', '61241') THEN montant_ht ELSE 0 END) AS achats_consommes_mp,
        SUM(CASE WHEN code_compte IN (
            '6111', '6121', '6125', '6126', '6131', '6133', '6134',
            '6136', '6142', '6144', '6145', '6147'
        ) THEN montant_ht ELSE 0 END) AS achats_ext_ht_dpo,
        SUM(CASE WHEN code_compte IN ('6171', '6174') THEN montant_ht ELSE 0 END) AS charges_personnel,
        SUM(CASE WHEN code_compte IN ('6191', '6192', '6193') THEN montant_ht ELSE 0 END) AS dot_amort_expl,
        SUM(CASE WHEN code_compte = '6114' THEN montant_ht ELSE 0 END) AS v6114,
        SUM(CASE WHEN code_compte = '61241' THEN montant_ht ELSE 0 END) AS v61241,
        SUM(CASE WHEN code_compte = '7132' THEN montant_ht ELSE 0 END) AS v7132,
        SUM(CASE WHEN code_compte = '61955' THEN montant_ht ELSE 0 END) AS c61955,
        SUM(CASE WHEN code_compte = '65955' THEN montant_ht ELSE 0 END) AS c65955,
        SUM(CASE WHEN code_compte = '71955' THEN montant_ht ELSE 0 END) AS p71955,
        SUM(CASE WHEN code_compte = '6311' THEN montant_ht ELSE 0 END) AS interets_6311,
        SUM(CASE WHEN code_compte = '7513' THEN montant_ht ELSE 0 END) AS produits_cession_7513,
        SUM(CASE WHEN code_compte = '6513' THEN montant_ht ELSE 0 END) AS vna_6513,
        SUM(CASE WHEN code_compte = '6701' THEN montant_ht ELSE 0 END) AS is_6701,
        SUM(CASE WHEN code_compte = '6705' THEN montant_ht ELSE 0 END) AS cm_6705,
        SUM(montant_ht * sens_tfr) AS rn_cpc
    FROM dbo.cpc
    GROUP BY entreprise_id, exercice
)
SELECT
    e.entreprise_id,
    e.exercice,
    c.ca_ht,
    c.achats_revendus_march,
    c.achats_consommes_mp,
    c.achats_ext_ht_dpo,
    c.charges_personnel,
    c.dot_amort_expl,
    c.v6114,
    c.v61241,
    c.v7132,
    c.c61955,
    c.c65955,
    c.p71955,
    c.interets_6311,
    c.produits_cession_7513,
    c.vna_6513,
    c.is_6701,
    c.cm_6705,
    CAST(c.is_6701 + c.cm_6705 AS DECIMAL(18, 2)) AS is_total,
    CASE WHEN c.cm_6705 > 0 THEN 1 ELSE 0 END AS flag_cm_6705,
    c.rn_cpc,
    e.esg01_marge_brute,
    e.esg02_production,
    e.esg03_consommation,
    e.esg04_va,
    e.esg05_ebe,
    e.esg06_re,
    e.esg07_rf,
    e.esg08_rc,
    e.esg09_rnc,
    e.esg10_rai,
    e.esg11_rn,
    e.caf01_additive,
    e.caf02_soustractive,
    e.caf03_dividendes,
    e.caf04_autofinancement
FROM e
INNER JOIN c
    ON e.entreprise_id = c.entreprise_id
   AND e.exercice = c.exercice;
GO

-- -----------------------------------------------------------------------------
-- 3. Vue : dbo.vw_financial_kpis
--    Table analytique principale pour Power BI (KPIs + BFR/DSO/DPO/DIO + TFT)
-- -----------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.vw_financial_kpis AS
WITH base AS (
    SELECT
        d.entreprise_id,
        d.raison_sociale,
        d.secteur,
        d.forme_juridique,
        d.ville,
        d.effectif,
        d.profil_scenario,
        y.exercice,
        y.date_cloture,
        e.ca_ht,
        e.achats_revendus_march,
        e.achats_consommes_mp,
        e.achats_ext_ht_dpo,
        e.charges_personnel,
        e.dot_amort_expl,
        e.interets_6311,
        e.produits_cession_7513,
        e.vna_6513,
        e.is_6701,
        e.cm_6705,
        e.is_total,
        e.flag_cm_6705,
        e.esg01_marge_brute,
        e.esg04_va,
        e.esg05_ebe,
        e.esg06_re,
        e.esg07_rf,
        e.esg10_rai,
        e.esg11_rn,
        e.caf01_additive AS caf,
        e.caf03_dividendes,
        e.caf04_autofinancement,
        b.total_actif,
        b.m2_immo_net,
        b.m3_actif_circulant,
        b.m4_passif_circulant,
        b.m5_tresorerie_actif,
        b.m5_tresorerie_passif,
        b.capitaux_propres,
        b.dettes_fin_1481,
        b.stocks_brut,
        b.stocks_net,
        b.clients_3421,
        b.fournisseurs_4411,
        b.tvp_3506,
        b.frng,
        b.bfr,
        b.tn,
        f.capex_ht,
        f.nouvelles_subventions_1311,
        f.aug_capital,
        f.nouveaux_emprunts_1481,
        f.remboursements_1481,
        f.dividendes_verses,
        LAG(e.ca_ht) OVER (PARTITION BY d.entreprise_id ORDER BY y.exercice) AS ca_n_1,
        LAG(b.bfr) OVER (PARTITION BY d.entreprise_id ORDER BY y.exercice) AS bfr_n_1,
        LAG(b.tn) OVER (PARTITION BY d.entreprise_id ORDER BY y.exercice) AS tn_n_1,
        LAG(b.dettes_fin_1481) OVER (PARTITION BY d.entreprise_id ORDER BY y.exercice) AS d1481_n_1
    FROM dbo.dim_company d
    INNER JOIN dbo.vw_bilan_synthese b ON d.entreprise_id = b.entreprise_id
    INNER JOIN dbo.vw_esg_pivot e ON d.entreprise_id = e.entreprise_id AND b.exercice = e.exercice
    INNER JOIN dbo.flux_capitaux_annexe f ON d.entreprise_id = f.entreprise_id AND b.exercice = f.exercice
    INNER JOIN dbo.dim_year y ON b.exercice = y.exercice
),
calc_days AS (
    SELECT
        *,
        -- Dette nette = Emprunts 1481 + TP - TA - TVP (3506)
        CAST(dettes_fin_1481 + m5_tresorerie_passif - m5_tresorerie_actif - tvp_3506 AS DECIMAL(18, 2)) AS dette_nette,
        CAST(ROUND(CAST(clients_3421 AS FLOAT) * 360.0 / NULLIF(CAST(ca_ht AS FLOAT) * 1.20, 0), 1) AS DECIMAL(10, 1)) AS dso_jours,
        CAST(ROUND(CAST(fournisseurs_4411 AS FLOAT) * 360.0 / NULLIF(CAST(achats_ext_ht_dpo AS FLOAT) * 1.20, 0), 1) AS DECIMAL(10, 1)) AS dpo_jours,
        CASE
            WHEN secteur = N'Commerce' THEN
                CAST(ROUND(CAST(stocks_brut AS FLOAT) * 360.0 / NULLIF(CAST(achats_revendus_march AS FLOAT), 0), 1) AS DECIMAL(10, 1))
            WHEN secteur = N'Industrie' THEN
                CAST(ROUND(CAST(stocks_brut AS FLOAT) * 360.0 / NULLIF(CAST(achats_consommes_mp AS FLOAT), 0), 1) AS DECIMAL(10, 1))
            ELSE NULL
        END AS dio_jours
    FROM base
)
SELECT
    entreprise_id,
    raison_sociale,
    secteur,
    forme_juridique,
    ville,
    effectif,
    profil_scenario,
    exercice,
    date_cloture,
    ca_ht,
    ca_n_1,
    CAST(ROUND((CAST(ca_ht AS FLOAT) - CAST(ca_n_1 AS FLOAT)) * 100.0 / NULLIF(CAST(ca_n_1 AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS croissance_ca_pct,
    esg01_marge_brute,
    esg04_va,
    esg05_ebe,
    esg06_re,
    esg07_rf,
    esg10_rai,
    is_6701,
    cm_6705,
    is_total,
    flag_cm_6705,
    esg11_rn,
    caf,
    caf03_dividendes,
    caf04_autofinancement,
    -- Marges & Rentabilité (%)
    CASE
        WHEN secteur = N'Commerce' THEN
            CAST(ROUND(CAST(esg01_marge_brute AS FLOAT) * 100.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 2) AS DECIMAL(10, 2))
        ELSE NULL
    END AS marge_commerciale_pct,
    CAST(ROUND(CAST(esg04_va AS FLOAT) * 100.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS taux_va_pct,
    CAST(ROUND(CAST(esg05_ebe AS FLOAT) * 100.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS marge_ebe_pct,
    CAST(ROUND(CAST(esg06_re AS FLOAT) * 100.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS marge_op_pct,
    CAST(ROUND(CAST(esg11_rn AS FLOAT) * 100.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS marge_nette_pct,
    CAST(ROUND(CAST(charges_personnel AS FLOAT) * 100.0 / NULLIF(CAST(esg04_va AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS part_personnel_va_pct,
    CAST(ROUND(CAST(esg11_rn AS FLOAT) * 100.0 / NULLIF(CAST(capitaux_propres AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS roe_pct,
    CAST(ROUND(CAST(esg06_re AS FLOAT) * 100.0 / NULLIF(CAST(capitaux_propres + dettes_fin_1481 AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS roce_avant_is_pct,
    CAST(ROUND(CAST(esg11_rn AS FLOAT) * 100.0 / NULLIF(CAST(total_actif AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS roa_pct,
    -- Structure financière & Solvabilité
    total_actif,
    m2_immo_net,
    capitaux_propres,
    dettes_fin_1481,
    dette_nette,
    frng,
    bfr,
    m5_tresorerie_actif,
    m5_tresorerie_passif,
    tn,
    CAST(ROUND(CAST(capitaux_propres AS FLOAT) * 100.0 / NULLIF(CAST(total_actif AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS autonomie_financiere_pct,
    CAST(ROUND(CAST(dettes_fin_1481 AS FLOAT) * 100.0 / NULLIF(CAST(capitaux_propres AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS gearing_brut_pct,
    CAST(ROUND(CAST(dette_nette AS FLOAT) / NULLIF(CAST(esg05_ebe AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS dette_nette_sur_ebe,
    CAST(ROUND(CAST(esg06_re AS FLOAT) / NULLIF(CAST(interets_6311 AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS couverture_interets,
    CAST(ROUND(CAST(dettes_fin_1481 AS FLOAT) / NULLIF(CAST(caf AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS capacite_remb_caf,
    -- Liquidité & Cycle d'exploitation
    CAST(ROUND(CAST(m3_actif_circulant + m5_tresorerie_actif AS FLOAT) / NULLIF(CAST(m4_passif_circulant + m5_tresorerie_passif AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS current_ratio,
    CAST(ROUND(CAST(m3_actif_circulant - stocks_net + m5_tresorerie_actif AS FLOAT) / NULLIF(CAST(m4_passif_circulant + m5_tresorerie_passif AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS quick_ratio,
    CAST(ROUND(CAST(m5_tresorerie_actif AS FLOAT) / NULLIF(CAST(m4_passif_circulant + m5_tresorerie_passif AS FLOAT), 0), 2) AS DECIMAL(10, 2)) AS cash_ratio,
    CAST(ROUND(CAST(bfr AS FLOAT) * 360.0 / NULLIF(CAST(ca_ht AS FLOAT), 0), 1) AS DECIMAL(10, 1)) AS bfr_jours_ca,
    dso_jours,
    dpo_jours,
    dio_jours,
    CAST(dso_jours + COALESCE(dio_jours, 0) - dpo_jours AS DECIMAL(10, 1)) AS ccc_jours,
    -- Flux de trésorerie simplifiés (TFT — exercices 2024 et 2025)
    capex_ht,
    CASE WHEN bfr_n_1 IS NOT NULL THEN CAST(bfr - bfr_n_1 AS DECIMAL(18, 2)) END AS delta_bfr,
    CASE WHEN bfr_n_1 IS NOT NULL THEN CAST(caf - (bfr - bfr_n_1) AS DECIMAL(18, 2)) END AS cfo,
    CASE WHEN bfr_n_1 IS NOT NULL THEN CAST(produits_cession_7513 - capex_ht AS DECIMAL(18, 2)) END AS cfi,
    CASE WHEN bfr_n_1 IS NOT NULL THEN CAST(aug_capital + nouvelles_subventions_1311 + (dettes_fin_1481 - d1481_n_1) - dividendes_verses AS DECIMAL(18, 2)) END AS cff,
    CASE WHEN tn_n_1 IS NOT NULL THEN CAST(tn - tn_n_1 AS DECIMAL(18, 2)) END AS delta_tn,
    CASE WHEN bfr_n_1 IS NOT NULL THEN CAST(caf - (bfr - bfr_n_1) - capex_ht AS DECIMAL(18, 2)) END AS fcf,
    -- Indicateurs d'alerte
    CASE WHEN tn < 0 THEN 1 ELSE 0 END AS alerte_tn_negative,
    CASE WHEN dso_jours > 100 THEN 1 ELSE 0 END AS alerte_dso_eleve,
    CASE WHEN esg11_rn < 0 THEN 1 ELSE 0 END AS alerte_perte_nette
FROM calc_days;
GO

-- -----------------------------------------------------------------------------
-- 4. Vue : dbo.vw_sector_benchmark
--    Agrégation et moyennes sectorielles par exercice
-- -----------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.vw_sector_benchmark AS
SELECT
    secteur,
    exercice,
    COUNT(*) AS nb_pme,
    SUM(ca_ht) AS ca_total_secteur,
    SUM(esg04_va) AS va_totale_secteur,
    SUM(esg05_ebe) AS ebe_total_secteur,
    SUM(esg11_rn) AS rn_total_secteur,
    SUM(tn) AS tn_totale_secteur,
    CAST(ROUND(AVG(marge_ebe_pct), 2) AS DECIMAL(10, 2)) AS avg_marge_ebe_pct,
    CAST(ROUND(AVG(marge_nette_pct), 2) AS DECIMAL(10, 2)) AS avg_marge_nette_pct,
    CAST(ROUND(AVG(roe_pct), 2) AS DECIMAL(10, 2)) AS avg_roe_pct,
    CAST(ROUND(AVG(gearing_brut_pct), 2) AS DECIMAL(10, 2)) AS avg_gearing_brut_pct,
    CAST(ROUND(AVG(current_ratio), 2) AS DECIMAL(10, 2)) AS avg_current_ratio,
    CAST(ROUND(AVG(dso_jours), 1) AS DECIMAL(10, 1)) AS avg_dso_jours,
    CAST(ROUND(AVG(dpo_jours), 1) AS DECIMAL(10, 1)) AS avg_dpo_jours,
    CAST(ROUND(AVG(dio_jours), 1) AS DECIMAL(10, 1)) AS avg_dio_jours,
    SUM(flag_cm_6705) AS nb_cas_cm_6705,
    SUM(alerte_tn_negative) AS nb_alerte_tn_neg
FROM dbo.vw_financial_kpis
GROUP BY secteur, exercice;
GO

-- -----------------------------------------------------------------------------
-- 5. Vue : dbo.vw_sql_audit_val01_val11
--    Contrôle indépendant SQL Server des 11 règles CGNC (280 tests)
-- -----------------------------------------------------------------------------
CREATE OR ALTER VIEW dbo.vw_sql_audit_val01_val11 AS
WITH j AS (
    SELECT
        b.entreprise_id,
        b.exercice,
        b.total_actif,
        b.total_passif,
        b.m2_immo_net,
        b.capitaux_propres,
        b.p1191_rn,
        b.dettes_fin_1481,
        b.prov_durables_1511,
        b.frng,
        b.bfr,
        b.tn,
        b.s3111_brut,
        b.s3121_brut,
        b.s3151_brut,
        b.clients_3421,
        b.tva_recup_3455,
        b.acompte_is_3453,
        b.fournisseurs_4411,
        b.dette_is_4453,
        b.tva_facturee_4455,
        b.max_ecart_ligne_actif,
        e.rn_cpc,
        e.esg11_rn,
        e.caf01_additive,
        e.caf02_soustractive,
        e.dot_amort_expl,
        e.v6114,
        e.v61241,
        e.v7132,
        e.c61955,
        e.c65955,
        e.p71955,
        e.produits_cession_7513,
        e.vna_6513,
        e.is_6701,
        e.cm_6705,
        e.is_total,
        f.capex_ht,
        f.nouvelles_subventions_1311,
        f.aug_capital,
        f.nouveaux_emprunts_1481,
        f.remboursements_1481,
        f.dividendes_verses,
        f.acomptes_is,
        f.tva_immo_differee,
        LAG(b.m2_immo_net) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_m2,
        LAG(b.s3111_brut) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_3111,
        LAG(b.s3121_brut) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_3121,
        LAG(b.s3151_brut) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_3151,
        LAG(b.prov_durables_1511) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_1511,
        LAG(b.capitaux_propres) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_cp,
        LAG(b.dettes_fin_1481) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_1481,
        LAG(b.bfr) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_bfr,
        LAG(b.tn) OVER (PARTITION BY b.entreprise_id ORDER BY b.exercice) AS prev_tn
    FROM dbo.vw_bilan_synthese b
    INNER JOIN dbo.vw_esg_pivot e ON b.entreprise_id = e.entreprise_id AND b.exercice = e.exercice
    INNER JOIN dbo.flux_capitaux_annexe f ON b.entreprise_id = f.entreprise_id AND b.exercice = f.exercice
)
-- VAL01 : Actif = Passif
SELECT 'VAL01' AS regle, entreprise_id, exercice,
       CAST(total_actif - total_passif AS DECIMAL(18, 4)) AS ecart_mad,
       CAST(0.01 AS DECIMAL(18, 4)) AS tolerance_mad,
       CASE WHEN ABS(total_actif - total_passif) <= 0.01 THEN 'PASS' ELSE 'FAIL' END AS statut
FROM j
UNION ALL
-- VAL02 : RN CPC = ESG11 = 1191
SELECT 'VAL02', entreprise_id, exercice,
       CAST(CASE WHEN ABS(rn_cpc - esg11_rn) >= ABS(esg11_rn - p1191_rn)
                 THEN ABS(rn_cpc - esg11_rn) ELSE ABS(esg11_rn - p1191_rn) END AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS(rn_cpc - esg11_rn) <= 0.01 AND ABS(esg11_rn - p1191_rn) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j
UNION ALL
-- VAL03 : Lignes Actif Net = Brut - Amort - Prov & variation Immo Net
SELECT 'VAL03', entreprise_id, exercice,
       CAST(CASE
                WHEN prev_m2 IS NULL THEN max_ecart_ligne_actif
                WHEN max_ecart_ligne_actif >= ABS((m2_immo_net - prev_m2) - (capex_ht - vna_6513 - dot_amort_expl))
                     THEN max_ecart_ligne_actif
                ELSE ABS((m2_immo_net - prev_m2) - (capex_ht - vna_6513 - dot_amort_expl))
            END AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN max_ecart_ligne_actif <= 0.01
             AND (prev_m2 IS NULL OR ABS((m2_immo_net - prev_m2) - (capex_ht - vna_6513 - dot_amort_expl)) <= 0.01)
            THEN 'PASS' ELSE 'FAIL' END
FROM j
UNION ALL
-- VAL04 : Variations de stocks Bilan vs CPC (2024–2025)
SELECT 'VAL04', entreprise_id, exercice,
       CAST(CASE
                WHEN ABS((s3111_brut - prev_3111) + v6114) >= ABS((s3121_brut - prev_3121) + v61241)
                 AND ABS((s3111_brut - prev_3111) + v6114) >= ABS((s3151_brut - prev_3151) - v7132)
                     THEN ABS((s3111_brut - prev_3111) + v6114)
                WHEN ABS((s3121_brut - prev_3121) + v61241) >= ABS((s3151_brut - prev_3151) - v7132)
                     THEN ABS((s3121_brut - prev_3121) + v61241)
                ELSE ABS((s3151_brut - prev_3151) - v7132)
            END AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((s3111_brut - prev_3111) + v6114) <= 0.01
             AND ABS((s3121_brut - prev_3121) + v61241) <= 0.01
             AND ABS((s3151_brut - prev_3151) - v7132) <= 0.01
            THEN 'PASS' ELSE 'FAIL' END
FROM j WHERE prev_3111 IS NOT NULL
UNION ALL
-- VAL05 : Provisions durables 1511 (2024–2025)
SELECT 'VAL05', entreprise_id, exercice,
       CAST((prov_durables_1511 - prev_1511) - (c61955 + c65955 - p71955) AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((prov_durables_1511 - prev_1511) - (c61955 + c65955 - p71955)) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j WHERE prev_1511 IS NOT NULL
UNION ALL
-- VAL06 : Variation Capitaux Propres (2024–2025)
SELECT 'VAL06', entreprise_id, exercice,
       CAST((capitaux_propres - prev_cp) - (esg11_rn - dividendes_verses + aug_capital) AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((capitaux_propres - prev_cp) - (esg11_rn - dividendes_verses + aug_capital)) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j WHERE prev_cp IS NOT NULL
UNION ALL
-- VAL07 : Variation Emprunts 1481 (2024–2025)
SELECT 'VAL07', entreprise_id, exercice,
       CAST((dettes_fin_1481 - prev_1481) - (nouveaux_emprunts_1481 - remboursements_1481) AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((dettes_fin_1481 - prev_1481) - (nouveaux_emprunts_1481 - remboursements_1481)) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j WHERE prev_1481 IS NOT NULL
UNION ALL
-- VAL08 : FRNG - BFR = TN
SELECT 'VAL08', entreprise_id, exercice,
       CAST((frng - bfr) - tn AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((frng - bfr) - tn) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j
UNION ALL
-- VAL09 : CAF additive = CAF soustractive
SELECT 'VAL09', entreprise_id, exercice,
       CAST(caf01_additive - caf02_soustractive AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS(caf01_additive - caf02_soustractive) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j
UNION ALL
-- VAL10 : Réconciliation TFT (ΔTN = CFO + CFI + CFF, 2024–2025)
SELECT 'VAL10', entreprise_id, exercice,
       CAST((tn - prev_tn) - ((caf01_additive - (bfr - prev_bfr)) + (produits_cession_7513 - capex_ht) + (aug_capital + nouvelles_subventions_1311 + (dettes_fin_1481 - prev_1481) - dividendes_verses)) AS DECIMAL(18, 4)),
       CAST(0.01 AS DECIMAL(18, 4)),
       CASE WHEN ABS((tn - prev_tn) - ((caf01_additive - (bfr - prev_bfr)) + (produits_cession_7513 - capex_ht) + (aug_capital + nouvelles_subventions_1311 + (dettes_fin_1481 - prev_1481) - dividendes_verses))) <= 0.01 THEN 'PASS' ELSE 'FAIL' END
FROM j WHERE prev_tn IS NOT NULL
UNION ALL
-- VAL11 : Cohérence IS / CM / TVA / Acomptes
SELECT 'VAL11', entreprise_id, exercice,
       CAST(CASE
                WHEN ABS(tva_facturee_4455 - (CAST(clients_3421 AS DECIMAL(18, 4)) / 6.0))
                     >= ABS(tva_recup_3455 - (CAST(fournisseurs_4411 AS DECIMAL(18, 4)) / 6.0 + tva_immo_differee))
                 AND ABS(tva_facturee_4455 - (CAST(clients_3421 AS DECIMAL(18, 4)) / 6.0))
                     >= ABS((dette_is_4453 - acompte_is_3453) - (is_total - acomptes_is))
                     THEN ABS(tva_facturee_4455 - (CAST(clients_3421 AS DECIMAL(18, 4)) / 6.0))
                WHEN ABS(tva_recup_3455 - (CAST(fournisseurs_4411 AS DECIMAL(18, 4)) / 6.0 + tva_immo_differee))
                     >= ABS((dette_is_4453 - acompte_is_3453) - (is_total - acomptes_is))
                     THEN ABS(tva_recup_3455 - (CAST(fournisseurs_4411 AS DECIMAL(18, 4)) / 6.0 + tva_immo_differee))
                ELSE ABS((dette_is_4453 - acompte_is_3453) - (is_total - acomptes_is))
            END AS DECIMAL(18, 4)),
       CAST(0.05 AS DECIMAL(18, 4)),
       CASE WHEN (is_6701 = 0 OR cm_6705 = 0)
             AND is_total >= 3000.00
             AND ABS(tva_facturee_4455 - (CAST(clients_3421 AS DECIMAL(18, 4)) / 6.0)) <= 0.05
             AND ABS(tva_recup_3455 - (CAST(fournisseurs_4411 AS DECIMAL(18, 4)) / 6.0 + tva_immo_differee)) <= 0.05
             AND ABS((dette_is_4453 - acompte_is_3453) - (is_total - acomptes_is)) <= 0.01
            THEN 'PASS' ELSE 'FAIL' END
FROM j;
GO

PRINT N'5 vues analytiques et d''audit créées avec succès dans Moroccan_SME_Performance_DB.';
GO