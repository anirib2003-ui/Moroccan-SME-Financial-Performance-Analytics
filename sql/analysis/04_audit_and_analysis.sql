-- =============================================================================
-- Moroccan SME Financial Performance Analytics
-- Phase 04 — Requêtes d'audit SQL et d'analyse financière (2023–2025)
-- =============================================================================

USE Moroccan_SME_Performance_DB;
GO

-- 1. Synthèse d'audit SQL VAL01 à VAL11 (attendu : 280 tests, 0 FAIL)
SELECT
    regle,
    COUNT(*) AS nb_tests,
    SUM(CASE WHEN statut = 'PASS' THEN 1 ELSE 0 END) AS nb_pass,
    SUM(CASE WHEN statut = 'FAIL' THEN 1 ELSE 0 END) AS nb_fail,
    MAX(ABS(ecart_mad)) AS max_ecart_abs_mad
FROM dbo.vw_sql_audit_val01_val11
GROUP BY regle
ORDER BY regle;
GO

-- 2. Snapshot financier 2025 des 10 PME (classé par EBE)
SELECT
    entreprise_id,
    raison_sociale,
    secteur,
    profil_scenario,
    ca_ht,
    esg05_ebe AS ebe,
    marge_ebe_pct,
    esg11_rn AS rn,
    roe_pct,
    frng,
    bfr,
    tn,
    dso_jours,
    dpo_jours,
    dio_jours,
    gearing_brut_pct,
    current_ratio,
    fcf
FROM dbo.vw_financial_kpis
WHERE exercice = 2025
ORDER BY esg05_ebe DESC;
GO

-- 3. Benchmark sectoriel (2023–2025)
SELECT *
FROM dbo.vw_sector_benchmark
ORDER BY secteur, exercice;
GO

-- 4. Détection des alertes financières & cas Cotisation minimale (6705)
SELECT
    exercice,
    entreprise_id,
    raison_sociale,
    secteur,
    tn,
    dso_jours,
    esg11_rn AS rn,
    is_6701,
    cm_6705,
    alerte_tn_negative,
    alerte_dso_eleve,
    alerte_perte_nette,
    flag_cm_6705
FROM dbo.vw_financial_kpis
WHERE alerte_tn_negative = 1
   OR alerte_dso_eleve = 1
   OR alerte_perte_nette = 1
   OR flag_cm_6705 = 1
ORDER BY exercice, entreprise_id;
GO