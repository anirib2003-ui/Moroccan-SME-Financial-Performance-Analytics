-- Moroccan SME Financial Performance Analytics
-- Phase 04 — Schéma relationnel (Dimension + 5 tables de faits CGNC)
-- Attention : ce script recrée les tables vides avant le chargement Python.

USE Moroccan_SME_Performance_DB;
GO

-- Suppression sécurisée dans l'ordre inverse des clés étrangères
IF OBJECT_ID(N'dbo.flux_capitaux_annexe', N'U') IS NOT NULL DROP TABLE dbo.flux_capitaux_annexe;
IF OBJECT_ID(N'dbo.esg', N'U') IS NOT NULL DROP TABLE dbo.esg;
IF OBJECT_ID(N'dbo.cpc', N'U') IS NOT NULL DROP TABLE dbo.cpc;
IF OBJECT_ID(N'dbo.bilan_passif', N'U') IS NOT NULL DROP TABLE dbo.bilan_passif;
IF OBJECT_ID(N'dbo.bilan_actif', N'U') IS NOT NULL DROP TABLE dbo.bilan_actif;
IF OBJECT_ID(N'dbo.dim_year', N'U') IS NOT NULL DROP TABLE dbo.dim_year;
IF OBJECT_ID(N'dbo.dim_company', N'U') IS NOT NULL DROP TABLE dbo.dim_company;
GO

-- 1. Dimension PME
CREATE TABLE dbo.dim_company (
    entreprise_id   VARCHAR(10)   NOT NULL,
    raison_sociale  NVARCHAR(100) NOT NULL,
    secteur         NVARCHAR(30)  NOT NULL,
    forme_juridique VARCHAR(10)   NOT NULL,
    ville           NVARCHAR(50)  NOT NULL,
    effectif        INT           NOT NULL,
    profil_scenario NVARCHAR(120) NOT NULL,
    CONSTRAINT PK_dim_company PRIMARY KEY (entreprise_id),
    CONSTRAINT CK_dim_company_secteur CHECK (secteur IN (N'Commerce', N'Industrie', N'Services')),
    CONSTRAINT CK_dim_company_forme CHECK (forme_juridique IN ('SARL', 'SA')),
    CONSTRAINT CK_dim_company_effectif CHECK (effectif > 0)
);
GO

-- 2. Dimension Exercices (incluant la trajectoire des taux IS LF 2023)
CREATE TABLE dbo.dim_year (
    exercice         INT           NOT NULL,
    date_cloture     DATE          NOT NULL,
    libelle_exercice NVARCHAR(20)  NOT NULL,
    taux_is_t1       DECIMAL(6, 4) NOT NULL,
    taux_is_t2       DECIMAL(6, 4) NOT NULL,
    taux_is_t3_ind   DECIMAL(6, 4) NOT NULL,
    taux_is_t3_cs    DECIMAL(6, 4) NOT NULL,
    CONSTRAINT PK_dim_year PRIMARY KEY (exercice),
    CONSTRAINT CK_dim_year_range CHECK (exercice IN (2023, 2024, 2025))
);
GO

INSERT INTO dbo.dim_year (
    exercice, date_cloture, libelle_exercice,
    taux_is_t1, taux_is_t2, taux_is_t3_ind, taux_is_t3_cs
)
VALUES
    (2023, '2023-12-31', N'Exercice 2023', 0.1250, 0.2000, 0.2450, 0.2825),
    (2024, '2024-12-31', N'Exercice 2024', 0.1500, 0.2000, 0.2300, 0.2550),
    (2025, '2025-12-31', N'Exercice 2025', 0.1750, 0.2000, 0.2150, 0.2275);
GO

-- 3. Fait Stock — Bilan Actif (540 lignes)
CREATE TABLE dbo.bilan_actif (
    entreprise_id   VARCHAR(10)    NOT NULL,
    exercice        INT            NOT NULL,
    code_compte     VARCHAR(10)    NOT NULL,
    libelle_compte  NVARCHAR(120)  NOT NULL,
    code_amort_prov VARCHAR(10)    NULL,
    masse_cgnc      VARCHAR(5)     NOT NULL,
    rubrique_bilan  NVARCHAR(60)   NOT NULL,
    montant_brut    DECIMAL(18, 2) NOT NULL,
    amortissements  DECIMAL(18, 2) NOT NULL,
    provisions      DECIMAL(18, 2) NOT NULL,
    montant_net     DECIMAL(18, 2) NOT NULL,
    CONSTRAINT PK_bilan_actif PRIMARY KEY (entreprise_id, exercice, code_compte),
    CONSTRAINT FK_ba_company FOREIGN KEY (entreprise_id) REFERENCES dbo.dim_company (entreprise_id),
    CONSTRAINT FK_ba_year FOREIGN KEY (exercice) REFERENCES dbo.dim_year (exercice),
    CONSTRAINT CK_ba_masse CHECK (masse_cgnc IN ('M2', 'M3', 'M5')),
    CONSTRAINT CK_ba_non_neg CHECK (
        montant_brut >= 0 AND amortissements >= 0 AND provisions >= 0 AND montant_net >= 0
    ),
    CONSTRAINT CK_ba_net_eq CHECK (montant_net = montant_brut - amortissements - provisions)
);
GO

-- 4. Fait Stock — Bilan Passif (540 lignes)
CREATE TABLE dbo.bilan_passif (
    entreprise_id  VARCHAR(10)    NOT NULL,
    exercice       INT            NOT NULL,
    code_compte    VARCHAR(10)    NOT NULL,
    libelle_compte NVARCHAR(120)  NOT NULL,
    masse_cgnc     VARCHAR(5)     NOT NULL,
    rubrique_bilan NVARCHAR(60)   NOT NULL,
    montant_net    DECIMAL(18, 2) NOT NULL,
    CONSTRAINT PK_bilan_passif PRIMARY KEY (entreprise_id, exercice, code_compte),
    CONSTRAINT FK_bp_company FOREIGN KEY (entreprise_id) REFERENCES dbo.dim_company (entreprise_id),
    CONSTRAINT FK_bp_year FOREIGN KEY (exercice) REFERENCES dbo.dim_year (exercice),
    CONSTRAINT CK_bp_masse CHECK (masse_cgnc IN ('M1', 'M4', 'M5')),
    CONSTRAINT CK_bp_sign CHECK (code_compte IN ('1161', '1191') OR montant_net >= 0)
);
GO

-- 5. Fait Flux — CPC (1 320 lignes)
CREATE TABLE dbo.cpc (
    entreprise_id   VARCHAR(10)    NOT NULL,
    exercice        INT            NOT NULL,
    code_compte     VARCHAR(10)    NOT NULL,
    libelle_compte  NVARCHAR(120)  NOT NULL,
    section_cpc     NVARCHAR(40)   NOT NULL,
    nature_flux_esg VARCHAR(25)    NOT NULL,
    nature_caf      VARCHAR(20)    NOT NULL,
    sens_tfr        INT            NOT NULL,
    montant_ht      DECIMAL(18, 2) NOT NULL,
    CONSTRAINT PK_cpc PRIMARY KEY (entreprise_id, exercice, code_compte),
    CONSTRAINT FK_cpc_company FOREIGN KEY (entreprise_id) REFERENCES dbo.dim_company (entreprise_id),
    CONSTRAINT FK_cpc_year FOREIGN KEY (exercice) REFERENCES dbo.dim_year (exercice),
    CONSTRAINT CK_cpc_sens CHECK (sens_tfr IN (-1, 1)),
    CONSTRAINT CK_cpc_sign CHECK (code_compte IN ('7132', '6114', '61241') OR montant_ht >= 0)
);
GO

-- 6. Table dérivée — ESG (450 lignes)
CREATE TABLE dbo.esg (
    entreprise_id VARCHAR(10)    NOT NULL,
    exercice      INT            NOT NULL,
    ordre_esg     INT            NOT NULL,
    tableau_esg   VARCHAR(10)    NOT NULL,
    code_solde    VARCHAR(10)    NOT NULL,
    libelle_solde NVARCHAR(100)  NOT NULL,
    montant_mad   DECIMAL(18, 2) NOT NULL,
    CONSTRAINT PK_esg PRIMARY KEY (entreprise_id, exercice, code_solde),
    CONSTRAINT FK_esg_company FOREIGN KEY (entreprise_id) REFERENCES dbo.dim_company (entreprise_id),
    CONSTRAINT FK_esg_year FOREIGN KEY (exercice) REFERENCES dbo.dim_year (exercice),
    CONSTRAINT CK_esg_ordre CHECK (ordre_esg BETWEEN 1 AND 15),
    CONSTRAINT CK_esg_tableau CHECK (tableau_esg IN ('TFR', 'CAF'))
);
GO

-- 7. Fait Flux annexe — Mouvements de capitaux et fiscalité (30 lignes)
CREATE TABLE dbo.flux_capitaux_annexe (
    entreprise_id              VARCHAR(10)    NOT NULL,
    exercice                   INT            NOT NULL,
    capex_ht                   DECIMAL(18, 2) NOT NULL,
    nouvelles_subventions_1311 DECIMAL(18, 2) NOT NULL,
    aug_capital                DECIMAL(18, 2) NOT NULL,
    nouveaux_emprunts_1481     DECIMAL(18, 2) NOT NULL,
    remboursements_1481        DECIMAL(18, 2) NOT NULL,
    dividendes_verses          DECIMAL(18, 2) NOT NULL,
    acomptes_is                DECIMAL(18, 2) NOT NULL,
    tva_immo_differee          DECIMAL(18, 2) NOT NULL,
    CONSTRAINT PK_flux_annexe PRIMARY KEY (entreprise_id, exercice),
    CONSTRAINT FK_flux_company FOREIGN KEY (entreprise_id) REFERENCES dbo.dim_company (entreprise_id),
    CONSTRAINT FK_flux_year FOREIGN KEY (exercice) REFERENCES dbo.dim_year (exercice),
    CONSTRAINT CK_flux_non_neg CHECK (
        capex_ht >= 0 AND nouvelles_subventions_1311 >= 0 AND aug_capital >= 0
        AND nouveaux_emprunts_1481 >= 0 AND remboursements_1481 >= 0
        AND dividendes_verses >= 0 AND acomptes_is >= 0 AND tva_immo_differee >= 0
    )
);
GO

-- Index analytiques utiles pour les vues KPI et Power BI
CREATE INDEX IX_ba_exercice_masse ON dbo.bilan_actif (exercice, masse_cgnc) INCLUDE (montant_brut, montant_net);
CREATE INDEX IX_bp_exercice_masse ON dbo.bilan_passif (exercice, masse_cgnc) INCLUDE (montant_net);
CREATE INDEX IX_cpc_exercice_section ON dbo.cpc (exercice, section_cpc) INCLUDE (montant_ht, sens_tfr);
CREATE INDEX IX_esg_exercice_ordre ON dbo.esg (exercice, ordre_esg) INCLUDE (montant_mad);
GO

PRINT N'Schéma créé : 7 tables et 4 index analytiques prêts.';
GO