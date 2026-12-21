-- Moroccan SME Financial Performance Analytics
-- Phase 04 — Création de la base de données dédiée sur .\SQLEXPRESS

IF DB_ID(N'Moroccan_SME_Performance_DB') IS NULL
BEGIN
    CREATE DATABASE Moroccan_SME_Performance_DB;
    PRINT N'Base Moroccan_SME_Performance_DB créée avec succès.';
END
ELSE
BEGIN
    PRINT N'Base Moroccan_SME_Performance_DB déjà existante.';
END
GO