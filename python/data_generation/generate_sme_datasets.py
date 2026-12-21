"""
Moroccan SME Financial Performance Analytics
Phase 02 — Génération déterministe des datasets comptables (CGNC - Loi n° 9-88)
et audit automatique VAL01 à VAL11.

Sorties générées :
  - data/raw/dim_company.csv             (10 lignes)
  - data/raw/bilan_actif.csv             (540 lignes)
  - data/raw/bilan_passif.csv            (540 lignes)
  - data/raw/cpc.csv                     (1 320 lignes)
  - data/raw/esg.csv                     (450 lignes — dérivée du CPC)
  - data/raw/flux_capitaux_annexe.csv    (30 lignes)
  - data/processed/audit_report_phase02.xlsx
"""

from __future__ import annotations

import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


# =============================================================================
# 1. UTILITAIRES DÉCIMAUX & CONSTANTES DE CHEMINS
# =============================================================================

ZERO = Decimal("0.00")
CENT = Decimal("0.01")
K = Decimal("1000")
TOL_ACCT = Decimal("0.01")
TOL_TVA = Decimal("0.05")
YEARS = (2023, 2024, 2025)

ROOT_DIR = Path(__file__).resolve().parents[2]
RAW_DIR = ROOT_DIR / "data" / "raw"
PROCESSED_DIR = ROOT_DIR / "data" / "processed"
AUDIT_XLSX = PROCESSED_DIR / "audit_report_phase02.xlsx"


def q2(value: Decimal | int | float | str) -> Decimal:
    """Arrondi monétaire exact à 2 décimales (ROUND_HALF_UP)."""
    if not isinstance(value, Decimal):
        value = Decimal(str(value))
    return value.quantize(CENT, rounding=ROUND_HALF_UP)


def kmad(value: int | float | str) -> Decimal:
    """Convertit une valeur en kMAD vers MAD exact."""
    return q2(Decimal(str(value)) * K)


def dec_to_float(value: Decimal) -> float:
    return float(q2(value))


# =============================================================================
# 2. PLAN COMPTABLE DE RÉFÉRENCE (CGNC — COMPTES DE BASE UNIQUEMENT)
# =============================================================================

ACTIF_ACCOUNTS: list[tuple[str, str, str | None, str, str]] = [
    ("2111", "Frais de constitution", "2811", "M2", "Immo. en non-valeurs"),
    ("2220", "Brevets, marques, droits et valeurs similaires", "2822", "M2", "Immo. incorporelles"),
    ("2313", "Terrains bâtis", "2930", "M2", "Immo. corporelles"),
    ("2321", "Bâtiments", "28321", "M2", "Immo. corporelles"),
    ("2332", "Matériel et outillage", "28332", "M2", "Immo. corporelles"),
    ("2340", "Matériel de transport", "2834", "M2", "Immo. corporelles"),
    ("2355", "Matériel informatique et de bureau", "28355", "M2", "Immo. corporelles"),
    ("2486", "Dépôts et cautionnements versés", None, "M2", "Immo. financières"),
    ("3111", "Marchandises", "3911", "M3", "Stocks"),
    ("3121", "Matières premières", "3912", "M3", "Stocks"),
    ("3151", "Produits finis", "3915", "M3", "Stocks"),
    ("3421", "Clients (TTC)", "3942", "M3", "Créances AC"),
    ("3455", "État - TVA récupérable", None, "M3", "Créances AC"),
    ("3453", "Acomptes sur impôts sur les résultats (IS)", None, "M3", "Créances AC"),
    ("3491", "Charges constatées d'avance", None, "M3", "Créances AC"),
    ("3506", "Bons de caisse et TVP", "3950", "M3", "TVP"),
    ("5141", "Banques (soldes débiteurs)", None, "M5", "Trésorerie-Actif"),
    ("5161", "Caisses", None, "M5", "Trésorerie-Actif"),
]

PASSIF_ACCOUNTS: list[tuple[str, str, str, str]] = [
    ("1111", "Capital social", "M1", "Capitaux propres"),
    ("1140", "Réserve légale", "M1", "Capitaux propres"),
    ("1152", "Réserves facultatives", "M1", "Capitaux propres"),
    ("1161", "Report à nouveau", "M1", "Capitaux propres"),
    ("1191", "Résultat net de l'exercice", "M1", "Capitaux propres"),
    ("1311", "Subventions d'investissement reçues", "M1", "CP assimilés"),
    ("1481", "Emprunts auprès des établ. de crédit", "M1", "Dettes de financement"),
    ("1511", "Provisions pour litiges", "M1", "Prov. durables"),
    ("4411", "Fournisseurs (TTC)", "M4", "Passif circulant HT"),
    ("4432", "Rémunérations dues au personnel", "M4", "Passif circulant HT"),
    ("4441", "CNSS", "M4", "Passif circulant HT"),
    ("4453", "État - Impôts sur les résultats (IS)", "M4", "Passif circulant HT"),
    ("4455", "État - TVA facturée", "M4", "Passif circulant HT"),
    ("4452", "État - Impôts, taxes et assimilés", "M4", "Passif circulant HT"),
    ("4491", "Produits constatés d'avance", "M4", "Passif circulant HT"),
    ("4501", "Autres provisions risques & charges (CT)", "M4", "Passif circulant HT"),
    ("5520", "Crédits d'escompte / trésorerie", "M5", "Trésorerie-Passif"),
    ("5541", "Banques (soldes créditeurs / découverts)", "M5", "Trésorerie-Passif"),
]

CPC_ACCOUNTS: list[tuple[str, str, str, str, str, int]] = [
    # Exploitation - Produits (8)
    ("7111", "Ventes de marchandises au Maroc", "Exploitation - Produits", "Ventes_March", "Cash", 1),
    ("7121", "Ventes de biens produits au Maroc", "Exploitation - Produits", "Production", "Cash", 1),
    ("7124", "Ventes de services produits au Maroc", "Exploitation - Produits", "Production", "Cash", 1),
    ("7132", "Variation des stocks de biens produits", "Exploitation - Produits", "Production", "Stock", 1),
    ("7161", "Subventions d'exploitation", "Exploitation - Produits", "Subv_Expl", "Cash", 1),
    ("7188", "Autres produits d'exploitation", "Exploitation - Produits", "Autres_Expl", "Cash", 1),
    ("71955", "Reprises d'expl. sur prov. durables", "Exploitation - Produits", "Dot_Repr_Expl", "Durable (-)", 1),
    ("7196", "Reprises d'expl. sur prov. actif circulant", "Exploitation - Produits", "Dot_Repr_Expl", "Circulant", 1),
    # Exploitation - Charges (23)
    ("6111", "Achats de marchandises", "Exploitation - Charges", "Achats_March", "Cash", -1),
    ("6114", "Variation de stocks de marchandises", "Exploitation - Charges", "Achats_March", "Stock", -1),
    ("6121", "Achats de matières premières", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("61241", "Variation de stocks de matières premières", "Exploitation - Charges", "Consommation", "Stock", -1),
    ("6125", "Achats non stockés (eau, électricité, carburant)", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6126", "Achats de travaux, études et prestations", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6131", "Locations et charges locatives", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6133", "Entretien et réparations", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6134", "Primes d'assurances", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6136", "Rémunérations d'intermédiaires et honoraires", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6142", "Transports", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6144", "Publicité, publications et relations publiques", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6145", "Frais postaux et de télécommunications", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6147", "Services bancaires", "Exploitation - Charges", "Consommation", "Cash", -1),
    ("6161", "Impôts et taxes directs (TP, TSC)", "Exploitation - Charges", "Impots_Taxes", "Cash", -1),
    ("6171", "Rémunérations du personnel", "Exploitation - Charges", "Personnel", "Cash", -1),
    ("6174", "Charges sociales (CNSS, AMO)", "Exploitation - Charges", "Personnel", "Cash", -1),
    ("6182", "Pertes sur créances irrécouvrables", "Exploitation - Charges", "Autres_Expl", "Cash", -1),
    ("6191", "Dot. aux amort. des immo. en non-valeurs", "Exploitation - Charges", "Dot_Repr_Expl", "Durable (+)", -1),
    ("6192", "Dot. aux amort. des immo. incorporelles", "Exploitation - Charges", "Dot_Repr_Expl", "Durable (+)", -1),
    ("6193", "Dot. aux amort. des immo. corporelles", "Exploitation - Charges", "Dot_Repr_Expl", "Durable (+)", -1),
    ("61955", "Dot. aux prov. pour risques & charges durables", "Exploitation - Charges", "Dot_Repr_Expl", "Durable (+)", -1),
    ("6196", "Dot. aux prov. dépréciation actif circulant", "Exploitation - Charges", "Dot_Repr_Expl", "Circulant", -1),
    # Financier (5)
    ("7381", "Intérêts et produits assimilés", "Financier - Produits", "Financier", "Cash", 1),
    ("7331", "Gains de change", "Financier - Produits", "Financier", "Cash", 1),
    ("6311", "Intérêts des emprunts et dettes", "Financier - Charges", "Financier", "Cash", -1),
    ("6331", "Pertes de change", "Financier - Charges", "Financier", "Cash", -1),
    ("6394", "Dotations aux provisions sur TVP", "Financier - Charges", "Financier", "Circulant", -1),
    # Non courant (6)
    ("7513", "Produits des cessions d'immo. corporelles", "Non courant - Produits", "Non_Courant", "Cession (-)", 1),
    ("7577", "Reprises sur subventions d'investissement", "Non courant - Produits", "Non_Courant", "Subv. (-)", 1),
    ("7588", "Autres produits non courants", "Non courant - Produits", "Non_Courant", "Cash", 1),
    ("6513", "VNA des immobilisations corporelles cédées", "Non courant - Charges", "Non_Courant", "VNA (+)", -1),
    ("6583", "Pénalités et amendes fiscales ou pénales", "Non courant - Charges", "Non_Courant", "Cash", -1),
    ("65955", "Dot. non courantes aux prov. durables", "Non courant - Charges", "Non_Courant", "Durable (+)", -1),
    # Impôts sur les résultats (2)
    ("6701", "Impôts sur les bénéfices (IS)", "Impôts sur les résultats", "Impot_IS", "Cash", -1),
    ("6705", "Imposition minimale annuelle (Cotisation min.)", "Impôts sur les résultats", "Impot_IS", "Cash", -1),
]


# =============================================================================
# 3. PARAMÈTRES CAUSAUX DES 10 PME (BLUEPRINT 2023–2025 EN kMAD)
# =============================================================================

COMPANIES: list[dict[str, Any]] = [
    {
        "entreprise_id": "SME001", "raison_sociale": "Atlas Distribution",
        "secteur": "Commerce", "forme_juridique": "SARL", "ville": "Casablanca",
        "effectif": 38, "profil_scenario": "Benchmark sain",
        "capital_2023": 4000, "cp_2023": 7500, "immo_2023": 5000,
        "ca": {2023: 28000, 2024: 30200, 2025: 32600},
        "stocks": {2023: 3600, 2024: 3800, 2025: 4000},
        "clients": {2023: 4200, 2024: 4500, 2025: 4850},
        "fournisseurs": {2023: 3400, 2024: 3600, 2025: 3850},
        "dettes_fin": {2023: 3000, 2024: 2500, 2025: 2000},
        "ebe": {2023: 3200, 2024: 3550, 2025: 3900},
        "rf": {2023: -200, 2024: -150, 2025: -100},
        "dot_d": {2023: 600, 2024: 650, 2025: 700},
        "capex": {2023: 0, 2024: 800, 2025: 900},
        "div": {2023: 0, 2024: 600, 2025: 800},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 500, 2025: 500},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.700", "6125": "0.015", "6161": "0.010", "617": "0.095"},
    },
    {
        "entreprise_id": "SME002", "raison_sociale": "Maghreb Trading",
        "secteur": "Commerce", "forme_juridique": "SA", "ville": "Tanger",
        "effectif": 52, "profil_scenario": "Croissance tendue BFR",
        "capital_2023": 4500, "cp_2023": 7800, "immo_2023": 6200,
        "ca": {2023: 36000, 2024: 43500, 2025: 51000},
        "stocks": {2023: 5200, 2024: 7000, 2025: 8900},
        "clients": {2023: 6500, 2024: 9400, 2025: 13600},
        "fournisseurs": {2023: 4800, 2024: 5900, 2025: 7100},
        "dettes_fin": {2023: 5800, 2024: 6200, 2025: 6700},
        "ebe": {2023: 3100, 2024: 3600, 2025: 4000},
        "rf": {2023: -400, 2024: -450, 2025: -600},
        "dot_d": {2023: 700, 2024: 800, 2025: 900},
        "capex": {2023: 0, 2024: 1200, 2025: 1400},
        "div": {2023: 0, 2024: 500, 2025: 400},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 1000, 2025: 1200},
        "remb_emp": {2023: 0, 2024: 600, 2025: 700},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.730", "6125": "0.015", "6161": "0.010", "617": "0.095"},
    },
    {
        "entreprise_id": "SME003", "raison_sociale": "Souss Market",
        "secteur": "Commerce", "forme_juridique": "SARL", "ville": "Fès",
        "effectif": 24, "profil_scenario": "Surstockage et érosion de marge",
        "capital_2023": 2500, "cp_2023": 4100, "immo_2023": 3200,
        "ca": {2023: 18000, 2024: 17200, 2025: 16500},
        "stocks": {2023: 3600, 2024: 4400, 2025: 5000},
        "clients": {2023: 2700, 2024: 2600, 2025: 2550},
        "fournisseurs": {2023: 2600, 2024: 2500, 2025: 2400},
        "dettes_fin": {2023: 2800, 2024: 2400, 2025: 2000},
        "ebe": {2023: 1400, 2024: 950, 2025: 730},
        "rf": {2023: -250, 2024: -250, 2025: -250},
        "dot_d": {2023: 400, 2024: 400, 2025: 380},
        "capex": {2023: 0, 2024: 300, 2025: 200},
        "div": {2023: 0, 2024: 150, 2025: 0},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 400, 2025: 400},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.750", "6125": "0.015", "6161": "0.010", "617": "0.105"},
    },
    {
        "entreprise_id": "SME004", "raison_sociale": "Rif Commerce",
        "secteur": "Commerce", "forme_juridique": "SARL", "ville": "Agadir",
        "effectif": 20, "profil_scenario": "Redressement (Turnaround)",
        "capital_2023": 2000, "cp_2023": 2200, "immo_2023": 2800,
        "ca": {2023: 14000, 2024: 15600, 2025: 17800},
        "stocks": {2023: 2400, 2024: 2300, 2025: 2350},
        "clients": {2023: 2400, 2024: 2350, 2025: 2450},
        "fournisseurs": {2023: 2600, 2024: 2500, 2025: 2600},
        "dettes_fin": {2023: 2400, 2024: 2050, 2025: 1700},
        "ebe": {2023: 150, 2024: 850, 2025: 1660},
        "rf": {2023: -260, 2024: -200, 2025: -150},
        "dot_d": {2023: 350, 2024: 350, 2025: 360},
        "capex": {2023: 0, 2024: 250, 2025: 400},
        "div": {2023: 0, 2024: 0, 2025: 0},
        "aug_cap": {2023: 0, 2024: 500, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 350, 2025: 350},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.720", "6125": "0.015", "6161": "0.010", "617": "0.110"},
    },
    {
        "entreprise_id": "SME005", "raison_sociale": "Atlas Industrie",
        "secteur": "Industrie", "forme_juridique": "SA", "ville": "Agadir",
        "effectif": 85, "profil_scenario": "Capitalistique rentable",
        "capital_2023": 9000, "cp_2023": 15000, "immo_2023": 22000,
        "ca": {2023: 42000, 2024: 45500, 2025: 49000},
        "stocks": {2023: 6500, 2024: 7000, 2025: 7300},
        "clients": {2023: 8200, 2024: 8700, 2025: 9200},
        "fournisseurs": {2023: 6800, 2024: 7200, 2025: 7600},
        "dettes_fin": {2023: 15500, 2024: 14700, 2025: 12700},
        "ebe": {2023: 7800, 2024: 8500, 2025: 9300},
        "rf": {2023: -800, 2024: -750, 2025: -700},
        "dot_d": {2023: 2800, 2024: 3000, 2025: 3100},
        "capex": {2023: 0, 2024: 3200, 2025: 3000},
        "div": {2023: 0, 2024: 1200, 2025: 1500},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 1000, 2025: 0},
        "remb_emp": {2023: 0, 2024: 1800, 2025: 2000},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.480", "6125": "0.045", "6161": "0.015", "617": "0.160"},
    },
    {
        "entreprise_id": "SME006", "raison_sociale": "Maghreb Agro",
        "secteur": "Industrie", "forme_juridique": "SARL", "ville": "Casablanca",
        "effectif": 64, "profil_scenario": "Expansion par dette",
        "capital_2023": 5500, "cp_2023": 8800, "immo_2023": 14000,
        "ca": {2023: 30000, 2024: 33000, 2025: 38500},
        "stocks": {2023: 4200, 2024: 5000, 2025: 5800},
        "clients": {2023: 5800, 2024: 6500, 2025: 7600},
        "fournisseurs": {2023: 4800, 2024: 5400, 2025: 6000},
        "dettes_fin": {2023: 10500, 2024: 18800, 2025: 16600},
        "ebe": {2023: 4600, 2024: 5200, 2025: 6700},
        "rf": {2023: -500, 2024: -1100, 2025: -1200},
        "dot_d": {2023: 1800, 2024: 2600, 2025: 2900},
        "capex": {2023: 0, 2024: 11000, 2025: 1500},
        "div": {2023: 0, 2024: 300, 2025: 0},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 9500, 2025: 0},
        "remb_emp": {2023: 0, 2024: 1200, 2025: 2200},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 300, 2025: 0},
        "cost_ratios": {"core": "0.520", "6125": "0.045", "6161": "0.015", "617": "0.150"},
    },
    {
        "entreprise_id": "SME007", "raison_sociale": "Souss Manufacturing",
        "secteur": "Industrie", "forme_juridique": "SA", "ville": "Fès",
        "effectif": 110, "profil_scenario": "Pression salariale et énergie",
        "capital_2023": 5000, "cp_2023": 7200, "immo_2023": 10000,
        "ca": {2023: 22000, 2024: 22400, 2025: 22800},
        "stocks": {2023: 3800, 2024: 4000, 2025: 4100},
        "clients": {2023: 4400, 2024: 4500, 2025: 4650},
        "fournisseurs": {2023: 3400, 2024: 3400, 2025: 3350},
        "dettes_fin": {2023: 6500, 2024: 5800, 2025: 5100},
        "ebe": {2023: 2300, 2024: 1850, 2025: 1550},
        "rf": {2023: -350, 2024: -350, 2025: -300},
        "dot_d": {2023: 1200, 2024: 1200, 2025: 1150},
        "capex": {2023: 0, 2024: 600, 2025: 500},
        "div": {2023: 0, 2024: 0, 2025: 0},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 700, 2025: 700},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.490", "6125": "0.065", "6161": "0.015", "617": "0.210"},
    },
    {
        "entreprise_id": "SME008", "raison_sociale": "Digital Solutions Maroc",
        "secteur": "Services", "forme_juridique": "SARL", "ville": "Rabat",
        "effectif": 28, "profil_scenario": "Cash Cow digitale",
        "capital_2023": 1500, "cp_2023": 4000, "immo_2023": 1200,
        "ca": {2023: 8500, 2024: 10200, 2025: 12400},
        "stocks": {2023: 0, 2024: 0, 2025: 0},
        "clients": {2023: 1800, 2024: 2100, 2025: 2500},
        "fournisseurs": {2023: 500, 2024: 550, 2025: 650},
        "dettes_fin": {2023: 400, 2024: 250, 2025: 100},
        "ebe": {2023: 2500, 2024: 3020, 2025: 3760},
        "rf": {2023: 50, 2024: 100, 2025: 150},
        "dot_d": {2023: 300, 2024: 320, 2025: 360},
        "capex": {2023: 0, 2024: 400, 2025: 500},
        "div": {2023: 0, 2024: 800, 2025: 1000},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 150, 2025: 150},
        "tvp": {2023: 1000, 2024: 1500, 2025: 2000},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.000", "6125": "0.015", "6161": "0.015", "617": "0.420"},
    },
    {
        "entreprise_id": "SME009", "raison_sociale": "Conseil Plus Maroc",
        "secteur": "Services", "forme_juridique": "SA", "ville": "Tanger",
        "effectif": 46, "profil_scenario": "Rentable mais BFR lourd",
        "capital_2023": 3000, "cp_2023": 5200, "immo_2023": 4800,
        "ca": {2023: 15000, 2024: 17500, 2025: 19800},
        "stocks": {2023: 0, 2024: 0, 2025: 0},
        # Ajustement DSO sous régime encaissements TVA (4455 = 3421/6) et PCA (4491)
        "clients": {2023: 5200, 2024: 7800, 2025: 9800},
        "fournisseurs": {2023: 1400, 2024: 1600, 2025: 1800},
        "dettes_fin": {2023: 2900, 2024: 2900, 2025: 2400},
        "ebe": {2023: 2600, 2024: 3100, 2025: 3550},
        "rf": {2023: -200, 2024: -250, 2025: -300},
        "dot_d": {2023: 800, 2024: 900, 2025: 950},
        "capex": {2023: 0, 2024: 1100, 2025: 900},
        "div": {2023: 0, 2024: 400, 2025: 400},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 500, 2025: 0},
        "remb_emp": {2023: 0, 2024: 500, 2025: 500},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.000", "6125": "0.020", "6161": "0.015", "617": "0.480"},
    },
    {
        "entreprise_id": "SME010", "raison_sociale": "Maroc Services Pro",
        "secteur": "Services", "forme_juridique": "SARL", "ville": "Marrakech",
        "effectif": 16, "profil_scenario": "Profil volatil",
        "capital_2023": 1000, "cp_2023": 1600, "immo_2023": 1100,
        "ca": {2023: 5500, 2024: 4400, 2025: 6400},
        "stocks": {2023: 0, 2024: 0, 2025: 0},
        "clients": {2023: 1000, 2024: 900, 2025: 1200},
        "fournisseurs": {2023: 500, 2024: 450, 2025: 550},
        "dettes_fin": {2023: 600, 2024: 450, 2025: 300},
        "ebe": {2023: 950, 2024: 50, 2025: 1360},
        "rf": {2023: -50, 2024: -60, 2025: -50},
        "dot_d": {2023: 250, 2024: 250, 2025: 260},
        "capex": {2023: 0, 2024: 150, 2025: 300},
        "div": {2023: 0, 2024: 0, 2025: 0},
        "aug_cap": {2023: 0, 2024: 0, 2025: 0},
        "new_emp": {2023: 0, 2024: 0, 2025: 0},
        "remb_emp": {2023: 0, 2024: 150, 2025: 150},
        "tvp": {2023: 0, 2024: 0, 2025: 0},
        "tva_immo": {2023: 0, 2024: 0, 2025: 0},
        "cost_ratios": {"core": "0.000", "6125": "0.025", "6161": "0.020", "617": "0.460"},
    },
]

IMMO_WEIGHTS: dict[str, dict[str, Decimal]] = {
    "Commerce": {
        "2111": Decimal("0.02"), "2220": Decimal("0.03"), "2313": Decimal("0.10"),
        "2321": Decimal("0.30"), "2332": Decimal("0.12"), "2340": Decimal("0.30"),
        "2355": Decimal("0.08"), "2486": Decimal("0.05"),
    },
    "Industrie": {
        "2111": Decimal("0.01"), "2220": Decimal("0.02"), "2313": Decimal("0.12"),
        "2321": Decimal("0.23"), "2332": Decimal("0.45"), "2340": Decimal("0.10"),
        "2355": Decimal("0.04"), "2486": Decimal("0.03"),
    },
    "Services": {
        "2111": Decimal("0.03"), "2220": Decimal("0.14"), "2313": Decimal("0.00"),
        "2321": Decimal("0.18"), "2332": Decimal("0.05"), "2340": Decimal("0.10"),
        "2355": Decimal("0.40"), "2486": Decimal("0.10"),
    },
}

CAPEX_WEIGHTS: dict[str, dict[str, Decimal]] = {
    "Commerce": {"2321": Decimal("0.25"), "2332": Decimal("0.15"), "2340": Decimal("0.45"), "2355": Decimal("0.15")},
    "Industrie": {"2321": Decimal("0.20"), "2332": Decimal("0.60"), "2340": Decimal("0.12"), "2355": Decimal("0.08")},
    "Services": {"2321": Decimal("0.10"), "2332": Decimal("0.05"), "2340": Decimal("0.20"), "2355": Decimal("0.65")},
}

EXT_WEIGHTS: dict[str, list[tuple[str, Decimal]]] = {
    "Commerce": [
        ("6126", Decimal("0.08")), ("6131", Decimal("0.22")), ("6133", Decimal("0.08")),
        ("6134", Decimal("0.07")), ("6136", Decimal("0.09")), ("6142", Decimal("0.25")),
        ("6144", Decimal("0.10")), ("6145", Decimal("0.06")), ("6147", Decimal("0.05")),
    ],
    "Industrie": [
        ("6126", Decimal("0.15")), ("6131", Decimal("0.12")), ("6133", Decimal("0.20")),
        ("6134", Decimal("0.09")), ("6136", Decimal("0.08")), ("6142", Decimal("0.18")),
        ("6144", Decimal("0.06")), ("6145", Decimal("0.06")), ("6147", Decimal("0.06")),
    ],
    "Services": [
        ("6126", Decimal("0.25")), ("6131", Decimal("0.22")), ("6133", Decimal("0.05")),
        ("6134", Decimal("0.05")), ("6136", Decimal("0.15")), ("6142", Decimal("0.05")),
        ("6144", Decimal("0.10")), ("6145", Decimal("0.08")), ("6147", Decimal("0.05")),
    ],
}

IS_RATES: dict[int, tuple[Decimal, Decimal, Decimal, Decimal]] = {
    # (tranche 0-300k, tranche 300k-1M, >1M Industrie, >1M Commerce/Services)
    2023: (Decimal("0.125"), Decimal("0.200"), Decimal("0.245"), Decimal("0.2825")),
    2024: (Decimal("0.150"), Decimal("0.200"), Decimal("0.230"), Decimal("0.2550")),
    2025: (Decimal("0.175"), Decimal("0.200"), Decimal("0.215"), Decimal("0.2275")),
}


# =============================================================================
# 4. MOTEUR DE CALCUL FISCAL (LF 2023 + CM + REPORT DÉFICITAIRE)
# =============================================================================

def allocate_amount(total: Decimal, weights: dict[str, Decimal]) -> dict[str, Decimal]:
    """Répartit exactement `total` selon `weights` (résidu sur la plus grosse clé)."""
    keys = list(weights.keys())
    largest = max(keys, key=lambda k: weights[k])
    alloc: dict[str, Decimal] = {}
    running = ZERO
    for k in keys:
        if k == largest:
            continue
        amt = q2(total * weights[k])
        alloc[k] = amt
        running += amt
    alloc[largest] = q2(total - running)
    return alloc


def compute_is_lf2023(
    rai: Decimal,
    year: int,
    secteur: str,
    base_cm: Decimal,
    dot_amort: Decimal,
    deficit_ord: Decimal,
    deficit_amort: Decimal,
) -> tuple[Decimal, Decimal, Decimal, Decimal]:
    """
    Calcule (6701_IS, 6705_CM, nouveau_deficit_ord, nouveau_deficit_amort)
    selon le barème progressif pédagogique LF 2023 et la cotisation minimale (0,25 %, plancher 3 000 MAD).
    """
    cm = max(Decimal("3000.00"), q2(base_cm * Decimal("0.0025")))

    if rai < ZERO:
        loss = -rai
        amort_part = min(loss, dot_amort)
        ord_part = loss - amort_part
        return ZERO, cm, q2(deficit_ord + ord_part), q2(deficit_amort + amort_part)

    # Imputation FIFO : déficit ordinaire (4 ans) puis déficit lié aux amortissements
    rem = rai
    used_ord = min(rem, deficit_ord)
    rem -= used_ord
    deficit_ord_new = q2(deficit_ord - used_ord)

    used_amort = min(rem, deficit_amort)
    rem -= used_amort
    deficit_amort_new = q2(deficit_amort - used_amort)

    bnf = q2(rem)
    r1, r2, r3_ind, r3_cs = IS_RATES[year]
    r3 = r3_ind if secteur == "Industrie" else r3_cs

    is_theo = ZERO
    if bnf > ZERO:
        t1 = min(bnf, Decimal("300000.00"))
        is_theo += t1 * r1
    if bnf > Decimal("300000.00"):
        t2 = min(bnf - Decimal("300000.00"), Decimal("700000.00"))
        is_theo += t2 * r2
    if bnf > Decimal("1000000.00"):
        t3 = bnf - Decimal("1000000.00")
        is_theo += t3 * r3
    is_theo = q2(is_theo)

    if is_theo >= cm:
        return is_theo, ZERO, deficit_ord_new, deficit_amort_new
    return ZERO, cm, deficit_ord_new, deficit_amort_new


def compute_esg_from_cpc(cpc: dict[str, Decimal], dividendes: Decimal) -> list[tuple[int, str, str, str, Decimal]]:
    """Calcule strictement l'ESG (TFR + CAF + Autofinancement) à partir du dict CPC."""
    esg01 = q2(cpc["7111"] - (cpc["6111"] + cpc["6114"]))
    esg02 = q2((cpc["7121"] + cpc["7124"]) + cpc["7132"])
    esg03 = q2(
        (cpc["6121"] + cpc["61241"] + cpc["6125"] + cpc["6126"])
        + sum(cpc[c] for c in ("6131", "6133", "6134", "6136", "6142", "6144", "6145", "6147"))
    )
    esg04 = q2(esg01 + esg02 - esg03)
    esg05 = q2(esg04 + cpc["7161"] - cpc["6161"] - (cpc["6171"] + cpc["6174"]))
    esg06 = q2(
        esg05
        + (cpc["7188"] + cpc["71955"] + cpc["7196"])
        - (cpc["6182"] + cpc["6191"] + cpc["6192"] + cpc["6193"] + cpc["61955"] + cpc["6196"])
    )
    esg07 = q2((cpc["7381"] + cpc["7331"]) - (cpc["6311"] + cpc["6331"] + cpc["6394"]))
    esg08 = q2(esg06 + esg07)
    esg09 = q2((cpc["7513"] + cpc["7577"] + cpc["7588"]) - (cpc["6513"] + cpc["6583"] + cpc["65955"]))
    esg10 = q2(esg08 + esg09)
    esg11 = q2(esg10 - (cpc["6701"] + cpc["6705"]))

    caf01 = q2(
        esg11
        + (cpc["6191"] + cpc["6192"] + cpc["6193"] + cpc["61955"] + cpc["65955"])
        - cpc["71955"] - cpc["7577"] - cpc["7513"] + cpc["6513"]
    )
    caf02 = q2(
        esg05
        + cpc["7188"] - cpc["6182"] + cpc["7196"] - cpc["6196"]
        + cpc["7381"] + cpc["7331"] - cpc["6311"] - cpc["6331"] - cpc["6394"]
        + cpc["7588"] - cpc["6583"] - (cpc["6701"] + cpc["6705"])
    )
    caf03 = q2(dividendes)
    caf04 = q2(caf01 - caf03)

    return [
        (1, "TFR", "ESG01", "Marge brute sur ventes en l'état", esg01),
        (2, "TFR", "ESG02", "Production de l'exercice", esg02),
        (3, "TFR", "ESG03", "Consommation de l'exercice", esg03),
        (4, "TFR", "ESG04", "Valeur Ajoutée (VA)", esg04),
        (5, "TFR", "ESG05", "EBE / IBE", esg05),
        (6, "TFR", "ESG06", "Résultat d'exploitation (RE)", esg06),
        (7, "TFR", "ESG07", "Résultat financier (RF)", esg07),
        (8, "TFR", "ESG08", "Résultat courant (RC)", esg08),
        (9, "TFR", "ESG09", "Résultat non courant (RNC)", esg09),
        (10, "TFR", "ESG10", "Résultat avant impôts (RAI)", esg10),
        (11, "TFR", "ESG11", "Résultat net de l'exercice (RN)", esg11),
        (12, "CAF", "CAF01", "CAF — Méthode additive (CGNC)", caf01),
        (13, "CAF", "CAF02", "CAF — Méthode soustractive (Audit)", caf02),
        (14, "CAF", "CAF03", "Dividendes distribués (en t)", caf03),
        (15, "CAF", "CAF04", "Autofinancement", caf04),
    ]


# =============================================================================
# 5. GÉNÉRATION DES 6 DATASETS
# =============================================================================

def generate_all_datasets() -> dict[str, pd.DataFrame]:
    dim_rows: list[dict[str, Any]] = []
    actif_rows: list[dict[str, Any]] = []
    passif_rows: list[dict[str, Any]] = []
    cpc_rows: list[dict[str, Any]] = []
    esg_rows: list[dict[str, Any]] = []
    flux_rows: list[dict[str, Any]] = []

    immo_codes = ("2111", "2220", "2313", "2321", "2332", "2340", "2355", "2486")
    corp_amort_codes = ("2321", "2332", "2340", "2355")

    for comp in COMPANIES:
        eid = comp["entreprise_id"]
        secteur = comp["secteur"]
        dim_rows.append({
            "entreprise_id": eid,
            "raison_sociale": comp["raison_sociale"],
            "secteur": secteur,
            "forme_juridique": comp["forme_juridique"],
            "ville": comp["ville"],
            "effectif": comp["effectif"],
            "profil_scenario": comp["profil_scenario"],
        })

        # États cumulés inter-exercices
        immo_brut: dict[str, Decimal] = {}
        immo_amort: dict[str, Decimal] = {}
        prev_stocks = {"3111": ZERO, "3121": ZERO, "3151": ZERO}
        prev_cp: dict[str, Decimal] = {}
        prev_rn = ZERO
        prev_is_total = ZERO
        deficit_ord = ZERO
        deficit_amort = ZERO

        for year in YEARS:
            ca_ht = kmad(comp["ca"][year])
            ebe_target = kmad(comp["ebe"][year])
            rf_target = kmad(comp["rf"][year])
            dot_tot = kmad(comp["dot_d"][year])
            capex = kmad(comp["capex"][year])
            div_t = kmad(comp["div"][year])
            aug_cap = kmad(comp["aug_cap"][year])
            new_emp = kmad(comp["new_emp"][year])
            remb_emp = kmad(comp["remb_emp"][year])
            clients_ttc = kmad(comp["clients"][year])
            fourn_ttc = kmad(comp["fournisseurs"][year])
            dettes_fin = kmad(comp["dettes_fin"][year])
            tvp = kmad(comp["tvp"][year])
            tva_immo = kmad(comp["tva_immo"][year])
            stock_tot = kmad(comp["stocks"][year])

            # -----------------------------------------------------------------
            # A. IMMOBILISATIONS (M2) & DOTATIONS (6191 / 6192 / 6193)
            # -----------------------------------------------------------------
            if year == 2023:
                immo_net_init = allocate_amount(kmad(comp["immo_2023"]), IMMO_WEIGHTS[secteur])
                for code in immo_codes:
                    net_val = immo_net_init[code]
                    if code in ("2313", "2486") or net_val == ZERO:
                        amort_val = ZERO
                    else:
                        amort_val = q2(net_val * Decimal("0.40"))
                    immo_amort[code] = amort_val
                    immo_brut[code] = q2(net_val + amort_val)

                dot_6191 = q2(min(dot_tot * Decimal("0.03"), immo_net_init["2111"] * Decimal("0.25")))
                dot_6192 = q2(min(dot_tot * Decimal("0.05"), immo_net_init["2220"] * Decimal("0.18")))
                dot_6193 = q2(dot_tot - dot_6191 - dot_6192)
            else:
                prev_net = {c: q2(immo_brut[c] - immo_amort[c]) for c in immo_codes}
                dot_6191 = q2(min(dot_tot * Decimal("0.03"), prev_net["2111"] * Decimal("0.40")))
                dot_6192 = q2(min(dot_tot * Decimal("0.05"), prev_net["2220"] * Decimal("0.25")))
                dot_6193 = q2(dot_tot - dot_6191 - dot_6192)

                # Allocation proportionnelle de dot_6193 sur les immo. corporelles amortissables
                base_23 = sum(prev_net[c] for c in corp_amort_codes)
                if base_23 <= ZERO:
                    raise ValueError(f"Base amortissable nulle pour {eid}-{year}")
                weights_23 = {c: prev_net[c] / base_23 for c in corp_amort_codes}
                dot_23_alloc = allocate_amount(dot_6193, weights_23)

                # CapEx réparti selon le profil sectoriel
                capex_alloc = allocate_amount(capex, CAPEX_WEIGHTS[secteur])

                immo_amort["2111"] = q2(immo_amort["2111"] + dot_6191)
                immo_amort["2220"] = q2(immo_amort["2220"] + dot_6192)
                for c in corp_amort_codes:
                    immo_amort[c] = q2(immo_amort[c] + dot_23_alloc[c])
                    immo_brut[c] = q2(immo_brut[c] + capex_alloc[c])
                    if immo_brut[c] - immo_amort[c] < ZERO:
                        raise ValueError(f"VNC négative pour {eid}-{year} compte {c}")

            # -----------------------------------------------------------------
            # B. STOCKS (M3) & VARIATIONS DE STOCKS CPC
            # -----------------------------------------------------------------
            if secteur == "Commerce":
                curr_stocks = {"3111": stock_tot, "3121": ZERO, "3151": ZERO}
            elif secteur == "Industrie":
                s_mp = q2(stock_tot * Decimal("0.60"))
                s_pf = q2(stock_tot - s_mp)
                curr_stocks = {"3111": ZERO, "3121": s_mp, "3151": s_pf}
            else:
                curr_stocks = {"3111": ZERO, "3121": ZERO, "3151": ZERO}

            if year == 2023:
                v_6114 = ZERO
                v_61241 = ZERO
                v_7132 = ZERO
            else:
                v_6114 = q2(prev_stocks["3111"] - curr_stocks["3111"])   # SI - SF
                v_61241 = q2(prev_stocks["3121"] - curr_stocks["3121"]) # SI - SF
                v_7132 = q2(curr_stocks["3151"] - prev_stocks["3151"])  # SF - SI

            # -----------------------------------------------------------------
            # C. CONSTRUCTION EXACTE DU CPC (44 COMPTES HT)
            # -----------------------------------------------------------------
            cpc: dict[str, Decimal] = {row[0]: ZERO for row in CPC_ACCOUNTS}
            cr = comp["cost_ratios"]

            c_6125 = q2(ca_ht * Decimal(cr["6125"]))
            c_6161 = q2(ca_ht * Decimal(cr["6161"]))
            c_617_tot = q2(ca_ht * Decimal(cr["617"]))
            c_6171 = q2(c_617_tot / Decimal("1.20"))
            c_6174 = q2(c_617_tot - c_6171)

            cpc["6125"] = c_6125
            cpc["6161"] = c_6161
            cpc["6171"] = c_6171
            cpc["6174"] = c_6174
            cpc["6114"] = v_6114
            cpc["61241"] = v_61241
            cpc["7132"] = v_7132
            cpc["6191"] = dot_6191
            cpc["6192"] = dot_6192
            cpc["6193"] = dot_6193

            ext_w_dict = {k: v for k, v in EXT_WEIGHTS[secteur]}

            if secteur == "Commerce":
                cpc["7111"] = ca_ht
                c_611_tot = q2(ca_ht * Decimal(cr["core"]))
                c_6111 = q2(c_611_tot - v_6114)
                rem_ext = q2((ca_ht - ebe_target) - c_611_tot - c_6125 - c_6161 - c_617_tot)
                if c_6111 <= ZERO or rem_ext <= ZERO:
                    raise ValueError(f"Charges incohérentes {eid}-{year}: 6111={c_6111}, rem_ext={rem_ext}")
                cpc["6111"] = c_6111
                ext_alloc = allocate_amount(rem_ext, ext_w_dict)
                for k, v in ext_alloc.items():
                    cpc[k] = v

            elif secteur == "Industrie":
                cpc["7121"] = ca_ht
                c_612_mat = q2(ca_ht * Decimal(cr["core"]))
                c_6121 = q2(c_612_mat - v_61241)
                rem_ext = q2((ca_ht + v_7132 - ebe_target) - c_612_mat - c_6125 - c_6161 - c_617_tot)
                if c_6121 <= ZERO or rem_ext <= ZERO:
                    raise ValueError(f"Charges incohérentes {eid}-{year}: 6121={c_6121}, rem_ext={rem_ext}")
                cpc["6121"] = c_6121
                ext_alloc = allocate_amount(rem_ext, ext_w_dict)
                for k, v in ext_alloc.items():
                    cpc[k] = v

            else:  # Services
                cpc["7124"] = ca_ht
                rem_ext = q2((ca_ht - ebe_target) - c_6125 - c_6161 - c_617_tot)
                if rem_ext <= ZERO:
                    raise ValueError(f"Charges incohérentes {eid}-{year}: rem_ext={rem_ext}")
                ext_alloc = allocate_amount(rem_ext, ext_w_dict)
                for k, v in ext_alloc.items():
                    cpc[k] = v

            # Résultat financier (7381 / 6311)
            if rf_target >= ZERO:
                c_6311 = q2(dettes_fin * Decimal("0.055"))
                p_7381 = q2(rf_target + c_6311)
                cpc["6311"] = c_6311
                cpc["7381"] = p_7381
            else:
                cpc["6311"] = q2(-rf_target)
                cpc["7381"] = ZERO

            # RAI exact à partir des comptes CPC courants
            re_actual = q2(
                (cpc["7111"] + cpc["7121"] + cpc["7124"] + cpc["7132"] + cpc["7161"] + cpc["7188"] + cpc["71955"] + cpc["7196"])
                - (
                    cpc["6111"] + cpc["6114"] + cpc["6121"] + cpc["61241"] + cpc["6125"]
                    + sum(cpc[c] for c in ("6126", "6131", "6133", "6134", "6136", "6142", "6144", "6145", "6147"))
                    + cpc["6161"] + cpc["6171"] + cpc["6174"] + cpc["6182"]
                    + cpc["6191"] + cpc["6192"] + cpc["6193"] + cpc["61955"] + cpc["6196"]
                )
            )
            rf_actual = q2((cpc["7381"] + cpc["7331"]) - (cpc["6311"] + cpc["6331"] + cpc["6394"]))
            rai_actual = q2(re_actual + rf_actual)

            base_cm = q2(
                cpc["7111"] + cpc["7121"] + cpc["7124"]
                + cpc["7161"] + cpc["7188"]
                + cpc["7381"] + cpc["7331"]
                + cpc["7577"] + cpc["7588"]
            )
            is_6701, cm_6705, deficit_ord, deficit_amort = compute_is_lf2023(
                rai=rai_actual,
                year=year,
                secteur=secteur,
                base_cm=base_cm,
                dot_amort=dot_tot,
                deficit_ord=deficit_ord,
                deficit_amort=deficit_amort,
            )
            cpc["6701"] = is_6701
            cpc["6705"] = cm_6705
            is_total = q2(is_6701 + cm_6705)
            rn_actual = q2(rai_actual - is_total)

            # Acomptes IS versés en t
            if year == 2023:
                acomptes_is = ZERO if rai_actual < ZERO else q2(is_total * Decimal("0.80"))
            else:
                acomptes_is = prev_is_total

            # -----------------------------------------------------------------
            # D. CAPITAUX PROPRES (M1) — AFFECTATION RÉGLEMENTAIRE
            # -----------------------------------------------------------------
            if year == 2023:
                cap_soc = kmad(comp["capital_2023"])
                cp_tot_2023 = kmad(comp["cp_2023"])
                avail = q2(cp_tot_2023 - cap_soc - rn_actual)
                if avail < ZERO:
                    res_legale = ZERO
                    res_fac = ZERO
                    ran = avail
                else:
                    rl_cap = q2(cap_soc * Decimal("0.10"))
                    res_legale = min(rl_cap, q2(avail * Decimal("0.50")))
                    rest = q2(avail - res_legale)
                    res_fac = q2(rest * Decimal("0.65")) if rest >= Decimal("100000.00") else ZERO
                    ran = q2(rest - res_fac)
                cp_state = {
                    "1111": cap_soc, "1140": res_legale,
                    "1152": res_fac, "1161": ran, "1191": rn_actual,
                }
            else:
                cap_soc = q2(prev_cp["1111"] + aug_cap)
                rl_cap = q2(cap_soc * Decimal("0.10"))
                if prev_rn > ZERO:
                    dot_rl = min(max(ZERO, q2(rl_cap - prev_cp["1140"])), q2(prev_rn * Decimal("0.05")))
                else:
                    dot_rl = ZERO
                cp_state = {
                    "1111": cap_soc,
                    "1140": q2(prev_cp["1140"] + dot_rl),
                    "1152": prev_cp["1152"],
                    "1161": q2(prev_cp["1161"] + prev_rn - dot_rl - div_t),
                    "1191": rn_actual,
                }

            # -----------------------------------------------------------------
            # E. ACTIF/PASSIF CIRCULANTS CAUSAUX (TVA ENCAISSEMENTS + IS + SOCIAL)
            # -----------------------------------------------------------------
            c_3455 = q2(fourn_ttc / Decimal("6") + tva_immo)
            c_3453 = max(ZERO, q2(acomptes_is - is_total))
            c_3491 = q2(ca_ht * Decimal("0.004"))

            p_4455 = q2(clients_ttc / Decimal("6"))
            p_4453 = max(ZERO, q2(is_total - acomptes_is))
            p_4441 = q2(c_6174 / Decimal("12"))
            sal_factor = Decimal("0.20") if secteur == "Industrie" else Decimal("0.15")
            p_4432 = q2((c_6171 / Decimal("12")) * sal_factor)
            p_4452 = q2(c_6171 * Decimal("0.005") + c_6161 * Decimal("0.25"))
            p_4491 = q2(ca_ht * Decimal("0.03")) if secteur == "Services" else ZERO

            # Équilibre fonctionnel exact : TN = FRNG - BFR
            immo_net_tot = q2(sum(immo_brut[c] - immo_amort[c] for c in immo_codes))
            cp_tot = q2(sum(cp_state.values()))
            fp_tot = q2(cp_tot + dettes_fin)  # 1311 = 0, 1511 = 0
            ac_tot = q2(curr_stocks["3111"] + curr_stocks["3121"] + curr_stocks["3151"]
                        + clients_ttc + c_3455 + c_3453 + c_3491 + tvp)
            pc_tot = q2(fourn_ttc + p_4432 + p_4441 + p_4453 + p_4455 + p_4452 + p_4491)
            frng = q2(fp_tot - immo_net_tot)
            bfr = q2(ac_tot - pc_tot)
            tn = q2(frng - bfr)

            # Ventilation Trésorerie-Actif (5141/5161) & Trésorerie-Passif (5520/5541)
            if tn >= ZERO:
                tp_5520 = ZERO
                tp_5541 = ZERO
                ta_5161 = min(q2(tn * Decimal("0.05")), Decimal("100000.00"))
                ta_5141 = q2(tn - ta_5161)
            else:
                ta_5161 = Decimal("30000.00") if ca_ht >= Decimal("10000000.00") else Decimal("20000.00")
                ta_5141 = Decimal("150000.00") if ca_ht >= Decimal("10000000.00") else Decimal("80000.00")
                tp_tot = q2((ta_5141 + ta_5161) - tn)
                if tp_tot > Decimal("1000000.00"):
                    tp_5520 = q2(tp_tot * Decimal("0.30"))
                    tp_5541 = q2(tp_tot - tp_5520)
                else:
                    tp_5520 = ZERO
                    tp_5541 = tp_tot

            # -----------------------------------------------------------------
            # F. ALIMENTATION DES TABLES DE FAITS
            # -----------------------------------------------------------------
            actif_values: dict[str, tuple[Decimal, Decimal, Decimal]] = {
                **{c: (immo_brut[c], immo_amort[c], ZERO) for c in immo_codes},
                "3111": (curr_stocks["3111"], ZERO, ZERO),
                "3121": (curr_stocks["3121"], ZERO, ZERO),
                "3151": (curr_stocks["3151"], ZERO, ZERO),
                "3421": (clients_ttc, ZERO, ZERO),
                "3455": (c_3455, ZERO, ZERO),
                "3453": (c_3453, ZERO, ZERO),
                "3491": (c_3491, ZERO, ZERO),
                "3506": (tvp, ZERO, ZERO),
                "5141": (ta_5141, ZERO, ZERO),
                "5161": (ta_5161, ZERO, ZERO),
            }
            for code, libelle, code_ap, masse, rubrique in ACTIF_ACCOUNTS:
                brut, amort, prov = actif_values[code]
                net = q2(brut - amort - prov)
                actif_rows.append({
                    "entreprise_id": eid,
                    "exercice": year,
                    "code_compte": code,
                    "libelle_compte": libelle,
                    "code_amort_prov": code_ap,
                    "masse_cgnc": masse,
                    "rubrique_bilan": rubrique,
                    "montant_brut": dec_to_float(brut),
                    "amortissements": dec_to_float(amort),
                    "provisions": dec_to_float(prov),
                    "montant_net": dec_to_float(net),
                })

            passif_values: dict[str, Decimal] = {
                "1111": cp_state["1111"],
                "1140": cp_state["1140"],
                "1152": cp_state["1152"],
                "1161": cp_state["1161"],
                "1191": cp_state["1191"],
                "1311": ZERO,
                "1481": dettes_fin,
                "1511": ZERO,
                "4411": fourn_ttc,
                "4432": p_4432,
                "4441": p_4441,
                "4453": p_4453,
                "4455": p_4455,
                "4452": p_4452,
                "4491": p_4491,
                "4501": ZERO,
                "5520": tp_5520,
                "5541": tp_5541,
            }
            for code, libelle, masse, rubrique in PASSIF_ACCOUNTS:
                passif_rows.append({
                    "entreprise_id": eid,
                    "exercice": year,
                    "code_compte": code,
                    "libelle_compte": libelle,
                    "masse_cgnc": masse,
                    "rubrique_bilan": rubrique,
                    "montant_net": dec_to_float(passif_values[code]),
                })

            for code, libelle, section, nat_esg, nat_caf, sens in CPC_ACCOUNTS:
                cpc_rows.append({
                    "entreprise_id": eid,
                    "exercice": year,
                    "code_compte": code,
                    "libelle_compte": libelle,
                    "section_cpc": section,
                    "nature_flux_esg": nat_esg,
                    "nature_caf": nat_caf,
                    "sens_tfr": sens,
                    "montant_ht": dec_to_float(cpc[code]),
                })

            for ordre, tab, code_s, lib_s, val_s in compute_esg_from_cpc(cpc, div_t):
                esg_rows.append({
                    "entreprise_id": eid,
                    "exercice": year,
                    "ordre_esg": ordre,
                    "tableau_esg": tab,
                    "code_solde": code_s,
                    "libelle_solde": lib_s,
                    "montant_mad": dec_to_float(val_s),
                })

            flux_rows.append({
                "entreprise_id": eid,
                "exercice": year,
                "capex_ht": dec_to_float(capex),
                "nouvelles_subventions_1311": 0.00,
                "aug_capital": dec_to_float(aug_cap),
                "nouveaux_emprunts_1481": dec_to_float(new_emp),
                "remboursements_1481": dec_to_float(remb_emp),
                "dividendes_verses": dec_to_float(div_t),
                "acomptes_is": dec_to_float(acomptes_is),
                "tva_immo_differee": dec_to_float(tva_immo),
            })

            # Mise à jour de l'état pour l'exercice suivant
            prev_stocks = curr_stocks
            prev_cp = cp_state
            prev_rn = rn_actual
            prev_is_total = is_total

    return {
        "dim_company": pd.DataFrame(dim_rows),
        "bilan_actif": pd.DataFrame(actif_rows),
        "bilan_passif": pd.DataFrame(passif_rows),
        "cpc": pd.DataFrame(cpc_rows),
        "esg": pd.DataFrame(esg_rows),
        "flux_capitaux_annexe": pd.DataFrame(flux_rows),
    }


# =============================================================================
# 6. AUDIT INDÉPENDANT VAL01 À VAL11 + SYNTHÈSE FINANCIÈRE
# =============================================================================

def run_audit(dfs: dict[str, pd.DataFrame]) -> tuple[pd.DataFrame, pd.DataFrame]:
    dim = dfs["dim_company"]
    actif = dfs["bilan_actif"]
    passif = dfs["bilan_passif"]
    cpc = dfs["cpc"]
    esg = dfs["esg"]
    flux = dfs["flux_capitaux_annexe"]

    # Indexation décimale exacte depuis les DataFrames finaux uniquement
    def idx_actif(eid: str, yr: int, code: str, col: str = "montant_net") -> Decimal:
        s = actif.loc[(actif["entreprise_id"] == eid) & (actif["exercice"] == yr) & (actif["code_compte"] == code), col]
        return q2(s.iloc[0])

    def idx_passif(eid: str, yr: int, code: str) -> Decimal:
        s = passif.loc[(passif["entreprise_id"] == eid) & (passif["exercice"] == yr) & (passif["code_compte"] == code), "montant_net"]
        return q2(s.iloc[0])

    def idx_cpc(eid: str, yr: int, code: str) -> Decimal:
        s = cpc.loc[(cpc["entreprise_id"] == eid) & (cpc["exercice"] == yr) & (cpc["code_compte"] == code), "montant_ht"]
        return q2(s.iloc[0])

    def idx_esg(eid: str, yr: int, code: str) -> Decimal:
        s = esg.loc[(esg["entreprise_id"] == eid) & (esg["exercice"] == yr) & (esg["code_solde"] == code), "montant_mad"]
        return q2(s.iloc[0])

    def idx_flux(eid: str, yr: int, col: str) -> Decimal:
        s = flux.loc[(flux["entreprise_id"] == eid) & (flux["exercice"] == yr), col]
        return q2(s.iloc[0])

    def sum_actif_masse(eid: str, yr: int, masse: str, col: str = "montant_net") -> Decimal:
        sub = actif.loc[(actif["entreprise_id"] == eid) & (actif["exercice"] == yr) & (actif["masse_cgnc"] == masse), col]
        return q2(sum((q2(v) for v in sub), ZERO))

    def sum_passif_masse(eid: str, yr: int, masse: str) -> Decimal:
        sub = passif.loc[(passif["entreprise_id"] == eid) & (passif["exercice"] == yr) & (passif["masse_cgnc"] == masse), "montant_net"]
        return q2(sum((q2(v) for v in sub), ZERO))

    audit_rows: list[dict[str, Any]] = []
    synth_rows: list[dict[str, Any]] = []

    def add_check(code: str, lib: str, eid: str, yr: int, ecart: Decimal, tol: Decimal, ok: bool, note: str = "") -> None:
        audit_rows.append({
            "regle": code,
            "controle": lib,
            "entreprise_id": eid,
            "exercice": yr,
            "ecart_mad": dec_to_float(ecart),
            "tolerance_mad": dec_to_float(tol),
            "statut": "PASS" if ok else "FAIL",
            "commentaire": note,
        })

    for _, crow in dim.iterrows():
        eid = crow["entreprise_id"]
        secteur = crow["secteur"]
        prev: dict[str, Decimal] | None = None

        for yr in YEARS:
            m2 = sum_actif_masse(eid, yr, "M2")
            m3 = sum_actif_masse(eid, yr, "M3")
            m5a = sum_actif_masse(eid, yr, "M5")
            tot_actif = q2(m2 + m3 + m5a)

            m1 = sum_passif_masse(eid, yr, "M1")
            m4 = sum_passif_masse(eid, yr, "M4")
            m5p = sum_passif_masse(eid, yr, "M5")
            tot_passif = q2(m1 + m4 + m5p)

            cp = q2(sum(idx_passif(eid, yr, c) for c in ("1111", "1140", "1152", "1161", "1191")))
            d1481 = idx_passif(eid, yr, "1481")
            d1511 = idx_passif(eid, yr, "1511")
            frng = q2(m1 - m2)
            bfr = q2(m3 - m4)
            tn = q2(m5a - m5p)

            # RN recalculé directement depuis cpc.csv
            cpc_sub = cpc.loc[(cpc["entreprise_id"] == eid) & (cpc["exercice"] == yr)]
            rn_cpc = q2(sum((q2(r["montant_ht"]) * int(r["sens_tfr"]) for _, r in cpc_sub.iterrows()), ZERO))
            esg11 = idx_esg(eid, yr, "ESG11")
            p1191 = idx_passif(eid, yr, "1191")
            caf01 = idx_esg(eid, yr, "CAF01")
            caf02 = idx_esg(eid, yr, "CAF02")

            # VAL01 — Actif = Passif
            ec1 = q2(tot_actif - tot_passif)
            add_check("VAL01", "Équilibre Bilan (Actif - Passif)", eid, yr, ec1, TOL_ACCT, abs(ec1) <= TOL_ACCT)

            # VAL02 — Unicité du Résultat Net
            ec2 = max(abs(q2(rn_cpc - esg11)), abs(q2(esg11 - p1191)))
            add_check("VAL02", "Unicité RN (CPC = ESG11 = 1191)", eid, yr, ec2, TOL_ACCT, ec2 <= TOL_ACCT)

            # VAL03 — Ligne Actif Net = Brut - Amort - Prov
            a_sub = actif.loc[(actif["entreprise_id"] == eid) & (actif["exercice"] == yr)]
            max_line_err = max(
                abs(q2(q2(r["montant_net"]) - (q2(r["montant_brut"]) - q2(r["amortissements"]) - q2(r["provisions"]))))
                for _, r in a_sub.iterrows()
            )
            if prev is None:
                add_check("VAL03", "Actif Net = Brut - Amort - Prov", eid, yr, max_line_err, TOL_ACCT, max_line_err <= TOL_ACCT)
            else:
                capex = idx_flux(eid, yr, "capex_ht")
                p7513 = idx_cpc(eid, yr, "7513")
                c6513 = idx_cpc(eid, yr, "6513")
                dot_am = q2(idx_cpc(eid, yr, "6191") + idx_cpc(eid, yr, "6192") + idx_cpc(eid, yr, "6193"))
                ec3_delta = q2((m2 - prev["m2"]) - (capex - c6513 - dot_am))
                ec3 = max(max_line_err, abs(ec3_delta))
                add_check("VAL03", "Net=Brut-Amort-Prov & ΔImmo_Net", eid, yr, ec3, TOL_ACCT, ec3 <= TOL_ACCT)

            # VAL08 — Équilibre fonctionnel FRNG - BFR = TN
            ec8 = q2((frng - bfr) - tn)
            add_check("VAL08", "FRNG - BFR = TA - TP (TN)", eid, yr, ec8, TOL_ACCT, abs(ec8) <= TOL_ACCT)

            # VAL09 — CAF additive = CAF soustractive
            ec9 = q2(caf01 - caf02)
            add_check("VAL09", "CAF01 (additive) = CAF02 (soustractive)", eid, yr, ec9, TOL_ACCT, abs(ec9) <= TOL_ACCT)

            # VAL11 — Fiscalité IS / CM / TVA / Acomptes
            is_6701 = idx_cpc(eid, yr, "6701")
            cm_6705 = idx_cpc(eid, yr, "6705")
            is_tot = q2(is_6701 + cm_6705)
            acomptes = idx_flux(eid, yr, "acomptes_is")
            tva_immo = idx_flux(eid, yr, "tva_immo_differee")
            c3421 = idx_actif(eid, yr, "3421", "montant_brut")
            c3455 = idx_actif(eid, yr, "3455")
            c3453 = idx_actif(eid, yr, "3453")
            p4411 = idx_passif(eid, yr, "4411")
            p4455 = idx_passif(eid, yr, "4455")
            p4453 = idx_passif(eid, yr, "4453")

            excl_ok = (is_6701 == ZERO or cm_6705 == ZERO)
            floor_ok = is_tot >= Decimal("3000.00")
            ec_tva_f = abs(q2(p4455 - c3421 / Decimal("6")))
            ec_tva_r = abs(q2(c3455 - (p4411 / Decimal("6") + tva_immo)))
            ec_is_comp = abs(q2((p4453 - c3453) - (is_tot - acomptes)))
            ec11 = max(ec_tva_f, ec_tva_r, ec_is_comp)
            ok11 = excl_ok and floor_ok and (ec_tva_f <= TOL_TVA) and (ec_tva_r <= TOL_TVA) and (ec_is_comp <= TOL_ACCT)
            note11 = f"6701={is_6701}, 6705={cm_6705}, tva_f_err={ec_tva_f}, tva_r_err={ec_tva_r}"
            add_check("VAL11", "Cohérence IS / CM / TVA / Acomptes", eid, yr, ec11, TOL_TVA, ok11, note11)

            # Contrôles inter-exercices (2024 et 2025)
            s3111 = idx_actif(eid, yr, "3111", "montant_brut")
            s3121 = idx_actif(eid, yr, "3121", "montant_brut")
            s3151 = idx_actif(eid, yr, "3151", "montant_brut")

            if prev is not None:
                # VAL04 — Stocks Bilan vs Variations CPC
                ec4 = max(
                    abs(q2((s3111 - prev["3111"]) + idx_cpc(eid, yr, "6114"))),
                    abs(q2((s3121 - prev["3121"]) + idx_cpc(eid, yr, "61241"))),
                    abs(q2((s3151 - prev["3151"]) - idx_cpc(eid, yr, "7132"))),
                )
                add_check("VAL04", "ΔStocks Brut = Variations CPC", eid, yr, ec4, TOL_ACCT, ec4 <= TOL_ACCT)

                # VAL05 — Provisions durables 1511
                ec5 = q2((d1511 - prev["1511"]) - (idx_cpc(eid, yr, "61955") + idx_cpc(eid, yr, "65955") - idx_cpc(eid, yr, "71955")))
                add_check("VAL05", "Δ1511 = Dot. durables - Reprises", eid, yr, ec5, TOL_ACCT, abs(ec5) <= TOL_ACCT)

                # VAL06 — Variation Capitaux Propres
                div_t = idx_flux(eid, yr, "dividendes_verses")
                aug_cap = idx_flux(eid, yr, "aug_capital")
                ec6 = q2((cp - prev["cp"]) - (esg11 - div_t + aug_cap))
                add_check("VAL06", "ΔCP = RN - Dividendes + Aug. Capital", eid, yr, ec6, TOL_ACCT, abs(ec6) <= TOL_ACCT)

                # VAL07 — Variation Emprunts 1481
                new_emp = idx_flux(eid, yr, "nouveaux_emprunts_1481")
                remb_emp = idx_flux(eid, yr, "remboursements_1481")
                ec7 = q2((d1481 - prev["1481"]) - (new_emp - remb_emp))
                add_check("VAL07", "Δ1481 = Nouv. emprunts - Remb.", eid, yr, ec7, TOL_ACCT, abs(ec7) <= TOL_ACCT)

                # VAL10 — Réconciliation Cash-Flow ΔTN = CFO + CFI + CFF
                capex = idx_flux(eid, yr, "capex_ht")
                nouv_subv = idx_flux(eid, yr, "nouvelles_subventions_1311")
                p7513 = idx_cpc(eid, yr, "7513")
                cfo = q2(caf01 - (bfr - prev["bfr"]))
                cfi = q2(p7513 - capex)
                cff = q2(aug_cap + nouv_subv + (d1481 - prev["1481"]) - div_t)
                ec10 = q2((tn - prev["tn"]) - (cfo + cfi + cff))
                add_check("VAL10", "ΔTN = CFO + CFI + CFF", eid, yr, ec10, TOL_ACCT, abs(ec10) <= TOL_ACCT)

            # Synthèse financière analytique (pour revue Excel)
            ca_ht = q2(idx_cpc(eid, yr, "7111") + idx_cpc(eid, yr, "7121") + idx_cpc(eid, yr, "7124"))
            achats_ext_ht = q2(
                idx_cpc(eid, yr, "6111") + idx_cpc(eid, yr, "6121") + idx_cpc(eid, yr, "6125")
                + sum(idx_cpc(eid, yr, c) for c in ("6126", "6131", "6133", "6134", "6136", "6142", "6144", "6145", "6147"))
            )
            dso = round(float(c3421 / (ca_ht * Decimal("1.20")) * 360), 1)
            dpo = round(float(p4411 / (achats_ext_ht * Decimal("1.20")) * 360), 1)
            if secteur == "Commerce":
                dio: float | None = round(float(s3111 / (idx_cpc(eid, yr, "6111") + idx_cpc(eid, yr, "6114")) * 360), 1)
            elif secteur == "Industrie":
                dio = round(float((s3121 + s3151) / (idx_cpc(eid, yr, "6121") + idx_cpc(eid, yr, "61241")) * 360), 1)
            else:
                dio = None

            synth_rows.append({
                "entreprise_id": eid,
                "raison_sociale": crow["raison_sociale"],
                "secteur": secteur,
                "exercice": yr,
                "ca_ht_mad": dec_to_float(ca_ht),
                "va_mad": dec_to_float(idx_esg(eid, yr, "ESG04")),
                "ebe_mad": dec_to_float(idx_esg(eid, yr, "ESG05")),
                "re_mad": dec_to_float(idx_esg(eid, yr, "ESG06")),
                "rf_mad": dec_to_float(idx_esg(eid, yr, "ESG07")),
                "rai_mad": dec_to_float(idx_esg(eid, yr, "ESG10")),
                "is_6701_mad": dec_to_float(is_6701),
                "cm_6705_mad": dec_to_float(cm_6705),
                "rn_mad": dec_to_float(esg11),
                "caf_mad": dec_to_float(caf01),
                "immo_net_mad": dec_to_float(m2),
                "cp_mad": dec_to_float(cp),
                "dettes_fin_1481_mad": dec_to_float(d1481),
                "frng_mad": dec_to_float(frng),
                "bfr_mad": dec_to_float(bfr),
                "ta_mad": dec_to_float(m5a),
                "tp_mad": dec_to_float(m5p),
                "tn_mad": dec_to_float(tn),
                "gearing_brut_pct": round(float(d1481 / cp * 100), 1),
                "current_ratio": round(float((m3 + m5a) / (m4 + m5p)), 2),
                "dso_jours": dso,
                "dpo_jours": dpo,
                "dio_jours": dio,
                "flag_cm_6705": int(cm_6705 > ZERO),
            })

            prev = {
                "m2": m2, "bfr": bfr, "tn": tn, "cp": cp,
                "1481": d1481, "1511": d1511,
                "3111": s3111, "3121": s3121, "3151": s3151,
            }

    return pd.DataFrame(audit_rows), pd.DataFrame(synth_rows)


# =============================================================================
# 7. EXPORT CSV & RAPPORT EXCEL D'AUDIT FORMATÉ
# =============================================================================

def export_excel_report(
    audit_df: pd.DataFrame,
    synth_df: pd.DataFrame,
    dfs: dict[str, pd.DataFrame],
    output_path: Path,
) -> None:
    summary_df = (
        audit_df.groupby("regle", as_index=False)
        .agg(
            nb_tests=("statut", "count"),
            nb_pass=("statut", lambda s: int((s == "PASS").sum())),
            nb_fail=("statut", lambda s: int((s == "FAIL").sum())),
            ecart_max_abs_mad=("ecart_mad", lambda s: float(s.abs().max())),
        )
        .sort_values("regle")
    )
    summary_df["statut_global"] = summary_df["nb_fail"].apply(lambda x: "PASS" if x == 0 else "FAIL")

    sheets: list[tuple[str, pd.DataFrame]] = [
        ("Synthese_Audit", summary_df),
        ("Detail_Audit", audit_df),
        ("Synthese_Financiere", synth_df),
        ("dim_company", dfs["dim_company"]),
        ("bilan_actif", dfs["bilan_actif"]),
        ("bilan_passif", dfs["bilan_passif"]),
        ("cpc", dfs["cpc"]),
        ("esg", dfs["esg"]),
        ("flux_capitaux_annexe", dfs["flux_capitaux_annexe"]),
    ]

    header_fill = PatternFill(fill_type="solid", start_color="1B365D", end_color="1B365D")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    pass_fill = PatternFill(fill_type="solid", start_color="D4EDDA", end_color="D4EDDA")
    fail_fill = PatternFill(fill_type="solid", start_color="F8D7DA", end_color="F8D7DA")
    pass_font = Font(color="155724", bold=True)
    fail_font = Font(color="721C24", bold=True)
    thin = Side(border_style="thin", color="D0D7DE")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for sheet_name, df in sheets:
            df.to_excel(writer, sheet_name=sheet_name, index=False)

    wb = openpyxl.load_workbook(output_path)
    for ws in wb.worksheets:
        ws.views.sheetView[0].showGridLines = True
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

        headers = [cell.value for cell in ws[1]]
        for col_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = cell_border

            # Formatage des valeurs et largeur automatique
            max_len = len(str(col_name or ""))
            name_low = str(col_name or "").lower()
            is_money = any(tok in name_low for tok in ("montant", "_mad", "capex", "emprunt", "remboursement", "dividend", "acompte", "tva_immo", "aug_capital", "subvention", "tolerance"))
            is_int = name_low in ("exercice", "effectif", "ordre_esg", "sens_tfr", "nb_tests", "nb_pass", "nb_fail", "flag_cm_6705")
            is_status = name_low in ("statut", "statut_global")

            for row_idx in range(2, ws.max_row + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.border = cell_border
                if is_status:
                    c.alignment = Alignment(horizontal="center")
                    if c.value == "PASS":
                        c.fill = pass_fill
                        c.font = pass_font
                    elif c.value == "FAIL":
                        c.fill = fail_fill
                        c.font = fail_font
                elif isinstance(c.value, (int, float)):
                    if is_money:
                        c.number_format = "#,##0.00"
                    elif is_int:
                        c.number_format = "0"
                val_str = str(c.value) if c.value is not None else ""
                if len(val_str) > max_len:
                    max_len = len(val_str)

            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 44)

    wb.save(output_path)


def main() -> None:
    RAW_DIR.mkdir(parents=True, exist_ok=True)
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)

    dfs = generate_all_datasets()

    # Vérification stricte de la volumétrie attendue
    expected_counts = {
        "dim_company": 10,
        "bilan_actif": 540,
        "bilan_passif": 540,
        "cpc": 1320,
        "esg": 450,
        "flux_capitaux_annexe": 30,
    }
    for name, expected in expected_counts.items():
        actual = len(dfs[name])
        if actual != expected:
            raise AssertionError(f"{name}: {actual} lignes obtenues au lieu de {expected}")
        out_csv = RAW_DIR / f"{name}.csv"
        dfs[name].to_csv(out_csv, index=False, encoding="utf-8", float_format="%.2f")

    audit_df, synth_df = run_audit(dfs)
    export_excel_report(audit_df, synth_df, dfs, AUDIT_XLSX)

    summary = (
        audit_df.groupby("regle", as_index=False)
        .agg(
            tests=("statut", "count"),
            pass_cnt=("statut", lambda s: int((s == "PASS").sum())),
            fail_cnt=("statut", lambda s: int((s == "FAIL").sum())),
            max_ecart=("ecart_mad", lambda s: float(s.abs().max())),
        )
        .sort_values("regle")
    )

    print("\n=== GÉNÉRATION TERMINÉE — DATA/RAW ===")
    for name, df in dfs.items():
        print(f"  {name}.csv : {len(df)} lignes x {len(df.columns)} colonnes")

    print("\n=== AUDIT INDÉPENDANT VAL01 À VAL11 ===")
    print(summary.to_string(index=False))

    total_fail = int((audit_df["statut"] == "FAIL").sum())
    print(f"\nRapport Excel : {AUDIT_XLSX}")
    print(f"Cas Cotisation minimale (6705) : {int(synth_df['flag_cm_6705'].sum())} / {len(synth_df)}")
    print(f"Total échecs (FAIL) : {total_fail}")

    if total_fail > 0:
        print("\nDÉTAIL DES ÉCHECS :")
        print(audit_df.loc[audit_df["statut"] == "FAIL"].to_string(index=False))
        sys.exit(1)

    print("\nSUCCÈS TOTAL : 100 % des contrôles VAL01 à VAL11 sont PASS.")


if __name__ == "__main__":
    main()