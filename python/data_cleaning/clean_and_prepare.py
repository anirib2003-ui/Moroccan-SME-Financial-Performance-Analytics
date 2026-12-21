"""
Moroccan SME Financial Performance Analytics
Phase 03 (1/2) — Nettoyage, standardisation des types et staging vers data/processed/.
"""

from __future__ import annotations

from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path
from typing import Any

import pandas as pd


CENT = Decimal("0.01")
ROOT_DIR = Path(__file__).resolve().parents[2]
RAW_DIR = ROOT_DIR / "data" / "raw"
PROCESSED_DIR = ROOT_DIR / "data" / "processed"

TABLE_SPECS: dict[str, dict[str, Any]] = {
    "dim_company": {
        "columns": [
            "entreprise_id", "raison_sociale", "secteur",
            "forme_juridique", "ville", "effectif", "profil_scenario",
        ],
        "pk": ["entreprise_id"],
        "int_cols": ["effectif"],
        "dec_cols": [],
        "nullable_str_cols": [],
    },
    "bilan_actif": {
        "columns": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "code_amort_prov", "masse_cgnc", "rubrique_bilan",
            "montant_brut", "amortissements", "provisions", "montant_net",
        ],
        "pk": ["entreprise_id", "exercice", "code_compte"],
        "int_cols": ["exercice"],
        "dec_cols": ["montant_brut", "amortissements", "provisions", "montant_net"],
        "nullable_str_cols": ["code_amort_prov"],
    },
    "bilan_passif": {
        "columns": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "masse_cgnc", "rubrique_bilan", "montant_net",
        ],
        "pk": ["entreprise_id", "exercice", "code_compte"],
        "int_cols": ["exercice"],
        "dec_cols": ["montant_net"],
        "nullable_str_cols": [],
    },
    "cpc": {
        "columns": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "section_cpc", "nature_flux_esg", "nature_caf", "sens_tfr", "montant_ht",
        ],
        "pk": ["entreprise_id", "exercice", "code_compte"],
        "int_cols": ["exercice", "sens_tfr"],
        "dec_cols": ["montant_ht"],
        "nullable_str_cols": [],
    },
    "esg": {
        "columns": [
            "entreprise_id", "exercice", "ordre_esg", "tableau_esg",
            "code_solde", "libelle_solde", "montant_mad",
        ],
        "pk": ["entreprise_id", "exercice", "code_solde"],
        "int_cols": ["exercice", "ordre_esg"],
        "dec_cols": ["montant_mad"],
        "nullable_str_cols": [],
    },
    "flux_capitaux_annexe": {
        "columns": [
            "entreprise_id", "exercice", "capex_ht", "nouvelles_subventions_1311",
            "aug_capital", "nouveaux_emprunts_1481", "remboursements_1481",
            "dividendes_verses", "acomptes_is", "tva_immo_differee",
        ],
        "pk": ["entreprise_id", "exercice"],
        "int_cols": ["exercice"],
        "dec_cols": [
            "capex_ht", "nouvelles_subventions_1311", "aug_capital",
            "nouveaux_emprunts_1481", "remboursements_1481",
            "dividendes_verses", "acomptes_is", "tva_immo_differee",
        ],
        "nullable_str_cols": [],
    },
}


def strip_str_cell(value: Any) -> Any:
    if isinstance(value, str):
        cleaned = value.strip()
        return cleaned if cleaned != "" else pd.NA
    return value


def parse_exact_int(value: Any, table: str, col: str) -> int:
    if pd.isna(value):
        raise ValueError(f"[{table}.{col}] valeur entière manquante")
    text = str(value).strip()
    try:
        d = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"[{table}.{col}] entier invalide : {text!r}") from exc
    if d != d.to_integral_value():
        raise ValueError(f"[{table}.{col}] valeur non entière : {text!r}")
    return int(d)


def parse_exact_money_str(value: Any, table: str, col: str) -> str:
    if pd.isna(value):
        raise ValueError(f"[{table}.{col}] montant manquant")
    text = str(value).strip().replace(" ", "")
    try:
        d = Decimal(text)
    except InvalidOperation as exc:
        raise ValueError(f"[{table}.{col}] montant invalide : {text!r}") from exc
    if not d.is_finite():
        raise ValueError(f"[{table}.{col}] montant non fini : {text!r}")
    q = d.quantize(CENT, rounding=ROUND_HALF_UP)
    if d != q:
        raise ValueError(f"[{table}.{col}] plus de 2 décimales détectées : {text!r}")
    return f"{q:.2f}"


def clean_table(name: str, spec: dict[str, Any]) -> dict[str, Any]:
    raw_path = RAW_DIR / f"{name}.csv"
    if not raw_path.exists():
        raise FileNotFoundError(f"Fichier introuvable : {raw_path}")

    # Lecture intégrale en texte pour éviter toute altération des codes ou décimales
    df = pd.read_csv(raw_path, dtype=str, keep_default_na=True, encoding="utf-8")
    df.columns = [c.strip() for c in df.columns]

    expected_cols = spec["columns"]
    if list(df.columns) != expected_cols:
        raise ValueError(
            f"[{name}] schéma inattendu.\n"
            f"  Attendu : {expected_cols}\n"
            f"  Obtenu  : {list(df.columns)}"
        )

    raw_rows = len(df)

    # Nettoyage des espaces sur toutes les colonnes texte
    for col in expected_cols:
        df[col] = df[col].map(strip_str_cell)

    # Suppression éventuelle des doublons stricts
    df = df.drop_duplicates().copy()
    dedup_removed = raw_rows - len(df)

    # Validation & standardisation des colonnes entières
    for col in spec["int_cols"]:
        df[col] = df[col].map(lambda v, t=name, c=col: parse_exact_int(v, t, c)).astype("int64")

    # Validation & standardisation exacte des montants (2 décimales)
    for col in spec["dec_cols"]:
        df[col] = df[col].map(lambda v, t=name, c=col: parse_exact_money_str(v, t, c))

    # Tri déterministe par clé métier (ordre ESG conservé pour esg.csv)
    sort_cols = ["entreprise_id", "exercice", "ordre_esg"] if name == "esg" else spec["pk"]
    df = df.sort_values(sort_cols, kind="mergesort").reset_index(drop=True)

    # Export propre vers data/processed/
    out_path = PROCESSED_DIR / f"{name}.csv"
    df.to_csv(out_path, index=False, encoding="utf-8")

    # Comptage des nulls résiduels
    total_nulls = int(df.isna().sum().sum())
    allowed_nulls = int(df[spec["nullable_str_cols"]].isna().sum().sum()) if spec["nullable_str_cols"] else 0

    return {
        "table": name,
        "lignes_brutes": raw_rows,
        "lignes_clean": len(df),
        "doublons_retires": dedup_removed,
        "nulls_autorises": allowed_nulls,
        "nulls_autres": total_nulls - allowed_nulls,
    }


def main() -> None:
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    summary_rows: list[dict[str, Any]] = []

    for name, spec in TABLE_SPECS.items():
        summary_rows.append(clean_table(name, spec))

    summary_df = pd.DataFrame(summary_rows)
    print("\n=== PHASE 03 (1/2) — NETTOYAGE & STAGING VERS DATA/PROCESSED ===")
    print(summary_df.to_string(index=False))

    unexpected_nulls = int(summary_df["nulls_autres"].sum())
    if unexpected_nulls > 0:
        raise RuntimeError(f"Échec nettoyage : {unexpected_nulls} valeurs nulles non autorisées.")

    print("\nOK : 6 CSV nettoyés et standardisés dans data/processed/.")


if __name__ == "__main__":
    main()