"""
Moroccan SME Financial Performance Analytics
Phase 04 — Chargement déterministe des CSV gelés (data/final/) vers SQL Server Express
Base cible : Moroccan_SME_Performance_DB sur .\SQLEXPRESS
"""

from __future__ import annotations

import csv
import sys
from decimal import Decimal
from pathlib import Path
from typing import Any

import pyodbc


SERVER = r".\SQLEXPRESS"
DATABASE = "Moroccan_SME_Performance_DB"
ROOT_DIR = Path(__file__).resolve().parents[2]
FINAL_DIR = ROOT_DIR / "data" / "final"

EXPECTED_COUNTS = {
    "dim_company": 10,
    "bilan_actif": 540,
    "bilan_passif": 540,
    "cpc": 1320,
    "esg": 450,
    "flux_capitaux_annexe": 30,
}

LOAD_ORDER: list[dict[str, Any]] = [
    {
        "table": "dim_company",
        "cols": ["entreprise_id", "raison_sociale", "secteur", "forme_juridique", "ville", "effectif", "profil_scenario"],
        "ints": {"effectif"},
        "decs": set(),
        "nullables": set(),
    },
    {
        "table": "bilan_actif",
        "cols": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "code_amort_prov", "masse_cgnc", "rubrique_bilan",
            "montant_brut", "amortissements", "provisions", "montant_net",
        ],
        "ints": {"exercice"},
        "decs": {"montant_brut", "amortissements", "provisions", "montant_net"},
        "nullables": {"code_amort_prov"},
    },
    {
        "table": "bilan_passif",
        "cols": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "masse_cgnc", "rubrique_bilan", "montant_net",
        ],
        "ints": {"exercice"},
        "decs": {"montant_net"},
        "nullables": set(),
    },
    {
        "table": "cpc",
        "cols": [
            "entreprise_id", "exercice", "code_compte", "libelle_compte",
            "section_cpc", "nature_flux_esg", "nature_caf", "sens_tfr", "montant_ht",
        ],
        "ints": {"exercice", "sens_tfr"},
        "decs": {"montant_ht"},
        "nullables": set(),
    },
    {
        "table": "esg",
        "cols": [
            "entreprise_id", "exercice", "ordre_esg", "tableau_esg",
            "code_solde", "libelle_solde", "montant_mad",
        ],
        "ints": {"exercice", "ordre_esg"},
        "decs": {"montant_mad"},
        "nullables": set(),
    },
    {
        "table": "flux_capitaux_annexe",
        "cols": [
            "entreprise_id", "exercice", "capex_ht", "nouvelles_subventions_1311",
            "aug_capital", "nouveaux_emprunts_1481", "remboursements_1481",
            "dividendes_verses", "acomptes_is", "tva_immo_differee",
        ],
        "ints": {"exercice"},
        "decs": {
            "capex_ht", "nouvelles_subventions_1311", "aug_capital",
            "nouveaux_emprunts_1481", "remboursements_1481",
            "dividendes_verses", "acomptes_is", "tva_immo_differee",
        },
        "nullables": set(),
    },
]


def pick_odbc_driver() -> str:
    drivers = pyodbc.drivers()
    for preferred in (
        "ODBC Driver 18 for SQL Server",
        "ODBC Driver 17 for SQL Server",
        "SQL Server Native Client 11.0",
        "SQL Server",
    ):
        if preferred in drivers:
            return preferred
    raise RuntimeError(f"Aucun pilote ODBC SQL Server détecté. Pilotes trouvés : {drivers}")


def build_connection_string(driver: str) -> str:
    extra = "Encrypt=yes;TrustServerCertificate=yes;" if "Driver 18" in driver else ""
    return (
        f"DRIVER={{{driver}}};"
        f"SERVER={SERVER};"
        f"DATABASE={DATABASE};"
        f"Trusted_Connection=yes;"
        f"{extra}"
    )


def read_csv_rows(spec: dict[str, Any]) -> list[tuple[Any, ...]]:
    path = FINAL_DIR / f"{spec['table']}.csv"
    if not path.exists():
        raise FileNotFoundError(f"Fichier gelé introuvable : {path}")

    rows: list[tuple[Any, ...]] = []
    with path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if reader.fieldnames != spec["cols"]:
            raise ValueError(
                f"[{spec['table']}] colonnes CSV inattendues.\n"
                f"  Attendu : {spec['cols']}\n"
                f"  Obtenu  : {reader.fieldnames}"
            )
        for rec in reader:
            vals: list[Any] = []
            for col in spec["cols"]:
                raw = rec[col]
                if raw is None or raw.strip() == "":
                    if col in spec["nullables"]:
                        vals.append(None)
                    else:
                        raise ValueError(f"[{spec['table']}.{col}] valeur vide non autorisée.")
                elif col in spec["ints"]:
                    vals.append(int(raw.strip()))
                elif col in spec["decs"]:
                    vals.append(Decimal(raw.strip()))
                else:
                    vals.append(raw.strip())
            rows.append(tuple(vals))
    return rows


def main() -> None:
    driver = pick_odbc_driver()
    print(f"Pilote ODBC sélectionné : {driver}")
    print(f"Cible SQL Server        : {SERVER} -> {DATABASE}")

    conn = pyodbc.connect(build_connection_string(driver), autocommit=False)
    cursor = conn.cursor()

    try:
        # Recharge idempotente (suppression enfants -> parent)
        for table in ("flux_capitaux_annexe", "esg", "cpc", "bilan_passif", "bilan_actif", "dim_company"):
            cursor.execute(f"DELETE FROM dbo.{table};")

        for spec in LOAD_ORDER:
            table = spec["table"]
            cols = spec["cols"]
            data_rows = read_csv_rows(spec)
            placeholders = ", ".join(["?"] * len(cols))
            col_list = ", ".join(cols)
            sql = f"INSERT INTO dbo.{table} ({col_list}) VALUES ({placeholders});"
            cursor.executemany(sql, data_rows)

        conn.commit()
    except Exception:
        conn.rollback()
        raise

    print("\n=== CONTRÔLE POST-CHARGEMENT (SQL SERVER) ===")
    all_ok = True
    for table, expected in EXPECTED_COUNTS.items():
        actual = int(cursor.execute(f"SELECT COUNT(*) FROM dbo.{table};").fetchval())
        status = "PASS" if actual == expected else "FAIL"
        if status == "FAIL":
            all_ok = False
        print(f"  dbo.{table:<22} : {actual:>4} / {expected:<4} [{status}]")

    dim_year_cnt = int(cursor.execute("SELECT COUNT(*) FROM dbo.dim_year;").fetchval())
    print(f"  dbo.{'dim_year':<22} : {dim_year_cnt:>4} / 3    [{'PASS' if dim_year_cnt == 3 else 'FAIL'}]")

    # Vérification rapide VAL01 (Actif - Passif) directement dans SQL Server
    val01_max_err = cursor.execute("""
        WITH a AS (
            SELECT entreprise_id, exercice, SUM(montant_net) AS total_actif
            FROM dbo.bilan_actif
            GROUP BY entreprise_id, exercice
        ),
        p AS (
            SELECT entreprise_id, exercice, SUM(montant_net) AS total_passif
            FROM dbo.bilan_passif
            GROUP BY entreprise_id, exercice
        )
        SELECT MAX(ABS(a.total_actif - p.total_passif))
        FROM a
        INNER JOIN p ON a.entreprise_id = p.entreprise_id AND a.exercice = p.exercice;
    """).fetchval()

    print(f"\n  Contrôle SQL VAL01 (MAX |Actif - Passif|) : {val01_max_err} MAD")

    cursor.close()
    conn.close()

    if not all_ok or dim_year_cnt != 3 or (val01_max_err is None) or (Decimal(str(val01_max_err)) != Decimal("0.00")):
        print("\nÉCHEC : écart détecté après chargement SQL Server.")
        sys.exit(1)

    print("\nSUCCÈS TOTAL : les 6 tables CSV sont chargées et équilibrées dans Moroccan_SME_Performance_DB.")


if __name__ == "__main__":
    main()