"""
Moroccan SME Financial Performance Analytics
Phase 03 (2/2) — Validation qualité indépendante (DQ01–DQ08, ESG_REC, VAL01–VAL11)
et gel des 6 fichiers CSV validés dans data/final/.

Sorties :
  - reports/phase03_quality_audit_report.xlsx
  - data/processed/phase03_frozen_manifest.json (si 0 FAIL)
  - data/final/*.csv                            (si 0 FAIL uniquement)
"""

from __future__ import annotations

import hashlib
import json
import shutil
import sys
from datetime import datetime, timezone
from decimal import Decimal
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd


ZERO = Decimal("0.00")
TOL_ACCT = Decimal("0.01")
TOL_TVA = Decimal("0.05")
YEARS = (2023, 2024, 2025)

ROOT_DIR = Path(__file__).resolve().parents[2]
PROCESSED_DIR = ROOT_DIR / "data" / "processed"
FINAL_DIR = ROOT_DIR / "data" / "final"
REPORTS_DIR = ROOT_DIR / "reports"
REPORT_XLSX = REPORTS_DIR / "phase03_quality_audit_report.xlsx"
MANIFEST_JSON = PROCESSED_DIR / "phase03_frozen_manifest.json"

EXPECTED_SCHEMAS: dict[str, list[str]] = {
    "dim_company": [
        "entreprise_id", "raison_sociale", "secteur",
        "forme_juridique", "ville", "effectif", "profil_scenario",
    ],
    "bilan_actif": [
        "entreprise_id", "exercice", "code_compte", "libelle_compte",
        "code_amort_prov", "masse_cgnc", "rubrique_bilan",
        "montant_brut", "amortissements", "provisions", "montant_net",
    ],
    "bilan_passif": [
        "entreprise_id", "exercice", "code_compte", "libelle_compte",
        "masse_cgnc", "rubrique_bilan", "montant_net",
    ],
    "cpc": [
        "entreprise_id", "exercice", "code_compte", "libelle_compte",
        "section_cpc", "nature_flux_esg", "nature_caf", "sens_tfr", "montant_ht",
    ],
    "esg": [
        "entreprise_id", "exercice", "ordre_esg", "tableau_esg",
        "code_solde", "libelle_solde", "montant_mad",
    ],
    "flux_capitaux_annexe": [
        "entreprise_id", "exercice", "capex_ht", "nouvelles_subventions_1311",
        "aug_capital", "nouveaux_emprunts_1481", "remboursements_1481",
        "dividendes_verses", "acomptes_is", "tva_immo_differee",
    ],
}

EXPECTED_COUNTS = {
    "dim_company": 10,
    "bilan_actif": 540,
    "bilan_passif": 540,
    "cpc": 1320,
    "esg": 450,
    "flux_capitaux_annexe": 30,
}

PRIMARY_KEYS = {
    "dim_company": ["entreprise_id"],
    "bilan_actif": ["entreprise_id", "exercice", "code_compte"],
    "bilan_passif": ["entreprise_id", "exercice", "code_compte"],
    "cpc": ["entreprise_id", "exercice", "code_compte"],
    "esg": ["entreprise_id", "exercice", "code_solde"],
    "flux_capitaux_annexe": ["entreprise_id", "exercice"],
}

MONEY_COLS = {
    "bilan_actif": ["montant_brut", "amortissements", "provisions", "montant_net"],
    "bilan_passif": ["montant_net"],
    "cpc": ["montant_ht"],
    "esg": ["montant_mad"],
    "flux_capitaux_annexe": [
        "capex_ht", "nouvelles_subventions_1311", "aug_capital",
        "nouveaux_emprunts_1481", "remboursements_1481",
        "dividendes_verses", "acomptes_is", "tva_immo_differee",
    ],
}

NO_AMORT_PROV_ACCOUNTS = {"2486", "3455", "3453", "3491", "5141", "5161"}
SIGNED_PASSIF = {"1161", "1191"}
SIGNED_CPC = {"7132", "6114", "61241"}

ACTIF_MASSE_MAP = {
    "2111": "M2", "2220": "M2", "2313": "M2", "2321": "M2",
    "2332": "M2", "2340": "M2", "2355": "M2", "2486": "M2",
    "3111": "M3", "3121": "M3", "3151": "M3", "3421": "M3",
    "3455": "M3", "3453": "M3", "3491": "M3", "3506": "M3",
    "5141": "M5", "5161": "M5",
}

PASSIF_MASSE_MAP = {
    "1111": "M1", "1140": "M1", "1152": "M1", "1161": "M1",
    "1191": "M1", "1311": "M1", "1481": "M1", "1511": "M1",
    "4411": "M4", "4432": "M4", "4441": "M4", "4453": "M4",
    "4455": "M4", "4452": "M4", "4491": "M4", "4501": "M4",
    "5520": "M5", "5541": "M5",
}


def d(value: Any) -> Decimal:
    return Decimal(str(value).strip())


def sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def load_processed_tables() -> dict[str, pd.DataFrame]:
    dfs: dict[str, pd.DataFrame] = {}
    for name in EXPECTED_SCHEMAS:
        path = PROCESSED_DIR / f"{name}.csv"
        if not path.exists():
            raise FileNotFoundError(f"Fichier staging manquant : {path}. Lancez clean_and_prepare.py d'abord.")
        dfs[name] = pd.read_csv(path, dtype=str, keep_default_na=True, encoding="utf-8")
    return dfs


def run_dq_checks(dfs: dict[str, pd.DataFrame]) -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []

    def add(code: str, table: str, controle: str, ok: bool, detail: str = "") -> None:
        rows.append({
            "regle": code,
            "table": table,
            "controle": controle,
            "statut": "PASS" if ok else "FAIL",
            "detail": detail,
        })

    # DQ01 — Schéma exact et ordre des colonnes
    for name, expected_cols in EXPECTED_SCHEMAS.items():
        actual_cols = list(dfs[name].columns)
        add("DQ01", name, "Schéma et ordre des colonnes", actual_cols == expected_cols, f"{len(actual_cols)} colonnes")

    # DQ02 — Volumétrie exacte
    for name, expected_n in EXPECTED_COUNTS.items():
        actual_n = len(dfs[name])
        add("DQ02", name, f"Nombre de lignes = {expected_n}", actual_n == expected_n, f"obtenu={actual_n}")

    # DQ03 — Unicité des clés primaires
    for name, pk_cols in PRIMARY_KEYS.items():
        dups = int(dfs[name].duplicated(subset=pk_cols).sum())
        add("DQ03", name, f"Unicité PK ({', '.join(pk_cols)})", dups == 0, f"doublons={dups}")

    # DQ04 — Intégrité référentielle FK & exercices autorisés
    valid_ids = set(dfs["dim_company"]["entreprise_id"])
    valid_years = {str(y) for y in YEARS}
    for name in ("bilan_actif", "bilan_passif", "cpc", "esg", "flux_capitaux_annexe"):
        df = dfs[name]
        bad_fk = int((~df["entreprise_id"].isin(valid_ids)).sum())
        bad_yr = int((~df["exercice"].isin(valid_years)).sum())
        add("DQ04", name, "FK entreprise_id & exercice in {2023..2025}", bad_fk == 0 and bad_yr == 0, f"bad_fk={bad_fk}, bad_yr={bad_yr}")

    # DQ05 — Valeurs nulles autorisées uniquement sur code_amort_prov (6 comptes)
    for name, df in dfs.items():
        if name == "bilan_actif":
            other_cols = [c for c in df.columns if c != "code_amort_prov"]
            other_nulls = int(df[other_cols].isna().sum().sum())
            is_null_ap = df["code_amort_prov"].isna()
            should_be_null = df["code_compte"].isin(NO_AMORT_PROV_ACCOUNTS)
            bad_ap = int((is_null_ap != should_be_null).sum())
            add("DQ05", name, "Nulls autorisés uniquement sur 6 comptes code_amort_prov", other_nulls == 0 and bad_ap == 0, f"other_nulls={other_nulls}, bad_ap={bad_ap}")
        else:
            nulls = int(df.isna().sum().sum())
            add("DQ05", name, "Zéro valeur nulle", nulls == 0, f"nulls={nulls}")

    # DQ06 — Domaines, masses CGNC et signes comptables
    dim = dfs["dim_company"]
    bad_sec = int((~dim["secteur"].isin({"Commerce", "Industrie", "Services"})).sum())
    bad_fj = int((~dim["forme_juridique"].isin({"SARL", "SA"})).sum())
    bad_eff = int((dim["effectif"].map(int) <= 0).sum())
    add("DQ06", "dim_company", "Domaines secteur, forme_juridique, effectif > 0", bad_sec + bad_fj + bad_eff == 0, f"sec={bad_sec}, fj={bad_fj}, eff={bad_eff}")

    ba = dfs["bilan_actif"]
    bad_m_a = sum(1 for _, r in ba.iterrows() if ACTIF_MASSE_MAP.get(r["code_compte"]) != r["masse_cgnc"])
    bad_neg_a = sum(
        1 for _, r in ba.iterrows()
        if any(d(r[c]) < ZERO for c in ("montant_brut", "amortissements", "provisions", "montant_net"))
    )
    add("DQ06", "bilan_actif", "Masses M2/M3/M5 & montants >= 0", bad_m_a + bad_neg_a == 0, f"bad_masse={bad_m_a}, bad_neg={bad_neg_a}")

    bp = dfs["bilan_passif"]
    bad_m_p = sum(1 for _, r in bp.iterrows() if PASSIF_MASSE_MAP.get(r["code_compte"]) != r["masse_cgnc"])
    bad_neg_p = sum(
        1 for _, r in bp.iterrows()
        if r["code_compte"] not in SIGNED_PASSIF and d(r["montant_net"]) < ZERO
    )
    add("DQ06", "bilan_passif", "Masses M1/M4/M5 & signes CGNC", bad_m_p + bad_neg_p == 0, f"bad_masse={bad_m_p}, bad_neg={bad_neg_p}")

    cpc = dfs["cpc"]
    bad_sens = sum(
        1 for _, r in cpc.iterrows()
        if (r["code_compte"].startswith("7") and r["sens_tfr"] != "1")
        or (r["code_compte"].startswith("6") and r["sens_tfr"] != "-1")
    )
    bad_neg_c = sum(
        1 for _, r in cpc.iterrows()
        if r["code_compte"] not in SIGNED_CPC and d(r["montant_ht"]) < ZERO
    )
    add("DQ06", "cpc", "sens_tfr (+1/-1) & signes comptes CPC", bad_sens + bad_neg_c == 0, f"bad_sens={bad_sens}, bad_neg={bad_neg_c}")

    esg = dfs["esg"]
    bad_tab = int((~esg["tableau_esg"].isin({"TFR", "CAF"})).sum())
    bad_ord = int((~esg["ordre_esg"].map(int).between(1, 15)).sum())
    add("DQ06", "esg", "tableau_esg in {TFR, CAF} & ordre 1..15", bad_tab + bad_ord == 0, f"bad_tab={bad_tab}, bad_ord={bad_ord}")

    flux = dfs["flux_capitaux_annexe"]
    bad_neg_f = sum(
        1 for _, r in flux.iterrows()
        if any(d(r[c]) < ZERO for c in MONEY_COLS["flux_capitaux_annexe"])
    )
    bad_tva_immo = sum(
        1 for _, r in flux.iterrows()
        if (r["entreprise_id"] == "SME006" and r["exercice"] == "2024" and d(r["tva_immo_differee"]) != Decimal("300000.00"))
        or (not (r["entreprise_id"] == "SME006" and r["exercice"] == "2024") and d(r["tva_immo_differee"]) != ZERO)
    )
    add("DQ06", "flux_capitaux_annexe", "Montants >= 0 & tva_immo_differee SME006 2024", bad_neg_f + bad_tva_immo == 0, f"bad_neg={bad_neg_f}, bad_tva={bad_tva_immo}")

    # DQ07 — Précision décimale exacte (<= 2 décimales) et valeurs finies
    for name, cols in MONEY_COLS.items():
        df = dfs[name]
        bad_prec = 0
        for col in cols:
            for val in df[col]:
                dec = d(val)
                if not dec.is_finite() or dec.as_tuple().exponent < -2:
                    bad_prec += 1
        add("DQ07", name, "Précision monétaire exacte (<= 2 décimales)", bad_prec == 0, f"anomalies={bad_prec}")

    # DQ08 — Cohérence sectorielle (stocks & comptes de chiffre d'affaires)
    sec_map = dict(zip(dim["entreprise_id"], dim["secteur"]))
    ba_err = 0
    cpc_err = 0
    for _, r in ba.iterrows():
        sec = sec_map[r["entreprise_id"]]
        code = r["code_compte"]
        brut = d(r["montant_brut"])
        if sec == "Commerce" and code in ("3121", "3151") and brut != ZERO:
            ba_err += 1
        elif sec == "Industrie" and code == "3111" and brut != ZERO:
            ba_err += 1
        elif sec == "Services" and code in ("3111", "3121", "3151") and brut != ZERO:
            ba_err += 1

    for _, r in cpc.iterrows():
        sec = sec_map[r["entreprise_id"]]
        code = r["code_compte"]
        amt = d(r["montant_ht"])
        if sec == "Commerce" and code in ("7121", "7124") and amt != ZERO:
            cpc_err += 1
        elif sec == "Industrie" and code in ("7111", "7124") and amt != ZERO:
            cpc_err += 1
        elif sec == "Services" and code in ("7111", "7121") and amt != ZERO:
            cpc_err += 1

    add("DQ08", "bilan_actif / cpc", "Cohérence sectorielle stocks & CA", ba_err + cpc_err == 0, f"ba_err={ba_err}, cpc_err={cpc_err}")

    # ESG_REC — Recalcul indépendant intégral des 450 soldes ESG
    cpc_idx: dict[tuple[str, str, str], Decimal] = {
        (r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["montant_ht"])
        for _, r in cpc.iterrows()
    }
    div_idx: dict[tuple[str, str], Decimal] = {
        (r["entreprise_id"], r["exercice"]): d(r["dividendes_verses"])
        for _, r in flux.iterrows()
    }
    esg_idx: dict[tuple[str, str, str], Decimal] = {
        (r["entreprise_id"], r["exercice"], r["code_solde"]): d(r["montant_mad"])
        for _, r in esg.iterrows()
    }

    max_esg_err = ZERO
    for eid in dim["entreprise_id"]:
        for yr_int in YEARS:
            yr = str(yr_int)
            c = lambda code: cpc_idx[(eid, yr, code)]
            esg01 = c("7111") - (c("6111") + c("6114"))
            esg02 = (c("7121") + c("7124")) + c("7132")
            esg03 = (c("6121") + c("61241") + c("6125") + c("6126")) + sum(
                (c(x) for x in ("6131", "6133", "6134", "6136", "6142", "6144", "6145", "6147")), ZERO
            )
            esg04 = esg01 + esg02 - esg03
            esg05 = esg04 + c("7161") - c("6161") - (c("6171") + c("6174"))
            esg06 = esg05 + (c("7188") + c("71955") + c("7196")) - (
                c("6182") + c("6191") + c("6192") + c("6193") + c("61955") + c("6196")
            )
            esg07 = (c("7381") + c("7331")) - (c("6311") + c("6331") + c("6394"))
            esg08 = esg06 + esg07
            esg09 = (c("7513") + c("7577") + c("7588")) - (c("6513") + c("6583") + c("65955"))
            esg10 = esg08 + esg09
            esg11 = esg10 - (c("6701") + c("6705"))
            caf01 = esg11 + (c("6191") + c("6192") + c("6193") + c("61955") + c("65955")) - c("71955") - c("7577") - c("7513") + c("6513")
            caf02 = esg05 + c("7188") - c("6182") + c("7196") - c("6196") + c("7381") + c("7331") - c("6311") - c("6331") - c("6394") + c("7588") - c("6583") - (c("6701") + c("6705"))
            caf03 = div_idx[(eid, yr)]
            caf04 = caf01 - caf03

            expected = {
                "ESG01": esg01, "ESG02": esg02, "ESG03": esg03, "ESG04": esg04,
                "ESG05": esg05, "ESG06": esg06, "ESG07": esg07, "ESG08": esg08,
                "ESG09": esg09, "ESG10": esg10, "ESG11": esg11,
                "CAF01": caf01, "CAF02": caf02, "CAF03": caf03, "CAF04": caf04,
            }
            for code_s, val_exp in expected.items():
                err = abs(esg_idx[(eid, yr, code_s)] - val_exp)
                if err > max_esg_err:
                    max_esg_err = err

    add("ESG_REC", "esg", "Recalcul intégral 450 soldes depuis cpc + flux", max_esg_err <= TOL_ACCT, f"max_ecart={max_esg_err:.2f} MAD")
    return rows


def run_val_checks(dfs: dict[str, pd.DataFrame]) -> list[dict[str, Any]]:
    dim = dfs["dim_company"]
    ba = dfs["bilan_actif"]
    bp = dfs["bilan_passif"]
    cpc = dfs["cpc"]
    esg = dfs["esg"]
    flux = dfs["flux_capitaux_annexe"]

    a_brut = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["montant_brut"]) for _, r in ba.iterrows()}
    a_amort = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["amortissements"]) for _, r in ba.iterrows()}
    a_prov = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["provisions"]) for _, r in ba.iterrows()}
    a_net = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["montant_net"]) for _, r in ba.iterrows()}
    p_net = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["montant_net"]) for _, r in bp.iterrows()}
    c_ht = {(r["entreprise_id"], r["exercice"], r["code_compte"]): d(r["montant_ht"]) for _, r in cpc.iterrows()}
    e_mad = {(r["entreprise_id"], r["exercice"], r["code_solde"]): d(r["montant_mad"]) for _, r in esg.iterrows()}
    f_row = {(r["entreprise_id"], r["exercice"]): r for _, r in flux.iterrows()}

    val_rows: list[dict[str, Any]] = []

    def add(code: str, lib: str, eid: str, yr: int, ecart: Decimal, tol: Decimal, ok: bool, note: str = "") -> None:
        val_rows.append({
            "regle": code,
            "controle": lib,
            "entreprise_id": eid,
            "exercice": yr,
            "ecart_mad": float(ecart),
            "tolerance_mad": float(tol),
            "statut": "PASS" if ok else "FAIL",
            "commentaire": note,
        })

    for eid in dim["entreprise_id"]:
        prev: dict[str, Decimal] | None = None
        for yr_int in YEARS:
            yr = str(yr_int)

            m2 = sum((a_net[(eid, yr, k)] for k, m in ACTIF_MASSE_MAP.items() if m == "M2"), ZERO)
            m3 = sum((a_net[(eid, yr, k)] for k, m in ACTIF_MASSE_MAP.items() if m == "M3"), ZERO)
            m5a = sum((a_net[(eid, yr, k)] for k, m in ACTIF_MASSE_MAP.items() if m == "M5"), ZERO)
            m1 = sum((p_net[(eid, yr, k)] for k, m in PASSIF_MASSE_MAP.items() if m == "M1"), ZERO)
            m4 = sum((p_net[(eid, yr, k)] for k, m in PASSIF_MASSE_MAP.items() if m == "M4"), ZERO)
            m5p = sum((p_net[(eid, yr, k)] for k, m in PASSIF_MASSE_MAP.items() if m == "M5"), ZERO)

            cp = sum((p_net[(eid, yr, k)] for k in ("1111", "1140", "1152", "1161", "1191")), ZERO)
            d1481 = p_net[(eid, yr, "1481")]
            d1511 = p_net[(eid, yr, "1511")]
            frng = m1 - m2
            bfr = m3 - m4
            tn = m5a - m5p

            cpc_sub = cpc.loc[(cpc["entreprise_id"] == eid) & (cpc["exercice"] == yr)]
            rn_cpc = sum((d(r["montant_ht"]) * int(r["sens_tfr"]) for _, r in cpc_sub.iterrows()), ZERO)
            esg11 = e_mad[(eid, yr, "ESG11")]
            caf01 = e_mad[(eid, yr, "CAF01")]
            caf02 = e_mad[(eid, yr, "CAF02")]
            fr = f_row[(eid, yr)]

            # VAL01
            ec1 = (m2 + m3 + m5a) - (m1 + m4 + m5p)
            add("VAL01", "Équilibre Bilan (Actif - Passif)", eid, yr_int, ec1, TOL_ACCT, abs(ec1) <= TOL_ACCT)

            # VAL02
            ec2 = max(abs(rn_cpc - esg11), abs(esg11 - p_net[(eid, yr, "1191")]))
            add("VAL02", "Unicité RN (CPC = ESG11 = 1191)", eid, yr_int, ec2, TOL_ACCT, ec2 <= TOL_ACCT)

            # VAL03
            line_err = max(
                abs(a_net[(eid, yr, k)] - (a_brut[(eid, yr, k)] - a_amort[(eid, yr, k)] - a_prov[(eid, yr, k)]))
                for k in ACTIF_MASSE_MAP
            )
            if prev is None:
                add("VAL03", "Actif Net = Brut - Amort - Prov", eid, yr_int, line_err, TOL_ACCT, line_err <= TOL_ACCT)
            else:
                dot_am = c_ht[(eid, yr, "6191")] + c_ht[(eid, yr, "6192")] + c_ht[(eid, yr, "6193")]
                ec3_d = (m2 - prev["m2"]) - (d(fr["capex_ht"]) - c_ht[(eid, yr, "6513")] - dot_am)
                ec3 = max(line_err, abs(ec3_d))
                add("VAL03", "Net=Brut-Amort-Prov & ΔImmo_Net", eid, yr_int, ec3, TOL_ACCT, ec3 <= TOL_ACCT)

            # VAL08
            ec8 = (frng - bfr) - tn
            add("VAL08", "FRNG - BFR = TA - TP (TN)", eid, yr_int, ec8, TOL_ACCT, abs(ec8) <= TOL_ACCT)

            # VAL09
            ec9 = caf01 - caf02
            add("VAL09", "CAF01 (additive) = CAF02 (soustractive)", eid, yr_int, ec9, TOL_ACCT, abs(ec9) <= TOL_ACCT)

            # VAL11
            is_6701 = c_ht[(eid, yr, "6701")]
            cm_6705 = c_ht[(eid, yr, "6705")]
            is_tot = is_6701 + cm_6705
            ec_tva_f = abs(p_net[(eid, yr, "4455")] - a_brut[(eid, yr, "3421")] / Decimal("6"))
            ec_tva_r = abs(a_net[(eid, yr, "3455")] - (p_net[(eid, yr, "4411")] / Decimal("6") + d(fr["tva_immo_differee"])))
            ec_is_comp = abs((p_net[(eid, yr, "4453")] - a_net[(eid, yr, "3453")]) - (is_tot - d(fr["acomptes_is"])))
            ok11 = (
                (is_6701 == ZERO or cm_6705 == ZERO)
                and is_tot >= Decimal("3000.00")
                and ec_tva_f <= TOL_TVA
                and ec_tva_r <= TOL_TVA
                and ec_is_comp <= TOL_ACCT
            )
            ec11 = max(ec_tva_f, ec_tva_r, ec_is_comp)
            add("VAL11", "Cohérence IS / CM / TVA / Acomptes", eid, yr_int, ec11, TOL_TVA, ok11, f"6701={is_6701}, 6705={cm_6705}")

            # Inter-exercices (2024 et 2025)
            s3111 = a_brut[(eid, yr, "3111")]
            s3121 = a_brut[(eid, yr, "3121")]
            s3151 = a_brut[(eid, yr, "3151")]
            if prev is not None:
                ec4 = max(
                    abs((s3111 - prev["3111"]) + c_ht[(eid, yr, "6114")]),
                    abs((s3121 - prev["3121"]) + c_ht[(eid, yr, "61241")]),
                    abs((s3151 - prev["3151"]) - c_ht[(eid, yr, "7132")]),
                )
                add("VAL04", "ΔStocks Brut = Variations CPC", eid, yr_int, ec4, TOL_ACCT, ec4 <= TOL_ACCT)

                ec5 = (d1511 - prev["1511"]) - (c_ht[(eid, yr, "61955")] + c_ht[(eid, yr, "65955")] - c_ht[(eid, yr, "71955")])
                add("VAL05", "Δ1511 = Dot. durables - Reprises", eid, yr_int, ec5, TOL_ACCT, abs(ec5) <= TOL_ACCT)

                div_t = d(fr["dividendes_verses"])
                aug_cap = d(fr["aug_capital"])
                ec6 = (cp - prev["cp"]) - (esg11 - div_t + aug_cap)
                add("VAL06", "ΔCP = RN - Dividendes + Aug. Capital", eid, yr_int, ec6, TOL_ACCT, abs(ec6) <= TOL_ACCT)

                ec7 = (d1481 - prev["1481"]) - (d(fr["nouveaux_emprunts_1481"]) - d(fr["remboursements_1481"]))
                add("VAL07", "Δ1481 = Nouv. emprunts - Remb.", eid, yr_int, ec7, TOL_ACCT, abs(ec7) <= TOL_ACCT)

                cfo = caf01 - (bfr - prev["bfr"])
                cfi = c_ht[(eid, yr, "7513")] - d(fr["capex_ht"])
                cff = aug_cap + d(fr["nouvelles_subventions_1311"]) + (d1481 - prev["1481"]) - div_t
                ec10 = (tn - prev["tn"]) - (cfo + cfi + cff)
                add("VAL10", "ΔTN = CFO + CFI + CFF", eid, yr_int, ec10, TOL_ACCT, abs(ec10) <= TOL_ACCT)

            prev = {
                "m2": m2, "bfr": bfr, "tn": tn, "cp": cp,
                "1481": d1481, "1511": d1511,
                "3111": s3111, "3121": s3121, "3151": s3151,
            }

    return val_rows


def export_excel(
    dq_df: pd.DataFrame,
    val_df: pd.DataFrame,
    manifest_df: pd.DataFrame,
    output_path: Path,
) -> None:
    val_summary = (
        val_df.groupby("regle", as_index=False)
        .agg(
            nb_tests=("statut", "count"),
            nb_pass=("statut", lambda s: int((s == "PASS").sum())),
            nb_fail=("statut", lambda s: int((s == "FAIL").sum())),
            ecart_max_abs_mad=("ecart_mad", lambda s: float(s.abs().max())),
        )
        .sort_values("regle")
    )
    val_summary["statut_global"] = val_summary["nb_fail"].map(lambda x: "PASS" if x == 0 else "FAIL")

    dq_fail = int((dq_df["statut"] == "FAIL").sum())
    val_fail = int((val_df["statut"] == "FAIL").sum())
    resume_df = pd.DataFrame([
        {"bloc": "DQ01–DQ08 + ESG_REC", "nb_tests": len(dq_df), "nb_pass": len(dq_df) - dq_fail, "nb_fail": dq_fail, "statut_global": "PASS" if dq_fail == 0 else "FAIL"},
        {"bloc": "VAL01–VAL11 (CGNC)", "nb_tests": len(val_df), "nb_pass": len(val_df) - val_fail, "nb_fail": val_fail, "statut_global": "PASS" if val_fail == 0 else "FAIL"},
        {"bloc": "TOTAL PHASE 03", "nb_tests": len(dq_df) + len(val_df), "nb_pass": len(dq_df) + len(val_df) - dq_fail - val_fail, "nb_fail": dq_fail + val_fail, "statut_global": "PASS" if (dq_fail + val_fail) == 0 else "FAIL"},
    ])

    sheets = [
        ("Resume_Global", resume_df),
        ("DQ_Checks", dq_df),
        ("VAL01_VAL11_Synthese", val_summary),
        ("VAL01_VAL11_Detail", val_df),
        ("Manifest_SHA256", manifest_df),
    ]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        for name, df in sheets:
            df.to_excel(writer, sheet_name=name, index=False)

    wb = openpyxl.load_workbook(output_path)
    header_fill = PatternFill(fill_type="solid", start_color="1B365D", end_color="1B365D")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    pass_fill = PatternFill(fill_type="solid", start_color="D4EDDA", end_color="D4EDDA")
    fail_fill = PatternFill(fill_type="solid", start_color="F8D7DA", end_color="F8D7DA")
    pass_font = Font(color="155724", bold=True)
    fail_font = Font(color="721C24", bold=True)
    thin = Side(border_style="thin", color="D0D7DE")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ws in wb.worksheets:
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        headers = [c.value for c in ws[1]]
        for col_idx, col_name in enumerate(headers, start=1):
            hc = ws.cell(row=1, column=col_idx)
            hc.fill = header_fill
            hc.font = header_font
            hc.alignment = Alignment(horizontal="center", vertical="center")
            hc.border = border

            name_low = str(col_name or "").lower()
            is_status = name_low in ("statut", "statut_global")
            is_money = "mad" in name_low or "tolerance" in name_low
            max_len = len(str(col_name or ""))

            for row_idx in range(2, ws.max_row + 1):
                c = ws.cell(row=row_idx, column=col_idx)
                c.border = border
                if is_status:
                    c.alignment = Alignment(horizontal="center")
                    if c.value == "PASS":
                        c.fill = pass_fill
                        c.font = pass_font
                    elif c.value == "FAIL":
                        c.fill = fail_fill
                        c.font = fail_font
                elif isinstance(c.value, (int, float)) and is_money:
                    c.number_format = "#,##0.00"
                val_len = len(str(c.value)) if c.value is not None else 0
                if val_len > max_len:
                    max_len = val_len

            ws.column_dimensions[get_column_letter(col_idx)].width = min(max_len + 4, 68)

    wb.save(output_path)


def main() -> None:
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)
    dfs = load_processed_tables()

    dq_df = pd.DataFrame(run_dq_checks(dfs))
    val_df = pd.DataFrame(run_val_checks(dfs))

    dq_fail = int((dq_df["statut"] == "FAIL").sum())
    val_fail = int((val_df["statut"] == "FAIL").sum())
    total_fail = dq_fail + val_fail

    manifest_rows: list[dict[str, Any]] = []
    if total_fail == 0:
        FINAL_DIR.mkdir(parents=True, exist_ok=True)
        for name in EXPECTED_SCHEMAS:
            src = PROCESSED_DIR / f"{name}.csv"
            dst = FINAL_DIR / f"{name}.csv"
            shutil.copy2(src, dst)
            manifest_rows.append({
                "fichier": f"{name}.csv",
                "lignes": len(dfs[name]),
                "colonnes": len(dfs[name].columns),
                "taille_octets": dst.stat().st_size,
                "sha256": sha256_file(dst),
            })

        manifest_payload = {
            "phase": "Phase 03 — Frozen Gold CSVs",
            "generated_at_utc": datetime.now(timezone.utc).isoformat(),
            "dq_tests": len(dq_df),
            "val_tests": len(val_df),
            "total_fail": 0,
            "files": manifest_rows,
        }
        MANIFEST_JSON.write_text(json.dumps(manifest_payload, indent=2, ensure_ascii=False), encoding="utf-8")
    else:
        manifest_rows.append({
            "fichier": "AUCUN (GEL BLOQUÉ)",
            "lignes": 0,
            "colonnes": 0,
            "taille_octets": 0,
            "sha256": "Des erreurs FAIL empêchent la copie vers data/final/",
        })

    manifest_df = pd.DataFrame(manifest_rows)
    export_excel(dq_df, val_df, manifest_df, REPORT_XLSX)

    print("\n=== PHASE 03 (2/2) — QUALITÉ & VALIDATION INDÉPENDANTE ===")
    print(f"  DQ01–DQ08 + ESG_REC : {len(dq_df) - dq_fail} / {len(dq_df)} PASS (FAIL={dq_fail})")
    print(f"  VAL01–VAL11 (CGNC)  : {len(val_df) - val_fail} / {len(val_df)} PASS (FAIL={val_fail})")
    print(f"  Rapport Excel       : {REPORT_XLSX}")

    if total_fail > 0:
        print("\nÉCHECS DÉTECTÉS (data/final/ NON MODIFIÉ) :")
        if dq_fail > 0:
            print(dq_df.loc[dq_df["statut"] == "FAIL"].to_string(index=False))
        if val_fail > 0:
            print(val_df.loc[val_df["statut"] == "FAIL"].to_string(index=False))
        sys.exit(1)

    print(f"  Manifest SHA-256    : {MANIFEST_JSON}")
    print("\n=== FICHIERS GELÉS DANS DATA/FINAL ===")
    print(manifest_df[["fichier", "lignes", "colonnes", "taille_octets"]].to_string(index=False))
    print("\nSUCCÈS TOTAL : data/final/ est prêt pour SQL Server (Phase 04).")


if __name__ == "__main__":
    main()