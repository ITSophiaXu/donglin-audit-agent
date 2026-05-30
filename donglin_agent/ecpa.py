from __future__ import annotations

import re
import shutil
import subprocess
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd


REQUIRED_TABLES = {"KM", "PZ", "PZFL", "ZZ"}


def read_ecpa_tabular(path: Path) -> dict[str, pd.DataFrame]:
    """Read a Donglin/Kuaiji ECPA Access database into standard workpaper tables."""
    tables = set(mdb_tables(path))
    if not REQUIRED_TABLES.issubset(tables):
        return {}

    km = mdb_export(path, "KM")
    pz = mdb_export(path, "PZ")
    pzfl = mdb_export(path, "PZFL")
    zz = mdb_export(path, "ZZ")
    year = extract_year(path.name)

    account_map = build_account_map(km)
    frames: dict[str, pd.DataFrame] = {}

    journal = build_journal(pz, pzfl, account_map, path, year)
    if not journal.empty:
        frames[f"{path.name}::ecpa_journal"] = journal

    balance = build_trial_balance(zz, account_map, path, year)
    if not balance.empty:
        frames[f"{path.name}::ecpa_trial_balance"] = balance

    return frames


def mdb_tables(path: Path) -> list[str]:
    proc = run_mdb(["mdb-tables", "-1", str(path)])
    return [line.strip() for line in proc.stdout.decode("utf-8", errors="replace").splitlines() if line.strip()]


def mdb_export(path: Path, table: str) -> pd.DataFrame:
    proc = run_mdb(["mdb-export", str(path), table])
    if not proc.stdout.strip():
        return pd.DataFrame()
    return pd.read_csv(BytesIO(proc.stdout))


def run_mdb(args: list[str]) -> subprocess.CompletedProcess[bytes]:
    executable = shutil.which(args[0]) or f"/opt/homebrew/bin/{args[0]}"
    if not Path(executable).exists():
        raise RuntimeError(f"未找到 {args[0]}，请先安装 mdbtools。")
    return subprocess.run([executable, *args[1:]], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)


def build_account_map(km: pd.DataFrame) -> dict[str, dict[str, Any]]:
    rows: dict[str, dict[str, Any]] = {}
    if km.empty or "KM_CodeID" not in km:
        return rows
    for _, row in km.iterrows():
        code = text(row.get("KM_CodeID"))
        if not code:
            continue
        display_code = text(row.get("KMCodeDisp")) or code
        full_name = text(row.get("FullName"))
        short_name = text(row.get("sName"))
        rows[code] = {
            "account_code": display_code,
            "account_name": full_name or short_name or display_code,
            "short_name": short_name,
            "direction": text(row.get("YEFX")),
            "account_type": text(row.get("KMLB")),
            "level_sign": text(row.get("JBBZ")),
        }
    return rows


def build_journal(
    pz: pd.DataFrame,
    pzfl: pd.DataFrame,
    account_map: dict[str, dict[str, Any]],
    source_path: Path,
    year: int | None,
) -> pd.DataFrame:
    required_pz = {"PZID", "PZ_Date"}
    required_pzfl = {"PZID", "KM_CodeID", "BBJF", "BBDF", "ZY"}
    if pz.empty or pzfl.empty or not required_pz.issubset(pz.columns) or not required_pzfl.issubset(pzfl.columns):
        return pd.DataFrame()

    voucher_cols = ["PZID", "PZ_Date"]
    for candidate in ["PZLB1", "PZBH1", "PZLB", "PZBH"]:
        if candidate in pz.columns:
            voucher_cols.append(candidate)
    merged = pzfl.merge(pz[voucher_cols], on="PZID", how="left")
    account_info = merged["KM_CodeID"].map(lambda value: account_map.get(text(value), {}))

    df = pd.DataFrame(
        {
            "date": merged["PZ_Date"].map(normalize_date),
            "voucher_no": merged.apply(voucher_no, axis=1),
            "summary": merged["ZY"],
            "account_code": account_info.map(lambda item: item.get("account_code")),
            "account_name": account_info.map(lambda item: item.get("account_name")),
            "debit": numeric(merged["BBJF"]),
            "credit": numeric(merged["BBDF"]),
            "direction": None,
            "amount": None,
            "source_year": year,
            "source_file": source_path.name,
        }
    )
    df["account_code"] = df["account_code"].fillna(merged["KM_CodeID"].map(text))
    df["account_name"] = df["account_name"].fillna(df["account_code"])
    return df.dropna(subset=["account_code", "account_name"], how="all")


def build_trial_balance(
    zz: pd.DataFrame,
    account_map: dict[str, dict[str, Any]],
    source_path: Path,
    year: int | None,
) -> pd.DataFrame:
    required = {"KJQID", "KM_CodeID", "JFFS", "DFFS", "JFYE", "DFYE"}
    if zz.empty or not required.issubset(zz.columns):
        return pd.DataFrame()

    annual = zz.copy()
    if "SJBZ" in annual.columns and (annual["SJBZ"].astype(str) == "1").any():
        annual = annual[annual["SJBZ"].astype(str) == "1"]
    annual["KJQID_num"] = pd.to_numeric(annual["KJQID"], errors="coerce").fillna(-1)
    if (annual["KJQID_num"] == 99).any():
        annual = annual[annual["KJQID_num"] == 99]
    else:
        annual = annual[annual["KJQID_num"] == annual["KJQID_num"].max()]

    opening = zz.copy()
    if "SJBZ" in opening.columns and (opening["SJBZ"].astype(str) == "1").any():
        opening = opening[opening["SJBZ"].astype(str) == "1"]
    opening["KJQID_num"] = pd.to_numeric(opening["KJQID"], errors="coerce").fillna(-1)
    opening = opening[opening["KJQID_num"] == 0]
    opening_map = {
        text(row.get("KM_CodeID")): float(row.get("JFYE") or 0) - float(row.get("DFYE") or 0)
        for _, row in opening.iterrows()
    }

    account_info = annual["KM_CodeID"].map(lambda value: account_map.get(text(value), {}))
    df = pd.DataFrame(
        {
            "account_code": account_info.map(lambda item: item.get("account_code")),
            "account_name": account_info.map(lambda item: item.get("account_name")),
            "opening_balance": annual["KM_CodeID"].map(lambda code: opening_map.get(text(code), 0)),
            "debit_amount": numeric(annual["JFFS"]),
            "credit_amount": numeric(annual["DFFS"]),
            "ending_balance": numeric(annual["JFYE"]) - numeric(annual["DFYE"]),
            "source_year": year,
            "source_file": source_path.name,
        }
    )
    df["account_code"] = df["account_code"].fillna(annual["KM_CodeID"].map(text))
    df["account_name"] = df["account_name"].fillna(df["account_code"])
    df = df.dropna(subset=["account_code", "account_name"], how="all")
    nonzero = ["opening_balance", "debit_amount", "credit_amount", "ending_balance"]
    return df[(df[nonzero].abs().sum(axis=1) > 0)]


def voucher_no(row: pd.Series) -> str | None:
    category = text(row.get("PZLB1")) or text(row.get("PZLB"))
    number = text(row.get("PZBH1")) or text(row.get("PZBH")) or text(row.get("PZID"))
    if category and number:
        return f"{category}-{number}"
    return number or category


def normalize_date(value: Any) -> str | None:
    if pd.isna(value):
        return None
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return text(value)
    return parsed.strftime("%Y-%m-%d")


def extract_year(value: str) -> int | None:
    match = re.search(r"(20\d{2}|19\d{2})", value)
    return int(match.group(1)) if match else None


def numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0)


def text(value: Any) -> str | None:
    if value is None or pd.isna(value):
        return None
    stripped = str(value).strip()
    if not stripped or stripped.lower() == "nan":
        return None
    return stripped
