from __future__ import annotations

import json
import re
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Any

import pandas as pd

from .db import AgentDB, json_dumps, now
from .ecpa import read_ecpa_tabular
from .workspace import project_workspace


STANDARD_JOURNAL_COLUMNS = {
    "date": ["日期", "记账日期", "凭证日期", "月日", "年月日"],
    "voucher_no": ["凭证号", "凭证字号", "凭证号数", "记账凭证号"],
    "summary": ["摘要", "业务说明", "摘要内容"],
    "account_code": ["科目代码", "科目编码", "原科目码"],
    "account_name": ["科目名称", "会计科目", "科目"],
    "debit": ["借方", "借方金额", "借方发生"],
    "credit": ["贷方", "贷方金额", "贷方发生"],
    "direction": ["方向", "借贷方向"],
    "amount": ["金额", "发生额"],
    "source_year": [],
    "source_file": [],
}

STANDARD_BALANCE_COLUMNS = {
    "account_code": ["科目代码", "科目编码", "原科目码"],
    "account_name": ["科目名称", "会计科目", "科目"],
    "opening_balance": ["期初余额", "年初余额", "期初数"],
    "debit_amount": ["本期借方", "本期累计发生借方", "借方发生", "本期借方发生额"],
    "credit_amount": ["本期贷方", "本期累计发生贷方", "贷方发生", "本期贷方发生额"],
    "ending_balance": ["期末余额", "期末未审数", "期末数"],
    "source_year": [],
    "source_file": [],
}


def normalize_ledger(db: AgentDB, project_id: str) -> dict[str, Any]:
    base = project_workspace(project_id)
    out_dir = base / "normalized"
    out_dir.mkdir(parents=True, exist_ok=True)
    for output_name in ["journal_entries.csv", "trial_balance.csv"]:
        output_path = out_dir / output_name
        if output_path.exists():
            output_path.unlink()
    db.execute("DELETE FROM client_data_mappings WHERE project_id=?", [project_id])
    artifacts = db.query(
        "SELECT * FROM artifacts WHERE project_id=? AND kind IN ('ledger','trial_balance','journal') ORDER BY id",
        [project_id],
    )
    result: dict[str, Any] = {"artifacts": len(artifacts), "journal_rows": 0, "balance_rows": 0, "outputs": []}
    source_files: dict[str, dict[str, Any]] = {}
    parsed_sources: set[str] = set()
    for artifact in artifacts:
        path = Path(artifact["path"])
        for source in inspect_source_inventory(path):
            source_files[source["source_key"]] = source
        frames = read_tabular(path)
        for sheet_name, df in frames.items():
            kind = infer_table_kind(df, path.name, sheet_name)
            if kind == "journal":
                normalized, mapping = normalize_frame(df, STANDARD_JOURNAL_COLUMNS)
                if not has_required_fields(normalized, ["account_name", "debit", "credit"]):
                    normalized, mapping = normalize_special_journal(df)
                normalized = finalize_journal(normalized)
                output = out_dir / "journal_entries.csv"
                append_csv(normalized, output)
                result["journal_rows"] += len(normalized)
            elif kind == "trial_balance":
                normalized, mapping = normalize_frame(df, STANDARD_BALANCE_COLUMNS)
                if not has_required_fields(normalized, ["account_name", "ending_balance"]):
                    normalized, mapping = normalize_special_trial_balance(df)
                output = out_dir / "trial_balance.csv"
                append_csv(normalized, output)
                result["balance_rows"] += len(normalized)
            else:
                continue
            source_key = source_key_from_frame_name(path, sheet_name)
            if source_key:
                parsed_sources.add(source_key)
            result["outputs"].append(str(output))
            for source, target in mapping.items():
                db.insert(
                    "client_data_mappings",
                    {
                        "project_id": project_id,
                        "source_field": source,
                        "standard_field": target,
                        "confidence": 0.9,
                        "status": "draft",
                        "metadata_json": {"artifact_id": artifact["id"], "sheet": sheet_name, "table_kind": kind},
                        "created_at": now(),
                    },
                )

    if result["journal_rows"] == 0:
        add_confirmation(db, project_id, "账套标准化", "未识别到序时账。请上传包含日期、凭证号、摘要、科目代码、科目名称、借方、贷方的序时账。", 1)
    if result["balance_rows"] == 0:
        add_confirmation(db, project_id, "账套标准化", "未识别到科目余额表/试算平衡表。请上传包含科目、期初、本期借贷、期末余额的表。", 1)

    ledger_relevant = [row for row in source_files.values() if row.get("ledger_relevant")]
    parsed_relevant = [row for row in ledger_relevant if row["source_key"] in parsed_sources]
    source_inventory = {
        "total_source_files": len(source_files),
        "nonempty_source_files": sum(1 for row in source_files.values() if row.get("size", 0) > 0),
        "ledger_relevant_source_files": len(ledger_relevant),
        "parsed_ledger_relevant_source_files": len(parsed_relevant),
        "ledger_relevant_read_coverage_rate": (len(parsed_relevant) / len(ledger_relevant)) if ledger_relevant else None,
        "parsed_sources": sorted(parsed_sources),
        "unparsed_ledger_relevant_sources": sorted(row["source_key"] for row in ledger_relevant if row["source_key"] not in parsed_sources),
        "files": sorted(source_files.values(), key=lambda row: row["source_key"]),
    }
    result["source_inventory"] = source_inventory
    (out_dir / "ledger_source_inventory.json").write_text(json.dumps(source_inventory, ensure_ascii=False, indent=2), encoding="utf-8")
    (out_dir / "normalize_summary.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    return result


def read_tabular(path: Path) -> dict[str, pd.DataFrame]:
    suffix = path.suffix.lower()
    if suffix == ".zip":
        return read_zip_tabular(path)
    if suffix == ".ecpa":
        return read_ecpa_tabular(path)
    if suffix in {".csv", ".txt"}:
        return {path.stem: pd.read_csv(path)}
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return pd.read_excel(path, sheet_name=None)
    return {}


def read_zip_tabular(path: Path) -> dict[str, pd.DataFrame]:
    frames: dict[str, pd.DataFrame] = {}
    with zipfile.ZipFile(path) as zf:
        ecpa_frames = read_zip_ecpa_frames(path, zf)
        if ecpa_frames:
            return ecpa_frames
        for info in sorted(zf.infolist(), key=lambda item: item.filename):
            if info.is_dir():
                continue
            inner = Path(info.filename)
            suffix = inner.suffix.lower()
            if suffix not in {".xlsx", ".xlsm", ".xls", ".csv"}:
                continue
            data = zf.read(info)
            key_prefix = inner.as_posix()
            if suffix == ".csv":
                frames[key_prefix] = pd.read_csv(BytesIO(data))
                continue
            try:
                sheets = pd.read_excel(BytesIO(data), sheet_name=None)
            except Exception:
                continue
            for sheet_name, df in sheets.items():
                frames[f"{key_prefix}::{sheet_name}"] = df
    return frames


def read_zip_ecpa_frames(path: Path, zf: zipfile.ZipFile) -> dict[str, pd.DataFrame]:
    frames: dict[str, pd.DataFrame] = {}
    ecpa_infos = [
        info
        for info in sorted(zf.infolist(), key=lambda item: item.filename)
        if not info.is_dir() and Path(info.filename).suffix.lower() == ".ecpa"
    ]
    if not ecpa_infos:
        return frames
    with tempfile.TemporaryDirectory(prefix="donglin_ecpa_") as tmpdir:
        tmp = Path(tmpdir)
        for info in ecpa_infos:
            target = tmp / Path(info.filename).name
            target.write_bytes(zf.read(info))
            try:
                parsed = read_ecpa_tabular(target)
            except Exception:
                continue
            for key, df in parsed.items():
                frames[f"{Path(info.filename).as_posix()}::{key}"] = df
    return frames


def infer_table_kind(df: pd.DataFrame, filename: str, sheet_name: str) -> str:
    hay = f"{filename} {sheet_name} {' '.join(map(str, df.columns))}"
    if "ecpa_journal" in hay:
        return "journal"
    if "ecpa_trial_balance" in hay:
        return "trial_balance"
    journal_score = sum(1 for keys in STANDARD_JOURNAL_COLUMNS.values() if any(k in hay for k in keys))
    balance_score = sum(1 for keys in STANDARD_BALANCE_COLUMNS.values() if any(k in hay for k in keys))
    if "序时账" in hay or "凭证" in hay or journal_score >= 5:
        return "journal"
    if "余额表" in hay or "试算平衡" in hay or balance_score >= 4:
        return "trial_balance"
    return "unknown"


def normalize_frame(df: pd.DataFrame, dictionary: dict[str, list[str]]) -> tuple[pd.DataFrame, dict[str, str]]:
    mapping: dict[str, str] = {}
    for col in df.columns:
        col_text = str(col).strip()
        for target, aliases in dictionary.items():
            if col_text == target or any(alias in col_text for alias in aliases):
                mapping[col_text] = target
                break
    normalized = pd.DataFrame()
    for source, target in mapping.items():
        normalized[target] = df[source]
    for target in dictionary:
        if target not in normalized:
            normalized[target] = None
    normalized = normalized.dropna(how="all")
    return normalized, mapping


def has_required_fields(df: pd.DataFrame, fields: list[str]) -> bool:
    if df.empty:
        return False
    for field in fields:
        if field not in df or df[field].dropna().empty:
            return False
    return True


def normalize_special_trial_balance(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, str]]:
    raw = df.reset_index(drop=True)
    header_row = find_row_containing(raw, ["科目代码", "科目名称"])
    if header_row is None:
        return normalize_frame(df, STANDARD_BALANCE_COLUMNS)
    data = raw.iloc[header_row + 2 :].copy()
    if data.shape[1] < 8:
        return normalize_frame(df, STANDARD_BALANCE_COLUMNS)
    normalized = pd.DataFrame(
        {
            "account_code": data.iloc[:, 0],
            "account_name": data.iloc[:, 1],
            "opening_balance": numeric(data.iloc[:, 2]) - numeric(data.iloc[:, 3]),
            "debit_amount": numeric(data.iloc[:, 4]),
            "credit_amount": numeric(data.iloc[:, 5]),
            "ending_balance": numeric(data.iloc[:, 6]) - numeric(data.iloc[:, 7]),
        }
    )
    normalized = normalized.dropna(subset=["account_code", "account_name"], how="all")
    normalized = normalized[~normalized["account_name"].astype(str).str.contains("合计|科目名称", na=False)]
    return normalized, {"multirow_total_balance": "trial_balance"}


def normalize_special_journal(df: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, str]]:
    raw = df.reset_index(drop=True)
    header_row = find_row_containing(raw, ["凭证号", "摘要", "科目"])
    if header_row is None:
        return normalize_frame(df, STANDARD_JOURNAL_COLUMNS)
    year = extract_year(raw.iloc[header_row, 0])
    data = raw.iloc[header_row + 2 :].copy()
    if data.shape[1] < 9:
        return normalize_frame(df, STANDARD_JOURNAL_COLUMNS)
    normalized = pd.DataFrame(
        {
            "date": [date_text(year, month, day) for month, day in zip(data.iloc[:, 0], data.iloc[:, 1])],
            "voucher_no": data.iloc[:, 2],
            "summary": data.iloc[:, 4],
            "account_code": data.iloc[:, 5],
            "account_name": data.iloc[:, 6],
            "debit": numeric(data.iloc[:, 7]),
            "credit": numeric(data.iloc[:, 8]),
            "direction": None,
            "amount": None,
        }
    )
    normalized = normalized.dropna(subset=["voucher_no", "account_name"], how="all")
    normalized = normalized[~normalized["account_name"].astype(str).str.contains("名称|合计", na=False)]
    return normalized, {"multirow_voucher": "journal"}


def find_row_containing(df: pd.DataFrame, tokens: list[str]) -> int | None:
    for idx, row in df.iterrows():
        text = " ".join(str(value) for value in row.tolist())
        if all(token in text for token in tokens):
            return int(idx)
    return None


def numeric(series: pd.Series) -> pd.Series:
    return pd.to_numeric(series, errors="coerce").fillna(0)


def extract_year(value: Any) -> int | None:
    match = re.search(r"(20\d{2}|19\d{2})", str(value))
    return int(match.group(1)) if match else None


def date_text(year: int | None, month: Any, day: Any) -> str | None:
    try:
        m = int(float(str(month).strip()))
        d = int(float(str(day).strip()))
    except Exception:
        return None
    if not year:
        return None
    return f"{year:04d}-{m:02d}-{d:02d}"


def finalize_journal(df: pd.DataFrame) -> pd.DataFrame:
    if df["debit"].isna().all() and df["credit"].isna().all() and not df["direction"].isna().all() and not df["amount"].isna().all():
        direction = df["direction"].astype(str)
        amount = pd.to_numeric(df["amount"], errors="coerce").fillna(0)
        df["debit"] = amount.where(direction.str.contains("借"), 0)
        df["credit"] = amount.where(direction.str.contains("贷"), 0)
    for col in ["debit", "credit"]:
        df[col] = pd.to_numeric(df[col], errors="coerce").fillna(0)
    for col in ["date", "voucher_no"]:
        if col in df:
            df[col] = df[col].ffill()
    df = df[~df["summary"].astype(str).str.contains(r"结转本期损益|本期损益结转|结转本月损益|期间损益结转", regex=True, na=False)]
    return df


def append_csv(df: pd.DataFrame, path: Path) -> None:
    exists = path.exists()
    df.to_csv(path, mode="a" if exists else "w", index=False, header=not exists, encoding="utf-8-sig")


def add_confirmation(db: AgentDB, project_id: str, topic: str, question: str, priority: int) -> None:
    ts = now()
    db.insert(
        "confirmation_queue",
        {
            "project_id": project_id,
            "topic": topic,
            "question": question,
            "priority": priority,
            "metadata_json": {},
            "created_at": ts,
            "updated_at": ts,
        },
    )


def inspect_source_inventory(path: Path) -> list[dict[str, Any]]:
    if path.suffix.lower() == ".zip":
        try:
            with zipfile.ZipFile(path) as zf:
                return inspect_zip_inventory(zf)
        except zipfile.BadZipFile:
            return [source_inventory_row(path.name, path.name, path.stat().st_size if path.exists() else 0)]
    return [source_inventory_row(path.name, path.name, path.stat().st_size if path.exists() else 0)]


def inspect_zip_inventory(zf: zipfile.ZipFile, prefix: str = "") -> list[dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    for info in sorted(zf.infolist(), key=lambda item: item.filename):
        if info.is_dir():
            continue
        source_key = f"{prefix}{info.filename}"
        rows.append(source_inventory_row(source_key, info.filename, info.file_size))
        if Path(info.filename).suffix.lower() == ".zip" and info.file_size:
            try:
                with zipfile.ZipFile(BytesIO(zf.read(info))) as nested:
                    rows.extend(inspect_zip_inventory(nested, prefix=f"{source_key}::"))
            except zipfile.BadZipFile:
                continue
    return rows


def source_inventory_row(source_key: str, filename: str, size: int) -> dict[str, Any]:
    suffix = Path(filename).suffix.lower()
    basename = Path(filename).name.upper()
    ledger_relevant = size > 0 and (
        suffix in {".ecpa", ".xlsx", ".xlsm", ".xls", ".csv"}
        or suffix == ".txt"
    )
    return {
        "source_key": source_key,
        "basename": Path(filename).name,
        "suffix": suffix,
        "size": size,
        "ledger_relevant": ledger_relevant,
        "source_role": infer_source_role(basename, suffix),
    }


def infer_source_role(basename: str, suffix: str) -> str:
    if suffix == ".ecpa":
        return "ecpa_account_set"
    if suffix in {".xlsx", ".xlsm", ".xls"}:
        return "excel_ledger_export"
    if basename == "JZPZ.TXT":
        return "journal_txt"
    if basename == "KMYE.TXT":
        return "trial_balance_txt"
    if basename == "KJKM.TXT":
        return "account_master_txt"
    if suffix == ".txt":
        return "auxiliary_or_metadata_txt"
    if suffix == ".zip":
        return "nested_archive"
    return "unsupported"


def source_key_from_frame_name(path: Path, frame_name: str) -> str | None:
    candidates = [part for part in str(frame_name).split("::") if Path(part).suffix.lower() in {".ecpa", ".xlsx", ".xlsm", ".xls", ".csv", ".txt"}]
    if candidates:
        return candidates[0]
    if path.suffix.lower() in {".ecpa", ".xlsx", ".xlsm", ".xls", ".csv", ".txt"}:
        return path.name
    return None
