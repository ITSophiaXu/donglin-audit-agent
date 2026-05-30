from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pandas as pd

from .db import AgentDB, now
from .knowledge import KnowledgeBase
from .workspace import project_workspace


def execute_rules(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    base = project_workspace(project_id)
    project = db.query("SELECT * FROM projects WHERE id=?", [project_id])[0]
    report_year = extract_year(project.get("period_end"))
    results = []
    results.extend(check_trial_balance(base, report_year))
    results.extend(check_journal_balance(base, report_year))
    results.extend(check_workpaper_detail_to_audit_schedule(base))
    results.extend(check_formula_protection(base))
    results.extend(check_required_confirmations(db, project_id))
    for result in results:
        metadata = json.loads(json.dumps(result.get("metadata", {}), ensure_ascii=False, default=str))
        db.insert(
            "validation_results",
            {
                "project_id": project_id,
                "check_key": result["check_key"],
                "severity": result["severity"],
                "status": result["status"],
                "message": result["message"],
                "metadata_json": metadata,
                "created_at": now(),
            },
        )
    summary = {"validation_count": len(results), "failed": sum(1 for r in results if r["status"] != "passed")}
    (base / "logs" / "validation_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def check_trial_balance(base: Path, report_year: int | None = None) -> list[dict[str, Any]]:
    path = base / "normalized" / "trial_balance.csv"
    if not path.exists():
        return [{"check_key": "trial_balance_exists", "severity": "high", "status": "failed", "message": "未找到标准化科目余额表。"}]
    df = filter_report_year(pd.read_csv(path), report_year)
    results = [{"check_key": "trial_balance_exists", "severity": "info", "status": "passed", "message": "已生成标准化科目余额表。"}]
    required = {"opening_balance", "debit_amount", "credit_amount", "ending_balance"}
    if required.issubset(df.columns):
        checked = leaf_account_rows(df) if "account_code" in df.columns else df
        opening = pd.to_numeric(checked["opening_balance"], errors="coerce").fillna(0)
        debit = pd.to_numeric(checked["debit_amount"], errors="coerce").fillna(0)
        credit = pd.to_numeric(checked["credit_amount"], errors="coerce").fillna(0)
        ending = pd.to_numeric(checked["ending_balance"], errors="coerce").fillna(0)
        row_diff = (opening + debit - credit - ending).abs()
        failed_rows = int((row_diff > 0.01).sum())
        max_diff = float(row_diff.max() if len(row_diff) else 0)
        status = "passed" if failed_rows == 0 else "failed"
        results.append(
            {
                "check_key": "period_debit_credit_balance",
                "severity": "high" if status == "failed" else "info",
                "status": status,
                "message": f"科目余额表行级期初+借方-贷方=期末校验：异常 {failed_rows} 行，最大差异 {max_diff:.2f}",
                "metadata": {"checked_rows": int(len(checked)), "failed_rows": failed_rows, "max_diff": max_diff},
            }
        )
    return results


def leaf_account_rows(df: pd.DataFrame) -> pd.DataFrame:
    codes = df["account_code"].astype(str).tolist()
    leaf_mask = [not any(other != code and other.startswith(code) for other in codes) for code in codes]
    return df[leaf_mask]


def check_journal_balance(base: Path, report_year: int | None = None) -> list[dict[str, Any]]:
    path = base / "normalized" / "journal_entries.csv"
    if not path.exists():
        return [{"check_key": "journal_exists", "severity": "high", "status": "failed", "message": "未找到标准化序时账。"}]
    df = filter_report_year(pd.read_csv(path), report_year)
    debit = pd.to_numeric(df.get("debit", 0), errors="coerce").fillna(0).sum()
    credit = pd.to_numeric(df.get("credit", 0), errors="coerce").fillna(0).sum()
    status = "passed" if abs(debit - credit) < 0.01 else "failed"
    return [
        {"check_key": "journal_exists", "severity": "info", "status": "passed", "message": "已生成标准化序时账。"},
        {
            "check_key": "journal_debit_credit_balance",
            "severity": "high" if status == "failed" else "info",
            "status": status,
            "message": f"序时账借贷发生额差异：{debit - credit:.2f}",
            "metadata": {"debit_sum": debit, "credit_sum": credit},
        },
    ]


def check_workpaper_detail_to_audit_schedule(base: Path) -> list[dict[str, Any]]:
    workbook = latest_workpaper(base)
    if not workbook:
        return [
            {
                "check_key": "workpaper_detail_to_audit_schedule",
                "severity": "high",
                "status": "failed",
                "message": "未找到已生成底稿，无法检查明细表至审定表勾稽。",
            }
        ]
    try:
        from openpyxl import load_workbook

        wb = load_workbook(workbook, keep_vba=True, data_only=False, read_only=True)
    except Exception as exc:
        return [{"check_key": "workpaper_detail_to_audit_schedule", "severity": "high", "status": "failed", "message": f"读取底稿失败：{exc}"}]
    checks = {
        "A6": ["A6-2"],
        "B6": ["B6-2"],
        "B11": ["B11-2"],
        "A1": ["A1-2"],
    }
    missing = []
    for summary_sheet, detail_sheets in checks.items():
        if summary_sheet not in wb.sheetnames:
            missing.append(f"{summary_sheet}:missing_summary")
            continue
        formulas = []
        ws = wb[summary_sheet]
        for row in ws.iter_rows():
            for cell in row:
                value = cell.value
                if isinstance(value, str) and value.startswith("="):
                    formulas.append(value)
        for detail_sheet in detail_sheets:
            if detail_sheet not in wb.sheetnames:
                missing.append(f"{summary_sheet}->{detail_sheet}:missing_detail")
            elif not any(detail_sheet in formula for formula in formulas):
                missing.append(f"{summary_sheet}->{detail_sheet}:no_formula_reference")
    status = "passed" if not missing else "failed"
    return [
        {
            "check_key": "workpaper_detail_to_audit_schedule",
            "severity": "high" if missing else "info",
            "status": status,
            "message": "重点明细表至审定表勾稽检查通过。" if not missing else f"发现 {len(missing)} 个勾稽缺口。",
            "metadata": {"workbook": str(workbook), "missing": missing},
        }
    ]


def check_formula_protection(base: Path) -> list[dict[str, Any]]:
    workbook = latest_workpaper(base)
    template = base / "templates" / "东林操作系统_项目名称.xlsm"
    if not workbook or not template.exists():
        return [{"check_key": "formula_protection", "severity": "high", "status": "failed", "message": "缺少底稿或模板，无法检查公式保护。"}]
    try:
        from openpyxl import load_workbook

        wb = load_workbook(workbook, keep_vba=True, data_only=False, read_only=True)
        twb = load_workbook(template, keep_vba=True, data_only=False, read_only=True)
    except Exception as exc:
        return [{"check_key": "formula_protection", "severity": "high", "status": "failed", "message": f"读取底稿/模板失败：{exc}"}]
    written_cells = read_fill_log_cells(wb)
    overwritten = []
    for sheet, coord in written_cells:
        if sheet not in twb.sheetnames or sheet not in wb.sheetnames:
            continue
        tws = twb[sheet]
        before = tws[coord].value
        if isinstance(before, str) and before.startswith("="):
            overwritten.append(f"{sheet}!{coord}")
        if len(overwritten) >= 50:
            break
    return [
        {
            "check_key": "formula_protection",
            "severity": "high" if overwritten else "info",
            "status": "passed" if not overwritten else "failed",
            "message": "未发现模板公式被硬编码覆盖。" if not overwritten else f"发现公式被覆盖：{len(overwritten)} 处。",
            "metadata": {"workbook": str(workbook), "checked_written_cells": len(written_cells), "overwritten_sample": overwritten},
        }
    ]


def check_required_confirmations(db: AgentDB, project_id: str) -> list[dict[str, Any]]:
    project = db.query("SELECT * FROM projects WHERE id=?", [project_id])[0]
    results = []
    if not project.get("accounting_standard"):
        results.append(
            {
                "check_key": "accounting_standard_confirmed",
                "severity": "medium",
                "status": "needs_confirmation",
                "message": "会计制度尚未确认。",
            }
        )
    return results


def filter_report_year(df: pd.DataFrame, report_year: int | None) -> pd.DataFrame:
    if report_year and "source_year" in df.columns:
        return df[pd.to_numeric(df["source_year"], errors="coerce") == report_year]
    return df


def extract_year(value: Any) -> int | None:
    text = str(value or "")
    for token in text.replace("/", "-").split("-"):
        if token.isdigit() and len(token) == 4:
            return int(token)
    return None


def latest_workpaper(base: Path) -> Path | None:
    output_dir = base / "outputs" / "workpapers_draft"
    if not output_dir.exists():
        return None
    candidates = [path for path in output_dir.glob("*_agent_filled.xlsm") if not path.name.startswith("~$")]
    if not candidates:
        return None
    return max(candidates, key=lambda path: path.stat().st_mtime)


def read_fill_log_cells(wb: Any) -> list[tuple[str, str]]:
    if "AI填列说明" not in wb.sheetnames:
        return []
    ws = wb["AI填列说明"]
    rows = ws.iter_rows(values_only=True)
    try:
        headers = [str(value or "") for value in next(rows)]
    except StopIteration:
        return []
    try:
        sheet_idx = headers.index("底稿Sheet")
        cell_idx = headers.index("单元格")
    except ValueError:
        return []
    result = []
    for row in rows:
        if len(row) <= max(sheet_idx, cell_idx):
            continue
        sheet = row[sheet_idx]
        coord = row[cell_idx]
        if sheet and coord:
            result.append((str(sheet), str(coord)))
    return result
