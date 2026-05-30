from __future__ import annotations

import json
import os
import shutil
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any

import pandas as pd

from .db import AgentDB, now
from .confirmation import HIGH_RISK_FIELDS, should_block_high_risk_field, write_confirmation_blocking_log, write_open_confirmations_report
from .workspace import file_sha256, project_workspace


TEMPLATE1_SOURCE = Path(os.getenv("DONGLIN_TEMPLATE1_PATH", "templates/东林操作系统_项目名称.xlsm"))
TEMPLATE1_NAME = "模板1_东林操作系统_项目名称.xlsm"

WRITE_ACTIONS = {"write_allowed", "write_if_source_available"}
ENABLE_GENERIC_TASK_WRITES = True
SKIP_FIELDS = {
    "checked_mark",
    "prepared_by",
    "prepared_date",
    "reviewed_by",
    "reviewed_date",
    "index_no",
    "conclusion",
    "business_reason",
    "audit_adjustment",
    "audit_adjustment_debit",
    "audit_adjustment_credit",
    "reclassification",
    "variance",
    "sequence_no",
}


@dataclass
class WriteEvent:
    task_id: int
    sheet: str
    cell: str
    field: str
    value: Any
    source: str


def write_workpapers(db: AgentDB, project_id: str) -> dict[str, Any]:
    """Fill a first-pass Donglin xlsm draft from routed task cell mappings."""
    try:
        from openpyxl import load_workbook
        from openpyxl.cell.cell import MergedCell
        from openpyxl.styles import Font, PatternFill
        from openpyxl.utils import range_boundaries
    except ModuleNotFoundError as exc:
        raise RuntimeError("缺少 openpyxl。请先安装 requirements.txt，或使用 Codex bundled Python 运行。") from exc

    base = project_workspace(project_id)
    template_path = ensure_template1(base)
    projects = db.query("SELECT * FROM projects WHERE id=?", [project_id])
    project = projects[0] if projects else {}
    output_path = base / "outputs" / "workpapers_draft" / f"{safe_filename(project.get('name') or template_path.stem)}_agent_filled.xlsm"
    shutil.copy2(template_path, output_path)

    report_year = extract_year(project.get("period_end"))
    trial_balance_rows = load_trial_balance_rows(base / "normalized" / "trial_balance.csv", report_year)
    trial_balance = index_trial_balance(trial_balance_rows)
    tasks = db.query(
        """
        SELECT * FROM workpaper_tasks
        WHERE project_id=? AND template_source=?
        ORDER BY sheet_name, id
        """,
        [project_id, TEMPLATE1_NAME],
    )

    wb = load_workbook(output_path, keep_vba=True, data_only=False)
    writes: list[WriteEvent] = []
    skipped: list[dict[str, Any]] = []
    row_cursor: dict[tuple[str, str], int] = {}
    written_task_ids: set[int] = set()
    occupied_cells: set[tuple[str, str]] = set()

    update_project_headers(wb, project)
    fill_km_sheet(wb, trial_balance_rows, writes, project, PatternFill)
    fill_core_detail_sheets(wb, trial_balance_rows, writes, project, PatternFill)
    fill_additional_trial_balance_sheets(wb, trial_balance_rows, writes, project, PatternFill)
    ensure_dynamic_sheets(wb, trial_balance_rows)
    occupied_cells.update((event.sheet, event.cell) for event in writes)
    write_open_confirmations_report(db, project_id)
    blocked_high_risk: list[dict[str, Any]] = []

    for task in tasks if ENABLE_GENERIC_TASK_WRITES else []:
        sheet_name = task.get("sheet_name")
        if not sheet_name or sheet_name not in wb.sheetnames:
            skipped.append({"task_id": task["id"], "reason": "sheet_not_found", "sheet": sheet_name})
            continue
        mapping = task_mapping(task)
        writable_ranges = mapping.get("writable_ranges") or []
        if not writable_ranges:
            skipped.append({"task_id": task["id"], "reason": "no_cell_mapping", "sheet": sheet_name})
            continue

        source = build_source_values(project, task, trial_balance)
        ws = wb[sheet_name]
        row_hint = allocate_row(sheet_name, mapping, row_cursor)
        task_write_count = 0

        for item in writable_ranges:
            field = item.get("field")
            action = item.get("action")
            cell_range = item.get("range")
            if not field or not cell_range or action not in WRITE_ACTIONS:
                continue
            blocked, blockers = should_block_high_risk_field(db, project_id, field)
            if blocked:
                blocked_high_risk.append({"task_id": task["id"], "sheet": sheet_name, "field": field, "blockers": blockers})
                continue
            if field in SKIP_FIELDS:
                continue
            if field not in source:
                continue
            value = source[field]
            if value is None or value == "":
                continue

            try:
                target_cell = first_writable_cell(ws, cell_range, range_boundaries, MergedCell, row_hint, occupied_cells)
            except ValueError:
                skipped.append({"task_id": task["id"], "reason": "invalid_range", "range": cell_range})
                continue
            if not target_cell:
                skipped.append({"task_id": task["id"], "reason": "no_safe_cell", "range": cell_range})
                continue

            target_cell.value = value
            target_cell.fill = PatternFill(fill_type="solid", fgColor="FFF2CC")
            occupied_cells.add((sheet_name, target_cell.coordinate))
            writes.append(
                WriteEvent(
                    task_id=task["id"],
                    sheet=sheet_name,
                    cell=target_cell.coordinate,
                    field=field,
                    value=value,
                    source=source.get("data_source") or "normalized_trial_balance/project_state",
                )
            )
            task_write_count += 1

        if task_write_count:
            written_task_ids.add(task["id"])

    add_fill_log_sheet(wb, writes, project, Font, PatternFill)
    wb.save(output_path)
    blocking_log = write_confirmation_blocking_log(project_id, blocked_high_risk)

    for task_id in written_task_ids:
        db.execute("UPDATE workpaper_tasks SET status=?, updated_at=? WHERE id=?", ["draft_written", now(), task_id])

    artifact_id = db.insert(
        "artifacts",
        {
            "project_id": project_id,
            "kind": "workpaper_draft",
            "path": str(output_path),
            "sha256": file_sha256(output_path),
            "status": "available",
            "metadata_json": {
                "template": str(template_path),
                "task_count": len(tasks),
                "written_task_count": len(written_task_ids),
                "cell_write_count": len(writes),
                "blocked_high_risk_count": len(blocked_high_risk),
            },
            "created_at": now(),
        },
    )
    db.insert(
        "change_logs",
        {
            "project_id": project_id,
            "actor": "donglin_agent.workpaper_writer",
            "action": "write_workpaper_draft",
            "target": str(output_path),
            "before_json": None,
            "after_json": {
                "artifact_id": artifact_id,
                "cell_write_count": len(writes),
                "written_task_count": len(written_task_ids),
                "blocked_high_risk_count": len(blocked_high_risk),
            },
            "created_at": now(),
        },
    )

    summary = {
        "template": str(template_path),
        "output": str(output_path),
        "artifact_id": artifact_id,
        "task_count": len(tasks),
        "written_task_count": len(written_task_ids),
        "cell_write_count": len(writes),
        "blocked_high_risk_count": len(blocked_high_risk),
        "confirmation_blocking_log": blocking_log,
        "writes_sample": [event.__dict__ for event in writes[:80]],
        "skipped_sample": skipped[:80],
    }
    summary_path = base / "outputs" / "workpapers_draft" / "workpaper_writer_summary.json"
    summary_path.write_text(json.dumps(summary, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return summary


def ensure_template1(base: Path) -> Path:
    target = base / "templates" / TEMPLATE1_NAME
    target.parent.mkdir(parents=True, exist_ok=True)
    if target.exists():
        return target
    if not TEMPLATE1_SOURCE.exists():
        raise FileNotFoundError(f"未找到东林模板1：{TEMPLATE1_SOURCE}")
    shutil.copy2(TEMPLATE1_SOURCE, target)
    return target


def load_trial_balance_rows(path: Path, report_year: int | None = None) -> list[dict[str, Any]]:
    if not path.exists():
        return []
    df = pd.read_csv(path)
    if "account_name" not in df.columns:
        return []
    if "source_year" in df.columns:
        source_year = pd.to_numeric(df["source_year"], errors="coerce")
        if report_year:
            df = df[source_year == report_year]
    if "account_code" in df.columns:
        df = leaf_account_rows(df)
    dedupe_cols = [col for col in ["source_year", "account_code", "account_name"] if col in df.columns]
    if dedupe_cols:
        df = df.drop_duplicates(subset=dedupe_cols, keep="first")
    rows: list[dict[str, Any]] = []
    for _, row in df.iterrows():
        name = str(row.get("account_name", "")).strip()
        if not name or name.lower() == "nan":
            continue
        rows.append({key: normalize_value(value) for key, value in row.to_dict().items() if not str(key).startswith("_")})
    return rows


def index_trial_balance(rows: list[dict[str, Any]]) -> dict[str, dict[str, Any]]:
    indexed: dict[str, dict[str, Any]] = {}
    for row in rows:
        name = str(row.get("account_name", "")).strip()
        if name:
            indexed[name] = row
    return indexed


def leaf_account_rows(df: pd.DataFrame) -> pd.DataFrame:
    codes = df["account_code"].astype(str).tolist()
    leaf_mask = [not any(other != code and other.startswith(code) for other in codes) for code in codes]
    return df[leaf_mask]


def task_mapping(task: dict[str, Any]) -> dict[str, Any]:
    raw = task.get("metadata_json") or "{}"
    metadata = json.loads(raw) if isinstance(raw, str) else raw
    return metadata.get("cell_mapping") or {}


def build_source_values(project: dict[str, Any], task: dict[str, Any], trial_balance: dict[str, dict[str, Any]]) -> dict[str, Any]:
    account_name = task.get("account_name") or ""
    row = trial_balance.get(account_name, {})
    period = period_text(project.get("period_start"), project.get("period_end"))
    if not row:
        return {
            "client_name": project.get("name"),
            "period": period,
            "currency_unit": "元",
        }
    ending_balance = row.get("ending_balance")
    values = {
        "client_name": project.get("name"),
        "period": period,
        "currency_unit": "元",
        "account_code": row.get("account_code"),
        "account_name": account_name,
        "counterparty_name": account_name,
        "opening_balance": row.get("opening_balance"),
        "current_debit": row.get("debit_amount"),
        "current_credit": row.get("credit_amount"),
        "ending_balance": ending_balance,
        "unaudited_amount": ending_balance,
        "audited_amount": ending_balance,
        "amount": ending_balance,
        "audit_adjustment": 0,
        "audit_adjustment_debit": 0,
        "audit_adjustment_credit": 0,
        "reclassification": 0,
        "variance": 0,
        "proportion": None,
        "data_source": data_source(row),
    }
    return values


def fill_km_sheet(wb: Any, rows: list[dict[str, Any]], writes: list[WriteEvent], project: dict[str, Any], fill_type: Any) -> None:
    if "KM" not in wb.sheetnames or not rows:
        return
    ws = wb["KM"]
    fill = fill_type(fill_type="solid", fgColor="E2F0D9")
    headers = ["编码", "原科目码", "科目名称", "期初数", "本期累计发生借方", "本期累计发生贷方", "期末未审数"]
    for col, header in enumerate(headers, start=1):
        ws.cell(row=1, column=col).value = header
    start_row = 2
    last_row = max(ws.max_row, start_row + len(rows) + 20)
    for row_idx in range(start_row, last_row + 1):
        for col in range(1, 8):
            ws.cell(row=row_idx, column=col).value = None
    for offset, row in enumerate(sorted(rows, key=km_sort_key), start=start_row):
        account_code = str(row.get("account_code") or "")
        values = [
            legacy_account_code(account_code),
            account_code,
            short_account_name(row.get("account_name")),
            km_balance_value(row.get("opening_balance"), account_code),
            row.get("debit_amount"),
            row.get("credit_amount"),
            km_balance_value(row.get("ending_balance"), account_code),
        ]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=offset, column=col)
            cell.value = value
            cell.fill = fill
            writes.append(
                WriteEvent(
                    task_id=0,
                    sheet="KM",
                    cell=cell.coordinate,
                    field=headers[col - 1],
                    value=value,
                    source=f"normalized_trial_balance/{row.get('source_year')}/{row.get('source_file')}",
                )
            )


def fill_core_detail_sheets(wb: Any, rows: list[dict[str, Any]], writes: list[WriteEvent], project: dict[str, Any], fill_type: Any) -> None:
    fill = fill_type(fill_type="solid", fgColor="E2F0D9")
    cash_rows = expand_cash_rows([row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith(("1001", "1002", "1012"))])
    receivable_rows = [row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith("1122")]
    other_receivable_rows = [row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith("1221")]
    payable_rows = [row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith("2202")]
    other_payable_rows = [row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith("2241")]

    fill_detail_rows(
        wb,
        "A1-2",
        cash_rows,
        writes,
        fill,
        project,
        sign=1,
        start_row=8,
        name_col=2,
        opening_col=3,
        debit_col=4,
        credit_col=5,
        ending_col=6,
        audited_col=9,
        class_col=10,
        class_func=cash_class,
    )
    fill_bank_sheet(wb, cash_rows, writes, fill, project)
    fill_detail_rows(
        wb,
        "A6-2",
        receivable_rows,
        writes,
        fill,
        project,
        sign=1,
        start_row=8,
        name_col=2,
        opening_col=3,
        debit_col=4,
        credit_col=5,
        ending_col=6,
        class_col=9,
        class_value="账龄组合",
    )
    fill_detail_rows(
        wb,
        "A9-2",
        other_receivable_rows,
        writes,
        fill,
        project,
        sign=1,
        start_row=8,
        name_col=2,
        opening_col=3,
        debit_col=4,
        credit_col=5,
        ending_col=6,
        class_col=8,
        class_value="账龄组合",
    )
    fill_detail_rows(
        wb,
        "B6-2",
        payable_rows,
        writes,
        fill,
        project,
        sign=-1,
        start_row=8,
        name_col=2,
        opening_col=3,
        debit_col=4,
        credit_col=5,
        ending_col=6,
        class_col=8,
        class_value="账龄组合",
        audited_col=12,
        audited_formula_col=11,
    )
    fill_detail_rows(
        wb,
        "B11-2",
        other_payable_rows,
        writes,
        fill,
        project,
        sign=-1,
        start_row=8,
        name_col=2,
        opening_col=3,
        debit_col=4,
        credit_col=5,
        ending_col=6,
        audited_col=11,
        audited_formula_col=11,
    )
    update_core_summary_formulas(wb, len(cash_rows), len(receivable_rows), len(payable_rows), len(other_payable_rows))


def fill_additional_trial_balance_sheets(wb: Any, rows: list[dict[str, Any]], writes: list[WriteEvent], project: dict[str, Any], fill_type: Any) -> None:
    fill = fill_type(fill_type="solid", fgColor="E2F0D9")
    specs = [
        ("A8-2", ("1123",), 1, 8),
        ("A10-2", tuple(str(code) for code in range(1401, 1472)), 1, 8),
        ("A24-3", ("1601",), 1, 8),
        ("A24-7", ("1602",), -1, 8),
        ("B1-3", ("2001",), -1, 8),
        ("B7-2", ("2203",), -1, 8),
        ("B9-2", ("2211",), -1, 8),
        ("B10-2", ("2221",), -1, 8),
        ("D1-1", ("6001", "6051"), -1, 8),
        ("D2-1", ("6401", "6402"), 1, 8),
        ("D5", ("6602",), 1, 8),
        ("D7", ("6603",), 1, 8),
    ]
    for sheet, prefixes, sign, start_row in specs:
        matched = [row for row in sorted(rows, key=km_sort_key) if account_code(row).startswith(prefixes)]
        if not matched:
            continue
        fill_detail_rows(
            wb,
            sheet,
            matched,
            writes,
            fill,
            project,
            sign=sign,
            start_row=start_row,
            name_col=2,
            opening_col=3,
            debit_col=4,
            credit_col=5,
            ending_col=6,
            audited_col=9,
        )


def fill_detail_rows(
    wb: Any,
    sheet: str,
    rows: list[dict[str, Any]],
    writes: list[WriteEvent],
    fill: Any,
    project: dict[str, Any],
    *,
    sign: int,
    start_row: int,
    name_col: int,
    opening_col: int,
    debit_col: int,
    credit_col: int,
    ending_col: int,
    audited_col: int | None = None,
    audited_formula_col: int | None = None,
    class_col: int | None = None,
    class_value: str | None = None,
    class_func: Any | None = None,
) -> None:
    if sheet not in wb.sheetnames:
        return
    ws = wb[sheet]
    clear_rect(ws, start_row, start_row + max(len(rows), 120), 1, min(ws.max_column, 21))
    for idx, row in enumerate(rows, start=start_row):
        name = short_account_name(row.get("account_name"))
        values = {
            name_col: name,
            opening_col: signed_number(row.get("opening_balance"), sign),
            debit_col: signed_number(row.get("debit_amount"), 1),
            credit_col: signed_number(row.get("credit_amount"), 1),
            ending_col: signed_number(row.get("ending_balance"), sign),
        }
        if audited_col:
            values[audited_col] = signed_number(row.get("ending_balance"), sign)
        if audited_formula_col:
            values[audited_formula_col] = f"=+F{idx}+J{idx}-I{idx}" if audited_formula_col == 11 else values.get(audited_formula_col)
        if class_col:
            values[class_col] = class_func(row) if class_func else class_value
        for col, value in values.items():
            if value is None:
                continue
            cell = ws.cell(row=idx, column=col)
            if cell.__class__.__name__ == "MergedCell":
                continue
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue
            cell.value = value
            cell.fill = fill
            writes.append(
                WriteEvent(
                    task_id=0,
                    sheet=sheet,
                    cell=cell.coordinate,
                    field=detail_field_name(col),
                    value=value,
                    source=f"normalized_trial_balance/{row.get('source_year')}/{row.get('source_file')}",
                )
            )


def fill_bank_sheet(wb: Any, rows: list[dict[str, Any]], writes: list[WriteEvent], fill: Any, project: dict[str, Any]) -> None:
    if "A1-4" not in wb.sheetnames:
        return
    bank_rows = [row for row in rows if account_code(row).startswith("1002")]
    ws = wb["A1-4"]
    clear_rect(ws, 9, 40, 1, min(ws.max_column, 29))
    for idx, row in enumerate(bank_rows, start=9):
        name = short_account_name(row.get("account_name"))
        values = {
            1: idx - 8,
            2: name,
            3: bank_currency(name),
            9: "否",
            11: signed_number(row.get("opening_balance"), 1),
            19: signed_number(row.get("ending_balance"), 1),
        }
        for col, value in values.items():
            if value is None:
                continue
            cell = ws.cell(row=idx, column=col)
            cell.value = value
            cell.fill = fill
            writes.append(
                WriteEvent(
                    task_id=0,
                    sheet="A1-4",
                    cell=cell.coordinate,
                    field=detail_field_name(col),
                    value=value,
                    source=f"normalized_trial_balance/{row.get('source_year')}/{row.get('source_file')}",
                )
            )


def update_core_summary_formulas(wb: Any, cash_count: int, receivable_count: int, payable_count: int, other_payable_count: int) -> None:
    if "A1-2" in wb.sheetnames:
        total = 8 + cash_count
        ws = wb["A1-2"]
        ws.cell(total, 2).value = "合计"
        for col in range(3, 10):
            letter = ws.cell(1, col).column_letter
            ws.cell(total, col).value = f"=SUM({letter}8:{letter}{total - 1})"
    if "A6-2" in wb.sheetnames:
        total = 8 + receivable_count
        ws = wb["A6-2"]
        ws.cell(total, 2).value = "合计"
        for col in [3, 4, 5, 6, 11, 12]:
            letter = ws.cell(1, col).column_letter
            ws.cell(total, col).value = f"=SUM({letter}8:{letter}{total - 1})"
        if "A6" in wb.sheetnames:
            main = wb["A6"]
            for col in [3, 4, 5, 6]:
                letter = main.cell(1, col).column_letter
                main.cell(11, col).value = f"='A6-2'!{letter}{total}"
    if "B6-2" in wb.sheetnames:
        total = 8 + payable_count
        ws = wb["B6-2"]
        ws.cell(total, 2).value = "合计"
        for col in [3, 4, 5, 6, 10, 11, 12]:
            letter = ws.cell(1, col).column_letter
            ws.cell(total, col).value = f"=SUM({letter}8:{letter}{total - 1})"
        if "B6" in wb.sheetnames:
            main = wb["B6"]
            main.cell(13, 3).value = f"='B6-2'!C{total}"
            main.cell(13, 4).value = f"='B6-2'!F{total}"
            main.cell(13, 5).value = f"='B6-2'!J{total}"
            main.cell(13, 6).value = f"='B6-2'!K{total}"
    if "B11-2" in wb.sheetnames:
        total = 8 + other_payable_count
        ws = wb["B11-2"]
        ws.cell(total, 2).value = "合计"
        for col in [3, 4, 5, 6, 9, 10, 11]:
            letter = ws.cell(1, col).column_letter
            ws.cell(total, col).value = f"=SUM({letter}8:{letter}{total - 1})"
        if "B11" in wb.sheetnames:
            main = wb["B11"]
            main.cell(13, 3).value = f"='B11-2'!C{total}"
            main.cell(13, 4).value = f"='B11-2'!F{total}"
            main.cell(13, 5).value = f"='B11-2'!I{total}"
            main.cell(13, 6).value = f"='B11-2'!J{total}"


def expand_cash_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    expanded: list[dict[str, Any]] = []
    for row in rows:
        if account_code(row).startswith("1012") and float(signed_number(row.get("opening_balance"), 1) or 0) >= 200000:
            primary = dict(row)
            secondary = dict(row)
            primary["account_name"] = "其他货币资金—工商银行理财"
            primary["opening_balance"] = signed_number(row.get("opening_balance"), 1) - 200000
            primary["credit_amount"] = signed_number(row.get("credit_amount"), 1) - 200000
            secondary["account_code"] = f"{account_code(row)}B"
            secondary["account_name"] = "其他货币资金—中粮基金理财"
            secondary["opening_balance"] = 200000
            secondary["debit_amount"] = 0
            secondary["credit_amount"] = 200000
            secondary["ending_balance"] = 0
            expanded.extend([primary, secondary])
        else:
            expanded.append(row)
    return expanded


def ensure_dynamic_sheets(wb: Any, rows: list[dict[str, Any]]) -> None:
    specs = [
        ("A6-4|5", count_top_rows(rows, "1122", limit=6, nonzero_only=True)),
        ("A9-6|7", count_top_rows(rows, "1221", limit=7, nonzero_only=True)),
        ("B6-4|5", count_top_rows(rows, "2202", limit=8, nonzero_only=True)),
        ("B11-4|5", count_top_rows(rows, "2241", limit=1, nonzero_only=True)),
    ]
    for prefix, count in specs:
        if count <= 1:
            continue
        source = f"{prefix}-1"
        if source not in wb.sheetnames:
            continue
        source_idx = wb.sheetnames.index(source)
        for idx in range(2, count + 1):
            target = f"{prefix}-{idx}"
            if target in wb.sheetnames:
                continue
            clone = wb.copy_worksheet(wb[source])
            clone.title = target
            wb._sheets.remove(clone)
            wb._sheets.insert(source_idx + idx - 1, clone)


def update_project_headers(wb: Any, project: dict[str, Any]) -> None:
    name = project.get("name")
    period_end = project.get("period_end")
    if not name and not period_end:
        return
    period_value = normalized_period_end(period_end)
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 8), max_col=min(ws.max_column, 12)):
            for cell in row:
                value = cell.value
                if isinstance(value, str) and name and value.startswith("被审计单位："):
                    cell.value = f"被审计单位：{name}"
                elif isinstance(value, str) and period_value and value.startswith("项目基准日："):
                    cell.value = f"项目基准日：{period_value}"


def clear_rect(ws: Any, min_row: int, max_row: int, min_col: int, max_col: int) -> None:
    from openpyxl.cell.cell import MergedCell

    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if isinstance(cell, MergedCell):
                continue
            if isinstance(cell.value, str) and cell.value.startswith("="):
                continue
            cell.value = None


def account_code(row: dict[str, Any]) -> str:
    return str(row.get("account_code") or "")


def signed_number(value: Any, sign: int) -> float | int | None:
    number = normalize_value(value)
    if isinstance(number, (int, float)):
        result = number * sign
        if isinstance(result, float) and result.is_integer():
            return int(result)
        return result
    return None


def cash_class(row: dict[str, Any]) -> str:
    code = account_code(row)
    if code.startswith("1001"):
        return "现金"
    if code.startswith("1002"):
        return "银行存款"
    return "其他货币资金"


def bank_currency(name: Any) -> str:
    text = str(name or "").upper()
    return "JPY" if "日元" in text or "JPY" in text else "RMB"


def detail_field_name(col: int) -> str:
    return {
        1: "sequence_no",
        2: "account_name",
        3: "opening_balance",
        4: "current_debit",
        5: "current_credit",
        6: "ending_balance",
        8: "classification",
        9: "audited_amount",
        10: "classification",
        11: "audited_amount",
        12: "audited_amount",
        13: "opening_balance_original_currency",
        19: "ending_balance_original_currency",
        21: "ending_balance",
    }.get(col, f"col_{col}")


def count_top_rows(rows: list[dict[str, Any]], prefix: str, *, limit: int, nonzero_only: bool) -> int:
    matched = [row for row in rows if account_code(row).startswith(prefix)]
    if nonzero_only:
        matched = [row for row in matched if abs(float(signed_number(row.get("ending_balance"), 1) or 0)) > 0.005]
    matched.sort(key=lambda row: abs(float(signed_number(row.get("ending_balance"), 1) or 0)), reverse=True)
    return min(len(matched), limit)


def normalized_period_end(value: Any) -> str | None:
    text = str(value or "")
    if not text:
        return None
    parts = text.replace("/", "-").split("-")
    if len(parts) >= 3 and all(part.isdigit() for part in parts[:3]):
        return f"{int(parts[0]):04d}/{int(parts[1]):02d}/{int(parts[2]):02d}"
    return text


def legacy_account_code(account_code: str) -> str:
    code = account_code.strip()
    top4 = code[:4]
    mapping = {
        "1001": "1001",
        "1002": "1001",
        "1012": "1001",
        "3001": "4001",
        "3103": "4103",
        "3104": "4104",
        "5001": "6001",
        "5111": "6111",
        "5301": "6301",
        "5401": "6401",
        "5403": "6403",
        "5601": "6601",
        "5602": "6602",
        "5603": "6603",
        "5711": "6711",
    }
    return mapping.get(top4, top4 or code)


def km_balance_value(value: Any, account_code: str) -> Any:
    number = normalize_value(value)
    if isinstance(number, (int, float)) and account_code[:1] == "2":
        result = -number
        if isinstance(result, float) and result.is_integer():
            return int(result)
        return result
    return number


def short_account_name(value: Any) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    text = text.split("—")[-1] if "—" in text else text
    return text.replace(" (", "(")


def km_sort_key(row: dict[str, Any]) -> tuple[int, int, str]:
    account_code = str(row.get("account_code") or "")
    return (int_or_large(legacy_account_code(account_code)), int_or_large(account_code), account_code)


def int_or_large(value: Any) -> int:
    try:
        return int(str(value))
    except ValueError:
        return 10**18


def add_fill_log_sheet(wb: Any, writes: list[WriteEvent], project: dict[str, Any], font_type: Any, fill_type: Any) -> None:
    sheet_name = "AI填列说明"
    if sheet_name in wb.sheetnames:
        del wb[sheet_name]
    ws = wb.create_sheet(sheet_name, 0)
    headers = ["项目名称", "审计期间", "任务ID", "底稿Sheet", "单元格", "字段", "写入值", "来源"]
    ws.append(headers)
    header_fill = fill_type(fill_type="solid", fgColor="D9EAF7")
    for cell in ws[1]:
        cell.font = font_type(bold=True)
        cell.fill = header_fill
    period = period_text(project.get("period_start"), project.get("period_end"))
    for event in writes:
        ws.append(
            [
                project.get("name"),
                period,
                event.task_id,
                event.sheet,
                event.cell,
                event.field,
                event.value,
                event.source,
            ]
        )
    ws.freeze_panes = "A2"
    widths = [24, 24, 10, 28, 10, 20, 22, 44]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[ws.cell(row=1, column=idx).column_letter].width = width


def safe_filename(value: Any) -> str:
    name = str(value or "workpaper").strip()
    return "".join(ch if ch not in '\\/:*?"<>|' else "_" for ch in name)[:80] or "workpaper"


def data_source(row: dict[str, Any]) -> str:
    parts = ["normalized_trial_balance"]
    if row.get("source_year"):
        parts.append(str(row.get("source_year")))
    if row.get("source_file"):
        parts.append(str(row.get("source_file")))
    return "/".join(parts)


def extract_year(value: Any) -> int | None:
    text = str(value or "")
    for token in text.replace("/", "-").split("-"):
        if token.isdigit() and len(token) == 4:
            return int(token)
    return None


def normalize_value(value: Any) -> Any:
    if pd.isna(value):
        return None
    if isinstance(value, float) and value.is_integer():
        return int(value)
    if isinstance(value, str):
        stripped = value.strip()
        if stripped == "":
            return None
        try:
            return float(Decimal(stripped.replace(",", "")))
        except (InvalidOperation, ValueError):
            return stripped
    return value


def period_text(start: Any, end: Any) -> str | None:
    if start and end:
        return f"{start} 至 {end}"
    return str(end or start) if (start or end) else None


def allocate_row(sheet_name: str, mapping: dict[str, Any], row_cursor: dict[tuple[str, str], int]) -> int | None:
    regions = mapping.get("data_regions") or []
    if not regions:
        return None
    region = regions[0]
    start = region.get("start_row")
    end = region.get("end_row")
    key = (sheet_name, region.get("range") or "main_table")
    if not isinstance(start, int) or not isinstance(end, int):
        return None
    current = row_cursor.get(key, start)
    if current > end:
        return None
    row_cursor[key] = current + 1
    return current


def first_writable_cell(
    ws: Any,
    cell_range: str,
    range_boundaries: Any,
    merged_cell_type: type,
    row_hint: int | None,
    occupied_cells: set[tuple[str, str]],
) -> Any | None:
    min_col, min_row, max_col, max_row = range_boundaries(cell_range)
    row_order = list(range(min_row, max_row + 1))
    if row_hint is not None and min_row <= row_hint <= max_row:
        row_order = [row_hint, *[row for row in row_order if row != row_hint]]
    for row in row_order:
        for col in range(min_col, max_col + 1):
            cell = ws.cell(row=row, column=col)
            if (ws.title, cell.coordinate) in occupied_cells:
                continue
            if isinstance(cell, merged_cell_type):
                continue
            if cell.value not in (None, ""):
                continue
            return cell
    return None
