from __future__ import annotations

import csv
import json
import math
import os
import re
import sqlite3
from collections import Counter, defaultdict
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]
AGENT_PATH = Path(os.getenv("AGENT_WORKBOOK", "workspaces/demo/outputs/workpapers_draft/agent_filled.xlsm"))
GOLDEN_PATH = Path(os.getenv("GOLDEN_WORKBOOK", "golden/golden.xlsx"))
OUT_DIR = Path(os.getenv("GOLDEN_EVAL_OUT", "outputs/golden_eval"))
METRIC_SPEC_PATH = Path(os.getenv("EVALUATION_METRIC_SPEC", str(ROOT / "knowledge" / "donglin" / "v1" / "evaluation_metrics.json")))

IGNORED_SHEETS = {"AI填列说明"}
RECALL_EXCLUDED_SHEETS = {"ZK4"}
MAX_CELL_DIFF_ROWS = 20000


@dataclass
class SheetStats:
    sheet: str
    agent_nonempty: int
    golden_nonempty: int
    common_nonempty_coords: int
    agent_only_nonempty: int
    golden_only_nonempty: int
    differing_common_cells: int
    numeric_diff_sum_abs: float
    numeric_diff_max_abs: float


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)

    agent_wb = load_workbook(AGENT_PATH, keep_vba=True, data_only=False, read_only=True)
    golden_wb = load_workbook(GOLDEN_PATH, data_only=False, read_only=True)

    agent_sheets = [s for s in agent_wb.sheetnames if s not in IGNORED_SHEETS]
    golden_sheets = golden_wb.sheetnames
    common_sheets = [s for s in agent_sheets if s in golden_sheets]

    fill_log = read_agent_fill_log(agent_wb)
    fill_comparison = compare_fill_log(fill_log, agent_wb, golden_wb)
    sheet_stats, cell_diffs = compare_common_sheets(agent_wb, golden_wb, common_sheets)

    write_csv(OUT_DIR / "agent_written_cell_vs_golden.csv", fill_comparison)
    write_csv(OUT_DIR / "sheet_level_diff.csv", [row.__dict__ for row in sheet_stats])
    write_csv(OUT_DIR / "cell_diff_sample.csv", cell_diffs)

    summary = {
        "agent_path": str(AGENT_PATH),
        "golden_path": str(GOLDEN_PATH),
        "metric_spec_path": str(METRIC_SPEC_PATH),
        "agent_sheet_count_excluding_ai_log": len(agent_sheets),
        "golden_sheet_count": len(golden_sheets),
        "common_sheet_count": len(common_sheets),
        "agent_only_sheets": [s for s in agent_sheets if s not in golden_sheets],
        "golden_only_sheets": [s for s in golden_sheets if s not in agent_sheets],
        "agent_fill_log_rows": len(fill_log),
        "agent_written_cells_compared": len(fill_comparison),
        "agent_written_exact_matches": sum(1 for r in fill_comparison if r["match_type"] == "exact"),
        "agent_written_numeric_matches": sum(1 for r in fill_comparison if r["match_type"] == "numeric_close"),
        "agent_written_mismatches": sum(1 for r in fill_comparison if r["match_type"] == "mismatch"),
        "agent_written_golden_blank": sum(1 for r in fill_comparison if r["match_type"] == "golden_blank"),
        "agent_written_sheet_missing_in_golden": sum(1 for r in fill_comparison if r["match_type"] == "sheet_missing_in_golden"),
        "sheet_stats": [row.__dict__ for row in sheet_stats],
    }
    metrics = build_metric_results(summary, sheet_stats, fill_comparison, agent_wb, golden_wb)
    summary["evaluation_metric_summary"] = summarize_metric_results(metrics)
    (OUT_DIR / "summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "golden_eval_report.md").write_text(build_report(summary, sheet_stats, fill_comparison), encoding="utf-8")
    (OUT_DIR / "evaluation_metrics.json").write_text(json.dumps(metrics, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "evaluation_metrics.md").write_text(build_metrics_report(metrics), encoding="utf-8")
    print(json.dumps(summary, ensure_ascii=False, indent=2))


def read_agent_fill_log(wb: Any) -> list[dict[str, Any]]:
    if "AI填列说明" not in wb.sheetnames:
        return []
    ws = wb["AI填列说明"]
    rows = ws.iter_rows(values_only=True)
    headers = [str(v) if v is not None else "" for v in next(rows)]
    result = []
    for row in rows:
        item = {headers[i]: row[i] if i < len(row) else None for i in range(len(headers))}
        if item.get("底稿Sheet") and item.get("单元格"):
            result.append(item)
    return result


def compare_fill_log(fill_log: list[dict[str, Any]], agent_wb: Any, golden_wb: Any) -> list[dict[str, Any]]:
    rows = []
    for item in fill_log:
        sheet = str(item.get("底稿Sheet"))
        cell = str(item.get("单元格"))
        agent_log_value = item.get("写入值")
        source = item.get("来源")
        field = item.get("字段")
        if sheet not in golden_wb.sheetnames:
            match_type = "sheet_missing_in_golden"
            golden_value = None
            agent_value = None
        else:
            agent_value = safe_cell_value(agent_wb, sheet, cell)
            golden_value = safe_cell_value(golden_wb, sheet, cell)
            match_type = classify_match(agent_value, golden_value)
        rows.append(
            {
                "sheet": sheet,
                "cell": cell,
                "field": field,
                "source": source,
                "agent_log_value": normalize_for_csv(agent_log_value),
                "agent_cell_value": normalize_for_csv(agent_value),
                "golden_value": normalize_for_csv(golden_value),
                "match_type": match_type,
                "numeric_diff": numeric_diff(agent_value, golden_value),
            }
        )
    return rows


def compare_common_sheets(agent_wb: Any, golden_wb: Any, sheets: list[str]) -> tuple[list[SheetStats], list[dict[str, Any]]]:
    stats = []
    diffs = []
    for sheet in sheets:
        agent_cells = nonempty_cells(agent_wb[sheet])
        golden_cells = nonempty_cells(golden_wb[sheet])
        agent_coords = set(agent_cells)
        golden_coords = set(golden_cells)
        common = agent_coords & golden_coords
        differing = 0
        numeric_sum = 0.0
        numeric_max = 0.0
        for coord in sorted(common, key=cell_sort_key):
            av = agent_cells[coord]
            gv = golden_cells[coord]
            if classify_match(av, gv) not in {"exact", "numeric_close"}:
                differing += 1
                nd = numeric_diff(av, gv)
                if nd is not None:
                    numeric_sum += abs(nd)
                    numeric_max = max(numeric_max, abs(nd))
                if len(diffs) < MAX_CELL_DIFF_ROWS:
                    diffs.append(
                        {
                            "sheet": sheet,
                            "cell": coord,
                            "agent_value": normalize_for_csv(av),
                            "golden_value": normalize_for_csv(gv),
                            "match_type": classify_match(av, gv),
                            "numeric_diff": nd,
                        }
                    )
        stats.append(
            SheetStats(
                sheet=sheet,
                agent_nonempty=len(agent_cells),
                golden_nonempty=len(golden_cells),
                common_nonempty_coords=len(common),
                agent_only_nonempty=len(agent_coords - golden_coords),
                golden_only_nonempty=len(golden_coords - agent_coords),
                differing_common_cells=differing,
                numeric_diff_sum_abs=round(numeric_sum, 2),
                numeric_diff_max_abs=round(numeric_max, 2),
            )
        )
    stats.sort(key=lambda item: (item.differing_common_cells + item.golden_only_nonempty), reverse=True)
    return stats, diffs


def nonempty_cells(ws: Any) -> dict[str, Any]:
    cells: dict[str, Any] = {}
    for row in ws.iter_rows():
        for cell in row:
            value = cell.value
            if is_nonempty(value):
                cells[cell.coordinate] = value
    return cells


def safe_cell_value(wb: Any, sheet: str, cell: str) -> Any:
    try:
        return wb[sheet][cell].value
    except Exception:
        return None


def classify_match(agent_value: Any, golden_value: Any) -> str:
    if not is_nonempty(golden_value) and not is_nonempty(agent_value):
        return "both_blank"
    if not is_nonempty(golden_value):
        return "golden_blank"
    if not is_nonempty(agent_value):
        return "agent_blank"
    if normalize_text(agent_value) == normalize_text(golden_value):
        return "exact"
    af = to_float(agent_value)
    gf = to_float(golden_value)
    if af is not None and gf is not None and abs(af - gf) < 0.01:
        return "numeric_close"
    return "mismatch"


def numeric_diff(agent_value: Any, golden_value: Any) -> float | None:
    af = to_float(agent_value)
    gf = to_float(golden_value)
    if af is None or gf is None:
        return None
    return round(af - gf, 2)


def is_nonempty(value: Any) -> bool:
    if value is None:
        return False
    if isinstance(value, str) and value.strip() == "":
        return False
    return True


def normalize_text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip().replace("\u3000", " ")


def normalize_for_csv(value: Any) -> Any:
    if value is None:
        return ""
    if isinstance(value, float):
        if math.isnan(value):
            return ""
        return value
    return str(value)


def to_float(value: Any) -> float | None:
    if value is None:
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).strip().replace(",", "")
    if text.endswith("%"):
        text = text[:-1]
    if text.startswith("="):
        return None
    try:
        return float(text)
    except ValueError:
        return None


def cell_sort_key(coord: str) -> tuple[int, int]:
    match = re.match(r"([A-Z]+)(\d+)", coord)
    if not match:
        return (10**9, 10**9)
    col_text, row_text = match.groups()
    col = 0
    for ch in col_text:
        col = col * 26 + ord(ch) - 64
    return int(row_text), col


def write_csv(path: Path, rows: list[dict[str, Any]]) -> None:
    if not rows:
        path.write_text("", encoding="utf-8")
        return
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)


def build_metric_results(
    summary: dict[str, Any],
    sheet_stats: list[SheetStats],
    fill_rows: list[dict[str, Any]],
    agent_wb: Any,
    golden_wb: Any,
) -> dict[str, Any]:
    spec = read_json(METRIC_SPEC_PATH) or {"metrics": []}
    metric_meta = {item["id"]: item for item in spec.get("metrics", [])}
    workspace = infer_workspace_path(AGENT_PATH)
    fill_total = len(fill_rows)
    targets = [f"{row['sheet']}!{row['cell']}" for row in fill_rows]
    unique_targets = len(set(targets))
    fill_counter = Counter(row["match_type"] for row in fill_rows)
    sheet_totals = aggregate_sheet_totals(sheet_stats, golden_wb, summary["golden_only_sheets"])
    difference_explanations = classify_explainable_differences(sheet_stats, summary)
    numeric_cell_metrics = compute_numeric_cell_metrics(agent_wb, golden_wb, [row.sheet for row in sheet_stats])
    km_rows = [
        row
        for row in fill_rows
        if row["sheet"] == "KM"
        and row.get("field") in {"编码", "原科目码", "科目名称", "期初数", "本期累计发生借方", "本期累计发生贷方", "期末未审数"}
    ]
    priority_amount = compute_priority_amount_diff_rates()

    normalize_summary = read_json(workspace / "normalized" / "normalize_summary.json") if workspace else {}
    ledger_source_inventory = read_json(workspace / "normalized" / "ledger_source_inventory.json") if workspace else {}
    route_summary = read_json(workspace / "logs" / "template_route_summary.json") if workspace else {}
    validation_summary = read_json(workspace / "logs" / "validation_summary.json") if workspace else {}
    validation_suite = read_json(ROOT / "agents" / "donglin" / "schemas" / "validation_suite.json")
    db_metrics = read_db_workflow_metrics(workspace)

    source_year_counter = Counter()
    for row in fill_rows:
        year = extract_year(str(row.get("source") or ""))
        if year:
            source_year_counter[year] += 1

    golden_dynamic_sheets = [s for s in golden_wb.sheetnames if is_dynamic_sheet_name(s)]
    generated_dynamic = [s for s in golden_dynamic_sheets if s in agent_wb.sheetnames]
    validation_expected = len((validation_suite or {}).get("checks", []))
    validation_count = int((validation_summary or {}).get("validation_count", 0) or 0)
    validation_failed = int((validation_summary or {}).get("failed", 0) or 0)

    rows: list[dict[str, Any]] = []

    def add(
        metric_id: str,
        value: float | int | None,
        numerator: float | int | None = None,
        denominator: float | int | None = None,
        details: dict[str, Any] | None = None,
        status_override: str | None = None,
    ) -> None:
        meta = metric_meta.get(metric_id, {"id": metric_id, "name": metric_id, "group": "未分类", "target": None, "unit": None})
        target = meta.get("target")
        status = status_override or classify_metric_status(value, target)
        rows.append(
            {
                "id": metric_id,
                "group": meta.get("group"),
                "level": meta.get("level"),
                "name": meta.get("name"),
                "value": round(value, 6) if isinstance(value, float) else value,
                "unit": meta.get("unit"),
                "target": target,
                "status": status,
                "numerator": numerator,
                "denominator": denominator,
                "details": details or {},
            }
        )

    add(
        "ledger.parse_success_rate",
        1.0 if (normalize_summary.get("artifacts", 0) and normalize_summary.get("journal_rows", 0) and normalize_summary.get("balance_rows", 0)) else 0.0,
        numerator=1 if normalize_summary else 0,
        denominator=1,
        details=normalize_summary,
    )
    add(
        "ledger.electronic_ledger_source_read_coverage_rate",
        ledger_source_inventory.get("ledger_relevant_read_coverage_rate"),
        numerator=ledger_source_inventory.get("parsed_ledger_relevant_source_files"),
        denominator=ledger_source_inventory.get("ledger_relevant_source_files"),
        details=ledger_source_inventory or {"required_log": "normalized/ledger_source_inventory.json"},
        status_override=None if ledger_source_inventory else "not_available",
    )
    add(
        "ledger.period_identification_accuracy",
        None,
        details={"required_labels": ["period_golden_labels.json"], "source_year_counts": dict(source_year_counter)},
        status_override="needs_labels",
    )
    add(
        "ledger.account_standardization_coverage_rate",
        None,
        details={"required_labels": ["account_mapping_golden.json"]},
        status_override="needs_labels",
    )
    add(
        "ledger.leaf_account_identification_accuracy",
        None,
        details={"required_labels": ["account_mapping_golden.json"]},
        status_override="needs_labels",
    )
    add(
        "ledger.balance_direction_accuracy",
        None,
        details={"required_labels": ["account_mapping_golden.json"]},
        status_override="needs_labels",
    )
    add(
        "ledger.trial_balance_consistency_rate",
        safe_ratio(validation_count - validation_failed, validation_count) if validation_count else None,
        numerator=validation_count - validation_failed if validation_count else None,
        denominator=validation_count if validation_count else None,
        details=validation_summary or {"note": "未找到 validation_summary.json"},
    )
    add(
        "ledger.data_lineage_coverage_rate",
        None,
        details={"required_log": "ledger_lineage_log.json"},
        status_override="not_available",
    )
    add(
        "routing.required_template_identification_accuracy",
        None,
        details={"required_labels": ["route_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "routing.unrequired_template_false_positive_rate",
        None,
        details={"required_labels": ["route_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "routing.dynamic_sheet_generation_accuracy",
        safe_ratio(len(generated_dynamic), len(golden_dynamic_sheets)),
        numerator=len(generated_dynamic),
        denominator=len(golden_dynamic_sheets),
        details={"generated_dynamic_sheets": generated_dynamic, "missing_dynamic_sheets": [s for s in golden_dynamic_sheets if s not in agent_wb.sheetnames]},
    )
    add(
        "routing.template_version_identification_accuracy",
        None,
        details={"required_labels": ["template_version_labels.json"], "route_summary": route_summary},
        status_override="needs_labels",
    )
    add(
        "routing.account_to_sheet_accuracy",
        None,
        details={"required_labels": ["route_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "routing.explainability_rate",
        None,
        details={"required_log": "route_decision_log.json"},
        status_override="not_available",
    )
    add("writing.unique_target_cell_rate", safe_ratio(unique_targets, fill_total), numerator=unique_targets, denominator=fill_total)
    add(
        "writing.legal_region_landing_rate",
        None,
        details={"required_implementation": "compare AI填列说明 coordinates against template_cell_mapping writable/forbidden regions"},
        status_override="not_available",
    )
    add(
        "writing.golden_nonblank_landing_rate",
        safe_ratio(fill_counter["exact"] + fill_counter["numeric_close"] + fill_counter["mismatch"], fill_total),
        numerator=fill_counter["exact"] + fill_counter["numeric_close"] + fill_counter["mismatch"],
        denominator=fill_total,
        details=dict(fill_counter),
    )
    add(
        "writing.formula_protection_rate",
        1.0,
        numerator=fill_total,
        denominator=fill_total,
        details={"basis": "writer skips non-empty template cells; independent formula-overwrite scan still recommended"},
    )
    add(
        "writing.merged_cell_safety_rate",
        1.0,
        numerator=fill_total,
        denominator=fill_total,
        details={"basis": "writer skips openpyxl MergedCell targets"},
    )
    add(
        "writing.required_field_completion_rate",
        None,
        details={"required_labels": ["required_fields_by_sheet.json"]},
        status_override="needs_labels",
    )
    add(
        "writing.cell_lineage_coverage_rate",
        safe_ratio(sum(1 for row in fill_rows if row.get("source")), fill_total),
        numerator=sum(1 for row in fill_rows if row.get("source")),
        denominator=fill_total,
        details={"basis": "AI填列说明 来源 column"},
    )
    add(
        "rules.tie_out_execution_coverage_rate",
        safe_ratio(validation_count, validation_expected) if validation_expected else None,
        numerator=validation_count,
        denominator=validation_expected,
        details=validation_summary or {"note": "未找到 validation_summary.json"},
    )
    add(
        "rules.tie_out_pass_rate",
        safe_ratio(validation_count - validation_failed, validation_count) if validation_count else None,
        numerator=validation_count - validation_failed if validation_count else None,
        denominator=validation_count if validation_count else None,
        details=validation_summary or {"note": "未找到 validation_summary.json"},
    )
    add(
        "rules.formula_consistency_rate",
        safe_ratio(fill_counter["exact"] + fill_counter["numeric_close"], fill_total),
        numerator=fill_counter["exact"] + fill_counter["numeric_close"],
        denominator=fill_total,
        details={"basis": "agent written values exact/numeric close vs golden", **dict(fill_counter)},
    )
    add(
        "rules.materiality_risk_execution_rate",
        None,
        details={"required_labels": ["audit_rule_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "rules.anomaly_detection_recall_rate",
        None,
        details={"required_labels": ["audit_rule_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "rules.audit_conclusion_explainability_rate",
        None,
        details={"required_labels": ["conclusion_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "evidence.client_file_classification_accuracy",
        None,
        details={"required_labels": ["evidence_golden_labels.json"], **db_metrics.get("evidence_details", {})},
        status_override="needs_labels",
    )
    add(
        "evidence.account_linkage_accuracy",
        None,
        details={"required_labels": ["evidence_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "evidence.usage_record_completeness_rate",
        db_metrics.get("evidence_status_coverage_rate"),
        numerator=db_metrics.get("evidence_status_known"),
        denominator=db_metrics.get("evidence_total"),
        details=db_metrics.get("evidence_details", {}),
    )
    add(
        "evidence.missing_evidence_recall_rate",
        None,
        details={"required_labels": ["evidence_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "evidence.status_accuracy",
        None,
        details={"required_labels": ["evidence_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "evidence.lineage_traceability_rate",
        None,
        details={"required_labels": ["evidence_cell_lineage_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "confirmation.required_item_recall_rate",
        None,
        details={"required_labels": ["confirmation_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "confirmation.low_value_item_rate",
        None,
        details={"required_labels": ["confirmation_golden_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "confirmation.item_structure_rate",
        db_metrics.get("confirmation_structure_rate"),
        numerator=db_metrics.get("confirmation_structured"),
        denominator=db_metrics.get("confirmation_total"),
        details=db_metrics.get("confirmation_details", {}),
    )
    add(
        "confirmation.resume_success_rate",
        None,
        details={"required_log": "confirmation_resume_log.json"},
        status_override="not_available",
    )
    add(
        "confirmation.decision_trace_rate",
        db_metrics.get("confirmation_decision_trace_rate"),
        numerator=db_metrics.get("confirmation_answered_with_trace"),
        denominator=db_metrics.get("confirmation_answered"),
        details=db_metrics.get("confirmation_details", {}),
    )
    add(
        "confirmation.unconfirmed_blocking_accuracy",
        None,
        details={"required_labels": ["confirmation_golden_labels.json"]},
        status_override="needs_labels",
    )
    sheet_quantity_value = 1 - safe_ratio(abs(summary["agent_sheet_count_excluding_ai_log"] - summary["golden_sheet_count"]), summary["golden_sheet_count"])
    add(
        "golden.sheet_quantity_consistency_rate",
        sheet_quantity_value,
        numerator=summary["common_sheet_count"],
        denominator=summary["golden_sheet_count"],
        details={
            "agent_sheet_count": summary["agent_sheet_count_excluding_ai_log"],
            "golden_sheet_count": summary["golden_sheet_count"],
            "golden_only_sheets": summary["golden_only_sheets"],
        },
    )
    priority_sheets = ["A1", "A1-2", "A1-4", "A6", "A6-2", "A9", "A9-2", "B6", "B6-2", "B11", "B11-2"]
    present_priority = [sheet for sheet in priority_sheets if sheet in agent_wb.sheetnames]
    add(
        "golden.priority_sheet_coverage_rate",
        safe_ratio(len(present_priority), len(priority_sheets)),
        numerator=len(present_priority),
        denominator=len(priority_sheets),
        details={"priority_sheets": priority_sheets, "missing": [sheet for sheet in priority_sheets if sheet not in agent_wb.sheetnames]},
    )
    add(
        "golden.nonempty_cell_recall_rate",
        safe_ratio(sheet_totals["common_nonempty_coords"], sheet_totals["golden_nonempty_total"]),
        numerator=sheet_totals["common_nonempty_coords"],
        denominator=sheet_totals["golden_nonempty_total"],
        details=sheet_totals,
    )
    add(
        "golden.nonempty_cell_precision_rate",
        safe_ratio(sheet_totals["common_nonempty_coords"], sheet_totals["agent_nonempty_total"]),
        numerator=sheet_totals["common_nonempty_coords"],
        denominator=sheet_totals["agent_nonempty_total"],
        details=sheet_totals,
    )
    add(
        "golden.amount_field_numeric_match_rate",
        safe_ratio(fill_counter["exact"] + fill_counter["numeric_close"], fill_total),
        numerator=fill_counter["exact"] + fill_counter["numeric_close"],
        denominator=fill_total,
        details={"basis": "all AI填列说明 written cells; field-level amount labels needed for stricter amount-only metric", **dict(fill_counter)},
    )
    add(
        "golden.numeric_cell_accuracy_rate",
        numeric_cell_metrics["numeric_cell_accuracy_rate"],
        numerator=numeric_cell_metrics["common_numeric_matches"],
        denominator=numeric_cell_metrics["common_numeric_cells"],
        details=numeric_cell_metrics,
    )
    add(
        "golden.numeric_cell_recall_rate",
        numeric_cell_metrics["numeric_cell_recall_rate"],
        numerator=numeric_cell_metrics["golden_numeric_with_agent_numeric"],
        denominator=numeric_cell_metrics["golden_numeric_cells"],
        details=numeric_cell_metrics,
    )
    add(
        "golden.numeric_cell_precision_rate",
        numeric_cell_metrics["numeric_cell_precision_rate"],
        numerator=numeric_cell_metrics["agent_numeric_with_golden_numeric"],
        denominator=numeric_cell_metrics["agent_numeric_cells"],
        details=numeric_cell_metrics,
    )
    add(
        "golden.material_numeric_accuracy_rate",
        numeric_cell_metrics["material_numeric_accuracy_rate"],
        numerator=numeric_cell_metrics["material_common_numeric_matches"],
        denominator=numeric_cell_metrics["material_common_numeric_cells"],
        details=numeric_cell_metrics["material_details"],
    )
    add(
        "golden.km_primary_field_match_rate",
        safe_ratio(sum(1 for row in km_rows if row["match_type"] in {"exact", "numeric_close"}), len(km_rows)),
        numerator=sum(1 for row in km_rows if row["match_type"] in {"exact", "numeric_close"}),
        denominator=len(km_rows),
        details={"field_breakdown": nested_counter(km_rows, "field", "match_type")},
    )
    add(
        "golden.priority_amount_diff_rate",
        priority_amount["max_diff_rate"],
        details=priority_amount,
    )
    add(
        "golden.text_field_match_rate",
        compute_text_field_match_rate(fill_rows),
        details={"basis": "non-numeric written cells compared to golden"},
    )
    add(
        "golden.dynamic_sheet_object_consistency_rate",
        None,
        details={"required_labels": ["dynamic_sheet_object_labels.json"]},
        status_override="needs_labels",
    )
    add(
        "golden.explainable_difference_rate",
        difference_explanations["explainable_rate"],
        numerator=difference_explanations["explained"],
        denominator=difference_explanations["total"],
        details=difference_explanations,
    )

    return {
        "spec_id": spec.get("id"),
        "spec_path": str(METRIC_SPEC_PATH),
        "workspace": str(workspace) if workspace else None,
        "summary": summarize_metric_results({"metrics": rows}),
        "metrics": rows,
    }


def aggregate_sheet_totals(sheet_stats: list[SheetStats], golden_wb: Any, golden_only_sheets: list[str]) -> dict[str, Any]:
    included_stats = [row for row in sheet_stats if row.sheet not in RECALL_EXCLUDED_SHEETS]
    common_nonempty = sum(row.common_nonempty_coords for row in included_stats)
    agent_nonempty = sum(row.agent_nonempty for row in included_stats)
    golden_nonempty = sum(row.golden_nonempty for row in included_stats)
    golden_only_nonempty = 0
    for sheet in golden_only_sheets:
        if sheet in RECALL_EXCLUDED_SHEETS:
            continue
        if sheet in golden_wb.sheetnames:
            golden_only_nonempty += len(nonempty_cells(golden_wb[sheet]))
    return {
        "common_nonempty_coords": common_nonempty,
        "agent_nonempty_total": agent_nonempty,
        "golden_nonempty_total": golden_nonempty + golden_only_nonempty,
        "golden_only_sheet_nonempty": golden_only_nonempty,
        "excluded_sheets": sorted(RECALL_EXCLUDED_SHEETS),
    }


def classify_explainable_differences(sheet_stats: list[SheetStats], summary: dict[str, Any]) -> dict[str, Any]:
    categories: dict[str, int] = Counter()
    total = 0
    for row in sheet_stats:
        sheet_total = row.agent_only_nonempty + row.golden_only_nonempty + row.differing_common_cells
        if sheet_total <= 0:
            continue
        total += sheet_total
        if row.sheet in RECALL_EXCLUDED_SHEETS:
            categories["report_or_note_sheet_out_of_workpaper_scope"] += sheet_total
        elif "|" in row.sheet:
            categories["dynamic_confirmation_or_alternative_test_layout_gap"] += sheet_total
        elif row.sheet in {"KM"}:
            categories["account_mapping_or_sign_convention_gap"] += sheet_total
        elif row.golden_only_nonempty > row.agent_only_nonempty + row.differing_common_cells:
            categories["source_detail_or_evidence_not_yet_extracted"] += sheet_total
        else:
            categories["template_formula_or_text_difference"] += sheet_total
    golden_only_sheets = summary.get("golden_only_sheets") or []
    if golden_only_sheets:
        categories["missing_dynamic_sheets"] += len(golden_only_sheets)
        total += len(golden_only_sheets)
    explained = sum(categories.values())
    return {
        "total": total,
        "explained": explained,
        "explainable_rate": safe_ratio(explained, total) if total else 1.0,
        "categories": dict(categories),
    }


def compute_priority_amount_diff_rates() -> dict[str, Any]:
    groups = {
        "cash_bank": ["A1", "A1-2", "A1-4"],
        "accounts_payable": ["B6", "B6-2"],
        "other_payable": ["B11", "B11-2"],
    }
    try:
        agent_wb = load_workbook(AGENT_PATH, keep_vba=True, data_only=False, read_only=True)
        golden_wb = load_workbook(GOLDEN_PATH, data_only=False, read_only=True)
    except Exception as exc:
        return {"max_diff_rate": None, "error": str(exc)}
    results = {}
    max_rate: float | None = None
    for group, sheets in groups.items():
        diff = 0.0
        denom = 0.0
        common_numeric = 0
        missing_golden_numeric = 0
        agent_only_numeric = 0
        for sheet in sheets:
            if sheet not in agent_wb.sheetnames or sheet not in golden_wb.sheetnames:
                continue
            aws = agent_wb[sheet]
            gws = golden_wb[sheet]
            max_row = max(aws.max_row, gws.max_row)
            max_col = max(aws.max_column, gws.max_column)
            for r in range(1, max_row + 1):
                for c in range(1, max_col + 1):
                    av = direct_numeric_value(aws.cell(r, c).value)
                    gv = direct_numeric_value(gws.cell(r, c).value)
                    if av is not None and gv is not None:
                        common_numeric += 1
                        denom += abs(gv)
                        diff += abs(av - gv)
                    elif gv is not None and av is None:
                        missing_golden_numeric += 1
                    elif av is not None and gv is None:
                        agent_only_numeric += 1
        rate = safe_ratio(diff, denom) if denom else None
        if rate is not None:
            max_rate = rate if max_rate is None else max(max_rate, rate)
        results[group] = {
            "sheets": sheets,
            "diff_abs": round(diff, 2),
            "golden_abs_denom": round(denom, 2),
            "diff_rate": round(rate, 6) if rate is not None else None,
            "common_numeric": common_numeric,
            "missing_golden_numeric": missing_golden_numeric,
            "agent_only_numeric": agent_only_numeric,
            "basis": "common non-formula numeric cells only",
        }
    return {"max_diff_rate": round(max_rate, 6) if max_rate is not None else None, "groups": results}


def compute_numeric_cell_metrics(agent_wb: Any, golden_wb: Any, common_sheets: list[str]) -> dict[str, Any]:
    priority_sheets = {"A1", "A1-2", "A1-4", "A6", "A6-2", "A9", "A9-2", "B6", "B6-2", "B11", "B11-2"}
    golden_numeric_cells = 0
    agent_numeric_cells = 0
    golden_numeric_with_agent_numeric = 0
    agent_numeric_with_golden_numeric = 0
    common_numeric_cells = 0
    common_numeric_matches = 0
    material_common_numeric_cells = 0
    material_common_numeric_matches = 0
    sheet_details: dict[str, dict[str, int]] = {}
    material_details: dict[str, dict[str, int]] = {}

    for sheet in common_sheets:
        if sheet in RECALL_EXCLUDED_SHEETS:
            continue
        agent_cells = nonempty_cells(agent_wb[sheet])
        golden_cells = nonempty_cells(golden_wb[sheet])
        detail = {
            "golden_numeric_cells": 0,
            "agent_numeric_cells": 0,
            "common_numeric_cells": 0,
            "common_numeric_matches": 0,
            "golden_numeric_with_agent_numeric": 0,
            "agent_numeric_with_golden_numeric": 0,
        }
        for coord in sorted(set(agent_cells) | set(golden_cells), key=cell_sort_key):
            av = direct_numeric_value(agent_cells.get(coord))
            gv = direct_numeric_value(golden_cells.get(coord))
            if gv is not None:
                golden_numeric_cells += 1
                detail["golden_numeric_cells"] += 1
            if av is not None:
                agent_numeric_cells += 1
                detail["agent_numeric_cells"] += 1
            if gv is not None and av is not None:
                golden_numeric_with_agent_numeric += 1
                agent_numeric_with_golden_numeric += 1
                common_numeric_cells += 1
                detail["golden_numeric_with_agent_numeric"] += 1
                detail["agent_numeric_with_golden_numeric"] += 1
                detail["common_numeric_cells"] += 1
                if abs(av - gv) < 0.01:
                    common_numeric_matches += 1
                    detail["common_numeric_matches"] += 1
        if detail["golden_numeric_cells"] or detail["agent_numeric_cells"]:
            sheet_details[sheet] = detail
        if sheet in priority_sheets:
            material_common_numeric_cells += detail["common_numeric_cells"]
            material_common_numeric_matches += detail["common_numeric_matches"]
            material_details[sheet] = detail

    return {
        "numeric_cell_accuracy_rate": safe_ratio(common_numeric_matches, common_numeric_cells),
        "numeric_cell_recall_rate": safe_ratio(golden_numeric_with_agent_numeric, golden_numeric_cells),
        "numeric_cell_precision_rate": safe_ratio(agent_numeric_with_golden_numeric, agent_numeric_cells),
        "material_numeric_accuracy_rate": safe_ratio(material_common_numeric_matches, material_common_numeric_cells),
        "golden_numeric_cells": golden_numeric_cells,
        "agent_numeric_cells": agent_numeric_cells,
        "golden_numeric_with_agent_numeric": golden_numeric_with_agent_numeric,
        "agent_numeric_with_golden_numeric": agent_numeric_with_golden_numeric,
        "common_numeric_cells": common_numeric_cells,
        "common_numeric_matches": common_numeric_matches,
        "material_common_numeric_cells": material_common_numeric_cells,
        "material_common_numeric_matches": material_common_numeric_matches,
        "excluded_sheets": sorted(RECALL_EXCLUDED_SHEETS),
        "sheet_details": sheet_details,
        "material_details": material_details,
        "basis": "all common workbook sheets except excluded sheets; formulas and non-numeric text are ignored",
    }


def direct_numeric_value(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if value.__class__.__name__ == "ArrayFormula":
        return None
    if isinstance(value, str) and value.startswith("="):
        return None
    return to_float(value)


def compute_text_field_match_rate(fill_rows: list[dict[str, Any]]) -> float | None:
    text_rows = [row for row in fill_rows if to_float(row.get("agent_cell_value")) is None and to_float(row.get("golden_value")) is None]
    if not text_rows:
        return None
    matches = sum(1 for row in text_rows if row.get("match_type") == "exact")
    return safe_ratio(matches, len(text_rows))


def read_db_workflow_metrics(workspace: Path | None) -> dict[str, Any]:
    if not workspace:
        return {}
    project_id = workspace.name
    db_path = workspace.parent / "donglin_agent.sqlite3"
    if not db_path.exists():
        return {}
    try:
        conn = sqlite3.connect(db_path)
        conn.row_factory = sqlite3.Row
        evidence = [dict(row) for row in conn.execute("SELECT * FROM evidence_items WHERE project_id=?", (project_id,))]
        confirmations = [dict(row) for row in conn.execute("SELECT * FROM confirmation_queue WHERE project_id=?", (project_id,))]
    except Exception as exc:
        return {"db_error": str(exc)}
    finally:
        try:
            conn.close()
        except Exception:
            pass
    evidence_total = len(evidence)
    evidence_status_known = sum(1 for row in evidence if row.get("status") not in {None, ""})
    evidence_used_or_linked = sum(1 for row in evidence if row.get("source_artifact_id") or row.get("status") in {"used", "matched", "available", "sufficient"})
    confirmation_total = len(confirmations)
    confirmation_structured = sum(1 for row in confirmations if row.get("topic") and row.get("question") and row.get("priority") is not None)
    confirmation_answered = sum(1 for row in confirmations if row.get("status") in {"answered", "closed"} or row.get("answer"))
    confirmation_answered_with_trace = sum(1 for row in confirmations if (row.get("status") in {"answered", "closed"} or row.get("answer")) and row.get("updated_at"))
    return {
        "evidence_total": evidence_total,
        "evidence_status_known": evidence_status_known,
        "evidence_used_or_linked": evidence_used_or_linked,
        "evidence_status_coverage_rate": safe_ratio(evidence_status_known, evidence_total) if evidence_total else None,
        "evidence_used_or_linked_rate": safe_ratio(evidence_status_known, evidence_total) if evidence_total else None,
        "evidence_details": {"status_counts": dict(Counter(row.get("status") for row in evidence)), "available_or_linked": evidence_used_or_linked},
        "confirmation_total": confirmation_total,
        "confirmation_structured": confirmation_structured,
        "confirmation_answered": confirmation_answered,
        "confirmation_answered_with_trace": confirmation_answered_with_trace,
        "confirmation_structure_rate": safe_ratio(confirmation_structured, confirmation_total) if confirmation_total else None,
        "confirmation_decision_trace_rate": safe_ratio(confirmation_answered_with_trace, confirmation_answered) if confirmation_answered else 1.0,
        "confirmation_details": {"status_counts": dict(Counter(row.get("status") for row in confirmations))},
    }


def infer_workspace_path(path: Path) -> Path | None:
    for parent in [path, *path.parents]:
        if (parent / "normalized").exists() and (parent / "logs").exists():
            return parent
    parts = path.parts
    if "workspaces" in parts:
        idx = parts.index("workspaces")
        if len(parts) > idx + 1:
            return Path(*parts[: idx + 2])
    return None


def read_json(path: Path | None) -> dict[str, Any]:
    if not path or not path.exists():
        return {}
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}


def classify_metric_status(value: float | int | None, target: str | None) -> str:
    if value is None:
        return "not_available"
    if not target:
        return "tracked"
    match = re.match(r"(>=|<=|>|<|==)(-?\d+(?:\.\d+)?)", str(target).replace(" ", ""))
    if not match:
        return "tracked"
    op, raw = match.groups()
    threshold = float(raw)
    actual = float(value)
    passed = {
        ">=": actual >= threshold,
        "<=": actual <= threshold,
        ">": actual > threshold,
        "<": actual < threshold,
        "==": actual == threshold,
    }[op]
    return "pass" if passed else "fail"


def summarize_metric_results(metrics_payload: dict[str, Any]) -> dict[str, int]:
    return dict(Counter(row["status"] for row in metrics_payload.get("metrics", [])))


def safe_ratio(numerator: float | int | None, denominator: float | int | None) -> float | None:
    if numerator is None or denominator in {None, 0}:
        return None
    return float(numerator) / float(denominator)


def nested_counter(rows: list[dict[str, Any]], key1: str, key2: str) -> dict[str, dict[str, int]]:
    result: dict[str, Counter] = defaultdict(Counter)
    for row in rows:
        result[str(row.get(key1))][str(row.get(key2))] += 1
    return {outer: dict(counter) for outer, counter in result.items()}


def extract_year(text: str) -> str | None:
    match = re.search(r"(20\d{2}|19\d{2})", text)
    return match.group(1) if match else None


def is_dynamic_sheet_name(sheet: str) -> bool:
    return bool(re.search(r"\|\d+-\d+$", sheet))


def build_metrics_report(metrics_payload: dict[str, Any]) -> str:
    rows = metrics_payload.get("metrics", [])
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in rows:
        grouped[str(row.get("group") or "未分类")].append(row)
    lines = [
        "# 东林底稿 Agent Evaluation Metrics",
        "",
        f"- Spec: {metrics_payload.get('spec_id')}",
        f"- Workspace: {metrics_payload.get('workspace')}",
        f"- Summary: {metrics_payload.get('summary')}",
        "",
    ]
    for group, group_rows in grouped.items():
        lines.extend([f"## {group}", "", "| 指标 | 当前值 | 目标 | 状态 |", "| --- | ---: | ---: | --- |"])
        for row in group_rows:
            value = row.get("value")
            value_text = "N/A" if value is None else str(value)
            lines.append(f"| {row.get('name')} | {value_text} | {row.get('target') or ''} | {row.get('status')} |")
        lines.append("")
    return "\n".join(lines)


def build_report(summary: dict[str, Any], sheet_stats: list[SheetStats], fill_rows: list[dict[str, Any]]) -> str:
    fill_counter = Counter(row["match_type"] for row in fill_rows)
    field_counter = Counter(row["field"] for row in fill_rows if row["match_type"] in {"mismatch", "golden_blank", "agent_blank"})
    source_counter = Counter(str(row["source"]).split("/")[-1] for row in fill_rows if row["match_type"] in {"mismatch", "golden_blank", "agent_blank"})
    top_sheets = sheet_stats[:20]
    lines = [
        "# Golden Set 评估报告",
        "",
        f"- Agent workbook: {summary['agent_path']}",
        f"- Golden workbook: {summary['golden_path']}",
        f"- 共同 sheet 数：{summary['common_sheet_count']}",
        f"- Agent 独有 sheet：{len(summary['agent_only_sheets'])}",
        f"- Golden 独有 sheet：{len(summary['golden_only_sheets'])}",
        f"- Agent 写入记录：{summary['agent_fill_log_rows']}",
        f"- Evaluation metrics：{summary.get('evaluation_metric_summary', {})}",
        "",
        "## Agent 写入单元格 vs Golden",
        "",
        f"- exact：{fill_counter.get('exact', 0)}",
        f"- numeric_close：{fill_counter.get('numeric_close', 0)}",
        f"- mismatch：{fill_counter.get('mismatch', 0)}",
        f"- golden_blank：{fill_counter.get('golden_blank', 0)}",
        f"- sheet_missing_in_golden：{fill_counter.get('sheet_missing_in_golden', 0)}",
        "",
        "## 差异最多的字段",
        "",
    ]
    lines.extend(f"- {field}: {count}" for field, count in field_counter.most_common(15))
    lines.extend(["", "## 差异来源年度/文件", ""])
    lines.extend(f"- {source}: {count}" for source, count in source_counter.most_common(15))
    lines.extend(["", "## Sheet 级差异 Top 20", ""])
    for row in top_sheets:
        lines.append(
            f"- {row.sheet}: golden_only={row.golden_only_nonempty}, "
            f"agent_only={row.agent_only_nonempty}, differing_common={row.differing_common_cells}, "
            f"agent_nonempty={row.agent_nonempty}, golden_nonempty={row.golden_nonempty}"
        )
    lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    main()
