from __future__ import annotations

import json
import os
import re
import sqlite3
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any


ROOT = Path(os.getenv("AUDIT_REVIEW_ROOT", Path(__file__).resolve().parents[1]))
KNOWLEDGE_DIR = ROOT / "knowledge" / "donglin" / "v1"
MANIFEST_PATH = KNOWLEDGE_DIR / "knowledge_manifest.json"
METRIC_SPEC_PATH = Path(os.getenv("DONGLIN_RULE_COVERAGE_SPEC", str(KNOWLEDGE_DIR / "donglin_rule_coverage_metrics.json")))
INVENTORY_PATH = Path(os.getenv("DONGLIN_RULE_INVENTORY", str(KNOWLEDGE_DIR / "donglin_rule_inventory.json")))
OUT_DIR = Path(os.getenv("DONGLIN_RULE_COVERAGE_OUT", os.getenv("GOLDEN_EVAL_OUT", str(ROOT / "outputs" / "donglin_rule_coverage"))))


def main() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    workspace = infer_workspace()
    payload = build_rule_coverage(workspace)
    (OUT_DIR / "donglin_rule_coverage.json").write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    (OUT_DIR / "donglin_rule_coverage.md").write_text(build_report(payload), encoding="utf-8")
    print(json.dumps(payload["summary"], ensure_ascii=False, indent=2))


def build_rule_coverage(workspace: Path | None) -> dict[str, Any]:
    spec = read_json(METRIC_SPEC_PATH)
    inventory = read_json(INVENTORY_PATH)
    manifest = read_json(MANIFEST_PATH)
    files = manifest.get("files", {})
    agent_knowledge = read_json(resolve_manifest_path(files.get("agent_knowledge")))
    supplemental_knowledge = read_json(resolve_manifest_path(files.get("supplemental_knowledge")))
    sheet_catalog = read_json(resolve_manifest_path(files.get("template_sheet_catalog")), default=[])
    cell_mapping = read_json(resolve_manifest_path(files.get("template_cell_mapping")))
    type_analysis = read_json(resolve_manifest_path(files.get("template_type_analysis")))
    workflow_definition = read_json(resolve_manifest_path(files.get("workflow_definition")))
    validation_suite = read_json(ROOT / "agents" / "donglin" / "schemas" / "validation_suite.json")

    expected = inventory.get("expected_counts", {})
    source_paths = [Path(path) for path in agent_knowledge.get("sources", {}).values()]
    supplemental_docs = supplemental_knowledge.get("documents", [])
    supplemental_paths = [Path(row.get("path", "")) for row in supplemental_docs if row.get("path")]
    all_source_paths = source_paths + supplemental_paths
    flow_steps = extract_numbered_flow_steps(agent_knowledge.get("source_flow_txt", ""))
    cycles = agent_knowledge.get("cycles", [])
    materials = agent_knowledge.get("materials", [])
    reclassification_rules = agent_knowledge.get("reclassification_rules", [])
    cell_mapping_sheets = cell_mapping.get("sheets", [])
    formula_catalog_sheets = [row for row in sheet_catalog if int(row.get("sample_formula_cells") or 0) > 0]
    formula_mapped_sheets = [row for row in cell_mapping_sheets if row.get("formula_ranges")]
    writable_or_protected_sheets = [row for row in cell_mapping_sheets if row.get("writable_ranges") or row.get("formula_ranges")]
    workflow_steps = workflow_definition.get("steps", [])
    incremental_policy = agent_knowledge.get("incremental_update_policy", {})

    db_payload = read_project_db_payload(workspace)
    route_tasks = db_payload.get("workpaper_tasks", [])
    evidence_items = db_payload.get("evidence_items", [])
    confirmations = db_payload.get("confirmation_queue", [])
    validations = db_payload.get("validation_results", [])
    workflow_step_rows = db_payload.get("workflow_steps", [])
    evidence_summary = read_json(workspace / "logs" / "evidence_state_summary.json") if workspace else {}
    label_files = [
        "route_golden_labels.json",
        "audit_rule_golden_labels.json",
        "evidence_golden_labels.json",
        "confirmation_golden_labels.json",
        "dynamic_sheet_object_labels.json",
    ]

    rows: list[dict[str, Any]] = []
    metric_meta = {item["id"]: item for item in spec.get("metrics", [])}

    def add(
        metric_id: str,
        value: float | int | None,
        numerator: float | int | None = None,
        denominator: float | int | None = None,
        details: dict[str, Any] | None = None,
        status_override: str | None = None,
    ) -> None:
        meta = metric_meta.get(metric_id, {"id": metric_id, "name": metric_id, "group": "未分类"})
        target = meta.get("target")
        rows.append(
            {
                "id": metric_id,
                "group": meta.get("group"),
                "level": meta.get("level"),
                "name": meta.get("name"),
                "value": round(value, 6) if isinstance(value, float) else value,
                "unit": meta.get("unit"),
                "target": target,
                "status": status_override or classify_metric_status(value, target),
                "numerator": numerator,
                "denominator": denominator,
                "details": details or {},
            }
        )

    add(
        "donglin_coverage.source_file_availability_rate",
        safe_ratio(sum(1 for path in all_source_paths if path.exists()), expected.get("source_files")),
        numerator=sum(1 for path in all_source_paths if path.exists()),
        denominator=expected.get("source_files"),
        details={"sources": {str(path): path.exists() for path in all_source_paths}},
    )
    add("donglin_coverage.flow_step_extraction_coverage", safe_ratio(len(flow_steps), expected.get("flow_steps")), len(flow_steps), expected.get("flow_steps"))
    add(
        "donglin_coverage.supplemental_knowledge_availability_rate",
        safe_ratio(sum(1 for path in supplemental_paths if path.exists()), expected.get("supplemental_documents")),
        sum(1 for path in supplemental_paths if path.exists()),
        expected.get("supplemental_documents"),
        details={"documents": supplemental_docs},
    )
    add(
        "donglin_coverage.supplemental_rule_extraction_coverage",
        safe_ratio(len(supplemental_knowledge.get("extracted_rules", [])), expected.get("supplemental_extracted_rules")),
        len(supplemental_knowledge.get("extracted_rules", [])),
        expected.get("supplemental_extracted_rules"),
    )
    add("donglin_coverage.audit_cycle_extraction_coverage", safe_ratio(len(cycles), expected.get("audit_cycles")), len(cycles), expected.get("audit_cycles"))
    add("donglin_coverage.material_requirement_extraction_coverage", safe_ratio(len(materials), expected.get("materials")), len(materials), expected.get("materials"))
    add(
        "donglin_coverage.reclassification_rule_extraction_coverage",
        safe_ratio(len(reclassification_rules), expected.get("reclassification_rules")),
        len(reclassification_rules),
        expected.get("reclassification_rules"),
    )
    add(
        "donglin_coverage.template_catalog_extraction_coverage",
        safe_ratio(len(sheet_catalog), agent_knowledge.get("template_sheet_record_count")),
        len(sheet_catalog),
        agent_knowledge.get("template_sheet_record_count"),
    )
    add(
        "donglin_coverage.template_type_classification_coverage",
        safe_ratio(len(type_analysis.get("classified_records", [])), type_analysis.get("record_total")),
        len(type_analysis.get("classified_records", [])),
        type_analysis.get("record_total"),
    )
    add(
        "donglin_coverage.cell_mapping_sheet_coverage",
        safe_ratio(len(cell_mapping_sheets), len(sheet_catalog)),
        len(cell_mapping_sheets),
        len(sheet_catalog),
    )
    add(
        "donglin_coverage.formula_extraction_coverage",
        safe_ratio(len(formula_mapped_sheets), len(formula_catalog_sheets)),
        len(formula_mapped_sheets),
        len(formula_catalog_sheets),
    )
    add(
        "donglin_coverage.writable_region_extraction_coverage",
        safe_ratio(len(writable_or_protected_sheets), len(sheet_catalog)),
        len(writable_or_protected_sheets),
        len(sheet_catalog),
    )

    expected_workflow_keys = inventory.get("workflow_step_keys", [])
    workflow_keys = [row.get("key") for row in workflow_steps]
    add(
        "donglin_coverage.workflow_rule_structuring_coverage",
        safe_ratio(len(set(workflow_keys) & set(expected_workflow_keys)), len(expected_workflow_keys)),
        len(set(workflow_keys) & set(expected_workflow_keys)),
        len(expected_workflow_keys),
        details={"missing": sorted(set(expected_workflow_keys) - set(workflow_keys))},
    )
    add(
        "donglin_coverage.route_condition_structuring_coverage",
        safe_ratio(sum(1 for row in cycles if row.get("accounts") and row.get("workpapers")), len(cycles)),
        sum(1 for row in cycles if row.get("accounts") and row.get("workpapers")),
        len(cycles),
    )
    add(
        "donglin_coverage.procedure_rule_structuring_coverage",
        safe_ratio(sum(1 for row in cycles if row.get("tests")), len(cycles)),
        sum(1 for row in cycles if row.get("tests")),
        len(cycles),
    )
    add(
        "donglin_coverage.vouching_rule_structuring_coverage",
        safe_ratio(sum(1 for row in cycles if row.get("vouching")), len(cycles)),
        sum(1 for row in cycles if row.get("vouching")),
        len(cycles),
    )
    add(
        "donglin_coverage.evidence_requirement_structuring_coverage",
        safe_ratio(expected.get("evidence_requirements"), len(materials)),
        expected.get("evidence_requirements"),
        len(materials),
        details={"basis": "donglin_agent/evidence.py MATERIALS_BY_CYCLE vs extracted materials"},
    )
    confirmation_topics = inventory.get("confirmation_topics", [])
    code_confirmation_topics = extract_confirmation_topics(ROOT / "donglin_agent" / "evidence.py")
    add(
        "donglin_coverage.confirmation_trigger_structuring_coverage",
        safe_ratio(len(set(code_confirmation_topics) & set(confirmation_topics)), len(confirmation_topics)),
        len(set(code_confirmation_topics) & set(confirmation_topics)),
        len(confirmation_topics),
        details={"missing": sorted(set(confirmation_topics) - set(code_confirmation_topics))},
    )
    audit_trail_fields = incremental_policy.get("required_audit_trail_fields", [])
    add(
        "donglin_coverage.incremental_update_rule_structuring_coverage",
        safe_ratio((1 if incremental_policy.get("principle") else 0) + len(audit_trail_fields), 1 + 5),
        (1 if incremental_policy.get("principle") else 0) + len(audit_trail_fields),
        6,
        details=incremental_policy,
    )

    completed_step_keys = {row.get("step_key") for row in workflow_step_rows if row.get("status") == "completed"}
    add(
        "donglin_coverage.workflow_step_execution_coverage",
        safe_ratio(len(completed_step_keys & set(expected_workflow_keys)), len(expected_workflow_keys)),
        len(completed_step_keys & set(expected_workflow_keys)),
        len(expected_workflow_keys),
        details={"completed": sorted(completed_step_keys), "missing": sorted(set(expected_workflow_keys) - completed_step_keys)},
    )
    add(
        "donglin_coverage.route_task_generation_rate",
        1.0 if route_tasks else 0.0,
        1 if route_tasks else 0,
        1,
        details={"workpaper_task_count": len(route_tasks)},
    )
    explained_route_tasks = sum(1 for row in route_tasks if route_task_has_explanation(row))
    add(
        "donglin_coverage.route_explanation_log_coverage",
        safe_ratio(explained_route_tasks, len(route_tasks)),
        explained_route_tasks,
        len(route_tasks),
    )
    validation_keys = set(inventory.get("validation_check_keys", []))
    executed_validation_keys = {row.get("check_key") for row in validations}
    add(
        "donglin_coverage.validation_suite_execution_coverage",
        safe_ratio(len(validation_keys & executed_validation_keys), len(validation_keys)),
        len(validation_keys & executed_validation_keys),
        len(validation_keys),
        details={"executed": sorted(executed_validation_keys), "missing": sorted(validation_keys - executed_validation_keys), "suite": validation_suite},
    )
    add(
        "donglin_coverage.evidence_requirement_execution_coverage",
        safe_ratio(len(evidence_items), expected.get("evidence_requirements")),
        len(evidence_items),
        expected.get("evidence_requirements"),
    )
    add(
        "donglin_coverage.evidence_matching_execution_rate",
        1.0 if evidence_summary.get("available_input_files", 0) else 0.0,
        1 if evidence_summary.get("available_input_files", 0) else 0,
        1,
        details=evidence_summary or {"note": "未找到 evidence_state_summary.json"},
    )
    db_confirmation_topics = {row.get("topic") for row in confirmations}
    add(
        "donglin_coverage.confirmation_queue_execution_coverage",
        safe_ratio(len(db_confirmation_topics & set(confirmation_topics)), len(confirmation_topics)),
        len(db_confirmation_topics & set(confirmation_topics)),
        len(confirmation_topics),
        details={"present": sorted(db_confirmation_topics), "missing": sorted(set(confirmation_topics) - db_confirmation_topics)},
    )
    visible_confirmation_files = find_visible_confirmation_files(workspace)
    add(
        "donglin_coverage.confirmation_prompt_delivery_coverage",
        1.0 if visible_confirmation_files else 0.0,
        1 if visible_confirmation_files else 0,
        1,
        details={"visible_confirmation_files": [str(path) for path in visible_confirmation_files]},
    )
    blocking_log = read_json(workspace / "logs" / "confirmation_blocking_log.json") if workspace else {}
    add(
        "donglin_coverage.confirmation_decision_gate_coverage",
        1.0 if blocking_log else 0.0,
        1 if blocking_log else 0,
        1,
        details=blocking_log or {"required_log": "confirmation_blocking_log.json"},
    )
    available_labels = [name for name in label_files if workspace and (workspace / "labels" / name).exists()]
    add(
        "donglin_coverage.label_availability_rate",
        safe_ratio(len(available_labels), len(label_files)),
        len(available_labels),
        len(label_files),
        details={"available": available_labels, "missing": [name for name in label_files if name not in available_labels]},
        status_override="needs_labels" if len(available_labels) < len(label_files) else None,
    )

    return {
        "spec_id": spec.get("id"),
        "spec_path": str(METRIC_SPEC_PATH),
        "inventory_id": inventory.get("id"),
        "inventory_path": str(INVENTORY_PATH),
        "workspace": str(workspace) if workspace else None,
        "summary": summarize_metric_results(rows),
        "metrics": rows,
    }


def resolve_manifest_path(raw: str | None) -> Path | None:
    if not raw:
        return None
    path = Path(raw)
    if path.is_absolute():
        return path
    return (KNOWLEDGE_DIR / path).resolve()


def read_json(path: Path | None, default: Any | None = None) -> Any:
    if path is None or not path.exists():
        return {} if default is None else default
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {} if default is None else default


def infer_workspace() -> Path | None:
    explicit = os.getenv("DONGLIN_WORKSPACE")
    if explicit:
        return Path(explicit)
    agent_workbook = os.getenv("AGENT_WORKBOOK")
    if agent_workbook:
        path = Path(agent_workbook)
        for parent in [path, *path.parents]:
            if (parent / "normalized").exists() and (parent / "logs").exists():
                return parent
    fallback = ROOT / "workspaces" / "banmu_gapfix_2025_p0"
    return fallback if fallback.exists() else None


def read_project_db_payload(workspace: Path | None) -> dict[str, list[dict[str, Any]]]:
    if not workspace:
        return {}
    db_path = workspace.parent / "donglin_agent.sqlite3"
    if not db_path.exists():
        return {}
    project_id = workspace.name
    tables = ["workpaper_tasks", "evidence_items", "confirmation_queue", "validation_results", "workflow_steps"]
    payload: dict[str, list[dict[str, Any]]] = {}
    conn = sqlite3.connect(db_path)
    conn.row_factory = sqlite3.Row
    try:
        for table in tables:
            rows = [dict(row) for row in conn.execute(f"SELECT * FROM {table} WHERE project_id=?", (project_id,))]
            payload[table] = rows
    finally:
        conn.close()
    return payload


def extract_numbered_flow_steps(text: str) -> list[str]:
    return re.findall(r"(?m)^\s*(\d+)[.、]", text or "")


def extract_confirmation_topics(path: Path) -> list[str]:
    text = path.read_text(encoding="utf-8") if path.exists() else ""
    return re.findall(r'\(\s*"([^"]+)"\s*,\s*"请确认', text)


def route_task_has_explanation(row: dict[str, Any]) -> bool:
    try:
        metadata = json.loads(row.get("metadata_json") or "{}")
    except Exception:
        metadata = {}
    return bool(metadata.get("match_titles") or metadata.get("headers") or metadata.get("cell_mapping"))


def find_visible_confirmation_files(workspace: Path | None) -> list[Path]:
    if not workspace:
        return []
    candidates: list[Path] = []
    for name in ["open_confirmations.md", "open_confirmations.csv"]:
        for root in [workspace / "outputs", workspace / "outputs" / "reports"]:
            path = root / name
            if path.exists() and path.stat().st_size > 0:
                candidates.append(path)
    return candidates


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


def safe_ratio(numerator: float | int | None, denominator: float | int | None) -> float | None:
    if numerator is None or denominator in {None, 0}:
        return None
    return min(float(numerator) / float(denominator), 1.0)


def summarize_metric_results(rows: list[dict[str, Any]]) -> dict[str, int]:
    return dict(Counter(row["status"] for row in rows))


def build_report(payload: dict[str, Any]) -> str:
    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in payload.get("metrics", []):
        grouped[str(row.get("group") or "未分类")].append(row)
    lines = [
        "# 东林规则覆盖评价",
        "",
        f"- Spec: {payload.get('spec_id')}",
        f"- Inventory: {payload.get('inventory_id')}",
        f"- Workspace: {payload.get('workspace')}",
        f"- Summary: {payload.get('summary')}",
        "",
    ]
    for group, rows in grouped.items():
        lines.extend([f"## {group}", "", "| 指标 | 当前值 | 目标 | 状态 |", "| --- | ---: | ---: | --- |"])
        for row in rows:
            value = row.get("value")
            value_text = "N/A" if value is None else str(value)
            lines.append(f"| {row.get('name')} | {value_text} | {row.get('target') or ''} | {row.get('status')} |")
        lines.append("")
    return "\n".join(lines)


if __name__ == "__main__":
    main()
