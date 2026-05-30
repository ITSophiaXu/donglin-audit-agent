from __future__ import annotations

import csv
import json
from pathlib import Path
from typing import Any

from .db import AgentDB, now
from .workspace import project_workspace


HIGH_RISK_FIELDS = {
    "audit_adjustment",
    "audit_adjustment_debit",
    "audit_adjustment_credit",
    "reclassification",
    "variance",
    "conclusion",
    "materiality",
    "risk_assessment",
}

TOPIC_SCOPES = {
    "会计政策": {"sheets": ["首页", "X5", "Y1", "Z9", "ZK3.1", "ZK3.2"], "rules": ["ledger_normalize", "template_route", "calculation_check"]},
    "重要性水平": {"sheets": ["Y3", "Y3.2", "Y3.3", "Z8"], "rules": ["materiality", "calculation_check"]},
    "抽凭策略": {"sheets": ["A6-4|5", "A9-6|7", "B6-4|5", "B11-4|5"], "rules": ["vouching"]},
    "往来工商核查": {"sheets": ["A6-99", "A6-2", "A9-2", "B6-2", "B11-2"], "rules": ["counterparty_check", "reclassification"]},
}


def list_confirmations(db: AgentDB, project_id: str, *, include_closed: bool = False) -> list[dict[str, Any]]:
    where = "project_id=?"
    params: list[Any] = [project_id]
    if not include_closed:
        where += " AND status IN ('open','needs_confirmation')"
    rows = db.query(
        f"""
        SELECT id, topic, priority, status, question, suggested_answer, answer, metadata_json, created_at, updated_at
        FROM confirmation_queue
        WHERE {where}
        ORDER BY priority, id
        """,
        params,
    )
    for row in rows:
        row["affected_scope"] = confirmation_scope(row)
    return rows


def answer_confirmation(db: AgentDB, confirmation_id: int, answer: str, *, status: str = "answered") -> dict[str, Any]:
    rows = db.query("SELECT * FROM confirmation_queue WHERE id=?", [confirmation_id])
    if not rows:
        raise ValueError(f"未找到 confirmation id={confirmation_id}")
    row = rows[0]
    metadata = parse_json(row.get("metadata_json")) | {"answered_at": now(), "affected_scope": confirmation_scope(row)}
    db.update(
        "confirmation_queue",
        {"answer": answer, "status": status, "metadata_json": metadata, "updated_at": now()},
        "id=?",
        [confirmation_id],
    )
    db.insert(
        "change_logs",
        {
            "project_id": row["project_id"],
            "actor": "donglin_agent.confirmation",
            "action": "answer_confirmation",
            "target": f"confirmation_queue:{confirmation_id}",
            "before_json": row,
            "after_json": {"answer": answer, "status": status, "metadata": metadata},
            "created_at": now(),
        },
    )
    return {"id": confirmation_id, "project_id": row["project_id"], "topic": row["topic"], "status": status, "affected_scope": metadata["affected_scope"]}


def open_high_risk_confirmations(db: AgentDB, project_id: str) -> list[dict[str, Any]]:
    return db.query(
        """
        SELECT id, topic, priority, status, question, suggested_answer, answer, metadata_json
        FROM confirmation_queue
        WHERE project_id=? AND priority<=1 AND status IN ('open','needs_confirmation')
        ORDER BY priority, id
        """,
        [project_id],
    )


def should_block_high_risk_field(db: AgentDB, project_id: str, field: str) -> tuple[bool, list[dict[str, Any]]]:
    if field not in HIGH_RISK_FIELDS:
        return False, []
    blockers = open_high_risk_confirmations(db, project_id)
    return bool(blockers), blockers


def write_open_confirmations_report(db: AgentDB, project_id: str) -> dict[str, Any]:
    base = project_workspace(project_id)
    report_dir = base / "outputs" / "reports"
    report_dir.mkdir(parents=True, exist_ok=True)
    rows = list_confirmations(db, project_id, include_closed=False)
    md_path = report_dir / "open_confirmations.md"
    csv_path = report_dir / "open_confirmations.csv"

    lines = [
        "# 待人工确认事项",
        "",
        f"- Project: `{project_id}`",
        f"- Open confirmations: {len(rows)}",
        "",
        "| ID | 优先级 | 主题 | 状态 | 问题 | 影响范围 |",
        "| ---: | ---: | --- | --- | --- | --- |",
    ]
    for row in rows:
        scope = row.get("affected_scope") or {}
        scope_text = f"sheets={','.join(scope.get('sheets', []))}; rules={','.join(scope.get('rules', []))}"
        question = str(row.get("question") or "").replace("|", "\\|")
        lines.append(f"| {row['id']} | {row['priority']} | {row['topic']} | {row['status']} | {question} | {scope_text} |")
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")

    with csv_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=["id", "priority", "topic", "status", "question", "affected_sheets", "affected_rules"])
        writer.writeheader()
        for row in rows:
            scope = row.get("affected_scope") or {}
            writer.writerow(
                {
                    "id": row.get("id"),
                    "priority": row.get("priority"),
                    "topic": row.get("topic"),
                    "status": row.get("status"),
                    "question": row.get("question"),
                    "affected_sheets": ",".join(scope.get("sheets", [])),
                    "affected_rules": ",".join(scope.get("rules", [])),
                }
            )
    return {"open_count": len(rows), "markdown": str(md_path), "csv": str(csv_path)}


def write_confirmation_blocking_log(project_id: str, blocked: list[dict[str, Any]]) -> dict[str, Any]:
    base = project_workspace(project_id)
    path = base / "logs" / "confirmation_blocking_log.json"
    payload = {"project_id": project_id, "blocked_count": len(blocked), "blocked": blocked, "created_at": now()}
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return {"path": str(path), "blocked_count": len(blocked)}


def write_confirmation_resume_log(project_id: str, confirmation_result: dict[str, Any], actions: list[dict[str, Any]]) -> dict[str, Any]:
    base = project_workspace(project_id)
    path = base / "logs" / "confirmation_resume_log.json"
    existing = parse_json(path.read_text(encoding="utf-8")) if path.exists() else {"runs": []}
    existing.setdefault("runs", []).append({"confirmation": confirmation_result, "actions": actions, "created_at": now()})
    path.write_text(json.dumps(existing, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return {"path": str(path), "actions": actions}


def confirmation_scope(row: dict[str, Any]) -> dict[str, list[str]]:
    metadata = parse_json(row.get("metadata_json"))
    if metadata.get("affected_scope"):
        return metadata["affected_scope"]
    return TOPIC_SCOPES.get(str(row.get("topic") or ""), {"sheets": [], "rules": []})


def parse_json(value: Any) -> dict[str, Any]:
    if isinstance(value, dict):
        return value
    if not value:
        return {}
    try:
        return json.loads(str(value))
    except Exception:
        return {}
