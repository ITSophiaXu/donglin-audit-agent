from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import pandas as pd

from .db import AgentDB, now
from .knowledge import KnowledgeBase
from .workspace import project_workspace


def route_templates(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    base = project_workspace(project_id)
    trial_balance = base / "normalized" / "trial_balance.csv"
    project_rows = db.query("SELECT * FROM projects WHERE id=?", [project_id])
    report_year = extract_year((project_rows[0] if project_rows else {}).get("period_end"))
    catalog = kb.template_catalog()
    cell_mapping_index = build_cell_mapping_index(kb)
    cycles = kb.cycles()
    account_names = collect_account_names(trial_balance, report_year)
    tasks = []
    db.execute("DELETE FROM workpaper_tasks WHERE project_id=?", [project_id])
    for account in account_names:
        cycle = match_cycle(account, cycles)
        matches = match_template(account, catalog)
        for match in matches[:3]:
            cell_mapping = cell_mapping_index.get((match.get("source"), match.get("sheet")), {})
            task = {
                "project_id": project_id,
                "cycle_key": cycle.get("id") if cycle else None,
                "account_name": account,
                "template_source": match.get("source"),
                "sheet_name": match.get("sheet"),
                "task_type": infer_task_type(match),
                "metadata_json": {
                    "match_titles": match.get("titles", []),
                    "headers": match.get("headers", [])[:2],
                    "cell_mapping": summarize_cell_mapping(cell_mapping),
                },
                "created_at": now(),
                "updated_at": now(),
            }
            db.insert("workpaper_tasks", task)
            tasks.append(task)
    if not tasks:
        for cycle in cycles:
            db.insert(
                "workpaper_tasks",
                {
                    "project_id": project_id,
                    "cycle_key": cycle["id"],
                    "account_name": None,
                    "template_source": None,
                    "sheet_name": None,
                    "task_type": "cycle_placeholder",
                    "status": "needs_data",
                    "metadata_json": {"cycle_name": cycle["name"], "workpapers": cycle.get("workpapers", [])},
                    "created_at": now(),
                    "updated_at": now(),
                },
            )
    summary = {"account_count": len(account_names), "task_count": len(tasks)}
    (base / "logs" / "template_route_summary.json").write_text(json.dumps(summary, ensure_ascii=False, indent=2), encoding="utf-8")
    return summary


def build_cell_mapping_index(kb: KnowledgeBase) -> dict[tuple[str | None, str | None], dict[str, Any]]:
    try:
        payload = kb.template_cell_mapping()
    except Exception:
        return {}
    return {(item.get("template_source"), item.get("sheet")): item for item in payload.get("sheets", [])}


def summarize_cell_mapping(item: dict[str, Any]) -> dict[str, Any]:
    if not item:
        return {}
    return {
        "workpaper_type": item.get("workpaper_type"),
        "confidence": item.get("confidence"),
        "metadata_cells": item.get("metadata_cells", [])[:12],
        "data_regions": item.get("data_regions", [])[:3],
        "writable_ranges": item.get("writable_ranges", [])[:30],
        "formula_ranges": item.get("formula_ranges", [])[:20],
        "conclusion_ranges": item.get("conclusion_ranges", [])[:8],
    }


def collect_account_names(trial_balance: Path, report_year: int | None = None) -> list[str]:
    if not trial_balance.exists():
        return []
    df = pd.read_csv(trial_balance)
    if "account_name" not in df:
        return []
    if report_year and "source_year" in df:
        source_year = pd.to_numeric(df["source_year"], errors="coerce")
        df = df[source_year == report_year]
    if "account_code" in df:
        df = leaf_account_rows(df)
    return sorted({str(x).strip() for x in df["account_name"].dropna() if str(x).strip()})


def leaf_account_rows(df: pd.DataFrame) -> pd.DataFrame:
    codes = df["account_code"].astype(str).tolist()
    leaf_mask = [not any(other != code and other.startswith(code) for other in codes) for code in codes]
    return df[leaf_mask]


def extract_year(value: Any) -> int | None:
    text = str(value or "")
    for token in text.replace("/", "-").split("-"):
        if token.isdigit() and len(token) == 4:
            return int(token)
    return None


def match_cycle(account: str, cycles: list[dict[str, Any]]) -> dict[str, Any] | None:
    for cycle in cycles:
        if any(key in account for key in cycle.get("accounts", [])):
            return cycle
    return None


def match_template(account: str, catalog: list[dict[str, Any]]) -> list[dict[str, Any]]:
    scored = []
    for rec in catalog:
        text = " ".join(
            [
                str(rec.get("source", "")),
                str(rec.get("sheet", "")),
                " ".join(rec.get("titles", [])),
                " ".join(" ".join(h.get("values", [])) for h in rec.get("headers", [])),
            ]
        )
        score = 0
        if account in text:
            score += 5
        for token in split_account_tokens(account):
            if token and token in text:
                score += 1
        if score:
            scored.append((score, rec))
    scored.sort(key=lambda item: item[0], reverse=True)
    return [rec for _, rec in scored]


def split_account_tokens(account: str) -> list[str]:
    return [token for token in [account, account.replace("应付帐款", "应付账款"), account[:4], account[:2]] if token]


def infer_task_type(rec: dict[str, Any]) -> str:
    text = f"{rec.get('source', '')} {rec.get('sheet', '')} {rec.get('titles', '')}"
    if "审定表" in text:
        return "audit_schedule"
    if "明细表" in text:
        return "detail_schedule"
    if "程序" in text or "检查" in text:
        return "procedure"
    if "替代测试" in text or "抽凭" in text:
        return "evidence_test"
    return "template_candidate"
