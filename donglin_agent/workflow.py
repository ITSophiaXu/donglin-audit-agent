from __future__ import annotations

import json
from pathlib import Path
from typing import Any, Callable

from .db import AgentDB, now
from .evidence import build_evidence_state, seed_required_confirmations
from .knowledge import KnowledgeBase
from .ledger import normalize_ledger
from .opencode_adapter import OpenCodeAdapter
from .router import route_templates
from .rules import execute_rules
from .workpaper_writer import write_workpapers
from .workspace import project_workspace


StepFunc = Callable[[AgentDB, str, KnowledgeBase], dict[str, Any]]


def project_intake(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    seed = seed_required_confirmations(db, project_id)
    project = db.query("SELECT * FROM projects WHERE id=?", [project_id])[0]
    return {"project": project, **seed}


def opencode_review_task(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    base = project_workspace(project_id)
    adapter = OpenCodeAdapter(base)
    context = {
        "project": db.query("SELECT * FROM projects WHERE id=?", [project_id])[0],
        "open_confirmations": db.query("SELECT * FROM confirmation_queue WHERE project_id=? AND status='open'", [project_id]),
        "validation_results": db.query("SELECT * FROM validation_results WHERE project_id=? ORDER BY id DESC LIMIT 50", [project_id]),
        "workpaper_tasks": db.query("SELECT * FROM workpaper_tasks WHERE project_id=? LIMIT 100", [project_id]),
    }
    prompt = f"""# 东林审计底稿 Agent 任务

你是 opencode 执行代理。请基于当前项目 workspace、东林所知识库和数据库状态，完成下一轮底稿自动化建议。

重点：
1. 不覆盖已确认结果。
2. 优先处理高优先级人工确认和校验失败项。
3. 输出可执行的文件修改计划、需要人工确认的问题、下一步任务。

项目ID：{project_id}
"""
    return adapter.create_task("opencode_review", prompt, context)


def workpaper_fill(db: AgentDB, project_id: str, kb: KnowledgeBase) -> dict[str, Any]:
    writer_result = write_workpapers(db, project_id)
    review_task = opencode_review_task(db, project_id, kb)
    return {"writer": writer_result, "opencode_review_task": review_task}


STEP_FUNCTIONS: dict[str, StepFunc] = {
    "project_intake": project_intake,
    "ledger_normalize": lambda db, project_id, kb: normalize_ledger(db, project_id),
    "template_route": lambda db, project_id, kb: route_templates(db, project_id, kb),
    "workpaper_fill": workpaper_fill,
    "calculation_check": lambda db, project_id, kb: execute_rules(db, project_id, kb),
    "evidence_request": lambda db, project_id, kb: build_evidence_state(db, project_id, kb),
    "incremental_update": lambda db, project_id, kb: opencode_review_task(db, project_id, kb),
    "closing_review": lambda db, project_id, kb: opencode_review_task(db, project_id, kb),
}


class WorkflowRunner:
    def __init__(self, db: AgentDB, kb: KnowledgeBase):
        self.db = db
        self.kb = kb
        self.workflow = kb.workflow()

    def run(self, project_id: str, until_step: str | None = None) -> int:
        run_id = self.db.insert(
            "workflow_runs",
            {"project_id": project_id, "status": "running", "started_at": now(), "metadata_json": {"workflow": self.workflow.get("id")}},
        )
        status = "completed"
        summaries: list[dict[str, Any]] = []
        for step in self.workflow["steps"]:
            step_key = step["key"]
            step_id = self.db.insert(
                "workflow_steps",
                {"run_id": run_id, "project_id": project_id, "step_key": step_key, "status": "running", "started_at": now()},
            )
            try:
                func = STEP_FUNCTIONS[step_key]
                result = func(self.db, project_id, self.kb)
                self.db.execute(
                    "UPDATE workflow_steps SET status=?, finished_at=?, summary=?, metadata_json=? WHERE id=?",
                    ["completed", now(), step.get("name", step_key), json.dumps(result, ensure_ascii=False), step_id],
                )
                summaries.append({"step": step_key, "result": result})
            except Exception as exc:
                status = "failed"
                self.db.execute(
                    "UPDATE workflow_steps SET status=?, finished_at=?, summary=?, metadata_json=? WHERE id=?",
                    ["failed", now(), str(exc), json.dumps({"error": repr(exc)}, ensure_ascii=False), step_id],
                )
                break
            if until_step and step_key == until_step:
                status = "paused"
                break
        self.db.execute(
            "UPDATE workflow_runs SET status=?, finished_at=?, metadata_json=? WHERE id=?",
            [status, now(), json.dumps({"summaries": summaries}, ensure_ascii=False), run_id],
        )
        base = project_workspace(project_id)
        (base / "logs" / f"workflow_run_{run_id}.json").write_text(json.dumps({"status": status, "summaries": summaries}, ensure_ascii=False, indent=2), encoding="utf-8")
        return run_id
