from __future__ import annotations

import argparse
import json
from pathlib import Path

from .db import AgentDB, now
from .confirmation import answer_confirmation, list_confirmations, write_confirmation_resume_log, write_open_confirmations_report
from .knowledge import KnowledgeBase
from .paths import PATHS
from .rules import execute_rules
from .workpaper_writer import write_workpapers
from .workspace import create_project, register_artifact
from .workflow import WorkflowRunner


def init_db() -> AgentDB:
    db = AgentDB(PATHS.database)
    manifest = PATHS.knowledge / "knowledge_manifest.json"
    existing = db.query("SELECT id FROM knowledge_versions WHERE id='donglin/v1'")
    if not existing:
        db.insert("knowledge_versions", {"id": "donglin/v1", "manifest_path": str(manifest), "created_at": now()})
    return db


def cmd_init_project(args: argparse.Namespace) -> None:
    db = init_db()
    workspace = create_project(db, args.project_id, args.name, args.accounting_standard, args.period_start, args.period_end)
    if args.input:
        for item in args.input:
            kind, path = parse_input(item)
            register_artifact(db, args.project_id, Path(path), kind)
    print(json.dumps({"project_id": args.project_id, "workspace": str(workspace), "database": str(PATHS.database)}, ensure_ascii=False, indent=2))
    db.close()


def cmd_register_input(args: argparse.Namespace) -> None:
    db = init_db()
    artifact_id = register_artifact(db, args.project_id, Path(args.path), args.kind)
    print(json.dumps({"artifact_id": artifact_id, "project_id": args.project_id}, ensure_ascii=False, indent=2))
    db.close()


def cmd_run(args: argparse.Namespace) -> None:
    db = init_db()
    kb = KnowledgeBase()
    run_id = WorkflowRunner(db, kb).run(args.project_id, args.until_step)
    run = db.query("SELECT * FROM workflow_runs WHERE id=?", [run_id])[0]
    print(json.dumps({"run_id": run_id, "status": run["status"], "project_id": args.project_id}, ensure_ascii=False, indent=2))
    db.close()


def cmd_status(args: argparse.Namespace) -> None:
    db = init_db()
    payload = {
        "project": db.query("SELECT * FROM projects WHERE id=?", [args.project_id]),
        "steps": db.query("SELECT step_key,status,summary,metadata_json FROM workflow_steps WHERE project_id=? ORDER BY id", [args.project_id]),
        "confirmations": db.query("SELECT id,topic,priority,status,question,suggested_answer,answer FROM confirmation_queue WHERE project_id=? ORDER BY priority,id", [args.project_id]),
        "evidence": db.query("SELECT id,cycle_key,evidence_type,status,description FROM evidence_items WHERE project_id=? ORDER BY cycle_key,id", [args.project_id]),
        "validations": db.query("SELECT check_key,severity,status,message FROM validation_results WHERE project_id=? ORDER BY id", [args.project_id]),
        "workpaper_tasks": db.query("SELECT cycle_key,account_name,template_source,sheet_name,task_type,status FROM workpaper_tasks WHERE project_id=? LIMIT 50", [args.project_id]),
    }
    print(json.dumps(payload, ensure_ascii=False, indent=2))
    db.close()


def cmd_write_workpapers(args: argparse.Namespace) -> None:
    db = init_db()
    summary = write_workpapers(db, args.project_id)
    print(json.dumps(summary, ensure_ascii=False, indent=2, default=str))
    db.close()


def cmd_list_confirmations(args: argparse.Namespace) -> None:
    db = init_db()
    report = write_open_confirmations_report(db, args.project_id)
    rows = list_confirmations(db, args.project_id, include_closed=args.all)
    print(json.dumps({"project_id": args.project_id, "confirmations": rows, "report": report}, ensure_ascii=False, indent=2, default=str))
    db.close()


def cmd_answer_confirmation(args: argparse.Namespace) -> None:
    db = init_db()
    result = answer_confirmation(db, args.id, args.answer, status=args.status)
    actions = []
    if args.rerun_affected:
        scope = result.get("affected_scope") or {}
        if "calculation_check" in scope.get("rules", []) or "materiality" in scope.get("rules", []):
            actions.append({"action": "execute_rules", "result": execute_rules(db, result["project_id"], KnowledgeBase())})
        if any(sheet for sheet in scope.get("sheets", []) if sheet.startswith(("A", "B", "C", "D", "Z"))):
            actions.append({"action": "write_workpapers", "result": write_workpapers(db, result["project_id"])})
    report = write_open_confirmations_report(db, result["project_id"])
    resume_log = write_confirmation_resume_log(result["project_id"], result, actions)
    print(json.dumps({"confirmation": result, "actions": actions, "report": report, "resume_log": resume_log}, ensure_ascii=False, indent=2, default=str))
    db.close()


def parse_input(value: str) -> tuple[str, str]:
    if "=" not in value:
        return "customer_file", value
    kind, path = value.split("=", 1)
    return kind, path


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Donglin audit workpaper agent runner")
    sub = parser.add_subparsers(required=True)

    init_project = sub.add_parser("init-project", help="Create a project workspace and DB record")
    init_project.add_argument("--project-id", required=True)
    init_project.add_argument("--name", required=True)
    init_project.add_argument("--accounting-standard")
    init_project.add_argument("--period-start")
    init_project.add_argument("--period-end")
    init_project.add_argument("--input", action="append", help="kind=/path/to/file, e.g. ledger=trial_balance.xlsx")
    init_project.set_defaults(func=cmd_init_project)

    register = sub.add_parser("register-input", help="Register one input file")
    register.add_argument("--project-id", required=True)
    register.add_argument("--kind", required=True, choices=["ledger", "trial_balance", "journal", "customer_file", "evidence"])
    register.add_argument("--path", required=True)
    register.set_defaults(func=cmd_register_input)

    run = sub.add_parser("run", help="Run workflow")
    run.add_argument("--project-id", required=True)
    run.add_argument("--until-step")
    run.set_defaults(func=cmd_run)

    status = sub.add_parser("status", help="Show project state")
    status.add_argument("--project-id", required=True)
    status.set_defaults(func=cmd_status)

    write = sub.add_parser("write-workpapers", help="Fill draft workpapers from routed template cell mappings")
    write.add_argument("--project-id", required=True)
    write.set_defaults(func=cmd_write_workpapers)

    confirmations = sub.add_parser("list-confirmations", help="List pending human confirmations and write open_confirmations report")
    confirmations.add_argument("--project-id", required=True)
    confirmations.add_argument("--all", action="store_true", help="Include answered/closed confirmations")
    confirmations.set_defaults(func=cmd_list_confirmations)

    answer = sub.add_parser("answer-confirmation", help="Answer one human confirmation")
    answer.add_argument("--id", type=int, required=True)
    answer.add_argument("--answer", required=True)
    answer.add_argument("--status", default="answered", choices=["answered", "closed", "open"])
    answer.add_argument("--rerun-affected", action="store_true", help="Rerun only affected writer/rule steps based on the confirmation topic")
    answer.set_defaults(func=cmd_answer_confirmation)
    return parser


def main() -> None:
    parser = build_parser()
    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
