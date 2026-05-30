from __future__ import annotations

import hashlib
import shutil
from pathlib import Path

from .db import AgentDB, now
from .paths import PATHS


WORKSPACE_DIRS = [
    "inputs/raw_ledger",
    "inputs/customer_files",
    "inputs/evidence_uploads",
    "normalized",
    "templates",
    "outputs/workpapers_draft",
    "outputs/workpapers_reviewed",
    "outputs/reports",
    "logs",
    "opencode_tasks",
]


def project_workspace(project_id: str) -> Path:
    return PATHS.workspaces / project_id


def ensure_workspace(project_id: str) -> Path:
    base = project_workspace(project_id)
    for rel in WORKSPACE_DIRS:
        (base / rel).mkdir(parents=True, exist_ok=True)
    return base


def create_project(
    db: AgentDB,
    project_id: str,
    name: str,
    accounting_standard: str | None = None,
    period_start: str | None = None,
    period_end: str | None = None,
) -> Path:
    base = ensure_workspace(project_id)
    existing = db.query("SELECT id FROM projects WHERE id=?", [project_id])
    ts = now()
    if existing:
        db.execute(
            "UPDATE projects SET name=?, accounting_standard=?, period_start=?, period_end=?, updated_at=? WHERE id=?",
            [name, accounting_standard, period_start, period_end, ts, project_id],
        )
    else:
        db.insert(
            "projects",
            {
                "id": project_id,
                "name": name,
                "accounting_standard": accounting_standard,
                "period_start": period_start,
                "period_end": period_end,
                "workspace_path": str(base),
                "created_at": ts,
                "updated_at": ts,
            },
        )
    return base


def register_artifact(db: AgentDB, project_id: str, source_path: Path, kind: str, copy_to_inputs: bool = True) -> int:
    source_path = source_path.resolve()
    base = ensure_workspace(project_id)
    dest = source_path
    if copy_to_inputs:
        bucket = "raw_ledger" if kind in {"ledger", "trial_balance", "journal"} else "customer_files"
        dest = base / "inputs" / bucket / source_path.name
        if source_path != dest:
            shutil.copy2(source_path, dest)
    artifact_id = db.insert(
        "artifacts",
        {
            "project_id": project_id,
            "kind": kind,
            "path": str(dest),
            "sha256": file_sha256(dest),
            "metadata_json": {},
            "created_at": now(),
        },
    )
    return artifact_id


def file_sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()
