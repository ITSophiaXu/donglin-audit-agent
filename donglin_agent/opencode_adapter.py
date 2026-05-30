from __future__ import annotations

import json
import os
import shutil
import subprocess
from datetime import datetime
from pathlib import Path
from typing import Any

from .paths import PATHS


class OpenCodeAdapter:
    """Thin adapter around opencode.

    This repository may run in sandboxes where opencode is not installed. The
    adapter always writes a task package. If a command template is configured,
    it can also dispatch that package to opencode.
    """

    def __init__(self, workspace: Path, command_template: str | None = None):
        self.workspace = workspace
        self.task_dir = workspace / "opencode_tasks"
        self.task_dir.mkdir(parents=True, exist_ok=True)
        load_local_env(PATHS.root / ".env.opencode")
        self.command_template = command_template or os.getenv("DONGLIN_OPENCODE_COMMAND")

    def available(self) -> bool:
        return bool(self.command_template or shutil.which("opencode"))

    def create_task(self, step_key: str, prompt: str, context: dict[str, Any]) -> dict[str, Any]:
        stamp = datetime.now().strftime("%Y%m%dT%H%M%S%f")
        task_path = self.task_dir / f"{stamp}_{step_key}"
        task_path.mkdir(parents=True, exist_ok=True)
        prompt_file = task_path / "prompt.md"
        context_file = task_path / "context.json"
        prompt_file.write_text(prompt, encoding="utf-8")
        context_file.write_text(json.dumps(context, ensure_ascii=False, indent=2), encoding="utf-8")
        result = {
            "status": "queued",
            "task_path": str(task_path),
            "prompt_file": str(prompt_file),
            "context_file": str(context_file),
        }
        if self.command_template:
            command = self.command_template.format(prompt_file=prompt_file, context_file=context_file, task_path=task_path)
            return run_opencode_command(command, task_path, result, shell=True)

        if os.getenv("DONGLIN_OPENCODE_AUTORUN") != "1":
            result["status"] = "prepared_only"
            result["message"] = "OpenCode autorun is disabled; task package was written for later dispatch."
            return result

        if not shutil.which("opencode"):
            result["status"] = "prepared_only"
            result["message"] = "opencode CLI was not found; task package was written for later dispatch."
            return result

        command = ["opencode", "run", "--agent", "donglin-workpaper", "--dir", str(self.workspace), "--file", str(context_file)]
        model = os.getenv("DONGLIN_OPENCODE_MODEL")
        if model:
            command.extend(["--model", model])
        command.append(prompt)
        return run_opencode_command(command, task_path, result, shell=False)


def load_local_env(path: Path) -> None:
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def run_opencode_command(command: str | list[str], task_path: Path, result: dict[str, Any], shell: bool) -> dict[str, Any]:
    timeout = int(os.getenv("DONGLIN_OPENCODE_TIMEOUT_SECONDS", "180"))
    try:
        completed = subprocess.run(
            command,
            shell=shell,
            cwd=PATHS.root,
            capture_output=True,
            text=True,
            timeout=timeout,
        )
    except subprocess.TimeoutExpired as exc:
        (task_path / "stdout.txt").write_text(exc.stdout or "", encoding="utf-8")
        (task_path / "stderr.txt").write_text((exc.stderr or "") + f"\nTIMEOUT after {timeout} seconds\n", encoding="utf-8")
        result["status"] = "timeout"
        result["returncode"] = None
        result["timeout_seconds"] = timeout
        return result
    (task_path / "stdout.txt").write_text(completed.stdout, encoding="utf-8")
    (task_path / "stderr.txt").write_text(completed.stderr, encoding="utf-8")
    result["status"] = "completed" if completed.returncode == 0 else "failed"
    result["returncode"] = completed.returncode
    return result
