from __future__ import annotations

import json
from pathlib import Path
from typing import Any

from .paths import PATHS


class KnowledgeBase:
    def __init__(self, manifest_path: Path | None = None):
        self.manifest_path = manifest_path or PATHS.knowledge / "knowledge_manifest.json"
        self.manifest = self._load_json(self.manifest_path)
        self.base_dir = self.manifest_path.parent

    def load(self, key: str) -> Any:
        rel = self.manifest["files"][key]
        path = Path(rel)
        if not path.is_absolute():
            path = (self.base_dir / path).resolve()
        return self._load_json(path)

    def path(self, key: str) -> Path:
        rel = self.manifest["files"][key]
        path = Path(rel)
        return path if path.is_absolute() else (self.base_dir / path).resolve()

    def workflow(self) -> dict[str, Any]:
        return self.load("workflow_definition")

    def cycles(self) -> list[dict[str, Any]]:
        return self.load("agent_knowledge").get("cycles", [])

    def template_catalog(self) -> list[dict[str, Any]]:
        return self.load("template_sheet_catalog")

    def template_cell_mapping(self) -> dict[str, Any]:
        return self.load("template_cell_mapping")

    @staticmethod
    def _load_json(path: Path) -> Any:
        with path.open("r", encoding="utf-8") as f:
            return json.load(f)
