from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path


ROOT = Path(__file__).resolve().parents[1]


@dataclass(frozen=True)
class AgentPaths:
    root: Path = ROOT
    app_agents: Path = ROOT / "agents" / "donglin"
    knowledge: Path = ROOT / "knowledge" / "donglin" / "v1"
    workspaces: Path = ROOT / "workspaces"
    database: Path = ROOT / "workspaces" / "donglin_agent.sqlite3"
    extracted_knowledge: Path = ROOT / "outputs" / "audit_workpaper_kb"


PATHS = AgentPaths()
