"""Calls the group's measurement engine (Node) for a batch of sections."""

from __future__ import annotations

import json
import os
import subprocess
from pathlib import Path

HERE = Path(__file__).resolve().parent
SIM_DIR = HERE.parent
BRIDGE = SIM_DIR / "engine" / "sections.mjs"

DEFAULT_REPOS = [
    Path(r"C:\Users\zhang\Doubao\chats\2026-11-30\new-chat\shape-journal"),
    Path(r"C:\Users\zhang\Doubao\chats\2026-11-30\new-chat-1\shape-journal"),
]


def find_repo(explicit: str | None = None) -> Path:
    candidates = [Path(explicit)] if explicit else []
    candidates += DEFAULT_REPOS
    env = os.environ.get("SHAPE_JOURNAL_REPO")
    if env:
        candidates.insert(0, Path(env))
    for path in candidates:
        if (path / "body_measurement" / "viewer_assets" / "src" / "surface_measurement.js").exists():
            return path
    raise FileNotFoundError("shape-journal clone not found; pass --repo or set SHAPE_JOURNAL_REPO")


def measure(repo: Path, vertices, faces, sections: list[dict], timeout: int = 300) -> list[dict]:
    lib = repo / "body_measurement" / "viewer_assets" / "src" / "surface_measurement.js"
    job = {"vertices": vertices, "faces": faces, "sections": sections}
    completed = subprocess.run(
        ["node", str(BRIDGE), str(lib)],
        input=json.dumps(job),
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=timeout,
    )
    if completed.returncode != 0:
        raise RuntimeError(f"engine failed: {completed.stderr[:2000]}")
    return json.loads(completed.stdout)
