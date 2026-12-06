#!/usr/bin/env python3
"""Install checked discovery copies without symlinks or administrator privileges."""
from __future__ import annotations

import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import tempfile

MARKER = ".ppt-decks-managed.json"
IDENTITY = "ppt-decks-discovery-copy-v1"
EXCLUDED_DIRS = {"__pycache__", ".pytest_cache", ".venv", "golden", "rendered", "reports"}


def repository_root() -> Path:
    for parent in Path(__file__).resolve().parents:
        if (parent / ".claude" / "skills" / "ppt-decks" / "SKILL.md").is_file():
            return parent
    return Path(__file__).resolve().parents[4]


def inventory(root: Path) -> dict[str, str]:
    result = {}
    for path in sorted(root.rglob("*")):
        relative = path.relative_to(root)
        if any(part in EXCLUDED_DIRS for part in relative.parts):
            continue
        if path.is_symlink():
            raise ValueError(f"Symlinks are not portable: {path}")
        if path.is_file() and path.name != MARKER and path.suffix not in {".pyc", ".pyo"}:
            result[relative.as_posix()] = hashlib.sha256(path.read_bytes()).hexdigest()
    return result


def managed(target: Path) -> dict:
    try:
        marker = json.loads((target / MARKER).read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        raise ValueError(f"Refusing to replace unmarked directory: {target}") from exc
    if marker.get("identity") != IDENTITY or not isinstance(marker.get("files"), dict):
        raise ValueError(f"Unrecognized installation marker: {target}")
    return marker


def install(source: Path, repo: Path, agent: str, check: bool, force: bool) -> bool:
    target = repo / (".claude" if agent == "claude" else ".github") / "skills" / "ppt-decks"
    if source.resolve() == target.resolve():
        print(f"OK canonical {target}")
        return True
    for ancestor in (target, target.parent, target.parent.parent):
        if ancestor.is_symlink():
            raise ValueError(f"Refusing installation through symlink: {ancestor}")
    expected = inventory(source)
    if not (source / "SKILL.md").is_file():
        raise ValueError(f"Missing canonical SKILL.md: {source}")
    previous = managed(target) if target.exists() else None
    actual = inventory(target) if target.exists() else {}
    if check:
        matches = previous is not None and actual == expected
        print(f"{'OK' if matches else 'STALE OR MISSING'} {target}")
        return matches
    if previous is not None and actual != previous["files"] and not force:
        raise ValueError(f"Installed files were edited: {target}. Move changes to the canonical package; use --force only to discard those local edits.")
    if previous is not None and actual == expected:
        print(f"UNCHANGED {target}")
        return True
    target.parent.mkdir(parents=True, exist_ok=True)
    staged = Path(tempfile.mkdtemp(prefix=".ppt-decks-stage-", dir=target.parent))
    backup = None
    try:
        for relative in expected:
            dest = staged / relative
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy2(source / relative, dest)
        (staged / MARKER).write_text(json.dumps({"identity": IDENTITY, "files": expected}, indent=2) + "\n", encoding="utf-8")
        if target.exists():
            backup = Path(tempfile.mkdtemp(prefix=".ppt-decks-backup-", dir=target.parent))
            backup.rmdir()
            os.replace(target, backup)
        try:
            os.replace(staged, target)
        except BaseException:
            if backup is not None:
                os.replace(backup, target)
                backup = None
            raise
        print(f"INSTALLED {target}")
        return True
    finally:
        if staged.exists():
            shutil.rmtree(staged)
        if backup is not None and backup.exists():
            shutil.rmtree(backup)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo", type=Path, default=repository_root())
    parser.add_argument("--source", type=Path, default=repository_root() / ".claude" / "skills" / "ppt-decks")
    parser.add_argument("--agent", choices=("claude", "copilot", "both"), default="copilot")
    parser.add_argument("--check", action="store_true", help="Read-only content parity check; exit 1 on drift")
    parser.add_argument("--force", action="store_true", help="Discard edits in this installer's managed copies")
    args = parser.parse_args()
    try:
        agents = ("claude", "copilot") if args.agent == "both" else (args.agent,)
        results = [install(args.source.resolve(), args.repo.resolve(), agent, args.check, args.force) for agent in agents]
        return 0 if all(results) else 1
    except (OSError, ValueError) as exc:
        parser.exit(2, f"install_skill: {exc}\n")


if __name__ == "__main__":
    raise SystemExit(main())
