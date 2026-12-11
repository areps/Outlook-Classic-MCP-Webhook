"""Bounded discovery of local PST files that are not mounted in Outlook."""

from __future__ import annotations

import os
from pathlib import Path
from typing import Any, Iterable


def _normalise(path: str | Path) -> str:
    return os.path.normcase(os.path.abspath(os.fspath(path)))


def default_search_roots() -> list[Path]:
    roots: list[Path] = []
    configured = os.environ.get("OUTLOOK_MCP_PST_ROOTS", "")
    if configured:
        roots.extend(
            Path(part).expanduser() for part in configured.split(os.pathsep) if part
        )
    else:
        roots.extend(
            [
                Path.home() / "Documents" / "Outlook Files",
                Path.home() / "AppData" / "Local" / "Microsoft" / "Outlook",
            ]
        )
    unique: list[Path] = []
    seen: set[str] = set()
    for root in roots:
        key = _normalise(root)
        if key not in seen:
            seen.add(key)
            unique.append(root)
    return unique


def discover_unmounted_psts(
    mounted_paths: Iterable[str],
    *,
    roots: Iterable[Path] | None = None,
    max_depth: int = 2,
) -> tuple[list[dict[str, Any]], list[str]]:
    """Find ``.pst`` files under known Outlook data directories.

    This never mounts, opens, modifies, or deletes a PST. It only reports
    files that are present on disk and whether Outlook already has them
    mounted. OST files are deliberately excluded: they are tied to an
    Exchange profile and are not independently mountable archives.
    """
    mounted = {_normalise(path) for path in mounted_paths if path}
    found: list[dict[str, Any]] = []
    warnings: list[str] = []

    def walk(directory: Path, depth: int) -> None:
        try:
            entries = list(os.scandir(directory))
        except (FileNotFoundError, NotADirectoryError):
            return
        except OSError as exc:
            warnings.append(f"Could not scan {directory}: {exc}")
            return

        for entry in entries:
            try:
                if entry.is_dir(follow_symlinks=False):
                    if depth < max_depth:
                        walk(Path(entry.path), depth + 1)
                    continue
                if not entry.is_file(follow_symlinks=False):
                    continue
                if not entry.name.lower().endswith(".pst"):
                    continue
                path = Path(entry.path)
                normalised = _normalise(path)
                found.append(
                    {
                        "name": path.stem,
                        "path": str(path),
                        "size_bytes": entry.stat(follow_symlinks=False).st_size,
                        "mounted": normalised in mounted,
                    }
                )
            except OSError as exc:
                warnings.append(f"Could not inspect {entry.path}: {exc}")

    for root in roots if roots is not None else default_search_roots():
        walk(root, 0)

    # Preserve one entry per path, sorted with mounted stores first.
    unique: dict[str, dict[str, Any]] = {}
    for item in found:
        unique[_normalise(item["path"])] = item
    ordered = sorted(
        unique.values(), key=lambda item: (not item["mounted"], item["path"].lower())
    )
    return ordered, warnings
