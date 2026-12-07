"""Loader for ``prune-rules.yaml`` — which folders the pruner may delete from.

Kept separate from ``config.toml`` (the export/destination config): you prune a
much narrower set than you archive, and a stray edit here must never touch the
archiving pipeline. Validation is deliberately strict — a delete tool should
refuse an ambiguous rule rather than guess. There is no global age default: every
folder states its own ``age_days`` so nothing is pruned by accident.
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

VALID_MODES = ("soft", "hard")


class PruneConfigError(Exception):
    """Raised when prune-rules.yaml is missing or invalid."""


@dataclass(frozen=True)
class FolderRule:
    path: str          # exact display path, as `folders` prints it ('\/' = literal slash)
    age_days: int      # delete mail received on/before (today - age_days)
    recursive: bool    # also prune every subfolder of path
    delete_mode: str   # resolved: this folder's override, else the global default


@dataclass(frozen=True)
class PruneConfig:
    delete_mode: str
    folders: tuple[FolderRule, ...]
    source_path: Path


def _require_mode(value, where: str) -> str:
    mode = str(value).strip().lower()
    if mode not in VALID_MODES:
        raise PruneConfigError(
            f"{where}: delete_mode must be one of {VALID_MODES}, got {value!r}."
        )
    return mode


def load_prune_config(path: str | Path = "prune-rules.yaml") -> PruneConfig:
    import yaml

    path = Path(path)
    if not path.exists():
        raise PruneConfigError(
            f"Prune rules not found: {path}. Copy prune-rules.example.yaml to "
            f"prune-rules.yaml and fill it in."
        )
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise PruneConfigError(f"{path}: not valid YAML: {exc}") from exc

    if raw is None:
        raise PruneConfigError(f"{path}: file is empty.")
    if not isinstance(raw, dict):
        raise PruneConfigError(f"{path}: top level must be a mapping (key: value).")

    global_mode = _require_mode(raw.get("delete_mode", "soft"), str(path))

    folders_raw = raw.get("folders")
    if not isinstance(folders_raw, list) or not folders_raw:
        raise PruneConfigError(
            f"{path}: 'folders' must be a non-empty list of folder rules."
        )

    rules: list[FolderRule] = []
    seen: set[tuple[str, bool]] = set()
    for i, entry in enumerate(folders_raw):
        where = f"{path} folders[{i}]"
        if not isinstance(entry, dict):
            raise PruneConfigError(f"{where}: each folder must be a mapping.")

        folder_path = str(entry.get("path", "")).strip()
        if not folder_path:
            raise PruneConfigError(f"{where}: 'path' is required.")

        if "age_days" not in entry:
            raise PruneConfigError(
                f"{where} ({folder_path!r}): 'age_days' is required — set the age "
                f"for every folder explicitly."
            )
        try:
            age_days = int(entry["age_days"])
        except (TypeError, ValueError):
            raise PruneConfigError(
                f"{where} ({folder_path!r}): age_days must be a whole number, "
                f"got {entry['age_days']!r}."
            )
        if age_days <= 0:
            raise PruneConfigError(
                f"{where} ({folder_path!r}): age_days must be greater than 0 "
                f"(got {age_days}); a 0-day rule would delete everything archived."
            )

        recursive = bool(entry.get("recursive", False))
        mode = (_require_mode(entry["delete_mode"], where)
                if "delete_mode" in entry else global_mode)

        key = (folder_path, recursive)
        if key in seen:
            raise PruneConfigError(f"{where}: duplicate rule for {folder_path!r}.")
        seen.add(key)

        rules.append(FolderRule(path=folder_path, age_days=age_days,
                                recursive=recursive, delete_mode=mode))

    return PruneConfig(delete_mode=global_mode, folders=tuple(rules),
                       source_path=path)
