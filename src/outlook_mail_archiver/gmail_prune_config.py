"""Loader for ``gmail-prune-rules.yaml`` — which Gmail labels the pruner may
delete from, and how old a message must be.

The Gmail twin of ``prune_config.py``. Same strictness: a delete tool refuses an
ambiguous rule rather than guess, and there is no global age default — every
label states its own ``age_days``. The only shape difference from the Outlook
rules is the key: ``label`` (a Gmail label / IMAP folder name) instead of
``path``, and there is no ``recursive`` option — each rule targets exactly the
one label named (Gmail exposes nested labels as their own folders anyway).
"""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

VALID_MODES = ("soft", "hard")


class GmailPruneConfigError(Exception):
    """Raised when gmail-prune-rules.yaml is missing or invalid."""


@dataclass(frozen=True)
class LabelRule:
    label: str         # Gmail label / IMAP mailbox name, e.g. 'INBOX' or '[Gmail]/All Mail'
    age_days: int      # delete mail received on/before (today - age_days)
    delete_mode: str   # resolved: this label's override, else the global default


@dataclass(frozen=True)
class GmailPruneConfig:
    delete_mode: str
    labels: tuple[LabelRule, ...]
    source_path: Path


def _require_mode(value, where: str) -> str:
    mode = str(value).strip().lower()
    if mode not in VALID_MODES:
        raise GmailPruneConfigError(
            f"{where}: delete_mode must be one of {VALID_MODES}, got {value!r}."
        )
    return mode


def load_gmail_prune_config(
        path: str | Path = "gmail-prune-rules.yaml") -> GmailPruneConfig:
    import yaml

    path = Path(path)
    if not path.exists():
        raise GmailPruneConfigError(
            f"Gmail prune rules not found: {path}. Copy "
            f"gmail-prune-rules.example.yaml to gmail-prune-rules.yaml and fill it in."
        )
    try:
        raw = yaml.safe_load(path.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise GmailPruneConfigError(f"{path}: not valid YAML: {exc}") from exc

    if raw is None:
        raise GmailPruneConfigError(f"{path}: file is empty.")
    if not isinstance(raw, dict):
        raise GmailPruneConfigError(
            f"{path}: top level must be a mapping (key: value).")

    global_mode = _require_mode(raw.get("delete_mode", "soft"), str(path))

    labels_raw = raw.get("labels")
    if not isinstance(labels_raw, list) or not labels_raw:
        raise GmailPruneConfigError(
            f"{path}: 'labels' must be a non-empty list of label rules."
        )

    rules: list[LabelRule] = []
    seen: set[str] = set()
    for i, entry in enumerate(labels_raw):
        where = f"{path} labels[{i}]"
        if not isinstance(entry, dict):
            raise GmailPruneConfigError(f"{where}: each label must be a mapping.")

        label = str(entry.get("label", "")).strip()
        if not label:
            raise GmailPruneConfigError(f"{where}: 'label' is required.")

        if "age_days" not in entry:
            raise GmailPruneConfigError(
                f"{where} ({label!r}): 'age_days' is required — set the age for "
                f"every label explicitly."
            )
        try:
            age_days = int(entry["age_days"])
        except (TypeError, ValueError):
            raise GmailPruneConfigError(
                f"{where} ({label!r}): age_days must be a whole number, "
                f"got {entry['age_days']!r}."
            )
        if age_days <= 0:
            raise GmailPruneConfigError(
                f"{where} ({label!r}): age_days must be greater than 0 "
                f"(got {age_days}); a 0-day rule would delete everything archived."
            )

        mode = (_require_mode(entry["delete_mode"], where)
                if "delete_mode" in entry else global_mode)

        if label in seen:
            raise GmailPruneConfigError(f"{where}: duplicate rule for {label!r}.")
        seen.add(label)

        rules.append(LabelRule(label=label, age_days=age_days, delete_mode=mode))

    return GmailPruneConfig(delete_mode=global_mode, labels=tuple(rules),
                            source_path=path)
