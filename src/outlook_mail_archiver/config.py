"""Local configuration loader.

Config lives in a git-ignored ``config.toml`` (see ``config.example.toml``). It
holds the destination instance details and the export selection. Nothing loaded
here is ever written into export packages, manifests, or logs.
"""
from __future__ import annotations

import tomllib
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path


class ConfigError(Exception):
    """Raised when the configuration is missing or invalid."""


@dataclass(frozen=True)
class ExportConfig:
    staging_dir: Path
    folders: list[str] = field(default_factory=list)
    date_from: date | None = None
    date_to: date | None = None
    incremental: bool = False
    overlap_days: int = 14
    max_zip_gb: int = 9


@dataclass(frozen=True)
class MailArchiverConfig:
    base_url: str = ""
    import_account_id: int = 0
    import_command: str = ""
    api_key: str = ""
    # Optional direct Postgres connection string (.NET
    # "Host=...;Port=...;Database=...;Username=...;Password=..." form, the same
    # value as the archive container's ConnectionStrings__DefaultConnection).
    # When set, verify, the incremental export and the pruner read the archive
    # Message-ID index straight from the database in one query instead of one
    # API call per archived message; blank falls back to the HTTP index.
    # Overridable via the OMA_ARCHIVE_DB env var.
    db_connection: str = ""


@dataclass(frozen=True)
class GmailConfig:
    """Connection details for the Gmail pruner (the `gmail-prune` command).

    Optional: present only when you prune a Gmail mailbox. The pruner talks to
    Gmail over IMAP (the same protocol Mail-Archiver uses to sync it), so it needs
    the mailbox address, a Gmail *app password* (not the account password), and the
    archive account id that holds this mailbox — the Message-ID gate is checked
    against THAT account's archived mail. The app password may instead be supplied
    via the OMA_GMAIL_APP_PASSWORD environment variable, which wins over the file.
    """
    email: str = ""
    app_password: str = ""
    account_id: int = 0          # archive (Mail-Archiver) account id for this mailbox
    imap_host: str = "imap.gmail.com"
    imap_port: int = 993


@dataclass(frozen=True)
class Config:
    outlook_store: str
    export: ExportConfig
    mail_archiver: MailArchiverConfig
    source_path: Path
    gmail: GmailConfig = field(default_factory=GmailConfig)


def _parse_date(value: str, field_name: str) -> date | None:
    value = (value or "").strip()
    if not value:
        return None
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise ConfigError(f"{field_name} must be ISO yyyy-mm-dd, got {value!r}") from exc


def load_config(path: str | Path = "config.toml") -> Config:
    """Load and validate ``config.toml``.

    Only the fields the requested operation needs are validated hard; e.g. the
    export selection is checked when exporting, not merely on load.
    """
    path = Path(path)
    if not path.exists():
        raise ConfigError(
            f"Config file not found: {path}. Copy config.example.toml to "
            f"config.toml and fill it in."
        )
    with path.open("rb") as fh:
        raw = tomllib.load(fh)

    import os

    outlook = raw.get("outlook", {})
    export = raw.get("export", {})
    archiver = raw.get("mail_archiver", {})
    gmail = raw.get("gmail", {})

    staging = (export.get("staging_dir") or "").strip()
    if not staging:
        raise ConfigError("export.staging_dir is required.")

    folders = [f for f in (export.get("folders") or []) if str(f).strip()]

    return Config(
        outlook_store=(outlook.get("store") or "").strip(),
        export=ExportConfig(
            staging_dir=Path(staging),
            folders=folders,
            date_from=_parse_date(export.get("date_from", ""), "export.date_from"),
            date_to=_parse_date(export.get("date_to", ""), "export.date_to"),
            incremental=bool(export.get("incremental", False)),
            overlap_days=int(export.get("overlap_days", 14) or 14),
            max_zip_gb=int(export.get("max_zip_gb", 9) or 9),
        ),
        mail_archiver=MailArchiverConfig(
            base_url=(archiver.get("base_url") or "").strip(),
            import_account_id=int(archiver.get("import_account_id") or 0),
            import_command=(archiver.get("import_command") or "").strip(),
            api_key=(archiver.get("api_key") or "").strip(),
            # Env var wins, so the DB password need not live in the file.
            db_connection=(os.environ.get("OMA_ARCHIVE_DB")
                           or archiver.get("db_connection") or "").strip(),
        ),
        gmail=GmailConfig(
            email=(gmail.get("email") or "").strip(),
            # Environment variable wins, so the secret need not live in the file.
            app_password=(os.environ.get("OMA_GMAIL_APP_PASSWORD")
                          or gmail.get("app_password") or "").strip(),
            account_id=int(gmail.get("account_id") or 0),
            imap_host=(gmail.get("imap_host") or "imap.gmail.com").strip(),
            imap_port=int(gmail.get("imap_port") or 993),
        ),
        source_path=path,
    )
