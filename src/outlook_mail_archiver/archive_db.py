"""Direct Postgres read of the archive's Message-ID index.

The Mail-Archiver REST list endpoint omits the Message-ID, so the HTTP index
has to fetch every message's *detail* — ~322k GETs for the Gmail account, hours
behind the archive's rate limiter. The archive is backed by Postgres, where
every Message-ID is a single column; one indexed query returns the whole set in
about a second.

This module is the fast path. It is used only when a connection string is
configured (``[mail_archiver].db_connection`` or ``OMA_ARCHIVE_DB``); the caller
falls back to the HTTP index when it is blank or the database cannot be read, so
a deletion is never gated on a half-read index.

Safety: the query is strictly read-only (a single SELECT) and returns exactly
what the HTTP index would — the set of normalised Message-IDs the archive holds
for ONE account — so the pruner's safety gate (``classify``) is unchanged. The
Message-ID is normalised with the same :func:`_norm` the gate uses, so DB and
IMAP ids compare identically.
"""
from __future__ import annotations

from collections import Counter

from .verify import ArchiveError, ArchiveIndex, _norm, _subj

# The archive's EF-Core schema: schema ``mail_archiver``, table ``ArchivedEmails``,
# account column ``MailAccountId``, id column ``MessageId`` (stored without angle
# brackets). Confirmed live against the instance; pinned here so a query against
# the wrong object fails loudly instead of silently returning nothing.
_SCHEMA = "mail_archiver"
_TABLE = "ArchivedEmails"
_ACCOUNT_COL = "MailAccountId"
_MSGID_COL = "MessageId"
_SUBJECT_COL = "Subject"


def parse_connection_string(conn_str: str) -> dict:
    """Parse a .NET ``Key=Value;...`` connection string into psycopg kwargs.

    Accepts the exact value of the archive container's
    ``ConnectionStrings__DefaultConnection`` so there is nothing to translate by
    hand. Keys are matched case-insensitively; Host/Port/Database/Username/
    Password map to psycopg's host/port/dbname/user/password. A password may
    itself contain ``=`` (split only on the first), and trailing empty segments
    from a dangling ``;`` are ignored.
    """
    raw: dict[str, str] = {}
    for part in conn_str.split(";"):
        part = part.strip()
        if not part or "=" not in part:
            continue
        key, value = part.split("=", 1)
        raw[key.strip().lower()] = value.strip()

    try:
        kw = {
            "host": raw["host"],
            "port": int(raw["port"]),
            "dbname": raw["database"],
            "user": raw["username"],
            "password": raw["password"],
        }
    except KeyError as exc:
        raise ArchiveError(
            f"db_connection is missing the {exc.args[0]!r} field; expected "
            f"Host=...;Port=...;Database=...;Username=...;Password=...") from exc
    except ValueError as exc:
        raise ArchiveError(f"db_connection has a non-numeric Port: {exc}") from exc
    return kw


def account_message_ids(conn_str: str, account_id: int, *,
                        connect_timeout: float = 10.0) -> set[str]:
    """Return the archive's normalised Message-ID set for one account, via SQL.

    Raises :class:`ArchiveError` if psycopg is unavailable or the database cannot
    be read, so the caller can fall back to the HTTP index rather than treat an
    unreadable database as "nothing archived" (which would spare everything —
    safe — but needlessly stop pruning).
    """
    try:
        import psycopg
    except ImportError as exc:  # pragma: no cover - env-dependent
        raise ArchiveError(
            "psycopg is not installed; cannot use the direct-DB prune index. "
            "Install it with: pip install 'psycopg[binary]'") from exc

    kw = parse_connection_string(conn_str)
    query = (f'SELECT "{_MSGID_COL}" FROM {_SCHEMA}."{_TABLE}" '
             f'WHERE "{_ACCOUNT_COL}" = %s AND "{_MSGID_COL}" IS NOT NULL')
    try:
        with psycopg.connect(**kw, connect_timeout=connect_timeout) as conn:
            with conn.cursor() as cur:
                cur.execute(query, (account_id,))
                ids = {_norm(row[0]) for row in cur if row[0]}
    except ArchiveError:
        raise
    except Exception as exc:  # psycopg.Error and any connection failure
        raise ArchiveError(f"archive database read failed: {exc}") from exc
    ids.discard("")
    return ids


def account_index(conn_str: str, account_id: int, *,
                  connect_timeout: float = 10.0) -> ArchiveIndex:
    """Return the archive's full :class:`ArchiveIndex` for one account, via SQL.

    The same thing ``ArchiveClient._http_index`` builds from one API call per
    archived message — the normalised Message-ID set plus the multiset of
    normalised subjects that backs verify's subject fallback — read in a single
    query. This is what lets ``verify`` and ``export --incremental`` run in
    seconds instead of hours, so the sync can be scheduled often.

    Raises :class:`ArchiveError` if psycopg is unavailable or the database cannot
    be read; the caller falls back to the HTTP index.
    """
    try:
        import psycopg
    except ImportError as exc:  # pragma: no cover - env-dependent
        raise ArchiveError(
            "psycopg is not installed; cannot read the archive index from the "
            "database. Install it with: pip install 'psycopg[binary]'") from exc

    kw = parse_connection_string(conn_str)
    query = (f'SELECT "{_MSGID_COL}", "{_SUBJECT_COL}" FROM {_SCHEMA}."{_TABLE}" '
             f'WHERE "{_ACCOUNT_COL}" = %s')
    try:
        with psycopg.connect(**kw, connect_timeout=connect_timeout) as conn:
            with conn.cursor() as cur:
                cur.execute(query, (account_id,))
                rows = cur.fetchall()
    except ArchiveError:
        raise
    except Exception as exc:  # psycopg.Error and any connection failure
        raise ArchiveError(f"archive database read failed: {exc}") from exc
    return index_from_rows(rows)


def index_from_rows(rows) -> ArchiveIndex:
    """Build an :class:`ArchiveIndex` from ``(message_id, subject)`` rows."""
    ids: set[str] = set()
    subjects: Counter = Counter()
    for mid, subject in rows:
        norm = _norm(str(mid)) if mid else ""
        if norm:
            ids.add(norm)
        subj = _subj(str(subject)) if subject else ""
        if subj:
            subjects[subj] += 1
    return ArchiveIndex(message_ids=ids, subject_counts=dict(subjects))
