"""The Gmail pruner: delete OLD mail from chosen Gmail labels, but ONLY messages
already confirmed in the archive by exact Message-ID.

This is the Gmail twin of ``prune.py`` and deliberately shares its safety core:

  * ``classify`` (imported from ``prune``) is the gate — a message is deleted ONLY
    when it is both older than the cutoff AND its exact Message-ID is in the
    archive. No subject/date fallback.
  * the archive Message-ID index comes from the SAME ``build_index`` the Outlook
    pruner uses, keyed on the GMAIL account id — one Postgres query when a
    db_connection is configured, else the live-and-cached HTTP index.
  * the mailbox pass talks to Gmail over IMAP (the protocol Mail-Archiver already
    syncs it with) instead of Outlook COM: enumerate the aged messages in each
    label, read each one's INTERNALDATE and Message-ID (read-only, BODY.PEEK so
    nothing is marked read), classify, and in ``--apply`` mode soft-delete the
    confirmed-and-old ones by moving them to Gmail's Trash (30-day recovery).

Scanning is pre-filtered by date on the server (``UID SEARCH BEFORE``) so only
aged candidates are ever fetched — a label's full size is still reported, but we
never pull tens of thousands of recent headers just to count them.

The IMAP response parsing is factored into pure helpers (``_parse_fetch_meta``,
``_parse_list_mailbox``, ``_parse_list_attrs``, ``_imap_date``) that are unit
tested, and the run functions take a mailbox object so the whole flow can be
exercised against a fake IMAP connection with no network.
"""
from __future__ import annotations

import email
import imaplib
import re
import time
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta

from .prune import (DELETE, KEEP_NO_DATE, KEEP_NO_MSGID, KEEP_NOT_ARCHIVED,
                    KEEP_TOO_NEW, _index_cache_path, build_index, classify,
                    cutoff_date)
from .verify import ArchiveClient

_MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun",
           "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")


class GmailError(Exception):
    """Fatal Gmail problem (config/connect/login). The caller aborts; nothing is
    deleted on a run that could not even reach the mailbox."""


class _MailboxOpError(Exception):
    """A per-label or per-message IMAP failure. Caught and recorded, never fatal:
    an unselectable label or a failed delete is reported and skipped, so it can
    never cause a wrong deletion."""


# --------------------------------------------------------------------------- #
# Pure helpers (no network) — unit tested.
# --------------------------------------------------------------------------- #

def _imap_date(d: date) -> str:
    """IMAP date literal ``DD-Mon-YYYY`` with English months, locale-independent.

    ``strftime('%b')`` is locale-dependent, which would silently break SEARCH on a
    non-English system; build it by hand instead.
    """
    return f"{d.day:02d}-{_MONTHS[d.month - 1]}-{d.year:04d}"


def _quote(mailbox: str) -> str:
    """Quote a mailbox name for an IMAP command (always — safe for INBOX too)."""
    return '"' + mailbox.replace("\\", "\\\\").replace('"', '\\"') + '"'


def _as_str(value) -> str:
    if isinstance(value, bytes):
        return value.decode("utf-8", "replace")
    return str(value)


def _parse_list_attrs(line: str) -> tuple[str, ...]:
    """Attributes from a LIST response line, e.g. ``(\\HasNoChildren \\Trash)``."""
    m = re.match(r"\s*\(([^)]*)\)", line)
    return tuple(m.group(1).split()) if m else ()


def _parse_list_mailbox(line: str) -> str:
    """The mailbox name from a LIST response line: the final (maybe quoted) token."""
    s = line.strip()
    m = re.search(r'"((?:[^"\\]|\\.)*)"\s*$', s)
    if m:
        return m.group(1).replace('\\"', '"').replace("\\\\", "\\")
    return s.rsplit(" ", 1)[-1] if " " in s else s


def _extract_message_id(body) -> str:
    """Pull the Message-ID header out of a fetched header blob (raw, with <>)."""
    if not body:
        return ""
    if isinstance(body, str):
        body = body.encode("utf-8", "replace")
    try:
        msg = email.message_from_bytes(body)
    except Exception:
        return ""
    return (msg.get("Message-ID") or msg.get("Message-Id") or "").strip()


def _parse_fetch_meta(data) -> list[tuple[int, datetime | None, str]]:
    """Parse a ``UID FETCH (INTERNALDATE BODY[HEADER.FIELDS (MESSAGE-ID)])``
    response into ``(uid, received, message_id)`` triples.

    ``data`` is imaplib's response list: each message is a 2-tuple whose first
    element carries ``UID`` and ``INTERNALDATE`` and whose second element is the
    header blob; interleaved non-tuple items (the trailing ``)``) are ignored.
    """
    out: list[tuple[int, datetime | None, str]] = []
    for item in data:
        if not isinstance(item, tuple) or len(item) < 2:
            continue
        meta, body = item[0], item[1]
        meta_s = _as_str(meta)
        m = re.search(r"UID\s+(\d+)", meta_s)
        if not m:
            continue
        uid = int(m.group(1))
        received = None
        try:
            tt = imaplib.Internaldate2tuple(
                meta if isinstance(meta, (bytes, bytearray)) else meta_s.encode())
            if tt:
                received = datetime.fromtimestamp(time.mktime(tt))
        except Exception:
            received = None
        out.append((uid, received, _extract_message_id(body)))
    return out


def _chunks(seq, n):
    for i in range(0, len(seq), n):
        yield seq[i:i + n]


# --------------------------------------------------------------------------- #
# IMAP mailbox wrapper. The run functions duck-type against this, so tests can
# pass a fake with the same methods and never touch the network.
# --------------------------------------------------------------------------- #

class GmailMailbox:
    def __init__(self, conn, fetch_batch: int = 500):
        self._conn = conn
        self._fetch_batch = fetch_batch
        caps = getattr(conn, "capabilities", ()) or ()
        self.capabilities = tuple(_as_str(c).upper() for c in caps)
        self._trash: str | None = None
        # Gmail's own extension (X-GM-EXT-1) lets us move a message to Trash by
        # adding the special \Trash label, which works even when the Trash
        # mailbox is hidden from IMAP (Settings > Labels > "Show in IMAP"). On a
        # restricted account the Trash folder is NOT listed and COPY to
        # [Gmail]/Trash fails with [NONEXISTENT]/[TRYCREATE], so prefer the label.
        self.has_gm_labels = "X-GM-EXT-1" in self.capabilities
        self.can_move = "MOVE" in self.capabilities
        self.has_uidplus = "UIDPLUS" in self.capabilities
        # A plain EXPUNGE at end-of-label is only needed for the COPY+\Deleted
        # fallback (no Gmail label move, no MOVE, and no per-UID UID EXPUNGE).
        self.deferred_expunge = (not self.has_gm_labels and not self.can_move
                                 and not self.has_uidplus)

    def _list(self):
        typ, data = self._conn.list()
        if typ != "OK":
            raise _MailboxOpError(f"LIST failed: {_first(data)}")
        return [_as_str(line) for line in (data or []) if line]

    def trash_folder(self) -> str:
        if self._trash:
            return self._trash
        trash = None
        try:
            for line in self._list():
                if "\\Trash" in _parse_list_attrs(line):
                    trash = _parse_list_mailbox(line)
                    break
        except _MailboxOpError:
            trash = None
        self._trash = trash or "[Gmail]/Trash"
        return self._trash

    def list_selectable_labels(self) -> list[tuple[str, tuple[str, ...]]]:
        out = []
        for line in self._list():
            attrs = _parse_list_attrs(line)
            if "\\Noselect" in attrs:        # containers like "[Gmail]" aren't mailboxes
                continue
            out.append((_parse_list_mailbox(line), attrs))
        return out

    def select(self, label: str, readonly: bool = True) -> int:
        typ, data = self._conn.select(_quote(label), readonly=readonly)
        if typ != "OK":
            raise _MailboxOpError(f"cannot select {label!r}: {_first(data)}")
        try:
            return int(data[0])
        except (TypeError, ValueError, IndexError):
            return 0

    def search_before(self, imap_date: str) -> list[int]:
        typ, data = self._conn.uid("SEARCH", None, "BEFORE", imap_date)
        if typ != "OK":
            raise _MailboxOpError(f"SEARCH failed: {_first(data)}")
        raw = _as_str(data[0] if data else "")
        return [int(x) for x in raw.split()] if raw.strip() else []

    def fetch_meta(self, uids) -> list[tuple[int, datetime | None, str]]:
        out: list[tuple[int, datetime | None, str]] = []
        for chunk in _chunks(list(uids), self._fetch_batch):
            uidset = ",".join(str(u) for u in chunk)
            typ, data = self._conn.uid(
                "FETCH", uidset,
                "(INTERNALDATE BODY.PEEK[HEADER.FIELDS (MESSAGE-ID)])")
            if typ != "OK":
                raise _MailboxOpError(f"FETCH failed: {_first(data)}")
            out.extend(_parse_fetch_meta(data))
        return out

    def trash_uid(self, uid: int) -> None:
        """Soft-delete one message: move it to Trash (30-day recovery).

        On Gmail (X-GM-EXT-1) this adds the special ``\\Trash`` label, which moves
        the message to Trash without needing the Trash mailbox to be visible over
        IMAP. Otherwise it falls back to UID MOVE, or COPY to Trash + ``\\Deleted``
        with the expunge per-UID (UIDPLUS) or deferred to a plain EXPUNGE the
        caller runs once per label.
        """
        if self.has_gm_labels:
            typ, data = self._conn.uid("STORE", str(uid), "+X-GM-LABELS", r"(\Trash)")
            if typ != "OK":
                raise _MailboxOpError(f"X-GM-LABELS \\Trash failed: {_first(data)}")
            return
        qtrash = _quote(self.trash_folder())
        if self.can_move:
            typ, data = self._conn.uid("MOVE", str(uid), qtrash)
            if typ != "OK":
                raise _MailboxOpError(f"MOVE failed: {_first(data)}")
            return
        typ, data = self._conn.uid("COPY", str(uid), qtrash)
        if typ != "OK":
            raise _MailboxOpError(f"COPY failed: {_first(data)}")
        typ, data = self._conn.uid("STORE", str(uid), "+FLAGS", r"(\Deleted)")
        if typ != "OK":
            raise _MailboxOpError(f"STORE \\Deleted failed: {_first(data)}")
        if self.has_uidplus:
            typ, data = self._conn.uid("EXPUNGE", str(uid))
            if typ != "OK":
                raise _MailboxOpError(f"UID EXPUNGE failed: {_first(data)}")

    def expunge(self) -> None:
        self._conn.expunge()

    def logout(self) -> None:
        try:
            self._conn.logout()
        except Exception:
            pass


def _first(data) -> str:
    try:
        return _as_str(data[0]) if data else ""
    except Exception:
        return ""


def connect(gmail_config, *, imap_factory=None) -> GmailMailbox:
    """Open and log in to the Gmail mailbox over IMAP SSL.

    ``imap_factory`` is injectable for tests; by default it is ``IMAP4_SSL``.
    """
    if not gmail_config.email:
        raise GmailError("gmail.email is not set in config.toml.")
    if not gmail_config.app_password:
        raise GmailError("no Gmail app password — set gmail.app_password in "
                         "config.toml or the OMA_GMAIL_APP_PASSWORD env var.")
    factory = imap_factory or (
        lambda: imaplib.IMAP4_SSL(gmail_config.imap_host, gmail_config.imap_port))
    try:
        conn = factory()
        conn.login(gmail_config.email, gmail_config.app_password)
    except (imaplib.IMAP4.error, OSError) as exc:
        raise GmailError(f"Gmail IMAP login failed: {exc}") from exc
    return GmailMailbox(conn)


# --------------------------------------------------------------------------- #
# Reports.
# --------------------------------------------------------------------------- #

@dataclass
class LabelReport:
    label: str
    age_days: int
    delete_mode: str = "soft"
    resolved: bool = True
    total: int = 0            # messages in the label (IMAP EXISTS)
    examined: int = 0         # aged candidates fetched + classified
    counts: dict = field(default_factory=lambda: {
        DELETE: 0, KEEP_NO_DATE: 0, KEEP_NO_MSGID: 0, KEEP_NOT_ARCHIVED: 0})
    pending: list = field(default_factory=list)   # UIDs eligible for deletion
    deleted: int = 0
    errors: list = field(default_factory=list)

    @property
    def too_new(self) -> int:
        # Everything not aged-enough to be fetched; floored at 0 for safety.
        return max(0, self.total - self.examined)


@dataclass
class GmailPruneReport:
    applied: bool
    delete_mode: str
    account_id: int
    labels: list = field(default_factory=list)
    index_stats: dict = field(default_factory=dict)

    @property
    def total_candidates(self) -> int:
        return sum(l.counts[DELETE] for l in self.labels)

    @property
    def total_deleted(self) -> int:
        return sum(l.deleted for l in self.labels)

    @property
    def total_errors(self) -> int:
        return sum(len(l.errors) for l in self.labels)


# --------------------------------------------------------------------------- #
# Scan / delete / run.
# --------------------------------------------------------------------------- #

def scan_label(mbox, rule, archived_ids: set[str], today: date,
               log=lambda _m: None) -> LabelReport:
    """Read-only: classify the aged messages in one label. Collects UIDs to delete."""
    lr = LabelReport(label=rule.label, age_days=rule.age_days,
                     delete_mode=rule.delete_mode)
    try:
        lr.total = mbox.select(rule.label, readonly=True)
    except _MailboxOpError as exc:
        lr.resolved = False
        lr.errors.append(str(exc))
        log(f"  ! label not found / not selectable: {rule.label}")
        return lr

    cutoff = cutoff_date(rule.age_days, today)
    before = _imap_date(cutoff + timedelta(days=1))   # BEFORE is exclusive; +1d keeps the cutoff day
    try:
        uids = mbox.search_before(before)
    except _MailboxOpError as exc:
        lr.errors.append(str(exc))
        return lr

    lr.examined = len(uids)
    if uids:
        try:
            metas = mbox.fetch_meta(uids)
        except _MailboxOpError as exc:
            lr.errors.append(str(exc))
            return lr
        for uid, received, mid in metas:
            verdict = classify(received, mid, rule.age_days, archived_ids, today=today)
            if verdict == KEEP_TOO_NEW:
                # Pre-filtered out already; if one slips through, keep it (never delete).
                continue
            lr.counts[verdict] += 1
            if verdict == DELETE:
                lr.pending.append(uid)
    log(f"  {rule.label}: total {lr.total}, aged {lr.examined}, "
        f"would delete {lr.counts[DELETE]}")
    return lr


def delete_pending(mbox, report: GmailPruneReport, log=lambda _m: None) -> None:
    """Soft-delete every pending UID (apply mode only, after confirmation)."""
    for lr in report.labels:
        if not lr.pending:
            continue
        if lr.delete_mode == "hard":
            lr.errors.append("delete_mode 'hard' is not implemented yet; use 'soft'.")
            continue
        try:
            mbox.select(lr.label, readonly=False)
        except _MailboxOpError as exc:
            lr.errors.append(f"reselect for delete failed: {exc}")
            continue
        for uid in lr.pending:
            try:
                mbox.trash_uid(uid)
                lr.deleted += 1
            except _MailboxOpError as exc:
                lr.errors.append(f"trash failed (uid {uid}): {exc}")
        if getattr(mbox, "deferred_expunge", False) and lr.deleted:
            try:
                mbox.expunge()
            except Exception as exc:
                lr.errors.append(f"expunge failed: {exc}")
        log(f"  {lr.label}: moved {lr.deleted} to Trash")


def run_gmail_prune(config, gmail_prune_config, *, apply: bool = False,
                    reindex: bool = False, today: date | None = None,
                    confirm=None, log=lambda _m: None, mailbox=None) -> GmailPruneReport:
    """Dry-run by default; with ``apply=True`` soft-deletes confirmed-old mail.

    The archive index is built FIRST, before Gmail is even contacted; if it cannot
    be built the run raises ``ArchiveError`` and nothing is touched. As with the
    Outlook pruner, ``apply`` forces a full reindex (``reindex=True``) so every
    deletion is gated on the archive's CURRENT contents, not a stale cache. Every
    label is scanned first, then ``confirm(total)`` (if given) approves the real
    grand total before anything is moved to Trash.
    """
    today = today or date.today()
    g = config.gmail
    account_id = g.account_id
    if not account_id:
        raise GmailError("gmail.account_id (the archive account id for this "
                         "mailbox) is not set in config.toml.")
    cache_path = _index_cache_path(config.export.staging_dir, account_id)

    if apply:
        reindex = True   # never gate a real delete on a possibly-stale cache

    ma = config.mail_archiver
    client = ArchiveClient(ma.base_url, ma.api_key, account_id,
                           throttle=0.12, max_retries=8)
    archived_ids, index_stats = build_index(client, ma.db_connection, account_id,
                                            cache_path, reindex=reindex, log=log)

    report = GmailPruneReport(applied=apply,
                              delete_mode=gmail_prune_config.delete_mode,
                              account_id=account_id, index_stats=index_stats)

    own = mailbox is None
    mbox = mailbox if mailbox is not None else connect(g)
    try:
        # Pass 1 — scan every label, classify, collect UIDs to delete.
        for rule in gmail_prune_config.labels:
            report.labels.append(scan_label(mbox, rule, archived_ids, today, log))

        # Pass 2 — delete, only in --apply mode and only once confirmed.
        total = sum(len(l.pending) for l in report.labels)
        if apply and total and (confirm is None or confirm(total)):
            delete_pending(mbox, report, log)
            log(f"moved {report.total_deleted} message(s) to Trash "
                f"(recoverable for 30 days).")
        elif apply and total:
            log("deletion cancelled — nothing deleted.")
    finally:
        if own:
            mbox.logout()
    return report


def summarize_labels(mbox, *, today: date | None = None,
                     ages=(30, 90, 180, 365, 730),
                     log=lambda _m: None) -> list[dict]:
    """Read-only inventory: every selectable label, its size, and how many
    messages are older than each age threshold. Used to choose rules."""
    today = today or date.today()
    rows: list[dict] = []
    for name, _attrs in mbox.list_selectable_labels():
        try:
            total = mbox.select(name, readonly=True)
        except _MailboxOpError as exc:
            rows.append({"label": name, "error": str(exc)})
            continue
        buckets: dict[int, int | None] = {}
        for a in ages:
            before = _imap_date(cutoff_date(a, today) + timedelta(days=1))
            try:
                buckets[a] = len(mbox.search_before(before))
            except _MailboxOpError:
                buckets[a] = None
        rows.append({"label": name, "total": total, "older_than": buckets})
        log(f"  {name}: {total} total")
    return rows
