"""The pruner: delete OLD mail from chosen folders, but ONLY messages already
confirmed in the archive by exact Message-ID.

Three layers, smallest/safest first:

  * ``classify`` — a pure function (no COM, no HTTP) that decides one message's
    fate from its date, its Message-ID, the cutoff, and the set of Message-IDs
    the archive holds. This is the safety gate and the thing the tests pin down:
    a message is deleted ONLY when it is both older than the cutoff AND its exact
    Message-ID is in the archive. Too new, no Message-ID, or not in the archive
    all mean "keep". There is no subject/date fallback here on purpose — the
    alert folders hold thousands of near-identical messages, where a fuzzy match
    could delete a message that was never actually archived.

  * the archive index — the set of Message-IDs the archive holds for the account,
    built live from the REST API and cached incrementally (one slow first build,
    fast deltas after). Membership in this set is the "is it archived?" evidence.

  * the Outlook pass — enumerate the folders, read each item's Message-ID and
    received date (read-only), classify, and in ``--apply`` mode soft-delete the
    confirmed-and-old ones by EntryID. Nothing is deleted while a folder is being
    read; deletes happen by EntryID afterwards, so the live collection is never
    mutated mid-walk.
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from .outlook_com import (PR_INTERNET_MESSAGE_ID, OutlookError, _get_prop,
                          _to_dt, find_folder, outlook_session)
from .paths import display_path
from .prune_config import FolderRule, PruneConfig
from .verify import ArchiveClient, ArchiveError, _norm

# Classification outcomes for one message.
DELETE = "delete"            # old AND archived -> eligible for deletion
KEEP_TOO_NEW = "too_new"     # newer than the cutoff
KEEP_NO_DATE = "no_date"     # no received date -> cannot age-check, never delete
KEEP_NO_MSGID = "no_message_id"  # no Internet Message-ID -> cannot confirm
KEEP_NOT_ARCHIVED = "not_archived"  # old, but not found in the archive


def cutoff_date(age_days: int, today: date) -> date:
    """The newest received-date that still counts as 'older than age_days'.

    A message is old enough to prune when it was received on or before this date.
    """
    return today - timedelta(days=age_days)


def classify(received: datetime | None, message_id: str, age_days: int,
             archived_ids: set[str], *, today: date) -> str:
    """Decide one message's fate. Pure; this is the safety gate.

    Returns one of the module constants. ``DELETE`` requires BOTH conditions:
    the message is older than the cutoff, and its normalised Message-ID is in
    ``archived_ids``. Anything else keeps the message.
    """
    if received is None:
        return KEEP_NO_DATE
    if received.date() > cutoff_date(age_days, today):
        return KEEP_TOO_NEW
    mid = _norm(message_id or "")
    if not mid:
        return KEEP_NO_MSGID
    if mid not in archived_ids:
        return KEEP_NOT_ARCHIVED
    return DELETE


# --------------------------------------------------------------------------- #
# Archive Message-ID index (live, cached incrementally).
# --------------------------------------------------------------------------- #

def _index_cache_path(staging_dir: Path, account_id: int) -> Path:
    return Path(staging_dir) / f"prune-archive-index-{account_id}.json"


# When resuming an interrupted FULL build we restart a few pages behind the
# last checkpoint. The archive lists newest-first, so mail deleted from the
# newest region between runs shifts older mail to lower page numbers; a small
# overlap absorbs that shift. Re-covered pages only produce duplicate ids
# (harmless — ids is a set); the only residual risk is missing a message, which
# merely leaves it unconfirmed and therefore spared, never wrongly deleted.
RESUME_OVERLAP_PAGES = 3

# A single message's detail fetch can fail even after the client's retries (a
# persistent HTTP 500 on one archived record). One such message must not abort a
# multi-hour build: it is skipped (an unindexed message is merely unconfirmed, so
# it is SPARED from deletion, never wrongly deleted) and the walk continues. But
# if skips pile up past this cap the archive is clearly unhealthy, not hiccuping
# on a stray record, so the build aborts rather than hand back a bogus index that
# would under-confirm (and, on an --apply run, under-delete) wholesale.
MAX_SKIPPED_DETAILS = 500


def load_index(cache_path: Path) -> tuple[set[str], str | None]:
    """Load the cached Message-ID set and the date it was indexed through."""
    ids, through, _complete, _last_page = load_index_state(cache_path)
    return ids, through


def load_index_state(cache_path: Path) -> tuple[set[str], str | None, bool, int]:
    """Load the cache as (ids, indexed_through, complete, last_page).

    ``complete`` is True only once a full build finished every page; a partial
    (checkpointed) build has complete=False and ``last_page`` = the last page
    persisted, so a resume continues the full walk from there instead of either
    restarting or wrongly doing an incremental date refresh. A legacy cache with
    no ``complete`` field is treated as incomplete (re-walked once) — safe,
    since the only cost is redoing a build that may already have been whole.
    """
    try:
        data = json.loads(Path(cache_path).read_text(encoding="utf-8"))
    except (FileNotFoundError, json.JSONDecodeError, OSError):
        return set(), None, False, 0
    ids = {_norm(m) for m in data.get("message_ids", []) if m}
    through = data.get("indexed_through")
    complete = bool(data.get("complete", False))
    try:
        last_page = int(data.get("last_page") or 0)
    except (TypeError, ValueError):
        last_page = 0
    return ids, through, complete, last_page


def save_index(cache_path: Path, account_id: int, ids: set[str],
               indexed_through: str | None, *, complete: bool = True,
               last_page: int | None = None) -> None:
    payload = {
        "account_id": account_id,
        "indexed_through": indexed_through,
        "complete": complete,
        "last_page": last_page,
        "count": len(ids),
        "message_ids": sorted(ids),
    }
    tmp = Path(f"{cache_path}.tmp")
    tmp.write_text(json.dumps(payload), encoding="utf-8")
    tmp.replace(cache_path)


def _page_items(data):
    """Normalise the archive list response into (items, total_pages)."""
    if isinstance(data, list):
        return data, 1
    if isinstance(data, dict):
        return data.get("items", []) or [], int(data.get("totalPages", 1) or 1)
    return [], 1


def refresh_index(client: ArchiveClient, account_id: int, cache_path: Path, *,
                  reindex: bool = False, overlap_days: int = 2, page_size: int = 100,
                  log=lambda _m: None) -> tuple[set[str], dict]:
    """Return the archive's Message-ID set for the account, refreshing the cache.

    Incremental: only archive messages dated on/after the cache's high-water mark
    (minus a small overlap) are re-fetched, so after the one-time full build each
    run is cheap. ``reindex=True`` discards the cache and rebuilds from scratch.

    A full build (first run or ``reindex=True``) is resumable: progress is
    checkpointed every 25 pages with complete=False, and if it is interrupted
    (timeout, reboot, kill) the next run continues the full walk from the last
    checkpointed page — keeping everything already indexed — instead of
    restarting or mistaking a partial index for a complete one. Only once every
    page is walked is the cache marked complete; after that each run is the
    cheap incremental date refresh.

    Raises ``ArchiveError`` (from the client) if the archive cannot be reached —
    the caller MUST treat that as "cannot confirm anything" and delete nothing.
    """
    if reindex:
        ids, indexed_through, complete, last_page = set(), None, False, 0
    else:
        ids, indexed_through, complete, last_page = load_index_state(cache_path)

    # A complete base only needs the recent delta; anything else (empty cache,
    # reindex, or a partial build to resume) is a full newest-first page walk.
    full_build = reindex or not complete

    from_date = None
    if full_build:
        start_page = 1 if (reindex or last_page <= 0) else max(1, last_page - RESUME_OVERLAP_PAGES + 1)
    else:
        start_page = 1
        if indexed_through:
            try:
                from_date = datetime.fromisoformat(indexed_through).date() - timedelta(days=overlap_days)
            except ValueError:
                from_date = None

    mode = "reindex" if reindex else ("resume" if (full_build and start_page > 1)
                                      else ("full" if full_build else "incremental"))
    stats = {"added": 0, "pages": 0, "from": from_date.isoformat() if from_date else None,
             "mode": mode, "start_page": start_page, "skipped": 0}
    if mode == "resume":
        log(f"  resuming archive index from page {start_page} "
            f"({len(ids)} ids already cached)")
    newest = indexed_through
    page = start_page
    while True:
        params = f"accountId={account_id}&pageSize={page_size}&page={page}"
        if from_date is not None:
            params += f"&from={from_date.isoformat()}"
        items, total_pages = _page_items(client.get(f"/api/v1/emails?{params}"))
        for it in items:
            if not isinstance(it, dict):
                continue
            sent = str(it.get("sentDate") or "")
            if sent and (newest is None or sent > newest):
                newest = sent
            eid = it.get("id")
            if eid is None:
                continue
            try:
                detail = client.get(f"/api/v1/emails/{eid}")
            except ArchiveError as exc:
                # This one message's detail could not be fetched even after the
                # client's retries. Skip it and keep indexing — see
                # MAX_SKIPPED_DETAILS. Skipping only spares the message from
                # deletion; it is never wrongly deleted.
                stats["skipped"] += 1
                log(f"  ! skipped message {eid} (detail fetch failed): {exc}")
                if stats["skipped"] > MAX_SKIPPED_DETAILS:
                    raise ArchiveError(
                        f"too many archive detail failures "
                        f"({stats['skipped']}); archive is unhealthy — refusing "
                        f"to trust a partial index") from exc
                continue
            if not isinstance(detail, dict):
                continue
            try:
                if int(detail.get("accountId")) != int(account_id):
                    continue
            except (TypeError, ValueError):
                continue
            mid = _norm(str(detail.get("messageId", "")))
            if mid and mid not in ids:
                ids.add(mid)
                stats["added"] += 1
        stats["pages"] = page
        if page % 25 == 0:
            log(f"  indexing archive: page {page}/{total_pages}, {len(ids)} ids")
            # Checkpoint: persist progress so an interrupted build (a 300k-request
            # index runs for hours) resumes from here. A full build stays marked
            # incomplete until the final page; an incremental refresh keeps the
            # base complete. last_page lets a resume skip ahead to here.
            save_index(cache_path, account_id, ids, newest,
                       complete=not full_build, last_page=page)
        if page >= total_pages:
            break
        page += 1

    save_index(cache_path, account_id, ids, newest, complete=True, last_page=page)
    stats["total"] = len(ids)
    return ids, stats


def build_index(client: ArchiveClient, db_connection: str, account_id: int,
                cache_path: Path, *, reindex: bool = False,
                log=lambda _m: None) -> tuple[set[str], dict]:
    """Return the archive's Message-ID set, preferring the direct-DB fast path.

    When ``db_connection`` is set, read the whole set from Postgres in one query
    (about a second vs. hours of per-message API calls). If that read fails for
    any reason — driver missing, database unreachable, bad credentials — fall
    back to the HTTP index rather than treat an unreadable database as an empty
    archive (which would be safe but needlessly stop pruning). Blank
    ``db_connection`` goes straight to the HTTP index.

    This is the single place index building is logged, so the DB and HTTP paths
    report consistently and a caller just takes ``(ids, stats)``.
    """
    if db_connection:
        from . import archive_db
        log(f"reading archive index for account {account_id} from database...")
        try:
            ids = archive_db.account_message_ids(db_connection, account_id)
            log(f"archive index ready (database): {len(ids)} Message-IDs")
            return ids, {"total": len(ids), "added": len(ids), "mode": "db",
                         "pages": 0, "skipped": 0, "from": None, "start_page": 0}
        except ArchiveError as exc:
            log(f"  ! database index unavailable ({exc}); "
                f"falling back to the HTTP index")

    log(f"indexing archive account {account_id} "
        f"({'full rebuild' if reindex else 'incremental'})...")
    ids, stats = refresh_index(client, account_id, cache_path,
                               reindex=reindex, log=log)
    log(f"archive index ready: {stats['total']} Message-IDs "
        f"(+{stats['added']} this run)"
        + (f", {stats['skipped']} message(s) skipped (detail errors)"
           if stats.get('skipped') else ""))
    return ids, stats


# --------------------------------------------------------------------------- #
# Outlook pass.
# --------------------------------------------------------------------------- #

@dataclass
class PruneItem:
    entry_id: str
    message_id: str
    received: datetime | None
    is_mail: bool


@dataclass
class FolderReport:
    path: str
    recursive: bool
    age_days: int
    delete_mode: str = "soft"
    resolved: bool = True
    scanned: int = 0
    counts: dict = field(default_factory=lambda: {
        DELETE: 0, KEEP_TOO_NEW: 0, KEEP_NO_DATE: 0,
        KEEP_NO_MSGID: 0, KEEP_NOT_ARCHIVED: 0, "not_mail": 0,
    })
    pending: list = field(default_factory=list)  # EntryIDs eligible for deletion
    deleted: int = 0
    errors: list = field(default_factory=list)


@dataclass
class PruneReport:
    applied: bool
    delete_mode: str
    folders: list = field(default_factory=list)
    index_stats: dict = field(default_factory=dict)

    @property
    def total_candidates(self) -> int:
        return sum(f.counts[DELETE] for f in self.folders)

    @property
    def total_deleted(self) -> int:
        return sum(f.deleted for f in self.folders)

    @property
    def total_errors(self) -> int:
        return sum(len(f.errors) for f in self.folders)


def _iter_folder_and_subfolders(folder, segments: list[str], recursive: bool):
    """Yield (display_path, folder_com) for a folder and, if recursive, its tree."""
    yield display_path(segments), folder
    if not recursive:
        return
    subs = folder.Folders
    for i in range(subs.Count):
        child = subs.Item(i + 1)
        yield from _iter_folder_and_subfolders(child, segments + [child.Name], True)


def _read_items(folder) -> tuple[list[PruneItem], list[str]]:
    """Detach a folder's items into lightweight records (read-only).

    Deliberately light: only MessageClass, EntryID, received date and the
    Internet Message-ID are read, never bodies or attachments. Per-item failures
    are recorded and the item is skipped (and therefore never deleted).
    """
    out: list[PruneItem] = []
    errors: list[str] = []
    items = folder.Items
    try:
        count = items.Count
    except Exception as exc:
        return out, [f"items-unreadable: {exc}"]
    for i in range(1, count + 1):
        try:
            item = items.Item(i)
            mc = str(getattr(item, "MessageClass", "") or "")
            is_mail = mc.startswith("IPM.Note")
            received = _to_dt(getattr(item, "ReceivedTime", None))
            if received is None:
                received = _to_dt(getattr(item, "SentOn", None))
            mid = ""
            try:
                mid = _get_prop(item.PropertyAccessor, PR_INTERNET_MESSAGE_ID) or ""
            except Exception:
                mid = ""
            out.append(PruneItem(entry_id=getattr(item, "EntryID", ""),
                                 message_id=mid, received=received, is_mail=is_mail))
        except Exception as exc:
            errors.append(f"item-{i}-unreadable: {exc}")
    return out, errors


def run_prune(config, prune_config: PruneConfig, *, apply: bool = False,
              reindex: bool = False, today: date | None = None,
              confirm=None, log=lambda _m: None) -> PruneReport:
    """Dry-run by default; with ``apply=True`` soft-deletes confirmed-old mail.

    The archive index is built FIRST. If it cannot be built (archive
    unreachable), the whole run aborts before touching Outlook — never delete on
    a run that could not confirm anything.

    When ``apply`` is set, every folder is SCANNED first, then — once the grand
    total is known — ``confirm(total)`` (if given) decides whether to proceed, so
    an interactive caller can approve the real number before anything is deleted.
    An ``apply`` run also forces a full archive reindex (``reindex=True``), so
    each deletion is gated on the archive's current contents, not a stale cache.
    """
    from .paths import parse_config_path

    today = today or date.today()
    ma = config.mail_archiver
    account_id = ma.import_account_id
    cache_path = _index_cache_path(config.export.staging_dir, account_id)

    # Deleting is irreversible-ish (soft-delete, but still), so an --apply run
    # must check every candidate against the archive's CURRENT contents, never a
    # possibly-stale incremental cache: a message removed from the archive since
    # the cache was written must not read as "still archived". Force a full
    # rebuild whenever we are actually deleting.
    if apply:
        reindex = True

    # The first full index is tens of thousands of detail GETs; the archive
    # sits behind a rate limiter (429/Cloudflare). Pace this build gently
    # (~8 req/s) with extra retry headroom so it rides out limiting instead of
    # thrashing. Sync/verify keep the brisker default — they fetch far less.
    client = ArchiveClient(ma.base_url, ma.api_key, account_id,
                           throttle=0.12, max_retries=8)
    archived_ids, index_stats = build_index(client, ma.db_connection, account_id,
                                            cache_path, reindex=reindex, log=log)

    report = PruneReport(applied=apply, delete_mode=prune_config.delete_mode,
                         index_stats=index_stats)

    with outlook_session(config.outlook_store) as (namespace, store):
        # Pass 1 — scan every folder, classify, collect EntryIDs to delete.
        for rule in prune_config.folders:
            fr = FolderReport(path=rule.path, recursive=rule.recursive,
                              age_days=rule.age_days, delete_mode=rule.delete_mode)
            report.folders.append(fr)

            root = find_folder(store, rule.path)
            if root is None:
                fr.resolved = False
                fr.errors.append(f"folder not found: {rule.path}")
                log(f"  ! folder not found: {rule.path}")
                continue

            base_segments = parse_config_path(rule.path)
            for _disp, folder in _iter_folder_and_subfolders(root, base_segments,
                                                             rule.recursive):
                items, errs = _read_items(folder)
                fr.errors.extend(errs)
                for it in items:
                    fr.scanned += 1
                    if not it.is_mail:
                        fr.counts["not_mail"] += 1
                        continue
                    verdict = classify(it.received, it.message_id, rule.age_days,
                                       archived_ids, today=today)
                    fr.counts[verdict] += 1
                    if verdict == DELETE:
                        fr.pending.append(it.entry_id)
            log(f"  {rule.path}{' (+subfolders)' if rule.recursive else ''}: "
                f"scanned {fr.scanned}, would delete {fr.counts[DELETE]}")

        # Pass 2 — delete, only in --apply mode and only once confirmed.
        total = sum(len(fr.pending) for fr in report.folders)
        if apply and total and (confirm is None or confirm(total)):
            for fr in report.folders:
                if fr.pending:
                    fr.deleted = _delete_by_entry_ids(namespace, fr.pending,
                                                      fr.delete_mode, fr)
            log(f"deleted {report.total_deleted} message(s) "
                f"(moved to Deleted Items).")
        elif apply and total:
            log("deletion cancelled — nothing deleted.")

    return report


def _delete_by_entry_ids(namespace, entry_ids: list[str], mode: str,
                         fr: FolderReport) -> int:
    """Soft-delete each item by EntryID. Returns the number actually deleted."""
    if mode == "hard":
        # Permanent deletion is intentionally not wired yet: every current rule is
        # soft. Refuse rather than silently soft-delete when hard was requested.
        fr.errors.append("delete_mode 'hard' is not implemented yet; use 'soft'.")
        return 0
    deleted = 0
    for eid in entry_ids:
        try:
            item = namespace.GetItemFromID(eid)
            item.Delete()  # moves to Deleted Items (recoverable)
            deleted += 1
        except Exception as exc:
            fr.errors.append(f"delete failed ({eid[:12]}...): {exc}")
    return deleted
