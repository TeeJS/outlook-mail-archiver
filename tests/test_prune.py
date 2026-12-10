"""Tests for the pruner — above all the safety gate (`classify`) and the strict
prune-rules loader. No Outlook/COM and no live archive are needed: `classify` is
pure, and the archive index runs against a scripted fake client.
"""
from __future__ import annotations

import math
from datetime import date, datetime
from urllib.parse import parse_qs, urlparse

import pytest

from outlook_mail_archiver.prune import (DELETE, KEEP_NO_DATE, KEEP_NO_MSGID,
                                         KEEP_NOT_ARCHIVED, KEEP_TOO_NEW,
                                         classify, cutoff_date, load_index,
                                         load_index_state, refresh_index,
                                         save_index)
from outlook_mail_archiver.verify import ArchiveError
from outlook_mail_archiver.prune_config import (PruneConfigError,
                                                load_prune_config)

TODAY = date(2026, 11, 14)


# --------------------------------------------------------------------------- #
# The gate: classify. A message is deleted ONLY when old AND archived.
# --------------------------------------------------------------------------- #

def _dt(y, m, d):
    return datetime(y, m, d, 12, 0, 0)


def test_old_and_archived_is_deleted():
    assert classify(_dt(2024, 1, 1), "<a@x>", 365, {"a@x"}, today=TODAY) == DELETE


def test_old_but_not_archived_is_kept():
    assert classify(_dt(2024, 1, 1), "<a@x>", 365, set(), today=TODAY) == KEEP_NOT_ARCHIVED


def test_archived_but_too_new_is_kept():
    # Received yesterday; archived — but nowhere near 365 days old.
    assert classify(_dt(2026, 11, 13), "<a@x>", 365, {"a@x"}, today=TODAY) == KEEP_TOO_NEW


def test_no_message_id_is_never_deleted_even_if_old():
    assert classify(_dt(2020, 1, 1), "", 365, {"a@x"}, today=TODAY) == KEEP_NO_MSGID


def test_no_received_date_is_never_deleted():
    assert classify(None, "<a@x>", 365, {"a@x"}, today=TODAY) == KEEP_NO_DATE


def test_message_id_is_normalised_before_matching():
    # Archive stores ids without angle brackets; a bracketed/padded id must match.
    assert classify(_dt(2024, 1, 1), " <A@x> ", 365, {"A@x"}, today=TODAY) == DELETE


def test_cutoff_boundary_is_inclusive():
    cut = cutoff_date(365, TODAY)                     # 2025-11-14
    assert classify(datetime(cut.year, cut.month, cut.day, 23, 59),
                    "<a@x>", 365, {"a@x"}, today=TODAY) == DELETE  # exactly on cutoff -> old enough
    one_day_newer = datetime(cut.year, cut.month, cut.day + 1, 0, 0)
    assert classify(one_day_newer, "<a@x>", 365, {"a@x"}, today=TODAY) == KEEP_TOO_NEW


# --------------------------------------------------------------------------- #
# prune-rules.yaml loader — strict, no silent defaults.
# --------------------------------------------------------------------------- #

def _write(tmp_path, text):
    p = tmp_path / "prune-rules.yaml"
    p.write_text(text, encoding="utf-8")
    return p


def test_valid_rules_load(tmp_path):
    cfg = load_prune_config(_write(tmp_path, """
delete_mode: soft
folders:
  - path: 'Inbox/Old'
    age_days: 365
  - path: 'Inbox/Alerts'
    age_days: 90
    recursive: true
    delete_mode: hard
"""))
    assert cfg.delete_mode == "soft"
    assert [f.path for f in cfg.folders] == ["Inbox/Old", "Inbox/Alerts"]
    assert cfg.folders[0].recursive is False
    assert cfg.folders[0].delete_mode == "soft"      # inherits global
    assert cfg.folders[1].recursive is True
    assert cfg.folders[1].delete_mode == "hard"      # per-folder override


def test_literal_slash_in_folder_name_survives(tmp_path):
    # Single-quoted so YAML keeps the backslash; the path parser turns '\/' back
    # into a literal slash inside one segment downstream.
    cfg = load_prune_config(_write(tmp_path, """
folders:
  - path: 'Inbox/Qlik\\/RMM\\/SAP Alerts'
    age_days: 365
"""))
    assert cfg.folders[0].path == "Inbox/Qlik\\/RMM\\/SAP Alerts"


def test_missing_age_days_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="age_days"):
        load_prune_config(_write(tmp_path, "folders:\n  - path: 'Inbox'\n"))


def test_zero_age_days_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="greater than 0"):
        load_prune_config(_write(tmp_path, "folders:\n  - path: 'Inbox'\n    age_days: 0\n"))


def test_bad_delete_mode_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="delete_mode"):
        load_prune_config(_write(tmp_path, "delete_mode: shred\nfolders:\n  - path: 'Inbox'\n    age_days: 5\n"))


def test_empty_folders_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="non-empty list"):
        load_prune_config(_write(tmp_path, "folders: []\n"))


def test_duplicate_rule_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="duplicate"):
        load_prune_config(_write(tmp_path, """
folders:
  - path: 'Inbox'
    age_days: 10
  - path: 'Inbox'
    age_days: 20
"""))


def test_missing_file_is_rejected(tmp_path):
    with pytest.raises(PruneConfigError, match="not found"):
        load_prune_config(tmp_path / "nope.yaml")


# --------------------------------------------------------------------------- #
# Archive index — incremental build against a scripted fake client.
# --------------------------------------------------------------------------- #

class FakeClient:
    """Stands in for ArchiveClient.get(). Emails: dicts of id/accountId/
    messageId/sentDate. The list endpoint intentionally does NOT filter by
    account, so the indexer's own accountId guard is exercised."""

    def __init__(self, emails, fail_detail_ids=None):
        self.emails = emails
        self.detail_calls = 0
        # ids whose detail GET raises ArchiveError (a persistent server error on
        # one message), to exercise the skip-and-continue path.
        self.fail_detail_ids = set(fail_detail_ids or ())

    def get(self, path):
        if "/api/v1/emails/" in path:
            self.detail_calls += 1
            eid = int(path.rsplit("/", 1)[1])
            if eid in self.fail_detail_ids:
                raise ArchiveError(f"archive request failed (/api/v1/emails/{eid}): "
                                   "HTTP Error 500: Internal Server Error")
            e = next(x for x in self.emails if x["id"] == eid)
            return {"accountId": e["accountId"], "messageId": e["messageId"]}
        qs = parse_qs(urlparse(path).query)
        page = int(qs.get("page", ["1"])[0])
        page_size = int(qs.get("pageSize", ["100"])[0])
        frm = qs.get("from", [None])[0]
        items = sorted(self.emails, key=lambda e: e["sentDate"])
        if frm:
            items = [e for e in items if e["sentDate"] >= frm]
        total_pages = max(1, math.ceil(len(items) / page_size))
        start = (page - 1) * page_size
        window = items[start:start + page_size]
        return {"items": [{"id": e["id"], "sentDate": e["sentDate"]} for e in window],
                "totalPages": total_pages}


def test_index_builds_set_and_applies_account_guard(tmp_path):
    client = FakeClient([
        {"id": 1, "accountId": 3, "messageId": "<a@x>", "sentDate": "2024-01-01T00:00:00"},
        {"id": 2, "accountId": 3, "messageId": "<b@x>", "sentDate": "2024-02-01T00:00:00"},
        {"id": 3, "accountId": 9, "messageId": "<other@x>", "sentDate": "2024-03-01T00:00:00"},
    ])
    ids, stats = refresh_index(client, 3, tmp_path / "idx.json", page_size=100)
    assert ids == {"a@x", "b@x"}          # id 3 excluded (wrong account)
    assert stats["added"] == 2


def test_index_is_incremental_across_runs(tmp_path):
    cache = tmp_path / "idx.json"
    emails = [
        {"id": 1, "accountId": 3, "messageId": "<a@x>", "sentDate": "2023-01-01T00:00:00"},
        {"id": 2, "accountId": 3, "messageId": "<b@x>", "sentDate": "2023-06-01T00:00:00"},
        {"id": 3, "accountId": 3, "messageId": "<c@x>", "sentDate": "2023-09-01T00:00:00"},
        {"id": 4, "accountId": 3, "messageId": "<d@x>", "sentDate": "2024-02-01T00:00:00"},
    ]
    first = FakeClient(emails)
    ids1, _ = refresh_index(first, 3, cache, page_size=100)
    assert ids1 == {"a@x", "b@x", "c@x", "d@x"}
    assert first.detail_calls == 4

    # A newer message arrives; a second run should fetch only the recent delta
    # (the overlap window near the 2024-02-01 high-water mark), not the old mail.
    emails2 = emails + [
        {"id": 5, "accountId": 3, "messageId": "<e@x>", "sentDate": "2024-06-01T00:00:00"},
    ]
    second = FakeClient(emails2)
    ids2, stats2 = refresh_index(second, 3, cache, overlap_days=2, page_size=100)
    assert ids2 == {"a@x", "b@x", "c@x", "d@x", "e@x"}
    assert stats2["added"] == 1
    # Only the newest few are re-read, not all five.
    assert second.detail_calls == 2


def test_reindex_ignores_cache(tmp_path):
    cache = tmp_path / "idx.json"
    save_index(cache, 3, {"stale@x"}, "2024-01-01T00:00:00")
    client = FakeClient([
        {"id": 1, "accountId": 3, "messageId": "<a@x>", "sentDate": "2024-05-01T00:00:00"},
    ])
    ids, _ = refresh_index(client, 3, cache, reindex=True, page_size=100)
    assert ids == {"a@x"}                  # stale id dropped by the rebuild


def test_index_cache_roundtrip(tmp_path):
    cache = tmp_path / "idx.json"
    save_index(cache, 3, {"a@x", "b@x"}, "2024-02-01T00:00:00")
    ids, through = load_index(cache)
    assert ids == {"a@x", "b@x"}
    assert through == "2024-02-01T00:00:00"


def test_missing_cache_loads_empty(tmp_path):
    ids, through = load_index(tmp_path / "nope.json")
    assert ids == set() and through is None


# --------------------------------------------------------------------------- #
# Resume — an interrupted full build continues instead of restarting.
# --------------------------------------------------------------------------- #

def _emails(n):
    # n emails, strictly increasing sentDate, account 3.
    return [{"id": i, "accountId": 3, "messageId": f"<m{i:03d}@x>",
             "sentDate": f"2024-01-{i:02d}T00:00:00"} for i in range(1, n + 1)]


def test_completed_build_marks_cache_complete(tmp_path):
    cache = tmp_path / "idx.json"
    client = FakeClient(_emails(6))
    refresh_index(client, 3, cache, page_size=2)
    ids, through, complete, last_page = load_index_state(cache)
    assert complete is True
    assert last_page == 3                 # 6 emails / page_size 2 => 3 pages
    assert len(ids) == 6


def test_partial_build_resumes_without_restarting(tmp_path):
    cache = tmp_path / "idx.json"
    emails = _emails(12)                  # page_size 2 => 6 pages
    # Simulate a build interrupted after page 5: pages 1-4 (the 8 oldest, since
    # the fake lists oldest-first) are cached, and the cache is marked partial.
    seeded = {f"<m{i:03d}@x>".lower() for i in range(1, 9)}
    save_index(cache, 3, seeded, "2024-01-08T00:00:00",
               complete=False, last_page=5)
    client = FakeClient(emails)
    ids, stats = refresh_index(client, 3, cache, page_size=2)
    assert stats["mode"] == "resume"
    assert stats["start_page"] == 3       # 5 - RESUME_OVERLAP_PAGES(3) + 1
    # Pages 1-2 (4 oldest) are skipped; only pages 3-6 (8 emails) are re-fetched.
    assert client.detail_calls == 8
    assert len(ids) == 12                 # seeded head + resumed tail = whole set
    _, _, complete, _ = load_index_state(cache)
    assert complete is True               # finishing the walk marks it complete


def test_legacy_cache_without_complete_flag_is_rebuilt(tmp_path):
    # A cache written before the resume fields existed has no `complete` key;
    # it must be treated as incomplete (full walk), never as an incremental base.
    cache = tmp_path / "idx.json"
    cache.write_text(
        '{"account_id": 3, "indexed_through": "2024-01-02T00:00:00",'
        ' "message_ids": ["<m001@x>", "<m002@x>"]}', encoding="utf-8")
    _ids, through, complete, last_page = load_index_state(cache)
    assert complete is False and last_page == 0
    client = FakeClient(_emails(4))
    _, stats = refresh_index(client, 3, cache, page_size=2)
    assert stats["mode"] in ("full", "resume")
    assert stats["from"] is None          # a full walk, not a date-filtered delta


# --------------------------------------------------------------------------- #
# A single message's detail error is skipped, not fatal — but a flood aborts.
# --------------------------------------------------------------------------- #

def test_detail_error_skips_one_message_and_keeps_going(tmp_path):
    # id 2's detail GET persistently 500s; the build must skip it and index the
    # rest. A skipped message is simply absent from the set (unconfirmed), so it
    # is spared from deletion, never wrongly deleted.
    client = FakeClient(_emails(4), fail_detail_ids={2})
    ids, stats = refresh_index(client, 3, tmp_path / "idx.json", page_size=2)
    assert ids == {"m001@x", "m003@x", "m004@x"}   # m002 skipped
    assert stats["skipped"] == 1
    assert stats["added"] == 3
    _, _, complete, _ = load_index_state(tmp_path / "idx.json")
    assert complete is True                         # the walk still completes


def test_too_many_detail_errors_aborts(tmp_path, monkeypatch):
    # A wholesale failure (every message 500s) is not a stray bad record — it
    # means the archive is unhealthy, so the build aborts rather than hand back a
    # near-empty index that would under-confirm (and, on --apply, under-delete).
    from outlook_mail_archiver import prune
    monkeypatch.setattr(prune, "MAX_SKIPPED_DETAILS", 2)
    client = FakeClient(_emails(6), fail_detail_ids={1, 2, 3, 4, 5, 6})
    with pytest.raises(ArchiveError, match="too many archive detail failures"):
        refresh_index(client, 3, tmp_path / "idx.json", page_size=2)


# --------------------------------------------------------------------------- #
# Safety: an --apply run must rebuild the index from scratch, never trust the
# incremental cache, so a deletion is checked against the archive's live state.
# --------------------------------------------------------------------------- #

class _NS:
    def __init__(self): self.entered = False
    def __enter__(self): self.entered = True; return (None, None)
    def __exit__(self, *a): return False


def _fake_config(tmp_path):
    from types import SimpleNamespace
    return SimpleNamespace(
        mail_archiver=SimpleNamespace(base_url="http://x", api_key="k",
                                      import_account_id=3, db_connection=""),
        export=SimpleNamespace(staging_dir=str(tmp_path)),
        outlook_store="store")


def test_apply_forces_full_reindex(tmp_path, monkeypatch):
    from outlook_mail_archiver import prune
    from outlook_mail_archiver.prune_config import PruneConfig

    seen = {}

    def fake_refresh(client, account_id, cache_path, *, reindex=False, log=None):
        seen["reindex"] = reindex
        return set(), {"total": 0, "added": 0}

    monkeypatch.setattr(prune, "refresh_index", fake_refresh)
    monkeypatch.setattr(prune, "ArchiveClient", lambda *a, **k: object())
    monkeypatch.setattr(prune, "outlook_session", lambda store: _NS())

    empty = PruneConfig(delete_mode="soft", folders=(), source_path=tmp_path)

    prune.run_prune(_fake_config(tmp_path), empty, apply=False)
    assert seen["reindex"] is False          # dry-run stays incremental

    prune.run_prune(_fake_config(tmp_path), empty, apply=True, confirm=lambda n: False)
    assert seen["reindex"] is True           # apply forces a full rebuild
