"""Tests for the Gmail pruner. No network and no real Gmail: the safety gate
(`classify`) is shared with the Outlook pruner and tested there; here we pin down
the Gmail rules loader, the pure IMAP-response parsers, the scan/classify flow
against a fake mailbox, the soft-delete primitive (MOVE vs COPY fallback) against
a fake connection, and the apply-forces-reindex guarantee.
"""
from __future__ import annotations

from datetime import date, datetime, timedelta

import pytest

from outlook_mail_archiver.gmail_prune import (GmailMailbox, LabelReport,
                                               _imap_date, _parse_fetch_meta,
                                               _parse_list_attrs,
                                               _parse_list_mailbox,
                                               _MailboxOpError, delete_pending,
                                               run_gmail_prune, scan_label)
from outlook_mail_archiver.gmail_prune_config import (GmailPruneConfigError,
                                                      load_gmail_prune_config)
from outlook_mail_archiver.prune import (DELETE, KEEP_NO_MSGID,
                                         KEEP_NOT_ARCHIVED, cutoff_date)

TODAY = date(2026, 11, 14)


def _old():
    return datetime(2024, 1, 1, 12, 0, 0)


# --------------------------------------------------------------------------- #
# gmail-prune-rules.yaml loader — strict, no silent defaults.
# --------------------------------------------------------------------------- #

def _write(tmp_path, text):
    p = tmp_path / "gmail-prune-rules.yaml"
    p.write_text(text, encoding="utf-8")
    return p


def test_valid_rules_load(tmp_path):
    cfg = load_gmail_prune_config(_write(tmp_path, """
delete_mode: soft
labels:
  - label: 'INBOX'
    age_days: 365
  - label: '[Gmail]/Spam'
    age_days: 30
    delete_mode: hard
"""))
    assert cfg.delete_mode == "soft"
    assert [r.label for r in cfg.labels] == ["INBOX", "[Gmail]/Spam"]
    assert cfg.labels[0].delete_mode == "soft"       # inherits global
    assert cfg.labels[1].delete_mode == "hard"       # per-label override


def test_missing_age_days_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="age_days"):
        load_gmail_prune_config(_write(tmp_path, "labels:\n  - label: 'INBOX'\n"))


def test_zero_age_days_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="greater than 0"):
        load_gmail_prune_config(_write(tmp_path, "labels:\n  - label: 'INBOX'\n    age_days: 0\n"))


def test_missing_label_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="'label' is required"):
        load_gmail_prune_config(_write(tmp_path, "labels:\n  - age_days: 5\n"))


def test_bad_delete_mode_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="delete_mode"):
        load_gmail_prune_config(_write(tmp_path, "delete_mode: shred\nlabels:\n  - label: 'INBOX'\n    age_days: 5\n"))


def test_empty_labels_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="non-empty list"):
        load_gmail_prune_config(_write(tmp_path, "labels: []\n"))


def test_duplicate_label_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="duplicate"):
        load_gmail_prune_config(_write(tmp_path, """
labels:
  - label: 'INBOX'
    age_days: 10
  - label: 'INBOX'
    age_days: 20
"""))


def test_missing_file_is_rejected(tmp_path):
    with pytest.raises(GmailPruneConfigError, match="not found"):
        load_gmail_prune_config(tmp_path / "nope.yaml")


# --------------------------------------------------------------------------- #
# Pure IMAP-response parsers.
# --------------------------------------------------------------------------- #

def test_imap_date_is_english_and_zero_padded():
    assert _imap_date(date(2025, 3, 7)) == "07-Mar-2025"
    assert _imap_date(date(2026, 12, 31)) == "31-Dec-2026"


def test_parse_list_attrs_and_mailbox():
    line = r'(\HasNoChildren \Trash) "/" "[Gmail]/Trash"'
    assert "\\Trash" in _parse_list_attrs(line)
    assert _parse_list_mailbox(line) == "[Gmail]/Trash"


def test_parse_list_mailbox_unquoted():
    assert _parse_list_mailbox(r'(\HasNoChildren) "/" INBOX') == "INBOX"


def test_parse_fetch_meta_reads_uid_date_and_message_id():
    data = [
        (b'1 (UID 101 INTERNALDATE "01-Jan-2024 12:00:00 +0000" '
         b'BODY[HEADER.FIELDS (MESSAGE-ID)] {21}',
         b'Message-ID: <abc@x>\r\n\r\n'),
        b')',
        (b'2 (UID 102 INTERNALDATE "02-Feb-2024 12:00:00 +0000" '
         b'BODY[HEADER.FIELDS (MESSAGE-ID)] {2}',
         b'\r\n'),            # no Message-ID header
        b')',
    ]
    res = _parse_fetch_meta(data)
    assert [r[0] for r in res] == [101, 102]
    assert res[0][1] is not None and res[0][1].year == 2024 and res[0][1].month == 1
    assert res[0][2] == "<abc@x>"
    assert res[1][2] == ""          # missing Message-ID -> empty, gate will keep it


# --------------------------------------------------------------------------- #
# scan_label — read-only classify flow against a fake mailbox.
# --------------------------------------------------------------------------- #

class FakeMailbox:
    """Higher-level fake implementing the methods the run functions call."""

    def __init__(self, labels):
        # labels: {name: {"total": int, "aged": [(uid, received, message_id), ...]}}
        self.labels = labels
        self.deferred_expunge = False
        self.selected = None
        self.searched_before = None
        self.trashed = []          # (label, uid)
        self.expunged = 0
        self.logged_out = False

    def select(self, label, readonly=True):
        if label not in self.labels:
            raise _MailboxOpError(f"no such label {label!r}")
        self.selected = label
        return self.labels[label]["total"]

    def search_before(self, imap_date):
        self.searched_before = imap_date
        return [u for (u, _r, _m) in self.labels[self.selected]["aged"]]

    def fetch_meta(self, uids):
        by = {u: (u, r, m) for (u, r, m) in self.labels[self.selected]["aged"]}
        return [by[u] for u in uids if u in by]

    def trash_uid(self, uid):
        self.trashed.append((self.selected, uid))

    def expunge(self):
        self.expunged += 1

    def logout(self):
        self.logged_out = True


def _rule(label, age_days=365, delete_mode="soft"):
    from outlook_mail_archiver.gmail_prune_config import LabelRule
    return LabelRule(label=label, age_days=age_days, delete_mode=delete_mode)


def test_scan_label_deletes_only_old_and_archived():
    mbox = FakeMailbox({"INBOX": {"total": 100, "aged": [
        (1, _old(), "<a@x>"),     # old + archived  -> DELETE
        (2, _old(), "<b@x>"),     # old, not archived -> keep
        (3, _old(), ""),          # old, no Message-ID -> keep
    ]}})
    lr = scan_label(mbox, _rule("INBOX"), {"a@x"}, TODAY)
    assert lr.resolved is True
    assert lr.pending == [1]
    assert lr.counts[DELETE] == 1
    assert lr.counts[KEEP_NOT_ARCHIVED] == 1
    assert lr.counts[KEEP_NO_MSGID] == 1
    assert lr.too_new == 97                 # 100 total - 3 aged examined


def test_scan_label_uses_inclusive_cutoff_boundary():
    mbox = FakeMailbox({"INBOX": {"total": 1, "aged": []}})
    scan_label(mbox, _rule("INBOX", age_days=365), set(), TODAY)
    # BEFORE is exclusive, so we search the day AFTER the cutoff to keep the
    # cutoff day itself in range.
    expected = _imap_date(cutoff_date(365, TODAY) + timedelta(days=1))
    assert mbox.searched_before == expected


def test_scan_label_unselectable_label_is_unresolved_not_fatal():
    mbox = FakeMailbox({"INBOX": {"total": 0, "aged": []}})
    lr = scan_label(mbox, _rule("Does/Not/Exist"), set(), TODAY)
    assert lr.resolved is False
    assert lr.pending == []
    assert lr.errors


# --------------------------------------------------------------------------- #
# delete_pending — soft-delete only pending UIDs; 'hard' refused.
# --------------------------------------------------------------------------- #

def test_delete_pending_trashes_pending_uids():
    from outlook_mail_archiver.gmail_prune import GmailPruneReport
    mbox = FakeMailbox({"INBOX": {"total": 3, "aged": []}})
    report = GmailPruneReport(applied=True, delete_mode="soft", account_id=1)
    lr = LabelReport(label="INBOX", age_days=365, delete_mode="soft")
    lr.pending = [10, 11]
    report.labels.append(lr)
    delete_pending(mbox, report)
    assert mbox.trashed == [("INBOX", 10), ("INBOX", 11)]
    assert lr.deleted == 2


def test_delete_pending_refuses_hard_mode():
    from outlook_mail_archiver.gmail_prune import GmailPruneReport
    mbox = FakeMailbox({"INBOX": {"total": 1, "aged": []}})
    report = GmailPruneReport(applied=True, delete_mode="hard", account_id=1)
    lr = LabelReport(label="INBOX", age_days=365, delete_mode="hard")
    lr.pending = [10]
    report.labels.append(lr)
    delete_pending(mbox, report)
    assert mbox.trashed == []
    assert lr.deleted == 0
    assert any("hard" in e for e in lr.errors)


# --------------------------------------------------------------------------- #
# GmailMailbox soft-delete primitive against a fake IMAP connection.
# --------------------------------------------------------------------------- #

class FakeConn:
    def __init__(self, capabilities=(), list_lines=None):
        self.capabilities = capabilities
        self._list_lines = list_lines or [b'(\\HasNoChildren \\Trash) "/" "[Gmail]/Trash"']
        self.calls = []

    def list(self):
        return ("OK", self._list_lines)

    def uid(self, command, *args):
        self.calls.append((command, args))
        if command == "SEARCH":
            return ("OK", [b""])
        return ("OK", [b"done"])

    def expunge(self):
        self.calls.append(("EXPUNGE-ALL", ()))
        return ("OK", [b""])


def test_trash_uid_uses_move_when_available():
    mbox = GmailMailbox(FakeConn(capabilities=("IMAP4REV1", "MOVE", "UIDPLUS")))
    assert mbox.can_move is True
    assert mbox.deferred_expunge is False
    mbox.trash_uid(42)
    cmds = [c[0] for c in mbox._conn.calls]
    assert cmds == ["MOVE"]
    assert mbox._conn.calls[0][1][0] == "42"
    assert '"[Gmail]/Trash"' in mbox._conn.calls[0][1]


def test_trash_uid_falls_back_to_copy_store_uid_expunge():
    mbox = GmailMailbox(FakeConn(capabilities=("IMAP4REV1", "UIDPLUS")))  # no MOVE
    assert mbox.can_move is False
    assert mbox.has_uidplus is True
    assert mbox.deferred_expunge is False        # UID EXPUNGE handles it per-message
    mbox.trash_uid(42)
    assert [c[0] for c in mbox._conn.calls] == ["COPY", "STORE", "EXPUNGE"]


def test_trash_uid_defers_expunge_without_move_or_uidplus():
    mbox = GmailMailbox(FakeConn(capabilities=("IMAP4REV1",)))   # neither MOVE nor UIDPLUS
    assert mbox.deferred_expunge is True
    mbox.trash_uid(42)
    assert [c[0] for c in mbox._conn.calls] == ["COPY", "STORE"]  # expunge deferred to caller


def test_trash_uid_uses_gmail_label_when_available():
    # Gmail (X-GM-EXT-1): move to Trash by adding the \Trash label — one STORE,
    # no COPY/MOVE/EXPUNGE — so it works even when the Trash mailbox is hidden
    # from IMAP (the real failure: COPY to [Gmail]/Trash -> [NONEXISTENT]).
    mbox = GmailMailbox(FakeConn(capabilities=("IMAP4REV1", "X-GM-EXT-1")))
    assert mbox.has_gm_labels is True
    assert mbox.deferred_expunge is False
    mbox.trash_uid(42)
    assert [c[0] for c in mbox._conn.calls] == ["STORE"]
    cmd, args = mbox._conn.calls[0]
    assert args[0] == "42" and args[1] == "+X-GM-LABELS" and args[2] == r"(\Trash)"


def test_trash_folder_discovered_from_special_use():
    mbox = GmailMailbox(FakeConn(
        list_lines=[b'(\\HasNoChildren \\Trash) "/" "[Gmail]/Papelera"']))
    assert mbox.trash_folder() == "[Gmail]/Papelera"   # localized name honored


def test_trash_folder_falls_back_when_absent():
    mbox = GmailMailbox(FakeConn(list_lines=[b'(\\HasNoChildren) "/" "INBOX"']))
    assert mbox.trash_folder() == "[Gmail]/Trash"


# --------------------------------------------------------------------------- #
# Safety: an --apply run must rebuild the index from scratch, and never delete
# without confirmation.
# --------------------------------------------------------------------------- #

def _fake_config(tmp_path):
    from types import SimpleNamespace
    return SimpleNamespace(
        mail_archiver=SimpleNamespace(base_url="http://x", api_key="k",
                                      import_account_id=3, db_connection=""),
        gmail=SimpleNamespace(account_id=1, email="x@y", app_password="p",
                              imap_host="imap.gmail.com", imap_port=993),
        export=SimpleNamespace(staging_dir=str(tmp_path)))


def _patch_archive(monkeypatch, archived_ids):
    from outlook_mail_archiver import gmail_prune
    seen = {}

    def fake_build(client, db_connection, account_id, cache_path, *,
                   reindex=False, log=None):
        seen["reindex"] = reindex
        seen["account_id"] = account_id
        return set(archived_ids), {"total": len(archived_ids), "added": 0}

    monkeypatch.setattr(gmail_prune, "build_index", fake_build)
    monkeypatch.setattr(gmail_prune, "ArchiveClient", lambda *a, **k: object())
    return seen


def test_dry_run_is_incremental_and_deletes_nothing(tmp_path, monkeypatch):
    seen = _patch_archive(monkeypatch, {"a@x"})
    from outlook_mail_archiver.gmail_prune_config import GmailPruneConfig
    cfg = GmailPruneConfig(delete_mode="soft", labels=(_rule("INBOX"),),
                           source_path=tmp_path)
    mbox = FakeMailbox({"INBOX": {"total": 10, "aged": [(1, _old(), "<a@x>")]}})

    report = run_gmail_prune(_fake_config(tmp_path), cfg, apply=False,
                             today=TODAY, mailbox=mbox)
    assert seen["reindex"] is False          # dry-run stays incremental
    assert seen["account_id"] == 1           # gates on the GMAIL account, not import id 3
    assert report.total_candidates == 1
    assert mbox.trashed == []                 # nothing deleted on a dry run
    assert mbox.logged_out is False           # injected mailbox is not owned/closed


def test_apply_forces_reindex_and_trashes_confirmed(tmp_path, monkeypatch):
    seen = _patch_archive(monkeypatch, {"a@x"})
    from outlook_mail_archiver.gmail_prune_config import GmailPruneConfig
    cfg = GmailPruneConfig(delete_mode="soft", labels=(_rule("INBOX"),),
                           source_path=tmp_path)
    mbox = FakeMailbox({"INBOX": {"total": 10, "aged": [
        (1, _old(), "<a@x>"),     # archived -> deleted
        (2, _old(), "<b@x>"),     # not archived -> spared
    ]}})

    report = run_gmail_prune(_fake_config(tmp_path), cfg, apply=True,
                             today=TODAY, confirm=lambda n: True, mailbox=mbox)
    assert seen["reindex"] is True            # apply forces a full rebuild
    assert mbox.trashed == [("INBOX", 1)]     # only the archived one
    assert report.total_deleted == 1


def test_apply_cancelled_by_confirm_deletes_nothing(tmp_path, monkeypatch):
    _patch_archive(monkeypatch, {"a@x"})
    from outlook_mail_archiver.gmail_prune_config import GmailPruneConfig
    cfg = GmailPruneConfig(delete_mode="soft", labels=(_rule("INBOX"),),
                           source_path=tmp_path)
    mbox = FakeMailbox({"INBOX": {"total": 10, "aged": [(1, _old(), "<a@x>")]}})

    report = run_gmail_prune(_fake_config(tmp_path), cfg, apply=True,
                             today=TODAY, confirm=lambda n: False, mailbox=mbox)
    assert mbox.trashed == []                 # declined -> nothing deleted
    assert report.total_deleted == 0
