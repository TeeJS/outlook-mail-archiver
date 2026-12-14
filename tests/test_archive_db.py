"""Tests for the direct-DB archive index — the connection-string parser and the
DB-vs-HTTP selection in build_index. No live database: the parser is pure and
the DB read is monkeypatched, so these run anywhere.
"""
from __future__ import annotations

import pytest

from outlook_mail_archiver import archive_db, prune
from outlook_mail_archiver.verify import ArchiveError


# --------------------------------------------------------------------------- #
# parse_connection_string — accepts the archive's .NET connection string as-is.
# --------------------------------------------------------------------------- #

def test_parses_dotnet_connection_string():
    kw = archive_db.parse_connection_string(
        "Host=192.168.1.25;Port=5001;Database=mailarchiver;"
        "Username=mailarchiver;Password=secret;")
    assert kw == {"host": "192.168.1.25", "port": 5001, "dbname": "mailarchiver",
                  "user": "mailarchiver", "password": "secret"}


def test_password_may_contain_equals_and_specials():
    # Only the first '=' splits a segment, so a password with '=' survives whole.
    kw = archive_db.parse_connection_string(
        "Host=h;Port=1;Database=d;Username=u;Password=a=b!?c")
    assert kw["password"] == "a=b!?c"


def test_keys_are_case_insensitive_and_trailing_semicolon_ignored():
    kw = archive_db.parse_connection_string(
        "HOST=h;port=5432;DataBase=d;USERNAME=u;password=p;")
    assert kw == {"host": "h", "port": 5432, "dbname": "d",
                  "user": "u", "password": "p"}


def test_missing_field_is_a_clear_error():
    with pytest.raises(ArchiveError, match="missing the 'password' field"):
        archive_db.parse_connection_string("Host=h;Port=1;Database=d;Username=u")


def test_non_numeric_port_is_a_clear_error():
    with pytest.raises(ArchiveError, match="non-numeric Port"):
        archive_db.parse_connection_string(
            "Host=h;Port=NaN;Database=d;Username=u;Password=p")


# --------------------------------------------------------------------------- #
# build_index — prefer the DB, fall back to HTTP, honour a blank connection.
# --------------------------------------------------------------------------- #

def test_db_connection_is_used_and_http_is_not(monkeypatch, tmp_path):
    monkeypatch.setattr(archive_db, "account_message_ids",
                        lambda conn, acct, **kw: {"a@x", "b@x"})

    def _fail_http(*a, **k):
        raise AssertionError("refresh_index must not run when the DB read works")
    monkeypatch.setattr(prune, "refresh_index", _fail_http)

    ids, stats = prune.build_index(object(), "Host=h;Port=1;Database=d;"
                                   "Username=u;Password=p", 1, tmp_path / "idx.json")
    assert ids == {"a@x", "b@x"}
    assert stats["mode"] == "db" and stats["total"] == 2


def test_db_failure_falls_back_to_http(monkeypatch, tmp_path):
    def _boom(conn, acct, **kw):
        raise ArchiveError("archive database read failed: connection refused")
    monkeypatch.setattr(archive_db, "account_message_ids", _boom)

    called = {}
    def _http(client, account_id, cache_path, *, reindex=False, log=lambda _m: None):
        called["yes"] = True
        return {"http@x"}, {"total": 1, "added": 1, "mode": "full", "skipped": 0}
    monkeypatch.setattr(prune, "refresh_index", _http)

    msgs = []
    ids, stats = prune.build_index(object(), "Host=h;Port=1;Database=d;Username=u;"
                                   "Password=p", 1, tmp_path / "idx.json",
                                   log=msgs.append)
    assert ids == {"http@x"} and called.get("yes") and stats["mode"] == "full"
    assert any("falling back" in m for m in msgs)


def test_blank_db_connection_uses_http(monkeypatch, tmp_path):
    def _no_db(*a, **k):
        raise AssertionError("DB read must not run when db_connection is blank")
    monkeypatch.setattr(archive_db, "account_message_ids", _no_db)

    def _http(client, account_id, cache_path, *, reindex=False, log=lambda _m: None):
        return {"http@x"}, {"total": 1, "added": 1, "mode": "full", "skipped": 0}
    monkeypatch.setattr(prune, "refresh_index", _http)

    ids, stats = prune.build_index(object(), "", 1, tmp_path / "idx.json")
    assert ids == {"http@x"} and stats["mode"] == "full"


# --------------------------------------------------------------------------- #
# account_index / ArchiveClient — the same fast path for verify and incremental
# export, so a sync run takes seconds instead of one API call per archived mail.
# --------------------------------------------------------------------------- #

def test_index_from_rows_normalises_ids_and_counts_subjects():
    index = archive_db.index_from_rows([
        ("<a@x.com>", "Hello  World"),     # brackets stripped, as _norm does
        ("a@x.com", "hello world"),        # same id, same subject -> one id, two subjects
        (None, "No id here"),              # still backs the subject fallback
        ("b@x.com", None),
        ("", ""),
    ])
    assert index.message_ids == {"a@x.com", "b@x.com"}
    assert index.subject_counts == {"hello world": 2, "no id here": 1}


def _client(**kw):
    from outlook_mail_archiver.verify import ArchiveClient
    return ArchiveClient("http://x", "key", 3, throttle=0, sleep=lambda s: None, **kw)


def test_client_reads_index_from_database_and_skips_http(monkeypatch):
    from outlook_mail_archiver.verify import ArchiveIndex
    seen = {}

    def fake_index(conn, account_id, **kw):
        seen["args"] = (conn, account_id)
        return ArchiveIndex(message_ids={"a@x"}, subject_counts={"s": 1})
    monkeypatch.setattr(archive_db, "account_index", fake_index)
    logs = []
    client = _client(db_connection="Host=h;Port=1;Database=d;Username=u;Password=p",
                     log=logs.append)
    monkeypatch.setattr(client, "_http_index", lambda from_date=None: pytest.fail(
        "HTTP index must not run when the database read works"))

    index = client.account_index(from_date="ignored-by-the-db-path")
    assert index.message_ids == {"a@x"} and index.subject_counts == {"s": 1}
    assert seen["args"][1] == 3
    assert client.index_source == "database"
    assert any("database" in line for line in logs)
    assert client.account_message_ids() == {"a@x"}


def test_client_falls_back_to_http_when_database_unreadable(monkeypatch):
    from outlook_mail_archiver.verify import ArchiveIndex

    def boom(conn, account_id, **kw):
        raise ArchiveError("archive database read failed: connection refused")
    monkeypatch.setattr(archive_db, "account_index", boom)
    logs = []
    client = _client(db_connection="Host=h;Port=1;Database=d;Username=u;Password=p",
                     log=logs.append)
    calls = []

    def http(from_date=None):
        calls.append(from_date)
        return ArchiveIndex(message_ids={"h@x"}, subject_counts={})
    monkeypatch.setattr(client, "_http_index", http)

    assert client.account_index(from_date="2026-12-01").message_ids == {"h@x"}
    assert calls == ["2026-12-01"]          # the window still reaches the HTTP path
    assert client.index_source == "api"
    assert any("falling back" in line for line in logs)


def test_client_without_db_connection_uses_http(monkeypatch):
    from outlook_mail_archiver.verify import ArchiveIndex
    monkeypatch.setattr(archive_db, "account_index", lambda *a, **k: pytest.fail(
        "database must not be touched when db_connection is blank"))
    client = _client(db_connection="   ")
    monkeypatch.setattr(client, "_http_index", lambda from_date=None: ArchiveIndex(
        message_ids={"h@x"}, subject_counts={}))
    assert client.account_index().message_ids == {"h@x"}
    assert client.index_source == "api"


def test_verify_confirms_a_package_from_the_database_index(monkeypatch):
    from outlook_mail_archiver.verify import ArchiveIndex, verify
    monkeypatch.setattr(archive_db, "account_index", lambda conn, acct, **kw: ArchiveIndex(
        message_ids={"one@x"}, subject_counts={"one": 1, "two": 1}))
    client = _client(db_connection="Host=h;Port=1;Database=d;Username=u;Password=p")
    monkeypatch.setattr(client, "_http_index", lambda from_date=None: pytest.fail("no HTTP"))
    manifest = {"totals": {}, "messages": [
        {"status": "exported", "message_id": "one@x", "subject": "One"},
        {"status": "exported", "message_id": "rederived@x", "subject": "Two"},   # subject fallback
        {"status": "exported", "message_id": "gone@x", "subject": "Three"},
    ]}
    result = verify(manifest, client)
    assert (result.present, result.present_fallback) == (1, 1)
    assert result.missing == ["gone@x"]
    assert not result.errors
