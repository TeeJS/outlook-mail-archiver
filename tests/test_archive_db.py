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
