"""Outlook attach guard: never start a hidden Outlook, fail with a clear error.

Regression for the nightly sync that hung for a month: the scheduled task ran
in session 0, could not attach to the desktop Outlook, fell back to COM
``Dispatch`` and waited forever on the invisible Outlook that started.
"""
from __future__ import annotations

import sys
import types

import pytest

from outlook_mail_archiver import outlook_com
from outlook_mail_archiver.outlook_com import (OutlookError, _session_has_outlook,
                                               outlook_session,
                                               require_outlook_in_session)

# (session_id, pid, image_name, user_sid) as WTSEnumerateProcesses returns them.
PROCS = [
    (0, 4, "System", None),
    (0, 5352, "OUTLOOK.EXE", None),
    (1, 15444, "outlook.exe", None),
    (1, 4204, "python.exe", None),
    (2, 900, None, None),
]


def test_session_has_outlook_matches_session_and_name_case_insensitively():
    assert _session_has_outlook(PROCS, 0) is True
    assert _session_has_outlook(PROCS, 1) is True
    assert _session_has_outlook(PROCS, 2) is False
    assert _session_has_outlook([], 1) is False


def _where(monkeypatch, running, session_id):
    monkeypatch.setattr(outlook_com, "outlook_in_this_session",
                        lambda: (running, session_id))


def test_require_refuses_session_zero_even_with_an_outlook_there(monkeypatch):
    _where(monkeypatch, True, 0)
    with pytest.raises(OutlookError, match="session 0"):
        require_outlook_in_session()


def test_require_raises_when_outlook_not_running_in_this_session(monkeypatch):
    _where(monkeypatch, False, 1)
    with pytest.raises(OutlookError, match="not running in this Windows session"):
        require_outlook_in_session()


def test_require_passes_when_running_or_unknown(monkeypatch):
    _where(monkeypatch, True, 1)
    assert require_outlook_in_session() is True
    _where(monkeypatch, None, None)
    assert require_outlook_in_session() is None


def test_outlook_in_this_session_is_unknown_without_pywin32(monkeypatch):
    monkeypatch.setitem(sys.modules, "win32ts", None)  # import raises ImportError
    assert outlook_com.outlook_in_this_session() == (None, None)


class _FakeCom:
    """Stand-in for pythoncom + win32com.client that records what was called."""

    def __init__(self, monkeypatch, *, active_ok: bool):
        self.calls: list[str] = []
        pythoncom = types.ModuleType("pythoncom")
        pythoncom.CoInitialize = lambda: self.calls.append("CoInitialize")
        pythoncom.CoUninitialize = lambda: self.calls.append("CoUninitialize")
        client = types.ModuleType("win32com.client")
        client.GetActiveObject = self._get_active(active_ok)
        client.Dispatch = self._dispatch
        win32com = types.ModuleType("win32com")
        win32com.client = client
        monkeypatch.setitem(sys.modules, "pythoncom", pythoncom)
        monkeypatch.setitem(sys.modules, "win32com", win32com)
        monkeypatch.setitem(sys.modules, "win32com.client", client)

    def _app(self):
        store = types.SimpleNamespace(DisplayName="Mailbox")
        ns = types.SimpleNamespace(DefaultStore=store)
        return types.SimpleNamespace(GetNamespace=lambda name: ns)

    def _get_active(self, ok):
        def get_active(progid):
            self.calls.append("GetActiveObject")
            if not ok:
                raise RuntimeError("Operation unavailable")
            return self._app()
        return get_active

    def _dispatch(self, progid):
        self.calls.append("Dispatch")
        return self._app()


def test_session_never_touches_com_when_outlook_is_not_here(monkeypatch):
    fake = _FakeCom(monkeypatch, active_ok=False)
    _where(monkeypatch, False, 1)
    with pytest.raises(OutlookError):
        with outlook_session():
            pass
    assert fake.calls == []


def test_session_does_not_dispatch_when_outlook_presence_is_unknown(monkeypatch):
    fake = _FakeCom(monkeypatch, active_ok=False)
    _where(monkeypatch, None, None)
    with pytest.raises(OutlookError, match=r"none\s+was started"):
        with outlook_session():
            pass
    assert "Dispatch" not in fake.calls
    assert fake.calls[-1] == "CoUninitialize"


def test_session_falls_back_to_dispatch_only_when_outlook_confirmed_here(monkeypatch):
    fake = _FakeCom(monkeypatch, active_ok=False)
    _where(monkeypatch, True, 1)
    with outlook_session() as (_ns, store):
        assert store.DisplayName == "Mailbox"
    assert fake.calls == ["CoInitialize", "GetActiveObject", "Dispatch", "CoUninitialize"]


def test_session_attaches_without_dispatch_when_active_object_works(monkeypatch):
    fake = _FakeCom(monkeypatch, active_ok=True)
    _where(monkeypatch, True, 1)
    with outlook_session() as (_ns, store):
        assert store.DisplayName == "Mailbox"
    assert "Dispatch" not in fake.calls
