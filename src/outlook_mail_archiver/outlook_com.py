"""Read-only access to classic Outlook Desktop over COM.

Everything here is read-only: it never sends, moves, deletes, marks read, or
edits source mail. It extracts each message into a detached ``MessageData``
(plain Python, no live COM references) so the rest of the tool — the .eml
builder, identity, export — needs no COM and is unit-testable without Outlook.

COM runs synchronously on the calling thread (this is a CLI, not an async
server), so a single ``pythoncom.CoInitialize()`` is enough.
"""
from __future__ import annotations

import os
import tempfile
from contextlib import contextmanager
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from email.utils import formataddr
from typing import Iterator

# DASL property tags (unicode variants) used to reach fields the Outlook object
# model does not expose directly.
PR_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x39FE001F"
PR_SENDER_SMTP_ADDRESS = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PR_SENT_REPRESENTING_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"
PR_INTERNET_MESSAGE_ID = "http://schemas.microsoft.com/mapi/proptag/0x1035001F"
PR_TRANSPORT_MESSAGE_HEADERS = "http://schemas.microsoft.com/mapi/proptag/0x007D001F"
PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
PR_ATTACHMENT_HIDDEN = "http://schemas.microsoft.com/mapi/proptag/0x7FFE000B"

OL_FOLDER_INBOX = 6


class OutlookError(Exception):
    pass


@dataclass
class AttachmentData:
    filename: str
    data: bytes
    mime_type: str | None = None
    content_id: str | None = None
    inline: bool = False


@dataclass
class MessageData:
    entry_id: str
    message_class: str
    subject: str
    sender_name: str
    sender_smtp: str
    to: list[str] = field(default_factory=list)
    cc: list[str] = field(default_factory=list)
    bcc: list[str] = field(default_factory=list)
    sent_on: datetime | None = None
    received_time: datetime | None = None
    html_body: str = ""
    text_body: str = ""
    internet_message_id: str = ""
    transport_headers: str = ""
    attachments: list[AttachmentData] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def is_mail(self) -> bool:
        return self.message_class.startswith("IPM.Note")

    @property
    def is_smime(self) -> bool:
        return "SMIME" in self.message_class.upper()

    @property
    def is_encrypted(self) -> bool:
        # IPM.Note.SMIME is encrypted; IPM.Note.SMIME.MultipartSigned is signed.
        mc = self.message_class.upper()
        return mc == "IPM.NOTE.SMIME" or mc.endswith(".SMIME")


def _get_prop(accessor, tag: str):
    try:
        val = accessor.GetProperty(tag)
        return val if val not in (None, "") else None
    except Exception:
        return None


def _session_has_outlook(processes, session_id: int) -> bool:
    """True if a classic ``OUTLOOK.EXE`` process is in Windows session ``session_id``.

    ``processes`` is a sequence of ``(session_id, pid, image_name, ...)`` tuples,
    the shape ``win32ts.WTSEnumerateProcesses`` returns.
    """
    for proc in processes:
        if proc[0] == session_id and str(proc[2] or "").lower() == "outlook.exe":
            return True
    return False


def outlook_in_this_session() -> tuple[bool | None, int | None]:
    """Is classic Outlook running in the Windows session this process is in?

    Returns ``(running, session_id)``. ``running`` is ``None`` when it cannot be
    determined (not Windows, or the session lookup failed).
    """
    try:
        import win32ts

        session_id = win32ts.ProcessIdToSessionId(os.getpid())
        processes = win32ts.WTSEnumerateProcesses(win32ts.WTS_CURRENT_SERVER_HANDLE)
    except Exception:
        return None, None
    return _session_has_outlook(processes, session_id), session_id


def require_outlook_in_session() -> bool | None:
    """Fail fast when classic Outlook is definitely not running in this session.

    COM can only attach to an Outlook in the caller's own Windows session. A
    scheduled task set to "run whether user is logged on or not" runs in the
    background session 0, where the Outlook open on the desktop is out of reach.
    Asking COM for ``Outlook.Application`` there does not fail: it starts a
    second, invisible Outlook and the caller waits on it forever. So check
    first, and raise a clear error instead.

    Returns ``True`` (running here) or ``None`` (could not tell). Raises
    ``OutlookError`` in session 0, or when Outlook is known not to be running
    in this session.
    """
    running, session_id = outlook_in_this_session()
    if session_id == 0:
        # Refused even if an OUTLOOK.EXE is found here: an Outlook in session 0
        # is never the user's own, only a hidden one left by an earlier run.
        raise OutlookError(
            "This process is in Windows session 0, the background session used "
            "by scheduled tasks set to 'Run whether user is logged on or not'. "
            "The Outlook open on the desktop cannot be reached from there. Set "
            "the task to run only when the user is logged on (Interactive "
            "logon); see docs/scheduled-sync-setup.md."
        )
    if running is False:
        raise OutlookError(
            f"Classic Outlook (OUTLOOK.EXE) is not running in this Windows "
            f"session (session {session_id}). Start classic Outlook Desktop "
            f"(not the new Outlook) and try again."
        )
    return running


@contextmanager
def outlook_session(store_name: str = ""):
    """Connect to the running classic Outlook and yield (namespace, store).

    Requires classic OUTLOOK.EXE to be running in the same user session. Never
    starts Outlook: see :func:`require_outlook_in_session`.
    """
    running_here = require_outlook_in_session()

    import pythoncom
    import win32com.client

    pythoncom.CoInitialize()
    try:
        # Attach to the already-running classic Outlook (the charter's premise).
        # GetActiveObject attaches to the live instance. Dispatch is a fallback
        # that attaches to the running singleton, but when no Outlook is in this
        # session it launches a hidden one instead, so it is used only once an
        # Outlook in this session has been positively confirmed. We never use
        # DispatchEx (which can spawn a new instance in an unexpected profile).
        app = None
        try:
            app = win32com.client.GetActiveObject("Outlook.Application")
        except Exception as attach_exc:
            if running_here is not True:
                raise OutlookError(
                    "Could not attach to a running classic Outlook, and could "
                    "not confirm one is running in this user session, so none "
                    "was started. Start classic Outlook Desktop (OUTLOOK.EXE, "
                    "not the new Outlook) in this user session and try again."
                ) from attach_exc
            try:
                app = win32com.client.Dispatch("Outlook.Application")
            except Exception as exc:  # pragma: no cover - needs live Outlook
                raise OutlookError(
                    "Could not connect to a running classic Outlook. Start "
                    "classic Outlook Desktop (OUTLOOK.EXE, not the new Outlook) "
                    "in this user session and try again."
                ) from exc
        try:
            namespace = app.GetNamespace("MAPI")
        except Exception as exc:  # pragma: no cover - needs live Outlook
            raise OutlookError(f"Connected to Outlook but MAPI was unavailable: {exc}") from exc

        store = None
        if store_name:
            for i in range(namespace.Stores.Count):
                candidate = namespace.Stores.Item(i + 1)
                if candidate.DisplayName == store_name:
                    store = candidate
                    break
            if store is None:
                raise OutlookError(f"Store not found: {store_name!r}")
        else:
            store = namespace.DefaultStore
        yield namespace, store
    finally:
        pythoncom.CoUninitialize()


def _walk(folder, prefix: list[str]) -> Iterator[tuple[list[str], object]]:
    segments = prefix + [folder.Name]
    yield segments, folder
    subfolders = folder.Folders
    for i in range(subfolders.Count):
        yield from _walk(subfolders.Item(i + 1), segments)


def list_folders(store) -> Iterator[tuple[list[str], object]]:
    """Yield (segments, folder_com) for every folder under the store root.

    ``segments`` is the list of raw Outlook folder names from the root down; a
    name that itself contains '/' stays a single segment, so callers never
    mistake it for a path separator.
    """
    root = store.GetRootFolder()
    subfolders = root.Folders
    for i in range(subfolders.Count):
        yield from _walk(subfolders.Item(i + 1), [])


def find_folder(store, wanted_path: str):
    """Resolve an export-config folder path (escaped form) to a COM folder."""
    from .paths import parse_config_path

    target = parse_config_path(wanted_path)
    for segments, folder in list_folders(store):
        if segments == target:
            return folder
    return None


def _resolve_sender_smtp(mail) -> str:
    smtp = _get_prop(mail.PropertyAccessor, PR_SENDER_SMTP_ADDRESS)
    if smtp:
        return smtp
    smtp = _get_prop(mail.PropertyAccessor, PR_SENT_REPRESENTING_SMTP)
    if smtp:
        return smtp
    try:
        sender = mail.Sender
        if sender is not None:
            try:
                eu = sender.GetExchangeUser()
                if eu and eu.PrimarySmtpAddress:
                    return eu.PrimarySmtpAddress
            except Exception:
                pass
            smtp = _get_prop(sender.PropertyAccessor, PR_SMTP_ADDRESS)
            if smtp:
                return smtp
    except Exception:
        pass
    addr = getattr(mail, "SenderEmailAddress", "") or ""
    # EX-type (/O=...) addresses are not usable SMTP; prefer empty over garbage.
    return "" if addr.startswith("/") else addr


def _resolve_recipient_smtp(recipient) -> str:
    smtp = _get_prop(recipient.PropertyAccessor, PR_SMTP_ADDRESS)
    if smtp:
        return smtp
    try:
        ae = recipient.AddressEntry
        if ae is not None:
            try:
                eu = ae.GetExchangeUser()
                if eu and eu.PrimarySmtpAddress:
                    return eu.PrimarySmtpAddress
            except Exception:
                pass
            smtp = _get_prop(ae.PropertyAccessor, PR_SMTP_ADDRESS)
            if smtp:
                return smtp
    except Exception:
        pass
    addr = getattr(recipient, "Address", "") or ""
    if addr and not addr.startswith("/"):
        return addr
    return getattr(recipient, "Name", "") or ""


def _to_dt(value) -> datetime | None:
    """Convert a pywintypes datetime to a timezone-aware datetime.

    pywin32 returns a datetime carrying tzinfo (usually UTC). We preserve the
    instant and offset rather than collapsing to naive local time, so the .eml
    Date header keeps the original moment.
    """
    if value is None:
        return None
    try:
        tz = getattr(value, "tzinfo", None) or timezone.utc
        return datetime.fromtimestamp(value.timestamp(), tz=tz)
    except Exception:
        try:
            return datetime(value.year, value.month, value.day,
                            value.hour, value.minute, value.second,
                            tzinfo=timezone.utc)
        except Exception:
            return None


def _extract_attachments(mail) -> tuple[list[AttachmentData], list[str]]:
    """Return (attachments, warnings).

    An attachment that cannot be read (an OLE/embedded object, or a file that
    vanished from temp — e.g. quarantined by endpoint protection) is SKIPPED
    with a warning, never fatal: the message is still archived, flagged as
    missing that attachment.
    """
    out: list[AttachmentData] = []
    warnings: list[str] = []
    attachments = mail.Attachments
    try:
        count = attachments.Count
    except Exception as exc:
        return out, [f"attachments-unreadable: {exc}"]
    if count == 0:
        return out, warnings
    tmpdir = tempfile.mkdtemp(prefix="oma_att_")
    try:
        for i in range(1, count + 1):
            try:
                att = attachments.Item(i)
                filename = getattr(att, "FileName", None) or f"attachment_{i}.bin"
                content_id = _get_prop(att.PropertyAccessor, PR_ATTACH_CONTENT_ID)
                hidden = _get_prop(att.PropertyAccessor, PR_ATTACHMENT_HIDDEN)
                inline = bool(content_id) or bool(hidden)
                safe = "".join(c for c in filename if c not in '\\/:*?"<>|') or f"att_{i}.bin"
                tmp_path = os.path.join(tmpdir, f"{i}_{safe}")
                att.SaveAsFile(tmp_path)
                with open(tmp_path, "rb") as fh:
                    data = fh.read()
                out.append(AttachmentData(
                    filename=filename, data=data,
                    content_id=content_id, inline=inline,
                ))
            except Exception as exc:
                name = locals().get("filename", f"attachment_{i}")
                warnings.append(f"attachment-unreadable:{name}: {exc}")
    finally:
        for fn in os.listdir(tmpdir):
            try:
                os.remove(os.path.join(tmpdir, fn))
            except OSError:
                pass
        try:
            os.rmdir(tmpdir)
        except OSError:
            pass
    return out, warnings


def extract_message(mail) -> MessageData:
    """Detach one Outlook item into plain data. May raise OutlookError."""
    pa = mail.PropertyAccessor
    message_class = getattr(mail, "MessageClass", "") or ""
    is_mail_item = str(message_class).startswith("IPM.Note")

    # Non-mail items (calendar, contacts, tasks) are recorded and then skipped by
    # the exporter, so we do not run the heavy, fragile extraction (recipients,
    # body, attachments) on them — many carry OLE attachments that cannot be
    # saved to a file and would otherwise fail the whole item.
    if not is_mail_item:
        return MessageData(
            entry_id=getattr(mail, "EntryID", ""),
            message_class=message_class,
            subject=getattr(mail, "Subject", "") or "",
            sender_name=getattr(mail, "SenderName", "") or "",
            sender_smtp="",
        )

    to, cc, bcc = [], [], []
    warnings: list[str] = []
    try:
        recipients = mail.Recipients
        total = recipients.Count
        for i in range(1, total + 1):
            try:
                r = recipients.Item(i)
                smtp = _resolve_recipient_smtp(r)
                display = getattr(r, "Name", "") or ""
                # formataddr quotes display names containing commas/specials so a
                # name like "Doe, Jane" does not split into two addresses.
                formatted = formataddr((display, smtp)) if smtp else (display or "")
                rtype = getattr(r, "Type", 1)
                if rtype == 2:
                    cc.append(formatted)
                elif rtype == 3:
                    bcc.append(formatted)
                else:
                    to.append(formatted)
            except Exception as exc:
                warnings.append(f"recipient-{i}-unreadable: {exc}")
    except Exception as exc:
        warnings.append(f"recipients-enumeration-failed: {exc}")

    if "SMIME" in str(message_class).upper():
        warnings.append(f"smime-item:{message_class}")

    attachments, att_warnings = _extract_attachments(mail)
    warnings.extend(att_warnings)

    return MessageData(
        entry_id=getattr(mail, "EntryID", ""),
        message_class=message_class,
        subject=getattr(mail, "Subject", "") or "",
        sender_name=getattr(mail, "SenderName", "") or "",
        sender_smtp=_resolve_sender_smtp(mail),
        to=to, cc=cc, bcc=bcc,
        warnings=warnings,
        sent_on=_to_dt(getattr(mail, "SentOn", None)),
        received_time=_to_dt(getattr(mail, "ReceivedTime", None)),
        html_body=getattr(mail, "HTMLBody", "") or "",
        text_body=getattr(mail, "Body", "") or "",
        internet_message_id=_get_prop(pa, PR_INTERNET_MESSAGE_ID) or "",
        transport_headers=_get_prop(pa, PR_TRANSPORT_MESSAGE_HEADERS) or "",
        attachments=attachments,
    )


def iter_folder_items(folder, date_from: date | None = None,
                      date_to: date | None = None) -> Iterator[object]:
    """Yield mail COM items in a folder, optionally filtered by received date.

    Yields the live COM items newest-first; the caller extracts and releases
    them one at a time to keep memory bounded on large folders.

    The collection is live: mail moved or deleted during the scan shifts every
    later index down. So when the count drops, step back by that much and skip
    what was already yielded. Otherwise the scan would miss the neighbours of a
    removed item, or run off the end ("Array index out of bounds").
    """
    items = folder.Items
    try:
        items.Sort("[ReceivedTime]", True)
    except Exception:
        pass
    yielded: set[str] = set()
    last = items.Count
    i = 1
    while True:
        count = items.Count
        if count < last:
            # One extra step covers a removal just before the previous read.
            i = max(1, i - (last - count) - 1)
        last = count
        if i > count:
            return
        try:
            item = items.Item(i)
        except Exception:
            if items.Count < last:
                continue  # removed since the count above: step back and retry
            raise
        i += 1
        if date_from or date_to:
            rt = _to_dt(_read(item, "ReceivedTime"))
            if rt is not None:
                d = rt.date()
                if date_from and d < date_from:
                    continue
                if date_to and d > date_to:
                    continue
        entry_id = _read(item, "EntryID")
        if entry_id:
            if entry_id in yielded:
                continue
            yielded.add(entry_id)
        yield item


def _read(item, name: str):
    """A property, or None if the item was moved or deleted since it was fetched.

    The item is still yielded, so the caller reports it as a failure.
    """
    try:
        return getattr(item, name, None)
    except Exception:
        return None
