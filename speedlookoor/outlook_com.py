"""READ-ONLY Classic Outlook COM adapter using unfiltered GetTable + Sort + chunked early exit.

NEVER sends, saves, moves, deletes, creates, or modifies any Outlook item or folder.
"""

from __future__ import annotations

from datetime import datetime, timedelta
from typing import Any

from .db import MessageRow
from .text import filter_real_attachments, flatten_text, resolve_sender, sanitize_untrusted_text

OL_FOLDER_INBOX = 6
OL_FOLDER_SENT = 5
OL_FOLDER_DRAFTS = 16
OL_FOLDER_DELETED = 3
OL_FOLDER_JUNK = 23

NAMED_FOLDERS: dict[str, tuple[int, str]] = {
    "inbox": (OL_FOLDER_INBOX, "ReceivedTime"),
    "sent": (OL_FOLDER_SENT, "SentOn"),
    "sent items": (OL_FOLDER_SENT, "SentOn"),
    "drafts": (OL_FOLDER_DRAFTS, "LastModificationTime"),
    "deleted": (OL_FOLDER_DELETED, "ReceivedTime"),
    "junk": (OL_FOLDER_JUNK, "ReceivedTime"),
}

# MAPI proptags fetched in bulk inside GetTable (zero per-item COM RPC overhead)
PROP_SENDER_EMAIL = "http://schemas.microsoft.com/mapi/proptag/0x0C1F001F"
PROP_SENDER_TYPE = "http://schemas.microsoft.com/mapi/proptag/0x0C1E001F"
PROP_SENDER_SMTP = "http://schemas.microsoft.com/mapi/proptag/0x5D01001F"
PROP_DISPLAY_TO = "http://schemas.microsoft.com/mapi/proptag/0x0E04001F"
PROP_HAS_ATTACH = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B"
PROP_BODY_PREVIEW = "http://schemas.microsoft.com/mapi/proptag/0x1000001F"
PROP_CONVERSATION_ID = "http://schemas.microsoft.com/mapi/proptag/0x30130102"


def _outlook_dt_to_local_naive(val: Any) -> datetime | None:
    """Convert pywin32 Outlook datetime to local naive datetime.

    pywin32 stamps tzinfo=UTC onto Outlook's local wall-clock datetime; strip tzinfo
    rather than converting with astimezone() so local times stay exact.
    """
    if val is None:
        return None
    if isinstance(val, datetime):
        if val.year < 1900 or val.year > 2100:
            return None
        return val.replace(tzinfo=None)
    return None


def _fmt_dt(dt: datetime | None) -> str:
    return dt.strftime("%Y-%m-%d %H:%M:%S") if dt else ""


def _bytes_to_hex(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, (bytes, bytearray, memoryview)):
        return bytes(val).hex().upper()
    if isinstance(val, str):
        return val.strip().upper()
    try:
        return bytes(val).hex().upper()
    except Exception:
        return ""


def connect_outlook(allow_launch: bool = True) -> tuple[Any, Any, bool]:
    """Return (outlook_app, mapi_namespace, was_already_running).

    Tries GetActiveObject first so we never trigger a 3-5s cold Outlook boot unless needed.
    """
    import win32com.client  # type: ignore[import-untyped]

    try:
        app = win32com.client.GetActiveObject("Outlook.Application")
        return app, app.GetNamespace("MAPI"), True
    except Exception:
        if not allow_launch:
            return None, None, False
        app = win32com.client.Dispatch("Outlook.Application")
        return app, app.GetNamespace("MAPI"), False


def list_stores(ns: Any) -> list[dict[str, Any]]:
    stores: list[dict[str, Any]] = []
    for store in ns.Stores:
        try:
            stores.append(
                {
                    "name": str(store.DisplayName),
                    "store_id": str(store.StoreID),
                    "is_default": bool(getattr(store, "IsDataFileStore", False)),
                }
            )
        except Exception:
            continue
    return stores


def find_store(ns: Any, mailbox: str | None) -> Any:
    if not mailbox:
        return ns.DefaultStore
    target = mailbox.strip().lower()
    for store in ns.Stores:
        try:
            if str(store.DisplayName).strip().lower() == target:
                return store
        except Exception:
            continue
    matches = [
        s for s in ns.Stores if target in str(getattr(s, "DisplayName", "")).lower()
    ]
    if len(matches) == 1:
        return matches[0]
    available = ", ".join(str(s.DisplayName) for s in ns.Stores)
    raise ValueError(f"Mailbox '{mailbox}' is not in this Outlook profile. Available: {available}")


def resolve_folder(store: Any, folder_spec: str) -> tuple[Any, str, str]:
    """Resolve folder name or slash-path (e.g. 'Inbox', 'Sent', 'Inbox/Projects').

    Returns (com_folder, canonical_folder_name, time_property_name).
    """
    spec = (folder_spec or "Inbox").strip().strip("/\\")
    lower = spec.lower()
    if lower in NAMED_FOLDERS:
        ol_id, time_prop = NAMED_FOLDERS[lower]
        canonical = "Sent" if ol_id == OL_FOLDER_SENT else spec.title()
        return store.GetDefaultFolder(ol_id), canonical, time_prop

    parts = [p for p in spec.replace("\\", "/").split("/") if p]
    first_lower = parts[0].lower()
    if first_lower in NAMED_FOLDERS:
        ol_id, time_prop = NAMED_FOLDERS[first_lower]
        cur = store.GetDefaultFolder(ol_id)
        rest = parts[1:]
    else:
        cur = store.GetRootFolder()
        time_prop = "ReceivedTime"
        rest = parts

    for seg in rest:
        found = None
        for sub in cur.Folders:
            if str(sub.Name).lower() == seg.lower():
                found = sub
                break
        if found is None:
            raise ValueError(f"Folder '{spec}' not found under '{store.DisplayName}'.")
        cur = found
    return cur, "/".join(parts), time_prop


def list_folders(store: Any, max_depth: int = 3) -> list[dict[str, Any]]:
    results: list[dict[str, Any]] = []

    def walk(folder: Any, prefix: str, depth: int) -> None:
        if depth > max_depth:
            return
        try:
            for sub in folder.Folders:
                name = str(sub.Name)
                path = f"{prefix}/{name}" if prefix else name
                try:
                    count = int(sub.Items.Count)
                except Exception:
                    count = -1
                results.append({"path": path, "count": count})
                walk(sub, path, depth + 1)
        except Exception:
            return

    walk(store.GetRootFolder(), "", 1)
    return results


def fetch_folder_entry_ids(store: Any, folder_spec: str, chunk_size: int = 4000) -> set[str]:
    """Fast single-column EntryID scan for move/delete reconciliation (~650ms for 15k items)."""
    folder, _, _ = resolve_folder(store, folder_spec)
    tbl = folder.GetTable()
    tbl.Columns.RemoveAll()
    tbl.Columns.Add("EntryID")
    live_ids: set[str] = set()
    while not tbl.EndOfTable:
        batch = tbl.GetArray(chunk_size)
        if not batch:
            break
        for rec in batch:
            eid = str(rec[0] or "")
            if eid:
                live_ids.add(eid)
    return live_ids


def fetch_folder_table(
    store: Any,
    folder_spec: str,
    *,
    since_mod: datetime | None = None,
    after: datetime | None = None,
    before: datetime | None = None,
    include_preview: bool = True,
    chunk_size: int = 512,
    max_rows: int | None = None,
) -> tuple[list[MessageRow], str, str, str]:
    """Read messages via unfiltered GetTable() + Sort DESC + chunked GetArray early exit.

    Avoids the 6.5s first-run GetTable(filter) penalty AND avoids Items.Sort + COM loops.
    Returns (rows, store_id, max_mod_time_str, newest_msg_time_str).
    """
    folder, canonical_folder, time_prop = resolve_folder(store, folder_spec)
    mailbox = str(store.DisplayName)
    store_id = str(store.StoreID)

    tbl = folder.GetTable()
    tbl.Columns.RemoveAll()
    cols = [
        "EntryID",              # 0
        time_prop,              # 1
        "LastModificationTime", # 2
        "SenderName",           # 3
        PROP_SENDER_EMAIL,      # 4
        PROP_SENDER_TYPE,       # 5
        PROP_SENDER_SMTP,       # 6
        PROP_DISPLAY_TO,        # 7
        "Subject",              # 8
        PROP_HAS_ATTACH,        # 9
        PROP_CONVERSATION_ID,   # 10
    ]
    if include_preview:
        cols.append(PROP_BODY_PREVIEW)  # 11
    for col in cols:
        tbl.Columns.Add(col)

    sort_col = "LastModificationTime" if since_mod is not None else time_prop
    tbl.Sort(sort_col, True)

    mod_cutoff = (since_mod - timedelta(minutes=5)) if since_mod is not None else None

    rows: list[MessageRow] = []
    max_mod_str = ""
    newest_msg_str = ""
    stop = False

    while not tbl.EndOfTable and not stop:
        batch = tbl.GetArray(chunk_size)
        if not batch:
            break
        for rec in batch:
            entry_id = str(rec[0] or "")
            if not entry_id:
                continue
            msg_dt = _outlook_dt_to_local_naive(rec[1])
            mod_dt = _outlook_dt_to_local_naive(rec[2]) or msg_dt
            if msg_dt is None:
                continue

            msg_str = _fmt_dt(msg_dt)
            mod_str = _fmt_dt(mod_dt)
            if msg_str > newest_msg_str:
                newest_msg_str = msg_str
            if mod_str > max_mod_str:
                max_mod_str = mod_str

            if mod_cutoff is not None and mod_dt is not None and mod_dt < mod_cutoff:
                stop = True
                break
            if after is not None and msg_dt < after:
                stop = True
                break
            if before is not None and msg_dt >= before:
                continue

            sender_name = sanitize_untrusted_text(str(rec[3] or "")).strip()
            sender_raw = str(rec[4] or "").strip()
            sender_type = str(rec[5] or "").strip()
            sender_smtp = str(rec[6] or "").strip()
            to_line = sanitize_untrusted_text(str(rec[7] or "")).strip()
            subject = sanitize_untrusted_text(str(rec[8] or "")).strip()
            has_attach = 1 if bool(rec[9]) else 0
            conv_id = _bytes_to_hex(rec[10])
            preview_raw = str(rec[11] or "") if include_preview and len(rec) > 11 else ""
            preview = flatten_text(preview_raw, 255) if preview_raw else ""

            resolved = resolve_sender(sender_name, sender_raw, sender_type, sender_smtp)

            rows.append(
                MessageRow(
                    entry_id=entry_id,
                    store_id=store_id,
                    mailbox=mailbox,
                    folder=canonical_folder,
                    msg_time=msg_str,
                    mod_time=mod_str,
                    sender_name=sender_name,
                    sender_addr=resolved,
                    to_line=to_line,
                    subject=subject,
                    preview=preview,
                    conversation_id=conv_id,
                    has_attach=has_attach,
                )
            )
            if max_rows is not None and len(rows) >= max_rows:
                stop = True
                break

    return rows, store_id, max_mod_str, newest_msg_str


def open_item_full(ns: Any, entry_id: str, store_id: str | None = None) -> dict[str, Any]:
    """Read a single item's full plain-text body & non-inline attachments (read-only)."""
    item = None
    last_err: Exception | None = None
    if store_id:
        try:
            item = ns.GetItemFromID(entry_id, store_id)
        except Exception as exc:
            last_err = exc
    if item is None:
        try:
            item = ns.GetItemFromID(entry_id)
        except Exception as exc:
            raise RuntimeError(
                f"Unable to open item (it may have been moved or deleted from the local cache): {last_err or exc}"
            ) from exc

    sender_name = str(getattr(item, "SenderName", "") or "")
    sender_addr = str(getattr(item, "SenderEmailAddress", "") or "")
    addr_type = str(getattr(item, "SenderEmailType", "") or "")
    smtp_addr = ""
    if addr_type.upper() == "EX":
        try:
            smtp_addr = str(item.PropertyAccessor.GetProperty(PROP_SENDER_SMTP) or "")
        except Exception:
            smtp_addr = ""

    who = resolve_sender(sender_name, sender_addr, addr_type, smtp_addr)
    to_line = sanitize_untrusted_text(str(getattr(item, "To", "") or ""))
    subject = sanitize_untrusted_text(str(getattr(item, "Subject", "") or ""))
    body = sanitize_untrusted_text(str(getattr(item, "Body", "") or ""))

    dt = _outlook_dt_to_local_naive(
        getattr(item, "ReceivedTime", None) or getattr(item, "SentOn", None)
    )
    raw_names: list[str] = []
    try:
        for att in item.Attachments:
            raw_names.append(str(att.FileName))
    except Exception:
        pass
    attachments = filter_real_attachments(raw_names)

    return {
        "sender": who,
        "to": to_line,
        "subject": subject,
        "msg_time": _fmt_dt(dt),
        "body": body,
        "attachments": attachments,
    }
