"""Optional Windows Search SystemIndex (mapi16) deep-search accelerator.

Note: Windows Search SystemIndex is extremely fast (~20-50 ms even when Outlook is closed)
and indexes full message bodies + attachment text across all folders, BUT it can have
indexing gaps on recent folders. Therefore Speedlookoor uses SQLite+GetTable as the
complete source of truth and exposes SystemIndex strictly as an opt-in `--deep` fallback.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any

from .text import decode_mapi16_entry_id, flatten_text

PROVIDER = 'Provider=Search.CollatorDSO.1;Extended Properties="Application=Windows"'


def _escape_sql(val: str) -> str:
    return val.replace("'", "''")


def _utc_to_local_str(val: Any) -> str:
    if not isinstance(val, datetime):
        return ""
    try:
        if val.tzinfo is None:
            dt_utc = val.replace(tzinfo=timezone.utc)
        else:
            dt_utc = val.astimezone(timezone.utc)
        return dt_utc.astimezone().replace(tzinfo=None).strftime("%Y-%m-%d %H:%M:%S")
    except Exception:
        return val.strftime("%Y-%m-%d %H:%M:%S")


def search_windows_index(
    query: str,
    *,
    mailbox: str | None = None,
    folder: str | None = None,
    limit: int = 30,
) -> list[dict[str, Any]]:
    """Run a ~30-50 ms full-text CONTAINS query against Windows Search `mapi16`."""
    import win32com.client  # type: ignore[import-untyped]

    terms = [t for t in query.strip().split() if t]
    if not terms:
        return []
    contains_expr = " AND ".join(f'"{t.replace(chr(34), "")}"' for t in terms)

    where = [
        "System.Search.Store = 'mapi16'",
        "System.Kind = 'email'",
        f"CONTAINS(*, '{_escape_sql(contains_expr)}')",
    ]
    if mailbox:
        where.append(
            f"System.ItemFolderPathDisplay LIKE '/{_escape_sql(mailbox)}%'"
        )
    if folder:
        where.append(
            f"System.ItemFolderPathDisplay LIKE '%{_escape_sql(folder)}%'"
        )

    sql = (
        f"SELECT TOP {int(limit)} "
        "System.ItemUrl, "
        "System.ItemFolderPathDisplay, "
        "System.Message.DateReceived, "
        "System.Message.FromName, "
        "System.Message.FromAddress, "
        "System.Message.ToAddress, "
        "System.Subject, "
        "System.Search.AutoSummary "
        "FROM SystemIndex "
        f"WHERE {' AND '.join(where)} "
        "ORDER BY System.Message.DateReceived DESC"
    )

    conn = win32com.client.Dispatch("ADODB.Connection")
    rs = win32com.client.Dispatch("ADODB.Recordset")
    results: list[dict[str, Any]] = []
    try:
        conn.Open(PROVIDER)
        rs.Open(sql, conn)
        while not rs.EOF:
            url = str(rs.Fields("System.ItemUrl").Value or "")
            entry_id = decode_mapi16_entry_id(url)
            folder_path = str(rs.Fields("System.ItemFolderPathDisplay").Value or "")
            # Folder path looks like "/mailbox@domain.com/Inbox/Sub"
            parts = [p for p in folder_path.strip("/").split("/") if p]
            mb = parts[0] if parts else ""
            fld = "/".join(parts[1:]) if len(parts) > 1 else ""
            from_addr = rs.Fields("System.Message.FromAddress").Value
            if isinstance(from_addr, (tuple, list)):
                from_addr = from_addr[0] if from_addr else ""
            from_name = rs.Fields("System.Message.FromName").Value
            if isinstance(from_name, (tuple, list)):
                from_name = from_name[0] if from_name else ""
            who = str(from_addr or from_name or "").strip()
            if who and "@" not in who and from_name:
                who = str(from_name).strip()

            results.append(
                {
                    "entry_id": entry_id or "",
                    "mailbox": mb,
                    "folder": fld,
                    "msg_time": _utc_to_local_str(
                        rs.Fields("System.Message.DateReceived").Value
                    ),
                    "sender": who,
                    "subject": str(rs.Fields("System.Subject").Value or "").strip(),
                    "preview": flatten_text(
                        str(rs.Fields("System.Search.AutoSummary").Value or ""), 200
                    ),
                }
            )
            rs.MoveNext()
    finally:
        try:
            rs.Close()
        except Exception:
            pass
        try:
            conn.Close()
        except Exception:
            pass
    return results
