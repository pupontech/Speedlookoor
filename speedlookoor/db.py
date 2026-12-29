"""SQLite WAL + FTS5 local email cache with secure_delete, DPAPI body cache, threading, and reconcile."""

from __future__ import annotations

import json
import os
import re
import sqlite3
from dataclasses import dataclass
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Iterable

from .security import dpapi_decrypt, dpapi_encrypt, ensure_private_dir

SCHEMA_SQL = """
PRAGMA journal_mode=WAL;
PRAGMA synchronous=NORMAL;
PRAGMA temp_store=MEMORY;
PRAGMA secure_delete=ON;

CREATE TABLE IF NOT EXISTS messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    entry_id TEXT NOT NULL,
    store_id TEXT NOT NULL,
    mailbox TEXT NOT NULL,
    folder TEXT NOT NULL,
    msg_time TEXT NOT NULL,
    mod_time TEXT NOT NULL,
    sender_name TEXT NOT NULL DEFAULT '',
    sender_addr TEXT NOT NULL DEFAULT '',
    to_line TEXT NOT NULL DEFAULT '',
    subject TEXT NOT NULL DEFAULT '',
    preview TEXT NOT NULL DEFAULT '',
    body TEXT,
    body_dpapi BLOB,
    body_cached_at TEXT NOT NULL DEFAULT '',
    conversation_id TEXT NOT NULL DEFAULT '',
    has_attach INTEGER NOT NULL DEFAULT 0,
    attachments TEXT NOT NULL DEFAULT '',
    UNIQUE(store_id, entry_id)
);

CREATE INDEX IF NOT EXISTS idx_messages_mb_folder_time
    ON messages(mailbox, folder, msg_time);

CREATE INDEX IF NOT EXISTS idx_messages_time
    ON messages(msg_time);

CREATE INDEX IF NOT EXISTS idx_messages_mb_folder_mod
    ON messages(mailbox, folder, mod_time);

CREATE INDEX IF NOT EXISTS idx_messages_conv
    ON messages(mailbox, conversation_id, msg_time);

CREATE VIRTUAL TABLE IF NOT EXISTS messages_fts USING fts5(
    subject,
    sender_name,
    sender_addr,
    to_line,
    preview,
    body,
    attachments,
    content='messages',
    content_rowid='id',
    tokenize='unicode61 remove_diacritics 2'
);

CREATE TRIGGER IF NOT EXISTS messages_ai AFTER INSERT ON messages BEGIN
    INSERT INTO messages_fts(rowid, subject, sender_name, sender_addr, to_line, preview, body, attachments)
    VALUES (new.id, new.subject, new.sender_name, new.sender_addr, new.to_line, new.preview, COALESCE(new.body, ''), new.attachments);
END;

CREATE TRIGGER IF NOT EXISTS messages_ad AFTER DELETE ON messages BEGIN
    INSERT INTO messages_fts(messages_fts, rowid, subject, sender_name, sender_addr, to_line, preview, body, attachments)
    VALUES ('delete', old.id, old.subject, old.sender_name, old.sender_addr, old.to_line, old.preview, COALESCE(old.body, ''), old.attachments);
END;

CREATE TRIGGER IF NOT EXISTS messages_au AFTER UPDATE ON messages BEGIN
    INSERT INTO messages_fts(messages_fts, rowid, subject, sender_name, sender_addr, to_line, preview, body, attachments)
    VALUES ('delete', old.id, old.subject, old.sender_name, old.sender_addr, old.to_line, old.preview, COALESCE(old.body, ''), old.attachments);
    INSERT INTO messages_fts(rowid, subject, sender_name, sender_addr, to_line, preview, body, attachments)
    VALUES (new.id, new.subject, new.sender_name, new.sender_addr, new.to_line, new.preview, COALESCE(new.body, ''), new.attachments);
END;

CREATE TABLE IF NOT EXISTS sync_state (
    mailbox TEXT NOT NULL,
    folder TEXT NOT NULL,
    store_id TEXT NOT NULL,
    last_sync_utc TEXT NOT NULL,
    max_mod_time TEXT NOT NULL DEFAULT '',
    newest_msg_time TEXT NOT NULL DEFAULT '',
    item_count INTEGER NOT NULL DEFAULT 0,
    last_reconcile_utc TEXT NOT NULL DEFAULT '',
    PRIMARY KEY (mailbox, folder)
);
"""


@dataclass(slots=True)
class MessageRow:
    entry_id: str
    store_id: str
    mailbox: str
    folder: str
    msg_time: str
    mod_time: str
    sender_name: str
    sender_addr: str
    to_line: str
    subject: str
    preview: str
    conversation_id: str = ""
    has_attach: int = 0
    body: str | None = None
    attachments: str = ""


def default_data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home())
    return ensure_private_dir(Path(base) / "Speedlookoor")


def default_db_path() -> Path:
    env_path = os.environ.get("SPEEDLOOKOOR_DB")
    if env_path:
        p = Path(env_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        return p
    return default_data_dir() / "cache.db"


def default_index_path() -> Path:
    env_path = os.environ.get("SPEEDLOOKOOR_INDEX")
    if env_path:
        p = Path(env_path)
        p.parent.mkdir(parents=True, exist_ok=True)
        return p
    return default_data_dir() / "last-index.json"


def _migrate_schema(conn: sqlite3.Connection) -> None:
    """Safely migrate v0.1 databases in-place without losing cached rows."""
    msg_cols = {row[1] for row in conn.execute("PRAGMA table_info(messages)").fetchall()}
    if "body_dpapi" not in msg_cols:
        conn.execute("ALTER TABLE messages ADD COLUMN body_dpapi BLOB")
    if "body_cached_at" not in msg_cols:
        conn.execute("ALTER TABLE messages ADD COLUMN body_cached_at TEXT NOT NULL DEFAULT ''")
    if "conversation_id" not in msg_cols:
        conn.execute("ALTER TABLE messages ADD COLUMN conversation_id TEXT NOT NULL DEFAULT ''")

    sync_cols = {row[1] for row in conn.execute("PRAGMA table_info(sync_state)").fetchall()}
    if "last_reconcile_utc" not in sync_cols:
        conn.execute("ALTER TABLE sync_state ADD COLUMN last_reconcile_utc TEXT NOT NULL DEFAULT ''")

    conn.execute(
        "CREATE INDEX IF NOT EXISTS idx_messages_conv ON messages(mailbox, conversation_id, msg_time)"
    )


def open_db(path: Path | None = None) -> sqlite3.Connection:
    db_path = path or default_db_path()
    ensure_private_dir(db_path.parent)
    conn = sqlite3.connect(str(db_path), timeout=15.0)
    conn.row_factory = sqlite3.Row
    conn.executescript(SCHEMA_SQL)
    _migrate_schema(conn)
    return conn


def upsert_messages(conn: sqlite3.Connection, rows: Iterable[MessageRow]) -> int:
    """Bulk upsert message headers/previews while preserving any already-cached body."""
    sql = """
    INSERT INTO messages (
        entry_id, store_id, mailbox, folder, msg_time, mod_time,
        sender_name, sender_addr, to_line, subject, preview, body,
        conversation_id, has_attach, attachments
    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ON CONFLICT(store_id, entry_id) DO UPDATE SET
        mailbox = excluded.mailbox,
        folder = excluded.folder,
        msg_time = excluded.msg_time,
        mod_time = excluded.mod_time,
        sender_name = excluded.sender_name,
        sender_addr = excluded.sender_addr,
        to_line = excluded.to_line,
        subject = excluded.subject,
        preview = CASE WHEN excluded.preview != '' THEN excluded.preview ELSE messages.preview END,
        body = COALESCE(excluded.body, messages.body),
        conversation_id = CASE WHEN excluded.conversation_id != '' THEN excluded.conversation_id ELSE messages.conversation_id END,
        has_attach = excluded.has_attach,
        attachments = CASE WHEN excluded.attachments != '' THEN excluded.attachments ELSE messages.attachments END
    """
    batch = [
        (
            r.entry_id,
            r.store_id,
            r.mailbox,
            r.folder,
            r.msg_time,
            r.mod_time,
            r.sender_name,
            r.sender_addr,
            r.to_line,
            r.subject,
            r.preview,
            r.body,
            r.conversation_id,
            int(r.has_attach),
            r.attachments,
        )
        for r in rows
    ]
    if not batch:
        return 0
    with conn:
        conn.executemany(sql, batch)
    return len(batch)


def update_body_cache(
    conn: sqlite3.Connection,
    store_id: str,
    entry_id: str,
    body: str,
    attachments: str,
    *,
    encrypt_dpapi: bool = True,
    index_plaintext: bool = False,
) -> None:
    """Cache full body securely (DPAPI-encrypted BLOB by default; plaintext only if opted in)."""
    now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    blob: bytes | None = None
    plain: str | None = None
    if encrypt_dpapi:
        blob = dpapi_encrypt(body)
        if index_plaintext:
            plain = body
    else:
        plain = body

    with conn:
        conn.execute(
            """
            UPDATE messages
            SET body = ?, body_dpapi = ?, body_cached_at = ?, attachments = ?
            WHERE store_id = ? AND entry_id = ?
            """,
            (plain, blob, now_utc, attachments, store_id, entry_id),
        )


def read_cached_body(row: sqlite3.Row) -> str | None:
    """Return cached full body from DPAPI blob (preferred) or plaintext column."""
    blob = row["body_dpapi"]
    if blob is not None:
        return dpapi_decrypt(bytes(blob))
    return row["body"]


def prune_expired_bodies(conn: sqlite3.Connection, ttl_days: int = 30) -> int:
    """Clear cached full bodies older than ttl_days (secure_delete zeroes freed pages)."""
    if ttl_days <= 0:
        return 0
    cutoff = (datetime.now(timezone.utc) - timedelta(days=ttl_days)).strftime("%Y-%m-%dT%H:%M:%SZ")
    with conn:
        cur = conn.execute(
            """
            UPDATE messages
            SET body = NULL, body_dpapi = NULL, body_cached_at = ''
            WHERE (body IS NOT NULL OR body_dpapi IS NOT NULL)
              AND (body_cached_at = '' OR body_cached_at < ?)
            """,
            (cutoff,),
        )
        return int(cur.rowcount)


def purge_all_bodies(conn: sqlite3.Connection, *, vacuum: bool = False) -> int:
    """Remove all cached full bodies from SQLite immediately."""
    with conn:
        cur = conn.execute(
            """
            UPDATE messages
            SET body = NULL, body_dpapi = NULL, body_cached_at = ''
            WHERE body IS NOT NULL OR body_dpapi IS NOT NULL
            """
        )
        cleared = int(cur.rowcount)
    if vacuum:
        conn.execute("VACUUM")
    return cleared


def reconcile_folder_ids(
    conn: sqlite3.Connection,
    mailbox: str,
    folder: str,
    live_entry_ids: set[str],
) -> int:
    """Delete rows in (mailbox, folder) that no longer exist in Outlook (purges FTS5 too)."""
    existing = conn.execute(
        "SELECT id, entry_id FROM messages WHERE LOWER(mailbox) = LOWER(?) AND LOWER(folder) = LOWER(?)",
        (mailbox, folder),
    ).fetchall()
    stale_ids = [(r["id"],) for r in existing if r["entry_id"] not in live_entry_ids]
    now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with conn:
        if stale_ids:
            conn.executemany("DELETE FROM messages WHERE id = ?", stale_ids)
        count = conn.execute(
            "SELECT COUNT(*) FROM messages WHERE LOWER(mailbox) = LOWER(?) AND LOWER(folder) = LOWER(?)",
            (mailbox, folder),
        ).fetchone()[0]
        conn.execute(
            """
            UPDATE sync_state
            SET last_reconcile_utc = ?, item_count = ?
            WHERE LOWER(mailbox) = LOWER(?) AND LOWER(folder) = LOWER(?)
            """,
            (now_utc, count, mailbox, folder),
        )
    return len(stale_ids)


def get_cached_message(
    conn: sqlite3.Connection, store_id: str, entry_id: str
) -> sqlite3.Row | None:
    return conn.execute(
        "SELECT * FROM messages WHERE store_id = ? AND entry_id = ?",
        (store_id, entry_id),
    ).fetchone()


def get_sync_state(
    conn: sqlite3.Connection, mailbox: str, folder: str
) -> sqlite3.Row | None:
    return conn.execute(
        "SELECT * FROM sync_state WHERE LOWER(mailbox) = LOWER(?) AND LOWER(folder) = LOWER(?)",
        (mailbox, folder),
    ).fetchone()


def set_sync_state(
    conn: sqlite3.Connection,
    mailbox: str,
    folder: str,
    store_id: str,
    max_mod_time: str,
    newest_msg_time: str,
) -> None:
    now_utc = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    count = conn.execute(
        "SELECT COUNT(*) FROM messages WHERE LOWER(mailbox) = LOWER(?) AND LOWER(folder) = LOWER(?)",
        (mailbox, folder),
    ).fetchone()[0]
    with conn:
        conn.execute(
            """
            INSERT INTO sync_state (mailbox, folder, store_id, last_sync_utc, max_mod_time, newest_msg_time, item_count)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(mailbox, folder) DO UPDATE SET
                store_id = excluded.store_id,
                last_sync_utc = excluded.last_sync_utc,
                max_mod_time = CASE WHEN excluded.max_mod_time > sync_state.max_mod_time THEN excluded.max_mod_time ELSE sync_state.max_mod_time END,
                newest_msg_time = CASE WHEN excluded.newest_msg_time > sync_state.newest_msg_time THEN excluded.newest_msg_time ELSE sync_state.newest_msg_time END,
                item_count = excluded.item_count
            """,
            (mailbox, folder, store_id, now_utc, max_mod_time, newest_msg_time, count),
        )


def _age_seconds(iso_utc: str | None) -> float | None:
    if not iso_utc:
        return None
    try:
        ts = datetime.strptime(iso_utc, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)
        return (datetime.now(timezone.utc) - ts).total_seconds()
    except ValueError:
        return None


def sync_age_seconds(sync_row: sqlite3.Row | None) -> float | None:
    if not sync_row:
        return None
    return _age_seconds(sync_row["last_sync_utc"])


def reconcile_age_seconds(sync_row: sqlite3.Row | None) -> float | None:
    if not sync_row:
        return None
    return _age_seconds(sync_row["last_reconcile_utc"])


def list_messages_in_range(
    conn: sqlite3.Connection,
    *,
    mailbox: str | None,
    folder: str | None,
    after: str,
    before: str,
    match_re: str | None = None,
    skip_re: str | None = None,
    limit: int = 200,
) -> tuple[list[sqlite3.Row], int, int, str]:
    """Return (shown_rows, total_in_range, matched_count, newest_in_folder)."""
    where = ["msg_time >= ?", "msg_time < ?"]
    params: list[Any] = [after, before]
    newest_where: list[str] = []
    newest_params: list[Any] = []

    if mailbox:
        where.append("LOWER(mailbox) = LOWER(?)")
        params.append(mailbox)
        newest_where.append("LOWER(mailbox) = LOWER(?)")
        newest_params.append(mailbox)
    if folder:
        where.append("LOWER(folder) = LOWER(?)")
        params.append(folder)
        newest_where.append("LOWER(folder) = LOWER(?)")
        newest_params.append(folder)

    sql = f"SELECT * FROM messages WHERE {' AND '.join(where)} ORDER BY msg_time ASC"
    rows = conn.execute(sql, params).fetchall()

    newest_sql = "SELECT MAX(msg_time) FROM messages"
    if newest_where:
        newest_sql += f" WHERE {' AND '.join(newest_where)}"
    newest = conn.execute(newest_sql, newest_params).fetchone()[0] or "none"

    rx_match = re.compile(match_re, re.IGNORECASE) if match_re else None
    rx_skip = re.compile(skip_re, re.IGNORECASE) if skip_re else None

    total = len(rows)
    matched = 0
    shown: list[sqlite3.Row] = []
    for r in rows:
        who = r["to_line"] if r["folder"].lower() == "sent" else (r["sender_addr"] or r["sender_name"])
        key = f"{who} {r['subject']}"
        if rx_match and not rx_match.search(key):
            continue
        if rx_skip and rx_skip.search(key):
            continue
        matched += 1
        if len(shown) < limit:
            shown.append(r)
    return shown, total, matched, newest


def get_thread_messages(
    conn: sqlite3.Connection,
    *,
    mailbox: str,
    conversation_id: str,
) -> list[sqlite3.Row]:
    """Return all cached messages in a conversation across Inbox, Sent, and subfolders."""
    if not conversation_id:
        return []
    return conn.execute(
        """
        SELECT * FROM messages
        WHERE LOWER(mailbox) = LOWER(?) AND conversation_id = ?
        ORDER BY msg_time ASC
        """,
        (mailbox, conversation_id),
    ).fetchall()


def list_unanswered_threads(
    conn: sqlite3.Connection,
    *,
    mailbox: str | None,
    after: str,
    skip_re: str | None = None,
    include_self: bool = False,
    limit: int = 50,
) -> list[sqlite3.Row]:
    """Find recent Inbox threads whose latest message has no subsequent Sent reply."""
    where = ["LOWER(folder) = 'inbox'", "msg_time >= ?"]
    params: list[Any] = [after]
    if mailbox:
        where.append("LOWER(mailbox) = LOWER(?)")
        params.append(mailbox)
    if not include_self:
        where.append("LOWER(sender_addr) != LOWER(mailbox)")

    # Group by conversation_id (falling back to entry_id if conversation_id is blank).
    # Keep the latest Inbox message per thread where no Sent message in the same mailbox
    # & conversation_id has msg_time >= that Inbox message's msg_time.
    sql = f"""
    WITH inbox_latest AS (
        SELECT *,
               ROW_NUMBER() OVER (
                   PARTITION BY LOWER(mailbox), CASE WHEN conversation_id != '' THEN conversation_id ELSE entry_id END
                   ORDER BY msg_time DESC
               ) AS rn
        FROM messages
        WHERE {' AND '.join(where)}
    )
    SELECT i.*
    FROM inbox_latest i
    WHERE i.rn = 1
      AND NOT EXISTS (
          SELECT 1 FROM messages s
          WHERE LOWER(s.mailbox) = LOWER(i.mailbox)
            AND LOWER(s.folder) = 'sent'
            AND i.conversation_id != ''
            AND s.conversation_id = i.conversation_id
            AND s.msg_time >= i.msg_time
      )
    ORDER BY i.msg_time DESC
    """
    rows = conn.execute(sql, params).fetchall()
    rx_skip = re.compile(skip_re, re.IGNORECASE) if skip_re else None
    out: list[sqlite3.Row] = []
    for r in rows:
        who = r["sender_addr"] or r["sender_name"]
        if rx_skip and rx_skip.search(f"{who} {r['subject']}"):
            continue
        out.append(r)
        if len(out) >= limit:
            break
    return out


def build_fts_query(raw_query: str, mode: str = "all") -> str:
    """Safely format user search text for SQLite FTS5."""
    q = raw_query.strip()
    if not q:
        return ""
    if mode == "fts":
        return q
    if mode == "phrase":
        escaped = q.replace('"', '""')
        return f'"{escaped}"'
    tokens = [t for t in re.split(r"\s+", q) if t]
    quoted = ['"' + t.replace('"', '""') + '"' for t in tokens]
    joiner = " OR " if mode == "any" else " AND "
    return joiner.join(quoted)


def search_messages_fts(
    conn: sqlite3.Connection,
    query: str,
    *,
    mode: str = "all",
    mailbox: str | None = None,
    folder: str | None = None,
    sender: str | None = None,
    after: str | None = None,
    before: str | None = None,
    limit: int = 50,
    sort_by: str = "time",
) -> list[sqlite3.Row]:
    """BM25 or recency-sorted FTS5 search across all cached fields."""
    fts_expr = build_fts_query(query, mode=mode)
    where = ["messages_fts MATCH ?"]
    params: list[Any] = [fts_expr]

    if mailbox:
        where.append("LOWER(m.mailbox) = LOWER(?)")
        params.append(mailbox)
    if folder:
        where.append("LOWER(m.folder) LIKE LOWER(?)")
        params.append(f"%{folder}%")
    if sender:
        where.append("(LOWER(m.sender_addr) LIKE LOWER(?) OR LOWER(m.sender_name) LIKE LOWER(?))")
        like = f"%{sender}%"
        params.extend([like, like])
    if after:
        where.append("m.msg_time >= ?")
        params.append(after)
    if before:
        where.append("m.msg_time < ?")
        params.append(before)

    order = (
        "bm25(messages_fts, 10.0, 5.0, 5.0, 3.0, 2.0, 1.0, 4.0), m.msg_time DESC"
        if sort_by == "rank"
        else "m.msg_time DESC"
    )
    sql = f"""
    SELECT m.*
    FROM messages_fts
    JOIN messages m ON m.id = messages_fts.rowid
    WHERE {' AND '.join(where)}
    ORDER BY {order}
    LIMIT ?
    """
    params.append(limit)
    return conn.execute(sql, params).fetchall()


def list_sync_states(conn: sqlite3.Connection) -> list[sqlite3.Row]:
    return conn.execute(
        "SELECT * FROM sync_state ORDER BY mailbox, folder"
    ).fetchall()


def save_row_index(items: list[dict[str, Any]], path: Path | None = None) -> Path:
    idx_path = path or default_index_path()
    ensure_private_dir(idx_path.parent)
    idx_path.write_text(json.dumps(items, ensure_ascii=False), encoding="utf-8")
    return idx_path


def load_row_index(path: Path | None = None) -> list[dict[str, Any]]:
    idx_path = path or default_index_path()
    if not idx_path.exists():
        raise FileNotFoundError("No list/search index yet. Run `list`, `search`, or `unanswered` first.")
    data = json.loads(idx_path.read_text(encoding="utf-8"))
    if isinstance(data, dict):
        return [data]
    return list(data)
