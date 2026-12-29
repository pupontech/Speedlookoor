"""Command-line interface for Speedlookoor v0.2.

Designed for minimal token output (pipe-delimited single lines, English/Hebrew quoted-history
stripping, untrusted-data framing), sub-20ms cached queries, fast EntryID reconcile,
conversation threading, DPAPI-encrypted opt-in body caching, and silent background sync.
"""

from __future__ import annotations

import argparse
import os
import sys
import time
from contextlib import closing
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from .db import (
    default_db_path,
    get_cached_message,
    get_sync_state,
    get_thread_messages,
    list_messages_in_range,
    list_sync_states,
    list_unanswered_threads,
    load_row_index,
    open_db,
    prune_expired_bodies,
    purge_all_bodies,
    read_cached_body,
    reconcile_age_seconds,
    reconcile_folder_ids,
    save_row_index,
    search_messages_fts,
    set_sync_state,
    sync_age_seconds,
    update_body_cache,
    upsert_messages,
)
from .outlook_com import (
    connect_outlook,
    fetch_folder_entry_ids,
    fetch_folder_table,
    find_store,
    list_folders,
    list_stores,
    open_item_full,
)
from .security import dpapi_available, install_sync_task, uninstall_sync_task
from .text import UNTRUSTED_BEGIN, UNTRUSTED_END, flatten_text, strip_quoted_history
from .winsearch import search_windows_index


def _configure_stdio() -> None:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            try:
                stream.reconfigure(encoding="utf-8", errors="replace")
            except Exception:
                pass


def _parse_date(val: str | None, default_dt: datetime) -> datetime:
    if not val:
        return default_dt
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(val.strip(), fmt)
        except ValueError:
            continue
    raise ValueError(f"Invalid date '{val}'. Use YYYY-MM-DD or 'YYYY-MM-DD HH:MM'.")


def _default_mailbox() -> str | None:
    return os.environ.get("SPEEDLOOKOOR_MAILBOX") or None


def _canonical_folder(folder: str) -> str:
    low = folder.strip().lower()
    if low in ("sent", "sent items"):
        return "Sent"
    if low == "inbox":
        return "Inbox"
    return folder.strip()


def _sync_folder(
    conn: Any,
    ns: Any,
    mailbox: str | None,
    folder: str,
    *,
    full: bool = False,
    days: int | None = None,
    reconcile: bool = False,
    reconcile_every_min: int | None = None,
    cache_bodies: bool = False,
    index_bodies: bool = False,
    body_days: int = 30,
) -> dict[str, Any]:
    t0 = time.perf_counter()
    store = find_store(ns, mailbox)
    actual_mailbox = str(store.DisplayName)
    canonical = _canonical_folder(folder)

    state = None if full else get_sync_state(conn, actual_mailbox, canonical)
    since_mod: datetime | None = None
    if state and state["max_mod_time"]:
        try:
            since_mod = datetime.strptime(state["max_mod_time"], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            since_mod = None

    after_dt = (
        datetime.now() - timedelta(days=days)
        if (days is not None and since_mod is None)
        else None
    )

    rows, store_id, max_mod, newest_msg = fetch_folder_table(
        store,
        folder,
        since_mod=since_mod,
        after=after_dt,
        include_preview=True,
    )
    n = upsert_messages(conn, rows)
    set_sync_state(conn, actual_mailbox, canonical, store_id, max_mod, newest_msg)

    # Optional fast EntryID reconcile to purge moved/deleted items
    do_reconcile = reconcile
    if not do_reconcile and reconcile_every_min is not None and reconcile_every_min > 0:
        rec_age = reconcile_age_seconds(get_sync_state(conn, actual_mailbox, canonical))
        if rec_age is None or rec_age >= reconcile_every_min * 60:
            do_reconcile = True

    pruned = 0
    if do_reconcile:
        live_ids = fetch_folder_entry_ids(store, folder)
        pruned = reconcile_folder_ids(conn, actual_mailbox, canonical, live_ids)

    # Optional DPAPI-encrypted body caching for recent emails without cached body yet
    bodies_cached = 0
    if cache_bodies or index_bodies:
        body_cutoff = (datetime.now() - timedelta(days=body_days)).strftime("%Y-%m-%d %H:%M:%S")
        missing = conn.execute(
            """
            SELECT entry_id, store_id FROM messages
            WHERE LOWER(mailbox) = LOWER(?)
              AND LOWER(folder) = LOWER(?)
              AND msg_time >= ?
              AND body_dpapi IS NULL
              AND body IS NULL
            ORDER BY msg_time DESC
            """,
            (actual_mailbox, canonical, body_cutoff),
        ).fetchall()
        use_dpapi = dpapi_available()
        for mrow in missing:
            try:
                item = open_item_full(ns, mrow["entry_id"], mrow["store_id"])
                update_body_cache(
                    conn,
                    mrow["store_id"],
                    mrow["entry_id"],
                    item["body"],
                    ", ".join(item["attachments"]),
                    encrypt_dpapi=use_dpapi,
                    index_plaintext=index_bodies,
                )
                bodies_cached += 1
            except Exception:
                continue

    elapsed_ms = (time.perf_counter() - t0) * 1000
    return {
        "mailbox": actual_mailbox,
        "folder": canonical,
        "mode": "delta" if since_mod else "full",
        "upserted": n,
        "pruned": pruned,
        "reconciled": do_reconcile,
        "bodies_cached": bodies_cached,
        "newest": newest_msg,
        "ms": round(elapsed_ms, 1),
    }


def _maybe_auto_sync(
    conn: Any,
    mailbox: str | None,
    folder: str,
    *,
    live: bool,
    cached_only: bool,
    max_age_sec: int,
) -> tuple[str | None, str]:
    """Ensure cache is warm/fresh without paying cold Outlook boot unless requested."""
    if cached_only:
        return mailbox, "cached"

    canonical = _canonical_folder(folder)
    if mailbox:
        state = get_sync_state(conn, mailbox, canonical)
        age = sync_age_seconds(state)
        if not live and age is not None and age <= max_age_sec:
            return mailbox, f"cached {int(age)}s ago"

    if mailbox:
        need_bootstrap = get_sync_state(conn, mailbox, canonical) is None
    else:
        need_bootstrap = len(list_sync_states(conn)) == 0

    _, ns, was_running = connect_outlook(allow_launch=(live or need_bootstrap))
    if ns is None:
        return mailbox, "cached (Outlook closed)"

    info = _sync_folder(conn, ns, mailbox, folder, full=False)
    tag = f"{info['mode']} sync {info['ms']:.0f}ms"
    if not was_running:
        tag += " (launched Outlook)"
    return info["mailbox"], tag


def _print_body_block(
    *,
    n: int,
    who: str,
    to_line: str,
    subject: str,
    msg_time: str,
    attachments: list[str],
    raw_body: str,
    body_chars: int,
    full_thread: bool,
    no_frame: bool = False,
) -> None:
    body = raw_body if full_thread else strip_quoted_history(raw_body)
    print(f"[{n}] {who} -> {to_line} | {subject} ({msg_time})")
    if attachments:
        print(f"attachments: {', '.join(attachments)}")
    if not no_frame:
        print(UNTRUSTED_BEGIN)
    print(flatten_text(body, body_chars))
    if not no_frame:
        print(UNTRUSTED_END)
    print()


def cmd_sync(args: argparse.Namespace) -> int:
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        _, ns, _ = connect_outlook(allow_launch=not args.if_running)
        if ns is None:
            if not args.quiet:
                print("Outlook is not running; skipped (--if-running).")
            return 0

        mailboxes = args.mailbox or ([_default_mailbox()] if _default_mailbox() else [])
        if args.all_mailboxes:
            mailboxes = [s["name"] for s in list_stores(ns)]
        elif not mailboxes:
            mailboxes = [str(ns.DefaultStore.DisplayName)]

        folders = args.folder or ["Inbox", "Sent"]
        total_ms = 0.0
        for mb in mailboxes:
            for fld in folders:
                try:
                    info = _sync_folder(
                        conn,
                        ns,
                        mb,
                        fld,
                        full=args.full,
                        days=args.days,
                        reconcile=args.reconcile,
                        reconcile_every_min=args.reconcile_every,
                        cache_bodies=args.cache_bodies,
                        index_bodies=args.index_bodies,
                        body_days=args.body_days,
                    )
                    total_ms += info["ms"]
                    if not args.quiet:
                        extras: list[str] = []
                        if info["reconciled"]:
                            extras.append(f"reconciled -{info['pruned']}")
                        if info["bodies_cached"]:
                            extras.append(f"bodies +{info['bodies_cached']}")
                        extra_str = f" ({', '.join(extras)})" if extras else ""
                        print(
                            f"SYNC {info['mailbox']} {info['folder']}: "
                            f"{info['mode']} {info['upserted']} rows{extra_str} "
                            f"in {info['ms']:.0f}ms; newest {info['newest'] or 'none'}"
                        )
                except Exception as exc:
                    if not args.quiet:
                        print(f"SKIP {mb} {fld}: {exc}", file=sys.stderr)

        expired = prune_expired_bodies(conn, ttl_days=args.body_ttl_days)
        if not args.quiet:
            exp_note = f"; expired {expired} cached bodies" if expired else ""
            print(f"Done in {total_ms:.0f}ms{exp_note} (db: {args.db or default_db_path()})")
    return 0


def cmd_list(args: argparse.Namespace) -> int:
    t0 = time.perf_counter()
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        today = datetime.now().replace(hour=0, minute=0, second=0, microsecond=0)
        after_dt = _parse_date(args.after, today - timedelta(days=1))
        before_dt = _parse_date(args.before, today + timedelta(days=1))

        mailbox = args.mailbox or _default_mailbox()
        canonical_folder = _canonical_folder(args.folder or "Inbox")

        resolved_mb, source_tag = _maybe_auto_sync(
            conn,
            mailbox,
            canonical_folder,
            live=args.live,
            cached_only=args.cached,
            max_age_sec=args.max_age,
        )

        rows, total, matched, newest = list_messages_in_range(
            conn,
            mailbox=resolved_mb,
            folder=canonical_folder,
            after=after_dt.strftime("%Y-%m-%d %H:%M:%S"),
            before=before_dt.strftime("%Y-%m-%d %H:%M:%S"),
            match_re=args.match,
            skip_re=args.skip,
            limit=args.max,
        )

        index_entries: list[dict[str, Any]] = []
        lines: list[str] = []
        is_sent = canonical_folder.lower() == "sent"
        for i, r in enumerate(rows, start=1):
            who = r["to_line"] if is_sent else (r["sender_addr"] or r["sender_name"])
            short_dt = r["msg_time"][5:16] if len(r["msg_time"]) >= 16 else r["msg_time"]
            subj = flatten_text(r["subject"], 90)
            line = f"{i}|{short_dt}|{who}|{subj}"
            if args.preview > 0:
                prev = flatten_text(r["preview"] or "", args.preview)
                line += f"|{prev}"
            lines.append(line)
            index_entries.append(
                {
                    "n": i,
                    "id": r["entry_id"],
                    "store": r["store_id"],
                    "mailbox": r["mailbox"],
                    "folder": r["folder"],
                    "conv": r["conversation_id"],
                }
            )

        save_row_index(index_entries, Path(args.index) if args.index else None)
        elapsed_ms = (time.perf_counter() - t0) * 1000
        mb_label = resolved_mb or "all"
        fresh = newest[:16] if len(newest) >= 16 else newest
        print(
            f"{mb_label} {canonical_folder} : {total} in range, {len(lines)} shown; "
            f"newest cached item {fresh} [{source_tag}, {elapsed_ms:.0f}ms]"
        )
        if matched > len(lines):
            print(f"TRUNCATED: {matched - len(lines)} more, raise --max")
        for line in lines:
            print(line)
    return 0


def cmd_search(args: argparse.Namespace) -> int:
    t0 = time.perf_counter()
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        mailbox = args.mailbox or _default_mailbox()

        source_tag = "fts5"
        if not args.cached and mailbox and args.folder:
            _, source_tag = _maybe_auto_sync(
                conn, mailbox, args.folder, live=args.live, cached_only=False, max_age_sec=args.max_age
            )
        elif args.live:
            _, ns, _ = connect_outlook(allow_launch=True)
            target_mb = mailbox or str(ns.DefaultStore.DisplayName)
            for fld in ([args.folder] if args.folder else ["Inbox", "Sent"]):
                _sync_folder(conn, ns, target_mb, fld, full=False)
            source_tag = "fts5+live-sync"

        after_str = (
            _parse_date(args.after, datetime.min).strftime("%Y-%m-%d %H:%M:%S")
            if args.after
            else None
        )
        before_str = (
            _parse_date(args.before, datetime.max).strftime("%Y-%m-%d %H:%M:%S")
            if args.before
            else None
        )

        rows = search_messages_fts(
            conn,
            args.query,
            mode=args.mode,
            mailbox=mailbox,
            folder=args.folder,
            sender=args.sender,
            after=after_str,
            before=before_str,
            limit=args.max,
            sort_by=args.sort,
        )

        seen_ids: set[str] = set()
        index_entries: list[dict[str, Any]] = []
        lines: list[str] = []

        def add_hit(
            *,
            entry_id: str,
            store_id: str,
            mb: str,
            fld: str,
            conv: str,
            msg_time: str,
            who: str,
            subject: str,
            preview: str,
            tag: str = "",
        ) -> None:
            if entry_id and entry_id in seen_ids:
                return
            if entry_id:
                seen_ids.add(entry_id)
            n = len(lines) + 1
            short_dt = msg_time[:16] if len(msg_time) >= 16 else msg_time
            loc = f"{fld}" if mailbox else f"{mb}/{fld}"
            line = f"{n}|{short_dt}|{loc}|{who}|{flatten_text(subject, 85)}"
            if args.preview > 0 and preview:
                line += f"|{flatten_text(preview, args.preview)}"
            if tag:
                line += f" [{tag}]"
            lines.append(line)
            index_entries.append(
                {
                    "n": n,
                    "id": entry_id,
                    "store": store_id,
                    "mailbox": mb,
                    "folder": fld,
                    "conv": conv,
                }
            )

        for r in rows:
            who = r["to_line"] if r["folder"].lower() == "sent" else (r["sender_addr"] or r["sender_name"])
            add_hit(
                entry_id=r["entry_id"],
                store_id=r["store_id"],
                mb=r["mailbox"],
                fld=r["folder"],
                conv=r["conversation_id"],
                msg_time=r["msg_time"],
                who=who,
                subject=r["subject"],
                preview=r["preview"] or "",
            )

        ws_added = 0
        if args.deep:
            try:
                ws_hits = search_windows_index(
                    args.query, mailbox=mailbox, folder=args.folder, limit=args.max
                )
                store_map = {
                    s["mailbox"].lower(): s["store_id"] for s in list_sync_states(conn)
                }
                for h in ws_hits:
                    if len(lines) >= args.max:
                        break
                    if h["entry_id"] and h["entry_id"] in seen_ids:
                        continue
                    add_hit(
                        entry_id=h["entry_id"],
                        store_id=store_map.get(h["mailbox"].lower(), ""),
                        mb=h["mailbox"],
                        fld=h["folder"],
                        conv="",
                        msg_time=h["msg_time"],
                        who=h["sender"],
                        subject=h["subject"],
                        preview=h["preview"],
                        tag="ws",
                    )
                    ws_added += 1
            except Exception as exc:
                print(f"WARN deep Windows Search failed: {exc}", file=sys.stderr)

        save_row_index(index_entries, Path(args.index) if args.index else None)
        elapsed_ms = (time.perf_counter() - t0) * 1000
        extra = f" +{ws_added} ws" if args.deep else ""
        print(
            f"SEARCH '{args.query}' ({mailbox or 'all'}): {len(lines)} hits{extra} "
            f"[{source_tag}, {elapsed_ms:.0f}ms]"
        )
        for line in lines:
            print(line)
    return 0


def cmd_unanswered(args: argparse.Namespace) -> int:
    t0 = time.perf_counter()
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        mailbox = args.mailbox or _default_mailbox()
        after_dt = datetime.now() - timedelta(days=args.days)
        rows = list_unanswered_threads(
            conn,
            mailbox=mailbox,
            after=after_dt.strftime("%Y-%m-%d %H:%M:%S"),
            skip_re=args.skip,
            include_self=args.include_self,
            limit=args.max,
        )
        index_entries: list[dict[str, Any]] = []
        lines: list[str] = []
        for i, r in enumerate(rows, start=1):
            who = r["sender_addr"] or r["sender_name"]
            short_dt = r["msg_time"][5:16] if len(r["msg_time"]) >= 16 else r["msg_time"]
            loc = "" if mailbox else f"{r['mailbox']}|"
            line = f"{i}|{short_dt}|{loc}{who}|{flatten_text(r['subject'], 85)}"
            if args.preview > 0 and r["preview"]:
                line += f"|{flatten_text(r['preview'], args.preview)}"
            lines.append(line)
            index_entries.append(
                {
                    "n": i,
                    "id": r["entry_id"],
                    "store": r["store_id"],
                    "mailbox": r["mailbox"],
                    "folder": r["folder"],
                    "conv": r["conversation_id"],
                }
            )
        save_row_index(index_entries, Path(args.index) if args.index else None)
        elapsed_ms = (time.perf_counter() - t0) * 1000
        print(
            f"UNANSWERED ({mailbox or 'all'}, last {args.days}d): {len(lines)} threads "
            f"[{elapsed_ms:.0f}ms]"
        )
        for line in lines:
            print(line)
    return 0


def cmd_thread(args: argparse.Namespace) -> int:
    t0 = time.perf_counter()
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        row_map = {
            int(item["n"]): item
            for item in load_row_index(Path(args.index) if args.index else None)
        }
        entry = row_map.get(args.row)
        if not entry:
            print(f"[{args.row}] not in the last list")
            return 1

        conv_id = entry.get("conv", "")
        mailbox = entry.get("mailbox", "")
        if not conv_id and entry.get("store") and entry.get("id"):
            cached = get_cached_message(conn, entry["store"], entry["id"])
            if cached:
                conv_id = cached["conversation_id"]
                mailbox = cached["mailbox"]

        if not conv_id:
            print(f"[{args.row}] has no conversation_id (run a full sync to backfill ConversationID).")
            return 1

        rows = get_thread_messages(conn, mailbox=mailbox, conversation_id=conv_id)
        index_entries: list[dict[str, Any]] = []
        elapsed_ms = (time.perf_counter() - t0) * 1000
        print(f"THREAD {conv_id[:12]} ({mailbox}): {len(rows)} messages [{elapsed_ms:.0f}ms]")

        ns = None
        for i, r in enumerate(rows, start=1):
            who = r["to_line"] if r["folder"].lower() == "sent" else (r["sender_addr"] or r["sender_name"])
            short_dt = r["msg_time"][:16] if len(r["msg_time"]) >= 16 else r["msg_time"]
            index_entries.append(
                {
                    "n": i,
                    "id": r["entry_id"],
                    "store": r["store_id"],
                    "mailbox": r["mailbox"],
                    "folder": r["folder"],
                    "conv": r["conversation_id"],
                }
            )
            if args.open_bodies:
                raw_body = read_cached_body(r)
                attachments = [a for a in r["attachments"].split(", ") if a]
                if raw_body is None:
                    if ns is None:
                        _, ns, _ = connect_outlook(allow_launch=True)
                    try:
                        item = open_item_full(ns, r["entry_id"], r["store_id"])
                        raw_body = item["body"]
                        attachments = item["attachments"]
                    except Exception as exc:
                        print(f"[{i}] {short_dt}|{r['folder']}|{who}|ERROR: {exc}")
                        continue
                _print_body_block(
                    n=i,
                    who=f"[{r['folder']}] {r['sender_addr'] or r['sender_name']}",
                    to_line=r["to_line"],
                    subject=r["subject"],
                    msg_time=short_dt,
                    attachments=attachments,
                    raw_body=raw_body,
                    body_chars=args.body_chars,
                    full_thread=False,
                    no_frame=args.no_frame,
                )
            else:
                line = f"{i}|{short_dt}|{r['folder']}|{who}|{flatten_text(r['subject'], 85)}"
                if args.preview > 0 and r["preview"]:
                    line += f"|{flatten_text(r['preview'], args.preview)}"
                print(line)

        save_row_index(index_entries, Path(args.index) if args.index else None)
    return 0


def cmd_open(args: argparse.Namespace) -> int:
    with closing(open_db(Path(args.db) if args.db else None)) as conn:
        row_map = {
            int(item["n"]): item
            for item in load_row_index(Path(args.index) if args.index else None)
        }

        nums: list[int] = []
        for raw in args.rows:
            for part in str(raw).split(","):
                part = part.strip()
                if part:
                    nums.append(int(part))

        ns = None
        for n in nums:
            entry = row_map.get(n)
            if not entry:
                print(f"[{n}] not in the last list")
                continue

            entry_id = entry.get("id", "")
            store_id = entry.get("store", "")
            cached = (
                get_cached_message(conn, store_id, entry_id)
                if (store_id and entry_id and not args.live)
                else None
            )
            cached_body = read_cached_body(cached) if cached is not None else None

            if cached is not None and cached_body is not None:
                who = cached["sender_addr"] or cached["sender_name"]
                to_line = cached["to_line"]
                subject = cached["subject"]
                msg_time = cached["msg_time"][:16]
                raw_body = cached_body
                attachments = [a for a in cached["attachments"].split(", ") if a]
            else:
                if ns is None:
                    _, ns, _ = connect_outlook(allow_launch=True)
                if not store_id and entry.get("mailbox"):
                    try:
                        store_id = str(find_store(ns, entry["mailbox"]).StoreID)
                    except Exception:
                        store_id = ""
                try:
                    item = open_item_full(ns, entry_id, store_id or None)
                except Exception as exc:
                    print(f"[{n}] {exc}")
                    continue
                who = item["sender"]
                to_line = item["to"]
                subject = item["subject"]
                msg_time = item["msg_time"][:16]
                raw_body = item["body"]
                attachments = item["attachments"]
                # Only persist full body to disk if user explicitly opted into caching
                if (args.cache_bodies or args.index_bodies) and store_id and entry_id:
                    update_body_cache(
                        conn,
                        store_id,
                        entry_id,
                        raw_body,
                        ", ".join(attachments),
                        encrypt_dpapi=dpapi_available(),
                        index_plaintext=args.index_bodies,
                    )

            _print_body_block(
                n=n,
                who=who,
                to_line=to_line,
                subject=subject,
                msg_time=msg_time,
                attachments=attachments,
                raw_body=raw_body,
                body_chars=args.body_chars,
                full_thread=args.full_thread,
                no_frame=args.no_frame,
            )
    return 0


def cmd_purge(args: argparse.Namespace) -> int:
    db_path = Path(args.db) if args.db else default_db_path()
    with closing(open_db(db_path)) as conn:
        cleared = purge_all_bodies(conn, vacuum=args.vacuum)
        print(f"Purged {cleared} cached bodies" + (" and VACUUMed DB." if args.vacuum else "."))
    return 0


def cmd_install_sync(args: argparse.Namespace) -> int:
    name, cmdline = install_sync_task(
        interval_minutes=args.interval,
        mailboxes=args.mailbox,
        all_mailboxes=args.all_mailboxes,
        folders=args.folder,
        cache_bodies=args.cache_bodies,
        reconcile_minutes=args.reconcile_every,
    )
    print(f"Installed Scheduled Task '{name}' (every {args.interval}m, only when Outlook is running).")
    print(f"Command: {cmdline}")
    return 0


def cmd_uninstall_sync(args: argparse.Namespace) -> int:
    removed = uninstall_sync_task()
    print("Removed Scheduled Task 'SpeedlookoorSync'." if removed else "Task 'SpeedlookoorSync' was not installed.")
    return 0


def cmd_mailboxes(args: argparse.Namespace) -> int:
    _, ns, _ = connect_outlook(allow_launch=True)
    for s in list_stores(ns):
        print(s["name"])
    return 0


def cmd_folders(args: argparse.Namespace) -> int:
    _, ns, _ = connect_outlook(allow_launch=True)
    store = find_store(ns, args.mailbox or _default_mailbox())
    for f in list_folders(store, max_depth=args.depth):
        print(f"{f['path']} ({f['count']})")
    return 0


def cmd_status(args: argparse.Namespace) -> int:
    db_path = Path(args.db) if args.db else default_db_path()
    with closing(open_db(db_path)) as conn:
        states = list_sync_states(conn)
        total_msgs = conn.execute("SELECT COUNT(*) FROM messages").fetchone()[0]
        dpapi_bodies = conn.execute(
            "SELECT COUNT(*) FROM messages WHERE body_dpapi IS NOT NULL"
        ).fetchone()[0]
        plain_bodies = conn.execute(
            "SELECT COUNT(*) FROM messages WHERE body IS NOT NULL"
        ).fetchone()[0]
        size_mb = db_path.stat().st_size / (1024 * 1024) if db_path.exists() else 0.0
        print(
            f"DB: {db_path} ({size_mb:.2f} MB) | messages={total_msgs} | "
            f"dpapi_bodies={dpapi_bodies} | plain_bodies={plain_bodies}"
        )
        for s in states:
            age = sync_age_seconds(s)
            rec = reconcile_age_seconds(s)
            age_str = f"{int(age)}s ago" if age is not None else "never"
            rec_str = f"{int(rec // 60)}m ago" if rec is not None else "never"
            print(
                f"  {s['mailbox']} | {s['folder']} | {s['item_count']} items | "
                f"newest {s['newest_msg_time'][:16]} | synced {age_str} | reconciled {rec_str}"
            )
    return 0


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="speedlookoor",
        description="Read-only, ultra-fast, low-token local Classic Outlook reader & FTS5 search.",
    )
    p.add_argument("--db", help="Override SQLite cache path (default: %%LOCALAPPDATA%%\\Speedlookoor\\cache.db)")
    p.add_argument("--index", help="Override row-index JSON path (default: %%LOCALAPPDATA%%\\Speedlookoor\\last-index.json)")
    sub = p.add_subparsers(dest="cmd", required=True)

    # sync
    ps = sub.add_parser("sync", help="Sync Outlook folders into the local SQLite FTS5 cache via GetTable")
    ps.add_argument("-m", "--mailbox", action="append", help="Mailbox display name (repeatable)")
    ps.add_argument("--all-mailboxes", action="store_true", help="Sync every mailbox in the profile")
    ps.add_argument("-f", "--folder", action="append", help="Folder name/path (repeatable, default: Inbox, Sent)")
    ps.add_argument("--full", action="store_true", help="Force full rescan instead of incremental delta")
    ps.add_argument("--days", type=int, help="Limit initial full sync to the last N days")
    ps.add_argument("--if-running", action="store_true", help="Skip silently if Outlook is not already open")
    ps.add_argument("--reconcile", action="store_true", help="Prune deleted/moved messages via fast EntryID scan")
    ps.add_argument("--reconcile-every", type=int, help="Auto-reconcile if last reconcile was older than N minutes")
    ps.add_argument("--cache-bodies", action="store_true", help="Opt-in: cache DPAPI-encrypted full bodies for recent mail")
    ps.add_argument("--index-bodies", action="store_true", help="Opt-in: also index plaintext full bodies in FTS5")
    ps.add_argument("--body-days", type=int, default=30, help="Lookback days for --cache-bodies (default: 30)")
    ps.add_argument("--body-ttl-days", type=int, default=30, help="Auto-expire cached bodies older than N days (default: 30)")
    ps.add_argument("--quiet", action="store_true", help="Suppress output (for scheduled sync)")
    ps.set_defaults(func=cmd_sync)

    # list
    pl = sub.add_parser("list", help="Compact one-line-per-email date sweep")
    pl.add_argument("-m", "--mailbox", help="Mailbox display name (or SPEEDLOOKOOR_MAILBOX)")
    pl.add_argument("-f", "--folder", default="Inbox", help="Folder name or path (default: Inbox)")
    pl.add_argument("--after", help="Start local date/time inclusive (default: yesterday 00:00)")
    pl.add_argument("--before", help="End local date/time exclusive (default: tomorrow 00:00)")
    pl.add_argument("--match", help="Regex on sender + subject to keep")
    pl.add_argument("--skip", help="Regex on sender + subject to drop")
    pl.add_argument("--preview", type=int, default=0, help="Preview body characters per line (default: 0)")
    pl.add_argument("--max", type=int, default=200, help="Maximum rows to print (default: 200)")
    pl.add_argument("--cached", action="store_true", help="Never touch Outlook COM; read SQLite only")
    pl.add_argument("--live", action="store_true", help="Force live incremental COM sync (launches Outlook if closed)")
    pl.add_argument("--max-age", type=int, default=60, help="Auto-sync if Outlook is open and cache older than N sec")
    pl.set_defaults(func=cmd_list)

    # search
    pq = sub.add_parser("search", help="Instant SQLite FTS5 full-text search across synced mailboxes/folders")
    pq.add_argument("query", help="Search words (or FTS5 syntax with --mode fts)")
    pq.add_argument("-m", "--mailbox", help="Filter to one mailbox (default: all synced or SPEEDLOOKOOR_MAILBOX)")
    pq.add_argument("-f", "--folder", help="Filter to folder substring (e.g. Inbox, Sent)")
    pq.add_argument("--sender", help="Filter by partial sender name/address")
    pq.add_argument("--after", help="Start local date inclusive (YYYY-MM-DD)")
    pq.add_argument("--before", help="End local date exclusive (YYYY-MM-DD)")
    pq.add_argument("--mode", choices=("all", "any", "phrase", "fts"), default="all")
    pq.add_argument("--sort", choices=("time", "rank"), default="time")
    pq.add_argument("--preview", type=int, default=0, help="Preview body characters per line (default: 0)")
    pq.add_argument("--max", type=int, default=50, help="Maximum results (default: 50)")
    pq.add_argument("--deep", action="store_true", help="Also query Windows Search SystemIndex for full-body/attachment hits")
    pq.add_argument("--cached", action="store_true", help="Never touch Outlook COM")
    pq.add_argument("--live", action="store_true", help="Sync Inbox+Sent from Outlook before searching")
    pq.add_argument("--max-age", type=int, default=60)
    pq.set_defaults(func=cmd_search)

    # unanswered
    pu = sub.add_parser("unanswered", help="List recent Inbox threads with no subsequent Sent reply")
    pu.add_argument("-m", "--mailbox", help="Filter to one mailbox (or SPEEDLOOKOOR_MAILBOX)")
    pu.add_argument("--days", type=int, default=7, help="Lookback window in days (default: 7)")
    pu.add_argument("--skip", help="Regex on sender + subject to drop (e.g. 'noreply|newsletter')")
    pu.add_argument("--include-self", action="store_true", help="Include Inbox messages sent by the mailbox itself")
    pu.add_argument("--preview", type=int, default=0, help="Preview body characters per line (default: 0)")
    pu.add_argument("--max", type=int, default=50, help="Maximum threads (default: 50)")
    pu.set_defaults(func=cmd_unanswered)

    # thread
    pth = sub.add_parser("thread", help="Show the full Inbox + Sent conversation for a row from the last list/search")
    pth.add_argument("row", type=int, help="Row number from the last list/search/unanswered output")
    pth.add_argument("--preview", type=int, default=0, help="Preview characters per line")
    pth.add_argument("--open-bodies", action="store_true", help="Print stripped bodies for every message in the thread")
    pth.add_argument("--body-chars", type=int, default=1500, help="Max body chars per message with --open-bodies")
    pth.add_argument("--no-frame", action="store_true", help="Omit untrusted-data delimiter markers")
    pth.set_defaults(func=cmd_thread)

    # open
    po = sub.add_parser("open", help="Open numbered rows from the last list/search/thread (quoted history cut)")
    po.add_argument("rows", nargs="+", help="Row numbers (e.g. 3 7 or 3,7)")
    po.add_argument("--body-chars", type=int, default=2000, help="Max characters per message body (default: 2000)")
    po.add_argument("--full-thread", action="store_true", help="Do not cut quoted reply history")
    po.add_argument("--live", action="store_true", help="Bypass body cache and read live from Outlook COM")
    po.add_argument("--cache-bodies", action="store_true", help="Save opened body encrypted with Windows DPAPI")
    po.add_argument("--index-bodies", action="store_true", help="Also store plaintext body in FTS5 index")
    po.add_argument("--no-frame", action="store_true", help="Omit untrusted-data delimiter markers")
    po.set_defaults(func=cmd_open)

    # purge
    pp = sub.add_parser("purge", help="Clear cached full bodies and optionally VACUUM SQLite")
    pp.add_argument("--vacuum", action="store_true", help="Compact DB and zero freed pages")
    pp.set_defaults(func=cmd_purge)

    # install-sync / uninstall-sync
    pi = sub.add_parser("install-sync", help="Register hidden 5-min background delta sync (runs only when Outlook is open)")
    pi.add_argument("--interval", type=int, default=5, help="Minutes between sync checks (default: 5)")
    pi.add_argument("-m", "--mailbox", action="append", help="Mailbox display name (repeatable)")
    pi.add_argument("--all-mailboxes", action="store_true", help="Sync all mailboxes in profile")
    pi.add_argument("-f", "--folder", action="append", help="Folders to sync (default: Inbox, Sent)")
    pi.add_argument("--cache-bodies", action="store_true", help="Also DPAPI-cache recent full bodies on sync")
    pi.add_argument("--reconcile-every", type=int, default=30, help="Minutes between move/delete reconciles (default: 30)")
    pi.set_defaults(func=cmd_install_sync)

    pun = sub.add_parser("uninstall-sync", help="Remove the SpeedlookoorSync Scheduled Task")
    pun.set_defaults(func=cmd_uninstall_sync)

    # mailboxes / folders / status
    pm = sub.add_parser("mailboxes", help="List mailboxes in the active Classic Outlook profile")
    pm.set_defaults(func=cmd_mailboxes)

    pf = sub.add_parser("folders", help="List folders and item counts in a mailbox")
    pf.add_argument("-m", "--mailbox", help="Mailbox display name")
    pf.add_argument("--depth", type=int, default=3)
    pf.set_defaults(func=cmd_folders)

    pt = sub.add_parser("status", help="Show local SQLite cache status, body cache counts, and freshness")
    pt.set_defaults(func=cmd_status)

    return p


def main(argv: list[str] | None = None) -> int:
    _configure_stdio()
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
