# Handoff Review and Tool Comparison

Notes from auditing the original `outlook-local-read` handoff script, comparing existing open-source tools for local Classic Outlook search, and measuring the optimizations implemented in Speedlookoor.

## Existing Outlook search tools compared

We evaluated existing MCP servers, CLIs, direct OST parsers, and Windows Search against four constraints: Windows Classic Outlook local cache, read-only operation, low context token footprint, and complete date-range sweeps.

| Option | Architecture | Speed | Token footprint | Read-only | Notes |
|---|---|---|---|---|---|
| Microsoft 365 MCP connector | Cloud Graph API | Multi-call network latency | High (90,322 tokens for 95 emails with previews) | Depends on app scope | Baseline problem the handoff replaced |
| [`koenvaneijk/outlook-classic-mcp`](https://github.com/koenvaneijk/outlook-classic-mcp) | Python COM worker to SQLite FTS5 to MCP | Fast once indexed (~10 ms search) | Moderate (JSON dicts, 20k-char default body, no quote cut) | Yes | README notes Windows COM + client integration has not been verified end-to-end; requires separate tray worker and MCP server; lacks compact line output and quote stripping |
| [`gmickel/outlookctl`](https://github.com/gmickel/outlookctl) | Python CLI + Claude skill via `Items.Sort` + `Restrict` | Slow (live COM item loop) | Moderate (JSON) | No (draft, move, delete) | Same COM loop bottleneck as the original handoff plus write operations |
| [`trsdn/mcp-server-outlook`](https://github.com/trsdn/mcp-server-outlook) | C# .NET 9 STA COM MCP + CLI | Slow (README notes client-side scan, issue #42) | Moderate (JSON) | No (62 operations incl. send/delete) | Client-side scan, broad write surface, no local index |
| [`marlonluo2018/outlook-mcp-server`](https://github.com/marlonluo2018/outlook-mcp-server), [`Astral0/outlook-com-mcp`](https://github.com/Astral0/outlook-com-mcp), [`padimato/outlook-mcp`](https://github.com/padimato/outlook-mcp) | Python `pywin32` COM MCP servers | Slow (live COM item loops) | Moderate (JSON) | No | Live COM loops, JSON payloads, no local cache, write tools exposed |
| X1 Search MCP plugin | Commercial desktop search engine | Sub-second | Moderate | Yes | Paid proprietary desktop software |
| Direct OST parsers (`STViewer`, `ys-outlook-parser`, `XstReader`) | Raw OST B-tree parser | Fast | n/a | Yes | Not shaped for agent CLI workflows; live OST locking and mid-write consistency risks while Outlook is open |
| Windows Search `SystemIndex` (`mapi16`) | Built-in Windows OLE DB index | 17 to 50 ms even with Outlook closed | n/a | Yes | Incomplete for date sweeps: live testing returned 0 of 95 emails on the test day while indexing their `.png` attachments. Useful only as an opt-in `--deep` fallback |

None of the existing projects combine read-only enforcement, compact pipe-delimited output with quoted-reply cutting, sub-50 ms search, and complete date sweeps.

## Audit of the original handoff script

The original PowerShell 5.1 handoff already achieved a 10x to 25x token reduction over the Microsoft 365 connector, but profiling it against a 16.35 GB OST turned up eight concrete bottlenecks and bugs.

1. Full-folder sort on every run. `$items.Sort("[$time]", $true)` sorted all 14,811 Inbox items on every invocation, pushing warm list time to 5,714 ms.
2. Why `GetTable` was rejected in the handoff, and how to avoid the penalty. The handoff reported that `GetTable` took 6.5 s on its first run. Passing a JET filter string to `GetTable(filter)` forces MAPI to build a new restricted view over the OST. Calling unfiltered `GetTable()`, sorting descending on the folder's existing time index, reading chunks via `GetArray(256)`, and stopping once timestamps drop below `After` avoids that view build completely. Row 0 also gives the newest cached timestamp for free.
3. Per-item COM round-trips for `-Preview`. The original loop opened 95+ `MailItem` COM objects and read 7+ properties on each (including re-reading `$store.StoreID` on every iteration). Requesting MAPI `PR_BODY_W` (`0x1000001F`) directly in `GetTable` returns up to 255 characters of plain-text body in the same bulk array call with zero `MailItem` allocations.
4. Cold Outlook COM startup (2.7 to 4.9 s when Outlook is closed). Calling `New-Object -ComObject Outlook.Application` when Outlook is not running starts a headless `OUTLOOK.EXE` process against the OST and exits when the script finishes, repeating the boot cost on every call. Trying `GetActiveObject("Outlook.Application")` first avoids launching Outlook unnecessarily, and backing queries with a local SQLite WAL + FTS5 cache keeps repeated sweeps under 20 ms even while Outlook is closed.
5. Locale date parsing bug in `Items.Restrict`. `$After.ToString('g')` formats dates as `dd/MM/yyyy` on non-US Windows locales, which Outlook's JET `Restrict` misparses. Comparing native `datetime` values from unfiltered `GetTable` removes locale formatting from the query path.
6. Exchange internal senders. The original script fell back to display name for `EX` senders. Adding `PR_SENDER_SMTP_ADDRESS` (`0x5D01001F`) resolves internal Exchange addresses to SMTP when present.
7. Missing Hebrew reply markers and pure-forward blanking. The original comment mentioned English and Hebrew reply headers, but the regex only matched English. Speedlookoor adds Hebrew headers (`מאת:`, `בתאריך ... כתב:`, `הודעה מקורית`, `Forwarded message`), guards against returning empty text on pure forwards, and adds `--full-thread` / `-FullThread` so bottom-posted replies do not require falling back to the cloud connector.
8. Array reallocation and hardcoded mailbox. PowerShell `+=` inside loops was replaced with `System.Collections.Generic.List<T>`, and the hardcoded default mailbox was replaced with `$env:SPEEDLOOKOOR_MAILBOX` or the profile's default store.

## Measured performance (warm Outlook session, 16.35 GB OST, 24,332 emails)

All timings below were collected back-to-back in one warm Outlook session on the same 95-email date slice:

| Operation | Original handoff PS1 | Upgraded `scripts/outlook_read.ps1` | `speedlookoor` (SQLite FTS5) |
|---|---:|---:|---:|
| List 95 emails | 5,714 ms | 430 ms (292 ms query) | **147 ms** (12 ms query) |
| List 95 emails with `-Preview 100` | 2,238 ms | 344 ms | **168 ms** |
| Full-text search across 24,332 emails | n/a | 256 ms (Windows Index) | **169 ms** (8 ms FTS5 query) |
| Open 3 emails (warm / DPAPI cached) | 162 ms | 351 ms (SMTP lookup + framing) | 431 ms first / **137 ms** cached |
| Thread lookup (18 messages, Inbox + Sent) | n/a | n/a | 186 ms |
| Unanswered Inbox threads (7 days) | n/a | n/a | 410 ms (260 ms query) |
| Initial full sync (24,332 emails) | n/a | n/a | 10.5 s |
| Incremental delta sync (Inbox + Sent) | n/a | n/a | 896 ms |
| Delta sync + full `EntryID` reconcile | n/a | n/a | 1,595 ms |
