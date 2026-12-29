# Speedlookoor

Read-only local reader and SQLite FTS5 search CLI for Classic Outlook on Windows, built for AI agents that need low-token email sweeps without cloud connectors.

Instead of pulling full JSON payloads through Microsoft Graph or walking Outlook COM item loops on every query, Speedlookoor mirrors folder headers, `ConversationID`, and 255-character body previews into a local SQLite FTS5 index via unfiltered `GetTable()` calls. Compact pipe-delimited output and quoted-reply stripping keep context size 10x to 25x smaller than Microsoft 365 connectors while serving cached lists and searches in milliseconds.

## Benchmarks

Measured on Windows 11 with 64-bit Classic Outlook against a 16.35 GB OST (14,811 Inbox + 9,521 Sent = 24,332 messages) on the same 95-email date slice, inside one warm Outlook session:

| Operation | Original handoff PS1 | Upgraded `outlook_read.ps1` | `speedlookoor` (SQLite FTS5) | Output size |
|---|---:|---:|---:|---:|
| List 95 emails | 5,714 ms | 430 ms (292 ms query) | **147 ms** (12 ms query) | 6.5 KB |
| List 95 emails + 100-char preview | 2,238 ms | 344 ms | **168 ms** | 15.8 KB |
| Full-text search across 24,332 emails | n/a | 256 ms (Windows Index) | **169 ms** (8 ms FTS5 query) | 2.1 KB |
| Open 3 emails (warm / DPAPI cache) | 162 ms | 351 ms (SMTP lookup + framing) | 431 ms first / **137 ms** cached | 1.2 KB |
| Thread lookup (18 messages, Inbox + Sent) | n/a | n/a | 186 ms | 1.2 KB |
| Unanswered Inbox threads (last 7 days) | n/a | n/a | 410 ms (260 ms query) | 1.6 KB |
| Initial full sync (24,332 emails) | n/a | n/a | 10.5 s (one-time) | n/a |
| Incremental delta sync (Inbox + Sent) | n/a | n/a | 896 ms | n/a |
| Delta sync + full `EntryID` reconcile | n/a | n/a | 1,595 ms | n/a |

Token usage vs the Microsoft 365 MCP connector on the same 95-email slice (Haiku): 8,607 vs 90,322 tokens for a list with previews (90.5% less), and 900 vs 22,444 tokens to open three emails with quoted history cut (96% less). Because Speedlookoor runs as a CLI with a lazy-loaded skill instead of an MCP server, idle sessions pay roughly 60 tokens for the skill description rather than 2,000 to 8,000+ tokens of MCP tool schemas on every turn. See [docs/HANDOFF-REVIEW.md](docs/HANDOFF-REVIEW.md) for the full audit and comparison against existing Outlook MCP servers and CLIs.

When Classic Outlook is closed, direct COM calls pay a 2.7 to 4.9 s cold boot on every invocation to start `OUTLOOK.EXE` against a 16 GB OST. Cached `speedlookoor` queries read SQLite directly in roughly 150 ms without launching Outlook, while a 5-minute background sync keeps the cache current off the interactive path. Local joins across Inbox and Sent also enable `thread` (186 ms) and `unanswered` (410 ms) without extra COM round-trips.

## Install and setup

Speedlookoor requires Windows 10 or 11, Classic Outlook (`OUTLOOK.EXE`, not New Outlook `olk.exe`), and Python 3.10+ with `pywin32`.

```powershell
# Install globally in editable mode so `speedlookoor` works from any folder
pip install -e .

# Optional default mailbox so you do not have to repeat -m
$env:SPEEDLOOKOOR_MAILBOX = "you@example.com"

# One-time full sync of Inbox and Sent
speedlookoor sync --all-mailboxes

# Register a hidden 5-minute background sync (runs only while Outlook is open,
# never launches Outlook, reconciles moves and deletes every 30 minutes)
speedlookoor install-sync --all-mailboxes --interval 5

# Verify the cache and task are working
speedlookoor status
speedlookoor list --max 3 --cached
```

## Usage

List headers first without previews, then inspect threads or open only the rows that matter.

```powershell
# Date sweep (local time; --before is exclusive; auto-syncs delta if Outlook is open)
speedlookoor list --after 2026-12-27 --before 2026-12-28
speedlookoor list --after 2026-12-27 --before 2026-12-28 --preview 100

# Inbox threads from the last 7 days with no later Sent reply
speedlookoor unanswered --days 7 --skip "noreply|newsletter"

# Full-text FTS5 search across all synced mailboxes and folders
speedlookoor search "invoice" --max 30
speedlookoor search "invoice" --deep --max 30   # adds Windows Search SystemIndex results

# Full Inbox + Sent conversation for row 3 from the last list, search, or unanswered run
speedlookoor thread 3
speedlookoor thread 3 --open-bodies

# Open numbered rows (English and Hebrew quoted reply history cut)
speedlookoor open 1,3,7
speedlookoor open 1 --full-thread

# Cache status and maintenance
speedlookoor status
speedlookoor sync --reconcile                   # prune moved or deleted items now
speedlookoor purge --vacuum                     # clear cached bodies and compact DB
speedlookoor uninstall-sync                     # remove the Scheduled Task
```

## Zero-dependency PowerShell 5.1 fallback

If you need a single script with no Python installed, [scripts/outlook_read.ps1](scripts/outlook_read.ps1) accepts the same flags as the original handoff (`-Mailbox`, `-Folder`, `-After`, `-Before`, `-Match`, `-Skip`, `-Preview`, `-Max`, `-Open`, `-BodyChars`). It replaces the slow `Items.Sort` + `Restrict` loop with unfiltered `GetTable()` and bulk `PR_BODY_W` previews, and adds `-Search` (Windows Search `SystemIndex`) and `-FullThread`.

```powershell
& .\scripts\outlook_read.ps1 -Mailbox you@example.com -After 2026-12-27 -Before 2026-12-28
& .\scripts\outlook_read.ps1 -Mailbox you@example.com -After 2026-12-27 -Before 2026-12-28 -Preview 100
& .\scripts\outlook_read.ps1 -Open 1,3,7
& .\scripts\outlook_read.ps1 -Search "invoice" -Max 20
```

## Security model

Both backends are strictly read-only. There are no code paths to send, reply, draft, move, delete, mark read, or extract and execute attachments.

The SQLite cache (`cache.db`) and row index (`last-index.json`) live inside `%LOCALAPPDATA%\Speedlookoor\`, outside OneDrive and git, with NTFS ACLs restricted to the current Windows user via `icacls /inheritance:r`. By default, SQLite stores only headers, `ConversationID`, and 255-character previews; no plaintext full bodies are written to disk. Opt-in `--cache-bodies` encrypts cached bodies with Windows DPAPI (`CryptProtectData`, CurrentUser scope) and expires them automatically after 30 days. `PRAGMA secure_delete = ON` zeroes freed SQLite pages whenever reconciled or purged rows are removed.

To reduce prompt-injection risk from hostile mail, invisible Unicode zero-width and BiDi override characters (`U+00AD`, `U+200B` to `U+200F`, `U+202A` to `U+202E`, `U+2060` to `U+2069`, `U+FEFF`) are stripped, delimiter spoofing is escaped, and opened bodies are framed inside `<<<UNTRUSTED_EMAIL_DATA>>>` and `<<<END_UNTRUSTED_EMAIL_DATA>>>`. The optional background task runs under the current user via the absolute path to `pythonw.exe` with no network listeners or stored cloud tokens.

## Claude skill and tests

Copy [.claude/skills/speedlookoor/SKILL.md](.claude/skills/speedlookoor/SKILL.md) into your project's `.claude/skills/speedlookoor/` directory to teach Claude the CLI flags and safety rules.

Run the unit test suite (requires no Outlook profile or live mail):

```powershell
python -m unittest discover -s tests -v
```
