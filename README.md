# Speedlookoor

Speedlookoor is a read-only command-line tool for reading and searching Classic Outlook email on Windows. It was built for AI assistants (and humans) who want to sweep an inbox, search old messages, or check who is waiting on a reply without burning tens of thousands of tokens or waiting several seconds per query.

## Why this exists

The two usual ways to let an AI assistant read Outlook email both get in the way.

Cloud connectors like the Microsoft 365 MCP server send back large JSON payloads for every message. Listing 95 emails with previews cost 90,322 tokens in our test. Because an MCP server loads its tool schemas into every chat, idle sessions also burn 2,000 to 8,000+ tokens on every turn even when you aren't asking about email.

Direct Outlook COM scripts avoid the cloud, but they talk to `OUTLOOK.EXE` on every command. Walking a large mailbox takes 5+ seconds when Outlook is open, and 3 to 5 seconds just to boot a hidden Outlook process when it is closed.

Speedlookoor skips both bottlenecks. It copies your Classic Outlook folder headers into a local SQLite database on your PC and runs searches and listings against that local copy. Output is one short, pipe-separated line per email, quoted reply chains are cut when you open a message, and the lazy-loaded skill costs roughly 60 tokens when idle.

It is strictly read-only. There is no code in the repo to send mail, save drafts, move or delete messages, mark items read, or extract attachments.

## How it works

First, you run `speedlookoor sync` once. It reads your Inbox and Sent folders from Classic Outlook via bulk `GetTable()` calls and saves only metadata to `%LOCALAPPDATA%\Speedlookoor\cache.db`: sender, recipients, subject, timestamp, thread ID (`ConversationID`), and a 255-character plain-text preview. Full email bodies stay out of the database by default.

After that, an optional Windows Scheduled Task checks every 5 minutes in the background. When Outlook is open, it pulls only new or changed items (about 0.9 seconds) and checks for moved or deleted messages every 30 minutes. When Outlook is closed, the task exits right away and never launches Outlook.

Commands like `list`, `search`, `unanswered`, and `thread` read straight from SQLite in roughly 150 ms, whether Outlook is open or not. Each run numbers its rows (`1`, `2`, `3`, ...) and saves the mapping in `last-index.json`, so you can follow up with `speedlookoor thread 3` or `speedlookoor open 1,3,7` instead of copying long Outlook IDs.

When you run `open`, Speedlookoor fetches the full body of only the rows you picked. It cuts quoted reply history (English and Hebrew), strips hidden Unicode control characters, and wraps the body in `<<<UNTRUSTED_EMAIL_DATA>>>` markers so an AI assistant treats email text as data rather than instructions.

## Requirements

- Windows 10 or 11
- Classic Outlook (`OUTLOOK.EXE`). New Outlook (`olk.exe`) and WSL2 are not supported.
- Python 3.10+ with `pywin32` (installed automatically by `pip`). If you can't install Python, use the standalone PowerShell 5.1 script described below.

## Install and first-time setup

Run these commands from the repository folder:

```powershell
# Install the `speedlookoor` command globally (editable mode)
pip install -e .

# Optional: set a default mailbox so you don't have to pass -m every time
$env:SPEEDLOOKOOR_MAILBOX = "you@example.com"

# Do the one-time full sync of Inbox and Sent across all Outlook mailboxes
speedlookoor sync --all-mailboxes

# Register the hidden 5-minute background sync (only runs while Outlook is open)
speedlookoor install-sync --all-mailboxes --interval 5

# Quick sanity check
speedlookoor status
speedlookoor list --max 3 --cached
```

`speedlookoor status` should show a non-zero message count and recent sync times. `speedlookoor list --max 3 --cached` should print three compact lines in under a second.

## Everyday commands

The best workflow for low token usage is two-step: list headers without previews first, then run `thread` or `open` only on the rows you care about.

### Sweep recent email

Dates use your local time, and `--before` is exclusive. If Outlook is open and the cache is older than 60 seconds, `list` pulls a quick delta first. Add `--cached` to skip Outlook completely, or `--live` to force a fresh sync.

```powershell
speedlookoor list --after 2026-12-27 --before 2026-12-28
speedlookoor list --after 2026-12-27 --before 2026-12-28 --preview 100
speedlookoor list -f Sent --after 2026-12-27 --before 2026-12-28
```

You can filter lines with `--match "<regex>"` (keep only matching sender or subject) and `--skip "<regex>"` (drop matches).

### Find unanswered threads

Lists recent Inbox conversations where you haven't sent a later reply in Sent:

```powershell
speedlookoor unanswered --days 7 --skip "noreply|newsletter"
```

### Search across all synced mail

Uses SQLite FTS5 across subjects, senders, and 255-character previews. Add `--deep` to also query Windows Search (`SystemIndex`) for hits inside older full bodies or attachments.

```powershell
speedlookoor search "invoice" --max 30
speedlookoor search "invoice" --deep --max 30
```

### Follow a conversation or open messages

Row numbers come from the last `list`, `search`, or `unanswered` output:

```powershell
# Show every Inbox and Sent message in the same thread as row 3
speedlookoor thread 3
speedlookoor thread 3 --open-bodies

# Read the full bodies of rows 1, 3, and 7 (quoted replies cut)
speedlookoor open 1,3,7

# Keep quoted reply history (useful for bottom-posted replies)
speedlookoor open 1 --full-thread
```

### Inspect mailboxes and maintain the cache

```powershell
speedlookoor mailboxes           # list mailboxes in the Outlook profile
speedlookoor folders             # list folders and item counts
speedlookoor status              # check DB size, message counts, and sync age
speedlookoor sync --reconcile    # prune moved or deleted emails right now
speedlookoor purge --vacuum      # clear any cached bodies and compact the DB
speedlookoor uninstall-sync      # remove the Windows Scheduled Task
```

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

**Token comparison (Haiku, same 95-email slice):**
- List with previews: **8,607 tokens** with Speedlookoor vs **90,322 tokens** with the Microsoft 365 MCP connector (90.5% fewer).
- Open 3 emails with quoted history cut: **900 tokens** vs **22,444 tokens** (96% fewer).
- Idle overhead per turn: roughly **60 tokens** for the lazy-loaded skill description vs **2,000 to 8,000+ tokens** for MCP tool schemas.

When Classic Outlook is closed, direct COM calls pay a 2.7 to 4.9 s cold boot on every run to start `OUTLOOK.EXE` against a 16 GB OST. Cached `speedlookoor` queries skip Outlook and finish in about 150 ms.

For the full audit of the original script and comparison against other Outlook MCP servers and CLIs, see [docs/HANDOFF-REVIEW.md](docs/HANDOFF-REVIEW.md).

## PowerShell 5.1 fallback (no Python needed)

If you want a single script with zero dependencies, [scripts/outlook_read.ps1](scripts/outlook_read.ps1) works on stock Windows PowerShell 5.1. It accepts `-Mailbox`, `-Folder`, `-After`, `-Before`, `-Match`, `-Skip`, `-Preview`, `-Max`, `-Open`, `-BodyChars`, `-FullThread`, and `-Search` (via Windows Search `SystemIndex`).

```powershell
& .\scripts\outlook_read.ps1 -Mailbox you@example.com -After 2026-12-27 -Before 2026-12-28
& .\scripts\outlook_read.ps1 -Mailbox you@example.com -After 2026-12-27 -Before 2026-12-28 -Preview 100
& .\scripts\outlook_read.ps1 -Open 1,3,7
& .\scripts\outlook_read.ps1 -Search "invoice" -Max 20
```

## Security and privacy

Both the Python CLI and the PowerShell fallback only read from Outlook. Neither can send, reply, draft, move, delete, mark read, or save attachments. There are no network listeners and no stored cloud tokens; the optional Scheduled Task runs under your own Windows account via the full path to `pythonw.exe`.

`cache.db` and `last-index.json` live in `%LOCALAPPDATA%\Speedlookoor\`, outside OneDrive and git, with NTFS permissions restricted to your Windows user (`icacls /inheritance:r`). By default, SQLite stores only headers, `ConversationID`, and 255-character previews. If you opt in with `--cache-bodies`, full bodies are encrypted with Windows DPAPI (`CryptProtectData`, CurrentUser scope) and expire automatically after 30 days. `PRAGMA secure_delete = ON` zeroes freed SQLite pages when rows are deleted or purged.

To limit prompt injection from hostile mail, zero-width and BiDi override Unicode characters (`U+00AD`, `U+200B` to `U+200F`, `U+202A` to `U+202E`, `U+2060` to `U+2069`, `U+FEFF`) are stripped, delimiter strings inside email text are escaped, and opened bodies are framed inside `<<<UNTRUSTED_EMAIL_DATA>>>` and `<<<END_UNTRUSTED_EMAIL_DATA>>>`.

## Claude skill and tests

To teach Claude the commands and safety rules, copy [.claude/skills/speedlookoor/SKILL.md](.claude/skills/speedlookoor/SKILL.md) into your project's `.claude/skills/speedlookoor/` folder.

Run the unit tests (no Outlook profile or live email required):

```powershell
python -m unittest discover -s tests -v
```
