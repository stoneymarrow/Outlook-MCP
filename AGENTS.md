# Outlook MCP Server

MCP server for Microsoft 365 email + calendar + contacts. Uses Graph API with client credentials flow so auth never expires.

## Architecture
- Pure Graph API transport - no LLM calls inside the server
- Client credentials flow (application permissions) via MSAL - auth never expires
- Single httpx.AsyncClient with 30s timeout, reused across all tool calls
- Attachment bytes stream from Graph's raw endpoint to a temporary local file; only delivery metadata crosses MCP
- Attachment integrity is validated on the delivered decoded bytes (sha256 + magic-number structural checks for truncation), never by comparing to Graph's `size` field, which reports MIME/base64-encoded size and legitimately differs. A delivered file that fails validation is preserved on disk, never deleted. See `_verify_delivered_integrity` in `main.py`; regression-guarded in `tests/test_attachment_size_validation.py`
- Credentials in `.env` (gitignored). Claude Code reads user-scope servers from `$CLAUDE_CONFIG_DIR/.claude.json` (default `~/.claude.json`), not `~/.claude/.mcp.json`; register with the command in `README.md` (Configuration)
- Shutdown: the anyio stdio worker blocks in `readline` holding the `BufferedReader` lock and cannot be cancelled, which causes two separate failures. `main._run_stdio` guards both - it exits via `os._exit` after transport + lifespan cleanup (skipping interpreter finalization, which otherwise self-aborts with `_enter_buffered_busy` SIGABRT), and it arms a watchdog from its SIGINT/SIGTERM handler so a wedged unwind cannot hang the process past `_SHUTDOWN_GRACE_SECONDS`. Do not revert either; both are regression-guarded in `tests/test_shutdown_regression.py`
- A macOS `Python-*.ips` SIGABRT report is not by itself evidence against this server. Read `procPath`, `parentProc`, thread count and the `Py_RunMain` entry frame out of the report first: this server always runs as a **file** (`Python main.py`) under parent `uv`, so any report showing `_PyRun_SimpleStringFlagsWithName` (a `python -c` launch) under a Python parent came from something else

## Azure AD App
- Application registration in your tenant
- Recommended intake permissions are `Mail.Read`, `Calendars.Read`, and `Contacts.Read`; the optional write-enabled email profile and `.default` behavior are documented in `README.md`. The regression-tested constants in `main.py` guard the recommendation, not permissions additionally granted in Azure.
- Client secret rotation: track expiry in your Azure portal

## Tools (21)

Tool order in `main.py` is listing order: read tools, then attachments, so a truncated tool list still shows how to fetch a file. Message results with `hasAttachments` carry an `attachmentHint`; `read_email` also lists the attachments.

### Reading email (4)
- `read_inbox` - list emails, filter by sender/subject/date
- `read_email` - full content by ID, plus attachment list when present
- `list_folder_messages` - list messages in any folder
- `search_emails` - keyword search

### Attachments (2)
- `list_attachments` - list every paginated attachment with its kind
- `download_attachment` - stream file bytes into a caller-selected directory and return metadata only

### Writing and moving email (5)
- `send_email` - send with to/cc/body
- `reply_email` - reply or reply-all to a thread
- `forward_email` - forward to new recipients
- `move_email` - move to folder by ID
- `suggest_folders` - group inbox by sender domain for folder planning

### Filing (1)
- `file_emails` - bulk move emails by folder name, auto-creates missing folders

### Folders (3)
- `list_folders` - all folders with children
- `create_folder` - top-level or nested
- `delete_folder` - delete an empty folder, or force deletion explicitly

### Calendar (4)
- `list_events` - events in a date range (expands recurring)
- `get_event` - full event details with body and Teams join URL
- `create_event` - create event/meeting with attendees, location, Teams link
- `delete_event` - cancel/delete an event

### Contacts (2)
- `list_contacts` - list Outlook contacts
- `search_contacts` - search by name, email, or company

## Usage patterns
- **Fetch an attachment:** `search_emails`/`read_email` → `list_attachments(id)` → `download_attachment(id, attachment_id, dir)`
- **Daily email summary:** `read_inbox(since=...)` → `read_email(id)` per email → Claude summarizes
- **Interactive:** any tool available directly in Claude Code and Claude Desktop sessions
- **Meeting scheduling:** `search_contacts("name")` → `create_event(attendees=[...], is_online_meeting=True)`
- **AI email filing:** `read_inbox(since=...)` → Claude decides folder per email → `file_emails(moves=[...])`

## Dependencies
httpx, mcp[cli], msal, python-dotenv - that's it.

## Maintaining this file

Keep this file for knowledge useful to almost every future agent session in this project.
Do not repeat what the codebase already shows; point to the authoritative file or command instead.
Prefer rewriting or pruning existing entries over appending new ones.
When updating this file, preserve this bar for all agents and keep entries concise.
