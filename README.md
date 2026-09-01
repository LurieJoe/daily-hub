# Daily Hub ⚡

A personal desktop command center that unifies **Outlook inbox**, **Teams chat**, **AI email triage**, a **daily command center (Today)** with tasks and clickable meetings, **recent files**, and **Copilot CLI skills** in a single browser tab. Built with FastAPI + vanilla JS, runs locally on `localhost:5050`.

![Dashboard](https://img.shields.io/badge/status-running-brightgreen) ![Python](https://img.shields.io/badge/python-3.10+-blue) ![FastAPI](https://img.shields.io/badge/fastapi-0.115-009688)

---

## Quick Start

```powershell
# Clone the repo and run setup
git clone https://github.com/jolurie_microsoft/daily-hub.git
cd daily-hub
setup.cmd
```

Or manually:

```powershell
cd daily-hub
python -m pip install -r requirements.txt
copy .env.example .env
python main.py
```

Open **http://localhost:5050** — that's it.

### Default Tiles

- **Outlook** — works immediately (guard-free mail reads through agency.exe; local calendar/tasks through Outlook)
- **Teams** — works immediately (connects via agency.exe MCP proxy — no app registration needed)
- **Today** — daily command center with calendar, conflicts, tasks (Microsoft To Do), clickable meetings, and AI-powered priorities
- **Recent Files** — your recent Microsoft 365 documents from corporate OneDrive (zero-auth, opens with one click)

### Optional Add-ons

- **Copilot CLI Skills** — click **+ Add Tile** to discover and install any Copilot CLI skills from your local machine (e.g., Blog Reviewer, Insight Report Reviewer, Deck Reviewer)

### Auto-Start on Login

A VBS launcher (`start-daily-hub.vbs`) and a Windows Startup shortcut (`Daily Hub.lnk`) are already configured. The server starts automatically when you sign in to Windows — no manual steps needed.

If the server was left running from a previous session, `main.py` automatically kills the stale process on port 5050 before starting. Startup errors are logged to `daily-hub.log`.

---

## Features

### 📧 Outlook Inbox
- **Live inbox** with unread count badge, polling every 60 seconds
- **Auto-refresh on wake** — detects when you return after sleep/lock and refreshes automatically
- **No Outlook security prompts for mail reads** — inbox previews, full bodies, sender details, and AI triage input come through Microsoft's authenticated Mail MCP service instead of protected Outlook Object Model properties
- **COM thread safety** — remaining local Outlook calls are serialized through a global lock, preventing hangs from concurrent calendar, task, and manual-action access
- **Stable action targeting** — all email actions (delete, move, reply, etc.) use message IDs instead of array indices, preventing wrong-email bugs when inbox refreshes between click and action
- **Render generation guard** — prevents stale async triage suggestion fetches from overwriting newer inbox renders
- **Send, reply, delete, move** emails directly from the dashboard
- **Meeting request handling** — accept, decline, or tentatively accept meeting invitations
  - **Optional response sending** — checkbox to send or not send response to organizer when accepting/declining
  - **Full date/time display** — meetings show complete date and time ("Wed, May 27 at 10:00 AM → 11:00 AM")
  - **Deleted Items monitoring** — scans last 5 unread meeting requests in Deleted Items (modified meetings often land there)
  - **Auto-delete after response** — meeting requests removed from inbox/deleted items after accept/decline
- **Meeting response detection** — distinguishes meeting responses (accepted/declined/tentative) from meeting requests with distinct visual tags
- **Meeting cancellation processing** — one-click removal from calendar
- **@mention detection** — yellow badge highlights emails where you're @mentioned
- **Move to folder** — searchable folder picker to organize mail
- **Mark as read** — mark individual messages read
- **Conversation threading** — groups emails by conversation with expand/collapse
- **Status poll triggers refresh** — when unread count changes, tile auto-refreshes (independent of SSE)

### 💬 Teams Chat
- **Live Teams chat** via agency.exe MCP proxy — no Azure App Registration required
- **15-second polling** — near real-time sync without blocking the UI
- **Server-side caching** — ListChats results cached for 30s, preventing concurrent calls from hammering agency.exe
- **Click any chat** to open message history in a modal (via search-based fetching)
- **Search-based message fetching** — uses `SearchTeamMessagesQueryParameters` instead of `ListChatMessages` (which suffers backend timeouts). Searches by member name with chatId filtering, falls back to first-name-only search if exact match returns nothing
- **Attachment indicators** — messages with images, GIFs, or files show 📎 with filename instead of blank
- **Reply inline** — type a message and press Enter to send (or click Send button)
  - **Immediate feedback** — input clears instantly, button shows "Sending…", double-send prevented
  - **Failure recovery** — message text restored to input if send fails
- **AI-powered compose** — natural language compose ("Send message to Dan Andersen asking about the project") with AI message generation
  - **Smart intent detection** — vague intents (e.g., "about Daily Hub") prompt for more detail instead of sending literal text
  - **Recipient resolution** — fuzzy name matching against contacts cache; falls back to UPN prompt if no match found
- **New chat compose** — send to any user by UPN with send confirmation modal
- **Hide/unhide chats** — hide noisy chats from view, unhide all via button
- **Contacts cache** — resolves display names from chat previews for quick-send
- **Non-disruptive sync** — auto-refresh skips DOM re-render unless chats are added/removed or unread status changes
- **Auto-recovery** — if agency.exe becomes unresponsive (zombie), automatically kills and restarts it
  - **Port-aware cleanup** — kills ANY agency.exe listening on port 9100, not just tracked processes
  - **Proactive recycling** — restarts agency.exe after 60 minutes to prevent degradation

### 🤖 AI Email Triage
- **Automatic triage suggestions** powered by GitHub Copilot CLI
- Learns from your actions (delete, move, reply) via a rolling action log
- Suggests actions for new emails with confidence levels
- **Enhanced context** — reads 500 characters of message body
- **OOF-aware** — detects out-of-office messages and suggests resending to alternate contacts
- Distinguishes email types in triage: regular emails, meeting requests, meeting responses, cancellations
- Meeting responses always suggest delete; meeting requests suggest accept with high confidence
- **Dismissal feedback** — popup with quick-pick reasons + freeform, fed back to AI for learning
- **Session cleanup** — ephemeral triage subprocess sessions are automatically cleaned from `~/.copilot/session-state/` to prevent session resume conflicts
- Stats tracked: total calls, suggestions generated, accepted, dismissed

### 📅 Today — Daily Command Center
- **On-demand daily digest** — WorkIQ-style summary of your day (click ↻ to load)
- **Parallel AI with smart concurrency** — AI tasks run in parallel (5 workers) with 90-second timeout and graceful fallback on failure
- **Fast-path for non-meetings** — focus time, lunch blocks, OOO, and similar calendar entries skip AI calls entirely for instant results
- **Smart email scanning** — Monday: 3 days (covers weekend), Tue-Fri: 1 day, Weekend: friendly message
- **Calendar conflicts** — highlights overlapping meetings in red warning box with full details
- **Today's schedule** — current and upcoming meetings with location and time
  - **Clickable meetings** — click any meeting to open a detail modal with the full invite description and attendees
  - **One-click Teams join** — a ▶ Join button appears inline (and in the modal) when the invite contains a Teams link; supports both classic (`/l/meetup-join/`) and new (`/meet/`) link formats
- **Tasks (Microsoft To Do)** — your open Outlook tasks (which sync with Microsoft To Do), read via the same zero-auth COM path
  - **View** open tasks sorted by due date, with overdue items flagged red
  - **Check off** to complete, and a **quick-add** box to create new tasks
- **Emails requiring action** — AI-powered detection of emails needing responses (excludes newsletters, notifications, FYI-only)
- **Next workday prep** — AI-generated preparation notes for each meeting based on related emails
  - **Dynamic day names** — "Prep for Wednesday" (or "Prep for Monday" on Fridays)
  - **Customer meeting priority** — detailed prep for external customer meetings, lighter prep for internal calls
  - **Excludes tentative meetings** — only confirmed/accepted meetings appear in prep
- **Follow-ups from yesterday** — sent emails awaiting replies and flagged items
- **Top 3 priorities** — AI-suggested priorities for next business day based on all context
  - **Customer-first logic** — external customer meetings prioritized over internal meetings/calls
  - **All customer meetings included** — mentions prep for each distinct customer meeting
- **Collapsible sections** — click any section header to expand/collapse (▼/▶ icons)
- **Weekend-aware** — shows "Weekend — enjoy your time off!" on Saturdays and Sundays

### 📄 Recent Files
- **Zero-auth, local** — recent files sourced from Windows Recent shortcuts and recently-modified OneDrive files via the local filesystem, tied to the signed-in Windows user. No Microsoft Graph or sign-in required
- **Corporate M365 only** — shows only Microsoft 365 documents (Word, Excel, PowerPoint) that live in your corporate OneDrive folder; filters out images, Loop, markdown, temp/lock files, and local-only files
- **Office-branded badges** — colored letter badges matching the app (Word = blue **W**, Excel = green **X**, PowerPoint = orange **P**)
- **Click to open** with the default application; **📁** reveals the file in File Explorer
- **Hide / restore** — **✕** hides a file from the view; a "*N hidden files — manage*" link opens a 🙈 Hidden Files modal with per-file **Restore** and **Restore All** (persisted in localStorage)
- **Auto-loads** on startup and on wake

### ⚡ Copilot CLI Skills
- **Session picker** — click **⌨️ Launch Copilot CLI** in the header to see a list of recent sessions you can resume, or start a new one
- **Dynamic skill discovery** — click **+ Add Tile** to scan your local `~/.copilot/skills/` for installed skills
- Skills appear as addable tiles — each user sees their own installed skills
- **Skill tiles** — paste a file path and press Enter to launch, or click 💬 to open the skill directly
- **Refresh button** — clear file path input to reset skill tile for next use (↻ in tile header)
- Skills run in a new Windows Terminal tab
- **Pre-built skill overrides** — Blog Reviewer, IR Reviewer, Blog from Transcript, Deck Reviewer, Meeting Prep, and more have custom icons and layouts when added

### 🖥️ Workspace Switcher
- **Multiple workspaces** — switch between "🏠 Dashboard" and "⚡ Skills" views via header buttons
- **Per-tile assignment** — hover any tile to reveal ⊞ button, assign it to Dashboard, Skills, or both
- **Independent layouts** — tile positions and sizes are stored separately per workspace
  - Moving or resizing tiles in one workspace does not affect the other
- **Persistent** — workspace selection and tile assignments survive browser refresh (localStorage)

### 🎨 Dashboard UI
- **Draggable, resizable tiles** via GridStack — layout saved to localStorage
- **Minimize tiles** — hover to reveal minimize button, collapses tile to header only (persisted across reloads)
- **Close tiles** — remove tiles you don't need (restorable via Add Tile)
- **Light/dark theme toggle** (persisted)
- **Reset layout** button to restore default arrangement (Outlook, Teams, Today, Recent Files — confirmation required). Theme preference is preserved.
- **Real-time updates** via Server-Sent Events (SSE)

---

## Authentication

**No Azure App Registration needed.** Everything uses existing local credentials:

| Agent | Auth Method | Setup |
|-------|------------|-------|
| **Outlook mail** | agency.exe Mail MCP proxy (uses existing auth) | None — agency.exe handles auth automatically |
| **Outlook calendar/tasks** | COM automation (local Outlook app) | None — just have Outlook running |
| **Teams** | agency.exe MCP proxy (uses existing auth) | None — agency.exe handles auth automatically |

---

## Architecture

```
┌──────────────────────────────────────────────────────────┐
│                   Browser (Dashboard)                    │
│  Outlook │ Teams │ Today │ Recent Files │ Skills (+ Add)  │
│           ┌─────────────────────────────┐                │
│           │ Workspace Switcher (⊞)      │                │
│           │ Dashboard  ←→  Skills       │                │
│           └─────────────────────────────┘                │
└──────┬───────┬──────┬──────┬───────┬──────────┬──────────┘
       │  REST API / SSE     │       │          │
┌──────▼───────▼──────▼──────▼───────▼──────────▼──────────┐
│            FastAPI (localhost:5050)                        │
│  ┌──────────┐ ┌──────────┐ ┌──────────────┐ ┌──────────┐ │
│  │ Outlook  │ │  Teams   │ │   Triage     │ │  Files   │ │
│  │Mail/COM  │ │  Proxy   │ │   Engine     │ │  Agent   │ │
│  │  Agent   │ │(agency)  │ │(Copilot CLI) │ │(local FS)│ │
│  └────┬─────┘ └────┬─────┘ └──────┬───────┘ └────┬─────┘ │
│       │ pywin32     │ HTTP/9100   │ subproc       │ os    │
└───────┼─────────────┼─────────────┼───────────────┼──────┘
        ▼             ▼             ▼               ▼
 Outlook + Mail MCP agency.exe  Copilot CLI    Windows Recent
                     (Teams)                    + OneDrive
```

---

## Agents & Services

| Service | Polls Every | What It Does |
|---------|------------|-------------|
| **Outlook** | 60s | Guard-free inbox/body reads via Mail MCP, AI triage, and local COM for calendar/tasks and compatible message actions. |
| **Teams** | 15s | Chat list and messages via agency.exe MCP proxy on port 9100. Send messages, AI compose, hide chats. Server-side caching, auto-recovery, proactive recycling. |
| **Triage** | Per poll | AI-powered email triage via Copilot CLI. Learns from user actions. OOF-aware. |
| **Today** | On-demand | Daily command center with parallel AI: conflicts, schedule, action emails, meeting prep, priorities. Plus tasks (Microsoft To Do via COM) and clickable meetings with Teams join links. |
| **Files** | On-demand | Recent corporate-OneDrive M365 documents from the local filesystem (Windows Recent + OneDrive). Zero-auth. Open, reveal in Explorer. |

---

## API Endpoints

### Auth
| Method | Path | Description |
|--------|------|-------------|
| GET | `/auth/status` | Auth status (Outlook COM, Teams) |

### Outlook
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/outlook/inbox` | List inbox messages (supports `?top=` and `?skip=`) |
| GET | `/api/outlook/messages/{id}` | Get full message with body |
| POST | `/api/outlook/send` | Send new email |
| POST | `/api/outlook/messages/{id}/reply` | Reply to email |
| POST | `/api/outlook/messages/{id}/read` | Mark as read |
| POST | `/api/outlook/messages/{id}/move` | Move to folder |
| POST | `/api/outlook/messages/{id}/meeting-respond` | Accept/decline/tentative meeting |
| POST | `/api/outlook/messages/{id}/process-cancellation` | Process meeting cancellation |
| DELETE | `/api/outlook/messages/{id}` | Delete email |
| GET | `/api/outlook/folders` | List mail folders |
| GET | `/api/outlook/today` | Daily command center (AI-powered; includes tasks) |
| GET | `/api/outlook/appointment/{entry_id}` | Get meeting detail (body + Teams join link) |
| GET | `/api/outlook/tasks` | List open Outlook/Microsoft To Do tasks |
| POST | `/api/outlook/tasks` | Create a new task (quick-add) |
| POST | `/api/outlook/tasks/{entry_id}/complete` | Mark a task complete |
| GET | `/api/outlook/triage/suggestions` | Get AI triage suggestions |
| POST | `/api/outlook/triage/dismiss/{id}` | Dismiss a suggestion with feedback |

### Teams
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/teams/status` | Teams proxy connection status |
| GET | `/api/teams/chats` | List recent chats with previews |
| GET | `/api/teams/chats/{id}/messages` | Get messages for a chat |
| POST | `/api/teams/chats/{id}/send` | Send message to existing chat |
| POST | `/api/teams/send-to-user` | Send message to user by UPN |
| POST | `/api/teams/compose` | AI-powered natural language compose |
| POST | `/api/teams/send-direct` | Send composed message directly |
| POST | `/api/teams/send-by-name` | Send message by display name |
| GET | `/api/teams/contacts` | Get cached contacts list |

### Skills
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/skills/list` | Discover installed Copilot CLI skills |
| GET | `/api/skills/copilot-cli/sessions` | List recent local Copilot CLI sessions for resume |
| POST | `/api/skills/copilot-cli` | Launch Copilot CLI (new or resume by `session_id`) |
| POST | `/api/skills/launch` | Launch a specific skill with context |

### Files
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/files/recent` | List recent corporate-OneDrive M365 documents |
| POST | `/api/files/open` | Open a file with its default application |
| POST | `/api/files/reveal` | Reveal a file in File Explorer |

### System
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/events` | SSE real-time update stream |
| GET | `/api/agents/status` | Agent health and poll status |
| GET | `/api/ai/stats` | AI triage usage statistics |

---

## Configuration

All settings are in `.env` (defaults work out of the box):

```env
OUTLOOK_POLL_INTERVAL=60   # seconds between inbox polls
HOST=127.0.0.1             # server bind address
PORT=5050                  # server port
```

---

## Project Structure

```
daily-hub/
├── main.py                  # FastAPI app, agent lifecycle, SSE, auto-port-cleanup
├── config.py                # Settings from .env
├── start-daily-hub.vbs      # Windows auto-start launcher (logs to daily-hub.log)
├── start-loop.cmd           # Auto-restart loop — relaunches server on crash
├── requirements.txt         # Python dependencies
├── .env                     # Environment config
├── TEAMS_SETUP.md           # Teams integration setup notes
│
├── agents/
│   ├── base.py              # Base agent class, SSE pub/sub
│   ├── outlook_agent.py     # Mail MCP reads plus local Outlook actions
│   ├── mail_mcp.py          # Authenticated guard-free mailbox proxy
│   ├── calendar_agent.py    # Calendar conflicts, next workday calc, tentative filtering, meeting join links
│   ├── tasks_agent.py       # Outlook Tasks / Microsoft To Do via COM (get/create/complete)
│   ├── files_agent.py       # Recent corporate-OneDrive M365 files (Windows Recent + OneDrive, zero-auth)
│   ├── triage_engine.py     # AI triage via Copilot CLI subprocess
│   └── ai_cache.py          # In-memory caching for AI responses
│
├── auth/
│   └── msal_auth.py         # Teams device-code token wrapper
│
├── routers/
│   ├── auth_router.py       # /auth/status
│   ├── outlook_router.py    # /api/outlook/* — inbox, send, reply, meetings, today, tasks, triage
│   ├── teams_router.py      # /api/teams/* — Teams chat via agency.exe MCP proxy
│   ├── files_router.py      # /api/files/* — recent files, open, reveal
│   └── skills_router.py     # /api/skills/* — Copilot CLI skill launcher
│
├── static/
│   ├── index.html           # Dashboard HTML with GridStack tiles
│   ├── app.js               # All frontend logic (workspace switcher, tiles, modals)
│   ├── style.css            # Dashboard styles (dark/light themes)
│   └── favicon.ico          # Browser tab icon
│
├── triage_log.json          # Rolling log of user email actions (auto-managed)
├── triage_suggestions.json  # Current AI triage suggestions
└── triage_stats.json        # AI usage stats
```

---

## Teams Integration via agency.exe

Teams chat works through **agency.exe**, a local MCP (Model Context Protocol) server that provides access to Teams without requiring an Azure App Registration.

**How it works:**
- `teams_router.py` launches `agency.exe mcp teams --transport http --port 9100` on server startup
- Communication uses JSON-RPC over HTTP with an MCP initialization handshake
- Message fetching uses `SearchTeamMessagesQueryParameters` (keyword search + chatId filtering) instead of `ListChatMessages`, which has backend timeout issues
- agency.exe uses your existing Microsoft auth — no additional login required

**Auto-recovery:**
- agency.exe occasionally becomes unresponsive (zombie state — accepts connections but never responds)
- The proxy detects this via 30-second MCP call timeout
- On timeout: force-kills zombie agency, restarts it, and retries the request automatically
- **Port-aware cleanup** — uses `netstat` to find and kill ANY agency.exe on port 9100 (handles orphaned/reused processes)
- **Proactive recycling** — automatically restarts agency.exe after 60 minutes to prevent gradual degradation
- **Server-side caching** — ListChats results cached for 30 seconds, preventing auto-refresh from multiple browser tabs from piling up concurrent MCP calls
- Health checks use actual TCP socket verification (not just process existence)

**Location:** `%APPDATA%/agency/CurrentVersion/agency.exe`

---

## Requirements

- **Python 3.10+** (use the **64-bit / x64** build — see Troubleshooting if you're on a Windows ARM64 device)
- **Microsoft Outlook** desktop app (must be running)
- **agency.exe** for Outlook mail and Teams chat (installed via GitHub Copilot CLI)
- **GitHub Copilot CLI** for AI triage and skill tiles (optional but recommended)

---

## Troubleshooting

### Windows ARM64: `cryptography` fails to build during setup

If `setup.cmd` (or `pip install -r requirements.txt`) fails while **"Building wheel for cryptography"** with output mentioning `win-arm64` / `aarch64-pc-windows-msvc` and Rust/`rustup`, you're running the **ARM64 build of Python**.

**Why:** `cryptography` (required by `msal`, which powers the Teams tile) does **not** publish a prebuilt Windows ARM64 wheel on PyPI. pip therefore tries to compile it from source, which needs a Rust and C++ toolchain — so the install fails.

**Recommended fix — use x64 Python:** Uninstall the ARM64 build and install the regular **64-bit (x64 / AMD64)** Python from [python.org](https://www.python.org/downloads/windows/). Windows 11 on ARM runs x64 processes transparently under emulation, so pip downloads prebuilt wheels for **every** dependency — no Rust, no compiler — and **all default tiles (Outlook, Teams, Today, Files) work normally.** Then re-run `setup.cmd`.

To confirm which build you have:

```powershell
python -c "import sysconfig; print(sysconfig.get_platform())"
# win-arm64  -> ARM64 build (switch to x64)
# win-amd64  -> x64 build (good)
```

**Alternative — compile from source:** Keep ARM64 Python but install [Rust](https://rustup.rs) and the Visual Studio C++ Build Tools, then re-run setup. Slower and heavier; the x64 route above is simpler.

> Note: the Teams tile also needs **agency.exe** (installed via GitHub Copilot CLI / WorkIQ). If setup reports `agency.exe not found`, install that separately — it's independent of the Python architecture issue above.
