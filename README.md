# Agent Hub ⚡

A personal desktop command center that unifies **Outlook inbox**, **Teams chat**, **AI email triage**, a **daily command center (Today)**, and **Copilot CLI skills** in a single browser tab. Built with FastAPI + vanilla JS, runs locally on `localhost:5050`.

![Dashboard](https://img.shields.io/badge/status-running-brightgreen) ![Python](https://img.shields.io/badge/python-3.10+-blue) ![FastAPI](https://img.shields.io/badge/fastapi-0.115-009688)

---

## Quick Start

```powershell
# Clone the repo and run setup
git clone https://github.com/jolurie_microsoft/agent-hub.git
cd agent-hub
setup.cmd
```

Or manually:

```powershell
cd agent-hub
python -m pip install -r requirements.txt
copy .env.example .env
python main.py
```

Open **http://localhost:5050** — that's it.

### Default Tiles

- **Outlook** — works immediately (talks to your desktop Outlook via COM)
- **Teams** — works immediately (connects via agency.exe MCP proxy — no app registration needed)
- **Today** — daily command center with calendar, conflicts, and AI-powered priorities

### Optional Add-ons

- **Copilot CLI Skills** — click **+ Add Agent** to discover and install any Copilot CLI skills from your local machine (e.g., Blog Reviewer, Insight Report Reviewer, Deck Reviewer)
- **CRM** — requires Dynamics 365 access and a one-time `az login`. Add via **+ Add Agent** if you have CRM credentials

### Auto-Start on Login

A VBS launcher (`start-agent-hub.vbs`) and a Windows Startup shortcut (`Agent Hub.lnk`) are already configured. The server starts automatically when you sign in to Windows — no manual steps needed.

If the server was left running from a previous session, `main.py` automatically kills the stale process on port 5050 before starting. Startup errors are logged to `agent-hub.log`.

---

## Features

### 📧 Outlook Inbox
- **Live inbox** with unread count badge, polling every 60 seconds
- **Auto-refresh on wake** — detects when you return after sleep/lock and refreshes automatically
- **COM thread safety** — all Outlook COM calls serialized through a global lock, preventing hangs from concurrent access (poll loop, triage, calendar, manual actions)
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
  - **Smart intent detection** — vague intents (e.g., "about Agent Hub") prompt for more detail instead of sending literal text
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

### 📋 CRM Request Queue *(optional — requires Dynamics 365 access)*
- Add via **+ Add Agent** button if you have CRM credentials
- **Intune CxE customer requests** from Dynamics 365
- Polls every 30 minutes
- Shows active requests with status and details
- Click any request for full detail view
- **Flicker-free refresh** — only shows "Loading..." on initial load, not on every refresh

### 📅 Today — Daily Command Center
- **On-demand daily digest** — WorkIQ-style summary of your day (click ↻ to load)
- **Parallel AI with smart concurrency** — AI tasks run in parallel (5 workers) with 90-second timeout and graceful fallback on failure
- **Fast-path for non-meetings** — focus time, lunch blocks, OOO, and similar calendar entries skip AI calls entirely for instant results
- **Smart email scanning** — Monday: 3 days (covers weekend), Tue-Fri: 1 day, Weekend: friendly message
- **Calendar conflicts** — highlights overlapping meetings in red warning box with full details
- **Today's schedule** — current and upcoming meetings with location and time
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

### ⚡ Copilot CLI Skills
- **Session picker** — click **⌨️ Launch Copilot CLI** in the header to see a list of recent sessions you can resume, or start a new one
- **Dynamic skill discovery** — click **+ Add Agent** to scan your local `~/.copilot/skills/` for installed skills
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
- **Close tiles** — remove tiles you don't need (restorable via Add Agent)
- **Light/dark theme toggle** (persisted)
- **Reset layout** button to restore default arrangement (Outlook, Teams, Today only — confirmation required). Theme preference is preserved.
- **Real-time updates** via Server-Sent Events (SSE)

---

## Authentication

**No Azure App Registration needed.** Everything uses existing local credentials:

| Agent | Auth Method | Setup |
|-------|------------|-------|
| **Outlook** | COM automation (local Outlook app) | None — just have Outlook running |
| **Teams** | agency.exe MCP proxy (uses existing auth) | None — agency.exe handles auth automatically |
| **CRM** *(optional)* | Azure CLI token | Run `az login` once |

```powershell
# One-time CRM setup
az login
```

The Azure CLI token is cached and refreshed automatically.

---

## Architecture

```
┌──────────────────────────────────────────────────────────┐
│                   Browser (Dashboard)                    │
│  Outlook │ Teams │ Today │ Skills (via + Add Agent)      │
│           ┌─────────────────────────────┐                │
│           │ Workspace Switcher (⊞)      │                │
│           │ Dashboard  ←→  Skills       │                │
│           └─────────────────────────────┘                │
└──────┬───────┬──────┬──────┬───────┬──────────┬──────────┘
       │  REST API / SSE     │       │          │
┌──────▼───────▼──────▼──────▼───────▼──────────▼──────────┐
│            FastAPI (localhost:5050)                        │
│  ┌──────────┐ ┌──────────┐ ┌──────────┐ ┌──────────────┐ │
│  │ Outlook  │ │  Teams   │ │   CRM    │ │   Triage     │ │
│  │  Agent   │ │  Proxy   │ │  Agent   │ │   Engine     │ │
│  │  (COM)   │ │(agency)  │ │(Dynamics)│ │(Copilot CLI) │ │
│  └────┬─────┘ └────┬─────┘ └────┬─────┘ └──────┬───────┘ │
│       │ pywin32     │ HTTP/9100  │ Azure CLI    │ subproc  │
└───────┼─────────────┼────────────┼──────────────┼─────────┘
        ▼             ▼            ▼              ▼
  Desktop Outlook  agency.exe   Dynamics 365  Copilot CLI
                   (MCP Teams)
```

---

## Agents & Services

| Service | Polls Every | What It Does |
|---------|------------|-------------|
| **Outlook** | 60s | Unread inbox + Deleted Items meeting requests via COM. Send, reply, delete, move. Meeting handling with optional response sending. @mention detection. |
| **Teams** | 15s | Chat list and messages via agency.exe MCP proxy on port 9100. Send messages, AI compose, hide chats. Server-side caching, auto-recovery, proactive recycling. |
| **CRM** | 30min | *(Optional)* Active Intune CxE requests from Dynamics 365. Add via + Add Agent. |
| **Triage** | Per poll | AI-powered email triage via Copilot CLI. Learns from user actions. OOF-aware. |
| **Today** | On-demand | Daily command center with parallel AI: conflicts, schedule, action emails, meeting prep, priorities. |

---

## API Endpoints

### Auth
| Method | Path | Description |
|--------|------|-------------|
| GET | `/auth/status` | Auth status (Outlook COM, CRM Azure CLI) |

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
| GET | `/api/outlook/today` | Daily command center (AI-powered) |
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

### CRM
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/crm/requests` | List Intune CxE requests (supports `?top=`) |

### Skills
| Method | Path | Description |
|--------|------|-------------|
| GET | `/api/skills/list` | Discover installed Copilot CLI skills |
| GET | `/api/skills/copilot-cli/sessions` | List recent local Copilot CLI sessions for resume |
| POST | `/api/skills/copilot-cli` | Launch Copilot CLI (new or resume by `session_id`) |
| POST | `/api/skills/launch` | Launch a specific skill with context |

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
CRM_POLL_INTERVAL=1800     # seconds between CRM polls (30 minutes)
HOST=127.0.0.1             # server bind address
PORT=5050                  # server port
CRM_BASE_URL=https://m365crm.crm.dynamics.com  # Dynamics 365 org URL
```

---

## Project Structure

```
agent-hub/
├── main.py                  # FastAPI app, agent lifecycle, SSE, auto-port-cleanup
├── config.py                # Settings from .env
├── start-agent-hub.vbs      # Windows auto-start launcher (logs to agent-hub.log)
├── start-loop.cmd           # Auto-restart loop — relaunches server on crash
├── requirements.txt         # Python dependencies
├── .env                     # Environment config
├── TEAMS_SETUP.md           # Teams integration setup notes
│
├── agents/
│   ├── base.py              # Base agent class, SSE pub/sub
│   ├── outlook_agent.py     # Outlook COM polling and actions
│   ├── calendar_agent.py    # Calendar conflicts, next workday calc, tentative filtering
│   ├── crm_agent.py         # Dynamics 365 CRM polling
│   ├── triage_engine.py     # AI triage via Copilot CLI subprocess
│   └── ai_cache.py          # In-memory caching for AI responses
│
├── auth/
│   └── msal_auth.py         # Azure CLI token wrapper
│
├── routers/
│   ├── auth_router.py       # /auth/status
│   ├── outlook_router.py    # /api/outlook/* — inbox, send, reply, meetings, today, triage
│   ├── crm_router.py        # /api/crm/* — CRM request queue
│   ├── teams_router.py      # /api/teams/* — Teams chat via agency.exe MCP proxy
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

- **Python 3.10+**
- **Microsoft Outlook** desktop app (must be running)
- **Azure CLI** (`az login`) for CRM access *(optional — only needed if you add the CRM tile)*
- **agency.exe** for Teams chat (installed via GitHub Copilot CLI)
- **GitHub Copilot CLI** for AI triage and skill tiles (optional but recommended)
