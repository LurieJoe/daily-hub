const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, PageNumber, PageBreak, TableOfContents, LevelFormat,
  ExternalHyperlink, ImageRun,
} = require("docx");

const path = require("path");

const OUTPUT = path.join(__dirname, "Daily Hub Functional Spec.docx");

// ── Helpers ──────────────────────────────────────────────
const W = 9360; // content width (US Letter 1" margins)
const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };
const cellMargins = { top: 80, bottom: 80, left: 120, right: 120 };

function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun(text)] });
}
function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(text)] });
}
function h3(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun(text)] });
}
function p(text, opts = {}) {
  const runs = text.split(/(\*\*.*?\*\*)/).map(seg => {
    if (seg.startsWith("**") && seg.endsWith("**"))
      return new TextRun({ text: seg.slice(2, -2), bold: true });
    return new TextRun(seg);
  });
  return new Paragraph({ children: runs, spacing: { after: 120 }, ...opts });
}
function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: "bullets", level },
    children: [new TextRun(text)],
    spacing: { after: 60 },
  });
}
function screenshotPlaceholder(caption) {
  return new Paragraph({
    children: [new TextRun({ text: `[Screenshot: ${caption}]`, italics: true, color: "888888" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 200, after: 200 },
    border: { top: border, bottom: border, left: border, right: border },
  });
}
function diagramRef(name) {
  return new Paragraph({
    children: [new TextRun({ text: `[See Excalidraw diagram: docs/${name}.excalidraw]`, italics: true, color: "0078D4" })],
    alignment: AlignmentType.CENTER,
    spacing: { before: 160, after: 160 },
  });
}
function makeTable(headers, rows, colWidths) {
  const headerRow = new TableRow({
    children: headers.map((h, i) => new TableCell({
      borders, margins: cellMargins,
      width: { size: colWidths[i], type: WidthType.DXA },
      shading: { fill: "0078D4", type: ShadingType.CLEAR },
      children: [new Paragraph({ children: [new TextRun({ text: h, bold: true, color: "FFFFFF", font: "Arial" })] })],
    })),
  });
  const dataRows = rows.map(row => new TableRow({
    children: row.map((cell, i) => new TableCell({
      borders, margins: cellMargins,
      width: { size: colWidths[i], type: WidthType.DXA },
      children: [new Paragraph({ children: [new TextRun(cell)] })],
    })),
  }));
  return new Table({
    width: { size: W, type: WidthType.DXA },
    columnWidths: colWidths,
    rows: [headerRow, ...dataRows],
  });
}
function spacer() {
  return new Paragraph({ spacing: { after: 80 }, children: [] });
}

// ── Document ─────────────────────────────────────────────
const doc = new Document({
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: "0078D4" },
        paragraph: { spacing: { before: 360, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: "333333" },
        paragraph: { spacing: { before: 240, after: 180 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: "555555" },
        paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 2 } },
    ],
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
        { level: 1, format: LevelFormat.BULLET, text: "\u25E6", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 1440, hanging: 360 } } } },
      ]},
      { reference: "numbers", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } } },
      ]},
    ],
  },
  sections: [
    // ── Title Page ──
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      children: [
        spacer(), spacer(), spacer(), spacer(), spacer(), spacer(), spacer(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 200 },
          children: [new TextRun({ text: "Daily Hub", size: 72, bold: true, font: "Arial", color: "0078D4" })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [new TextRun({ text: "\u26A1", size: 60 })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 400 },
          children: [new TextRun({ text: "Functional Specification", size: 40, color: "555555" })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [new TextRun({ text: "Personal Desktop Command Center", size: 28, color: "888888" })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 100 },
          children: [new TextRun({ text: "Outlook \u2022 Teams \u2022 AI Triage \u2022 Daily Briefing \u2022 Skills", size: 22, color: "888888" })],
        }),
        spacer(), spacer(), spacer(), spacer(),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          border: { top: { style: BorderStyle.SINGLE, size: 2, color: "0078D4" } },
          spacing: { before: 400, after: 100 },
          children: [new TextRun({ text: "Version 1.1 \u2014 July 2026", size: 22, color: "888888" })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [new TextRun({ text: "Author: Joe Lurie \u2022 UEM CxE \u2022 Microsoft", size: 20, color: "AAAAAA" })],
        }),
      ],
    },

    // ── TOC + Content ──
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
        },
      },
      headers: {
        default: new Header({
          children: [new Paragraph({
            children: [
              new TextRun({ text: "Daily Hub \u2014 Functional Specification", color: "888888", size: 18 }),
            ],
            border: { bottom: { style: BorderStyle.SINGLE, size: 2, color: "0078D4", space: 4 } },
          })],
        }),
      },
      footers: {
        default: new Footer({
          children: [new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({ text: "Page ", size: 18, color: "888888" }),
              new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "888888" }),
            ],
          })],
        }),
      },
      children: [
        // TOC
        h1("Table of Contents"),
        new TableOfContents("Table of Contents", { hyperlink: true, headingStyleRange: "1-3" }),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 1. Executive Summary ──
        h1("1. Executive Summary"),
        p("**Daily Hub** is a personal desktop command center that unifies an engineer\u2019s daily workflow tools into a single browser-based dashboard. Built with FastAPI and vanilla JavaScript, it runs locally on localhost:5050 and integrates Outlook inbox, Teams chat, AI-powered email triage, a daily command center, recent Microsoft 365 files, and Copilot CLI skill tiles."),
        p("The application eliminates the need to constantly switch between Outlook, Teams, and other tools by providing a unified, tile-based interface with real-time updates, AI-assisted prioritization, and one-click actions."),
        spacer(),
        h2("1.1 Key Value Propositions"),
        bullet("Unified view of email, chat, and calendar in one screen"),
        bullet("AI-powered email triage with learning from user actions"),
        bullet("Daily command center with parallel AI-generated briefings, tasks, and clickable meetings"),
        bullet("One-click access to recent corporate Microsoft 365 documents"),
        bullet("Natural language Teams compose with AI message generation"),
        bullet("Zero-config authentication \u2014 no Azure App Registration needed"),
        bullet("Auto-start on Windows login with crash recovery"),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 2. System Overview ──
        h1("2. System Overview"),
        h2("2.1 Architecture"),
        p("Daily Hub follows a three-tier architecture:"),
        bullet("**Browser Frontend** \u2014 Vanilla JavaScript with GridStack tile layout, dark/light themes, workspace switching"),
        bullet("**FastAPI Backend** \u2014 Python server on localhost:5050 with REST API endpoints, SSE real-time updates, and agent lifecycle management"),
        bullet("**External Services** \u2014 Desktop Outlook (COM), agency.exe (MCP proxy for Teams), GitHub Copilot CLI (subprocess)"),
        spacer(),
        diagramRef("architecture"),
        screenshotPlaceholder("Daily Hub system architecture diagram"),
        spacer(),
        h2("2.2 Technology Stack"),
        makeTable(
          ["Component", "Technology", "Purpose"],
          [
            ["Backend", "Python 3.10+ / FastAPI / Uvicorn", "REST API server with async support"],
            ["Frontend", "Vanilla JS / GridStack / CSS", "Tile-based dashboard with drag/resize"],
            ["Outlook", "pywin32 COM automation", "Read inbox, send/reply/delete, meetings"],
            ["Teams", "agency.exe MCP proxy (HTTP)", "Chat list, messages, send via JSON-RPC"],
            ["Tasks", "pywin32 COM (Microsoft To Do)", "View, complete, and quick-add Outlook tasks"],
            ["Files", "Local filesystem (Windows Recent + OneDrive)", "Recent corporate M365 documents, zero-auth"],
            ["AI", "GitHub Copilot CLI subprocess", "Email triage, message compose, meeting prep"],
            ["Real-time", "Server-Sent Events (SSE)", "Push updates to browser"],
          ],
          [2000, 3360, 4000],
        ),
        spacer(),
        h2("2.3 Authentication Model"),
        p("Daily Hub requires **no Azure App Registration**. All authentication uses existing local credentials:"),
        makeTable(
          ["Service", "Auth Method", "Setup Required"],
          [
            ["Outlook", "COM automation (local Outlook app)", "None \u2014 Outlook must be running"],
            ["Teams", "agency.exe MCP proxy (existing SSO)", "None \u2014 agency.exe handles auth"],
          ],
          [2000, 4360, 3000],
        ),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 3. Feature Specifications ──
        h1("3. Feature Specifications"),

        // 3.1 Outlook
        h2("3.1 Outlook Inbox"),
        p("The Outlook tile provides a live view of the user\u2019s inbox with full email management capabilities."),
        screenshotPlaceholder("Outlook inbox tile showing unread emails, meeting requests, and @mention badges"),
        spacer(),
        h3("3.1.1 Core Capabilities"),
        bullet("Live inbox display with unread count badge, polling every 60 seconds"),
        bullet("Auto-refresh on wake \u2014 detects return from sleep/lock and refreshes"),
        bullet("Send, reply, delete, and move emails directly from dashboard"),
        bullet("Conversation threading with expand/collapse"),
        bullet("@mention detection with yellow badge highlighting"),
        bullet("Mark as read on individual messages"),
        bullet("Move to folder with searchable folder picker"),
        bullet("Full date/time display on meetings (e.g., \u201CWed, May 27 at 10:00 AM \u2192 11:00 AM\u201D)"),
        bullet("Status poll triggers refresh \u2014 when the unread count changes, the tile auto-refreshes independently of SSE"),
        spacer(),
        h3("3.1.3 Reliability & Correctness"),
        bullet("COM thread safety \u2014 all Outlook COM calls are serialized through a global lock, preventing hangs from concurrent access (poll loop, triage, calendar, tasks, manual actions)"),
        bullet("COM apartment management \u2014 every COM access goes through a context manager that pairs CoInitialize with CoUninitialize, preventing apartment-reference leaks during multi-day continuous runs"),
        bullet("Stable action targeting \u2014 all email actions use message IDs instead of array indices, preventing wrong-email bugs when the inbox refreshes between click and action"),
        bullet("Render generation guard \u2014 prevents stale async triage-suggestion fetches from overwriting a newer inbox render"),
        spacer(),
        h3("3.1.2 Meeting Handling"),
        bullet("Accept, decline, or tentatively accept meeting invitations"),
        bullet("Optional response sending \u2014 checkbox to send/not send response to organizer"),
        bullet("Meeting cancellation processing with one-click calendar removal"),
        bullet("Meeting response detection \u2014 visual tags for accepted/declined/tentative responses"),
        bullet("Deleted Items monitoring \u2014 scans last 5 unread meeting requests (modified meetings often land there)"),
        bullet("Auto-delete after response \u2014 removes meeting requests from inbox after accept/decline"),
        spacer(),

        // 3.2 Teams
        h2("3.2 Teams Chat"),
        p("Teams chat integration works through **agency.exe**, a local MCP server that provides access to Microsoft Teams without requiring an Azure App Registration."),
        screenshotPlaceholder("Teams tile showing chat list with unread indicators and chat detail modal"),
        spacer(),
        h3("3.2.1 Chat List"),
        bullet("Live chat list via 15-second polling with server-side caching (30s TTL)"),
        bullet("Click any chat to open full message history in a modal popup"),
        bullet("Attachment indicators \u2014 messages with images, GIFs, or files show \uD83D\uDCCE with filename"),
        bullet("Hide/unhide chats to filter noisy conversations"),
        bullet("Non-disruptive auto-sync \u2014 only re-renders when chats are added/removed or unread status changes"),
        spacer(),
        h3("3.2.2 AI-Powered Compose"),
        p("Users type natural language intents (e.g., \u201CSend message to Dan about the project\u201D) and Daily Hub handles recipient resolution, AI message composition, and delivery."),
        diagramRef("teams-compose-flow"),
        screenshotPlaceholder("Teams compose flow diagram showing 3 paths: AI compose, vague intent prompt, and UPN fallback"),
        spacer(),
        p("**Three compose paths:**"),
        bullet("**Actionable intent** (>5 words or starts with action verb) \u2192 AI composes message via Copilot CLI \u2192 confirmation modal"),
        bullet("**Vague intent** (\u22645 words, no action verb) \u2192 prompts user for more detail with pre-filled input"),
        bullet("**Parse failure** (can\u2019t identify recipient) \u2192 shows modal with UPN input for manual entry"),
        spacer(),
        h3("3.2.3 Agency Lifecycle Management"),
        bullet("Auto-start: agency.exe launched on server startup (MCP HTTP transport on port 9100)"),
        bullet("Auto-recovery: detects unresponsive agency via 30-second timeout, kills zombie, restarts"),
        bullet("Port-aware cleanup: uses netstat to find and kill ANY agency.exe on port 9100"),
        bullet("Proactive recycling: restarts agency after 60 minutes to prevent degradation"),
        bullet("Server-side caching: ListChats cached for 30s to prevent multi-tab request pileup"),
        spacer(),

        // 3.3 AI Triage
        h2("3.3 AI Email Triage"),
        p("The triage engine uses GitHub Copilot CLI to analyze incoming emails and suggest actions based on learned behavior."),
        screenshotPlaceholder("AI triage suggestions panel showing confidence levels and suggested actions"),
        spacer(),
        h3("3.3.1 How It Works"),
        bullet("Reads 500 characters of email body for context"),
        bullet("Learns from user actions (delete, move, reply) via a rolling action log (triage_log.json)"),
        bullet("Suggests actions with confidence levels (high/medium/low)"),
        bullet("Distinguishes email types: regular emails, meeting requests, meeting responses, cancellations"),
        bullet("OOF-aware: detects out-of-office messages and suggests resending to alternate contacts"),
        spacer(),
        h3("3.3.2 Feedback Loop"),
        bullet("Users can accept suggestions (action is executed) or dismiss them"),
        bullet("Dismissal captures reason (popup with quick-pick + freeform) and feeds back to AI"),
        bullet("Stats tracked: total calls, suggestions generated, accepted, dismissed"),
        spacer(),
        h3("3.3.3 Subprocess Isolation"),
        bullet("Each triage runs a headless `copilot -p` subprocess per Outlook poll"),
        bullet("Browser-based MCP servers (chrome-devtools, playwright) are excluded via --disable-mcp-server so triage never launches or flickers a Chrome window"),
        bullet("Session cleanup \u2014 ephemeral triage subprocess sessions are automatically removed from ~/.copilot/session-state/ to prevent session-resume conflicts"),
        spacer(),

        // 3.4 Today
        h2("3.4 Today \u2014 Daily Command Center"),
        p("An on-demand daily digest that provides a WorkIQ-style summary of the user\u2019s day, powered by parallel AI processing."),
        screenshotPlaceholder("Today tile showing calendar conflicts, schedule, action emails, meeting prep, and priorities"),
        spacer(),
        diagramRef("today-flow"),
        screenshotPlaceholder("Today command center parallel AI pipeline diagram"),
        spacer(),
        h3("3.4.1 Parallel AI Pipeline"),
        p("All AI tasks run simultaneously via asyncio.gather():"),
        bullet("**Calendar Conflicts** \u2014 detects overlapping meetings, highlights in red warning box"),
        bullet("**Today\u2019s Schedule** \u2014 current and upcoming meetings with location and time. Meetings are clickable to open a detail modal with the full invite body and attendees; a \u25B6 Join button appears when the invite contains a Teams link (supports both classic /l/meetup-join/ and new /meet/ formats)"),
        bullet("**Action Emails** \u2014 AI identifies emails requiring responses (excludes newsletters, FYI-only)"),
        bullet("**Meeting Prep** \u2014 AI-generated preparation notes; detailed for customer meetings, lighter for internal"),
        bullet("**Follow-ups** \u2014 sent emails awaiting replies and flagged items"),
        bullet("**Top 3 Priorities** \u2014 AI-suggested priorities with customer-first logic"),
        spacer(),
        h3("3.4.2 Smart Features"),
        bullet("Weekend detection \u2192 shows \u201CWeekend \u2014 enjoy your time off!\u201D"),
        bullet("Monday scans 3 days of email (covers weekend); Tue\u2013Fri scans 1 day"),
        bullet("Excludes tentative meetings from prep"),
        bullet("Dynamic day names: \u201CPrep for Wednesday\u201D (or \u201CPrep for Monday\u201D on Fridays)"),
        bullet("Collapsible sections with click-to-expand (\u25BC/\u25B6 icons)"),
        spacer(),
        h3("3.4.3 Tasks (Microsoft To Do)"),
        p("The Today tile includes the user\u2019s open Outlook tasks, which sync with Microsoft To Do, read via the same zero-auth COM path \u2014 no separate sign-in."),
        bullet("View open tasks sorted by due date, with overdue items flagged red"),
        bullet("Check off a task to mark it complete"),
        bullet("Quick-add box to create new tasks inline"),
        spacer(),

        // 3.5 Recent Files
        h2("3.5 Recent Files"),
        p("The Recent Files tile surfaces the user\u2019s recently used corporate Microsoft 365 documents directly from the local filesystem \u2014 zero-auth, with no Microsoft Graph call or sign-in required."),
        screenshotPlaceholder("Recent Files tile showing Word, Excel, and PowerPoint documents with Office-branded badges"),
        spacer(),
        h3("3.5.1 Sources & Filtering"),
        bullet("Sources: Windows Recent shortcuts and recently-modified files in the OneDrive sync folder, tied to the signed-in Windows user"),
        bullet("Corporate M365 only \u2014 shows Word, Excel, and PowerPoint documents that live under the corporate OneDrive folder"),
        bullet("Filters out images, Loop, markdown, temp/lock files, and local-only files"),
        spacer(),
        h3("3.5.2 Interactions"),
        bullet("Office-branded badges \u2014 Word = blue W, Excel = green X, PowerPoint = orange P"),
        bullet("Click a file to open it with its default application; \uD83D\uDCC1 reveals it in File Explorer"),
        bullet("\u2715 hides a file from the view; a \u201CN hidden files \u2014 manage\u201D link opens a Hidden Files modal with per-file Restore and Restore All (persisted in localStorage)"),
        bullet("Auto-loads on startup and on wake"),
        spacer(),

        // 3.6 Skills
        h2("3.6 Copilot CLI Skills"),
        screenshotPlaceholder("Skills workspace showing Blog Reviewer, Insight Report Reviewer, and other skill tiles"),
        spacer(),
        h3("3.6.1 Copilot CLI Launcher"),
        bullet("Session picker \u2014 click \u2328\uFE0F Launch Copilot CLI in the header to see a list of recent sessions to resume, or start a new one"),
        bullet("Sessions launch in a new Windows Terminal tab"),
        spacer(),
        h3("3.6.2 Skill Tiles"),
        bullet("Dynamic discovery \u2014 the + Add Tile button scans the local ~/.copilot/skills/ folder, so each user sees only their own installed skills"),
        bullet("Launch a skill by pasting a file path and pressing Enter, or click \uD83D\uDCAC to open the skill directly"),
        bullet("Refresh button (\u21BB in the tile header) clears the file-path input to reset the tile for the next use"),
        bullet("Pre-built overrides \u2014 Blog Reviewer, Insight Report Reviewer, Blog from Transcript, Deck Reviewer, Meeting Prep, and more get custom icons and layouts when added"),
        spacer(),

        // 3.7 Workspace Switcher
        h2("3.7 Workspace Switcher"),
        bullet("Multiple workspaces: \u201C\uD83C\uDFE0 Dashboard\u201D and \u201C\u26A1 Skills\u201D views via header buttons"),
        bullet("Per-tile assignment \u2014 hover any tile to reveal \u229E button, assign to Dashboard, Skills, or both"),
        bullet("Independent layouts \u2014 tile positions and sizes stored separately per workspace"),
        bullet("Persistent \u2014 workspace selection and tile assignments survive browser refresh (localStorage)"),
        spacer(),

        // 3.8 Dashboard UI
        h2("3.8 Dashboard UI"),
        p("The dashboard shell is a tile-based layout built on GridStack with per-user persistence."),
        bullet("Draggable, resizable tiles \u2014 layout saved to localStorage"),
        bullet("Minimize tiles \u2014 hover to reveal the minimize button; collapses a tile to its header only (persisted across reloads)"),
        bullet("Close tiles \u2014 remove tiles you don\u2019t need; restore them later via + Add Tile"),
        bullet("Light/dark theme toggle (persisted)"),
        bullet("Reset layout \u2014 restores the default arrangement (Outlook, Teams, Today, Recent Files) after confirmation; theme preference is preserved"),
        bullet("Real-time updates via Server-Sent Events (SSE)"),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 4. Data Flows ──
        h1("4. Data Flows"),
        h2("4.1 Real-Time Update Pipeline"),
        p("Daily Hub uses Server-Sent Events (SSE) for real-time push updates from server to browser:"),
        bullet("Each agent (Outlook) publishes events when data changes"),
        bullet("Browser subscribes to /api/events SSE endpoint"),
        bullet("Status polling detects unread count changes and triggers tile refresh"),
        bullet("Teams uses independent 15-second polling with caching (not SSE)"),
        spacer(),
        h2("4.2 Teams MCP Communication"),
        p("Communication with Teams uses JSON-RPC 2.0 over HTTP:"),
        bullet("Daily Hub \u2192 HTTP POST to localhost:9100 \u2192 agency.exe (MCP server)"),
        bullet("agency.exe \u2192 Microsoft Graph API \u2192 Teams data"),
        bullet("MCP initialization handshake required before tool calls"),
        bullet("asyncio.Lock protects handshake from concurrent initialization"),
        bullet("30-second timeout on all MCP calls with auto-recovery on failure"),
        spacer(),
        h2("4.3 Outlook COM Pipeline"),
        p("Outlook integration uses pywin32 COM automation:"),
        bullet("Direct access to local Outlook application via win32com.client"),
        bullet("Runs in background thread to avoid blocking async event loop"),
        bullet("Calendar data extracted for Today tile\u2019s schedule and conflict detection"),
        bullet("Meeting responses processed through COM Accept/Decline methods"),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 5. Error Handling ──
        h1("5. Error Handling and Recovery"),
        h2("5.1 Agency.exe Recovery"),
        makeTable(
          ["Failure Mode", "Detection", "Recovery Action"],
          [
            ["Agency unresponsive", "MCP call times out (30s)", "Kill process, restart, retry request"],
            ["Zombie accumulation", "Multiple agency.exe on port 9100", "netstat scan, kill all on port"],
            ["Gradual degradation", "Agency running >60 minutes", "Proactive kill and restart"],
            ["Port conflict", "Cannot bind to port 9100", "Kill existing listener, retry"],
          ],
          [2500, 3000, 3860],
        ),
        spacer(),
        h2("5.2 Server Auto-Restart"),
        bullet("start-loop.cmd provides infinite restart loop with 5-second delay between restarts"),
        bullet("start-daily-hub.vbs launches on Windows login via Startup shortcut"),
        bullet("main.py auto-kills stale process on port 5050 before starting"),
        bullet("All output logged to daily-hub.log for debugging"),
        spacer(),
        h2("5.3 Frontend Resilience"),
        bullet("Toast notifications for transient errors (non-blocking)"),
        bullet("Auto-refresh on wake from sleep/lock"),
        bullet("Graceful degradation \u2014 individual tiles can fail without affecting others"),
        bullet("Teams compose: parse failures show UPN input instead of error"),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 6. Configuration ──
        h1("6. Configuration"),
        p("All settings are in .env (defaults work out of the box):"),
        makeTable(
          ["Setting", "Default", "Description"],
          [
            ["OUTLOOK_POLL_INTERVAL", "60", "Seconds between inbox polls"],
            ["HOST", "127.0.0.1", "Server bind address"],
            ["PORT", "5050", "Server port"],
          ],
          [3000, 1860, 4500],
        ),
        spacer(),
        h2("6.1 Runtime Requirements"),
        bullet("Python 3.10+ \u2014 use the 64-bit (x64/AMD64) build. On Windows ARM64 devices, prefer x64 Python (runs under emulation) because the transitive `cryptography` dependency has no prebuilt Windows ARM64 wheel"),
        bullet("Microsoft Outlook desktop app must be running (COM automation source for inbox, calendar, and tasks)"),
        bullet("agency.exe (installed via GitHub Copilot CLI) for the Teams tile"),
        bullet("GitHub Copilot CLI for AI triage and skill tiles"),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 7. Security ──
        h1("7. Security Considerations"),
        bullet("**Local-only** \u2014 server binds to 127.0.0.1, not accessible from network"),
        bullet("**No stored credentials** \u2014 uses existing OS-level auth (COM, SSO)"),
        bullet("**No cloud dependencies** \u2014 all processing happens locally"),
        bullet("**No telemetry** \u2014 no data sent to external services beyond the integrated APIs"),
        bullet("**Triage data** \u2014 action log stored locally in triage_log.json (auto-managed rolling window)"),
        bullet("**Runtime artifact hygiene** \u2014 runtime-written files that can contain personal data or secrets (move_history.json, triage logs, inbox cache, and Teams OAuth token caches) are gitignored so they are never committed to source control"),
        spacer(),

        // ── 8. Non-Functional Requirements ──
        h1("8. Non-Functional Requirements"),
        makeTable(
          ["Requirement", "Target", "Implementation"],
          [
            ["Startup time", "<10 seconds to first paint", "Server starts, browser loads cached static assets"],
            ["Outlook refresh", "<2 seconds", "COM call in background thread"],
            ["Teams cache hit", "<100ms", "Server-side 30-second TTL cache"],
            ["Today generation", "<30 seconds", "Parallel AI via asyncio.gather()"],
            ["Memory footprint", "<200MB", "Single Python process + agency.exe"],
            ["Browser support", "Chromium-based (Edge/Chrome)", "Vanilla JS, no framework dependencies"],
          ],
          [2500, 2860, 4000],
        ),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 9. Project Structure ──
        h1("9. Project Structure"),
        makeTable(
          ["File/Directory", "Purpose"],
          [
            ["main.py", "FastAPI app, agent lifecycle, SSE, auto-port-cleanup"],
            ["config.py", "Settings from .env"],
            ["start-daily-hub.vbs", "Windows auto-start launcher"],
            ["start-loop.cmd", "Auto-restart loop for crash recovery"],
            ["agents/", "Outlook, Calendar, Tasks, Files, and Triage agents"],
            ["routers/", "FastAPI route handlers (outlook, teams, files, skills)"],
            ["static/", "Frontend: index.html, app.js, style.css"],
            ["docs/", "Architecture diagrams and documentation"],
          ],
          [3000, 6360],
        ),
        new Paragraph({ children: [new PageBreak()] }),

        // ── 10. Future Roadmap ──
        h1("10. Future Roadmap"),
        bullet("**Single-tab enforcement** \u2014 detect duplicate browser tabs to prevent API load doubling"),
        bullet("**Teams message search** \u2014 search across all chats from the dashboard"),
        bullet("**Email drafts** \u2014 save and manage draft replies"),
        bullet("**Calendar view** \u2014 visual calendar tile with day/week view"),
        bullet("**Plugin system** \u2014 extensible tile framework for custom integrations"),
        bullet("**Mobile responsive** \u2014 adapt layout for tablet/phone access"),
        bullet("**Offline mode** \u2014 cache last-known state for viewing when disconnected"),
        spacer(),
        new Paragraph({ children: [new PageBreak()] }),

        // ── Appendix A: API Reference ──
        h1("Appendix A: API Reference"),
        p("All endpoints are served locally from the FastAPI app on localhost:5050."),
        h2("A.1 Outlook"),
        makeTable(
          ["Method", "Path", "Description"],
          [
            ["GET", "/api/outlook/inbox", "List inbox messages (supports ?top= and ?skip=)"],
            ["GET", "/api/outlook/messages/{id}", "Get full message with body"],
            ["POST", "/api/outlook/send", "Send new email"],
            ["POST", "/api/outlook/messages/{id}/reply", "Reply to email"],
            ["POST", "/api/outlook/messages/{id}/read", "Mark as read"],
            ["POST", "/api/outlook/messages/{id}/move", "Move to folder"],
            ["POST", "/api/outlook/messages/{id}/meeting-respond", "Accept/decline/tentative meeting"],
            ["POST", "/api/outlook/messages/{id}/process-cancellation", "Process meeting cancellation"],
            ["DELETE", "/api/outlook/messages/{id}", "Delete email"],
            ["GET", "/api/outlook/folders", "List mail folders"],
            ["GET", "/api/outlook/today", "Daily command center (AI-powered; includes tasks)"],
            ["GET", "/api/outlook/appointment/{entry_id}", "Get meeting detail (body + Teams join link)"],
            ["GET", "/api/outlook/tasks", "List open Outlook / Microsoft To Do tasks"],
            ["POST", "/api/outlook/tasks", "Create a new task (quick-add)"],
            ["POST", "/api/outlook/tasks/{entry_id}/complete", "Mark a task complete"],
            ["GET", "/api/outlook/triage/suggestions", "Get AI triage suggestions"],
            ["POST", "/api/outlook/triage/dismiss/{id}", "Dismiss a suggestion with feedback"],
          ],
          [1400, 4560, 3400],
        ),
        spacer(),
        h2("A.2 Teams"),
        makeTable(
          ["Method", "Path", "Description"],
          [
            ["GET", "/api/teams/status", "Teams proxy connection status"],
            ["GET", "/api/teams/chats", "List recent chats with previews"],
            ["GET", "/api/teams/chats/{id}/messages", "Get messages for a chat"],
            ["POST", "/api/teams/chats/{id}/send", "Send message to existing chat"],
            ["POST", "/api/teams/send-to-user", "Send message to user by UPN"],
            ["POST", "/api/teams/compose", "AI-powered natural language compose"],
            ["POST", "/api/teams/send-direct", "Send composed message directly"],
            ["POST", "/api/teams/send-by-name", "Send message by display name"],
            ["GET", "/api/teams/contacts", "Get cached contacts list"],
          ],
          [1400, 4560, 3400],
        ),
        spacer(),
        h2("A.3 Skills"),
        makeTable(
          ["Method", "Path", "Description"],
          [
            ["GET", "/api/skills/list", "Discover installed Copilot CLI skills"],
            ["GET", "/api/skills/copilot-cli/sessions", "List recent local Copilot CLI sessions for resume"],
            ["POST", "/api/skills/copilot-cli", "Launch Copilot CLI (new or resume by session_id)"],
            ["POST", "/api/skills/launch", "Launch a specific skill with context"],
          ],
          [1400, 4560, 3400],
        ),
        spacer(),
        h2("A.4 Files"),
        makeTable(
          ["Method", "Path", "Description"],
          [
            ["GET", "/api/files/recent", "List recent corporate-OneDrive M365 documents"],
            ["POST", "/api/files/open", "Open a file with its default application"],
            ["POST", "/api/files/reveal", "Reveal a file in File Explorer"],
          ],
          [1400, 4560, 3400],
        ),
        spacer(),
        h2("A.5 Auth & System"),
        makeTable(
          ["Method", "Path", "Description"],
          [
            ["GET", "/auth/status", "Auth status (Outlook COM, Teams)"],
            ["GET", "/api/events", "SSE real-time update stream"],
            ["GET", "/api/agents/status", "Agent health and poll status"],
            ["GET", "/api/ai/stats", "AI triage usage statistics"],
          ],
          [1400, 4560, 3400],
        ),
        spacer(),
        p("This document is a living specification. As Daily Hub evolves, sections will be updated to reflect new capabilities and architectural changes.", { alignment: AlignmentType.CENTER }),
      ],
    },
  ],
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(OUTPUT, buffer);
  console.log(`Created ${OUTPUT} (${(buffer.length / 1024).toFixed(0)} KB)`);
});
