const pptxgen = require("pptxgenjs");
const fs = require("fs");

const path = require("path");

const OUTPUT = path.join(__dirname, "Agent-Hub-Pitch-Deck.pptx");

let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Joe Lurie";
pres.title = "Agent Hub — Personal Desktop Command Center";

// ── Color palette: Ocean Gradient ──
const C = {
  navy:    "1E2761",
  blue:    "0078D4",
  teal:    "1C7293",
  deep:    "065A82",
  white:   "FFFFFF",
  light:   "F0F4F8",
  muted:   "8899AA",
  dark:    "0D1B2A",
  accent:  "00B4D8",
  green:   "107C10",
  orange:  "E67700",
};

const FONT_H = "Arial Black";
const FONT_B = "Arial";

// helpers
const mkShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.18 });

// ═══════════════════════════════════════════════════
// SLIDE 1 — Title
// ═══════════════════════════════════════════════════
let s1 = pres.addSlide();
s1.background = { color: C.dark };
// Large title
s1.addText("Agent Hub", {
  x: 0.8, y: 1.0, w: 8.4, h: 1.5,
  fontSize: 54, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
});
// Tagline
s1.addText("Your Personal Desktop Command Center", {
  x: 0.8, y: 2.4, w: 8.4, h: 0.8,
  fontSize: 22, fontFace: FONT_B, color: C.accent, margin: 0,
});
// Subtitle
s1.addText("Outlook  •  Teams  •  CRM  •  AI Triage  •  Daily Briefing  •  Skills", {
  x: 0.8, y: 3.3, w: 8.4, h: 0.6,
  fontSize: 14, fontFace: FONT_B, color: C.muted, margin: 0,
});
// Author
s1.addText("Joe Lurie  |  UEM CxE  |  Microsoft  |  May 2026", {
  x: 0.8, y: 4.5, w: 8.4, h: 0.5,
  fontSize: 12, fontFace: FONT_B, color: C.muted, margin: 0,
});
// Accent bar
s1.addShape(pres.shapes.RECTANGLE, {
  x: 0.8, y: 2.2, w: 2.5, h: 0.06, fill: { color: C.accent },
});
s1.addNotes("Welcome everyone. Today I want to show you Agent Hub — a personal desktop command center I built to unify my daily workflow. It brings together Outlook, Teams, CRM, AI-powered email triage, and a daily briefing into one browser-based dashboard running locally on my machine. No cloud deployment, no Azure App Registration, just a FastAPI server on localhost.");

// ═══════════════════════════════════════════════════
// SLIDE 2 — The Problem
// ═══════════════════════════════════════════════════
let s2 = pres.addSlide();
s2.background = { color: C.light };
s2.addText("The Problem", {
  x: 0.8, y: 0.4, w: 8.4, h: 0.8,
  fontSize: 36, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// Pain point cards
const problems = [
  { icon: "📧", title: "Context Switching", desc: "Alt-Tab between Outlook, Teams, CRM, and browser 100+ times/day" },
  { icon: "⏱️", title: "Morning Ramp-Up", desc: "30+ minutes to review inbox, calendar, Teams, and CRM before being productive" },
  { icon: "🔕", title: "Missed Signals", desc: "Important emails buried under newsletters; urgent CRM requests lost in queues" },
  { icon: "🤖", title: "Repetitive Triage", desc: "Manually deciding delete/reply/file on hundreds of emails daily" },
];

problems.forEach((p, i) => {
  const col = i % 2;
  const row = Math.floor(i / 2);
  const x = 0.8 + col * 4.4;
  const y = 1.5 + row * 1.9;
  // Card bg
  s2.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 4.0, h: 1.6, fill: { color: C.white },
    shadow: mkShadow(),
  });
  // Left accent
  s2.addShape(pres.shapes.RECTANGLE, {
    x, y, w: 0.07, h: 1.6, fill: { color: C.blue },
  });
  // Icon
  s2.addText(p.icon, { x: x + 0.25, y: y + 0.15, w: 0.6, h: 0.6, fontSize: 28, margin: 0 });
  // Title
  s2.addText(p.title, {
    x: x + 0.25, y: y + 0.7, w: 3.5, h: 0.4,
    fontSize: 14, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
  });
  // Desc
  s2.addText(p.desc, {
    x: x + 0.25, y: y + 1.05, w: 3.5, h: 0.45,
    fontSize: 11, fontFace: FONT_B, color: "555555", margin: 0,
  });
});

s2.addNotes("Every day, I Alt-Tab between Outlook, Teams, CRM, and the browser over a hundred times. My morning routine is 30 minutes just to get oriented — checking inbox, reviewing calendar conflicts, scanning CRM requests. Important emails get buried under newsletters, and I do the same triage decisions on repeat. Agent Hub eliminates all of this.");

// ═══════════════════════════════════════════════════
// SLIDE 3 — The Solution
// ═══════════════════════════════════════════════════
let s3 = pres.addSlide();
s3.background = { color: C.white };
s3.addText("The Solution", {
  x: 0.8, y: 0.4, w: 8.4, h: 0.8,
  fontSize: 36, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// Left: key points
const solPoints = [
  "Unified tile-based dashboard in one browser tab",
  "AI-powered email triage that learns from your actions",
  "Natural language Teams compose with AI message generation",
  "Daily command center with parallel AI briefings",
  "Zero-config — no Azure App Registration needed",
  "Auto-starts on Windows login with crash recovery",
];
s3.addText(solPoints.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < solPoints.length - 1, fontSize: 13, fontFace: FONT_B, color: "333333" },
})), { x: 0.8, y: 1.4, w: 4.5, h: 3.5 });

// Right: screenshot placeholder
s3.addShape(pres.shapes.RECTANGLE, {
  x: 5.8, y: 1.2, w: 3.8, h: 3.8, fill: { color: C.light },
  line: { color: "CCCCCC", width: 1, dashType: "dash" },
});
s3.addText("[Screenshot: Agent Hub Dashboard]", {
  x: 5.8, y: 2.7, w: 3.8, h: 0.8,
  fontSize: 12, fontFace: FONT_B, color: C.muted, align: "center", valign: "middle", margin: 0,
});

s3.addNotes("Agent Hub is a single browser tab that shows everything — inbox, calendar, Teams, CRM, AI triage suggestions, and a daily briefing. It runs locally as a FastAPI server on port 5050. No cloud deployment, no App Registration. It auto-starts on Windows login and auto-restarts on crash. The AI learns from your triage decisions over time.");

// ═══════════════════════════════════════════════════
// SLIDE 4 — Dashboard Demo
// ═══════════════════════════════════════════════════
let s4 = pres.addSlide();
s4.background = { color: C.dark };
s4.addText("Dashboard Overview", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
});
// Full screenshot placeholder
s4.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 9.0, h: 4.0, fill: { color: "1A2A3A" },
  line: { color: C.teal, width: 1, dashType: "dash" },
});
s4.addText("[Screenshot: Full Agent Hub dashboard with all tiles visible]", {
  x: 0.5, y: 2.8, w: 9.0, h: 0.8,
  fontSize: 14, fontFace: FONT_B, color: C.muted, align: "center", valign: "middle", margin: 0,
});
s4.addNotes("Here's the full dashboard. You can see the tiles — Outlook inbox on the left with unread counts, Teams chat in the center, CRM request queue, and the Today command center. Each tile can be resized and repositioned via drag-and-drop. There are two workspaces: Dashboard for daily workflow, and Skills for launching Copilot CLI tools.");

// ═══════════════════════════════════════════════════
// SLIDE 5 — Key Features Deep Dive (Outlook + Teams)
// ═══════════════════════════════════════════════════
let s5 = pres.addSlide();
s5.background = { color: C.white };
s5.addText("Key Features", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// Outlook card
s5.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 4.3, h: 4.0, fill: { color: C.light }, shadow: mkShadow(),
});
s5.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 4.3, h: 0.07, fill: { color: C.blue },
});
s5.addText("📧  Outlook Inbox", {
  x: 0.7, y: 1.4, w: 3.9, h: 0.5,
  fontSize: 18, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});
const outlookFeats = [
  "Live inbox with 60-second polling",
  "Send, reply, delete, move emails",
  "Meeting accept/decline/tentative",
  "@mention detection with badges",
  "Auto-refresh on wake from sleep",
  "Deleted Items monitoring for modified meetings",
];
s5.addText(outlookFeats.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < outlookFeats.length - 1, fontSize: 11, fontFace: FONT_B, color: "444444" },
})), { x: 0.7, y: 2.0, w: 3.9, h: 3.0 });

// Teams card
s5.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.2, w: 4.3, h: 4.0, fill: { color: C.light }, shadow: mkShadow(),
});
s5.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.2, w: 4.3, h: 0.07, fill: { color: C.accent },
});
s5.addText("💬  Teams Chat", {
  x: 5.4, y: 1.4, w: 3.9, h: 0.5,
  fontSize: 18, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});
const teamsFeats = [
  "Live chat list with 15s polling + caching",
  "Click to open full message history",
  "📎 Attachment indicators (images, GIFs, files)",
  "AI compose: natural language → message",
  "Non-disruptive auto-sync (no flash)",
  "Agency auto-recovery & zombie cleanup",
];
s5.addText(teamsFeats.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < teamsFeats.length - 1, fontSize: 11, fontFace: FONT_B, color: "444444" },
})), { x: 5.4, y: 2.0, w: 3.9, h: 3.0 });

s5.addNotes("Let me walk through the two main communication tiles. Outlook gives you a live inbox with full email management — send, reply, delete, move, meeting responses. It auto-refreshes on wake and monitors Deleted Items for modified meeting requests that Outlook sometimes misplaces. Teams chat uses agency.exe as an MCP proxy. It caches chat lists server-side to prevent API overload, shows attachment indicators, and has AI-powered compose where you type a natural language intent and it drafts the message for you.");

// ═══════════════════════════════════════════════════
// SLIDE 6 — Key Features (AI Triage + Today)
// ═══════════════════════════════════════════════════
let s6 = pres.addSlide();
s6.background = { color: C.white };
s6.addText("AI-Powered Features", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// AI Triage card
s6.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 4.3, h: 4.0, fill: { color: C.light }, shadow: mkShadow(),
});
s6.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 4.3, h: 0.07, fill: { color: C.green },
});
s6.addText("🤖  AI Email Triage", {
  x: 0.7, y: 1.4, w: 3.9, h: 0.5,
  fontSize: 18, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});
const triageFeats = [
  "Copilot CLI analyzes email context",
  "Learns from your delete/move/reply actions",
  "Confidence levels: high / medium / low",
  "OOF detection → suggest alternate contact",
  "Feedback loop with dismissal reasons",
  "Rolling action log for continuous learning",
];
s6.addText(triageFeats.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < triageFeats.length - 1, fontSize: 11, fontFace: FONT_B, color: "444444" },
})), { x: 0.7, y: 2.0, w: 3.9, h: 3.0 });

// Today card
s6.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.2, w: 4.3, h: 4.0, fill: { color: C.light }, shadow: mkShadow(),
});
s6.addShape(pres.shapes.RECTANGLE, {
  x: 5.2, y: 1.2, w: 4.3, h: 0.07, fill: { color: C.orange },
});
s6.addText("📋  Today Command Center", {
  x: 5.4, y: 1.4, w: 3.9, h: 0.5,
  fontSize: 18, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});
const todayFeats = [
  "Parallel AI pipeline (5 tasks at once)",
  "Calendar conflict detection",
  "Action emails requiring response",
  "AI meeting prep (customer vs internal)",
  "Top 3 priorities with customer-first logic",
  "Weekend detection & Monday 3-day scan",
];
s6.addText(todayFeats.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < todayFeats.length - 1, fontSize: 11, fontFace: FONT_B, color: "444444" },
})), { x: 5.4, y: 2.0, w: 3.9, h: 3.0 });

s6.addNotes("The AI features are where Agent Hub really shines. Email Triage uses Copilot CLI to analyze incoming emails and suggest actions — delete, move, reply. It learns from your actual behavior via a rolling action log. If you always delete newsletters from a certain sender, it starts suggesting that automatically. The Today command center runs 5 AI tasks in parallel — calendar conflicts, action emails, meeting prep, follow-ups, and priorities — all generating in under 30 seconds.");

// ═══════════════════════════════════════════════════
// SLIDE 7 — Architecture
// ═══════════════════════════════════════════════════
let s7 = pres.addSlide();
s7.background = { color: C.dark };
s7.addText("Architecture", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.white, bold: true, margin: 0,
});

// Architecture diagram placeholder
s7.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 9.0, h: 3.5, fill: { color: "1A2A3A" },
  line: { color: C.teal, width: 1, dashType: "dash" },
});
s7.addText("[Screenshot: Architecture diagram from docs/architecture.excalidraw]", {
  x: 0.5, y: 2.5, w: 9.0, h: 0.8,
  fontSize: 14, fontFace: FONT_B, color: C.muted, align: "center", valign: "middle", margin: 0,
});

// Tech stack row at bottom
const techs = [
  { label: "FastAPI", color: C.green },
  { label: "Vanilla JS", color: C.blue },
  { label: "COM/pywin32", color: C.orange },
  { label: "agency.exe MCP", color: C.accent },
  { label: "Copilot CLI", color: "5C2D91" },
];
techs.forEach((t, i) => {
  const x = 0.5 + i * 1.9;
  s7.addShape(pres.shapes.RECTANGLE, {
    x, y: 4.85, w: 1.7, h: 0.45, fill: { color: t.color },
  });
  s7.addText(t.label, {
    x, y: 4.85, w: 1.7, h: 0.45,
    fontSize: 10, fontFace: FONT_B, color: C.white, align: "center", valign: "middle", bold: true, margin: 0,
  });
});

s7.addNotes("The architecture is a simple three-tier design. The browser talks to a FastAPI backend on localhost:5050. FastAPI routes requests to the appropriate backend — COM automation for Outlook, agency.exe MCP server for Teams, Azure CLI tokens for CRM, and Copilot CLI subprocesses for AI tasks. Everything runs locally. The Excalidraw diagram in the docs folder shows the full flow. Note the tech stack at the bottom — no heavy frameworks, just focused libraries.");

// ═══════════════════════════════════════════════════
// SLIDE 8 — Teams Compose Flow
// ═══════════════════════════════════════════════════
let s8 = pres.addSlide();
s8.background = { color: C.white };
s8.addText("Teams AI Compose Flow", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// Flow diagram placeholder
s8.addShape(pres.shapes.RECTANGLE, {
  x: 0.5, y: 1.2, w: 9.0, h: 3.0, fill: { color: C.light },
  line: { color: "CCCCCC", width: 1, dashType: "dash" },
});
s8.addText("[Screenshot: Teams compose flow from docs/teams-compose-flow.excalidraw]", {
  x: 0.5, y: 2.3, w: 9.0, h: 0.8,
  fontSize: 14, fontFace: FONT_B, color: C.muted, align: "center", valign: "middle", margin: 0,
});

// 3 path summary boxes
const paths = [
  { label: "Actionable", desc: ">5 words or action verb → AI composes message", color: C.green },
  { label: "Vague", desc: "≤5 words → prompts for more detail", color: C.orange },
  { label: "Parse Fail", desc: "Can't find recipient → UPN input modal", color: "CC3333" },
];
paths.forEach((p, i) => {
  const x = 0.5 + i * 3.2;
  s8.addShape(pres.shapes.RECTANGLE, {
    x, y: 4.4, w: 2.9, h: 0.9, fill: { color: p.color },
  });
  s8.addText([
    { text: p.label, options: { bold: true, fontSize: 13, color: C.white, breakLine: true } },
    { text: p.desc, options: { fontSize: 9, color: C.white } },
  ], { x, y: 4.4, w: 2.9, h: 0.9, align: "center", valign: "middle", margin: 0 });
});

s8.addNotes("Here's how Teams compose works. Users type natural language like 'send message to Dan about the project deadline.' The system parses the intent into three paths. If it's actionable — more than 5 words or starts with an action verb — Copilot CLI generates a professional message and shows a confirmation modal. If it's vague, like 'message Dan about project,' it prompts for more detail. If it can't parse the recipient name, it shows a UPN input for manual entry. The key insight is that short intents get a helpful prompt instead of a literal copy.");

// ═══════════════════════════════════════════════════
// SLIDE 9 — Technical Highlights
// ═══════════════════════════════════════════════════
let s9 = pres.addSlide();
s9.background = { color: C.light };
s9.addText("Technical Highlights", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

// Stats row
const stats = [
  { num: "<10s", label: "Startup" },
  { num: "30s", label: "Cache TTL" },
  { num: "<30s", label: "AI Briefing" },
  { num: "0", label: "App Registrations" },
];
stats.forEach((st, i) => {
  const x = 0.5 + i * 2.4;
  s9.addShape(pres.shapes.RECTANGLE, {
    x, y: 1.2, w: 2.1, h: 1.2, fill: { color: C.white }, shadow: mkShadow(),
  });
  s9.addText(st.num, {
    x, y: 1.25, w: 2.1, h: 0.7,
    fontSize: 32, fontFace: FONT_H, color: C.blue, align: "center", valign: "middle", bold: true, margin: 0,
  });
  s9.addText(st.label, {
    x, y: 1.95, w: 2.1, h: 0.4,
    fontSize: 11, fontFace: FONT_B, color: C.muted, align: "center", valign: "middle", margin: 0,
  });
});

// Technical details
const techDetails = [
  "Server-side caching prevents agency.exe overload from multi-tab polling",
  "Port-aware zombie cleanup via netstat — kills orphaned agency.exe processes",
  "Proactive recycling restarts agency.exe every 20 minutes to prevent degradation",
  "asyncio.Lock protects MCP initialization from concurrent requests",
  "SSE (Server-Sent Events) for real-time push updates to browser",
  "start-loop.cmd auto-restarts server on crash; VBS launches on Windows login",
  "GridStack tile layout with persistent positions in localStorage",
];
s9.addText(techDetails.map((t, i) => ({
  text: t,
  options: { bullet: true, breakLine: i < techDetails.length - 1, fontSize: 12, fontFace: FONT_B, color: "444444" },
})), { x: 0.8, y: 2.7, w: 8.4, h: 2.8 });

s9.addNotes("Some technical highlights worth calling out. Startup is under 10 seconds. The Teams chat cache has a 30-second TTL to prevent API hammering. The daily AI briefing generates in under 30 seconds because all 5 AI tasks run in parallel. And there are zero Azure App Registrations required — everything uses existing local auth. The zombie cleanup is interesting — we use netstat to find any process listening on the agency port and kill it, which handles orphaned processes from prior server instances.");

// ═══════════════════════════════════════════════════
// SLIDE 10 — Future Roadmap
// ═══════════════════════════════════════════════════
let s10 = pres.addSlide();
s10.background = { color: C.white };
s10.addText("Future Roadmap", {
  x: 0.8, y: 0.3, w: 8.4, h: 0.7,
  fontSize: 32, fontFace: FONT_H, color: C.navy, bold: true, margin: 0,
});

const roadmap = [
  { phase: "Near-term", items: ["Single-tab enforcement", "Teams message search", "Email draft management"], color: C.blue },
  { phase: "Mid-term", items: ["Visual calendar tile", "Plugin system for custom tiles", "Enhanced triage ML model"], color: C.teal },
  { phase: "Long-term", items: ["Mobile responsive layout", "Offline mode with local cache", "Multi-person deployment"], color: C.deep },
];
roadmap.forEach((r, i) => {
  const y = 1.3 + i * 1.4;
  // Phase label
  s10.addShape(pres.shapes.RECTANGLE, {
    x: 0.5, y, w: 2.0, h: 1.1, fill: { color: r.color },
  });
  s10.addText(r.phase, {
    x: 0.5, y, w: 2.0, h: 1.1,
    fontSize: 16, fontFace: FONT_H, color: C.white, align: "center", valign: "middle", bold: true, margin: 0,
  });
  // Items
  s10.addText(r.items.map((t, j) => ({
    text: t,
    options: { bullet: true, breakLine: j < r.items.length - 1, fontSize: 13, fontFace: FONT_B, color: "444444" },
  })), { x: 2.8, y, w: 6.7, h: 1.1, valign: "middle" });
});

s10.addNotes("Looking ahead, near-term priorities include single-tab enforcement to prevent duplicate API calls, Teams message search, and email draft management. Mid-term, I want to add a visual calendar tile, a plugin system so others can create custom tiles, and an enhanced ML model for triage. Long-term vision includes mobile responsive layout, offline mode, and the ability to deploy this for a team rather than just one person.");

// ═══════════════════════════════════════════════════
// SLIDE 11 — Closing / Q&A
// ═══════════════════════════════════════════════════
let s11 = pres.addSlide();
s11.background = { color: C.dark };

s11.addText("Agent Hub", {
  x: 0.8, y: 1.5, w: 8.4, h: 1.2,
  fontSize: 48, fontFace: FONT_H, color: C.white, bold: true, align: "center", margin: 0,
});
s11.addShape(pres.shapes.RECTANGLE, {
  x: 4.0, y: 2.7, w: 2.0, h: 0.06, fill: { color: C.accent },
});
s11.addText("Questions & Demo", {
  x: 0.8, y: 2.9, w: 8.4, h: 0.8,
  fontSize: 24, fontFace: FONT_B, color: C.accent, align: "center", margin: 0,
});
s11.addText("localhost:5050  |  github.com/jolurie_microsoft/agent-hub", {
  x: 0.8, y: 4.2, w: 8.4, h: 0.5,
  fontSize: 12, fontFace: FONT_B, color: C.muted, align: "center", margin: 0,
});

s11.addNotes("Thank you! I'd love to do a live demo if there's interest. Agent Hub is running right now on my machine at localhost:5050. Happy to take any questions about the architecture, the AI integration, or how any of the features work. If you're interested in trying it yourself, the repo is on GitHub.");

// ── Write file ──
pres.writeFile({ fileName: OUTPUT }).then(() => {
  const size = fs.statSync(OUTPUT).size;
  console.log(`Created ${OUTPUT} (${(size / 1024).toFixed(0)} KB)`);
});
