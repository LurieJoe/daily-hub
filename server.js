const http = require("http");
const fs = require("fs");
const fsp = require("fs/promises");
const path = require("path");
const os = require("os");
const { execFile, spawn, spawnSync } = require("child_process");

const ROOT = __dirname;
const PUBLIC_DIR = path.join(ROOT, "public");
const DATA_DIR = process.env.DAILY_HUB_DATA_DIR || path.join(os.homedir(), "DailyHub", "data");
const CONFIG_PATH = path.join(ROOT, "config.json");
const FILE_PREFS_PATH = path.join(DATA_DIR, "file-prefs.json");
const SHORTCUTS_PATH = path.join(DATA_DIR, "shortcuts.json");
const NOTES_PATH = path.join(DATA_DIR, "notes.json");
const PEOPLE_PATH = path.join(DATA_DIR, "people.json");
const TASKS_PATH = path.join(DATA_DIR, "tasks.json");
const CHANNELS_PATH = path.join(DATA_DIR, "followed-channels.json");
const TEAMS_PREFS_PATH = path.join(DATA_DIR, "teams-prefs.json");
const EMAIL_FEEDBACK_PATH = path.join(DATA_DIR, "email-feedback.json");
const MOVED_MESSAGES_PATH = path.join(DATA_DIR, "moved-messages.json");
const TRUST_DATA_FILES = [
  { key: "config", file: CONFIG_PATH, label: "Daily Hub config", sensitivity: "Polling settings and optional AI signatures", source: "config.json" },
  { key: "people", file: PEOPLE_PATH, label: "People contacts", sensitivity: "EUPII", source: "Local data/people.json" },
  { key: "shortcuts", file: SHORTCUTS_PATH, label: "Shortcuts", sensitivity: "May include URLs/file paths", source: "Local data/shortcuts.json" },
  { key: "notes", file: NOTES_PATH, label: "Scratchpad notes", sensitivity: "User-entered notes", source: "Local data/notes.json" },
  { key: "tasks", file: TASKS_PATH, label: "Tasks", sensitivity: "User-entered tasks", source: "Local data/tasks.json" },
  { key: "followedChannels", file: CHANNELS_PATH, label: "Followed Teams channels", sensitivity: "Team/channel identifiers", source: "Local data/followed-channels.json" },
  { key: "teamsPrefs", file: TEAMS_PREFS_PATH, label: "Teams preferences", sensitivity: "Pinned chat identifiers", source: "Local data/teams-prefs.json" },
  { key: "filePrefs", file: FILE_PREFS_PATH, label: "Recent Files preferences", sensitivity: "Hidden/pinned file paths or URLs", source: "Local data/file-prefs.json" },
  { key: "emailFeedback", file: EMAIL_FEEDBACK_PATH, label: "AI email feedback", sensitivity: "Email subjects and correction reasons", source: "Local data/email-feedback.json" },
  { key: "movedMessages", file: MOVED_MESSAGES_PATH, label: "Moved Outlook messages", sensitivity: "Message IDs and destination folder paths", source: "Local data/moved-messages.json" }
];
const WORKIQ = path.join(os.homedir(), ".scout", "bin", "workiq.cmd");
const AGENCY_URL = "http://127.0.0.1:9100/";
const AGENCY_EXE = path.join(process.env.APPDATA || "", "agency", "CurrentVersion", "agency.exe");
const WORKIQ_RUNNER = "C:\\Program Files (x86)\\Microsoft Scout\\node-runner.exe";
const WORKIQ_NODE = "C:\\Program Files (x86)\\Microsoft Scout\\resources\\node\\node.exe";
const WORKIQ_WRAPPER = path.join(os.homedir(), ".scout", "bin", "workiq-wrapper.cjs");
const WORKIQ_EXE = "C:\\Program Files (x86)\\Microsoft Scout\\resources\\app.asar.unpacked\\node_modules\\@microsoft\\workiq\\bin\\win-arm64\\workiq.exe";
const DEFAULT_CONFIG = {
  host: "localhost",
  port: 5050,
  polling: {
    outlookMs: 60_000,
    teamsMs: 60_000,
    todayMs: 300_000,
    peopleMs: 300_000,
    filesMs: 300_000,
    skillsMs: 300_000
  },
  automation: {
    outlook: "suggest",
    teams: "suggest",
    outlookSignature: "",
    teamsSignature: "",
    allowAutoSend: false
  }
};

async function readJsonFile(file, fallback) {
  try {
    return JSON.parse(await fsp.readFile(file, "utf8"));
  } catch {
    return fallback;
  }
}

async function fileSummary(entry) {
  try {
    const stat = await fsp.stat(entry.file);
    const rows = await readJsonFile(entry.file, []);
    return {
      ...entry,
      exists: true,
      sizeBytes: stat.size,
      count: Array.isArray(rows) ? rows.length : Object.keys(rows || {}).length
    };
  } catch {
    return { ...entry, exists: false, sizeBytes: 0, count: 0 };
  }
}

async function trustInventory() {
  const localFiles = await Promise.all(TRUST_DATA_FILES.map(fileSummary));
  return {
    summary: "Daily Hub is local-first but intentionally displays Microsoft 365 work data. Treat Outlook, Teams, People, Recent Files, Today, and AI feedback as sensitive.",
    dataSurfaces: [
      { area: "Outlook", data: "Subjects, senders, previews, bodies on open, meeting requests", storage: "Fetched live; AI feedback may store subject/reason locally", risk: "EUPII and business-sensitive content" },
      { area: "Teams", data: "Chat/channel names, senders, message text, followed channels", storage: "Fetched live; followed channel and pinned chat IDs stored locally", risk: "EUPII and business-sensitive content" },
      { area: "Dashboard & Skills layout", data: "Named dashboard layouts, tile positions/sizes, added skill tiles, skill tile display names/descriptions, selected theme/view/privacy mode", storage: "Browser localStorage", risk: "May reveal work habits, preferred skills, local UI configuration" },
      { area: "People", data: "Names and email addresses", storage: "data/people.json", risk: "EUPII" },
      { area: "Recent Files", data: "File names, local paths, shared document URLs", storage: "Pinned/hidden preferences stored locally", risk: "Business-sensitive metadata" },
      { area: "Today", data: "Calendar titles, OOF/vacation entries, meeting times, meeting reminder snooze/dismiss state, local tasks", storage: "Tasks stored locally; reminders stored in browser localStorage; calendar fetched live", risk: "Schedule/location/availability sensitivity" },
      { area: "AI", data: "Prompts may include email/chat/thread/meeting context and recent shared resource signals", storage: "Email teaching feedback stored locally; AI signatures stored in config.json", risk: "Sensitive content in prompts" },
      { area: "Move/triage state", data: "Recently used Outlook move folders and locally suppressed moved message IDs", storage: "Recent move folders in browser localStorage; moved message IDs in data/moved-messages.json", risk: "May reveal customer/project folder names and message routing" }
    ],
    localFiles,
    gitProtection: {
      ignored: [".env", ".token_cache.json", ".teams_token_cache.json", "data/*", "*.log"],
      note: "Runtime data and tokens should stay local and out of Git."
    }
  };
}

function shortcutIcon(target) {
  const value = String(target || "").toLowerCase();
  if (/^https?:\/\//.test(value)) return "🔗";
  const ext = path.extname(value);
  if (ext === ".exe" || ext === ".lnk" || ext === ".cmd" || ext === ".bat") return "🚀";
  if (ext === ".doc" || ext === ".docx") return "📝";
  if (ext === ".xls" || ext === ".xlsx" || ext === ".xlsm") return "📊";
  if (ext === ".ppt" || ext === ".pptx") return "📽️";
  return "📁";
}

async function resolveShortcutTarget(target) {
  const value = String(target || "").trim();
  if (!value || /^https?:\/\//i.test(value) || /^[a-zA-Z]:\\/.test(value)) return value;
  return new Promise(resolve => {
    const child = spawn("where.exe", [value], { windowsHide: true });
    let stdout = "";
    child.stdout.on("data", chunk => { stdout += chunk; });
    child.on("exit", code => {
      const found = stdout.split(/\r?\n/).map(line => line.trim()).find(Boolean);
      resolve(code === 0 && found ? found : value);
    });
    child.on("error", () => resolve(value));
  });
}

async function shortcutIconData(target) {
  const value = String(target || "");
  if (!/^[a-zA-Z]:\\/.test(value)) return "";
  const script = [
    "$ErrorActionPreference='Stop'",
    "Add-Type -AssemblyName System.Drawing | Out-Null",
    "$path=$env:DAILY_HUB_ICON_PATH",
    "if ($path -like '*.lnk') { $sh=New-Object -ComObject WScript.Shell; $target=$sh.CreateShortcut($path).TargetPath; if ($target) { $path=$target } }",
    "$ico=[System.Drawing.Icon]::ExtractAssociatedIcon($path)",
    "$bmp=$ico.ToBitmap()",
    "$ms=New-Object System.IO.MemoryStream",
    "$bmp.Save($ms,[System.Drawing.Imaging.ImageFormat]::Png)",
    "[Console]::Out.Write([Convert]::ToBase64String($ms.ToArray()))"
  ].join("; ");
  return new Promise(resolve => {
    const child = spawn("powershell.exe", ["-NoProfile", "-WindowStyle", "Hidden", "-Command", script], {
      env: { ...process.env, DAILY_HUB_ICON_PATH: value },
      windowsHide: true
    });
    let stdout = "";
    child.stdout.on("data", chunk => { stdout += chunk; });
    child.on("exit", code => resolve(code === 0 && stdout.trim() ? `data:image/png;base64,${stdout.trim()}` : ""));
    child.on("error", () => resolve(""));
  });
}

async function writeJsonFile(file, value) {
  await fsp.mkdir(path.dirname(file), { recursive: true });
  await fsp.writeFile(file, JSON.stringify(value, null, 2));
}

async function getFilePrefs() {
  const prefs = await readJsonFile(FILE_PREFS_PATH, { hidden: [], pinned: [] });
  return {
    hidden: Array.isArray(prefs.hidden) ? prefs.hidden : [],
    pinned: Array.isArray(prefs.pinned) ? prefs.pinned : []
  };
}

function findCopilotExe() {
  const localAppData = process.env.LOCALAPPDATA || "";
  const winget = path.join(localAppData, "Microsoft", "WinGet", "Packages");
  try {
    const packages = fs.readdirSync(winget)
      .filter(name => name.startsWith("GitHub.Copilot_"))
      .sort();
    for (const name of packages) {
      const candidate = path.join(winget, name, "copilot.exe");
      if (fs.existsSync(candidate)) return candidate;
    }
  } catch {
    // fall through to PATH lookup
  }
  return "copilot.exe";
}

const COPILOT_EXE = findCopilotExe();

const state = {
  clients: new Set(),
  cache: {
    outlook: { data: [], error: null, updatedAt: null, fingerprint: "" },
    teams: { data: [], error: null, updatedAt: null, fingerprint: "" },
    today: { data: {}, error: null, updatedAt: null, fingerprint: "" },
    people: { data: [], error: null, updatedAt: null, fingerprint: "" },
    files: { data: [], error: null, updatedAt: null, fingerprint: "" },
    skills: { data: [], error: null, updatedAt: null, fingerprint: "" }
  },
  folderIndex: { data: [], builtAt: 0, building: null },
  refreshInFlight: new Set(),
  timers: []
};

function loadConfig() {
  try {
    const config = JSON.parse(fs.readFileSync(CONFIG_PATH, "utf8"));
    return merge(DEFAULT_CONFIG, config);
  } catch {
    return DEFAULT_CONFIG;
  }
}

function merge(base, override) {
  const out = { ...base };
  for (const [key, value] of Object.entries(override || {})) {
    out[key] = value && typeof value === "object" && !Array.isArray(value)
      ? merge(base[key] || {}, value)
      : value;
  }
  return out;
}

let config = loadConfig();

function startupTrustGuard() {
  const risky = [".env", ".token_cache.json", ".teams_token_cache.json", ".teams_app_id.json"];
  const present = risky.filter(name => fs.existsSync(path.join(ROOT, name)));
  if (present.length) {
    console.warn(`[trust] Local-only sensitive files present and must not be committed: ${present.join(", ")}`);
  }
  const gitignore = path.join(ROOT, ".gitignore");
  if (fs.existsSync(gitignore)) {
    const text = fs.readFileSync(gitignore, "utf8");
    for (const required of [".env", "data/*", "*.log", ".token_cache.json"]) {
      if (!text.includes(required)) console.warn(`[trust] .gitignore missing recommended pattern: ${required}`);
    }
  }
}

function sendJson(res, status, value) {
  const body = JSON.stringify(value);
  res.writeHead(status, {
    "content-type": "application/json; charset=utf-8",
    "cache-control": "no-store"
  });
  res.end(body);
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    let body = "";
    req.on("data", chunk => {
      body += chunk;
      if (body.length > 2_000_000) reject(new Error("Request body too large"));
    });
    req.on("end", () => {
      if (!body) return resolve({});
      try {
        resolve(JSON.parse(body));
      } catch (error) {
        reject(error);
      }
    });
    req.on("error", reject);
  });
}

function extractJson(text) {
  const start = text.indexOf("{");
  const end = text.lastIndexOf("}");
  if (start < 0 || end < start) {
    throw new Error(text.trim() || "WorkIQ returned no JSON");
  }
  return JSON.parse(text.slice(start, end + 1));
}

function isWorkIqEulaMessage(value = "") {
  return /accept the End User License|workiq accept-eula|github\.com\/microsoft\/work-iq/i.test(String(value || ""));
}

function workiqRaw(args, options = {}) {
  return new Promise((resolve, reject) => {
    const runner = fs.existsSync(WORKIQ_EXE)
      ? runHiddenConsole(WORKIQ_EXE, args, options)
      : runHiddenCommandLine(`call ${WORKIQ} ${args.map(cmdQuote).join(" ")}`, options);
    runner.then(({ stdout, stderr }) => {
      const output = (stderr || stdout || "").trim();
      if (!stdout && stderr) {
        reject(new Error(stderr.trim()));
        return;
      }
      if (isWorkIqEulaMessage(output)) {
        reject(new Error(output));
        return;
      }
      resolve(stdout);
    }).catch(error => reject(error));
  });
}

async function workiq(args, options = {}) {
  try {
    return await workiqRaw(args, options);
  } catch (error) {
    if (!options.skipEulaRetry && isWorkIqEulaMessage(error.message)) {
      await ensureWorkIqEulaAccepted();
      return workiqRaw(args, { ...options, skipEulaRetry: true });
    }
    throw error;
  }
}

function workiqAskRaw(prompt, options = {}) {
  return new Promise((resolve, reject) => {
    if (!fs.existsSync(WORKIQ_RUNNER) || !fs.existsSync(WORKIQ_NODE) || !fs.existsSync(WORKIQ_WRAPPER) || !fs.existsSync(WORKIQ_EXE)) {
      reject(new Error("WorkIQ direct wrapper is not available"));
      return;
    }
    const child = spawn(WORKIQ_RUNNER, [WORKIQ_NODE, WORKIQ_WRAPPER, WORKIQ_EXE, "ask"], {
      windowsHide: true,
      stdio: ["pipe", "pipe", "pipe"]
    });
    let stdout = "";
    let stderr = "";
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error("WorkIQ ask timed out"));
    }, options.timeout || 120_000);
    child.stdout.on("data", chunk => { stdout += chunk; });
    child.stderr.on("data", chunk => { stderr += chunk; });
    child.on("error", error => {
      clearTimeout(timer);
      reject(error);
    });
    child.on("close", code => {
      clearTimeout(timer);
      const output = (stderr || stdout || "").trim();
      if (isWorkIqEulaMessage(output)) {
        reject(new Error(output));
      } else if (code === 0) {
        resolve(stdout);
      } else {
        reject(new Error(output || `WorkIQ ask exited ${code}`));
      }
    });
    child.stdin.write(String(prompt || "") + "\n");
    child.stdin.end();
  });
}

async function workiqAsk(prompt, options = {}) {
  try {
    return await workiqAskRaw(prompt, options);
  } catch (error) {
    if (!options.skipEulaRetry && isWorkIqEulaMessage(error.message)) {
      await ensureWorkIqEulaAccepted();
      return workiqAskRaw(prompt, { ...options, skipEulaRetry: true });
    }
    throw error;
  }
}

function cmdQuote(value) {
  return `"${String(value).replaceAll('"', '""')}"`;
}

function vbsQuote(value) {
  return `"${String(value).replaceAll('"', '""')}"`;
}

function runHiddenConsole(command, args = [], options = {}) {
  return runHiddenCommandLine([command, ...args].map(cmdQuote).join(" "), options);
}

function runHiddenCommandLine(commandLine, options = {}) {
  const tempRoot = path.join(DATA_DIR, "tmp");
  fs.mkdirSync(tempRoot, { recursive: true });
  const id = `hidden-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  const scriptPath = path.join(tempRoot, `${id}.vbs`);
  const stdoutPath = path.join(tempRoot, `${id}.out`);
  const stderrPath = path.join(tempRoot, `${id}.err`);
  const exitPath = path.join(tempRoot, `${id}.exit`);
  const fullCommand = `%ComSpec% /d /s /c "chcp 65001 >nul & ${commandLine} > ${cmdQuote(stdoutPath)} 2> ${cmdQuote(stderrPath)}"`;
  const script = [
    "Set shell = CreateObject(\"WScript.Shell\")",
    `code = shell.Run(${vbsQuote(fullCommand)}, 0, True)`,
    "Set fso = CreateObject(\"Scripting.FileSystemObject\")",
    `Set file = fso.CreateTextFile(${vbsQuote(exitPath)}, True)`,
    "file.Write CStr(code)",
    "file.Close",
    "WScript.Quit code"
  ].join("\r\n");
  fs.writeFileSync(scriptPath, script, "utf8");
  return new Promise((resolve, reject) => {
    execFile("wscript.exe", [scriptPath], {
      windowsHide: true,
      timeout: options.timeout || 60_000,
      maxBuffer: options.maxBuffer || 8 * 1024 * 1024
    }, error => {
      const stdout = readTempText(stdoutPath);
      const stderr = readTempText(stderrPath);
      cleanupTempFiles(scriptPath, stdoutPath, stderrPath, exitPath);
      if (error) {
        reject(new Error((stderr || stdout || error.message).trim()));
        return;
      }
      resolve({ stdout, stderr });
    });
  });
}

function runHiddenDetached(command, args = [], cwd = ROOT) {
  const tempRoot = path.join(DATA_DIR, "tmp");
  fs.mkdirSync(tempRoot, { recursive: true });
  const scriptPath = path.join(tempRoot, `detached-${Date.now()}-${Math.random().toString(16).slice(2)}.vbs`);
  const script = [
    "Set shell = CreateObject(\"WScript.Shell\")",
    `shell.CurrentDirectory = ${vbsQuote(cwd)}`,
    `shell.Run ${vbsQuote([command, ...args].map(cmdQuote).join(" "))}, 0, False`
  ].join("\r\n");
  fs.writeFileSync(scriptPath, script, "utf8");
  const child = spawn("wscript.exe", [scriptPath], {
    detached: true,
    stdio: "ignore",
    windowsHide: true
  });
  child.unref();
  setTimeout(() => cleanupTempFiles(scriptPath), 10_000).unref();
}

function readTempText(file) {
  try {
    return fs.readFileSync(file, "utf8");
  } catch {
    return "";
  }
}

function cleanupTempFiles(...files) {
  for (const file of files) {
    try {
      fs.rmSync(file, { force: true });
    } catch {
      // temporary diagnostics cleanup is best-effort
    }
  }
}

function cleanAiText(value) {
  return String(value || "")
    .replace(/\x1B\[[0-?]*[ -/]*[@-~]/g, "")
    .replace(/^["'“”]+|["'“”]+$/g, "")
    .trim();
}

function rewriteFallback(text) {
  const trimmed = String(text || "").trim();
  if (!trimmed) return "";
  return trimmed
    .replace(/\bhey\s+([a-z])/i, (_, first) => `Hey ${first.toUpperCase()}`)
    .replace(/\bjoe\b/i, "Joe")
    .replace(/\s+/g, " ")
    .replace(/\?*$/, "?");
}

function polishCasualGreeting(text) {
  return String(text || "").replace(/^(Hey|Hi|Hello)\s+([A-Z][A-Za-z]+)\s+(?=(how|hope|just|wanted|checking)\b)/, "$1 $2, ");
}

function looksLikeRewriteFailure(text) {
  return /please paste|send me the|provide the|i'?ll rewrite|i can rewrite/i.test(text);
}

async function workiqJson(args, options) {
  return extractJson(await workiq(args, options));
}

async function ensureWorkIqEulaAccepted() {
  try {
    await workiqRaw(["accept-eula"], { timeout: 30_000, skipEulaRetry: true });
  } catch (error) {
    console.warn(`[workiq] EULA preflight failed: ${error.message}`);
  }
}

function graphId(id) {
  return encodeURIComponent(id);
}

function normalizeMessage(message) {
  const from = message.from?.emailAddress || {};
  const odataType = message["@odata.type"] || "";
  const subject = message.subject || "(no subject)";
  const looksCanceled = /^canceled:/i.test(subject);
  const looksMeeting = odataType.includes("eventMessageRequest") || message.meetingMessageType === "meetingRequest";
  return applyMessageSignals({
    id: message.id,
    subject,
    odataType,
    meetingMessageType: message.meetingMessageType || "",
    meetingRequestType: message.meetingRequestType || "",
    isMeetingRequest: looksMeeting,
    isMeetingCancellation: looksCanceled || (odataType.includes("eventMessage") && /cancel/i.test(subject || message.meetingMessageType || "")),
    startDateTime: message.startDateTime || null,
    endDateTime: message.endDateTime || null,
    meetingTimeText: message.meetingTimeText || "",
    isAllDay: Boolean(message.isAllDay),
    from: {
      name: from.name || from.address || "Unknown",
      address: from.address || ""
    },
    receivedDateTime: message.receivedDateTime,
    preview: message.bodyPreview || "",
    isRead: Boolean(message.isRead),
    importance: message.importance || "normal",
    conversationId: message.conversationId || "",
    webLink: message.webLink || "",
    sourceFolder: message.sourceFolder || "inbox",
    isDeletedMeetingUpdate: Boolean(message.isDeletedMeetingUpdate)
  }, message);
}

function applyMessageSignals(normalized, raw = {}) {
  const text = `${normalized.preview || ""} ${raw.bodyPreview || ""} ${stripHtmlServer(raw.body?.content || "")}`.toLowerCase();
  const fromAddress = normalized.from?.address || raw.from?.emailAddress?.address || "";
  const isExternal = isExternalAddress(fromAddress);
  const isMentioned = Boolean(normalized.isMentioned) || mentionsMe(text, raw);
  return {
    ...normalized,
    isExternal,
    isMentioned,
    isCustomer: isExternal && !isMarketingEmail({ ...normalized, preview: text })
  };
}

function isExternalAddress(address = "") {
  const value = String(address || "").toLowerCase();
  return Boolean(value && !value.endsWith("@microsoft.com"));
}

function mentionsMe(text, raw = {}) {
  const value = String(text || "").toLowerCase();
  if (/@\s*joe\s+lurie/.test(value)) return true;
  return false;
}

async function fetchOutlook() {
  const [inboxData, deletedUpdates] = await Promise.all([
    workiqJson([
      "fetch",
      "--urls",
      "/me/mailFolders/inbox/messages?$top=25&$orderby=receivedDateTime desc"
    ]),
    fetchDeletedMeetingUpdates().catch(() => [])
  ]);
  const inboxMessages = (inboxData.value || []).map(message => normalizeMessage({ ...message, sourceFolder: "inbox" }));
  const byId = new Map([...deletedUpdates, ...inboxMessages].map(message => [message.id, message]));
  const movedIds = new Set((await getMovedMessages()).map(item => item.id));
  const merged = [...byId.values()]
    .filter(message => !movedIds.has(message.id))
    .sort((a, b) => new Date(b.receivedDateTime || 0) - new Date(a.receivedDateTime || 0));
  return enrichOutlookMessageSignals(await enrichOutlookMeetingDetails(merged));
}

async function enrichOutlookMessageSignals(messages) {
  const enriched = [...messages];
  await Promise.allSettled(enriched.slice(0, 12).map(async message => {
    const detail = await fetchMessage(message.id);
    Object.assign(message, {
      isMentioned: detail.isMentioned,
      isExternal: detail.isExternal,
      isCustomer: detail.isCustomer,
      preview: message.preview || detail.preview,
      toRecipients: detail.toRecipients || [],
      ccRecipients: detail.ccRecipients || []
    });
  }));
  return enriched.map(message => applyMessageSignals(message));
}

async function fetchDeletedMeetingUpdates() {
  const data = await workiqJson([
    "fetch",
    "--urls",
    "/me/mailFolders/deleteditems/messages?$top=30&$orderby=receivedDateTime desc"
  ]);
  const candidates = (data.value || [])
    .filter(message => !message.isRead && String(message["@odata.type"] || "").includes("eventMessageRequest"))
    .slice(0, 8);
  const detailed = await Promise.allSettled(candidates.map(async message => {
    const detail = await fetchMessage(message.id);
    return {
      ...detail,
      sourceFolder: "deleteditems",
      isDeletedMeetingUpdate: isMeetingUpdateMessage(detail)
    };
  }));
  return detailed
    .filter(result => result.status === "fulfilled" && result.value.isDeletedMeetingUpdate)
    .map(result => result.value);
}

function isMeetingUpdateMessage(message) {
  const type = String(message.meetingRequestType || "").toLowerCase();
  return type.includes("update") || Boolean(message.previousStartDateTime || message.previousEndDateTime || message.previousLocation);
}

async function enrichOutlookMeetingDetails(messages) {
  const enriched = [...messages];
  const targets = enriched.filter(message =>
    (message.isMeetingRequest || message.isMeetingCancellation) && !message.startDateTime && !message.meetingTimeText
  ).slice(0, 10);
  await Promise.allSettled(targets.map(async message => {
    const detail = await fetchMessage(message.id);
    Object.assign(message, {
      startDateTime: detail.startDateTime || message.startDateTime,
      endDateTime: detail.endDateTime || message.endDateTime,
      isAllDay: detail.isAllDay || message.isAllDay,
      meetingTimeText: detail.meetingTimeText || message.meetingTimeText,
      meetingMessageType: detail.meetingMessageType || message.meetingMessageType,
      meetingRequestType: detail.meetingRequestType || message.meetingRequestType
    });
  }));
  return enriched;
}

async function resolveEventForMeetingMessage(messageId) {
  const message = await fetchMessage(messageId);
  const start = message.startDateTime?.dateTime;
  if (!start) throw new Error("Could not resolve meeting time from request");
  const startDate = new Date(graphDate(message.startDateTime).getTime() - 24 * 60 * 60 * 1000);
  const endDate = new Date((graphDate(message.endDateTime)?.getTime() || graphDate(message.startDateTime).getTime()) + 24 * 60 * 60 * 1000);
  const day = date => date.toISOString().slice(0, 10);
  const data = await workiqJson([
    "fetch",
    "--urls",
    `/me/calendarView?startDateTime=${day(startDate)}T00:00:00&endDateTime=${day(endDate)}T23:59:59&$top=100`
  ]);
  const msgStart = graphDate(message.startDateTime)?.getTime();
  const msgEnd = graphDate(message.endDateTime)?.getTime() || msgStart;
  const normalizedSubject = normalizeMeetingSubject(message.subject);
  const match = (data.value || []).find(event => {
    const eventSubject = normalizeMeetingSubject(event.subject);
    const sameSubject = eventSubject === normalizedSubject || eventSubject.includes(normalizedSubject) || normalizedSubject.includes(eventSubject);
    const eventStart = graphDate(event.start)?.getTime() || 0;
    const eventEnd = graphDate(event.end)?.getTime() || eventStart;
    const sameStart = Math.abs(eventStart - (msgStart || 0)) < 5 * 60_000;
    const overlaps = msgStart < eventEnd && msgEnd > eventStart;
    return sameSubject && (sameStart || overlaps);
  });
  if (!match?.id) throw new Error("Could not find matching calendar event");
  return { event: match, message };
}

function normalizeMeetingSubject(subject = "") {
  return String(subject)
    .replace(/^(fw|fwd|re|accepted|tentative|declined|canceled):\s*/ig, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

async function respondToMeetingMessage(messageId, response, sendResponse, comment = "") {
  const actionMap = { accept: "accept", tentative: "tentativelyAccept", decline: "decline" };
  const action = actionMap[response];
  if (!action) throw new Error("Invalid meeting response");
  const { event, message } = await resolveEventForMeetingMessage(messageId);
  const responseBody = Boolean(sendResponse)
    ? { sendResponse: true, comment: comment || "" }
    : { sendResponse: false };
  try {
    await workiq([
      "do-action",
      "--url",
      `/me/events/${graphId(event.id)}/${action}`,
      "--body",
      JSON.stringify(responseBody)
    ]);
  } catch (error) {
    if (!/405|Method Not Allowed|ErrorInvalidParameter|SendResponse.*true|sendResponse.*true/i.test(error.message)) throw error;
    await respondToMeetingViaOutlookCom(message, response, sendResponse, comment);
  }
  await removeMessageFromInbox(messageId).catch(() => updateMessage(messageId, { isRead: true }));
  setTimeout(() => {
    refreshCache("today", fetchTodaySummary).catch(() => {});
    refreshCache("outlook", fetchOutlook).catch(() => {});
  }, 0);
  return { ok: true };
}

function respondToMeetingViaOutlookCom(message, response, sendResponse, comment = "") {
  const responseMap = { tentative: 2, accept: 3, decline: 4 };
  const responseType = responseMap[response];
  if (!responseType) throw new Error("Invalid Outlook meeting response");
  const script = [
    "$ErrorActionPreference='Stop'",
    "$outlook = New-Object -ComObject Outlook.Application",
    "$ns = $outlook.GetNamespace('MAPI')",
    "$inbox = $ns.GetDefaultFolder(6)",
    "$items = $inbox.Items",
    "$items.Sort('[ReceivedTime]', $true)",
    "$targetSubject = $env:DAILY_HUB_MEETING_SUBJECT",
    "$targetStart = [datetime]::Parse($env:DAILY_HUB_MEETING_START)",
    "$found = $null",
    "for ($i = 1; $i -le [Math]::Min($items.Count, 100); $i++) {",
    "  $m = $items.Item($i)",
    "  if (($m.MessageClass -like 'IPM.Schedule.Meeting.Request*') -and ($m.Subject -eq $targetSubject)) {",
    "    try { $appt = $m.GetAssociatedAppointment($true); if ([Math]::Abs(($appt.Start - $targetStart).TotalMinutes) -le 10) { $found = $m; break } } catch {}",
    "  }",
    "}",
    "if (-not $found) { throw 'Meeting request not found in Outlook inbox' }",
    "$appt = $found.GetAssociatedAppointment($true)",
    "$resp = $appt.Respond([int]$env:DAILY_HUB_RESPONSE_TYPE, $true)",
    "if ($env:DAILY_HUB_SEND_RESPONSE -eq '1') {",
    "  if ($env:DAILY_HUB_COMMENT) { $resp.Body = $env:DAILY_HUB_COMMENT + \"`r`n`r`n\" + $resp.Body }",
    "  $resp.Send()",
    "} else {",
    "  $appt.Respond([int]$env:DAILY_HUB_RESPONSE_TYPE, $false) | Out-Null",
    "}",
    "$found.Delete()"
  ].join("; ");
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", ["-STA", "-NoProfile", "-Command", script], {
      windowsHide: true,
      env: {
        ...process.env,
        DAILY_HUB_MEETING_SUBJECT: message.subject || "",
        DAILY_HUB_MEETING_START: graphDate(message.startDateTime)?.toISOString() || "",
        DAILY_HUB_RESPONSE_TYPE: String(responseType),
        DAILY_HUB_SEND_RESPONSE: sendResponse ? "1" : "0",
        DAILY_HUB_COMMENT: comment || ""
      }
    });
    let stderr = "";
    child.stderr.on("data", chunk => { stderr += chunk; });
    child.on("error", reject);
    child.on("exit", code => code === 0 ? resolve() : reject(new Error(stderr.trim() || `Outlook meeting response failed (${code})`)));
  });
}

async function processMeetingCancellation(messageId) {
  try {
    const { event } = await resolveEventForMeetingMessage(messageId);
    await workiq(["delete", "--url", `/me/events/${graphId(event.id)}`]);
  } catch {
    // If the event is already gone, still remove/mark the cancellation message.
  }
  await deleteMessage(messageId).catch(() => updateMessage(messageId, { isRead: true }));
  await refreshCache("today", fetchTodaySummary).catch(() => {});
  return { ok: true };
}

async function getEmailFeedback() {
  const rows = await readJsonFile(EMAIL_FEEDBACK_PATH, []);
  return Array.isArray(rows) ? rows : [];
}

async function saveEmailFeedback(rows) {
  await writeJsonFile(EMAIL_FEEDBACK_PATH, rows.slice(0, 200));
}

async function getMovedMessages() {
  const rows = await readJsonFile(MOVED_MESSAGES_PATH, []);
  const cutoff = Date.now() - 14 * 24 * 60 * 60 * 1000;
  return Array.isArray(rows)
    ? rows.filter(row => row.id && new Date(row.movedAt || 0).getTime() > cutoff)
    : [];
}

async function rememberMovedMessage(id, destinationPath = "") {
  const rows = (await getMovedMessages()).filter(row => row.id !== id);
  rows.unshift({ id, destinationPath, movedAt: new Date().toISOString() });
  await writeJsonFile(MOVED_MESSAGES_PATH, rows.slice(0, 300));
}

function fallbackEmailSuggestion(message) {
  if (isIcmEmail(message)) {
    return { action: "Delete", confidence: "high", reason: "Looks like an IcM/LSI incident notification that can be deleted." };
  }
  if (isInternalDlEmail(message)) {
    return { action: "Delete", confidence: "high", reason: "Looks like an internal DL notification that can be deleted." };
  }
  if (message.isMentioned) {
    const customerSuffix = message.isCustomer ? " After responding, move it to the customer folder." : "";
    return { action: "Action", confidence: "high", reason: `You were @mentioned, so this likely needs your attention.${customerSuffix}` };
  }
  if (message.isDeletedMeetingUpdate) {
    return { action: "Respond", confidence: "high", reason: "This meeting update was in Deleted Items; review it so your calendar reflects the latest details." };
  }
  if (message.isMeetingCancellation) {
    return { action: "Remove", confidence: "high", reason: "This meeting was canceled and can be removed from your calendar and inbox." };
  }
  if (message.isMeetingRequest) {
    return { action: "Respond", confidence: "high", reason: "This is a meeting request; review your availability and respond with Accept, Maybe, or Decline." };
  }
  if (isMarketingEmail(message)) {
    return { action: "Delete", confidence: "high", reason: "Looks like a third-party marketing email or newsletter." };
  }
  const text = emailSignalText(message);
  if (/\?|can you|please|review|approve|need|action|required|follow up|respond/.test(text)) {
    return { action: "Action", confidence: "medium", reason: "Looks like it may need a response or follow-up." };
  }
  if (/invoice|expense|travel|receipt|amex|american express/.test(text)) {
    return { action: "Move", confidence: "medium", reason: "Looks like a finance/receipt message that may belong in a folder." };
  }
  return { action: "Read", confidence: "low", reason: "No strong signal; read or archive after review." };
}

function emailSignalText(message) {
  return [
    message.from?.name,
    message.from?.address,
    message.subject,
    message.preview
  ].filter(Boolean).join(" ").toLowerCase();
}

function isMarketingEmail(message) {
  const text = emailSignalText(message);
  const directMarketing = /unsubscribe|newsletter|digest|promotion|marketing|sale|discount|sponsored|advertisement|webinar|whitepaper|e[- ]?book|register now|booth|expo|conference|black hat|meet (us|.+) at|demo|trial|secure your data|ai investments|customer story|case study/.test(text);
  if (directMarketing) return true;
  const sender = `${message.from?.name || ""} ${message.from?.address || ""}`.toLowerCase();
  return /(no[- ]?reply|noreply|marketing|newsletter|events?|the .+ team)/.test(sender)
    && /learn|meet|join|register|discover|protect|secure|announce|update|guide|event|webinar|demo|offer/.test(text);
}

function isIcmEmail(message) {
  const text = emailSignalText(message);
  return /\b(LSI|IcM)\s*\[\d+\]|\bSev(?:erity)?\s*\d\b|TrackingID#\d+|\[\]\s*Sev\s*\d|ACTIVE\s*\|\s*(PROD|None)\s*\|\s*Intune/i.test(text);
}

function isInternalDlEmail(message) {
  const text = emailSignalText(message);
  const sender = String(message.from?.address || "").toLowerCase();
  if (!sender.endsWith("@microsoft.com") && !sender.endsWith("@service.microsoft.com")) return false;
  return /shiproom|viva engage|monthly newsletter|internal (dl|community)|\bDL\b|notifications|distribution list|intuneengfte|IntuneSRNotf/i.test(text);
}

function actionFromFeedbackReason(reason = "") {
  const text = String(reason || "").toLowerCase();
  if (/delete|deleted|can be deleted|remove/.test(text)) return "Delete";
  if (/move|file/.test(text)) return "Move";
  if (/reply|respond|action|required/.test(text)) return "Action";
  if (/read/.test(text)) return "Read";
  return "";
}

function learnedEmailSuggestion(message, feedback = []) {
  const subject = String(message.subject || "").toLowerCase();
  for (const item of feedback) {
    const action = actionFromFeedbackReason(item.reason);
    if (!action) continue;
    const reason = String(item.reason || "");
    const feedbackSubject = String(item.subject || "").toLowerCase();
    if (/icm|lsi/.test(reason.toLowerCase()) && isIcmEmail(message)) {
      return { action, confidence: "high", reason: `Learned from your corrections: ${reason}` };
    }
    if (/internal\s+(dl|community)|distribution list|shiproom|viva|newsletter/.test(reason.toLowerCase()) && isInternalDlEmail(message)) {
      return { action, confidence: "high", reason: `Learned from your corrections: ${reason}` };
    }
    if (/marketing|newsletter/.test(reason.toLowerCase()) && isMarketingEmail(message)) {
      return { action, confidence: "high", reason: `Learned from your corrections: ${reason}` };
    }
    if (feedbackSubject && sharedSubjectTokens(subject, feedbackSubject) >= 3) {
      return { action, confidence: "medium", reason: `Learned from similar correction: ${reason}` };
    }
  }
  return null;
}

function sharedSubjectTokens(a = "", b = "") {
  const stop = new Set(["re", "fw", "fwd", "the", "and", "for", "with", "from", "this", "that", "email"]);
  const tokensA = new Set(String(a).toLowerCase().match(/[a-z0-9]{3,}/g)?.filter(token => !stop.has(token)) || []);
  const tokensB = new Set(String(b).toLowerCase().match(/[a-z0-9]{3,}/g)?.filter(token => !stop.has(token)) || []);
  return [...tokensA].filter(token => tokensB.has(token)).length;
}

function enforceEmailSuggestionPolicy(messages, suggestions, feedback = []) {
  const next = { ...(suggestions || {}) };
  for (const message of messages) {
    const learned = learnedEmailSuggestion(message, feedback);
    if (learned) {
      next[message.id] = learned;
    } else if (message.isMentioned || message.isMeetingRequest || message.isMeetingCancellation || isMarketingEmail(message) || isIcmEmail(message) || isInternalDlEmail(message)) {
      next[message.id] = fallbackEmailSuggestion(message);
    } else if (!next[message.id]) {
      next[message.id] = fallbackEmailSuggestion(message);
    }
  }
  return next;
}

async function suggestEmailActions(messages) {
  const feedback = await getEmailFeedback();
  return {
    suggestions: enforceEmailSuggestionPolicy(messages.slice(0, 25), {}, feedback.slice(0, 80))
  };
}

async function fetchMessage(id) {
  const data = await workiqJson(["fetch", "--urls", `/me/messages/${graphId(id)}`]);
  const normalized = normalizeMessage(data);
  if ((normalized.isMeetingRequest || normalized.isMeetingCancellation) && !normalized.startDateTime) {
    normalized.meetingTimeText = parseMeetingTimeFromBody(data.body?.content || data.bodyPreview || "");
  }
  return {
    ...normalized,
    previousStartDateTime: data.previousStartDateTime || null,
    previousEndDateTime: data.previousEndDateTime || null,
    previousLocation: data.previousLocation || null,
    toRecipients: data.toRecipients || [],
    ccRecipients: data.ccRecipients || [],
    body: data.body || { contentType: "text", content: data.bodyPreview || "" }
  };
}

function stripHtmlServer(value = "") {
  return String(value)
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<[^>]+>/g, " ")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/\s+/g, " ")
    .trim();
}

function escapeHtmlServer(value = "") {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

function parseMeetingTimeFromBody(body) {
  const text = stripHtmlServer(body);
  const when = text.match(/When:\s*([A-Za-z]+,\s+[A-Za-z]+\s+\d{1,2},\s+\d{4}\s+\d{1,2}:\d{2}\s*[AP]M\s*-\s*\d{1,2}:\d{2}\s*[AP]M(?:\s*\([^)]+\)\s*[^.]+)?)/i);
  if (when) return when[1].trim();
  const compact = text.match(/([A-Za-z]+,\s+[A-Za-z]+\s+\d{1,2},\s+\d{4}\s+\d{1,2}:\d{2}\s*[AP]M\s*-\s*\d{1,2}:\d{2}\s*[AP]M)/i);
  return compact ? compact[1].trim() : "";
}

async function replyToMessage(id, comment) {
  await workiqJson(["do-action", "--url", `/me/messages/${graphId(id)}/reply`, "--body", JSON.stringify({ comment })]);
  return { ok: true };
}

async function sendEmailMessage({ to, subject, body }) {
  const recipients = String(to || "").split(/[;,]/).map(address => address.trim()).filter(Boolean);
  if (!recipients.length) throw new Error("At least one recipient is required");
  await sendEmailViaOutlookCom({
    to: recipients.join(";"),
    subject: subject || "",
    body: body || ""
  });
  return { ok: true, transport: "outlook-com" };
}

function sendEmailViaOutlookCom({ to, subject, body }) {
  const script = [
    "$ErrorActionPreference = 'Stop'",
    "$outlook = New-Object -ComObject Outlook.Application",
    "$mail = $outlook.CreateItem(0)",
    "$mail.To = $env:DAILY_HUB_EMAIL_TO",
    "$mail.Subject = $env:DAILY_HUB_EMAIL_SUBJECT",
    "$mail.Body = $env:DAILY_HUB_EMAIL_BODY",
    "$mail.Send()"
  ].join("; ");
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", ["-STA", "-NoProfile", "-Command", script], {
      env: {
        ...process.env,
        DAILY_HUB_EMAIL_TO: to,
        DAILY_HUB_EMAIL_SUBJECT: subject,
        DAILY_HUB_EMAIL_BODY: body
      },
      windowsHide: true
    });
    let stderr = "";
    child.stderr.on("data", chunk => { stderr += chunk; });
    child.on("error", reject);
    child.on("exit", code => {
      if (code === 0) resolve();
      else reject(new Error(stderr.trim() || `Outlook send failed with exit code ${code}`));
    });
  });
}

async function updateMessage(id, patch) {
  await workiqJson(["update", "--url", `/me/messages/${graphId(id)}`, "--body", JSON.stringify(patch)]);
  return { ok: true };
}

async function deleteMessage(id) {
  await workiq(["delete", "--url", `/me/messages/${graphId(id)}`]);
  return { ok: true };
}

async function removeMessageFromInbox(id) {
  try {
    return await deleteMessage(id);
  } catch {
    await workiq([
      "do-action",
      "--url",
      `/me/messages/${graphId(id)}/move`,
      "--body",
      JSON.stringify({ destinationId: "deleteditems" })
    ]);
    return { ok: true, moved: true };
  }
}

async function listMailFolders() {
  const roots = await fetchMailFolders("/me/mailFolders?$top=100&$select=id,displayName,parentFolderId,totalItemCount,unreadItemCount,childFolderCount");
  const inbox = roots.find(folder => /inbox/i.test(folder.name));
  const fixed = [
    { id: "archive", name: "Archive", path: "Archive", depth: 0, wellKnown: true },
    { id: "junkemail", name: "Junk Email", path: "Junk Email", depth: 0, wellKnown: true },
    { id: "deleteditems", name: "Deleted Items", path: "Deleted Items", depth: 0, wellKnown: true }
  ];
  const inboxRow = inbox ? [{ ...inbox, path: inbox.name, depth: 0, wellKnown: false, root: true }] : [];
  return [...fixed, ...inboxRow].sort((a, b) => {
    if (a.wellKnown !== b.wellKnown) return a.wellKnown ? -1 : 1;
    return a.path.localeCompare(b.path);
  });
}

async function fetchMailFolders(url) {
  const data = await workiqJson(["fetch", "--urls", url]);
  return (data.value || [])
    .map(folder => ({
      id: folder.id,
      name: folder.displayName || folder.id,
      parentFolderId: folder.parentFolderId || "",
      unreadItemCount: folder.unreadItemCount || 0,
      totalItemCount: folder.totalItemCount || 0,
      childFolderCount: folder.childFolderCount || 0
    }))
    .filter(folder => folder.id && folder.name);
}

async function fetchMailFolderChildren(folderId, parentPath, depth = 1) {
  if (depth > 8) return [];
  const children = await fetchMailFolders(`/me/mailFolders/${graphId(folderId)}/childFolders?$top=100&$select=id,displayName,parentFolderId,totalItemCount,unreadItemCount,childFolderCount`);
  const rows = [];
  for (const child of children.slice(0, 100)) {
    const row = {
      ...child,
      path: `${parentPath} / ${child.name}`,
      depth,
      wellKnown: false
    };
    rows.push(row);
  }
  return rows;
}

async function searchMailFolders(query) {
  const needle = String(query || "").trim().toLowerCase();
  if (!needle) return listMailFolders();
  const index = await getMailFolderIndex();
  return index
    .filter(folder => `${folder.name || ""} ${folder.path || ""}`.toLowerCase().includes(needle))
    .slice(0, 75);
}

async function getMailFolderIndex(force = false) {
  const maxAgeMs = 10 * 60 * 1000;
  if (!force && state.folderIndex.data.length && Date.now() - state.folderIndex.builtAt < maxAgeMs) {
    return state.folderIndex.data;
  }
  if (!force && state.folderIndex.building) return state.folderIndex.building;
  state.folderIndex.building = buildMailFolderIndex().finally(() => {
    state.folderIndex.building = null;
  });
  return state.folderIndex.building;
}

async function buildMailFolderIndex() {
  const roots = await fetchMailFolders("/me/mailFolders?$top=100&$select=id,displayName,parentFolderId,totalItemCount,unreadItemCount,childFolderCount");
  const inbox = roots.find(folder => /inbox/i.test(folder.name));
  if (!inbox) return [];
  const rows = [];
  let frontier = [{ ...inbox, path: inbox.name, depth: 0, wellKnown: false }];
  const seen = new Set([inbox.id]);
  const started = Date.now();
  for (let depth = 0; frontier.length && depth < 8 && rows.length < 2500 && Date.now() - started < 90_000; depth++) {
    const expandable = frontier.filter(folder => folder.childFolderCount);
    const batches = await Promise.allSettled(expandable.map(folder => fetchMailFolderChildren(folder.id, folder.path || folder.name, (folder.depth || 0) + 1)));
    const next = [];
    for (const batch of batches) {
      if (batch.status !== "fulfilled") continue;
      for (const child of batch.value) {
        if (seen.has(child.id)) continue;
        seen.add(child.id);
        rows.push(child);
        next.push(child);
      }
    }
    frontier = next;
  }
  state.folderIndex = { data: rows, builtAt: Date.now(), building: null };
  return rows;
}

async function moveMessage(id, destinationId, destinationPath = "") {
  const target = String(destinationId || "").trim();
  if (!target) throw new Error("destinationId is required");
  const message = await fetchMessage(id).catch(() => null);
  if (message && destinationPath && /^Inbox\s*\//i.test(destinationPath)) {
    try {
      await moveMessageViaOutlookCom(message, destinationPath);
    } catch (error) {
      if (!/Message not found in Outlook inbox for move/i.test(error.message)) throw error;
    }
    await rememberMovedMessage(id, destinationPath);
    setTimeout(() => refreshCache("outlook", fetchOutlook).catch(() => {}), 0);
    return { ok: true, moved: true, transport: "outlook-com" };
  }
  await workiq([
    "do-action",
    "--url",
    `/me/messages/${graphId(id)}/move`,
    "--body",
    JSON.stringify({ destinationId: target })
  ]);
  await rememberMovedMessage(id, destinationPath || target);
  return { ok: true, moved: true };
}

function moveMessageViaOutlookCom(message, destinationPath) {
  const script = [
    "$ErrorActionPreference = 'Stop'",
    "$outlook = New-Object -ComObject Outlook.Application",
    "$ns = $outlook.GetNamespace('MAPI')",
    "$inbox = $ns.GetDefaultFolder(6)",
    "$dest = $inbox",
    "$parts = ($env:DAILY_HUB_DESTINATION_PATH -split '\\s*/\\s*') | Where-Object { $_ -and $_ -ne 'Inbox' }",
    "foreach ($part in $parts) {",
    "  $next = $null",
    "  foreach ($folder in $dest.Folders) { if ($folder.Name -eq $part) { $next = $folder; break } }",
    "  if (-not $next) { throw \"Destination folder not found: $part\" }",
    "  $dest = $next",
    "}",
    "$items = $inbox.Items",
    "$items.Sort('[ReceivedTime]', $true)",
    "$targetSubject = $env:DAILY_HUB_MESSAGE_SUBJECT",
    "$targetSender = $env:DAILY_HUB_MESSAGE_SENDER",
    "$targetReceived = [datetime]::Parse($env:DAILY_HUB_MESSAGE_RECEIVED).ToLocalTime()",
    "$found = $null",
    "for ($i = 1; $i -le [Math]::Min($items.Count, 200); $i++) {",
    "  $m = $items.Item($i)",
    "  if ($m.Subject -ne $targetSubject) { continue }",
    "  $sender = ''",
    "  try { $sender = $m.SenderEmailAddress } catch {}",
    "  $senderMatch = (-not $targetSender) -or ($sender -ieq $targetSender) -or ($m.SenderName -ieq $targetSender)",
    "  $timeMatch = [Math]::Abs(($m.ReceivedTime - $targetReceived).TotalMinutes) -le 10",
    "  if ($senderMatch -and $timeMatch) { $found = $m; break }",
    "}",
    "if (-not $found) { throw 'Message not found in Outlook inbox for move' }",
    "$found.Move($dest) | Out-Null"
  ].join("; ");
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", ["-STA", "-NoProfile", "-Command", script], {
      env: {
        ...process.env,
        DAILY_HUB_DESTINATION_PATH: destinationPath,
        DAILY_HUB_MESSAGE_SUBJECT: message.subject || "",
        DAILY_HUB_MESSAGE_SENDER: message.from?.address || message.from?.name || "",
        DAILY_HUB_MESSAGE_RECEIVED: message.receivedDateTime || new Date().toISOString()
      },
      windowsHide: true
    });
    let stderr = "";
    child.stderr.on("data", chunk => { stderr += chunk; });
    child.on("error", reject);
    child.on("exit", code => {
      if (code === 0) resolve();
      else reject(new Error(stderr.trim() || `Outlook move failed with exit code ${code}`));
    });
  });
}

async function fetchTeams() {
  const data = await agencyCall("ListChats");
  const chats = (data.chats || []).map(formatAgencyChat);
  const [channels, prefs] = await Promise.all([
    fetchFollowedChannelActivity().catch(() => []),
    getTeamsPrefs()
  ]);
  const pinned = new Set(prefs.pinnedChats);
  chats.forEach(chat => { chat.pinned = pinned.has(chat.id); });
  chats.sort((a, b) => {
    if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
    const aDirect = a.chatType !== "meeting";
    const bDirect = b.chatType !== "meeting";
    if (aDirect !== bDirect) return aDirect ? -1 : 1;
    return new Date(b.lastUpdatedDateTime || 0) - new Date(a.lastUpdatedDateTime || 0);
  });
  return { chats, channels };
}

function formatAgencyChat(chat) {
  const preview = chat.lastMessagePreview || {};
  const id = chat.id || "";
  const topic = (chat.topic || "").trim();
  const from = preview.from || "";
  const isMeeting = id.includes("meeting_");
  const isOneOnOne = !topic && !isMeeting;
  return {
    id,
    topic: topic || (from && !isSelfName(from) ? from : "Chat"),
    chatType: isMeeting ? "meeting" : isOneOnOne ? "oneOnOne" : "group",
    lastUpdatedDateTime: preview.createdDateTime || chat.lastUpdatedDateTime || "",
    preview: cleanHtml(preview.body || ""),
    members: topic ? [] : [from].filter(Boolean),
    hasUnread: Boolean(chat.hasUnreadMessages)
  };
}

function cleanHtml(value = "") {
  return String(value)
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .trim();
}

function isSelfName(name = "") {
  const n = String(name).toLowerCase();
  return n.includes("joe lurie") || n === "joe" || n.includes("jolurie");
}

async function fetchPagedGraph(initialUrl, maxPages = 3) {
  const pages = [];
  let next = initialUrl;
  for (let i = 0; i < maxPages && next; i++) {
    const page = await workiqJson(["fetch", "--urls", next]).catch(() => ({ value: [] }));
    pages.push(page);
    next = graphRelativeUrl(page["@odata.nextLink"]);
  }
  return pages;
}

function graphRelativeUrl(nextLink) {
  if (!nextLink) return "";
  try {
    const parsed = new URL(nextLink);
    return `${parsed.pathname.replace(/^\/v1\.0/, "")}${parsed.search}`;
  } catch {
    return nextLink;
  }
}

async function fetchTeamsMessages(chatId) {
  const data = await agencyCall("ListChatMessages", { chatId });
  return (data.messages || []).map(message => ({
    id: message.id,
    createdDateTime: message.createdDateTime || message.timestamp,
    from: teamsSenderName(message),
    content: bodyText(message.body || message.content || ""),
    contentType: message.body?.contentType || "html"
  })).reverse();
}

function teamsSenderName(message) {
  if (typeof message.from === "string") return message.from;
  if (typeof message.sender === "string") return message.sender;
  return message.from?.displayName
    || message.from?.user?.displayName
    || message.from?.application?.displayName
    || message.from?.device?.displayName
    || message.from?.conversation?.displayName
    || message.sender?.displayName
    || message.sender?.user?.displayName
    || message.sender?.emailAddress?.name
    || "Unknown";
}

function bodyText(value) {
  if (!value) return "";
  if (typeof value === "string") return value;
  return value.content || value.text || "";
}

let agencyInitialized = false;
let agencyRpcId = 0;
let agencyRecycling = null;
let currentUserGraphId = "";

async function agencyCall(name, argumentsObject = {}, timeoutMs = 30_000, retry = true) {
  try {
    await ensureAgencyInitialized();
    return parseAgencyToolResponse(await agencyRpc("tools/call", { name, arguments: argumentsObject }, timeoutMs));
  } catch (error) {
    if (!retry) throw error;
    console.warn(`[teams] agency call ${name} failed, recycling proxy: ${error.message}`);
    await recycleAgencyProxy();
    await ensureAgencyInitialized();
    return parseAgencyToolResponse(await agencyRpc("tools/call", { name, arguments: argumentsObject }, timeoutMs));
  }
}

function parseAgencyToolResponse(response) {
  const content = response?.result?.content || [];
  const text = content.find(part => part.text)?.text || "{}";
  let parsed;
  try {
    parsed = JSON.parse(text);
  } catch {
    throw new Error(text);
  }
  if (parsed?.isError) throw new Error(parsed.error || text);
  return parsed;
}

async function ensureAgencyInitialized() {
  if (agencyInitialized) return;
  await ensureAgencyListening();
  await agencyRpc("initialize", {
    protocolVersion: "2024-11-05",
    capabilities: {},
    clientInfo: { name: "daily-hub", version: "2.0" }
  });
  agencyInitialized = true;
}

async function agencyRpc(method, params, timeoutMs = 30_000) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const response = await fetch(AGENCY_URL, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ jsonrpc: "2.0", id: ++agencyRpcId, method, params }),
      signal: controller.signal
    });
    const text = await response.text();
    if (!response.ok) throw new Error(text || `Agency HTTP ${response.status}`);
    const payload = parseSseJson(text);
    if (payload.error) throw new Error(payload.error.message || JSON.stringify(payload.error));
    return payload;
  } catch (error) {
    if (error.name === "AbortError") throw new Error(`Agency request timed out after ${timeoutMs / 1000}s`);
    throw error;
  } finally {
    clearTimeout(timer);
  }
}

function parseSseJson(text) {
  const line = String(text).split(/\r?\n/).find(row => row.startsWith("data:"));
  return JSON.parse((line ? line.slice(5) : text).trim());
}

async function ensureAgencyListening() {
  if (await isAgencyListening()) return;
  await startAgencyProxy();
  await waitForAgency();
}

function isAgencyListening() {
  return new Promise(resolve => {
    const socket = require("net").createConnection({ host: "127.0.0.1", port: 9100, timeout: 1000 }, () => {
      socket.destroy();
      resolve(true);
    });
    socket.on("error", () => resolve(false));
    socket.on("timeout", () => {
      socket.destroy();
      resolve(false);
    });
  });
}

async function recycleAgencyProxy() {
  if (agencyRecycling) return agencyRecycling;
  agencyRecycling = (async () => {
    agencyInitialized = false;
    const pids = await agencyListenerPids();
    for (const pid of pids) {
      await execFilePromise("taskkill.exe", ["/F", "/PID", String(pid)]).catch(() => {});
    }
    await sleep(1000);
    await startAgencyProxy();
    await waitForAgency();
  })().finally(() => {
    agencyRecycling = null;
  });
  return agencyRecycling;
}

function agencyListenerPids() {
  return execFilePromise("netstat.exe", ["-ano", "-p", "TCP"]).then(({ stdout }) => {
    return [...new Set(stdout.split(/\r?\n/)
      .filter(line => line.includes(":9100") && line.includes("LISTENING"))
      .map(line => Number(line.trim().split(/\s+/).pop()))
      .filter(Boolean))];
  });
}

async function startAgencyProxy() {
  if (!fs.existsSync(AGENCY_EXE)) throw new Error(`agency.exe not found at ${AGENCY_EXE}`);
  runHiddenDetached(AGENCY_EXE, ["mcp", "teams", "--transport", "http", "--port", "9100"]);
}

async function waitForAgency() {
  for (let i = 0; i < 20; i++) {
    if (await isAgencyListening()) return;
    await sleep(500);
  }
  throw new Error("agency.exe did not start listening on port 9100");
}

function sleep(ms) {
  return new Promise(resolve => setTimeout(resolve, ms));
}

function execFilePromise(file, args) {
  return new Promise((resolve, reject) => {
    execFile(file, args, { windowsHide: true }, (error, stdout, stderr) => {
      if (error) reject(error);
      else resolve({ stdout, stderr });
    });
  });
}

async function getFollowedChannels() {
  const rows = await readJsonFile(CHANNELS_PATH, []);
  return Array.isArray(rows) ? rows : [];
}

async function getTeamsPrefs() {
  const prefs = await readJsonFile(TEAMS_PREFS_PATH, { pinnedChats: [] });
  return { pinnedChats: Array.isArray(prefs.pinnedChats) ? prefs.pinnedChats : [] };
}

async function saveTeamsPrefs(prefs) {
  await writeJsonFile(TEAMS_PREFS_PATH, prefs);
}

async function saveFollowedChannels(rows) {
  await writeJsonFile(CHANNELS_PATH, rows);
}

async function fetchTeamsList() {
  const data = await workiqJson(["fetch", "--urls", "/me/joinedTeams"]);
  return (data.value || []).map(team => ({
    id: team.id,
    displayName: team.displayName || "Unnamed team",
    description: team.description || ""
  })).sort((a, b) => a.displayName.localeCompare(b.displayName));
}

async function fetchTeamChannels(teamId) {
  const data = await workiqJson(["fetch", "--urls", `/teams/${graphId(teamId)}/channels`]);
  return (data.value || []).map(channel => ({
    id: channel.id,
    displayName: channel.displayName || "Unnamed channel",
    membershipType: channel.membershipType || "standard"
  })).sort((a, b) => a.displayName.localeCompare(b.displayName));
}

async function fetchTeamsWithChannels() {
  const teams = await fetchTeamsList();
  const followed = await getFollowedChannels();
  const followedSet = new Set(followed.map(item => `${item.teamId}:${item.channelId}`));
  const rows = await Promise.all(teams.map(async team => {
    try {
      const channels = await fetchTeamChannels(team.id);
      return {
        ...team,
        channels: channels.map(channel => ({
          ...channel,
          followed: followedSet.has(`${team.id}:${channel.id}`)
        }))
      };
    } catch (error) {
      return { ...team, channels: [], error: error.message };
    }
  }));
  return { teams: rows, followed };
}

async function fetchFollowedChannelActivity() {
  const followed = await getFollowedChannels();
  const batches = await Promise.all(followed.map(async channel => {
    try {
      const data = await workiqJson([
        "fetch",
        "--urls",
        `/teams/${graphId(channel.teamId)}/channels/${graphId(channel.channelId)}/messages?$top=5`
      ]);
      const messages = (data.value || []).map(message => ({
        id: message.id,
        teamId: channel.teamId,
        channelId: channel.channelId,
        teamName: channel.teamName,
        channelName: channel.channelName,
        from: teamsSenderName(message),
        createdDateTime: message.createdDateTime,
        content: message.body?.content || ""
      }));
      return { ...channel, messages };
    } catch (error) {
      return { ...channel, error: error.message, messages: [] };
    }
  }));
  return batches;
}

async function fetchChannelThread(teamId, channelId, messageId) {
  let message;
  let replies;
  try {
    const data = await agencyCall("ListChannelMessageReplies", { teamId, channelId, messageId });
    message = data.message || data.root || data.parent || {};
    replies = { value: data.replies || data.messages || [] };
  } catch {
    [message, replies] = await Promise.all([
      workiqJson(["fetch", "--urls", `/teams/${graphId(teamId)}/channels/${graphId(channelId)}/messages/${graphId(messageId)}`]),
      workiqJson(["fetch", "--urls", `/teams/${graphId(teamId)}/channels/${graphId(channelId)}/messages/${graphId(messageId)}/replies?$top=50`]).catch(() => ({ value: [] }))
    ]);
  }
  const normalize = item => ({
    id: item.id,
    from: teamsSenderName(item),
    createdDateTime: item.createdDateTime,
    content: item.body?.content || "",
    contentType: item.body?.contentType || "html"
  });
  return {
    root: normalize(message),
    replies: (replies.value || []).map(normalize)
  };
}

async function sendTeamsMessage(chatId, content) {
  const payload = await teamsGraphMessagePayload(content);
  try {
    await workiqJson([
      "create",
      "--url",
      `/chats/${graphId(chatId)}/messages`,
      "--body",
      JSON.stringify(payload)
    ], { timeout: 20_000 });
    return { ok: true, transport: "graph" };
  } catch (graphError) {
    if (payload.mentions?.length) throw graphError;
    await agencyCall("SendMessageToChat", { chatId, content }, 10_000, false);
    return { ok: true, transport: "agency", graphError: graphError.message };
  }
}

async function replyToChannelMessage({ teamId, channelId, messageId, content }) {
  if (!teamId || !channelId || !messageId) {
    throw new Error("Missing channel reply target. Reopen the channel thread and try again.");
  }
  const payload = await teamsGraphMessagePayload(content, { teamId });
  try {
    await workiqJson([
      "create",
      "--url",
      `/teams/${graphId(teamId)}/channels/${graphId(channelId)}/messages/${graphId(messageId)}/replies`,
      "--body",
      JSON.stringify(payload)
    ], { timeout: 20_000 });
    return { ok: true, transport: "graph" };
  } catch (graphError) {
    if (payload.mentions?.length) throw graphError;
    await agencyCall("ReplyToChannelMessage", { teamId, channelId, messageId, content }, 10_000, false);
    return { ok: true, transport: "agency", graphError: graphError.message };
  }
}

async function teamsGraphMessagePayload(content = "", options = {}) {
  const { html, mentions } = await renderTeamsMentions(String(content || ""), options);
  return {
    body: { contentType: "html", content: html.replace(/\r?\n/g, "<br>") },
    ...(mentions.length ? { mentions } : {})
  };
}

async function renderTeamsMentions(content, { teamId } = {}) {
  const mentions = [];
  let html = "";
  let cursor = 0;
  const mentionPattern = /@\{([^}]+)\}|(^|[\s([{])@([A-Za-z][A-Za-z0-9.'-]*(?:\s+[A-Za-z][A-Za-z0-9.'-]*){0,2})/g;
  for (const match of content.matchAll(mentionPattern)) {
    const raw = match[0];
    const leading = match[2] || "";
    const name = (match[1] || match[3] || "").trim().replace(/[),.;:!?]+$/, "");
    if (!name) continue;
    const mentionStart = match.index + leading.length;
    html += escapeHtmlServer(content.slice(cursor, mentionStart));
    const user = await resolveGraphUser(name);
    if (teamId) await ensureTeamMember(teamId, user);
    const id = mentions.length;
    html += `<at id="${id}">${escapeHtmlServer(user.displayName)}</at>`;
    mentions.push({
      id,
      mentionText: user.displayName,
      mentioned: {
        user: {
          id: user.id,
          displayName: user.displayName,
          userIdentityType: "aadUser"
        }
      }
    });
    cursor = mentionStart + raw.slice(leading.length).length;
  }
  html += escapeHtmlServer(content.slice(cursor));
  return { html, mentions };
}

async function aiComposeChannelReply(context, instruction = "") {
  const prompt = [
    "Draft a concise answer to this Microsoft Teams channel thread.",
    "Do not restate the question. Provide a helpful response as Joe.",
    "If the thread asks for status and no exact status is known, ask a focused follow-up or state what Joe can check next.",
    "Return only the reply text.",
    instruction ? `User instruction: ${instruction}` : "",
    "Thread context:",
    JSON.stringify(context, null, 2).slice(0, 12_000)
  ].filter(Boolean).join("\n\n");
  const stdout = await workiqAsk(prompt, { timeout: 120_000, maxBuffer: 4 * 1024 * 1024 });
  return { draft: cleanAiText(stdout) };
}

async function createOneOnOneChat(email) {
  const meId = await currentGraphUserId();
  const recipientId = await resolveGraphUserId(email);
  const body = {
    chatType: "oneOnOne",
    members: [
      {
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        roles: ["owner"],
        "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${meId}')`
      },
      {
        "@odata.type": "#microsoft.graph.aadUserConversationMember",
        roles: ["owner"],
        "user@odata.bind": `https://graph.microsoft.com/v1.0/users('${recipientId}')`
      }
    ]
  };
  const data = await workiqJson(["create", "--url", "/chats", "--body", JSON.stringify(body)]);
  return data.id;
}

async function resolveGraphUserId(value) {
  return (await resolveGraphUser(value)).id;
}

async function resolveGraphUser(value) {
  const target = String(value || "").trim();
  if (!target) throw new Error("Recipient is required");
  const escaped = target.replaceAll("'", "''");
  const isAddress = /@/.test(target);
  const url = isAddress
    ? `/users?$filter=mail eq '${escaped}' or userPrincipalName eq '${escaped}'&$select=id,displayName,mail,userPrincipalName&$top=5`
    : `/users?$filter=startswith(displayName,'${escaped}') or startswith(givenName,'${escaped}') or startswith(surname,'${escaped}')&$select=id,displayName,mail,userPrincipalName&$top=5`;
  const result = await workiqJson(["fetch", "--urls", url], { timeout: 30_000 });
  const user = (result.value || [])[0];
  if (!user?.id) throw new Error(`Could not resolve Teams user: ${target}`);
  return {
    id: user.id,
    displayName: user.displayName || user.mail || user.userPrincipalName || target,
    mail: user.mail || "",
    userPrincipalName: user.userPrincipalName || ""
  };
}

async function ensureTeamMember(teamId, user) {
  const result = await workiqJson([
    "fetch",
    "--urls",
    `/teams/${graphId(teamId)}/members?$top=999`
  ], { timeout: 30_000 });
  const found = (result.value || []).some(member =>
    member.userId === user.id ||
    member.email?.toLowerCase() === user.mail?.toLowerCase() ||
    member.displayName?.toLowerCase() === user.displayName?.toLowerCase()
  );
  if (!found) throw new Error(`${user.displayName} is not a member of this Team, so they cannot be @mentioned in this channel.`);
}

async function currentGraphUserId() {
  if (currentUserGraphId) return currentUserGraphId;
  const me = await workiqJson(["fetch", "--urls", "/me"], { timeout: 30_000 });
  currentUserGraphId = me.id || me.userPrincipalName || me.mail;
  if (!currentUserGraphId) throw new Error("Could not resolve current user for Teams chat creation");
  return currentUserGraphId;
}

async function sendTeamsDirect(email, content) {
  const chatId = await createOneOnOneChat(email);
  return { ...(await sendTeamsMessage(chatId, content)), chatId };
}

async function fetchRecentFiles() {
  const [local, shared] = await Promise.all([
    fetchLocalRecentFiles(),
    fetchSharedFileLinks()
  ]);
  const byKey = new Map();
  for (const item of [...shared.filter(isRecentFileCandidate), ...local]) {
    const key = (item.webUrl || item.path || item.name).toLowerCase();
    if (!byKey.has(key)) byKey.set(key, item);
  }

  function isRecentFileCandidate(item) {
    const type = String(item.type || "").toLowerCase();
    if (["doc", "docx", "xls", "xlsx", "xlsm", "ppt", "pptx"].includes(type)) return true;
    const value = `${item.name || ""} ${item.webUrl || ""}`.toLowerCase();
    return /\.(docx?|xlsx?|xlsm|pptx?)(\?|#|$)/i.test(value);
  }
  const prefs = await getFilePrefs();
  const hidden = new Set(prefs.hidden);
  const pinned = new Set(prefs.pinned);
  return [...byKey.values()]
    .filter(item => !hidden.has(fileKey(item)))
    .map(item => ({ ...item, key: fileKey(item), pinned: pinned.has(fileKey(item)) }))
    .sort((a, b) => {
      if (a.pinned !== b.pinned) return a.pinned ? -1 : 1;
      return new Date(b.lastModifiedDateTime || 0) - new Date(a.lastModifiedDateTime || 0);
    })
    .slice(0, 30);
}

function fileKey(item) {
  return (item.webUrl || item.path || item.id || item.name || "").toLowerCase();
}

async function fetchPeople() {
  return normalizePeople(await getPeopleRows());
}

async function getPeopleRows() {
  try {
    const rows = JSON.parse(await fsp.readFile(PEOPLE_PATH, "utf8"));
    return Array.isArray(rows) ? rows : [];
  } catch {
    const legacy = path.join(os.homedir(), "Desktop", "Daily-hub", "people.json");
    try {
      const rows = JSON.parse(await fsp.readFile(legacy, "utf8"));
      if (Array.isArray(rows)) {
        await writeJsonFile(PEOPLE_PATH, rows);
        return rows;
      }
    } catch {
      // no legacy contacts to migrate
    }
  }
  return [];
}

function normalizePeople(rows) {
  return rows.map(person => ({
    id: person.id || person.email || person.name,
    displayName: person.name || person.displayName || person.email,
    name: person.name || person.displayName || person.email,
    email: person.email || "",
    jobTitle: person.jobTitle || "",
    department: person.department || "",
    phones: person.phone ? [person.phone] : []
  })).filter(person => person.displayName);
}

function moveItem(rows, id, direction) {
  const index = rows.findIndex(row => row.id === id);
  if (index < 0) return rows;
  const nextIndex = direction === "up" ? index - 1 : index + 1;
  if (nextIndex < 0 || nextIndex >= rows.length) return rows;
  const copy = [...rows];
  [copy[index], copy[nextIndex]] = [copy[nextIndex], copy[index]];
  return copy;
}

function reorderRows(rows, order) {
  const index = new Map(order.map((id, position) => [id, position]));
  return [...rows].sort((a, b) => {
    const ai = index.has(a.id) ? index.get(a.id) : Number.MAX_SAFE_INTEGER;
    const bi = index.has(b.id) ? index.get(b.id) : Number.MAX_SAFE_INTEGER;
    return ai - bi;
  });
}

async function fetchLocalRecentFiles() {
  const roots = [
    process.env.OneDriveCommercial,
    process.env.OneDrive,
    path.join(os.homedir(), "OneDrive - Microsoft")
  ].filter(Boolean);
  const wanted = new Set([".doc", ".docx", ".xls", ".xlsx", ".xlsm", ".ppt", ".pptx"]);
  const cutoff = Date.now() - 14 * 24 * 60 * 60 * 1000;
  const deadline = Date.now() + 1800;
  const files = [];

  async function walk(dir) {
    if (Date.now() > deadline) return;
    let entries = [];
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      if (Date.now() > deadline) return;
      if (entry.name.startsWith(".") || entry.name.startsWith("~")) continue;
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        if (!["node_modules", ".git"].includes(entry.name)) await walk(full);
        continue;
      }
      const ext = path.extname(entry.name).toLowerCase();
      if (!wanted.has(ext)) continue;
      try {
        const stat = await fsp.stat(full);
        if (stat.mtimeMs < cutoff) continue;
        files.push({
          id: full,
          name: entry.name,
          path: full,
          webUrl: "",
          source: "local",
          lastModifiedDateTime: stat.mtime.toISOString(),
          type: ext.slice(1)
        });
      } catch {
        // ignore inaccessible files
      }
    }
  }

  for (const root of roots) await walk(root);
  return files;
}

async function fetchSharedFileLinks() {
  const [mailLinks, teamsLinks] = await Promise.all([
    fetchOutlookSharedLinks().catch(() => []),
    fetchTeamsSharedLinks().catch(() => [])
  ]);
  return [...mailLinks, ...teamsLinks].sort((a, b) => {
    if (a.source !== b.source) return a.source === "teams" ? -1 : 1;
    return new Date(b.lastModifiedDateTime || 0) - new Date(a.lastModifiedDateTime || 0);
  });
}

async function fetchOutlookSharedLinks() {
  const data = await workiqJson(["fetch", "--urls", "/me/messages?$top=12"]);
  const messages = data.value || [];
  const details = await Promise.all(messages.slice(0, 8).map(async message => {
    try {
      return await fetchMessage(message.id);
    } catch {
      return null;
    }
  }));
  return details.flatMap(message => message ? extractFileLinks(
    message.body?.content || message.preview || "",
    "outlook",
    message.receivedDateTime,
    message.subject
  ) : []);
}

async function fetchTeamsSharedLinks() {
  const teamsData = state.cache.teams.data?.chats ? state.cache.teams.data : await fetchTeams();
  const chats = (teamsData.chats || []).slice(0, 20);
  const batches = await Promise.all(chats.map(async chat => {
    try {
      const messages = await fetchTeamsMessages(chat.id);
      return messages.slice(-15).flatMap(message => extractFileLinks(
        message.content || "",
        "teams",
        message.createdDateTime,
        `${chat.topic || chat.members?.join(", ") || "Teams chat"}${message.from ? ` · ${message.from}` : ""}`
      ));
    } catch {
      return [];
    }
  }));
  return batches.flat();
}

function extractFileLinks(content, source, when, context) {
  const links = [];
  const text = String(content || "")
    .replaceAll("&amp;", "&")
    .replaceAll("&quot;", '"');
  links.push(...extractAnchorLinks(text, source, when, context));
  const re = /https:\/\/[^\s"'<>]+/gi;
  const wantedExt = /\.(docx?|xlsx?|xlsm|pptx?)(\?|#|$)/i;
  const usefulDomains = /(?:sharepoint\.com|microsoft-my\.sharepoint|teams\.microsoft\.com|stream\.microsoft\.com|learn\.microsoft\.com|techcommunity\.microsoft\.com|blogs\.windows\.com|youtube\.com|youtu\.be|aka\.ms|forms\.office\.com|microsoft\.com|seismic\.com)/i;
  for (const match of text.matchAll(re)) {
    const raw = match[0].replace(/[),.;]+$/, "");
    let url;
    try {
      url = new URL(raw);
    } catch {
      continue;
    }
    if (/graph\.microsoft\.com/i.test(url.hostname)) continue;
    const isOfficeFile = wantedExt.test(raw);
    const isUsefulWebLink = usefulDomains.test(url.hostname) || usefulDomains.test(raw);
    if (/\.aspx$/i.test(url.pathname) && !/sharepoint\.com|microsoft-my\.sharepoint/i.test(url.hostname)) continue;
    if (!isOfficeFile && !isUsefulWebLink) continue;
    const name = linkDisplayName(url, context, isOfficeFile);
    if (links.some(link => link.webUrl === raw)) continue;
    links.push({
      id: raw,
      name,
      webUrl: raw,
      path: "",
      source,
      lastModifiedDateTime: when,
      type: isOfficeFile ? path.extname(name).slice(1) || "link" : linkType(url),
      context
    });
  }
  return links;
}

function extractAnchorLinks(html, source, when, context) {
  const links = [];
  const anchorRe = /<a\b([^>]*?)>([\s\S]*?)<\/a>/gi;
  for (const match of html.matchAll(anchorRe)) {
    const attrs = match[1] || "";
    const href = attrValue(attrs, "originalsrc") || attrValue(attrs, "title") || attrValue(attrs, "href");
    if (!href || !/^https:\/\//i.test(href)) continue;
    let url;
    try {
      url = new URL(href);
    } catch {
      continue;
    }
    if (/graph\.microsoft\.com/i.test(url.hostname)) continue;
    const text = stripHtmlServer(match[2] || "").replace(/\s+/g, " ").trim();
    const isOfficeFile = /\.(docx?|xlsx?|xlsm|pptx?)(\?|#|$)/i.test(href) || /Files/i.test(attrs);
    const usefulDomains = /(?:sharepoint\.com|microsoft-my\.sharepoint|teams\.microsoft\.com|stream\.microsoft\.com|learn\.microsoft\.com|techcommunity\.microsoft\.com|blogs\.windows\.com|youtube\.com|youtu\.be|aka\.ms|forms\.office\.com|microsoft\.com|seismic\.com)/i;
    if (!isOfficeFile && !usefulDomains.test(url.hostname) && !usefulDomains.test(href) && !/aka\.ms/i.test(text)) continue;
    links.push({
      id: href,
      name: text || linkDisplayName(url, context, isOfficeFile),
      webUrl: href,
      path: "",
      source,
      lastModifiedDateTime: when,
      type: isOfficeFile ? path.extname(text || url.pathname).slice(1) || "deck" : linkType(url),
      context
    });
  }
  return links;
}

function attrValue(attrs, name) {
  const match = String(attrs || "").match(new RegExp(`${name}=["']([^"']+)["']`, "i"));
  return match ? match[1].replaceAll("&amp;", "&") : "";
}

function linkDisplayName(url, context, isOfficeFile) {
  if (isOfficeFile) return decodeURIComponent(url.pathname.split("/").filter(Boolean).pop() || context || "Shared file");
  const host = url.hostname.replace(/^www\./, "");
  const pathName = decodeURIComponent(url.pathname.split("/").filter(Boolean).pop() || "").replace(/[-_]/g, " ");
  return pathName ? `${pathName} (${host})` : `${context || "Shared link"} (${host})`;
}

function linkType(url) {
  const value = `${url.hostname}${url.pathname}`.toLowerCase();
  if (/stream|video|youtube|youtu\.be/.test(value)) return "video";
  if (/techcommunity|blogs|blog/.test(value)) return "blog";
  if (/learn\.microsoft/.test(value)) return "learn";
  if (/sharepoint|powerpoint|ppt/.test(value)) return "deck";
  return "link";
}

async function fetchSkills() {
  const roots = [
    path.join(os.homedir(), ".copilot", "skills"),
    path.join(os.homedir(), ".scout", "skills")
  ];
  const seen = new Set();
  const skills = [];
  for (const root of roots) {
    let entries = [];
    try {
      entries = await fsp.readdir(root, { withFileTypes: true });
    } catch {
      continue;
    }
    for (const entry of entries) {
      if (!entry.isDirectory() || seen.has(entry.name) || entry.name.endsWith("-workspace")) continue;
      const skillPath = path.join(root, entry.name, "SKILL.md");
      let description = "";
      try {
        const text = await fsp.readFile(skillPath, "utf8");
        const frontmatter = text.match(/^---\s*([\s\S]*?)\s*---/);
        const frontmatterDescription = parseSkillFrontmatterDescription(frontmatter?.[1] || "");
        description = frontmatterDescription
          ? frontmatterDescription.slice(0, 320)
          : text.split(/\r?\n/).find(line => line.trim() && !line.startsWith("#") && !line.startsWith("---")) || "";
      } catch {
        continue;
      }
      seen.add(entry.name);
      skills.push({
        name: entry.name,
        description,
        source: root.includes(`${path.sep}.scout${path.sep}`) ? "scout" : "copilot"
      });
    }
  }
  return skills.sort((a, b) => a.name.localeCompare(b.name));
}

function parseSkillFrontmatterDescription(frontmatter = "") {
  const lines = String(frontmatter || "").split(/\r?\n/);
  const descriptionLineIndex = lines.findIndex(line => /^description\s*:/i.test(line));
  if (descriptionLineIndex < 0) return "";
  const first = lines[descriptionLineIndex].replace(/^description\s*:\s*/i, "").trim();
  if (first && !["|", ">", "|-", ">-", "|+", ">+"].includes(first)) {
    return first.replace(/^["']|["']$/g, "").replace(/\s+/g, " ").trim();
  }
  const parts = [];
  for (let index = descriptionLineIndex + 1; index < lines.length; index++) {
    const line = lines[index];
    if (/^\S[^:]*\s*:/.test(line)) break;
    if (!line.trim()) continue;
    parts.push(line.trim());
  }
  return parts.join(" ").replace(/\s+/g, " ").trim();
}

function launchCopilotSkill({ skill, filePath = "", context = "" }) {
  ensureCopilotSkillDirectoryRegistered();
  ensureCopilotMcpServersRegistered();
  const promptParts = [`/${skill}`];
  if (context) promptParts.push(`Details:\n${context}`);
  if (filePath) promptParts.push(`File path:\n${filePath}`);
  const args = ["-i", promptParts.join("\n\n")];
  if (filePath) args.push("--add-dir", path.dirname(filePath));
  const child = spawn("wt.exe", ["new-tab", "--title", `Copilot /${skill}`, COPILOT_EXE, ...args], {
    detached: true,
    stdio: "ignore",
    windowsHide: false
  });
  child.unref();
  return { ok: true, runtime: "copilot", terminal: "wt.exe", executable: COPILOT_EXE };
}

function ensureCopilotSkillDirectoryRegistered() {
  const skillsDir = path.join(os.homedir(), ".copilot", "skills");
  if (!fs.existsSync(skillsDir)) return;
  spawnSync(COPILOT_EXE, ["skill", "add", skillsDir], {
    stdio: "ignore",
    windowsHide: true
  });
}

function ensureCopilotMcpServersRegistered() {
  const configPath = path.join(os.homedir(), ".copilot", "mcp-config.json");
  let servers = {};
  try {
    servers = JSON.parse(fs.readFileSync(configPath, "utf8")).mcpServers || {};
  } catch {
    return;
  }
  for (const [name, server] of Object.entries(servers)) {
    const args = copilotMcpAddArgs(name, server);
    if (!args.length) continue;
    spawnSync(COPILOT_EXE, args, {
      stdio: "ignore",
      windowsHide: true
    });
  }
}

function copilotMcpAddArgs(name, server) {
  const type = String(server.type || server.transport || "stdio").toLowerCase();
  const tools = Array.isArray(server.tools) ? server.tools.join(",") : server.tools;
  const toolArgs = tools ? ["--tools", tools] : [];
  const envArgs = Object.entries(server.env || {}).flatMap(([key, value]) => ["--env", `${key}=${value}`]);
  const headerArgs = Object.entries(server.headers || {}).flatMap(([key, value]) => ["--header", `${key}: ${value}`]);
  if ((type === "http" || type === "sse") && server.url) {
    return ["mcp", "add", "--transport", type, ...toolArgs, ...headerArgs, name, server.url];
  }
  if ((type === "local" || type === "stdio") && server.command) {
    return ["mcp", "add", ...toolArgs, ...envArgs, name, "--", server.command, ...(server.args || [])];
  }
  return [];
}

async function prepareScoutSkill({ skill, filePath = "", context = "" }) {
  const parts = [`/${skill}`];
  if (filePath) parts.push(filePath);
  if (context) parts.push(context);
  const invocation = parts.join(" ");
  await new Promise((resolve, reject) => {
    const ps = spawn("powershell.exe", ["-NoProfile", "-Command", "Set-Clipboard -Value $env:DAILY_HUB_CLIPBOARD"], {
      env: { ...process.env, DAILY_HUB_CLIPBOARD: invocation },
      windowsHide: true
    });
    ps.on("exit", code => code === 0 ? resolve() : reject(new Error(`Set-Clipboard exited ${code}`)));
    ps.on("error", reject);
  });
  return { ok: true, invocation, copied: true };
}

async function getShortcuts() {
  const rows = await readJsonFile(SHORTCUTS_PATH, []);
  return Array.isArray(rows) ? rows : [];
}

async function getTasks() {
  const rows = await readJsonFile(TASKS_PATH, []);
  return Array.isArray(rows) ? rows : [];
}

async function saveTasks(rows) {
  await writeJsonFile(TASKS_PATH, rows);
}

function localIsoDate(offsetDays = 0) {
  const date = new Date();
  date.setDate(date.getDate() + offsetDays);
  date.setHours(0, 0, 0, 0);
  const pad = value => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

function calendarBounds(offsetDays) {
  const start = `${localIsoDate(offsetDays)}T00:00:00`;
  const end = `${localIsoDate(offsetDays + 1)}T00:00:00`;
  return { start, end };
}

async function fetchCalendarDay(offsetDays) {
  const { start, end } = calendarBounds(offsetDays);
  const data = await workiqJson([
    "fetch",
    "--urls",
    `/me/calendarView?startDateTime=${start}&endDateTime=${end}&$top=25&$orderby=start/dateTime&$select=id,subject,start,end,isAllDay,showAs,location,organizer,isOnlineMeeting,onlineMeeting,onlineMeetingUrl,webLink,bodyPreview,body`
  ]);
  const targetDate = localIsoDate(offsetDays);
  const events = (data.value || []).map(event => ({
    id: event.id,
    subject: event.subject || "(no subject)",
    start: event.start,
    end: event.end,
    isAllDay: Boolean(event.isAllDay),
    showAs: event.showAs || "",
    location: event.location?.displayName || "",
    organizer: event.organizer?.emailAddress?.name || "",
    isOnlineMeeting: Boolean(event.isOnlineMeeting),
    onlineMeetingUrl: event.onlineMeeting?.joinUrl || event.onlineMeetingUrl || parseTeamsJoinUrl(event.bodyPreview || event.body?.content || ""),
    webLink: event.webLink || outlookCalendarItemUrl(event.id),
    preview: cleanHtml(event.bodyPreview || event.body?.content || "")
  })).filter(event => {
    if (event.isAllDay) {
      const startDate = String(event.start?.dateTime || "").slice(0, 10);
      const endDate = String(event.end?.dateTime || "").slice(0, 10);
      return targetDate >= startDate && targetDate < endDate;
    }
    return localDateFromEvent(event.start) === targetDate;
  });
  return markConflicts(events);
}

function parseTeamsJoinUrl(value = "") {
  const decoded = String(value)
    .replace(/&amp;/g, "&")
    .replace(/&#x3a;/gi, ":")
    .replace(/&#58;/g, ":");
  const match = decoded.match(/https:\/\/teams\.microsoft\.com\/(?:meet|l\/meetup-join)\/[^\s<>"']+/i);
  return match ? match[0].replace(/[),.;]+$/, "") : "";
}

function outlookCalendarItemUrl(id) {
  return id ? `https://outlook.office.com/calendar/item/${encodeURIComponent(id)}` : "";
}

function graphDate(eventDateTime) {
  const value = eventDateTime?.dateTime;
  if (!value) return null;
  const suffix = eventDateTime.timeZone === "UTC" && !/[zZ]|[+-]\d\d:\d\d$/.test(value) ? "Z" : "";
  return new Date(`${value}${suffix}`);
}

function localDateFromEvent(eventDateTime) {
  const date = graphDate(eventDateTime);
  if (!date || Number.isNaN(date.getTime())) return String(eventDateTime?.dateTime || "").slice(0, 10);
  const pad = number => String(number).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

function eventTimeValue(event, field) {
  const date = graphDate(event[field]);
  return date ? date.getTime() : 0;
}

function markConflicts(events) {
  return events.map((event, index) => {
    if (event.isAllDay) return { ...event, hasConflict: false };
    const start = eventTimeValue(event, "start");
    const end = eventTimeValue(event, "end");
    const hasConflict = events.some((other, otherIndex) => {
      if (index === otherIndex || other.isAllDay) return false;
      const otherStart = eventTimeValue(other, "start");
      const otherEnd = eventTimeValue(other, "end");
      return start < otherEnd && end > otherStart;
    });
    return { ...event, hasConflict };
  });
}

async function fetchTodaySummary() {
  const [meetingsToday, meetingsTomorrow, tasks] = await Promise.all([
    fetchCalendarDay(0).catch(error => ({ error: error.message, items: [] })),
    fetchCalendarDay(1).catch(error => ({ error: error.message, items: [] })),
    getTasks()
  ]);
  const todayItems = Array.isArray(meetingsToday) ? meetingsToday : [];
  const tomorrowItems = Array.isArray(meetingsTomorrow) ? meetingsTomorrow : [];
  const todayFocusRecommendations = await generateFocusRecommendations(todayItems, todayItems, tomorrowItems, tasks, "today").catch(() => []);
  const tomorrowFocusRecommendations = await generateFocusRecommendations(tomorrowItems, todayItems, tomorrowItems, tasks, "tomorrow").catch(() => []);
  const prep = await generateTomorrowPrep(tomorrowItems, tomorrowFocusRecommendations).catch(() => []);
  return {
    meetingsToday: todayItems,
    meetingsTodayError: meetingsToday.error || null,
    meetingsTomorrow: Array.isArray(meetingsTomorrow) ? meetingsTomorrow : [],
    meetingsTomorrowError: meetingsTomorrow.error || null,
    focusRecommendations: todayFocusRecommendations,
    tomorrowFocusRecommendations,
    tomorrowPrep: prep,
    tasks
  };
}

async function generateFocusRecommendations(focusSourceMeetings, meetingsToday, meetingsTomorrow, tasks = [], horizon = "today") {
  const focusBlocks = (focusSourceMeetings || []).filter(isFocusTime);
  if (!focusBlocks.length) return [];
  const [teamsSignals, sharedLinks] = await Promise.all([
    getFocusTeamsSignals().catch(() => []),
    fetchSharedFileLinks().catch(() => [])
  ]);
  return focusBlocks.slice(0, 2).map((focus, index) => ({
    meetingId: focus.id || `focus-${index}`,
    subject: focus.subject || "Focus time",
    bullets: fallbackFocusBullets(horizon === "tomorrow" ? meetingsTomorrow : meetingsToday, tasks, horizon, teamsSignals, sharedLinks)
  }));
}

function isFocusTime(meeting) {
  return !meeting.isAllDay && /\bfocus\s*time\b/i.test(meeting.subject || "");
}

function summarizeMeetingsForFocus(meetings) {
  return (meetings || [])
    .filter(meeting => !meeting.isAllDay && !/\b(oof|out of office|pto|vacation|holiday)\b/i.test(meeting.subject || ""))
    .slice(0, 10)
    .map(meeting => ({
      subject: meeting.subject,
      organizer: meeting.organizer,
      start: meeting.start,
      location: meeting.location,
      hasConflict: meeting.hasConflict
    }));
}

async function getFocusOutlookSignals() {
  const cache = state.cache.outlook.data?.length ? state.cache.outlook.data : await fetchOutlook();
  return cache.slice(0, 10).map(message => ({
    from: message.from?.name || message.from?.address,
    subject: message.subject,
    preview: message.preview,
    isMentioned: message.isMentioned,
    isExternal: message.isExternal,
    isCustomer: message.isCustomer,
    receivedDateTime: message.receivedDateTime
  }));
}

async function getFocusTeamsSignals() {
  const teamsData = state.cache.teams.data?.chats ? state.cache.teams.data : await fetchTeams();
  const chats = (teamsData.chats || []).slice(0, 12);
  const signals = [];
  for (const chat of chats) {
    const preview = `${chat.topic || ""} ${chat.preview || ""}`;
    if (/blog|video|deck|resource|link|shared|learn|read|watch|announcement|sizzle|deep dive|faq|customer story/i.test(preview)) {
      signals.push({
        chat: chat.topic || chat.members?.join(", ") || "Teams chat",
        from: "",
        text: cleanTeamsResourceText(chat.preview || "").slice(0, 500),
        when: chat.lastUpdatedDateTime
      });
    }
    try {
      const messages = await fetchTeamsMessages(chat.id);
      for (const message of messages.slice(-10)) {
        const text = cleanTeamsResourceText(message.content || "");
        if (/blog|video|deck|resource|link|shared|learn|read|watch|announcement|sizzle|deep dive|faq|customer story|aka\.ms|youtube|seismic|sharepoint/i.test(text)) {
          signals.push({
            chat: chat.topic || chat.members?.join(", ") || "Teams chat",
            from: message.from || "",
            text: text.slice(0, 800),
            when: message.createdDateTime
          });
        }

        function cleanTeamsResourceText(value = "") {
          return cleanHtml(String(value || "")
            .replace(/<\/li>\s*<li/gi, "; <li")
            .replace(/<br\s*\/?>/gi, "; ")
            .replace(/<\/p>\s*<p/gi, "; <p"))
            .replace(/\s+/g, " ")
            .trim();
        }
      }
    } catch {
      // keep preview signals
    }
    if (signals.length >= 12) break;
  }
  return signals.slice(0, 12);
}

function fallbackFocusBullets(priorityMeetings, tasks = [], horizon = "today", teamsSignals = [], sharedLinks = []) {
  const customer = (priorityMeetings || []).find(meeting => /customer|brief|sync|roadmap|review|ama|planning|hackathon|simulation/i.test(meeting.subject || ""));
  const task = (tasks || []).find(item => !item.completed);
  const teamsResource = [...(teamsSignals || [])]
    .filter(signal => /blog|video|deck|resource|announcement|sizzle|deep dive|faq|customer story|aka\.ms|seismic|sharepoint/i.test(`${signal.chat || ""} ${signal.text || ""}`))
    .sort((a, b) => teamResourceScore(b) - teamResourceScore(a))[0];
  const sharedResource = (sharedLinks || []).find(link => link.source === "teams") || (sharedLinks || [])[0];
  return [
    customer ? `${horizon === "tomorrow" ? "Prepare tomorrow's ask, decision, or follow-up for" : "Advance the next action or decision for"} "${customer.subject}".` : "Clear customer or @mention follow-ups before starting new work.",
    teamsResource
      ? `Review the resources shared in ${teamsResource.chat}${teamsResource.from ? ` by ${teamsResource.from}` : ""}: ${summarizeSignalText(teamsResource.text)}.`
      : sharedResource
        ? `Review shared ${sharedResource.type || "resource"} "${sharedResource.name}" from ${sharedResource.context || sharedResource.source}.`
        : task ? `Make progress on task: ${task.title}.` : "Review recent shared files and links for anything requiring a response.",
    "Reserve the final few minutes to write down follow-ups and move completed emails to the right customer folders."
  ].slice(0, 3);
}

function summarizeSignalText(text = "") {
  return String(text)
    .replace(/\s+/g, " ")
    .replace(/^Yesterday's launch resources provide a ton more information if you need it:\s*/i, "")
    .slice(0, 180)
    .trim();
}

function teamResourceScore(signal = {}) {
  const value = `${signal.chat || ""} ${signal.text || ""}`.toLowerCase();
  let score = 0;
  if (!/^chat$/i.test(signal.chat || "")) score += 5;
  if (/sdeat|aaron/.test(value)) score += 8;
  if (/aka\.ms|https?:\/\//.test(value)) score += 10;
  if (/blog|video|sizzle|deep dive|faq|customer story|announcement/.test(value)) score += 10;
  if (/deck|pptx|sharepoint|seismic/.test(value)) score += 6;
  return score;
}

async function generateTomorrowPrep(meetings, focusRecommendations = []) {
  const candidates = meetings.filter(meeting =>
    !meeting.isAllDay &&
    !isFocusTime(meeting) &&
    !/\b(oof|out of office|pto|vacation|holiday)\b/i.test(meeting.subject || "")
  ).slice(0, 6);
  const prep = candidates.map(meeting => ({
    meetingId: meeting.id,
    subject: meeting.subject,
    bullets: meetingPrepBullets(meeting)
  }));
  if (focusRecommendations.length) {
    prep.unshift({
      meetingId: "tomorrow-focus-recommendations",
      subject: "Recommended focus priorities for tomorrow",
      bullets: [...new Set(focusRecommendations.flatMap(item => item.bullets))].slice(0, 4)
    });
  }
  return prep;
}

function meetingPrepBullets(meeting) {
  const subject = String(meeting.subject || "this meeting");
  const bullets = [
    `Review the invite and any recent messages related to "${subject}".`,
    meeting.organizer ? `Be ready with questions or decisions for ${meeting.organizer}.` : "Identify the decision, ask, or follow-up you want to drive.",
    meeting.hasConflict ? "Resolve the calendar conflict or decide which meeting to prioritize." : "Prepare any customer, project, or status updates you may need."
  ];
  return bullets.slice(0, 3);
}

async function saveShortcuts(rows) {
  await writeJsonFile(SHORTCUTS_PATH, rows);
}

async function getNotes() {
  const rows = await readJsonFile(NOTES_PATH, []);
  return Array.isArray(rows) ? rows : [];
}

async function saveNotes(rows) {
  await writeJsonFile(NOTES_PATH, rows);
}

function openShortcutTarget(target) {
  const value = String(target || "").trim();
  if (/^https?:\/\//i.test(value)) {
    return { clientOpen: true, target: value };
  }
  const ext = path.extname(value).toLowerCase();
  const isCopilotCli = /\\copilot\.exe$/i.test(value);
  const child = isCopilotCli
    ? spawn("wt.exe", ["new-tab", "--title", "Copilot CLI", value], { detached: true, stdio: "ignore", windowsHide: false })
    : ext === ".exe"
      ? spawn(value, [], { detached: true, stdio: "ignore", windowsHide: false })
    : spawn("powershell.exe", ["-NoProfile", "-Command", "Start-Process -LiteralPath $env:DAILY_HUB_SHORTCUT_TARGET"], {
        detached: true,
        stdio: "ignore",
        windowsHide: false,
        env: { ...process.env, DAILY_HUB_SHORTCUT_TARGET: value }
      });
  child.unref();
  return { ok: true };
}

function startShortcutBrowse() {
  const id = `browse-${Date.now()}-${Math.random().toString(16).slice(2)}`;
  const resultPath = path.join(DATA_DIR, `${id}.json`);
  const script = [
    "$ErrorActionPreference='Stop'",
    "Add-Type -AssemblyName System.Windows.Forms | Out-Null",
    "$dlg = New-Object System.Windows.Forms.OpenFileDialog",
    "$dlg.Title = 'Daily Hub - Choose shortcut target'",
    "$dlg.InitialDirectory = [Environment]::GetFolderPath('UserProfile')",
    "$dlg.Filter = 'Apps, shortcuts, and files (*.exe;*.lnk;*.url;*.cmd;*.bat;*.doc;*.docx;*.xls;*.xlsx;*.ppt;*.pptx)|*.exe;*.lnk;*.url;*.cmd;*.bat;*.doc;*.docx;*.xls;*.xlsx;*.ppt;*.pptx|All files (*.*)|*.*'",
    "$dlg.CheckFileExists = $true",
    "$owner = New-Object System.Windows.Forms.Form",
    "$owner.TopMost = $true",
    "$owner.ShowInTaskbar = $false",
    "$result = @{ cancelled = $true }",
    "if ($dlg.ShowDialog($owner) -eq [System.Windows.Forms.DialogResult]::OK) { $result = @{ cancelled = $false; target = $dlg.FileName; name = [IO.Path]::GetFileNameWithoutExtension($dlg.FileName) } }",
    "$result | ConvertTo-Json -Compress | Set-Content -LiteralPath $env:DAILY_HUB_BROWSE_RESULT -Encoding UTF8"
  ].join("; ");
  const child = spawn("powershell.exe", ["-STA", "-NoProfile", "-Command", script], {
    detached: true,
    stdio: "ignore",
    windowsHide: false,
    env: { ...process.env, DAILY_HUB_BROWSE_RESULT: resultPath }
  });
  child.unref();
  return { id };
}

async function readShortcutBrowseResult(id) {
  const safeId = String(id || "").replace(/[^a-zA-Z0-9_.-]/g, "");
  if (!safeId) return null;
  const file = path.join(DATA_DIR, `${safeId}.json`);
  try {
    const result = JSON.parse(await fsp.readFile(file, "utf8"));
    await fsp.unlink(file).catch(() => {});
    return result;
  } catch {
    return null;
  }
}

async function aiCompose(kind, context, instruction = "") {
  const source = kind === "teams" ? "Teams message" : "email";
  const prompt = [
    `Draft a concise, professional reply to this ${source}.`,
    "Return only the reply text. Do not send it.",
    instruction ? `User instruction: ${instruction}` : "",
    "Context:",
    JSON.stringify(context, null, 2).slice(0, 12_000)
  ].filter(Boolean).join("\n\n");
  const stdout = await workiqAsk(prompt, { timeout: 120_000, maxBuffer: 4 * 1024 * 1024 });
  return { draft: cleanAiText(stdout) };
}

async function aiRewrite(kind, text, instruction = "") {
  const draft = String(text || "").trim();
  if (!draft) return { draft: "" };
  const prompt = [
    "You are rewriting an existing draft that is already provided below.",
    "Do not ask the user to paste anything. Do not explain your changes.",
    `Output only the rewritten ${kind === "teams" ? "Teams message" : "email body"}.`,
    "Keep it natural, concise, and in Joe's friendly professional voice.",
    instruction ? `Additional instruction: ${instruction}` : "",
    "<draft>",
    draft,
    "</draft>"
  ].filter(Boolean).join("\n\n");
  const stdout = await workiqAsk(prompt, { timeout: 120_000, maxBuffer: 4 * 1024 * 1024 });
  const rewritten = cleanAiText(stdout);
  const finalDraft = looksLikeRewriteFailure(rewritten) ? rewriteFallback(draft) : rewritten;
  return { draft: polishCasualGreeting(finalDraft) };
}

async function aiDraftTeamsIntent(intent, person) {
  const prompt = [
    "Compose a short, natural Microsoft Teams chat message in Joe's voice.",
    "Return only the message text. Do not include quotation marks.",
    `Recipient: ${person.displayName || person.email}`,
    `Intent: ${intent}`
  ].join("\n\n");
  const stdout = await workiqAsk(prompt, { timeout: 120_000, maxBuffer: 4 * 1024 * 1024 });
  return { draft: cleanAiText(stdout) };
}

function resolvePersonFromIntent(intent, people) {
  const lower = String(intent || "").toLowerCase();
  const scored = people.map(person => {
    const name = String(person.displayName || person.name || "").toLowerCase();
    const email = String(person.email || "").toLowerCase();
    const tokens = name.split(/\s+/).filter(Boolean);
    let score = 0;
    if (name && lower.includes(name)) score += 100;
    if (email && lower.includes(email)) score += 100;
    for (const token of tokens) if (token.length > 2 && lower.includes(token)) score += 20;
    return { person, score };
  }).filter(item => item.score > 0).sort((a, b) => b.score - a.score);
  return scored[0]?.person || null;
}

function fingerprint(data) {
  if (Array.isArray(data)) {
    return JSON.stringify(data.map(item => item.id || item.name || item.lastUpdatedDateTime));
  }
  return JSON.stringify(data);
}

async function refreshCache(key, loader) {
  if (state.refreshInFlight.has(key)) return state.cache[key];
  state.refreshInFlight.add(key);
  try {
    const data = await loader();
    const fp = fingerprint(data);
    const previous = state.cache[key].fingerprint;
    state.cache[key] = { data, error: null, updatedAt: new Date().toISOString(), fingerprint: fp };
    if (previous && previous !== fp) broadcast({ type: "update", tile: key, data });
  } catch (error) {
    state.cache[key].error = error.message;
    broadcast({ type: "error", tile: key, message: error.message });
  } finally {
    state.refreshInFlight.delete(key);
  }
  return state.cache[key];
}

function broadcast(event) {
  const payload = `event: ${event.type || "message"}\ndata: ${JSON.stringify(event)}\n\n`;
  for (const res of state.clients) res.write(payload);
}

function withTimeout(promise, ms, message) {
  let timer;
  const timeout = new Promise((_, reject) => {
    timer = setTimeout(() => reject(new Error(message || `Timed out after ${Math.round(ms / 1000)}s`)), ms);
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

function startPolling() {
  const jobs = [
    ["outlook", fetchOutlook, config.polling.outlookMs, 5_000],
    ["teams", fetchTeams, config.polling.teamsMs, 20_000],
    ["today", fetchTodaySummary, config.polling.todayMs, 35_000],
    ["files", fetchRecentFiles, config.polling.filesMs, 50_000],
    ["people", fetchPeople, config.polling.peopleMs, 65_000],
    ["skills", fetchSkills, config.polling.skillsMs, 80_000]
  ];
  console.log("Daily Hub background polling enabled with staggered single-flight refreshes.");
  for (const [key, loader, interval, initialDelay] of jobs) {
    state.timers.push(setTimeout(() => {
      refreshCache(key, loader);
      state.timers.push(setInterval(() => refreshCache(key, loader), interval));
    }, initialDelay));
  }
}

async function routeApi(req, res, url) {
  if (url.pathname === "/api/events") {
    res.writeHead(200, {
      "content-type": "text/event-stream",
      "cache-control": "no-store",
      connection: "keep-alive"
    });
    res.write(`event: hello\ndata: ${JSON.stringify({ ok: true })}\n\n`);
    state.clients.add(res);
    req.on("close", () => state.clients.delete(res));
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/config") {
    sendJson(res, 200, { automation: config.automation, polling: config.polling });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/trust/inventory") {
    sendJson(res, 200, await trustInventory());
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/trust/export") {
    const inventory = await trustInventory();
    const data = {};
    for (const entry of TRUST_DATA_FILES) data[entry.key] = await readJsonFile(entry.file, []);
    sendJson(res, 200, { exportedAt: new Date().toISOString(), inventory, data });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/trust/clear") {
    const body = await readBody(req);
    const target = String(body.target || "");
    if (target === "cache") {
      for (const key of Object.keys(state.cache)) state.cache[key] = { data: Array.isArray(state.cache[key].data) ? [] : {}, error: null, updatedAt: null, fingerprint: "" };
      sendJson(res, 200, { ok: true });
      return;
    }
    const entry = TRUST_DATA_FILES.find(item => item.key === target);
    if (!entry) return sendJson(res, 400, { error: "Unknown clear target" });
    await writeJsonFile(entry.file, []);
    sendJson(res, 200, { ok: true });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/trust/workiq-eula") {
    await ensureWorkIqEulaAccepted();
    sendJson(res, 200, { ok: true });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/today") {
    await refreshCache("today", fetchTodaySummary);
    sendJson(res, 200, state.cache.today);
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/tasks") {
    const body = await readBody(req);
    const title = String(body.title || "").trim();
    if (!title) return sendJson(res, 400, { error: "title is required" });
    const rows = await getTasks();
    rows.unshift({ id: `task-${Date.now()}`, title, completed: false, createdAt: new Date().toISOString() });
    await saveTasks(rows);
    sendJson(res, 200, { data: rows });
    return;
  }

  const taskMatch = url.pathname.match(/^\/api\/tasks\/([^/]+)\/(toggle|delete)$/);
  if (req.method === "POST" && taskMatch) {
    const id = decodeURIComponent(taskMatch[1]);
    const action = taskMatch[2];
    const rows = await getTasks();
    const next = action === "delete"
      ? rows.filter(task => task.id !== id)
      : rows.map(task => task.id === id ? { ...task, completed: !task.completed } : task);
    await saveTasks(next);
    sendJson(res, 200, { data: next });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/config/automation") {
    const body = await readBody(req);
    const next = {
      outlook: body.outlook || config.automation.outlook,
      teams: body.teams || config.automation.teams,
      outlookSignature: String(body.outlookSignature ?? config.automation.outlookSignature ?? ""),
      teamsSignature: String(body.teamsSignature ?? config.automation.teamsSignature ?? ""),
      allowAutoSend: Boolean(body.allowAutoSend && config.automation.allowAutoSend)
    };
    if (!["off", "suggest", "auto"].includes(next.outlook)) next.outlook = "suggest";
    if (!["off", "suggest", "auto"].includes(next.teams)) next.teams = "suggest";
    config.automation = next;
    await fsp.writeFile(CONFIG_PATH, JSON.stringify(config, null, 2));
    sendJson(res, 200, { automation: config.automation });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/outlook/messages") {
    await refreshCache("outlook", fetchOutlook);
    sendJson(res, 200, state.cache.outlook);
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/outlook/folders") {
    sendJson(res, 200, { data: await listMailFolders() });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/outlook/folders/search") {
    sendJson(res, 200, { data: await searchMailFolders(url.searchParams.get("q") || "") });
    return;
  }

  const folderChildrenMatch = url.pathname.match(/^\/api\/outlook\/folders\/(.+?)\/children$/);
  if (req.method === "GET" && folderChildrenMatch) {
    const parentId = decodeURIComponent(folderChildrenMatch[1]);
    const parentPath = url.searchParams.get("path") || "Inbox";
    const depth = Number(url.searchParams.get("depth") || 1);
    sendJson(res, 200, { data: await fetchMailFolderChildren(parentId, parentPath, depth) });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/outlook/suggestions") {
    const messages = state.cache.outlook.data?.length ? state.cache.outlook.data : await fetchOutlook();
    sendJson(res, 200, await suggestEmailActions(messages));
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/outlook/suggestions/feedback") {
    const body = await readBody(req);
    const rows = await getEmailFeedback();
    rows.unshift({
      id: body.id || "",
      subject: body.subject || "",
      suggestedAction: body.action || "",
      reason: body.reason || "",
      createdAt: new Date().toISOString()
    });
    await saveEmailFeedback(rows);
    sendJson(res, 200, { ok: true });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/outlook/send") {
    const body = await readBody(req);
    sendJson(res, 200, await sendEmailMessage(body));
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/ai/rewrite") {
    const body = await readBody(req);
    sendJson(res, 200, await aiRewrite(body.kind || "email", body.text || "", body.instruction || ""));
    return;
  }

  const messageMatch = url.pathname.match(/^\/api\/outlook\/messages\/(.+?)(?:\/(reply|read|delete|move|compose|meeting-respond|process-cancellation))?$/);
  if (messageMatch) {
    const id = decodeURIComponent(messageMatch[1]);
    const action = messageMatch[2];
    if (req.method === "GET" && !action) {
      try {
        return sendJson(res, 200, await fetchMessage(id));
      } catch {
        const fallback = (state.cache.outlook.data || []).find(message => message.id === id);
        if (fallback) return sendJson(res, 200, { ...fallback, body: { contentType: "text", content: fallback.preview || "" } });
        return sendJson(res, 200, {
          id,
          subject: "(message detail unavailable)",
          body: { contentType: "text", content: "" },
          isMeetingRequest: false,
          isMeetingCancellation: false
        });
      }
    }
    const body = await readBody(req);
    if (req.method === "POST" && action === "reply") return sendJson(res, 200, await replyToMessage(id, body.comment || ""));
    if (req.method === "POST" && action === "read") return sendJson(res, 200, await updateMessage(id, { isRead: true }));
    if (req.method === "POST" && action === "delete") return sendJson(res, 200, await deleteMessage(id));
    if (req.method === "POST" && action === "move") return sendJson(res, 200, await moveMessage(id, body.destinationId || body.folderId || body.folder, body.destinationPath || ""));
    if (req.method === "POST" && action === "meeting-respond") return sendJson(res, 200, await respondToMeetingMessage(id, body.response, body.sendResponse, body.comment || ""));
    if (req.method === "POST" && action === "process-cancellation") return sendJson(res, 200, await processMeetingCancellation(id));
    if (req.method === "POST" && action === "compose") {
      const message = await fetchMessage(id);
      return sendJson(res, 200, await aiCompose("outlook", message, body.instruction || ""));
    }
  }

  if (req.method === "GET" && url.pathname === "/api/teams/chats") {
    await refreshCache("teams", fetchTeams);
    sendJson(res, 200, state.cache.teams);
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/teams/teams") {
    sendJson(res, 200, { data: await fetchTeamsList() });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/teams/channels-browser") {
    sendJson(res, 200, await fetchTeamsWithChannels());
    return;
  }

  const teamChannelsMatch = url.pathname.match(/^\/api\/teams\/teams\/([^/]+)\/channels$/);
  if (req.method === "GET" && teamChannelsMatch) {
    sendJson(res, 200, { data: await fetchTeamChannels(decodeURIComponent(teamChannelsMatch[1])), followed: await getFollowedChannels() });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/teams/followed-channels") {
    sendJson(res, 200, { data: await getFollowedChannels() });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/teams/followed-channels") {
    const body = await readBody(req);
    const rows = await getFollowedChannels();
    const key = `${body.teamId}:${body.channelId}`;
    const without = rows.filter(row => `${row.teamId}:${row.channelId}` !== key);
    const next = body.follow
      ? [...without, {
          teamId: body.teamId,
          teamName: body.teamName,
          channelId: body.channelId,
          channelName: body.channelName
        }]
      : without;
    await saveFollowedChannels(next);
    await refreshCache("teams", fetchTeams);
    sendJson(res, 200, { data: next });
    return;
  }

  const chatMatch = url.pathname.match(/^\/api\/teams\/chats\/(.+?)(?:\/(messages|send|compose))?$/);
  if (chatMatch) {
    const chatId = decodeURIComponent(chatMatch[1]);
    const action = chatMatch[2];
    if (req.method === "GET" && action === "messages") return sendJson(res, 200, { data: await fetchTeamsMessages(chatId) });
    const body = await readBody(req);
    if (req.method === "POST" && action === "send") return sendJson(res, 200, await withTimeout(sendTeamsMessage(chatId, body.content || ""), 30_000, "Teams send timed out after 30s"));
    if (req.method === "POST" && action === "compose") {
      const messages = await fetchTeamsMessages(chatId);
      return sendJson(res, 200, await aiCompose("teams", messages.slice(-8), body.instruction || ""));
    }
  }

    if (req.method === "POST" && url.pathname === "/api/teams/direct-send") {
      const body = await readBody(req);
      sendJson(res, 200, await withTimeout(sendTeamsDirect(body.email, body.content || ""), 30_000, "Teams direct send timed out after 30s"));
      return;
    }

    if (req.method === "POST" && url.pathname === "/api/teams/channel-reply") {
      const body = await readBody(req);
      sendJson(res, 200, await withTimeout(replyToChannelMessage(body), 30_000, "Teams channel reply timed out after 30s"));
      return;
    }

    if (req.method === "POST" && url.pathname === "/api/teams/channel-compose") {
      const body = await readBody(req);
      sendJson(res, 200, await aiComposeChannelReply(body.context || {}, body.instruction || ""));
      return;
    }

    const channelThreadMatch = url.pathname.match(/^\/api\/teams\/channels\/(.+?)\/(.+?)\/messages\/(.+?)\/thread$/);
    if (req.method === "GET" && channelThreadMatch) {
      sendJson(res, 200, await fetchChannelThread(
        decodeURIComponent(channelThreadMatch[1]),
        decodeURIComponent(channelThreadMatch[2]),
        decodeURIComponent(channelThreadMatch[3])
      ));
      return;
    }

    if (req.method === "POST" && url.pathname === "/api/teams/quick-compose") {
      const body = await readBody(req);
      const intent = String(body.intent || "").trim();
      if (!intent) return sendJson(res, 400, { error: "intent is required" });
      const people = normalizePeople(await getPeopleRows());
      const person = resolvePersonFromIntent(intent, people);
      if (!person?.email) return sendJson(res, 404, { error: "Could not resolve a recipient from People. Try including their full name or email." });
      const draft = await aiDraftTeamsIntent(intent, person);
      sendJson(res, 200, { ...draft, person });
      return;
    }

    const chatPinMatch = url.pathname.match(/^\/api\/teams\/chats\/(.+?)\/(pin|unpin)$/);
    if (req.method === "POST" && chatPinMatch) {
      const chatId = decodeURIComponent(chatPinMatch[1]);
      const action = chatPinMatch[2];
      const prefs = await getTeamsPrefs();
      prefs.pinnedChats = action === "pin"
        ? [...new Set([chatId, ...prefs.pinnedChats])]
        : prefs.pinnedChats.filter(id => id !== chatId);
      await saveTeamsPrefs(prefs);
      await refreshCache("teams", fetchTeams);
      sendJson(res, 200, state.cache.teams);
      return;
    }

  if (req.method === "GET" && url.pathname === "/api/files/recent") {
    await refreshCache("files", fetchRecentFiles);
    sendJson(res, 200, state.cache.files);
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/files/hidden") {
    const prefs = await getFilePrefs();
    sendJson(res, 200, { hidden: prefs.hidden });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/files/prefs") {
    const body = await readBody(req);
    const key = String(body.key || "").toLowerCase();
    if (!key) return sendJson(res, 400, { error: "key is required" });
    const prefs = await getFilePrefs();
    if (body.action === "hide") {
      prefs.hidden = [...new Set([...prefs.hidden, key])];
      prefs.pinned = prefs.pinned.filter(item => item !== key);
    } else if (body.action === "pin") {
      prefs.pinned = [...new Set([key, ...prefs.pinned])];
      prefs.hidden = prefs.hidden.filter(item => item !== key);
    } else if (body.action === "unpin") {
      prefs.pinned = prefs.pinned.filter(item => item !== key);
    } else if (body.action === "restoreHidden") {
      prefs.hidden = prefs.hidden.filter(item => item !== key);
    } else {
      return sendJson(res, 400, { error: "unknown action" });
    }
    await writeJsonFile(FILE_PREFS_PATH, prefs);
    await refreshCache("files", fetchRecentFiles);
    sendJson(res, 200, { ok: true, prefs });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/people") {
    await refreshCache("people", fetchPeople);
    sendJson(res, 200, state.cache.people);
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/people/reorder") {
    const body = await readBody(req);
    const rows = reorderRows(await getPeopleRows(), Array.isArray(body.order) ? body.order : []);
    await writeJsonFile(PEOPLE_PATH, rows);
    await refreshCache("people", fetchPeople);
    sendJson(res, 200, { data: normalizePeople(rows) });
    return;
  }

  const peopleMoveMatch = url.pathname.match(/^\/api\/people\/([^/]+)\/move$/);
  if (req.method === "POST" && peopleMoveMatch) {
    const id = decodeURIComponent(peopleMoveMatch[1]);
    const body = await readBody(req);
    const rows = moveItem(await getPeopleRows(), id, body.direction === "up" ? "up" : "down");
    await writeJsonFile(PEOPLE_PATH, rows);
    await refreshCache("people", fetchPeople);
    sendJson(res, 200, { data: normalizePeople(rows) });
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/skills") {
    await refreshCache("skills", fetchSkills);
    sendJson(res, 200, state.cache.skills);
    return;
  }

  if (req.method === "GET" && url.pathname === "/api/shortcuts") {
    sendJson(res, 200, { data: await getShortcuts() });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/shortcuts/reorder") {
    const body = await readBody(req);
    const rows = reorderRows(await getShortcuts(), Array.isArray(body.order) ? body.order : []);
    await saveShortcuts(rows);
    sendJson(res, 200, { data: rows });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/shortcuts/browse") {
    sendJson(res, 200, { pending: true, ...startShortcutBrowse() });
    return;
  }

  const browseResultMatch = url.pathname.match(/^\/api\/shortcuts\/browse\/([^/]+)$/);
  if (req.method === "GET" && browseResultMatch) {
    const result = await readShortcutBrowseResult(decodeURIComponent(browseResultMatch[1]));
    sendJson(res, 200, result || { pending: true });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/shortcuts") {
    const body = await readBody(req);
    if (!body.name || !body.target) return sendJson(res, 400, { error: "name and target are required" });
    const rows = await getShortcuts();
    const target = await resolveShortcutTarget(body.target);
    const item = {
      id: `sc-${Date.now()}`,
      name: String(body.name).trim(),
      target,
      icon: shortcutIcon(target),
      iconData: await shortcutIconData(target),
      createdAt: new Date().toISOString()
    };
    rows.unshift(item);
    await saveShortcuts(rows);
    sendJson(res, 200, { data: rows });
    return;
  }

  const shortcutUpdateMatch = url.pathname.match(/^\/api\/shortcuts\/([^/]+)\/update$/);
  if (req.method === "POST" && shortcutUpdateMatch) {
    const id = decodeURIComponent(shortcutUpdateMatch[1]);
    const body = await readBody(req);
    const rows = await getShortcuts();
    const next = [];
    for (const row of rows) {
      if (row.id !== id) {
        next.push(row);
        continue;
      }
      const target = await resolveShortcutTarget(body.target || row.target);
      next.push({
          ...row,
          name: String(body.name || row.name).trim(),
          target,
          icon: shortcutIcon(target),
          iconData: await shortcutIconData(target),
          updatedAt: new Date().toISOString()
        });
    }
    await saveShortcuts(next);
    sendJson(res, 200, { data: next });
    return;
  }

  const shortcutMoveMatch = url.pathname.match(/^\/api\/shortcuts\/([^/]+)\/move$/);
  if (req.method === "POST" && shortcutMoveMatch) {
    const id = decodeURIComponent(shortcutMoveMatch[1]);
    const body = await readBody(req);
    const rows = moveItem(await getShortcuts(), id, body.direction === "up" ? "up" : "down");
    await saveShortcuts(rows);
    sendJson(res, 200, { data: rows });
    return;
  }

  const shortcutMatch = url.pathname.match(/^\/api\/shortcuts\/([^/]+)\/(open|delete)$/);
  if (shortcutMatch) {
    const id = decodeURIComponent(shortcutMatch[1]);
    const action = shortcutMatch[2];
    const rows = await getShortcuts();
    const item = rows.find(row => row.id === id);
    if (!item) return sendJson(res, 404, { error: "shortcut not found" });
    if (req.method === "POST" && action === "open") {
      sendJson(res, 200, openShortcutTarget(item.target));
      return;
    }

    if (req.method === "POST" && action === "delete") {
      const next = rows.filter(row => row.id !== id);
      await saveShortcuts(next);
      sendJson(res, 200, { data: next });
      return;
    }
  }

  if (req.method === "GET" && url.pathname === "/api/notes") {
    sendJson(res, 200, { data: await getNotes() });
    return;
  }

  if (req.method === "POST" && url.pathname === "/api/notes") {
    const body = await readBody(req);
    const text = String(body.text || "").trim();
    if (!text) return sendJson(res, 400, { error: "text is required" });
    const rows = await getNotes();
    rows.unshift({ id: `note-${Date.now()}`, text, createdAt: new Date().toISOString() });
    await saveNotes(rows);
    sendJson(res, 200, { data: rows });
    return;
  }

  const noteMatch = url.pathname.match(/^\/api\/notes\/([^/]+)\/(update|delete)$/);
  if (noteMatch) {
    const id = decodeURIComponent(noteMatch[1]);
    const action = noteMatch[2];
    const rows = await getNotes();
    if (req.method === "POST" && action === "delete") {
      const next = rows.filter(row => row.id !== id);
      await saveNotes(next);
      sendJson(res, 200, { data: next });
      return;
    }
    if (req.method === "POST" && action === "update") {
      const body = await readBody(req);
      const next = rows.map(row => row.id === id ? { ...row, text: String(body.text || "").trim(), updatedAt: new Date().toISOString() } : row);
      await saveNotes(next.filter(row => row.text));
      sendJson(res, 200, { data: next.filter(row => row.text) });
      return;
    }
  }

  if (req.method === "POST" && url.pathname === "/api/skills/launch") {
    const body = await readBody(req);
    if (!body.skill) return sendJson(res, 400, { error: "skill is required" });
    if (body.runtime === "scout") {
      return sendJson(res, 200, await prepareScoutSkill(body));
    }
    sendJson(res, 200, launchCopilotSkill(body));
    return;
  }

  sendJson(res, 404, { error: "Not found" });
}

function serveStatic(req, res, url) {
  const requested = url.pathname === "/" ? "/index.html" : url.pathname;
  const filePath = path.normalize(path.join(PUBLIC_DIR, requested));
  if (!filePath.startsWith(PUBLIC_DIR)) {
    res.writeHead(403);
    res.end("Forbidden");
    return;
  }
  fs.readFile(filePath, (error, content) => {
    if (error) {
      res.writeHead(404);
      res.end("Not found");
      return;
    }
    const ext = path.extname(filePath).toLowerCase();
    const type = {
      ".html": "text/html; charset=utf-8",
      ".css": "text/css; charset=utf-8",
      ".js": "text/javascript; charset=utf-8",
      ".svg": "image/svg+xml"
    }[ext] || "application/octet-stream";
    res.writeHead(200, {
      "content-type": type,
      "cache-control": "no-store, no-cache, must-revalidate, proxy-revalidate",
      "pragma": "no-cache",
      "expires": "0"
    });
    res.end(content);
  });
}

const server = http.createServer(async (req, res) => {
  const url = new URL(req.url, `http://${req.headers.host}`);
  try {
    if (url.pathname.startsWith("/api/")) {
      await routeApi(req, res, url);
      return;
    }
    serveStatic(req, res, url);
  } catch (error) {
    sendJson(res, 500, { error: error.message });
  }
});

fsp.mkdir(DATA_DIR, { recursive: true })
  .then(async () => {
    startupTrustGuard();
    await ensureWorkIqEulaAccepted();
    startPolling();
    server.listen(config.port, config.host, () => {
      console.log(`Daily Hub running at http://${config.host}:${config.port}`);
    });
  })
  .catch(error => {
    console.error(error);
    process.exit(1);
  });
