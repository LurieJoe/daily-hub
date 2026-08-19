const state = {
  config: null,
  outlook: [],
  emailSuggestions: {},
  teams: [],
  channels: [],
  channelBrowser: [],
  today: { meetingsToday: [], meetingsTomorrow: [], tasks: [] },
  people: [],
  files: [],
  skills: [],
  addedSkills: [],
  skillTileMeta: {},
  shortcuts: [],
  notes: [],
  activeChatId: null,
  selectedChannelMessage: null,
  selectedChannelThread: null,
  pendingMeetingResponse: null,
  pendingMoveMessage: null,
  selectedTodayMeeting: null,
  emailComposeContext: null,
  expandedMoveFolders: new Set(),
  moveFolderSearchTimer: null,
  moveFolderSearchId: 0,
  mailFolders: [],
  activeReminders: [],
  reply: null
};

const $ = selector => document.querySelector(selector);
const THEMES = [
  { id: "dark", label: "Dark", icon: "🌙", color: "#1f1f1f" },
  { id: "light", label: "Light", icon: "☀️", color: "#ffffff" },
  { id: "purple", label: "Purple", icon: "💜", color: "#8b5cf6" },
  { id: "green", label: "Green", icon: "💚", color: "#10b981" },
  { id: "orange", label: "Orange", icon: "🧡", color: "#f97316" },
  { id: "teal", label: "Teal", icon: "💙", color: "#22d3ee" },
  { id: "berry", label: "Berry", icon: "🍇", color: "#c026d3" },
  { id: "cranberry", label: "Cranberry", icon: "🍒", color: "#e11d48" },
  { id: "midnight", label: "Midnight", icon: "🌌", color: "#2563eb" },
  { id: "graphite", label: "Graphite", icon: "◩", color: "#71717a" },
  { id: "system", label: "System", icon: "💻", color: "linear-gradient(135deg, #ffffff 0 50%, #1f1f1f 50% 100%)" }
];
const INBOX_ZERO_MESSAGES = [
  "Inbox Zero Achieved",
  "Enjoy your empty Inbox",
  "All clear — nothing needs your attention",
  "No mail waiting. Nice work.",
  "Inbox clean sweep complete"
];
const DASHBOARD_LAYOUTS_KEY = "daily-hub-dashboard-layouts";
const ACTIVE_DASHBOARD_LAYOUT_KEY = "daily-hub-active-dashboard-layout";
const LEGACY_DASHBOARD_LAYOUT_KEY = "daily-hub-dashboard-freeform-layout";
const LEGACY_DASHBOARD_COLLAPSED_KEY = "daily-hub-dashboard-collapsed-tiles";
const RECENT_MOVE_FOLDERS_KEY = "daily-hub-recent-move-folders";
const SKILL_TILE_META_KEY = "daily-hub-skill-tile-meta";
const MEETING_REMINDERS_KEY = "daily-hub-meeting-reminders";

function escapeHtml(value = "") {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&#039;");
}

async function openChannelMessage(messageId, teamId, channelId) {
  const channel = state.channels.find(item => item.teamId === teamId && item.channelId === channelId);
  const message = channel?.messages?.find(item => item.id === messageId);
  if (!message) return;
  state.selectedChannelMessage = message;
  $("#teams-conversation").innerHTML = `<p class="empty">Loading thread...</p>`;
  let thread = { root: message, replies: [] };
  try {
    thread = await api(`/api/teams/channels/${encodeURIComponent(teamId)}/${encodeURIComponent(channelId)}/messages/${encodeURIComponent(messageId)}/thread`);
  } catch {
    // fall back to cached root message
  }
  const root = thread.root?.content ? thread.root : message;
  const messages = [root, ...(thread.replies || [])];
  state.selectedChannelThread = messages;
  $("#teams-conversation").innerHTML = `
    <div class="item">
      <div class="item-title">
        <span>${escapeHtml(message.teamName)} / ${escapeHtml(message.channelName)}</span>
        <span class="time">${timeAgo(message.createdDateTime)}</span>
      </div>
      <div class="list compact">
        ${messages.map(item => `
          <article class="item">
            <div class="item-title">
              <span>${escapeHtml(item.from || "Unknown")}</span>
              <span class="time">${timeAgo(item.createdDateTime)}</span>
            </div>
            <div class="item-preview">${escapeHtml(stripHtml(item.content || ""))}</div>
          </article>
        `).join("")}
      </div>
      <div class="item-actions">
        <button class="small primary" id="channel-reply">Reply</button>
      </div>
    </div>
  `;
}
function timeAgo(value) {
  if (!value) return "";
  const date = new Date(value);
  const diff = Date.now() - date.getTime();
  const minutes = Math.floor(diff / 60000);
  if (minutes < 1) return "now";
  if (minutes < 60) return `${minutes}m`;
  const hours = Math.floor(minutes / 60);
  if (hours < 24) return `${hours}h`;
  return date.toLocaleDateString([], { month: "short", day: "numeric" });
}

function updatedLabel(value) {
  const label = timeAgo(value);
  if (!label) return "Ready";
  return label === "now" ? "Updated just now" : `Updated ${label} ago`;
}

function openChannelReply() {
  const message = state.selectedChannelMessage;
  if (!message) return;
  state.reply = { kind: "channel", id: message.id, title: `${message.teamName} / ${message.channelName}`, context: { message, thread: state.selectedChannelThread || [message] } };
  $("#reply-kind").textContent = "Channel reply";
  $("#reply-title").textContent = state.reply.title;
  $("#reply-context").textContent = `Replying to ${message.from}`;
  $("#reply-instruction").value = "";
  $("#reply-body").value = "";
  $("#compose-status").textContent = "AI Compose is ready.";
  $("#reply-dialog").showModal();
}

function toast(message) {
  const el = $("#toast");
  el.textContent = message;
  el.classList.add("show");
  clearTimeout(window._toastTimer);
  window._toastTimer = setTimeout(() => el.classList.remove("show"), 2600);
}

function applyPrivacyMode(enabled) {
  document.body.classList.toggle("privacy-mode", enabled);
  localStorage.setItem("daily-hub-privacy-mode", enabled ? "1" : "0");
  $("#privacy-toggle").textContent = enabled ? "Privacy On" : "Privacy Mode";
}

function applyTheme(theme) {
  const resolved = theme === "system"
    ? (window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light")
    : theme;
  document.documentElement.dataset.theme = resolved;
  localStorage.setItem("daily-hub-theme", theme);
}

function renderThemeMenu() {
  $("#theme-menu").innerHTML = THEMES.map(theme => `
    <button class="theme-option" data-theme-choice="${theme.id}">
      <span class="theme-swatch" style="background:${theme.color}"></span>
      <span>${theme.icon} ${theme.label}</span>
    </button>
  `).join("");
}

async function api(path, options = {}) {
  const { timeoutMs, ...fetchOptions } = options;
  const controller = timeoutMs ? new AbortController() : null;
  const timer = timeoutMs ? setTimeout(() => controller.abort(), timeoutMs) : null;
  let response;
  try {
    response = await fetch(path, {
      ...fetchOptions,
      signal: controller?.signal,
      headers: {
        "content-type": "application/json",
        ...(options.headers || {})
      }
    });
  } catch (error) {
    if (error.name === "AbortError") throw new Error(`Request timed out after ${Math.round(timeoutMs / 1000)}s`);
    throw error;
  } finally {
    if (timer) clearTimeout(timer);
  }
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || `HTTP ${response.status}`);
  return data;
}

async function loadConfig() {
  state.config = await api("/api/config");
  $("#outlook-mode").value = state.config.automation.outlook;
  $("#teams-mode").value = state.config.automation.teams;
  $("#outlook-signature").value = state.config.automation.outlookSignature || "";
  $("#teams-signature").value = state.config.automation.teamsSignature || "";
}

async function loadOutlook() {
  $("#outlook-status").textContent = "Refreshing...";
  try {
    const result = await api("/api/outlook/messages");
    if (result.error) throw new Error(result.error);
    state.outlook = result.data || [];
    seedEmailSuggestionFallbacks();
    renderOutlook();
    hydrateMeetingDetails();
    loadEmailSuggestions();
    $("#outlook-status").textContent = result.updatedAt ? updatedLabel(result.updatedAt) : "Ready";
  } catch (error) {
    $("#outlook-status").textContent = "Error";
    $("#outlook-list").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

function renderOutlook() {
  const unread = state.outlook.filter(message => !message.isRead).length;
  $("#outlook-badge").textContent = unread;
  const todayUnread = $("#today-unread");
  if (todayUnread) todayUnread.textContent = unread;
  const emptyMessage = INBOX_ZERO_MESSAGES[Math.floor(Date.now() / 60000) % INBOX_ZERO_MESSAGES.length];
  $("#outlook-list").innerHTML = state.outlook.length ? state.outlook.map(message => `
    <article class="item ${message.isRead ? "" : "unread"}" data-outlook-row="${encodeURIComponent(message.id)}">
      <div class="item-title">
        <span>${escapeHtml(message.from.name)} ${renderMailBadges(message)}</span>
        <span class="time">${timeAgo(message.receivedDateTime)}</span>
      </div>
      <div class="item-subtitle">${escapeHtml(message.subject)}</div>
      ${message.isDeletedMeetingUpdate ? `<div class="item-subtitle meeting-line">Updated meeting surfaced from Deleted Items</div>` : ""}
      ${meetingTimeLine(message) ? `<div class="item-subtitle meeting-line">${escapeHtml(meetingTimeLine(message))}</div>` : ""}
      ${renderEmailSuggestion(message)}
      <div class="item-preview">${escapeHtml(message.preview)}</div>
      <div class="item-actions">
        ${message.isMeetingCancellation ? `
          <button class="small primary" data-meeting-cancel="${encodeURIComponent(message.id)}">Remove canceled meeting</button>
        ` : message.isMeetingRequest ? `
          <button class="small primary" data-meeting-response="${encodeURIComponent(message.id)}" data-response="accept">Accept</button>
          <button class="small ghost" data-meeting-response="${encodeURIComponent(message.id)}" data-response="tentative">Maybe</button>
          <button class="small ghost" data-meeting-response="${encodeURIComponent(message.id)}" data-response="decline">Decline</button>
        ` : `
          <details class="reply-menu">
            <summary class="small primary">Reply</summary>
            <div class="reply-menu-options">
              <button class="small ghost" data-outlook-reply="${encodeURIComponent(message.id)}">Reply</button>
              <button class="small ghost" data-outlook-reply-all="${encodeURIComponent(message.id)}">Reply All</button>
              <button class="small ghost" data-outlook-forward="${encodeURIComponent(message.id)}">Forward</button>
              <button class="small ghost" data-outlook-move="${encodeURIComponent(message.id)}">Move</button>
            </div>
          </details>
        `}
        ${message.isRead ? "" : `<button class="small ghost" data-outlook-read="${encodeURIComponent(message.id)}">${message.isDeletedMeetingUpdate ? "Dismiss update" : "Mark read"}</button>`}
        <button class="small ghost" data-outlook-open="${encodeURIComponent(message.id)}">Open</button>
        ${message.isDeletedMeetingUpdate ? "" : `<button class="small ghost" data-outlook-delete="${encodeURIComponent(message.id)}">Delete</button>`}
      </div>
    </article>
  `).join("") : `<div class="empty inbox-zero"><strong>${escapeHtml(emptyMessage)}</strong><span>🎈</span></div>`;
}

async function hydrateMeetingDetails() {
  const targets = state.outlook.filter(message =>
    (message.isMeetingRequest || message.isMeetingCancellation) && !message.startDateTime
  );
  if (!targets.length) return;
  await Promise.allSettled(targets.map(async message => {
    const detail = await api(`/api/outlook/messages/${encodeURIComponent(message.id)}`);
    Object.assign(message, {
      startDateTime: detail.startDateTime,
      endDateTime: detail.endDateTime,
      isAllDay: detail.isAllDay,
      meetingMessageType: detail.meetingMessageType,
      meetingRequestType: detail.meetingRequestType
    });
  }));
  renderOutlook();
}

function meetingTimeLine(message) {
  if (message.meetingTimeText) return message.meetingTimeText;
  if (!message.startDateTime) return "";
  if (message.isAllDay) return `All day · ${formatMeetingDate(message.startDateTime)}`;
  const start = formatMeetingDateTime(message.startDateTime);
  const end = message.endDateTime ? formatMeetingTimeOnly(message.endDateTime) : "";
  return end ? `${start} – ${end}` : start;
}

function formatMeetingDateTime(eventDateTime) {
  const date = graphDateClient(eventDateTime);
  return date ? date.toLocaleString([], { weekday: "short", month: "short", day: "numeric", hour: "numeric", minute: "2-digit" }) : "";
}

function formatMeetingDate(eventDateTime) {
  const date = graphDateClient(eventDateTime);
  return date ? date.toLocaleDateString([], { weekday: "short", month: "short", day: "numeric" }) : "";
}

function formatMeetingTimeOnly(eventDateTime) {
  const date = graphDateClient(eventDateTime);
  return date ? date.toLocaleTimeString([], { hour: "numeric", minute: "2-digit" }) : "";
}

function graphDateClient(eventDateTime) {
  const value = eventDateTime?.dateTime;
  if (!value) return null;
  const suffix = eventDateTime.timeZone === "UTC" && !/[zZ]|[+-]\d\d:\d\d$/.test(value) ? "Z" : "";
  return new Date(`${value}${suffix}`);
}

function renderEmailSuggestion(message) {
  const suggestion = state.emailSuggestions[message.id];
  if (!suggestion) return "";
  const action = normalizeSuggestionAction(suggestion.action);
  const showApply = action !== "Respond";
  return `
    <div class="recommendation">
      <span>${escapeHtml(suggestionSentence(action, suggestion.reason))}</span>
      ${showApply ? `<button class="small primary icon-action recommendation-apply" data-suggestion-apply="${encodeURIComponent(message.id)}" title="${escapeHtml(suggestionApplyTitle(action))}">✓</button>` : ""}
      <button class="small ghost icon-action" data-suggestion-teach="${encodeURIComponent(message.id)}" title="Teach why this is wrong">?</button>
    </div>
  `;
}

function normalizeSuggestionAction(action) {
  const normalized = String(action || "Review").toLowerCase();
  if (normalized.includes("delete")) return "Delete";
  if (normalized.includes("remove")) return "Remove";
  if (normalized.includes("respond") || normalized.includes("meeting")) return "Respond";
  if (normalized.includes("move") || normalized.includes("file")) return "Move";
  if (normalized.includes("read")) return "Read";
  if (normalized.includes("reply") || normalized.includes("action")) return "Action";
  return "Review";
}

function suggestionSentence(action, reason = "") {
  const cleanReason = String(reason || "").replace(/\.$/, "");
  const phrase = {
    Delete: "can be deleted",
    Remove: "can be removed",
    Respond: "needs a meeting response",
    Move: "should be moved",
    Read: "can be marked read",
    Action: "needs a reply/action",
    Review: "needs review"
  }[action] || "needs review";
  return cleanReason ? `${cleanReason}; ${phrase}.` : `This message ${phrase}.`;
}

function suggestionApplyTitle(action) {
  return {
    Delete: "Move this message to Deleted Items",
    Remove: "Remove the canceled meeting",
    Respond: "Use Accept, Maybe, or Decline",
    Move: "Choose a folder to move this message",
    Read: "Mark this message read",
    Action: "Open a reply draft"
  }[action] || "Apply recommendation";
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
  if (/\?|can you|please|review|approve|need|action|required|follow up|respond|request/.test(text)) {
    return { action: "Action", confidence: "medium", reason: "Looks like it may need a response or follow-up." };
  }
  if (/invoice|expense|travel|receipt|amex|american express/.test(text)) {
    return { action: "Move", confidence: "medium", reason: "Looks like a finance/receipt message that may belong in a folder." };
  }
  return { action: "Read", confidence: "low", reason: "No strong signal; read or archive after review." };
}

function renderMailBadges(message) {
  const badges = [];
  if (message.isExternal) badges.push(`<span class="mail-badge external">External</span>`);
  if (message.isMentioned) badges.push(`<span class="mail-badge mention" title="You were mentioned">@</span>`);
  return badges.length ? `<span class="mail-badges">${badges.join("")}</span>` : "";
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

function seedEmailSuggestionFallbacks() {
  const currentIds = new Set(state.outlook.map(message => message.id));
  const existing = Object.fromEntries(
    Object.entries(state.emailSuggestions).filter(([id]) => currentIds.has(id))
  );
  const fallbacks = Object.fromEntries(state.outlook.map(message => [message.id, fallbackEmailSuggestion(message)]));
  state.emailSuggestions = { ...fallbacks, ...existing };
}

async function loadEmailSuggestions() {
  if (!state.outlook.length) {
    state.emailSuggestions = {};
    return;
  }
  try {
    const result = await api("/api/outlook/suggestions");
    const suggestions = result.suggestions || {};
    for (const message of state.outlook) {
      if (message.isMentioned || message.isMeetingRequest || message.isMeetingCancellation || isMarketingEmail(message) || isIcmEmail(message) || isInternalDlEmail(message)) suggestions[message.id] = fallbackEmailSuggestion(message);
    }
    state.emailSuggestions = suggestions;
    renderOutlook();
  } catch {
    // Suggestions are assistive; keep inbox usable if AI fails.
  }
}

async function loadTeams() {
  $("#teams-status").textContent = "Refreshing...";
  try {
    const result = await api("/api/teams/chats");
    state.teams = result.data?.chats || [];
    state.channels = result.data?.channels || [];
    renderTeams();
    $("#teams-status").textContent = result.updatedAt ? updatedLabel(result.updatedAt) : "Ready";
  } catch (error) {
    $("#teams-status").textContent = "Error";
    $("#teams-list").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

function renderTeams() {
  const oneOnOne = state.teams.filter(chat => chat.chatType === "oneOnOne");
  const otherChats = state.teams.filter(chat => chat.chatType !== "oneOnOne");
  const renderChat = chat => {
    const name = chat.topic || chat.members.join(", ") || chat.chatType || "Chat";
    return `
      <article class="item" data-chat-id="${escapeHtml(chat.id)}">
        <div class="item-title">
          <span>${chat.pinned ? "📌 " : ""}${escapeHtml(name)}</span>
          <span class="time">${timeAgo(chat.lastUpdatedDateTime)}</span>
        </div>
        <div class="item-preview">${escapeHtml(stripHtml(chat.preview))}</div>
        <div class="item-actions">
          <button class="small ghost icon-action" data-chat-pin="${escapeHtml(chat.id)}" data-pin-action="${chat.pinned ? "unpin" : "pin"}" title="${chat.pinned ? "Unpin" : "Pin"}">📌</button>
        </div>
      </article>
    `;
  };
  renderTeamsSection("oneonone", "oneOnOne", oneOnOne, renderChat, "No 1:1 chats returned.");
  renderTeamsSection("other", "other", otherChats, renderChat, "No group or meeting chats returned.");
  const channelsCollapsed = teamsSectionCollapsed("channels");
  $("#teams-channels-caret").textContent = channelsCollapsed ? "▶" : "▼";
  $("#channels-list").classList.toggle("hidden", channelsCollapsed);
  $("#channels-list").innerHTML = state.channels.length ? state.channels.map(channel => `
    <article class="item">
      <div class="item-title">
        <span>${escapeHtml(channel.teamName)} / ${escapeHtml(channel.channelName)}</span>
      </div>
      ${(channel.messages || []).slice(0, 3).map(message => `
        <button class="channel-summary" data-channel-message="${escapeHtml(message.id)}" data-team-id="${escapeHtml(message.teamId)}" data-channel-id="${escapeHtml(message.channelId)}">
          <strong>${escapeHtml(message.from)}</strong>
          <span>${escapeHtml(stripHtml(message.content)).slice(0, 90)}</span>
          <small>${timeAgo(message.createdDateTime)}</small>
        </button>
      `).join("") || `<div class="item-preview">${escapeHtml(channel.error || "No recent posts")}</div>`}
    </article>
  `).join("") : `<p class="empty">No followed channels. Click Channels to choose.</p>`;
}

function teamsSectionCollapsed(section) {
  return localStorage.getItem(`daily-hub-teams-${section}-collapsed`) === "1";
}

function renderTeamsSection(key, section, items, renderer, empty) {
  const collapsed = teamsSectionCollapsed(section);
  $(`#teams-${key}-caret`).textContent = collapsed ? "▶" : "▼";
  const list = $(`#teams-${key}-list`);
  list.classList.toggle("hidden", collapsed);
  list.innerHTML = items.length ? items.map(renderer).join("") : `<p class="empty">${escapeHtml(empty)}</p>`;
}

function stripHtml(value = "") {
  const div = document.createElement("div");
  div.innerHTML = value;
  div.querySelectorAll("style, script, head, meta, title, link").forEach(node => node.remove());
  return div.textContent || div.innerText || "";
}

function formatTeamsOutbound(value = "") {
  return String(value || "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/p>\s*<p[^>]*>/gi, "\n\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, " ")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&#039;/g, "'")
    .trim();
}

function cleanForwardedText(value = "") {
  return stripHtml(value)
    .replace(/@font-face\s*\{[\s\S]*?\}/gi, "")
    .replace(/(?:p|li|div|span|body|table|td|tr|a)\.[A-Za-z0-9_-]+[\s\S]*?\{[\s\S]*?\}/g, "")
    .replace(/mso-[^;\n]+;?/gi, "")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

async function openChat(chatId) {
  state.activeChatId = chatId;
  const panel = $("#teams-conversation");
  const chat = state.teams.find(item => item.id === chatId);
  if (chat?.directEmail) {
    panel.innerHTML = `
      <article class="item">
        <div class="item-title"><span>${escapeHtml(chat.topic || chat.directEmail)}</span></div>
        <div class="item-preview">Send a 1:1 Teams message to ${escapeHtml(chat.directEmail)}.</div>
        <div class="item-actions visible-actions">
          <button class="small primary" id="teams-reply">Message</button>
        </div>
      </article>
      ${renderInlineTeamsComposer(chat)}
    `;
    return;
  }
  panel.innerHTML = `<p class="empty">Loading messages...</p>`;
  try {
    const result = await api(`/api/teams/chats/${encodeURIComponent(chatId)}/messages`);
    const messages = result.data || [];
    panel.innerHTML = `
      <div class="list">
        ${messages.map(message => `
          <article class="item">
            <div class="item-title">
              <span>${escapeHtml(message.from)}</span>
              <span class="time">${timeAgo(message.createdDateTime)}</span>
            </div>
            <div class="item-preview">${escapeHtml(stripHtml(message.content))}</div>
          </article>
        `).join("")}
      </div>
      <div class="item-actions visible-actions">
        <button class="small primary" id="teams-reply">Reply</button>
      </div>
      ${renderInlineTeamsComposer(chat)}
    `;
  } catch (error) {
    panel.innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

function renderInlineTeamsComposer(chat) {
  return `
    <div class="inline-reply hidden" id="teams-inline-reply">
      <div class="item-title"><span>Reply to ${escapeHtml(chat?.topic || chat?.members?.join(", ") || "Teams chat")}</span></div>
      <input id="teams-inline-instruction" class="input" placeholder="Optional AI instruction">
      <div class="reply-actions">
        <button type="button" class="ghost" id="teams-inline-compose">AI Compose</button>
        <span id="teams-inline-status" class="muted"></span>
      </div>
      <textarea id="teams-inline-body" class="textarea" rows="4" placeholder="Write a reply... use @{Name} to @mention"></textarea>
      <div class="item-actions visible-actions">
        <button type="button" class="primary small" id="teams-inline-send">Send reply</button>
        <button type="button" class="ghost small" id="teams-inline-clear">Clear</button>
      </div>
    </div>
  `;
}

async function composeInlineTeamsReply() {
  if (!state.activeChatId) return;
  const button = $("#teams-inline-compose");
  const status = $("#teams-inline-status");
  button.disabled = true;
  status.textContent = "Composing...";
  try {
    const result = await api(`/api/teams/chats/${encodeURIComponent(state.activeChatId)}/compose`, {
      method: "POST",
      body: JSON.stringify({ instruction: $("#teams-inline-instruction").value || "Write a concise reply to this Teams chat." })
    });
    $("#teams-inline-body").value = appendAiSignature(result.draft || "", "teams");
    status.textContent = "Review before sending.";
  } catch (error) {
    status.textContent = error.message;
  } finally {
    button.disabled = false;
  }
}

async function sendInlineTeamsReply() {
  if (!state.activeChatId) return;
  const content = $("#teams-inline-body").value.trim();
  if (!content) return toast("Write or compose a reply first.");
  $("#teams-inline-status").textContent = "Sending...";
  try {
    await api(`/api/teams/chats/${encodeURIComponent(state.activeChatId)}/send`, {
      method: "POST",
      body: JSON.stringify({ content: formatTeamsOutbound(content) }),
      timeoutMs: 30_000
    });
    $("#teams-inline-body").value = "";
    $("#teams-inline-instruction").value = "";
    $("#teams-inline-status").textContent = "Sent.";
    openChat(state.activeChatId);
  } catch (error) {
    $("#teams-inline-status").textContent = `Send failed: ${error.message}`;
  }
}

async function loadFiles() {
  try {
    const result = await api("/api/files/recent");
    state.files = result.data || [];
    const todayFiles = $("#today-files");
    if (todayFiles) todayFiles.textContent = state.files.length;
    $("#files-list").innerHTML = state.files.length ? state.files.map(file => `
      <a class="item" href="${escapeHtml(file.webUrl || `file:///${(file.path || "").replaceAll("\\", "/")}`)}" target="_blank" rel="noreferrer">
        <div class="item-title">
          <span>${file.pinned ? "📌 " : ""}${officeIcon(file)} ${escapeHtml(file.name)}</span>
          <span class="time">${timeAgo(file.lastModifiedDateTime)}</span>
        </div>
        <div class="item-subtitle">${escapeHtml(file.source || file.type || "")}${file.context ? ` · ${escapeHtml(file.context)}` : ""}</div>
        <div class="item-actions">
          <button class="small ghost icon-action" data-file-pref="${escapeHtml(file.key)}" data-file-action="${file.pinned ? "unpin" : "pin"}" title="${file.pinned ? "Unpin" : "Pin"}">📌</button>
          <button class="small ghost icon-action" data-file-pref="${escapeHtml(file.key)}" data-file-action="hide" title="Hide">×</button>
        </div>
      </a>
    `).join("") : `<p class="empty">No recent files returned.</p>`;
  } catch (error) {
    $("#files-list").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }

  function officeIcon(file) {
    const ext = String(file.type || file.name?.split(".").pop() || "").toLowerCase();
    if (["doc", "docx"].includes(ext)) return '<span class="office-icon word">W</span>';
    if (["ppt", "pptx"].includes(ext)) return '<span class="office-icon powerpoint">P</span>';
    if (["xls", "xlsx", "xlsm"].includes(ext)) return '<span class="office-icon excel">X</span>';
    if (file.webUrl) return '<span class="office-icon link">↗</span>';
    return '<span class="office-icon file">•</span>';
  }
}

async function loadPeople() {
  try {
    const result = await api("/api/people");
    state.people = result.data || [];
    const todayPeople = $("#today-people");
    if (todayPeople) todayPeople.textContent = state.people.length;
    renderPeople();
  } catch (error) {
    $("#people-list").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

async function loadToday() {
  try {
    const result = await api("/api/today");
    state.today = result.data || {};
    renderToday();
    checkMeetingReminders();
  } catch (error) {
    $("#today-meetings").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

function renderToday() {
  const meetingItem = meeting => {
    const focus = focusRecommendationFor(meeting);
    return `
    <article class="item meeting-item ${meeting.hasConflict ? "conflict" : ""}" aria-label="${escapeHtml(meetingHoverText(meeting))}" data-tooltip="${escapeHtml(meetingHoverText(meeting))}" data-today-meeting="${encodeURIComponent(meeting.id)}">
      <div class="item-title">
        <span>${meeting.hasConflict ? "⚠️ " : ""}${escapeHtml(meeting.subject)}</span>
        <span class="time">${meeting.isAllDay ? "All day" : formatEventTime(meeting.start)}</span>
      </div>
      <div class="item-subtitle">${escapeHtml(meeting.hasConflict ? "Conflict · " : "")}${escapeHtml(meeting.location || meeting.organizer || meeting.showAs || "")}</div>
      ${focus ? `<ul class="prep-list focus-recommendations">${focus.bullets.map(bullet => `<li>${escapeHtml(bullet)}</li>`).join("")}</ul>` : ""}
      <div class="item-actions">
        ${meeting.onlineMeetingUrl ? `<a class="small ghost" href="${escapeHtml(meeting.onlineMeetingUrl)}" target="_blank" rel="noreferrer">Join</a>` : ""}
        ${meeting.onlineMeetingUrl ? `<a class="small ghost" href="${escapeHtml(meeting.onlineMeetingUrl)}" target="_blank" rel="noreferrer">Chat</a>` : ""}
        ${meeting.webLink ? `<a class="small ghost" href="${escapeHtml(meeting.webLink)}" target="_blank" rel="noreferrer">Open</a>` : ""}
      </div>
    </article>
  `;
  };
  $("#today-meetings").innerHTML = state.today.meetingsToday?.length
    ? state.today.meetingsToday.map(meetingItem).join("")
    : `<p class="empty">${escapeHtml(state.today.meetingsTodayError || "No meetings today.")}</p>`;
  $("#tomorrow-meetings").innerHTML = state.today.tomorrowPrep?.length
    ? state.today.tomorrowPrep.map(prep => `
      <article class="item">
        <div class="item-title"><span>${escapeHtml(prep.subject)}</span></div>
        <ul class="prep-list">
          ${(prep.bullets || []).map(bullet => `<li>${escapeHtml(bullet)}</li>`).join("")}
        </ul>
      </article>
    `).join("")
    : `<p class="empty">${escapeHtml(state.today.meetingsTomorrowError || "No prep needed for tomorrow.")}</p>`;
  $("#tasks-list").innerHTML = state.today.tasks?.length ? state.today.tasks.map(task => `
    <article class="item">
      <div class="item-title">
        <span class="${task.completed ? "task-done" : ""}">${escapeHtml(task.title)}</span>
      </div>
      <div class="item-actions">
        <button class="small ghost" data-task-toggle="${escapeHtml(task.id)}">${task.completed ? "Reopen" : "Done"}</button>
        <button class="small ghost" data-task-delete="${escapeHtml(task.id)}">Delete</button>
      </div>
    </article>
  `).join("") : `<p class="empty">No tasks yet.</p>`;
}

function focusRecommendationFor(meeting) {
  if (!/\bfocus\s*time\b/i.test(meeting.subject || "")) return null;
  return (state.today.focusRecommendations || []).find(item =>
    item.meetingId === meeting.id || /focus\s*time/i.test(item.subject || "")
  );
}

function meetingHoverText(meeting) {
  const subject = meeting.subject || "Meeting";
  const location = meeting.location || (meeting.isOnlineMeeting ? "Microsoft Teams Meeting" : "");
  const suffix = location ? ` (${location})` : "";
  if (meeting.isAllDay) return `All day ${subject}${suffix}`;
  const start = formatEventTime(meeting.start);
  const end = formatEventTime(meeting.end);
  const range = start && end ? `${start}-${end}` : start || end || "Time unavailable";
  return `${range} ${subject}${suffix}`;
}

function openTodayMeeting(id) {
  const meetings = [...(state.today.meetingsToday || []), ...(state.today.meetingsTomorrow || [])];
  const meeting = meetings.find(item => item.id === id);
  if (!meeting) return;
  state.selectedTodayMeeting = meeting;
  $("#today-event-title").textContent = meeting.subject || "Meeting";
  $("#today-event-meta").textContent = meetingHoverText(meeting);
  $("#today-event-location").textContent = [meeting.location, meeting.organizer ? `Organizer: ${meeting.organizer}` : ""].filter(Boolean).join(" · ");
  $("#today-event-body").textContent = meeting.preview || "No additional details were included.";
  $("#today-event-join").classList.toggle("hidden", !meeting.onlineMeetingUrl);
  $("#today-event-join").href = meeting.onlineMeetingUrl || "#";
  $("#today-event-chat").classList.toggle("hidden", !meeting.onlineMeetingUrl);
  $("#today-event-chat").href = meeting.onlineMeetingUrl || "#";
  $("#today-event-open").classList.toggle("hidden", !meeting.webLink);
  $("#today-event-open").href = meeting.webLink || "#";
  $("#today-event-dialog").showModal();
}

function formatEventTime(eventDateTime) {
  const value = eventDateTime?.dateTime;
  if (!value) return "";
  const suffix = eventDateTime.timeZone === "UTC" && !/[zZ]|[+-]\d\d:\d\d$/.test(value) ? "Z" : "";
  return new Date(`${value}${suffix}`).toLocaleTimeString([], { hour: "numeric", minute: "2-digit" });
}

function eventDate(eventDateTime) {
  const value = eventDateTime?.dateTime;
  if (!value) return null;
  const suffix = eventDateTime.timeZone === "UTC" && !/[zZ]|[+-]\d\d:\d\d$/.test(value) ? "Z" : "";
  return new Date(`${value}${suffix}`);
}

function reminderState() {
  try {
    return JSON.parse(localStorage.getItem(MEETING_REMINDERS_KEY) || "{}");
  } catch {
    return {};
  }
}

function saveReminderState(value) {
  localStorage.setItem(MEETING_REMINDERS_KEY, JSON.stringify(value));
}

function reminderEligible(meeting, now = new Date()) {
  if (!meeting || meeting.isAllDay) return false;
  if (/\b(oof|out of office|pto|vacation|holiday|focus\s*time|canceled:)\b/i.test(meeting.subject || "")) return false;
  const start = eventDate(meeting.start);
  if (!start) return false;
  const minutes = (start.getTime() - now.getTime()) / 60000;
  if (minutes < 0 || minutes > 15) return false;
  const stateMap = reminderState();
  const reminder = stateMap[meeting.id] || {};
  if (reminder.dismissedForStart === meeting.start?.dateTime) return false;
  if (reminder.snoozedUntil && Date.parse(reminder.snoozedUntil) > now.getTime()) return false;
  return true;
}

function checkMeetingReminders() {
  const meetings = (state.today.meetingsToday || []).filter(meeting => reminderEligible(meeting));
  if (!meetings.length || $("#meeting-reminder-dialog")?.open) return;
  state.activeReminders = meetings;
  renderMeetingReminderModal();
  $("#meeting-reminder-dialog").showModal();
}

function renderMeetingReminderModal() {
  $("#meeting-reminder-list").innerHTML = state.activeReminders.map(meeting => `
    <article class="item">
      <div class="item-title">
        <span>${escapeHtml(meeting.subject || "Meeting")}</span>
        <span class="time">${formatEventTime(meeting.start)}</span>
      </div>
      <div class="item-subtitle">${escapeHtml([meeting.location, meeting.organizer ? `Organizer: ${meeting.organizer}` : ""].filter(Boolean).join(" · "))}</div>
      <div class="item-actions visible-actions">
        ${meeting.onlineMeetingUrl ? `<a class="small ghost" href="${escapeHtml(meeting.onlineMeetingUrl)}" target="_blank" rel="noreferrer">Join</a>` : ""}
        ${meeting.webLink ? `<a class="small ghost" href="${escapeHtml(meeting.webLink)}" target="_blank" rel="noreferrer">Open</a>` : ""}
        <button type="button" class="small ghost" data-reminder-snooze="${escapeHtml(meeting.id)}">Snooze</button>
        <button type="button" class="small primary" data-reminder-dismiss="${escapeHtml(meeting.id)}">Dismiss</button>
      </div>
    </article>
  `).join("");
}

function snoozeReminder(id) {
  const meeting = state.activeReminders.find(item => item.id === id);
  if (!meeting) return;
  const start = eventDate(meeting.start);
  const fiveBefore = new Date(start.getTime() - 5 * 60000);
  const snoozedUntil = new Date(Math.max(Date.now() + 60_000, fiveBefore.getTime()));
  const stateMap = reminderState();
  stateMap[id] = { ...(stateMap[id] || {}), snoozedUntil: snoozedUntil.toISOString(), start: meeting.start?.dateTime };
  saveReminderState(stateMap);
  state.activeReminders = state.activeReminders.filter(item => item.id !== id);
  updateReminderDialogAfterAction();
}

function dismissReminder(id) {
  const meeting = state.activeReminders.find(item => item.id === id);
  if (!meeting) return;
  const stateMap = reminderState();
  stateMap[id] = { ...(stateMap[id] || {}), dismissedForStart: meeting.start?.dateTime, dismissedAt: new Date().toISOString() };
  saveReminderState(stateMap);
  state.activeReminders = state.activeReminders.filter(item => item.id !== id);
  updateReminderDialogAfterAction();
}

function updateReminderDialogAfterAction() {
  if (state.activeReminders.length) renderMeetingReminderModal();
  else $("#meeting-reminder-dialog").close();
}

async function addTask() {
  const title = $("#task-title").value.trim();
  if (!title) return;
  const result = await api("/api/tasks", { method: "POST", body: JSON.stringify({ title }) });
  state.today.tasks = result.data || [];
  $("#task-title").value = "";
  renderToday();
}

function renderPeople() {
  const q = ($("#people-filter").value || "").toLowerCase();
  const people = state.people
    .map((person, index) => ({ ...person, index }))
    .filter(person => {
      const haystack = `${person.displayName} ${person.email} ${person.jobTitle} ${person.department}`.toLowerCase();
      return !q || haystack.includes(q);
    });
  $("#people-list").innerHTML = people.map(person => `
    <article class="item" draggable="true" data-reorder-kind="people" data-reorder-id="${escapeHtml(person.id)}">
      <div class="item-title">
        <span><span class="item-drag">☰</span>${escapeHtml(person.displayName)}</span>
      </div>
      <div class="item-subtitle">${escapeHtml(person.jobTitle || person.department || person.email)}</div>
      <div class="item-actions">
        ${person.email ? `<button class="small ghost" data-person-email="${escapeHtml(person.email)}" data-person-name="${escapeHtml(person.displayName)}">Email</button>` : ""}
        ${person.email ? `<button class="small ghost" data-person-chat="${escapeHtml(person.email)}" data-person-name="${escapeHtml(person.displayName)}">Chat</button>` : ""}
      </div>
    </article>
  `).join("") || `<p class="empty">No people match.</p>`;
}

async function loadSkills() {
  try {
    const result = await api("/api/skills");
    state.skills = result.data || [];
    const todaySkills = $("#today-skills");
    if (todaySkills) todaySkills.textContent = state.skills.length;
    renderSkills();
  } catch (error) {
    $("#skills-list").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

async function loadShortcuts() {
  const result = await api("/api/shortcuts");
  state.shortcuts = result.data || [];
  renderShortcuts();
}

function renderShortcuts() {
  $("#shortcuts-list").innerHTML = state.shortcuts.map((shortcut, index) => `
    <article class="item" draggable="true" data-reorder-kind="shortcuts" data-reorder-id="${escapeHtml(shortcut.id)}">
      <div class="item-title">
        <span><span class="item-drag">☰</span>${shortcut.iconData ? `<img class="shortcut-icon-img" src="${escapeHtml(shortcut.iconData)}" alt="">` : `<span class="shortcut-icon">${escapeHtml(shortcut.icon || "🔗")}</span>`} ${escapeHtml(shortcut.name)}</span>
      </div>
      <div class="item-actions">
        ${/^https?:\/\//i.test(shortcut.target || "")
          ? `<a class="small primary" href="${escapeHtml(shortcut.target)}" target="_blank" rel="noreferrer">Open</a>`
          : `<button class="small primary" data-shortcut-open="${escapeHtml(shortcut.id)}">Open</button>`}
        <button class="small ghost" data-shortcut-edit="${escapeHtml(shortcut.id)}">Edit</button>
        <button class="small ghost" data-shortcut-delete="${escapeHtml(shortcut.id)}">Remove</button>
      </div>
    </article>
  `).join("") || `<p class="empty">No shortcuts yet.</p>`;
}

async function addShortcut() {
  const name = $("#shortcut-name").value.trim();
  const target = $("#shortcut-target").value.trim();
  if (!name || !target) return toast("Add both a name and target.");
  const result = await api("/api/shortcuts", {
    method: "POST",
    body: JSON.stringify({ name, target })
  });
  state.shortcuts = result.data || [];
  $("#shortcut-name").value = "";
  $("#shortcut-target").value = "";
  renderShortcuts();
}

async function editShortcut(id) {
  const shortcut = state.shortcuts.find(item => item.id === id);
  if (!shortcut) return;
  const name = prompt("Shortcut name", shortcut.name);
  if (name === null) return;
  const target = prompt("Shortcut target", shortcut.target);
  if (target === null) return;
  const result = await api(`/api/shortcuts/${encodeURIComponent(id)}/update`, {
    method: "POST",
    body: JSON.stringify({ name, target })
  });
  state.shortcuts = result.data || [];
  renderShortcuts();
}

async function openShortcut(id) {
  const result = await api(`/api/shortcuts/${encodeURIComponent(id)}/open`, { method: "POST", body: "{}" });
  if (result.clientOpen && result.target) {
    window.open(result.target, "_blank", "noopener,noreferrer");
  }
}

async function browseShortcut() {
  $("#shortcut-file-picker").click();
}

async function waitForShortcutBrowse(id) {
  const deadline = Date.now() + 5 * 60 * 1000;
  while (Date.now() < deadline) {
    await new Promise(resolve => setTimeout(resolve, 800));
    const result = await api(`/api/shortcuts/browse/${encodeURIComponent(id)}`);
    if (!result.pending) return result;
  }
  return { cancelled: true };
}

async function moveShortcut(id, direction) {
  const result = await api(`/api/shortcuts/${encodeURIComponent(id)}/move`, {
    method: "POST",
    body: JSON.stringify({ direction })
  });
  state.shortcuts = result.data || [];
  renderShortcuts();
}

async function movePerson(id, direction) {
  const result = await api(`/api/people/${encodeURIComponent(id)}/move`, {
    method: "POST",
    body: JSON.stringify({ direction })
  });
  state.people = result.data || [];
  renderPeople();
}

async function loadNotes() {
  const result = await api("/api/notes");
  state.notes = result.data || [];
  renderNotes();
}

function renderNotes() {
  $("#notes-list").innerHTML = state.notes.map(note => `
    <article class="item">
      <div class="item-preview">${escapeHtml(note.text)}</div>
      <textarea class="textarea note-edit hidden" rows="3">${escapeHtml(note.text)}</textarea>
      <div class="item-actions">
        <button class="small ghost" data-note-edit="${escapeHtml(note.id)}">Edit</button>
        <button class="small ghost hidden" data-note-save="${escapeHtml(note.id)}">Save</button>
        <button class="small ghost" data-note-delete="${escapeHtml(note.id)}">Delete</button>
      </div>
    </article>
  `).join("") || `<p class="empty">No notes yet.</p>`;
}

async function addNote() {
  const text = $("#note-text").value.trim();
  if (!text) return;
  const result = await api("/api/notes", {
    method: "POST",
    body: JSON.stringify({ text })
  });
  state.notes = result.data || [];
  $("#note-text").value = "";
  renderNotes();
}

function renderSkills() {
  const q = ($("#skill-filter").value || "").toLowerCase();
  const added = new Set(state.addedSkills);
  const available = state.skills.filter(skill =>
    !added.has(skill.name) &&
    (!q || skill.name.toLowerCase().includes(q) || skill.description.toLowerCase().includes(q))
  );
  const selected = $("#skill-picker").value;
  $("#skill-picker").innerHTML = [
    `<option value="">Select a skill...</option>`,
    ...available.map(skill => `<option value="${escapeHtml(skill.name)}">/${escapeHtml(skill.name)} (${escapeHtml(skill.source)})</option>`)
  ].join("");
  if (selected && available.some(skill => skill.name === selected)) $("#skill-picker").value = selected;
  renderSkillPreviewEditor();
  const tiles = state.addedSkills
    .map(name => state.skills.find(skill => skill.name === name))
    .filter(Boolean);
  $("#skills-list").innerHTML = tiles.length ? tiles.map(skill => `
    <article class="tile skill-tile skill-card" data-skill="${escapeHtml(skill.name)}" draggable="true" data-reorder-kind="skills" data-reorder-id="${escapeHtml(skill.name)}">
      <div class="tile-header">
        <div>
          <h2><span class="item-drag">☰</span>${escapeHtml(skillTileDisplayName(skill))}</h2>
          <p>${escapeHtml(skill.source)}</p>
        </div>
        <button class="ghost small icon-action" data-skill-remove="${escapeHtml(skill.name)}" title="Remove">×</button>
      </div>
      <div class="tile-body">
        <div class="item-preview">${escapeHtml(skillTileDescription(skill))}</div>
        <label class="label">Runtime</label>
        <select class="input skill-runtime">
          <option value="copilot">Launch in Copilot CLI</option>
          <option value="scout">Prepare Scout invocation</option>
        </select>
        <label class="label">Optional file path</label>
        <input class="input skill-file" placeholder="C:\\path\\to\\file.docx">
        <label class="label">Optional context</label>
        <textarea class="textarea skill-context" rows="3" placeholder="What should the skill do?"></textarea>
        <div class="item-actions">
          <button class="small primary" data-skill-launch="${escapeHtml(skill.name)}">Launch</button>
          <button class="small ghost" data-skill-refresh="${escapeHtml(skill.name)}">Refresh</button>
        </div>
      </div>
    </article>
  `).join("") : `<p class="empty">No skill tiles yet. Choose a skill above and click Add skill tile.</p>`;
}

function renderSkillPreviewEditor() {
  const skill = state.skills.find(item => item.name === $("#skill-picker").value);
  if (!skill) {
    $("#skill-tile-name").value = "";
    $("#skill-tile-description").value = "";
    return;
  }
  $("#skill-tile-name").value = skillTileDisplayName(skill);
  $("#skill-tile-description").value = skillTileDescription(skill);
}

function skillTileDisplayName(skill) {
  return state.skillTileMeta[skill.name]?.displayName || skillDisplayName(skill.name);
}

function skillTileDescription(skill) {
  return state.skillTileMeta[skill.name]?.description ||
    skill.description ||
    `Runs the /${skill.name} skill. Add optional file path or context before launching.`;
}

function skillDisplayName(name = "") {
  return String(name)
    .replace(/^\/+/, "")
    .split(/[-_\s]+/)
    .filter(Boolean)
    .map(word => {
      const lower = word.toLowerCase();
      if (["ai", "qa", "qcu", "mbr", "nda", "pptx", "docx", "xlsx", "crm", "fr"].includes(lower)) return lower.toUpperCase();
      return lower.charAt(0).toUpperCase() + lower.slice(1);
    })
    .join(" ");
}

function loadAddedSkills() {
  state.addedSkills = JSON.parse(localStorage.getItem("daily-hub-added-skill-tiles") || "[]");
  try {
    state.skillTileMeta = JSON.parse(localStorage.getItem(SKILL_TILE_META_KEY) || "{}");
  } catch {
    state.skillTileMeta = {};
  }
}

function saveAddedSkills() {
  localStorage.setItem("daily-hub-added-skill-tiles", JSON.stringify(state.addedSkills));
  localStorage.setItem(SKILL_TILE_META_KEY, JSON.stringify(state.skillTileMeta));
}

function addSkillTile() {
  const name = $("#skill-picker").value;
  if (!name || state.addedSkills.includes(name)) return;
  const skill = state.skills.find(item => item.name === name);
  state.skillTileMeta[name] = {
    displayName: $("#skill-tile-name").value.trim() || skillDisplayName(name),
    description: $("#skill-tile-description").value.trim() || skill?.description || `Runs the /${name} skill.`
  };
  state.addedSkills.push(name);
  saveAddedSkills();
  $("#skill-picker").value = "";
  $("#skill-filter").value = "";
  renderSkills();
}

function removeSkillTile(name) {
  state.addedSkills = state.addedSkills.filter(item => item !== name);
  delete state.skillTileMeta[name];
  saveAddedSkills();
  renderSkills();
}

async function openOutlookReply(id) {
  const message = state.outlook.find(item => item.id === id) || await api(`/api/outlook/messages/${encodeURIComponent(id)}`);
  state.reply = { kind: "outlook", id, title: message.subject, context: message };
  $("#reply-kind").textContent = "Outlook reply";
  $("#reply-title").textContent = message.subject || "Reply";
  $("#reply-context").textContent = `To ${message.from?.name || message.from?.address || "sender"}`;
  renderReplySource(message);
  $("#reply-instruction").value = "";
  $("#reply-body").value = "";
  $("#compose-status").textContent = state.config?.automation?.outlook === "suggest" ? "AI Compose is ready." : "";
  $("#reply-dialog").showModal();
}

function renderReplySource(message) {
  const source = $("#reply-source");
  if (!source) return;
  const text = cleanForwardedText(message.body?.content || message.preview || "").slice(0, 700);
  source.classList.remove("hidden");
  source.innerHTML = `
    <div class="item-title">
      <span>Latest email from ${escapeHtml(message.from?.name || message.from?.address || "sender")}</span>
      <button type="button" class="small ghost" data-reply-open-source="${encodeURIComponent(message.id)}">Open full email</button>
    </div>
    <div class="item-preview">${escapeHtml(text)}${text.length >= 700 ? "..." : ""}</div>
  `;
}

function clearReplySource() {
  const source = $("#reply-source");
  if (!source) return;
  source.classList.add("hidden");
  source.innerHTML = "";
}

async function openTeamsReply() {
  if (!state.activeChatId) return;
  if (!$("#teams-inline-reply")) await openChat(state.activeChatId);
  const composer = $("#teams-inline-reply");
  composer?.classList.remove("hidden");
  composer?.scrollIntoView({ block: "nearest" });
  $("#teams-inline-body")?.focus();
}

async function composeReply() {
  if (!state.reply) return;
  const button = $("#ai-compose");
  button.disabled = true;
  $("#compose-status").textContent = "Composing...";
  try {
    const path = state.reply.kind === "outlook"
      ? `/api/outlook/messages/${encodeURIComponent(state.reply.id)}/compose`
      : state.reply.kind === "channel"
        ? "/api/teams/channel-compose"
        : `/api/teams/chats/${encodeURIComponent(state.reply.id)}/compose`;
    const result = await api(path, {
      method: "POST",
      body: JSON.stringify(state.reply.kind === "channel"
        ? {
            context: state.reply.context,
            instruction: $("#reply-instruction").value || "Write a concise reply to this channel message."
          }
        : { instruction: $("#reply-instruction").value })
    });
    $("#reply-body").value = appendAiSignature(result.draft || "", state.reply.kind);
    $("#compose-status").textContent = "Review and edit before sending.";
  } catch (error) {
    $("#compose-status").textContent = error.message;
  } finally {
    button.disabled = false;
  }
}

function appendAiSignature(text, kind) {
  const signature = kind === "outlook"
    ? state.config?.automation?.outlookSignature
    : state.config?.automation?.teamsSignature;
  if (!signature?.trim()) return text;
  if (String(text || "").includes(signature.trim())) return text;
  return `${String(text || "").trim()}\n\n${signature.trim()}`;
}

async function sendReply() {
  if (!state.reply) return;
  const sendButton = $("#reply-send");
  const content = $("#reply-body").value.trim();
  if (!content) {
    toast("Write or compose a reply first.");
    return;
  }

  const path = state.reply.kind === "outlook"
    ? `/api/outlook/messages/${encodeURIComponent(state.reply.id)}/reply`
    : state.reply.kind === "channel"
      ? "/api/teams/channel-reply"
      : state.reply.kind === "direct"
        ? "/api/teams/direct-send"
      : `/api/teams/chats/${encodeURIComponent(state.reply.id)}/send`;
  const body = state.reply.kind === "outlook"
    ? { comment: content }
    : state.reply.kind === "channel"
      ? {
          teamId: state.reply.context.message.teamId,
          channelId: state.reply.context.message.channelId,
          messageId: state.reply.context.message.id,
          content: formatTeamsOutbound(content)
        }
      : state.reply.kind === "direct"
        ? { email: state.reply.context.directEmail, content: formatTeamsOutbound(content) }
      : { content: formatTeamsOutbound(content) };
  $("#compose-status").textContent = "Sending...";
  sendButton.disabled = true;
  try {
    await api(path, { method: "POST", body: JSON.stringify(body) });
    $("#reply-dialog").close();
    toast("Reply sent.");
    if (state.reply.kind === "outlook") loadOutlook();
    if (state.reply.kind === "teams") openChat(state.reply.id);
    if (state.reply.kind === "direct") loadTeams();
    if (state.reply.kind === "channel") loadTeams();
  } catch (error) {
    $("#compose-status").textContent = `Send failed: ${error.message}`;
  } finally {
    sendButton.disabled = false;
  }
}

function openEmailModal(to = "", name = "") {
  state.emailComposeContext = null;
  $("#email-to").value = to;
  $("#email-subject").value = "";
  $("#email-body").value = "";
  $("#email-status").textContent = name ? `Composing to ${name}` : "";
  $("#email-dialog").showModal();
}

async function openOutlookReplyAll(id) {
  const message = state.outlook.find(item => item.id === id && item.toRecipients) || await api(`/api/outlook/messages/${encodeURIComponent(id)}`);
  openEmailReplyAll(message);
}

async function openOutlookForward(id) {
  const message = state.outlook.find(item => item.id === id && item.body) || await api(`/api/outlook/messages/${encodeURIComponent(id)}`);
  openEmailForward(message);
}

function openEmailReplyAll(message) {
  state.emailComposeContext = { mode: "replyAll", messageId: message.id, message };
  const recipients = new Set();
  const fromAddress = message.from?.address;
  if (fromAddress) recipients.add(fromAddress);
  for (const recipient of [...(message.toRecipients || []), ...(message.ccRecipients || [])]) {
    const address = recipient.emailAddress?.address;
    if (address) recipients.add(address);
  }
  $("#email-to").value = [...recipients].join("; ");
  $("#email-subject").value = `Re: ${message.subject || ""}`.replace(/^Re:\s*Re:\s*/i, "Re: ");
  $("#email-body").value = "";
  $("#email-status").textContent = "Reply all draft. Review recipients before sending.";
  $("#email-dialog").showModal();
}

function openEmailForward(message) {
  state.emailComposeContext = { mode: "forward", messageId: message.id, message };
  const body = cleanForwardedText(message.body?.content || message.preview || "");
  $("#email-to").value = "";
  $("#email-subject").value = `Fwd: ${message.subject || ""}`.replace(/^Fwd:\s*Fwd:\s*/i, "Fwd: ");
  $("#email-body").value = `\n\n---------- Forwarded message ---------\nFrom: ${message.from?.name || message.from?.address || ""}\nDate: ${message.receivedDateTime ? new Date(message.receivedDateTime).toLocaleString() : ""}\nSubject: ${message.subject || ""}\n\n${body}`;
  $("#email-status").textContent = "Forward draft. Add recipients before sending.";
  $("#email-dialog").showModal();
}

async function composeEmailDraft() {
  const button = $("#email-compose");
  const context = state.emailComposeContext;
  button.disabled = true;
  $("#email-status").textContent = "Composing...";
  try {
    let draft = "";
    if (context?.messageId) {
      const instruction = context.mode === "forward"
        ? "Write a short forwarding note for this email. Do not include the forwarded header or original email body."
        : "Write a concise reply-all response to this email.";
      const result = await api(`/api/outlook/messages/${encodeURIComponent(context.messageId)}/compose`, {
        method: "POST",
        body: JSON.stringify({ instruction })
      });
      draft = result.draft || "";
    } else {
      const result = await api("/api/ai/rewrite", {
        method: "POST",
        body: JSON.stringify({
          kind: "email",
          text: $("#email-body").value || $("#email-subject").value || "Draft a concise professional email."
        })
      });
      draft = result.draft || "";
    }
    if (context?.mode === "forward") {
      const existing = $("#email-body").value;
      const separator = existing.indexOf("---------- Forwarded message ---------");
      $("#email-body").value = separator >= 0
        ? `${appendAiSignature(draft, "outlook")}\n\n${existing.slice(separator)}`
        : appendAiSignature(draft, "outlook");
    } else {
      $("#email-body").value = appendAiSignature(draft, "outlook");
    }
    $("#email-status").textContent = "AI draft ready. Review before sending.";
  } catch (error) {
    $("#email-status").textContent = error.message;
  } finally {
    button.disabled = false;
  }
}

async function sendNewEmail() {
  const button = $("#email-send");
  const payload = {
    to: $("#email-to").value.trim(),
    subject: $("#email-subject").value.trim(),
    body: $("#email-body").value.trim()
  };
  if (!payload.to || !payload.body) return toast("Add a recipient and message.");
  $("#email-status").textContent = "Sending...";
  button.disabled = true;
  try {
    await api("/api/outlook/send", { method: "POST", body: JSON.stringify(payload) });
    $("#email-dialog").close();
    toast("Email sent.");
  } catch (error) {
    $("#email-status").textContent = `Send failed: ${error.message}`;
  } finally {
    button.disabled = false;
  }
}

function openChatModal(email = "", name = "") {
  $("#chat-to").value = email;
  $("#chat-title").textContent = name ? `Chat with ${name}` : "Send chat";
  $("#chat-body").value = "";
  $("#chat-status").textContent = "";
  $("#chat-dialog").showModal();
}

async function sendDirectChat() {
  const email = $("#chat-to").value.trim();
  const content = $("#chat-body").value.trim();
  if (!email || !content) return toast("Add a recipient and message.");
  $("#chat-status").textContent = "Sending...";
  try {
    await api("/api/teams/direct-send", { method: "POST", body: JSON.stringify({ email, content: formatTeamsOutbound(content) }), timeoutMs: 30_000 });
    $("#chat-dialog").close();
    toast("Teams message sent.");
    loadTeams();
  } catch (error) {
    $("#chat-status").textContent = `Send failed: ${error.message}`;
  }
}

async function quickComposeTeams() {
  const input = $("#teams-quick");
  const intent = input.value.trim();
  if (!intent) return;
  input.value = "";
  $("#teams-status").textContent = "Composing...";
  try {
    const result = await api("/api/teams/quick-compose", {
      method: "POST",
      body: JSON.stringify({ intent })
    });
    openChatModal(result.person.email, result.person.displayName);
    $("#chat-body").value = appendAiSignature(result.draft || "", "teams");
    $("#chat-status").textContent = "Review before sending.";
  } catch (error) {
    $("#teams-status").textContent = "Error";
    toast(error.message);
  }
}

async function rewriteCompose(kind) {
  const bodyEl = kind === "teams" ? $("#chat-body") : $("#email-body");
  const statusEl = kind === "teams" ? $("#chat-status") : $("#email-status");
  const text = bodyEl.value.trim();
  if (!text) return toast("Write a draft first.");
  statusEl.textContent = "Rewriting...";
  try {
    const result = await api("/api/ai/rewrite", { method: "POST", body: JSON.stringify({ kind, text }) });
    bodyEl.value = appendAiSignature(result.draft || text, kind === "email" ? "outlook" : "teams");
    statusEl.textContent = "Review before sending.";
  } catch (error) {
    statusEl.textContent = error.message;
  }
}

async function markRead(id) {
  await api(`/api/outlook/messages/${encodeURIComponent(id)}/read`, { method: "POST", body: "{}" });
  toast("Marked read.");
  loadOutlook();
}

async function deleteMail(id, options = {}) {
  if (!options.skipConfirm && !confirm("Move this message to Deleted Items?")) return;
  await api(`/api/outlook/messages/${encodeURIComponent(id)}/delete`, { method: "POST", body: "{}" });
  toast("Deleted.");
  loadOutlook();
}

async function applyEmailSuggestion(id) {
  const suggestion = state.emailSuggestions[id];
  const action = normalizeSuggestionAction(suggestion?.action);
  if (action === "Delete") return deleteMail(id, { skipConfirm: true });
  if (action === "Remove") return processCancellation(id);
  if (action === "Read") return markRead(id);
  if (action === "Action") return openOutlookReply(id);
  if (action === "Move") return openMoveMail(id);
  return openMail(id);
}

async function openMoveMail(id) {
  const message = state.outlook.find(item => item.id === id) || state.openMail || {};
  state.pendingMoveMessage = { id, subject: message.subject || "message" };
  $("#move-mail-subject").textContent = message.subject || "Choose a destination folder.";
  $("#move-mail-status").textContent = "";
  $("#move-mail-search").value = "";
  $("#move-mail-folder").value = "";
  state.expandedMoveFolders = new Set();
  $("#move-mail-folder-list").innerHTML = `<p class="empty">Loading folders...</p>`;
  $("#move-mail-dialog").showModal();
  loadMailFolders();
}

async function loadMailFolders() {
  const loadId = state.moveFolderSearchId;
  try {
    const result = await api("/api/outlook/folders");
    if (loadId !== state.moveFolderSearchId || ($("#move-mail-search").value || "").trim().length >= 2) return;
    state.mailFolders = result.data || [];
    renderMoveFolders();
  } catch (error) {
    if (loadId !== state.moveFolderSearchId) return;
    $("#move-mail-status").textContent = `Could not load folders: ${error.message}`;
  }
}

async function loadMoveFolderChildren(folderId) {
  const parentIndex = state.mailFolders.findIndex(folder => folder.id === folderId);
  if (parentIndex < 0) return;
  const parent = state.mailFolders[parentIndex];
  $("#move-mail-status").textContent = `Loading ${parent.path || parent.name}...`;
  try {
    const result = await api(`/api/outlook/folders/${encodeURIComponent(folderId)}/children?path=${encodeURIComponent(parent.path || parent.name)}&depth=${encodeURIComponent((parent.depth || 0) + 1)}`);
    const existing = new Set(state.mailFolders.map(folder => folder.id));
    const children = (result.data || []).filter(folder => !existing.has(folder.id));
    state.mailFolders.splice(parentIndex + 1, 0, ...children);
    state.expandedMoveFolders.add(folderId);
    $("#move-mail-status").textContent = "";
    renderMoveFolders();
  } catch (error) {
    $("#move-mail-status").textContent = `Could not load subfolders: ${error.message}`;
  }
}

function collapseMoveFolder(folderId) {
  const parent = state.mailFolders.find(folder => folder.id === folderId);
  if (!parent) return;
  const parentDepth = parent.depth || 0;
  const parentIndex = state.mailFolders.findIndex(folder => folder.id === folderId);
  let end = parentIndex + 1;
  while (end < state.mailFolders.length && (state.mailFolders[end].depth || 0) > parentDepth) {
    state.expandedMoveFolders.delete(state.mailFolders[end].id);
    end++;
  }
  state.mailFolders.splice(parentIndex + 1, end - parentIndex - 1);
  state.expandedMoveFolders.delete(folderId);
  renderMoveFolders();
}

function recentMoveFolders() {
  try {
    const rows = JSON.parse(localStorage.getItem(RECENT_MOVE_FOLDERS_KEY) || "[]");
    return Array.isArray(rows) ? rows : [];
  } catch {
    return [];
  }
}

function saveRecentMoveFolder(folder) {
  const recent = recentMoveFolders().filter(item => item.id !== folder.id);
  localStorage.setItem(RECENT_MOVE_FOLDERS_KEY, JSON.stringify([{ id: folder.id, path: folder.path || folder.name, name: folder.name }, ...recent].slice(0, 8)));
}

function renderMoveFolders() {
  const query = ($("#move-mail-search").value || "").trim().toLowerCase();
  const recentIds = recentMoveFolders().map(item => item.id);
  const byId = new Map(state.mailFolders.map(folder => [folder.id, folder]));
  const recent = recentIds.map(id => byId.get(id)).filter(Boolean);
  const regular = state.mailFolders.filter(folder => !recentIds.includes(folder.id));
  const rows = [...recent.map(folder => ({ ...folder, recent: true })), ...regular]
    .filter(folder => {
      const haystack = `${folder.name || ""} ${folder.path || ""}`.toLowerCase();
      return !query || haystack.includes(query);
    });
  $("#move-mail-folder-list").innerHTML = rows.length ? rows.map(folder => `
    <div class="move-folder-row" style="--folder-depth:${Number(folder.depth || 0)}">
      ${folder.childFolderCount ? `<button type="button" class="move-folder-toggle" data-move-folder-toggle="${escapeHtml(folder.id)}" title="${state.expandedMoveFolders.has(folder.id) ? "Collapse" : "Expand"}">${state.expandedMoveFolders.has(folder.id) ? "▾" : "▸"}</button>` : `<span class="move-folder-spacer"></span>`}
      <button type="button" class="move-folder-option ${$("#move-mail-folder").value === folder.id ? "selected" : ""}" data-move-folder-id="${escapeHtml(folder.id)}">
      <span>${folder.recent ? "Recent · " : ""}${escapeHtml(folder.path || folder.name)}</span>
      <span class="time">${folder.wellKnown ? "Mailbox" : "Inbox subfolder"}</span>
    </button>
    </div>
  `).join("") : `<p class="empty">No matching folders.</p>`;
}

function scheduleMoveFolderSearch() {
  clearTimeout(state.moveFolderSearchTimer);
  const searchId = ++state.moveFolderSearchId;
  const query = ($("#move-mail-search").value || "").trim();
  if (query.length < 2) {
    loadMailFolders();
    return;
  }
  $("#move-mail-status").textContent = "Searching deep folder paths; first search may take up to 30 seconds...";
  state.moveFolderSearchTimer = setTimeout(async () => {
    try {
      const result = await api(`/api/outlook/folders/search?q=${encodeURIComponent(query)}`);
      if (searchId !== state.moveFolderSearchId) return;
      state.mailFolders = result.data || [];
      state.expandedMoveFolders = new Set();
      $("#move-mail-status").textContent = state.mailFolders.length ? "" : "No matching folders found.";
      renderMoveFolders();
    } catch (error) {
      if (searchId !== state.moveFolderSearchId) return;
      $("#move-mail-status").textContent = `Search failed: ${error.message}`;
    }
  }, 400);
}

async function moveMail() {
  const pending = state.pendingMoveMessage;
  if (!pending) return;
  const folderId = $("#move-mail-folder").value;
  const folder = state.mailFolders.find(item => item.id === folderId);
  if (!folderId) return toast("Choose a folder first.");
  $("#move-mail-status").textContent = "Moving...";
  $("#move-mail-apply").disabled = true;
  try {
    await api(`/api/outlook/messages/${encodeURIComponent(pending.id)}/move`, {
      method: "POST",
      body: JSON.stringify({ destinationId: folderId, destinationPath: folder?.path || folder?.name || "" })
    });
    $("#move-mail-dialog").close();
    if (folder) saveRecentMoveFolder(folder);
    state.outlook = state.outlook.filter(message => message.id !== pending.id);
    state.pendingMoveMessage = null;
    toast("Moved.");
    renderOutlook();
    setTimeout(loadOutlook, 1500);
  } catch (error) {
    $("#move-mail-status").textContent = `Move failed: ${error.message}`;
  } finally {
    $("#move-mail-apply").disabled = false;
  }
}

async function respondMeeting(id, response) {
  const message = state.outlook.find(item => item.id === id) || state.openMail || {};
  state.pendingMeetingResponse = { id, response };
  const labels = { accept: "Accept", tentative: "Maybe", decline: "Decline" };
  $("#meeting-response-title").textContent = `${labels[response] || "Respond"} to meeting`;
  $("#meeting-response-context").textContent = `${message.subject || "Meeting"}${meetingTimeLine(message) ? ` · ${meetingTimeLine(message)}` : ""}`;
  $("#meeting-response-comment").value = "";
  $("#meeting-response-status").textContent = "";
  $("#meeting-response-with").textContent = `${labels[response] || "Respond"} with reply`;
  $("#meeting-response-without").textContent = `${labels[response] || "Respond"} without reply`;
  $("#meeting-response-dialog").showModal();
}

async function sendMeetingResponse(sendResponse) {
  const pending = state.pendingMeetingResponse;
  if (!pending) return;
  const withButton = $("#meeting-response-with");
  const withoutButton = $("#meeting-response-without");
  const comment = $("#meeting-response-comment").value.trim();
  $("#meeting-response-status").textContent = "Responding...";
  withButton.disabled = true;
  withoutButton.disabled = true;
  try {
    await api(`/api/outlook/messages/${encodeURIComponent(pending.id)}/meeting-respond`, {
      method: "POST",
      body: JSON.stringify({ response: pending.response, sendResponse, comment: sendResponse ? comment : "" })
    });
    $("#meeting-response-dialog").close();
    const response = pending.response;
    state.pendingMeetingResponse = null;
    state.outlook = state.outlook.filter(message => message.id !== pending.id);
    renderOutlook();
    toast(`Meeting ${response === "tentative" ? "tentatively accepted" : `${response}ed`}; request removed.`);
    loadToday();
    setTimeout(loadOutlook, 1500);
  } catch (error) {
    $("#meeting-response-status").textContent = `Response failed: ${error.message}`;
  } finally {
    withButton.disabled = false;
    withoutButton.disabled = false;
  }
}

function resetMeetingResponseModal() {
  state.pendingMeetingResponse = null;
  $("#meeting-response-status").textContent = "";
  $("#meeting-response-comment").value = "";
  $("#meeting-response-with").disabled = false;
  $("#meeting-response-without").disabled = false;
}

async function processCancellation(id) {
  if (!confirm("Remove this canceled meeting from your calendar and inbox?")) return;
  await api(`/api/outlook/messages/${encodeURIComponent(id)}/process-cancellation`, { method: "POST", body: "{}" });
  toast("Canceled meeting processed.");
  await Promise.all([loadOutlook(), loadToday()]);
}

async function teachEmailSuggestion(id) {
  const message = state.outlook.find(item => item.id === id);
  const suggestion = state.emailSuggestions[id];
  if (!message || !suggestion) return;
  const reason = prompt(`Why was "${suggestion.action}" wrong for this email?`);
  if (!reason) return;
  await api("/api/outlook/suggestions/feedback", {
    method: "POST",
    body: JSON.stringify({
      id,
      subject: message.subject,
      action: suggestion.action,
      reason
    })
  });
  toast("Feedback saved. Future recommendations will use it.");
  delete state.emailSuggestions[id];
  renderOutlook();
}

async function updateFilePref(key, action) {
  await api("/api/files/prefs", {
    method: "POST",
    body: JSON.stringify({ key, action })
  });
  toast(action === "hide" ? "Hidden from Recent Files." : "Recent Files updated.");
  loadFiles();
}

async function showHiddenFiles() {
  const result = await api("/api/files/hidden");
  const hidden = result.hidden || [];
  $("#hidden-files-list").innerHTML = hidden.length ? hidden.map(key => `
    <article class="item">
      <div class="item-title"><span>${escapeHtml(displayHiddenFileName(key))}</span></div>
      <div class="item-subtitle">${escapeHtml(key)}</div>
      <div class="item-actions">
        <button class="small primary" data-restore-file="${escapeHtml(key)}">Restore</button>
      </div>
    </article>
  `).join("") : `<p class="empty">No hidden files.</p>`;
  $("#hidden-files-dialog").showModal();
}

function displayHiddenFileName(key = "") {
  try {
    if (/^https?:/i.test(key)) return decodeURIComponent(new URL(key).pathname.split("/").pop() || key);
  } catch {}
  return key.split(/[\\/]/).pop() || key;
}

async function openMail(id) {
  $("#mail-view-subject").textContent = "Loading email...";
  $("#mail-view-meta").textContent = "";
  $("#mail-view-meeting").classList.add("hidden");
  $("#mail-view-meeting").textContent = "";
  $("#mail-view-body").innerHTML = `<p class="empty">Loading...</p>`;
  $("#mail-view-dialog").showModal();
  try {
    const message = await api(`/api/outlook/messages/${encodeURIComponent(id)}`);
    state.openMail = message;
    const body = message.body?.content || message.preview || "";
    $("#mail-view-subject").textContent = message.subject || "(no subject)";
    $("#mail-view-meta").textContent = `${message.from?.name || message.from?.address || "Unknown"} · ${new Date(message.receivedDateTime).toLocaleString()}`;
    renderMailMeetingActions(message);
    $("#mail-view-body").innerHTML = message.body?.contentType === "html" ? body : `<pre>${escapeHtml(body)}</pre>`;
  } catch (error) {
    $("#mail-view-subject").textContent = "Email failed to open";
    $("#mail-view-body").innerHTML = `<p class="empty">${escapeHtml(error.message)}</p>`;
  }
}

function renderMailMeetingActions(message) {
  const isMeeting = message.isMeetingRequest || message.isMeetingCancellation;
  const meetingInfo = $("#mail-view-meeting");
  meetingInfo.classList.toggle("hidden", !isMeeting);
  meetingInfo.textContent = isMeeting
    ? (meetingTimeLine(message) || "Meeting time was not included in this request.")
    : "";
  document.querySelectorAll(".meeting-action").forEach(button => button.classList.toggle("hidden", !message.isMeetingRequest));
  $("#mail-view-reply").classList.toggle("hidden", isMeeting);
  $("#mail-view-reply-all").classList.toggle("hidden", isMeeting);
  $("#mail-view-forward").classList.toggle("hidden", false);
  $("#mail-view-accept").dataset.messageId = message.id;
  $("#mail-view-tentative").dataset.messageId = message.id;
  $("#mail-view-decline").dataset.messageId = message.id;
}

async function saveSettings() {
  state.config = await api("/api/config/automation", {
    method: "POST",
    body: JSON.stringify({
      outlook: $("#outlook-mode").value,
      teams: $("#teams-mode").value,
      outlookSignature: $("#outlook-signature").value,
      teamsSignature: $("#teams-signature").value,
      allowAutoSend: false
    })
  });
  $("#settings-dialog").close();
  toast("Automation settings saved.");
}

function switchView(view) {
  $("#dashboard-view").classList.toggle("hidden", view !== "dashboard");
  $("#skills-view").classList.toggle("hidden", view !== "skills");
  $("#trust-view").classList.toggle("hidden", view !== "trust");
  localStorage.setItem("daily-hub-view", view);
  if (view === "trust") loadTrustInventory();
}

function getLayouts() {
  const layouts = JSON.parse(localStorage.getItem(DASHBOARD_LAYOUTS_KEY) || "null");
  if (layouts?.items?.length) return layouts;
  const legacyLayout = JSON.parse(localStorage.getItem(LEGACY_DASHBOARD_LAYOUT_KEY) || "{}");
  const legacyCollapsed = JSON.parse(localStorage.getItem(LEGACY_DASHBOARD_COLLAPSED_KEY) || "[]");
  const initial = {
    activeId: "default",
    items: [{ id: "default", name: "Default", layout: legacyLayout, collapsed: legacyCollapsed }]
  };
  localStorage.setItem(DASHBOARD_LAYOUTS_KEY, JSON.stringify(initial));
  localStorage.setItem(ACTIVE_DASHBOARD_LAYOUT_KEY, "default");
  return initial;
}

function saveLayouts(layouts) {
  localStorage.setItem(DASHBOARD_LAYOUTS_KEY, JSON.stringify(layouts));
  localStorage.setItem(ACTIVE_DASHBOARD_LAYOUT_KEY, layouts.activeId);
}

function activeLayout() {
  const layouts = getLayouts();
  const activeId = localStorage.getItem(ACTIVE_DASHBOARD_LAYOUT_KEY) || layouts.activeId || "default";
  return layouts.items.find(item => item.id === activeId) || layouts.items[0];
}

function updateActiveLayout(patch) {
  const layouts = getLayouts();
  const current = activeLayout();
  layouts.activeId = current.id;
  layouts.items = layouts.items.map(item => item.id === current.id ? { ...item, ...patch } : item);
  saveLayouts(layouts);
}

function renderLayoutPicker() {
  const layouts = getLayouts();
  const active = activeLayout();
  $("#layout-select").innerHTML = [
    ...layouts.items.map(item => `<option value="${escapeHtml(item.id)}" ${item.id === active.id ? "selected" : ""}>Layout: ${escapeHtml(item.name)}</option>`),
    `<option value="__rename">Rename current...</option>`,
    `<option value="__delete">Delete current...</option>`,
    `<option value="__reset">Reset current...</option>`
  ].join("");
}

function addDashboardLayout() {
  const name = prompt("New layout name", "New Layout");
  if (!name) return;
  const layouts = getLayouts();
  const current = activeLayout();
  const id = `layout-${Date.now()}`;
  layouts.items.push({ id, name: name.trim(), layout: { ...(current.layout || {}) }, collapsed: [...(current.collapsed || [])] });
  layouts.activeId = id;
  saveLayouts(layouts);
  renderLayoutPicker();
  location.reload();
}

function handleLayoutSelect(value) {
  const layouts = getLayouts();
  const current = activeLayout();
  if (value === "__rename") {
    const name = prompt("Layout name", current.name);
    if (name) {
      layouts.items = layouts.items.map(item => item.id === current.id ? { ...item, name: name.trim() } : item);
      saveLayouts(layouts);
    }
  } else if (value === "__delete") {
    if (layouts.items.length <= 1) return alert("You need at least one layout.");
    if (confirm(`Delete layout "${current.name}"?`)) {
      layouts.items = layouts.items.filter(item => item.id !== current.id);
      layouts.activeId = layouts.items[0].id;
      saveLayouts(layouts);
      location.reload();
      return;
    }
  } else if (value === "__reset") {
    if (confirm(`Reset layout "${current.name}"?`)) {
      updateActiveLayout({ layout: {}, collapsed: [] });
      location.reload();
      return;
    }
  } else {
    layouts.activeId = value;
    saveLayouts(layouts);
    location.reload();
    return;
  }
  renderLayoutPicker();
}

async function loadTrustInventory() {
  const data = await api("/api/trust/inventory");
  const version = $("#trust-version");
  if (version) version.textContent = `Daily Hub version ${window.DAILY_HUB_VERSION || ""}`;
  $("#trust-surfaces").innerHTML = data.dataSurfaces.map(surface => `
    <article class="item">
      <div class="item-title"><span>${escapeHtml(surface.area)}</span><span class="time">${escapeHtml(surface.risk)}</span></div>
      <div class="item-preview">${escapeHtml(surface.data)}</div>
      <div class="item-subtitle">${escapeHtml(surface.storage)}</div>
    </article>
  `).join("");
  $("#trust-files").innerHTML = data.localFiles.map(file => `
    <article class="item">
      <div class="item-title"><span>${escapeHtml(file.label)}</span><span class="time">${file.exists ? `${file.count} items` : "not present"}</span></div>
      <div class="item-preview">${escapeHtml(file.sensitivity)}</div>
      <div class="item-subtitle">${escapeHtml(file.source)} · ${file.sizeBytes || 0} bytes</div>
    </article>
  `).join("");
}

async function exportTrustData() {
  const data = await api("/api/trust/export");
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: "application/json" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = `daily-hub-local-data-${new Date().toISOString().slice(0, 10)}.json`;
  a.click();
  URL.revokeObjectURL(a.href);
}

async function clearTrustData(target) {
  if (!confirm(`Clear ${target}? This only affects local Daily Hub data.`)) return;
  await api("/api/trust/clear", { method: "POST", body: JSON.stringify({ target }) });
  toast("Local data cleared.");
  await Promise.allSettled([loadTrustInventory(), loadAll()]);
}

async function acceptWorkIqEula() {
  const button = $("#trust-workiq-eula");
  button.disabled = true;
  try {
    await api("/api/trust/workiq-eula", { method: "POST", body: "{}" });
    toast("WorkIQ EULA accepted.");
    await Promise.allSettled([loadOutlook(), loadToday()]);
  } catch (error) {
    toast(`WorkIQ EULA failed: ${error.message}`);
  } finally {
    button.disabled = false;
  }
}

async function launchSkill(skillName, card) {
  const runtime = card.querySelector(".skill-runtime")?.value || "copilot";
  const filePath = card.querySelector(".skill-file")?.value.trim() || "";
  const context = card.querySelector(".skill-context")?.value.trim() || "";
  const result = await api("/api/skills/launch", {
    method: "POST",
    body: JSON.stringify({ runtime, skill: skillName, filePath, context })
  });
  if (runtime === "scout") {
    toast(`Copied Scout invocation: ${result.invocation}`);
  } else {
    toast(`Launched /${skillName} in Copilot CLI.`);
  }
  resetSkillTile(card);
}

function resetSkillTile(card) {
  if (!card) return;
  const runtime = card.querySelector(".skill-runtime");
  const file = card.querySelector(".skill-file");
  const context = card.querySelector(".skill-context");
  if (runtime) runtime.value = "copilot";
  if (file) file.value = "";
  if (context) context.value = "";
}

function connectEvents() {
  const events = new EventSource("/api/events");
  events.addEventListener("update", event => {
    const data = JSON.parse(event.data);
    if (data.tile === "outlook") {
      state.outlook = data.data || [];
      seedEmailSuggestionFallbacks();
      renderOutlook();
      loadEmailSuggestions();
      toast("Outlook updated.");
    }
    if (data.tile === "teams") {
      state.teams = data.data?.chats || [];
      state.channels = data.data?.channels || [];
      renderTeams();
      toast("Teams updated.");
    }
    if (data.tile === "people") {
      state.people = data.data || [];
      renderPeople();
    }
    if (data.tile === "files") loadFiles();
    if (data.tile === "skills") loadSkills();
  });
}

function bindEvents() {
  $("#refresh-all").addEventListener("click", loadAll);
  $("#privacy-toggle").addEventListener("click", () => applyPrivacyMode(localStorage.getItem("daily-hub-privacy-mode") !== "1"));
  $("#trust-refresh").addEventListener("click", loadTrustInventory);
  $("#trust-export").addEventListener("click", exportTrustData);
  $("#trust-workiq-eula").addEventListener("click", acceptWorkIqEula);
  $("#dashboard-reset").addEventListener("click", () => {
    if (!confirm("Reset Dashboard tile positions and sizes? Skills layout will not change.")) return;
    updateActiveLayout({ layout: {}, collapsed: [] });
    location.reload();
  });
  renderLayoutPicker();
  $("#layout-add").addEventListener("click", addDashboardLayout);
  $("#layout-select").addEventListener("change", event => handleLayoutSelect(event.target.value));
  $("#theme-toggle").addEventListener("click", () => {
    $("#theme-menu").classList.toggle("hidden");
  });
  renderThemeMenu();
  $("#settings-open").addEventListener("click", () => $("#settings-dialog").showModal());
  $("#settings-save").addEventListener("click", saveSettings);
  $("#email-new").addEventListener("click", () => openEmailModal());
  $("#email-send").addEventListener("click", sendNewEmail);
  $("#email-cancel").addEventListener("click", () => $("#email-dialog").close());
  $("#email-compose").addEventListener("click", composeEmailDraft);
  $("#email-rewrite").addEventListener("click", () => rewriteCompose("email"));
  $("#move-mail-search").addEventListener("input", scheduleMoveFolderSearch);
  $("#mail-view-reply").addEventListener("click", () => {
    if (!state.openMail) return;
    $("#mail-view-dialog").close();
    openOutlookReply(state.openMail.id);
  });
  $("#mail-view-reply-all").addEventListener("click", () => {
    if (!state.openMail) return;
    $("#mail-view-dialog").close();
    openEmailReplyAll(state.openMail);
  });
  $("#mail-view-forward").addEventListener("click", () => {
    if (!state.openMail) return;
    $("#mail-view-dialog").close();
    openEmailForward(state.openMail);
  });
  $("#mail-view-open-web").addEventListener("click", () => {
    if (state.openMail?.webLink) window.open(state.openMail.webLink, "_blank", "noopener,noreferrer");
  });
  $("#mail-view-accept").addEventListener("click", () => respondMeeting($("#mail-view-accept").dataset.messageId, "accept"));
  $("#mail-view-tentative").addEventListener("click", () => respondMeeting($("#mail-view-tentative").dataset.messageId, "tentative"));
  $("#mail-view-decline").addEventListener("click", () => respondMeeting($("#mail-view-decline").dataset.messageId, "decline"));
  $("#meeting-response-with").addEventListener("click", () => sendMeetingResponse(true));
  $("#meeting-response-without").addEventListener("click", () => sendMeetingResponse(false));
  $("#meeting-response-dialog").addEventListener("close", resetMeetingResponseModal);
  $("#chat-send").addEventListener("click", sendDirectChat);
  $("#chat-cancel").addEventListener("click", () => $("#chat-dialog").close());
  $("#chat-rewrite").addEventListener("click", () => rewriteCompose("teams"));
  $("#teams-quick-compose").addEventListener("click", quickComposeTeams);
  $("#teams-quick").addEventListener("keydown", event => {
    if (event.key === "Enter") quickComposeTeams();
  });
  $("#task-add").addEventListener("click", addTask);
  $("#files-hidden-open").addEventListener("click", showHiddenFiles);
  $("#channels-open").addEventListener("click", openChannelPicker);
  document.querySelectorAll("[data-teams-section-toggle]").forEach(button => button.addEventListener("click", () => {
    const section = button.dataset.teamsSectionToggle;
    const key = `daily-hub-teams-${section}-collapsed`;
    const next = localStorage.getItem(key) !== "1";
    localStorage.setItem(key, next ? "1" : "0");
    renderTeams();
  }));
  $("#channel-search").addEventListener("input", renderChannelBrowser);
  $("#shortcut-add").addEventListener("click", addShortcut);
  $("#shortcut-browse").addEventListener("click", browseShortcut);
  $("#shortcut-file-picker").addEventListener("change", event => {
    const file = event.target.files?.[0];
    if (!file) return;
    $("#shortcut-name").value = file.name.replace(/\.[^.]+$/, "");
    $("#shortcut-target").value = file.path || file.name;
    event.target.value = "";
  });
  $("#note-add").addEventListener("click", addNote);
  $("#ai-compose").addEventListener("click", composeReply);
  $("#reply-send").addEventListener("click", sendReply);
  $("#reply-cancel").addEventListener("click", () => $("#reply-dialog").close());
  $("#skill-filter").addEventListener("input", renderSkills);
  $("#skill-picker").addEventListener("change", renderSkillPreviewEditor);
  $("#skill-add").addEventListener("click", addSkillTile);
  $("#people-filter").addEventListener("input", renderPeople);
  document.querySelectorAll("[data-view-button]").forEach(button => {
    button.addEventListener("click", () => switchView(button.dataset.viewButton));
  });
  initTileLayout();

  document.addEventListener("click", event => {
    const refresh = event.target.closest("[data-refresh]")?.dataset.refresh;
    if (refresh === "outlook") loadOutlook();
    if (refresh === "teams") loadTeams();
    if (refresh === "people") loadPeople();
    if (refresh === "files") loadFiles();
    if (refresh === "skills") loadSkills();

    const chat = event.target.closest("[data-chat-id]")?.dataset.chatId;
    if (chat && !event.target.closest("[data-chat-pin]")) openChat(chat);

    const outlookRow = event.target.closest("[data-outlook-row]")?.dataset.outlookRow;
    if (outlookRow && !event.target.closest("button, summary, a, .reply-menu")) openMail(decodeURIComponent(outlookRow));

    const todayMeeting = event.target.closest("[data-today-meeting]")?.dataset.todayMeeting;
    if (todayMeeting && !event.target.closest("a, button")) openTodayMeeting(decodeURIComponent(todayMeeting));

    const reminderSnooze = event.target.closest("[data-reminder-snooze]")?.dataset.reminderSnooze;
    if (reminderSnooze) snoozeReminder(reminderSnooze);

    const reminderDismiss = event.target.closest("[data-reminder-dismiss]")?.dataset.reminderDismiss;
    if (reminderDismiss) dismissReminder(reminderDismiss);

    if (event.target.closest("#meeting-reminder-snooze-all")) {
      [...state.activeReminders].forEach(meeting => snoozeReminder(meeting.id));
    }

    if (event.target.closest("#meeting-reminder-dismiss-all")) {
      [...state.activeReminders].forEach(meeting => dismissReminder(meeting.id));
    }

    const meetingResponse = event.target.closest("[data-meeting-response]");
    if (meetingResponse) respondMeeting(decodeURIComponent(meetingResponse.dataset.meetingResponse), meetingResponse.dataset.response);

    const meetingCancel = event.target.closest("[data-meeting-cancel]")?.dataset.meetingCancel;
    if (meetingCancel) processCancellation(decodeURIComponent(meetingCancel));

    const teachSuggestion = event.target.closest("[data-suggestion-teach]")?.dataset.suggestionTeach;
    if (teachSuggestion) teachEmailSuggestion(decodeURIComponent(teachSuggestion));

    const applySuggestion = event.target.closest("[data-suggestion-apply]")?.dataset.suggestionApply;
    if (applySuggestion) applyEmailSuggestion(decodeURIComponent(applySuggestion));

    const chatPin = event.target.closest("[data-chat-pin]");
    if (chatPin) pinChat(chatPin.dataset.chatPin, chatPin.dataset.pinAction);

    const replyId = event.target.closest("[data-outlook-reply]")?.dataset.outlookReply;
    if (replyId) openOutlookReply(decodeURIComponent(replyId));

    const replyAllId = event.target.closest("[data-outlook-reply-all]")?.dataset.outlookReplyAll;
    if (replyAllId) openOutlookReplyAll(decodeURIComponent(replyAllId));

    const forwardId = event.target.closest("[data-outlook-forward]")?.dataset.outlookForward;
    if (forwardId) openOutlookForward(decodeURIComponent(forwardId));

    const moveId = event.target.closest("[data-outlook-move]")?.dataset.outlookMove;
    if (moveId) openMoveMail(decodeURIComponent(moveId));

    const readId = event.target.closest("[data-outlook-read]")?.dataset.outlookRead;
    if (readId) markRead(decodeURIComponent(readId));

    const openId = event.target.closest("[data-outlook-open]")?.dataset.outlookOpen;
    if (openId) openMail(decodeURIComponent(openId));

    const deleteId = event.target.closest("[data-outlook-delete]")?.dataset.outlookDelete;
    if (deleteId) deleteMail(decodeURIComponent(deleteId));

    if (event.target.closest("#move-mail-apply")) moveMail();
    const moveToggle = event.target.closest("[data-move-folder-toggle]")?.dataset.moveFolderToggle;
    if (moveToggle) {
      const id = moveToggle;
      if (state.expandedMoveFolders.has(id)) collapseMoveFolder(id);
      else loadMoveFolderChildren(id);
    }
    const moveFolder = event.target.closest("[data-move-folder-id]")?.dataset.moveFolderId;
    if (moveFolder) {
      $("#move-mail-folder").value = moveFolder;
      renderMoveFolders();
    }
    if (event.target.closest("#move-mail-cancel")) {
      state.pendingMoveMessage = null;
      $("#move-mail-dialog").close();
    }

    if (event.target.closest("#teams-reply")) openTeamsReply();
    if (event.target.closest("#teams-inline-compose")) composeInlineTeamsReply();
    if (event.target.closest("#teams-inline-send")) sendInlineTeamsReply();
    if (event.target.closest("#teams-inline-clear")) {
      $("#teams-inline-body").value = "";
      $("#teams-inline-instruction").value = "";
      $("#teams-inline-status").textContent = "";
      $("#teams-inline-reply")?.classList.add("hidden");
    }
    if (event.target.closest("#channel-reply")) openChannelReply();

    const replySource = event.target.closest("[data-reply-open-source]")?.dataset.replyOpenSource;
    if (replySource) openMail(decodeURIComponent(replySource));

    const channelMessage = event.target.closest("[data-channel-message]");
    if (channelMessage) openChannelMessage(channelMessage.dataset.channelMessage, channelMessage.dataset.teamId, channelMessage.dataset.channelId);

    const skillName = event.target.closest("[data-skill-launch]")?.dataset.skillLaunch;
    if (skillName) launchSkill(skillName, event.target.closest(".skill-card"));

    const skillRefresh = event.target.closest("[data-skill-refresh]")?.dataset.skillRefresh;
    if (skillRefresh) {
      resetSkillTile(event.target.closest(".skill-card"));
      toast(`Refreshed /${skillRefresh}.`);
    }

    const skillRemove = event.target.closest("[data-skill-remove]")?.dataset.skillRemove;
    if (skillRemove) removeSkillTile(skillRemove);

    const filePref = event.target.closest("[data-file-pref]");
    if (filePref) {
      event.preventDefault();
      event.stopPropagation();
      updateFilePref(filePref.dataset.filePref, filePref.dataset.fileAction);
    }

    const restoreFile = event.target.closest("[data-restore-file]")?.dataset.restoreFile;
    if (restoreFile) {
      event.preventDefault();
      event.stopPropagation();
      updateFilePref(restoreFile, "restoreHidden").then(showHiddenFiles);
    }

    const shortcutOpen = event.target.closest("[data-shortcut-open]")?.dataset.shortcutOpen;
    if (shortcutOpen) openShortcut(shortcutOpen);

    const shortcutDelete = event.target.closest("[data-shortcut-delete]")?.dataset.shortcutDelete;
    if (shortcutDelete) api(`/api/shortcuts/${encodeURIComponent(shortcutDelete)}/delete`, { method: "POST", body: "{}" }).then(result => {
      state.shortcuts = result.data || [];
      renderShortcuts();
    });

    const shortcutEdit = event.target.closest("[data-shortcut-edit]")?.dataset.shortcutEdit;
    if (shortcutEdit) editShortcut(shortcutEdit);

    const personEmail = event.target.closest("[data-person-email]");
    if (personEmail) openEmailModal(personEmail.dataset.personEmail, personEmail.dataset.personName);

    const personChat = event.target.closest("[data-person-chat]");
    if (personChat) openChatModal(personChat.dataset.personChat, personChat.dataset.personName);

    const noteEdit = event.target.closest("[data-note-edit]");
    if (noteEdit) {
      const item = noteEdit.closest(".item");
      item.querySelector(".item-preview").classList.add("hidden");
      item.querySelector(".note-edit").classList.remove("hidden");
      noteEdit.classList.add("hidden");
      item.querySelector("[data-note-save]").classList.remove("hidden");
    }

    const noteSave = event.target.closest("[data-note-save]")?.dataset.noteSave;
    if (noteSave) {
      const text = event.target.closest(".item").querySelector(".note-edit").value;
      api(`/api/notes/${encodeURIComponent(noteSave)}/update`, { method: "POST", body: JSON.stringify({ text }) }).then(result => {
        state.notes = result.data || [];
        renderNotes();
      });
    }

    const noteDelete = event.target.closest("[data-note-delete]")?.dataset.noteDelete;
    if (noteDelete) api(`/api/notes/${encodeURIComponent(noteDelete)}/delete`, { method: "POST", body: "{}" }).then(result => {
      state.notes = result.data || [];
      renderNotes();
    });

    const taskToggle = event.target.closest("[data-task-toggle]")?.dataset.taskToggle;
    if (taskToggle) updateTask(taskToggle, "toggle");

    const taskDelete = event.target.closest("[data-task-delete]")?.dataset.taskDelete;
    if (taskDelete) updateTask(taskDelete, "delete");

    const channelFollow = event.target.closest("[data-channel-follow]");
    if (channelFollow) toggleChannelFollow(channelFollow);

    const themeChoice = event.target.closest("[data-theme-choice]")?.dataset.themeChoice;
    if (themeChoice) {
      applyTheme(themeChoice);
      $("#theme-menu").classList.add("hidden");
    }

    const clearTrust = event.target.closest("[data-clear-trust]")?.dataset.clearTrust;
    if (clearTrust) clearTrustData(clearTrust);

  });

  document.addEventListener("click", event => {
    if (!event.target.closest(".theme-picker")) $("#theme-menu").classList.add("hidden");
  }, true);
  initItemReorder("shortcuts-list", "shortcuts");
  initItemReorder("people-list", "people");
  initItemReorder("skills-list", "skills");
}

function initItemReorder(listId, kind) {
  const list = document.getElementById(listId);
  if (!list) return;
  list.addEventListener("dragstart", event => {
    const row = event.target.closest(`[data-reorder-kind="${kind}"]`);
    if (!row) return;
    row.classList.add("dragging");
    event.dataTransfer.setData("text/plain", row.dataset.reorderId);
  });
  list.addEventListener("dragend", event => {
    const row = event.target.closest(`[data-reorder-kind="${kind}"]`);
    if (row) row.classList.remove("dragging");
  });
  list.addEventListener("dragover", event => {
    event.preventDefault();
    const dragging = list.querySelector(".dragging");
    if (!dragging) return;
    const after = [...list.querySelectorAll(`[data-reorder-kind="${kind}"]:not(.dragging)`)]
      .find(row => event.clientY < row.getBoundingClientRect().top + row.getBoundingClientRect().height / 2);
    if (after) list.insertBefore(dragging, after);
    else list.appendChild(dragging);
  });
  list.addEventListener("drop", async event => {
    event.preventDefault();
    const order = [...list.querySelectorAll(`[data-reorder-kind="${kind}"]`)].map(row => row.dataset.reorderId);
    if (kind === "shortcuts") await saveShortcutOrder(order);
    if (kind === "people") await savePeopleOrder(order);
    if (kind === "skills") {
      state.addedSkills = order;
      saveAddedSkills();
    }
  });
}

async function saveShortcutOrder(order) {
  state.shortcuts = order.map(id => state.shortcuts.find(item => item.id === id)).filter(Boolean);
  await api("/api/shortcuts/reorder", { method: "POST", body: JSON.stringify({ order }) });
}

async function savePeopleOrder(order) {
  state.people = order.map(id => state.people.find(item => item.id === id)).filter(Boolean);
  await api("/api/people/reorder", { method: "POST", body: JSON.stringify({ order }) });
}

async function pinChat(chatId, action) {
  const result = await api(`/api/teams/chats/${encodeURIComponent(chatId)}/${action}`, { method: "POST", body: "{}" });
  state.teams = result.data?.chats || [];
  state.channels = result.data?.channels || [];
  renderTeams();
}

async function updateTask(id, action) {
  const result = await api(`/api/tasks/${encodeURIComponent(id)}/${action}`, { method: "POST", body: "{}" });
  state.today.tasks = result.data || [];
  renderToday();
}

async function openChannelPicker() {
  $("#channels-dialog").showModal();
  $("#channel-picker-list").innerHTML = `<p class="empty">Loading channels...</p>`;
  const result = await api("/api/teams/channels-browser");
  state.channelBrowser = result.teams || [];
  renderChannelBrowser();
}

function renderChannelBrowser() {
  const q = ($("#channel-search").value || "").toLowerCase();
  const teams = state.channelBrowser.map(team => {
    const channels = (team.channels || []).filter(channel => {
      const haystack = `${team.displayName} ${channel.displayName}`.toLowerCase();
      return !q || haystack.includes(q);
    });
    return { ...team, channels };
  }).filter(team => team.channels.length || (!q && team.error));
  $("#channel-picker-list").innerHTML = teams.map(team => `
    <details class="item channel-team" ${q ? "open" : ""}>
      <summary class="item-title">
        <span>${escapeHtml(team.displayName)}</span>
        <span class="time">${team.channels.length} channels</span>
      </summary>
      ${team.error ? `<p class="item-preview">${escapeHtml(team.error)}</p>` : ""}
      <div class="list compact">
        ${team.channels.map(channel => `
          <label class="channel-option">
            <input type="checkbox" data-channel-follow="${escapeHtml(channel.id)}" data-team-id="${escapeHtml(team.id)}" data-team-name="${escapeHtml(team.displayName)}" data-channel-name="${escapeHtml(channel.displayName)}" data-follow="${channel.followed ? "false" : "true"}" ${channel.followed ? "checked" : ""}>
            <span>${escapeHtml(channel.displayName)}</span>
          </label>
        `).join("")}
      </div>
    </details>
  `).join("") || `<p class="empty">No channels match.</p>`;
}

async function toggleChannelFollow(button) {
  await api("/api/teams/followed-channels", {
    method: "POST",
    body: JSON.stringify({
      teamId: button.dataset.teamId,
      teamName: button.dataset.teamName,
      channelId: button.dataset.channelFollow,
      channelName: button.dataset.channelName,
      follow: button.dataset.follow === "true"
    })
  });
  const team = state.channelBrowser.find(item => item.id === button.dataset.teamId);
  const channel = team?.channels?.find(item => item.id === button.dataset.channelFollow);
  if (channel) channel.followed = button.dataset.follow === "true";
  await Promise.all([loadTeams()]);
  renderChannelBrowser();
}

function initTileLayout() {
  const dashboard = $("#dashboard-view");
  const grid = 20;
  const tiles = [...dashboard.querySelectorAll(".tile[data-tile]")];
  let isCompacting = false;
  const current = activeLayout();
  const savedLayout = current.layout || {};
  const collapsed = new Set(current.collapsed || []);
  tiles.forEach((tile, index) => {
    const layout = savedLayout[tile.dataset.tile] || defaultTileLayout(tile, index);
    applyTileLayout(tile, layout);
    addMoveHandle(tile);
    addCollapseButton(tile);
    setTileCollapsed(tile, collapsed.has(tile.dataset.tile), false);
    tile.querySelector(".tile-header")?.classList.add("drag-handle");
  });
  updateDashboardHeight();

  function defaultTileLayout(tile, index) {
    const gap = grid;
    const smallW = 360;
    const largeW = 700;
    const defaultH = tile.classList.contains("large") ? 520 : 340;
    const width = tile.classList.contains("large") ? largeW : smallW;
    const col = index % 2;
    const row = Math.floor(index / 2);
    return {
      x: 20 + col * (largeW + gap),
      y: 20 + row * (defaultH + gap),
      width,
      height: defaultH
    };
  }

  function applyTileLayout(tile, layout) {
    tile.style.left = `${snap(Math.max(0, layout.x || 0))}px`;
    tile.style.top = `${snap(Math.max(0, layout.y || 0))}px`;
    tile.style.width = `${snap(Math.max(280, layout.width || 360))}px`;
    tile.style.height = `${snap(Math.max(120, layout.height || 320))}px`;
  }

  function currentTileLayout(tile) {
    return {
      x: parseInt(tile.style.left, 10) || 0,
      y: parseInt(tile.style.top, 10) || 0,
      width: Math.round(tile.getBoundingClientRect().width),
      height: Math.round(tile.getBoundingClientRect().height)
    };
  }

  function readLayout() {
    return { ...(activeLayout().layout || {}) };
  }

  function writeLayout(layout) {
    updateActiveLayout({ layout });
  }

  function saveTileLayout(tile) {
    const layout = readLayout();
    const current = currentTileLayout(tile);
    const snapped = {
      x: snap(Math.max(0, current.x)),
      y: snap(Math.max(0, current.y)),
      width: snap(Math.max(280, current.width)),
      height: snap(Math.max(120, current.height))
    };
    applyTileLayout(tile, snapped);
    layout[tile.dataset.tile] = snapped;
    writeLayout(layout);
    updateDashboardHeight();
  }

  function updateDashboardHeight() {
    const bottom = Math.max(...tiles.map(tile => (parseInt(tile.style.top, 10) || 0) + tile.getBoundingClientRect().height), 800);
    dashboard.style.minHeight = `${Math.ceil(bottom + 40)}px`;
  }

  function addCollapseButton(tile) {
    const header = tile.querySelector(".tile-header");
    if (!header || header.querySelector(".tile-collapse")) return;
    const button = document.createElement("button");
    button.className = "small ghost tile-collapse";
    button.type = "button";
    button.title = "Minimize tile";
    button.addEventListener("click", event => {
      event.stopPropagation();
      setTileCollapsed(tile, !tile.classList.contains("collapsed"), true);
    });
    header.appendChild(button);
  }

  function addMoveHandle(tile) {
    const header = tile.querySelector(".tile-header");
    if (!header || header.querySelector(".tile-move")) return;
    const button = document.createElement("button");
    button.className = "small ghost tile-move";
    button.type = "button";
    button.textContent = "⠿";
    button.title = "Drag to move tile";
    button.addEventListener("pointerdown", event => {
      event.preventDefault();
      tile.classList.add("dragging");
      const rect = tile.getBoundingClientRect();
      const parentRect = dashboard.getBoundingClientRect();
      const start = {
        pointerX: event.clientX,
        pointerY: event.clientY,
        x: rect.left - parentRect.left,
        y: rect.top - parentRect.top
      };
      button.setPointerCapture(event.pointerId);
      const onMove = moveEvent => {
        const nextX = snap(Math.max(0, start.x + moveEvent.clientX - start.pointerX));
        const nextY = snap(Math.max(0, start.y + moveEvent.clientY - start.pointerY));
        tile.style.left = `${nextX}px`;
        tile.style.top = `${nextY}px`;
        updateDashboardHeight();
      };
      const onUp = () => {
        tile.classList.remove("dragging");
        saveTileLayout(tile);
        button.removeEventListener("pointermove", onMove);
        button.removeEventListener("pointerup", onUp);
        button.removeEventListener("pointercancel", onUp);
      };
      button.addEventListener("pointermove", onMove);
      button.addEventListener("pointerup", onUp);
      button.addEventListener("pointercancel", onUp);
    });
    header.appendChild(button);
  }

  function setTileCollapsed(tile, isCollapsed, save) {
    tile.classList.toggle("collapsed", isCollapsed);
    const button = tile.querySelector(".tile-collapse");
    if (button) {
      button.textContent = isCollapsed ? "□" : "_";
      button.title = isCollapsed ? "Restore tile" : "Minimize tile";
    }
    if (!save) return;
    const values = new Set(activeLayout().collapsed || []);
    if (isCollapsed) values.add(tile.dataset.tile);
    else values.delete(tile.dataset.tile);
    updateActiveLayout({ collapsed: [...values] });
  }

  function snap(value) {
    return Math.round(value / grid) * grid;
  }

}

async function loadAll() {
  await Promise.allSettled([loadConfig(), loadOutlook(), loadTeams(), loadToday(), loadPeople(), loadFiles(), loadSkills(), loadShortcuts(), loadNotes()]);
}

bindEvents();
connectEvents();
loadAddedSkills();
applyTheme(localStorage.getItem("daily-hub-theme") || "system");
applyPrivacyMode(localStorage.getItem("daily-hub-privacy-mode") === "1");
switchView(localStorage.getItem("daily-hub-view") || "dashboard");
loadAll();
setInterval(checkMeetingReminders, 60_000);
