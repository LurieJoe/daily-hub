/* Daily Hub — Frontend Logic */

// One-time migration: rename legacy `agent-hub-*` localStorage keys to `daily-hub-*`,
// preserving the user's saved layouts, themes, and hidden items across the rename.
(function migrateLegacyKeys() {
    try {
        if (localStorage.getItem('daily-hub-migrated')) return;
        const legacy = [];
        for (let i = 0; i < localStorage.length; i++) {
            const k = localStorage.key(i);
            if (k && k.startsWith('agent-hub-')) legacy.push(k);
        }
        legacy.forEach(k => {
            const newKey = 'daily-hub-' + k.slice('agent-hub-'.length);
            if (localStorage.getItem(newKey) === null) {
                localStorage.setItem(newKey, localStorage.getItem(k));
            }
            localStorage.removeItem(k);
        });
        localStorage.setItem('daily-hub-migrated', '1');
    } catch (e) {
        console.warn('localStorage key migration failed:', e);
    }
})();

// ─── Auth ─────────────────────────────────────────────────
async function checkAuth() {
    try {
        const resp = await fetch('/auth/status');
        const data = await resp.json();
        const statusEl = document.getElementById('auth-status');
        const btnEl = document.getElementById('auth-btn');
        if (data.user_name) {
            statusEl.textContent = `● ${data.user_name}`;
            if (data.profile_mismatch) {
                statusEl.textContent += ' ⚠️';
                statusEl.title = `Daily Hub is reading the Outlook profile for "${data.user_name}", which differs from your Windows sign-in (${data.windows_name || 'unknown'}). Mail, Today, and Tasks reflect that mailbox.`;
                statusEl.classList.remove('text-green-300');
                statusEl.classList.add('text-amber-300');
            } else {
                statusEl.title = '';
                statusEl.classList.remove('text-amber-300');
                statusEl.classList.add('text-green-300');
            }
        } else {
            statusEl.textContent = '● Connected';
            statusEl.classList.add('text-green-300');
        }
        btnEl.classList.add('hidden');
    } catch (e) {
        console.error('Auth check failed:', e);
    }
}

// Auth handled via Outlook COM and Teams device code — no browser login needed

// ─── Outlook ──────────────────────────────────────────────

async function refreshOutlook() {
    const list = document.getElementById('outlook-list');
    if (!list.children.length || list.querySelector('.tile-placeholder')) {
        list.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading...</p>';
    }
    try {
        const resp = await fetch('/api/outlook/inbox?top=20&_t=' + Date.now());
        if (resp.status === 401) { list.innerHTML = '<p class="tile-placeholder">Sign in required</p>'; return; }
        const data = await resp.json();
        renderOutlook(data.messages);
    } catch (e) {
        // Only show error if tile has no real content yet (first load)
        if (!list.children.length || list.querySelector('.tile-placeholder')) {
            list.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">Error: ${e.message}</p>`;
        }
    }
}

function renderOutlook(messages) {
    const list = document.getElementById('outlook-list');
    const badge = document.getElementById('outlook-badge');
    
    // Filter out recently-deleted messages (handles stale COM data)
    if (window._deletedMailIds && window._deletedMailIds.size > 0) {
        messages = messages.filter(m => !window._deletedMailIds.has(m.id));
        // Clear suppression after 2 minutes
        if (!window._deletedMailClearTimer) {
            window._deletedMailClearTimer = setTimeout(() => {
                window._deletedMailIds.clear();
                window._deletedMailClearTimer = null;
            }, 120000);
        }
    }
    
    const unread = messages.filter(m => !m.isRead).length;

    if (unread > 0) {
        badge.textContent = unread;
        badge.classList.remove('hidden');
    } else {
        badge.classList.add('hidden');
    }

    if (!messages.length) {
        const cheers = [
            'Inbox Zero for the win!',
            'All done for the day!',
            'Nothing left to read.',
            'Inbox achievement unlocked!',
        ];
        const msg = cheers[Math.floor(Math.random() * cheers.length)];
        list.innerHTML = `<div class="inbox-zero">
            <div class="balloon">🎈</div>
            <div class="headline">${msg}</div>
            <div class="subtext">Enjoy your empty inbox</div>
        </div>`;
        return;
    }

    // Store messages for click handlers — both by index (for ordered display) and by ID (for safe action targeting)
    window._outlookMessages = messages;
    window._outlookMessagesById = new Map(messages.map(m => [m.id, m]));

    // Render generation guard — prevent stale async suggestion fetches from overwriting newer renders
    if (!window._outlookRenderId) window._outlookRenderId = 0;
    const renderId = ++window._outlookRenderId;

    // Fetch triage suggestions and render with them
    fetch('/api/outlook/triage/suggestions?_t=' + Date.now())
        .then(r => r.json())
        .then(data => {
            if (renderId !== window._outlookRenderId) return; // stale render, skip
            window._triageSuggestions = data.suggestions || {};
            _renderMailItems(messages, window._triageSuggestions);
        })
        .catch(() => {
            if (renderId !== window._outlookRenderId) return;
            window._triageSuggestions = {};
            _renderMailItems(messages, {});
        });
}

function _renderMailItems(messages, suggestions) {
    const list = document.getElementById('outlook-list');

    // Helper: safely embed message ID in onclick attributes
    const eid = (id) => escAttr(JSON.stringify(id));

    // Group messages by conversation topic
    const conversations = new Map();
    messages.forEach((m, idx) => {
        const topic = m.conversationTopic || m.subject || '(no subject)';
        if (!conversations.has(topic)) {
            conversations.set(topic, []);
        }
        conversations.get(topic).push({ msg: m, idx });
    });

    list.innerHTML = Array.from(conversations.entries()).map(([topic, items]) => {
        const newest = items[0]; // already sorted by received time desc
        const m = newest.msg;
        const mid = eid(m.id);
        const sug = suggestions[m.id];
        const sugHtml = sug ? _renderSuggestionBadge(m.id, sug) : '';
        const count = items.length;
        const hasUnread = items.some(i => !i.msg.isRead);

        if (count === 1) {
            // Single message — render as before
            const mentionTag = m.hasMention ? '<span style="background:rgba(251,191,36,0.15);color:#fbbf24;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">@ Mention</span>' : '';
            const deletedTag = m.inDeletedItems ? '<span style="background:rgba(239,68,68,0.15);color:#f87171;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">🗑️ Deleted Items</span>' : '';
            const meetingTag = m.isCancellation ? '<span style="background:rgba(239,68,68,0.15);color:#f87171;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">❌ Cancelled</span>'
                : m.isMeetingResponse ? `<span style="background:rgba(168,85,247,0.15);color:#c084fc;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">📋 ${m.meetingResponseType === 'accepted' ? 'Accepted' : m.meetingResponseType === 'declined' ? 'Declined' : m.meetingResponseType === 'tentative' ? 'Tentative' : 'Response'}</span>`
                : m.isMeetingRequest ? '<span style="background:rgba(96,165,250,0.15);color:#60a5fa;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">📅 Meeting</span>' : '';
            return `
            <div class="mail-item ${m.isRead ? '' : 'unread'}" data-mail-id="${mid}" onclick="showMailDetail(${mid})">
                ${sugHtml}
                <div class="flex justify-between items-start">
                    <div class="mail-from">${escHtml(m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown')}${mentionTag}${deletedTag}${meetingTag}</div>
                    <div class="mail-time">${formatTime(m.receivedDateTime)}</div>
                </div>
                <div class="mail-subject">${escHtml(m.subject || '(no subject)')}</div>
                ${m.isMeetingRequest && m.meetingInfo?.start ? `<div style="font-size:0.7rem;color:#60a5fa;margin-top:2px">🕐 ${formatMeetingTime(m.meetingInfo.start)}${m.meetingInfo.location ? ' · 📍 ' + escHtml(m.meetingInfo.location) : ''}${m.meetingInfo.conflicts && m.meetingInfo.conflicts.length > 0 ? ` · <span style="color:#f87171;font-weight:600">⚠️ ${m.meetingInfo.conflicts.length} conflict${m.meetingInfo.conflicts.length > 1 ? 's' : ''}</span>` : ''}</div>` : ''}
                <div class="mail-preview">${escHtml(m.bodyPreview || '')}</div>
                <div class="flex gap-2 mt-2 flex-wrap">${m.isCancellation ? `
                        <button onclick="event.stopPropagation(); processCancellation(${mid})" class="btn-sm text-xs" style="color:#f87171">❌ Remove from Calendar</button>
                    ` : m.isMeetingResponse ? `
                        <button onclick="event.stopPropagation(); deleteEmail(${mid})" class="btn-sm text-xs" style="color:#f87171">🗑️ Delete</button>
                    ` : m.isMeetingRequest ? `
                        <button onclick="event.stopPropagation(); respondToMeeting(${mid}, 'accept')" class="btn-sm text-xs" style="color:#4ade80">✅ Accept</button>
                        <button onclick="event.stopPropagation(); respondToMeeting(${mid}, 'tentative')" class="btn-sm text-xs" style="color:#facc15">❓ Maybe</button>
                        <button onclick="event.stopPropagation(); respondToMeeting(${mid}, 'decline')" class="btn-sm text-xs" style="color:#f87171">❌ Decline</button>
                    ` : `
                        <button onclick="event.stopPropagation(); showReplyModal(${mid})" class="btn-sm text-xs">↩ Reply</button>
                    `}
                    ${!m.isRead ? `<button onclick="event.stopPropagation(); markRead(${mid})" class="btn-sm text-xs">✓ Read</button>` : ''}
                    <button onclick="event.stopPropagation(); showMoveModal(${mid})" class="btn-sm text-xs" style="color:#facc15">📂 Move</button>
                    <button onclick="event.stopPropagation(); deleteEmail(${mid})" class="btn-sm text-xs" style="color:#f87171">🗑️</button>
                </div>
            </div>
            `;
        }

        // Conversation group — show newest with count badge, expandable
        const convId = 'conv-' + newest.idx;
        const threadItems = items.map(i => {
            const im = i.msg;
            const imid = eid(im.id);
            const iSug = suggestions[im.id];
            const iSugHtml = iSug ? _renderSuggestionBadge(im.id, iSug) : '';
            const iMentionTag = im.hasMention ? '<span style="background:rgba(251,191,36,0.15);color:#fbbf24;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">@ Mention</span>' : '';
            const iDeletedTag = im.inDeletedItems ? '<span style="background:rgba(239,68,68,0.15);color:#f87171;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">🗑️ Deleted Items</span>' : '';
            return `
            <div class="mail-item ${im.isRead ? '' : 'unread'}" data-mail-id="${imid}" onclick="showMailDetail(${imid})" style="margin-left:16px;border-left:2px solid rgba(0,120,212,0.3);padding-left:8px">
                ${iSugHtml}
                <div class="flex justify-between items-start">
                    <div class="mail-from">${escHtml(im.from?.emailAddress?.name || im.from?.emailAddress?.address || 'Unknown')}${iMentionTag}${iDeletedTag}</div>
                    <div class="mail-time">${formatTime(im.receivedDateTime)}</div>
                </div>
                <div class="mail-preview">${escHtml(im.bodyPreview || '')}</div>
                <div class="flex gap-2 mt-2">
                    <button onclick="event.stopPropagation(); showReplyModal(${imid})" class="btn-sm text-xs">↩ Reply</button>
                    ${!im.isRead ? `<button onclick="event.stopPropagation(); markRead(${imid})" class="btn-sm text-xs">✓ Read</button>` : ''}
                    <button onclick="event.stopPropagation(); showMoveModal(${imid})" class="btn-sm text-xs" style="color:#facc15">📂 Move</button>
                    <button onclick="event.stopPropagation(); deleteEmail(${imid})" class="btn-sm text-xs" style="color:#f87171">🗑️</button>
                </div>
            </div>`;
        }).join('');

        const hasMention = items.some(i => i.msg.hasMention);
        const hasDeletedItems = items.some(i => i.msg.inDeletedItems);
        const mentionTag = hasMention ? '<span style="background:rgba(251,191,36,0.15);color:#fbbf24;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">@ Mention</span>' : '';
        const deletedTag = hasDeletedItems ? '<span style="background:rgba(239,68,68,0.15);color:#f87171;font-size:0.7rem;padding:1px 6px;border-radius:4px;margin-left:6px">🗑️ Deleted Items</span>' : '';
        
        return `
        <div class="mail-item ${hasUnread ? 'unread' : ''}" style="cursor:pointer" onclick="toggleConversation('${convId}')">
            ${sugHtml}
            <div class="flex justify-between items-start">
                <div class="mail-from">
                    ${escHtml(m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown')}${mentionTag}${deletedTag}
                    <span style="background:rgba(0,120,212,0.2);color:#60a5fa;font-size:0.7rem;padding:1px 6px;border-radius:8px;margin-left:6px">${count}</span>
                </div>
                <div class="mail-time">${formatTime(m.receivedDateTime)}</div>
            </div>
            <div class="mail-subject">${escHtml(topic)}</div>
            <div class="mail-preview">${escHtml(m.bodyPreview || '')}</div>
        </div>
        <div id="${convId}" class="hidden" style="margin-bottom:4px">
            ${threadItems}
        </div>
        `;
    }).join('');
}

function toggleConversation(convId) {
    const el = document.getElementById(convId);
    if (el) el.classList.toggle('hidden');
}

function _renderSuggestionBadge(messageId, sug) {
    const colors = { delete: '#f87171', move: '#facc15', reply: '#60a5fa' };
    const icons = { delete: '🗑️', move: '📂', reply: '↩' };
    const color = colors[sug.action] || '#888';
    const icon = icons[sug.action] || '🤖';
    const conf = sug.confidence === 'high' ? '●' : '○';
    const mid = escAttr(JSON.stringify(messageId));

    let acceptAction = '';
    if (sug.action === 'delete') acceptAction = `acceptTriageDelete(${mid})`;
    else if (sug.action === 'move') acceptAction = `acceptTriageMove(${mid}, '${escAttr(sug.folder || '')}')`;
    else if (sug.action === 'reply') acceptAction = `acceptTriageReply(${mid}, ${JSON.stringify(sug.draft || '').replace(/'/g, "\\'")})`;

    return `
        <div onclick="event.stopPropagation()" class="triage-suggestion" style="display:flex;align-items:center;gap:6px;padding:4px 8px;margin-bottom:4px;border-radius:6px;background:rgba(${sug.action === 'delete' ? '248,113,113' : sug.action === 'move' ? '250,204,21' : '96,165,250'},0.1);font-size:0.75rem">
            <span style="color:${color}">${conf} ${icon} AI: ${escHtml(sug.action)}${sug.folder ? ' → ' + escHtml(sug.folder) : ''}</span>
            <span style="color:#888;flex:1">${escHtml(sug.reason)}</span>
            <button onclick="event.stopPropagation(); ${acceptAction}" class="btn-sm text-xs" style="color:#4ade80;padding:2px 6px">✅</button>
            <button onclick="event.stopPropagation(); dismissSuggestion(${mid})" class="btn-sm text-xs" style="color:#888;padding:2px 6px">✖</button>
        </div>
    `;
}

async function acceptTriageDelete(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    try {
        // Remove from DOM immediately so user sees instant feedback
        const row = document.querySelector(`[data-mail-id="${escAttr(JSON.stringify(messageId))}"]`);
        if (row) row.remove();
        // Track locally so refresh filters it out even if COM returns stale data
        if (!window._deletedMailIds) window._deletedMailIds = new Set();
        window._deletedMailIds.add(m.id);
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}`, { method: 'DELETE' });
        if (resp.ok) {
            showToast('Email deleted');
            setTimeout(refreshOutlook, 2000);
        } else {
            showToast('Failed to delete email');
            window._deletedMailIds.delete(m.id);
            refreshOutlook();
        }
    } catch (e) {
        showToast('Error deleting email');
        window._deletedMailIds.delete(m.id);
        refreshOutlook();
    }
}

async function acceptTriageMove(messageId, folder) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m || !folder) { showMoveModal(messageId); return; }
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}/move`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ folder_path: folder }),
        });
        if (resp.ok) {
            showToast(`Moved to ${folder}`);
            refreshOutlook();
        } else {
            showToast('Failed to move');
        }
    } catch (e) {
        showToast('Error moving email');
    }
}

async function acceptTriageReply(messageId, draft) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    document.getElementById('reply-message-id').value = m.id;
    document.getElementById('reply-context').textContent = `Re: ${m.subject || '(no subject)'}`;
    document.getElementById('reply-body').value = draft || '';
    document.getElementById('reply-modal').classList.remove('hidden');
}

async function dismissSuggestion(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    const sug = window._triageSuggestions?.[m.id];
    const sugAction = sug?.action || 'this';

    // Show feedback popup
    const reason = await new Promise(resolve => {
        const overlay = document.createElement('div');
        overlay.className = 'modal';
        overlay.id = 'triage-feedback-modal';
        const choices = [
            { label: 'I need to keep this email', value: 'keep' },
            { label: 'Wrong action — should delete', value: 'should_delete' },
            { label: 'Wrong action — should move', value: 'should_move' },
            { label: 'Wrong action — should reply', value: 'should_reply' },
            { label: 'Wrong folder suggested', value: 'wrong_folder' },
            { label: 'Not confident enough to act', value: 'low_confidence' },
        ].filter(c => !(c.value === 'should_delete' && sugAction === 'delete')
                   && !(c.value === 'should_move' && sugAction === 'move')
                   && !(c.value === 'should_reply' && sugAction === 'reply')
                   && !(c.value === 'wrong_folder' && sugAction !== 'move'));
        overlay.innerHTML = `<div class="modal-content" style="max-width:400px">
            <div style="font-size:1rem;font-weight:600;margin-bottom:12px">Why was this suggestion wrong?</div>
            <div style="font-size:0.8rem;opacity:0.6;margin-bottom:12px">AI suggested: <strong>${escHtml(sugAction)}${sug?.folder ? ' → ' + escHtml(sug.folder) : ''}</strong></div>
            <div style="display:flex;flex-direction:column;gap:6px;margin-bottom:12px">
                ${choices.map(c => `<button class="btn-sm triage-fb-btn" data-val="${c.value}" style="text-align:left;padding:8px 12px;font-size:0.85rem;width:100%">${c.label}</button>`).join('')}
            </div>
            <div style="margin-bottom:10px">
                <textarea id="triage-fb-custom" class="modal-input" rows="2" placeholder="Or type your own reason..." style="width:100%;font-size:0.85rem"></textarea>
            </div>
            <div style="display:flex;gap:8px;justify-content:flex-end">
                <button id="triage-fb-skip" class="btn-sm" style="opacity:0.6;font-size:0.85rem">Skip — just dismiss</button>
                <button id="triage-fb-send" class="btn-sm" style="color:#4ade80;font-size:0.85rem">Submit</button>
            </div>
        </div>`;
        document.body.appendChild(overlay);
        let selected = '';
        overlay.querySelectorAll('.triage-fb-btn').forEach(btn => {
            btn.onclick = () => {
                overlay.querySelectorAll('.triage-fb-btn').forEach(b => b.style.border = '');
                btn.style.border = '1px solid #4ade80';
                selected = btn.dataset.val;
            };
        });
        document.getElementById('triage-fb-send').onclick = () => {
            const custom = document.getElementById('triage-fb-custom').value.trim();
            overlay.remove();
            resolve(custom || selected || 'dismissed');
        };
        document.getElementById('triage-fb-skip').onclick = () => { overlay.remove(); resolve(''); };
        overlay.addEventListener('click', e => { if (e.target === overlay) { overlay.remove(); resolve(''); } });
    });

    try {
        await fetch(`/api/outlook/triage/dismiss/${encodeURIComponent(m.id)}`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ reason: reason || '' }),
        });
        if (reason) showToast('Feedback saved — AI will learn from this');
        refreshOutlook();
    } catch (e) {
        console.warn('Error dismissing suggestion:', e);
    }
}

async function showMailDetail(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    const mid = escAttr(JSON.stringify(messageId));
    const modal = document.getElementById('mail-detail-modal');
    const content = document.getElementById('mail-detail-body');

    // Show modal with header + iframe for HTML body
    const fromName = m.from?.emailAddress?.name || m.from?.emailAddress?.address || 'Unknown';
    const fromAddr = m.from?.emailAddress?.address || '';
    content.innerHTML = `
        <div style="border-bottom:1px solid rgba(255,255,255,0.1);padding-bottom:12px;margin-bottom:12px">
            <div style="font-size:1.1rem;font-weight:600;margin-bottom:8px">${escHtml(m.subject || '(no subject)')}</div>
            <div style="display:flex;justify-content:space-between;align-items:center">
                <div>
                    <span style="color:#60a5fa;font-weight:500">${escHtml(fromName)}</span>
                    ${fromAddr !== fromName ? `<span style="color:#888;font-size:0.8rem;margin-left:6px">&lt;${escHtml(fromAddr)}&gt;</span>` : ''}
                </div>
                <span style="color:#888;font-size:0.8rem">${formatTime(m.receivedDateTime)}</span>
            </div>
            <div id="mail-detail-to" style="color:#888;font-size:0.8rem;margin-top:4px"></div>
            ${m.isMeetingRequest && m.meetingInfo?.start ? `
                <div style="margin-top:8px;padding:8px 12px;background:rgba(96,165,250,0.1);border-radius:6px;font-size:0.8rem">
                    <div>📅 <strong>${m.isCancellation ? 'Cancelled Meeting' : 'Meeting Request'}</strong></div>
                    <div style="margin-top:4px">🕐 ${formatMeetingTime(m.meetingInfo.start)}${m.meetingInfo.end ? ' → ' + new Date(m.meetingInfo.end).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' }) : ''}</div>
                    ${m.meetingInfo.location ? `<div style="margin-top:2px">📍 ${escHtml(m.meetingInfo.location)}</div>` : ''}
                    ${m.meetingInfo.organizer ? `<div style="margin-top:2px">👤 ${escHtml(m.meetingInfo.organizer)}</div>` : ''}
                    ${m.meetingInfo.conflicts && m.meetingInfo.conflicts.length > 0 ? `
                        <div style="margin-top:6px;padding:6px;background:rgba(239,68,68,0.15);border-radius:4px;border-left:3px solid #f87171">
                            <div style="font-weight:600;color:#f87171">⚠️ ${m.meetingInfo.conflicts.length} Conflict${m.meetingInfo.conflicts.length > 1 ? 's' : ''}</div>
                            ${m.meetingInfo.conflicts.map(c => `
                                <div style="margin-top:4px;font-size:0.75rem">
                                    <div style="font-weight:500">${escHtml(c.subject)}</div>
                                    <div style="color:#888">${formatMeetingTime(c.start)} → ${new Date(c.end).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}</div>
                                    ${c.location ? `<div style="color:#888">📍 ${escHtml(c.location)}</div>` : ''}
                                </div>
                            `).join('')}
                        </div>
                    ` : ''}
                </div>
            ` : m.isMeetingResponse ? `
                <div style="margin-top:8px;padding:8px 12px;background:rgba(168,85,247,0.1);border-radius:6px;font-size:0.8rem">
                    <div>📋 <strong>Meeting Response — ${m.meetingResponseType === 'accepted' ? 'Accepted ✅' : m.meetingResponseType === 'declined' ? 'Declined ❌' : m.meetingResponseType === 'tentative' ? 'Tentative ❓' : 'Response'}</strong></div>
                </div>
            ` : ''}
        </div>
        <iframe id="mail-body-frame" sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox" style="width:100%;min-height:300px;border:none;border-radius:6px;background:#fff"></iframe>
        <div style="display:flex;gap:8px;margin-top:16px;padding-top:12px;border-top:1px solid rgba(255,255,255,0.1);flex-wrap:wrap">
            ${m.isCancellation ? `
                <button onclick="closeModal('mail-detail-modal'); processCancellation(${mid})" class="btn-sm" style="color:#f87171">❌ Remove from Calendar</button>
            ` : m.isMeetingResponse ? `
                <button onclick="closeModal('mail-detail-modal'); deleteEmail(${mid})" class="btn-sm" style="background:rgba(239,68,68,0.2);color:#f87171">🗑️ Delete</button>
            ` : m.isMeetingRequest ? `
                <div style="width:100%;display:flex;flex-direction:column;gap:8px">
                    <div style="display:flex;gap:8px;flex-wrap:wrap">
                        <button onclick="closeModal('mail-detail-modal'); respondToMeeting(${mid}, 'accept')" class="btn-sm" style="background:rgba(34,197,94,0.2);color:#4ade80">✅ Accept</button>
                        <button onclick="closeModal('mail-detail-modal'); respondToMeeting(${mid}, 'tentative')" class="btn-sm" style="background:rgba(234,179,8,0.2);color:#facc15">❓ Maybe</button>
                        <button onclick="closeModal('mail-detail-modal'); respondToMeeting(${mid}, 'decline')" class="btn-sm" style="background:rgba(239,68,68,0.2);color:#f87171">❌ Decline</button>
                    </div>
                    <label style="display:flex;align-items:center;gap:6px;font-size:0.8rem;color:#888;cursor:pointer">
                        <input type="checkbox" id="meeting-send-response" checked style="cursor:pointer">
                        <span>Send response to organizer</span>
                    </label>
                </div>
            ` : `
                <button onclick="closeModal('mail-detail-modal'); showReplyModal(${mid})" class="btn-sm btn-primary">↩ Reply</button>
            `}
            ${!m.isRead ? `<button onclick="markRead(${mid})" class="btn-sm">✓ Mark Read</button>` : ''}
            <button onclick="closeModal('mail-detail-modal'); showMoveModal(${mid})" class="btn-sm" style="color:#facc15">📂 Move</button>
            <button onclick="closeModal('mail-detail-modal'); deleteEmail(${mid})" class="btn-sm" style="color:#f87171">🗑️ Delete</button>
        </div>
    `;
    modal.classList.remove('hidden');

    // Write preview body into iframe immediately
    _writeMailFrame(m.body?.content || m.bodyPreview || '(no content)', m.body?.contentType);

    // Fetch full body in background
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}`);
        if (resp.ok) {
            const full = await resp.json();
            _writeMailFrame(full.body?.content || m.bodyPreview || '', full.body?.contentType);
            if (full.toRecipients?.length) {
                const toLine = full.toRecipients.map(r => r.emailAddress?.name || r.emailAddress?.address).join(', ');
                const toEl = document.getElementById('mail-detail-to');
                if (toEl) toEl.textContent = `To: ${toLine}`;
            }
        }
    } catch (e) {
        console.warn('Failed to load full message:', e);
    }
}

function showComposeEmail() {
    document.getElementById('compose-form').reset();
    document.getElementById('compose-modal').classList.remove('hidden');
}

async function sendEmail(e) {
    e.preventDefault();
    const to = document.getElementById('email-to').value;
    const subject = document.getElementById('email-subject').value;
    const body = document.getElementById('email-body').value;
    try {
        const resp = await fetch('/api/outlook/send', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ to, subject, body }),
        });
        if (resp.ok) {
            showToast('Email sent!');
            closeModal('compose-modal');
        } else {
            showToast('Failed to send email');
        }
    } catch (e) {
        showToast('Error sending email');
    }
}

async function respondToMeeting(messageId, response) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    
    // Check if user wants to send response (checkbox in detail modal)
    const sendCheckbox = document.getElementById('meeting-send-response');
    let sendResponse;
    if (sendCheckbox) {
        // Detail modal — use checkbox value
        sendResponse = sendCheckbox.checked;
    } else {
        // Inline tile button — show prompt modal
        const labels2 = { accept: 'Accept', decline: 'Decline', tentative: 'Tentatively accept' };
        const action = labels2[response] || response;
        sendResponse = await new Promise(resolve => {
            // Create a temporary modal overlay
            const overlay = document.createElement('div');
            overlay.className = 'modal';
            overlay.id = 'meeting-send-modal';
            overlay.innerHTML = `<div class="modal-content" style="max-width:380px">
                <div style="text-align:center;margin-bottom:16px">
                    <div style="font-size:1.1rem;font-weight:600;margin-bottom:8px">${action} this meeting?</div>
                    <div style="font-size:0.85rem;opacity:0.7">${(m.subject || '(no subject)').replace(/</g,'&lt;')}</div>
                </div>
                <div style="display:flex;flex-direction:column;gap:10px">
                    <button id="mtg-send-yes" class="btn-sm" style="background:rgba(34,197,94,0.2);color:#4ade80;padding:10px;font-size:0.9rem;width:100%">📤 ${action} & Send Response</button>
                    <button id="mtg-send-no" class="btn-sm" style="background:rgba(100,100,100,0.2);padding:10px;font-size:0.9rem;width:100%">🔇 ${action} Without Sending</button>
                    <button id="mtg-send-cancel" class="btn-sm" style="padding:8px;font-size:0.85rem;width:100%;opacity:0.6">Cancel</button>
                </div>
            </div>`;
            document.body.appendChild(overlay);
            const cleanup = () => { overlay.remove(); };
            document.getElementById('mtg-send-yes').onclick = () => { cleanup(); resolve(true); };
            document.getElementById('mtg-send-no').onclick = () => { cleanup(); resolve(false); };
            document.getElementById('mtg-send-cancel').onclick = () => { cleanup(); resolve(null); };
            overlay.addEventListener('click', e => { if (e.target === overlay) { cleanup(); resolve(null); } });
        });
        if (sendResponse === null) return; // cancelled
    }
    
    const labels = { accept: 'Accepted', decline: 'Declined', tentative: 'Tentatively accepted' };
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}/meeting-respond`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ response, send_response: sendResponse }),
        });
        if (resp.ok) {
            const msg = sendResponse ? `Meeting ${labels[response] || response}` : `Meeting ${labels[response] || response} (no response sent)`;
            showToast(msg);
            closeModal('mail-detail-modal');
            refreshOutlook();
        } else {
            showToast('Failed to respond to meeting');
        }
    } catch (e) {
        showToast('Error responding to meeting');
    }
}

async function processCancellation(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    if (!confirm(`Remove cancelled meeting "${m.subject}" from your calendar?`)) return;
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}/process-cancellation`, {
            method: 'POST',
        });
        if (resp.ok) {
            showToast('Cancelled meeting removed from calendar');
            refreshOutlook();
        } else {
            showToast('Failed to process cancellation');
        }
    } catch (e) {
        showToast('Error processing cancellation');
    }
}

function showReplyModal(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    document.getElementById('reply-message-id').value = m.id;
    document.getElementById('reply-context').textContent = `Re: ${m.subject || '(no subject)'}`;
    document.getElementById('reply-body').value = '';
    document.getElementById('reply-modal').classList.remove('hidden');
}

async function replyToEmail(e) {
    e.preventDefault();
    const messageId = document.getElementById('reply-message-id').value;
    const body = document.getElementById('reply-body').value;
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(messageId)}/reply`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ body }),
        });
        if (resp.ok) {
            showToast('Reply sent!');
            closeModal('reply-modal');
        } else {
            showToast('Failed to send reply');
        }
    } catch (e) {
        showToast('Error sending reply');
    }
}

// ✨ Draft a reply with Copilot. Any text already in the box is passed as extra
// guidance so the user can steer the draft (e.g. "decline politely, suggest Tue").
async function draftEmailReply() {
    const messageId = document.getElementById('reply-message-id')?.value;
    const bodyEl = document.getElementById('reply-body');
    const btn = document.getElementById('reply-ai-btn');
    if (!messageId || !bodyEl) return;
    const instruction = (bodyEl.value || '').trim();
    const orig = btn ? btn.textContent : '';
    if (btn) { btn.disabled = true; btn.textContent = '✨ Drafting…'; }
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(messageId)}/draft-reply`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ instruction }),
        });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) {
            showToast(data.detail || 'Could not draft a reply');
        } else if (data.declined || !data.draft) {
            showToast('Copilot had no useful reply to suggest');
        } else {
            bodyEl.value = data.draft;
            bodyEl.focus();
        }
    } catch (e) {
        showToast('Draft failed');
    } finally {
        if (btn) { btn.disabled = false; btn.textContent = orig; }
    }
}

async function markRead(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    try {
        await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}/read`, { method: 'POST' });
        refreshOutlook();
    } catch (e) {
        showToast('Error marking as read');
    }
}

async function deleteEmail(messageId) {
    const m = window._outlookMessagesById?.get(messageId);
    if (!m) return;
    if (!confirm(`Delete "${m.subject || '(no subject)'}"?`)) return;
    try {
        if (!window._deletedMailIds) window._deletedMailIds = new Set();
        window._deletedMailIds.add(m.id);
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}`, { method: 'DELETE' });
        if (resp.ok) {
            showToast('Email deleted');
            refreshOutlook();
        } else {
            showToast('Failed to delete email');
            window._deletedMailIds.delete(m.id);
        }
    } catch (e) {
        showToast('Error deleting email');
        window._deletedMailIds.delete(m.id);
    }
}

async function showMoveModal(messageId) {
    window._moveMailId = messageId;
    const modal = document.getElementById('move-modal');
    const select = document.getElementById('move-folder-select');
    const search = document.getElementById('move-folder-search');
    search.value = '';
    select.innerHTML = '<option value="">Loading folders...</option>';
    modal.classList.remove('hidden');

    try {
        const resp = await fetch('/api/outlook/folders');
        const data = await resp.json();
        window._moveFolders = data.folders;
        _renderFolderOptions(data.folders);
        search.focus();
    } catch (e) {
        select.innerHTML = '<option value="">Error loading folders</option>';
    }
}

function _renderFolderOptions(folders) {
    const select = document.getElementById('move-folder-select');
    select.innerHTML = folders.map(f => {
        const indent = '\u00A0\u00A0'.repeat(f.depth);
        return `<option value="${escAttr(f.path)}">${indent}${escHtml(f.name)}</option>`;
    }).join('');
}

function filterMoveFolder() {
    const query = (document.getElementById('move-folder-search').value || '').toLowerCase();
    if (!window._moveFolders) return;
    const filtered = query
        ? window._moveFolders.filter(f => f.name.toLowerCase().includes(query) || f.path.toLowerCase().includes(query))
        : window._moveFolders;
    _renderFolderOptions(filtered);
}

async function moveEmail(e) {
    e.preventDefault();
    const m = window._outlookMessagesById?.get(window._moveMailId);
    const folderPath = document.getElementById('move-folder-select').value;
    if (!m || !folderPath) { showToast('Select a folder'); return; }
    try {
        const resp = await fetch(`/api/outlook/messages/${encodeURIComponent(m.id)}/move`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ folder_path: folderPath }),
        });
        if (resp.ok) {
            showToast(`Moved to ${folderPath}`);
            closeModal('move-modal');
            refreshOutlook();
        } else {
            showToast('Failed to move email');
        }
    } catch (e) {
        showToast('Error moving email');
    }
}

// ─── Copilot CLI Launcher ──────────────────────────────────
async function launchCopilotCLI() {
    // Show session picker modal
    const list = document.getElementById('cli-session-list');
    list.innerHTML = '<div class="text-center text-gray-400 text-sm py-4">Loading sessions…</div>';
    document.getElementById('cli-session-modal').classList.remove('hidden');

    try {
        const resp = await fetch('/api/skills/copilot-cli/sessions?limit=15');
        if (!resp.ok) throw new Error('Failed to load sessions');
        const { sessions } = await resp.json();

        const hidden = _getHiddenSessions();
        const visible = sessions.filter(s => !hidden.includes(s.id));

        // Cache all sessions so manage modal can display hidden ones
        _cliAllSessions = sessions;

        if (!visible.length) {
            list.innerHTML = '<div class="text-center text-gray-400 text-sm py-4">No recent sessions found</div>';
            if (hidden.length) {
                list.innerHTML += `<div class="text-center py-2"><button onclick="showHiddenSessionsModal()" style="color:#888;background:none;border:none;cursor:pointer;font-size:0.7rem">${hidden.length} hidden — manage</button></div>`;
            }
            return;
        }

        list.innerHTML = visible.map(s => {
            const folder = s.cwd ? s.cwd.split('\\').pop() || s.cwd.split('/').pop() : '';
            const age = _timeAgo(s.updated);
            const label = _escHtml(s.label.length > 80 ? s.label.slice(0, 77) + '…' : s.label);
            return `<div style="position:relative;margin-bottom:4px">
                <button onclick="launchCopilotCLISession('${s.id}')" class="w-full text-left px-3 py-2 rounded-md hover:bg-white/10 transition" style="border:1px solid rgba(255,255,255,0.06);padding-right:28px">
                    <div class="text-sm truncate" style="color:#e0e0e0">${label}</div>
                    <div class="text-xs mt-1" style="color:#888">${folder}${folder ? ' · ' : ''}${age}${s.model ? ' · ' + s.model : ''}</div>
                </button>
                <button onclick="hideSession('${s.id}');event.stopPropagation()" title="Hide this session" style="position:absolute;top:8px;right:6px;background:none;border:none;color:#666;cursor:pointer;font-size:0.75rem;padding:2px 4px;border-radius:4px" onmouseover="this.style.color='#f87171'" onmouseout="this.style.color='#666'">✕</button>
            </div>`;
        }).join('');
        if (hidden.length) {
            list.innerHTML += `<div class="text-center py-2"><button onclick="showHiddenSessionsModal()" style="color:#888;background:none;border:none;cursor:pointer;font-size:0.7rem">${hidden.length} hidden — manage</button></div>`;
        }
    } catch (e) {
        list.innerHTML = '<div class="text-center text-red-400 text-sm py-4">Failed to load sessions</div>';
    }
}

function _getHiddenSessions() {
    try { return JSON.parse(localStorage.getItem('daily-hub-hidden-sessions') || '[]'); } catch { return []; }
}
function hideSession(sessionId) {
    const hidden = _getHiddenSessions();
    if (!hidden.includes(sessionId)) hidden.push(sessionId);
    localStorage.setItem('daily-hub-hidden-sessions', JSON.stringify(hidden));
    launchCopilotCLI();  // refresh the list
}
function unhideSession(sessionId) {
    let hidden = _getHiddenSessions();
    hidden = hidden.filter(id => id !== sessionId);
    localStorage.setItem('daily-hub-hidden-sessions', JSON.stringify(hidden));
    showHiddenSessionsModal();  // refresh manage modal
    launchCopilotCLI();  // refresh main list behind modal
}
function unhideAllSessions() {
    localStorage.removeItem('daily-hub-hidden-sessions');
    closeModal('hidden-sessions-modal');
    launchCopilotCLI();
}
function showHiddenSessionsModal() {
    const hidden = _getHiddenSessions();
    const hiddenSessions = _cliAllSessions.filter(s => hidden.includes(s.id));
    const body = document.getElementById('hidden-sessions-body');
    if (!hiddenSessions.length) {
        closeModal('hidden-sessions-modal');
        return;
    }
    body.innerHTML = hiddenSessions.map(s => {
        const folder = s.cwd ? s.cwd.split('\\').pop() || s.cwd.split('/').pop() : '';
        const age = _timeAgo(s.updated);
        const label = _escHtml(s.label.length > 80 ? s.label.slice(0, 77) + '…' : s.label);
        return `
        <div class="mail-item" style="display:flex;justify-content:space-between;align-items:center">
            <div style="flex:1;min-width:0">
                <div class="mail-from" style="font-size:0.8rem">${label}</div>
                <div class="mail-preview">${folder}${folder ? ' · ' : ''}${age}${s.model ? ' · ' + s.model : ''}</div>
            </div>
            <button onclick="unhideSession('${s.id}')" class="btn-sm" style="font-size:0.7rem;padding:2px 8px;flex-shrink:0">Restore</button>
        </div>`;
    }).join('');
    body.innerHTML += `<div style="text-align:center;padding:8px"><button onclick="unhideAllSessions()" class="btn-sm" style="font-size:0.7rem">Restore All</button></div>`;
    document.getElementById('hidden-sessions-modal').classList.remove('hidden');
}

async function launchCopilotCLISession(sessionId) {
    closeModal('cli-session-modal');
    try {
        const body = sessionId ? JSON.stringify({ session_id: sessionId }) : '{}';
        const resp = await fetch('/api/skills/copilot-cli', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body,
        });
        if (resp.ok) {
            showToast(sessionId ? 'Resuming Copilot CLI session…' : 'Launching new Copilot CLI…');
        } else {
            showToast('Failed to launch Copilot CLI');
        }
    } catch (e) {
        showToast('Error launching Copilot CLI');
    }
}

function _timeAgo(ts) {
    const secs = Math.floor((Date.now() / 1000) - ts);
    if (secs < 60) return 'just now';
    if (secs < 3600) return Math.floor(secs / 60) + 'm ago';
    if (secs < 86400) return Math.floor(secs / 3600) + 'h ago';
    return Math.floor(secs / 86400) + 'd ago';
}

function _escHtml(s) {
    const d = document.createElement('div');
    d.textContent = s;
    return d.innerHTML;
}

// ─── Skills (Copilot CLI Launcher) ────────────────────────
async function launchSkill(skill, filePath, context) {
    if (filePath !== undefined && filePath.trim() === '') {
        filePath = '';
    }
    try {
        const resp = await fetch('/api/skills/launch', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ skill, file_path: filePath || '', context: context || '' }),
        });
        if (resp.ok) {
            clearSkillTileInput(skill);
            showToast(`Launched ${skill} in terminal`);
        } else {
            const err = await resp.json();
            showToast(`Failed: ${err.detail || 'Unknown error'}`);
        }
    } catch (e) {
        showToast(`Error launching skill: ${e.message}`);
    }
}

// ─── Teams ─────────────────────────────────────────────────
let _teamsLastJson = '';
let _teamsAllChats = [];   // full chat list (including hidden) for restore modal
let _cliAllSessions = [];  // full session list for hidden sessions modal

function _chatIcon(chatType) {
    if (chatType === 'oneOnOne') return '👤';
    if (chatType === 'meeting') return '📅';
    if (chatType === 'group') return '👥';
    return '💬';
}
let _teamsSyncing = false;
async function refreshTeams(force) {
    const list = document.getElementById('teams-list');
    if (!list) return;
    // Skip background sync if user is interacting with Teams UI
    if (!force) {
        const chatModal = document.getElementById('teams-chat-modal');
        const newChatModal = document.getElementById('teams-new-chat-modal');
        const confirmModal = document.getElementById('teams-send-confirm-modal');
        const quickInput = document.getElementById('teams-quick-input');
        if ((chatModal && !chatModal.classList.contains('hidden'))
            || (newChatModal && !newChatModal.classList.contains('hidden'))
            || (confirmModal && !confirmModal.classList.contains('hidden'))
            || (quickInput && document.activeElement === quickInput)) {
            return;
        }
    }
    if (_teamsSyncing) return;
    _teamsSyncing = true;
    // Clear the free-text input on manual refresh and force full re-render
    if (force) {
        const qi = document.getElementById('teams-quick-input');
        if (qi) qi.value = '';
        _teamsLastJson = '';
    }
    const statusEl = document.getElementById('status-teams');
    const setStatus = (type, msg) => {
        if (!statusEl) return;
        const dot = statusEl.querySelector('.status-dot');
        const text = statusEl.querySelector('.status-text');
        if (dot) dot.className = 'status-dot ' + (type === 'ok' ? 'bg-green-400' : type === 'error' ? 'bg-red-400' : 'bg-gray-500');
        if (text) text.textContent = msg;
    };
    // Only show loading placeholder on first load (when tile is empty or has placeholder)
    const isFirstLoad = !list.children.length || list.querySelector('.tile-placeholder');
    if (isFirstLoad) list.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading...</p>';
    try {
        const resp = await fetch('/api/teams/chats');
        if (resp.status === 503) {
            list.innerHTML = `<p class="tile-placeholder" style="color:#f87171">Teams MCP proxy not running</p>`;
            setStatus('error', 'Proxy offline');
            _teamsSyncing = false;
            return;
        }
        const data = await resp.json();
        if (data.error) {
            list.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">${escHtml(data.error)}</p>`;
            setStatus('error', 'Error');
            _teamsSyncing = false;
            return;
        }
        // Only re-render if data actually changed (structurally — new/removed chats or unread status)
        const newJson = JSON.stringify((data.chats || []).map(c => c.id + '|' + (c.has_unread ? '1' : '0')));
        if (newJson !== _teamsLastJson || isFirstLoad) {
            _teamsLastJson = newJson;
            renderTeams(data.chats || []);
        }
        // Unread badge
        const badge = document.getElementById('teams-badge');
        if (badge) {
            const count = data.unread_count || 0;
            badge.textContent = count;
            badge.classList.toggle('hidden', count === 0);
        }
        setStatus('ok', `${(data.chats || []).length} chats`);
    } catch (e) {
        if (isFirstLoad) list.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">Error: ${e.message}</p>`;
        setStatus('error', e.message);
    }
    _teamsSyncing = false;
}

function _getHiddenChats() {
    try { return JSON.parse(localStorage.getItem('daily-hub-hidden-chats') || '[]'); } catch { return []; }
}
function hideTeamsChat(chatId) {
    const hidden = _getHiddenChats();
    if (!hidden.includes(chatId)) hidden.push(chatId);
    localStorage.setItem('daily-hub-hidden-chats', JSON.stringify(hidden));
    _teamsLastJson = '';          // force re-render on next fetch
    refreshTeams(true);
}
function unhideAllTeamsChats() {
    localStorage.removeItem('daily-hub-hidden-chats');
    _teamsLastJson = '';          // force re-render on next fetch
    refreshTeams(true);
}
function unhideTeamsChat(chatId) {
    const hidden = _getHiddenChats().filter(id => id !== chatId);
    localStorage.setItem('daily-hub-hidden-chats', JSON.stringify(hidden));
    _teamsLastJson = '';
    refreshTeams(true);
    showHiddenChatsModal();       // refresh the modal list
}
function showHiddenChatsModal() {
    const hidden = _getHiddenChats();
    const hiddenChats = _teamsAllChats.filter(c => hidden.includes(c.id));
    const body = document.getElementById('hidden-chats-body');
    if (!hiddenChats.length) {
        closeModal('hidden-chats-modal');
        return;
    }
    body.innerHTML = hiddenChats.map(c => {
        const typeIcon = _chatIcon(c.chat_type);
        const timeStr = c.last_time ? formatTime(c.last_time) : '';
        return `
        <div class="mail-item" style="display:flex;justify-content:space-between;align-items:center">
            <div style="flex:1;min-width:0">
                <div class="mail-from">${typeIcon} ${escHtml(c.topic || 'Chat')}</div>
                <div class="mail-preview">${escHtml(c.last_from ? c.last_from + ': ' : '')}${escHtml(c.last_message || '')}</div>
            </div>
            <div style="display:flex;gap:6px;align-items:center;flex-shrink:0">
                <span style="color:#888;font-size:0.7rem;white-space:nowrap">${timeStr}</span>
                <button onclick="unhideTeamsChat('${escAttr(c.id)}')" class="btn-sm" style="font-size:0.7rem;padding:2px 8px">Restore</button>
            </div>
        </div>`;
    }).join('');
    body.innerHTML += `<div style="text-align:center;padding:8px"><button onclick="unhideAllTeamsChats();closeModal('hidden-chats-modal')" class="btn-sm" style="font-size:0.7rem">Restore All</button></div>`;
    document.getElementById('hidden-chats-modal').classList.remove('hidden');
}

function renderTeams(chats) {
    _teamsAllChats = chats;
    const list = document.getElementById('teams-list');
    const hidden = _getHiddenChats();
    const visible = chats.filter(c => !hidden.includes(c.id));
    const hiddenCount = chats.length - visible.length;
    if (!visible.length) {
        list.innerHTML = '<p class="tile-placeholder">No recent chats</p>';
        if (hiddenCount > 0) {
            list.innerHTML += `<div style="text-align:center;padding:6px"><button onclick="showHiddenChatsModal()" style="background:none;border:none;color:#888;cursor:pointer;font-size:0.7rem">${hiddenCount} hidden chat${hiddenCount > 1 ? 's' : ''} — manage</button></div>`;
        }
        return;
    }
    list.innerHTML = visible.map((c, i) => {
        const typeIcon = _chatIcon(c.chat_type);
        const unread = c.has_unread ? ' style="border-left:3px solid #a78bfa"' : '';
        const timeStr = c.last_time ? formatTime(c.last_time) : '';
        const pinned = isPinned('chat:' + c.id);
        return `
        <div class="mail-item"${unread} onclick="showChatDetail('${escJs(c.id)}', '${escJs(c.topic)}')">
            <div class="flex justify-between items-start">
                <div class="mail-from">${typeIcon} ${escHtml(c.topic || 'Chat')}${c.has_unread ? ' <span style="color:#a78bfa;font-size:0.7rem">● new</span>' : ''}</div>
                <span style="display:flex;align-items:center;gap:6px;white-space:nowrap">
                    <span style="color:#888;font-size:0.7rem">${timeStr}</span>
                    <button onclick="event.stopPropagation();togglePinChat('${escAttr(c.id)}')" title="${pinned ? 'Unpin' : 'Pin to top'}" style="background:none;border:none;cursor:pointer;font-size:0.72rem;padding:0 2px;${pinned ? '' : 'opacity:0.45'}">📌</button>
                    <button onclick="event.stopPropagation();hideTeamsChat('${escAttr(c.id)}')" title="Hide this chat" style="background:none;border:none;color:#666;cursor:pointer;font-size:0.7rem;padding:0 2px">✕</button>
                </span>
            </div>
            <div class="mail-preview">${escHtml(c.last_from ? c.last_from + ': ' : '')}${escHtml(c.last_message || '')}</div>
        </div>`;
    }).join('');
    if (hiddenCount > 0) {
        list.innerHTML += `<div style="text-align:center;padding:6px"><button onclick="showHiddenChatsModal()" style="background:none;border:none;color:#888;cursor:pointer;font-size:0.7rem">${hiddenCount} hidden chat${hiddenCount > 1 ? 's' : ''} — manage</button></div>`;
    }
    renderPinnedConversations();
}

// ─── Teams Channels (activity + follow settings) ───────────
let _channelActivityLastJson = '';
let _channelActivitySyncing = false;

const _TEAMS_SECTIONS = { pinned: 'teams-pinned-list', channels: 'teams-channels-list', chats: 'teams-list' };

function toggleTeamsSection(which) {
    const list = document.getElementById(_TEAMS_SECTIONS[which]);
    const caret = document.getElementById(`teams-${which}-caret`);
    if (!list || !caret) return;
    const collapsing = list.style.display !== 'none';
    list.style.display = collapsing ? 'none' : '';
    caret.textContent = collapsing ? '▶' : '▼';
    try { localStorage.setItem(`teamsSec_${which}`, collapsing ? '1' : '0'); } catch (e) {}
}

function applyTeamsSectionState() {
    for (const which of Object.keys(_TEAMS_SECTIONS)) {
        let v = null;
        try { v = localStorage.getItem(`teamsSec_${which}`); } catch (e) {}
        if (v !== '1') continue;
        const list = document.getElementById(_TEAMS_SECTIONS[which]);
        const caret = document.getElementById(`teams-${which}-caret`);
        if (list) list.style.display = 'none';
        if (caret) caret.textContent = '▶';
    }
}

async function refreshChannelActivity(force) {
    const list = document.getElementById('teams-channels-list');
    if (!list) return;
    if (_channelActivitySyncing) return;
    // Don't disturb the user while a channel modal is open
    if (force !== true) {
        const settings = document.getElementById('channel-settings-modal');
        const post = document.getElementById('channel-post-modal');
        if ((settings && !settings.classList.contains('hidden')) ||
            (post && !post.classList.contains('hidden'))) return;
    }
    _channelActivitySyncing = true;
    try {
        const resp = await fetch('/api/teams/channel-activity');
        const data = await resp.json();
        const items = data.items || [];
        const newJson = JSON.stringify(items);
        if (newJson !== _channelActivityLastJson || force === true) {
            _channelActivityLastJson = newJson;
            renderChannelActivity(items);
        }
    } catch (e) {
        // leave prior render in place on transient errors
    }
    _channelActivitySyncing = false;
}

function renderChannelActivity(items) {
    const list = document.getElementById('teams-channels-list');
    if (!list) return;
    _channelActivityLast = items;
    if (!items.length) {
        list.innerHTML = `<p class="tile-placeholder" style="padding:8px 10px">No channel activity — <button onclick="showChannelSettings()" style="background:none;border:none;color:#a78bfa;cursor:pointer;font-size:inherit;text-decoration:underline">follow some channels</button></p>`;
        return;
    }
    const seen = _getChannelSeen();
    list.innerHTML = items.map((it, i) => {
        _channelActivityItems[i] = it;
        const mentionTag = it.has_mention ? ' <span style="background:rgba(124,77,255,0.2);color:#a78bfa;font-size:0.6rem;padding:1px 4px;border-radius:3px">@you</span>' : '';
        const timeStr = (it.last_activity || it.created) ? formatTime(it.last_activity || it.created) : '';
        const attTag = (it.attachments && it.attachments.length) ? ' 📎' : '';
        // "new activity" = thread's last activity is newer than the last time we opened it
        const isNew = !!it.last_activity && (it.last_activity > (seen[it.msg_id] || ''));
        const newChip = isNew
            ? ` <span title="New activity since you last opened this thread" style="background:rgba(124,77,255,0.25);color:#a78bfa;font-size:0.58rem;padding:1px 5px;border-radius:8px;white-space:nowrap">● new</span>` : '';
        const repliedHint = (it.has_activity && !isNew)
            ? ` <span title="Thread has replies" style="color:var(--text-faint);font-size:0.6rem">↩</span>` : '';
        const pinned = isPinned('channel:' + it.msg_id);
        return `
        <div class="mail-item" onclick="showChannelPost(${i})">
            <div class="flex justify-between items-start">
                <div class="mail-from">📢 ${escHtml(it.channel_name || 'Channel')}${mentionTag}</div>
                <span style="white-space:nowrap;display:flex;align-items:center;gap:4px"><span style="color:#888;font-size:0.7rem">${timeStr}</span>${newChip}${repliedHint}<button onclick="event.stopPropagation();togglePinChannelById('${escAttr(it.msg_id)}')" title="${pinned ? 'Unpin' : 'Pin to top'}" style="background:none;border:none;cursor:pointer;font-size:0.72rem;padding:0 2px;${pinned ? '' : 'opacity:0.45'}">📌</button></span>
            </div>
            <div style="font-size:0.62rem;color:var(--text-faint);margin:1px 0 2px">${escHtml(it.team_name || '')}</div>
            <div class="mail-preview">${escHtml(it.from ? it.from + ': ' : '')}${escHtml(it.body || '')}${attTag}</div>
        </div>`;
    }).join('');
    renderPinnedConversations();
}

let _channelActivityItems = {};
let _channelActivityLast = [];

function _getChannelSeen() {
    try { return JSON.parse(localStorage.getItem('dh_channel_seen') || '{}'); } catch (e) { return {}; }
}
function _markChannelThreadSeen(it) {
    if (!it || !it.msg_id) return;
    try {
        const seen = _getChannelSeen();
        seen[it.msg_id] = it.last_activity || it.created || new Date().toISOString();
        localStorage.setItem('dh_channel_seen', JSON.stringify(seen));
    } catch (e) { /* ignore */ }
}

// ─── Pinned Conversations (client-side, localStorage) ───────
// A pin is a snapshot object: chats -> {type:'chat', id, topic, chat_type};
// channel threads -> {type:'channel', team_id, channel_id, channel_name,
// team_name, msg_id, from, body, subject, created, last_activity}.
function _getPins() {
    try { return JSON.parse(localStorage.getItem('dh_teams_pins') || '[]'); } catch (e) { return []; }
}
function _savePins(pins) {
    try { localStorage.setItem('dh_teams_pins', JSON.stringify(pins)); } catch (e) {}
}
function _pinKey(item) {
    return item.type === 'chat' ? 'chat:' + item.id : 'channel:' + item.msg_id;
}
function isPinned(key) {
    return _getPins().some(p => _pinKey(p) === key);
}
function togglePin(item) {
    if (!item) return;
    const key = _pinKey(item);
    const pins = _getPins();
    const idx = pins.findIndex(p => _pinKey(p) === key);
    if (idx >= 0) {
        pins.splice(idx, 1);
        showToast('Unpinned');
    } else {
        pins.unshift(item);
        showToast('Pinned to top');
    }
    _savePins(pins);
    renderPinnedConversations();
    // Refresh the source lists so their pin icons update.
    if (_teamsAllChats && _teamsAllChats.length) renderTeams(_teamsAllChats);
    if (_channelActivityLast && _channelActivityLast.length) renderChannelActivity(_channelActivityLast);
}
function togglePinChat(id) {
    const c = (_teamsAllChats || []).find(x => x.id === id);
    if (c) togglePin({ type: 'chat', id: c.id, topic: c.topic, chat_type: c.chat_type });
    else togglePin({ type: 'chat', id, topic: 'Chat', chat_type: '' });
}
function togglePinChannelById(msgId) {
    const it = (_channelActivityLast || []).find(x => x.msg_id === msgId);
    if (it) togglePin({
        type: 'channel', team_id: it.team_id, team_name: it.team_name,
        channel_id: it.channel_id, channel_name: it.channel_name,
        msg_id: it.msg_id, from: it.from, body: it.body, subject: it.subject || '',
        created: it.created, last_activity: it.last_activity,
    });
}

function renderPinnedConversations() {
    const section = document.getElementById('teams-pinned-section');
    const list = document.getElementById('teams-pinned-list');
    if (!section || !list) return;
    const pins = _getPins();
    if (!pins.length) { section.style.display = 'none'; return; }
    section.style.display = '';
    list.innerHTML = pins.map((p, i) => {
        if (p.type === 'chat') {
            // Enrich with fresh chat data when available.
            const live = (_teamsAllChats || []).find(c => c.id === p.id);
            const topic = (live && live.topic) || p.topic || 'Chat';
            const typeIcon = _chatIcon((live && live.chat_type) || p.chat_type);
            const lastFrom = live ? (live.last_from ? live.last_from + ': ' : '') : '';
            const lastMsg = live ? (live.last_message || '') : '';
            const timeStr = live && live.last_time ? formatTime(live.last_time) : '';
            const unread = live && live.has_unread;
            return `
            <div class="mail-item"${unread ? ' style="border-left:3px solid #a78bfa"' : ''} onclick="showChatDetail('${escJs(p.id)}', '${escJs(topic)}')">
                <div class="flex justify-between items-start">
                    <div class="mail-from">${typeIcon} ${escHtml(topic)}${unread ? ' <span style="color:#a78bfa;font-size:0.7rem">● new</span>' : ''}</div>
                    <span style="display:flex;align-items:center;gap:6px;white-space:nowrap">
                        <span style="color:#888;font-size:0.7rem">${timeStr}</span>
                        <button onclick="event.stopPropagation();togglePinChat('${escAttr(p.id)}')" title="Unpin" style="background:none;border:none;cursor:pointer;font-size:0.72rem;padding:0 2px">📌</button>
                    </span>
                </div>
                <div class="mail-preview">${escHtml(lastFrom)}${escHtml(lastMsg)}</div>
            </div>`;
        }
        // channel thread
        const live = (_channelActivityLast || []).find(c => c.msg_id === p.msg_id) || p;
        const title = live.subject || p.subject || live.channel_name || 'Channel';
        const timeStr = (live.last_activity || live.created) ? formatTime(live.last_activity || live.created) : '';
        return `
        <div class="mail-item" onclick="openPinnedChannel(${i})">
            <div class="flex justify-between items-start">
                <div class="mail-from">📢 ${escHtml(title)}</div>
                <span style="display:flex;align-items:center;gap:6px;white-space:nowrap">
                    <span style="color:#888;font-size:0.7rem">${timeStr}</span>
                    <button onclick="event.stopPropagation();togglePinChannelById('${escAttr(p.msg_id)}')" title="Unpin" style="background:none;border:none;cursor:pointer;font-size:0.72rem;padding:0 2px">📌</button>
                </span>
            </div>
            <div style="font-size:0.62rem;color:var(--text-faint);margin:1px 0 2px">${escHtml(live.channel_name || '')}${live.team_name ? ' · ' + escHtml(live.team_name) : ''}</div>
            <div class="mail-preview">${escHtml(live.from ? live.from + ': ' : '')}${escHtml(live.body || '')}</div>
        </div>`;
    }).join('');
}

function openPinnedChannel(i) {
    const pins = _getPins();
    const p = pins[i];
    if (!p || p.type !== 'channel') return;
    // Prefer live data (fresh subject/replies) if the thread is in the feed.
    const live = (_channelActivityLast || []).find(c => c.msg_id === p.msg_id);
    openChannelPost(live || p);
}

async function showChannelPost(idx) {
    const it = _channelActivityItems[idx];
    if (!it) return;
    return openChannelPost(it);
}

let _activeChannelPost = null;

async function openChannelPost(it) {
    if (!it) return;
    _activeChannelPost = it;
    _markChannelThreadSeen(it);
    if (_channelActivityLast && _channelActivityLast.length) renderChannelActivity(_channelActivityLast);
    const modal = document.getElementById('channel-post-modal');
    const body = document.getElementById('channel-post-body');
    const buildHeader = (subject) => `
        <div style="margin-bottom:10px">
            <div style="font-weight:600">📢 ${escHtml(it.channel_name)}</div>
            <div style="font-size:0.7rem;color:var(--text-faint)">${escHtml(it.team_name)}</div>
        </div>
        <div style="padding:10px 12px;border:1px solid rgba(128,128,128,0.18);border-radius:8px;margin-bottom:10px">
            ${subject ? `<div style="font-weight:600;font-size:0.9rem;color:var(--text-primary);margin-bottom:4px">${escHtml(subject)}</div>` : ''}
            <div style="display:flex;justify-content:space-between">
                <span style="color:#a78bfa;font-weight:500;font-size:0.85rem">${escHtml(it.from || 'Someone')}</span>
                <span style="color:#888;font-size:0.7rem">${formatTime(it.created)}</span>
            </div>
            <div style="color:var(--text-primary);font-size:0.85rem;margin-top:4px">${escHtml(it.body || '')}</div>
        </div>`;
    const header = buildHeader(it.subject || '');
    body.innerHTML = header + `<div><p class="tile-placeholder" style="padding:16px;text-align:center;animation:pulse 1.5s infinite">Loading replies…</p></div>`;
    modal.classList.remove('hidden');
    let repliesHtml = '';
    let subject = it.subject || '';
    try {
        const url = `/api/teams/channel-post?team_id=${encodeURIComponent(it.team_id)}&channel_id=${encodeURIComponent(it.channel_id)}&message_id=${encodeURIComponent(it.msg_id)}&post_body=${encodeURIComponent(it.body || '')}`;
        const resp = await fetch(url);
        const data = await resp.json();
        if (data.subject) { subject = data.subject; it.subject = data.subject; }
        const replies = data.replies || [];
        if (replies.length) {
            repliesHtml = `<div style="font-size:0.7rem;color:var(--text-faint);margin:6px 0">${replies.length} repl${replies.length === 1 ? 'y' : 'ies'}</div>` + replies.map(r => `
                <div style="padding:6px 12px;border-left:2px solid rgba(167,139,250,0.35);margin:0 0 4px 8px">
                    <div style="display:flex;justify-content:space-between">
                        <span style="color:#a78bfa;font-size:0.8rem">${escHtml(r.from || 'Someone')}</span>
                        <span style="color:#888;font-size:0.68rem">${formatTime(r.created)}</span>
                    </div>
                    <div style="color:var(--text-primary);font-size:0.8rem;margin-top:2px">${escHtml(r.body || '')}</div>
                </div>`).join('');
        } else if (data.error) {
            repliesHtml = `<p style="color:#fbbf24;font-size:0.8rem;padding:8px">${escHtml(data.error)}</p>`;
        } else {
            repliesHtml = `<p style="color:#888;font-size:0.8rem;padding:8px">No replies yet</p>`;
        }
    } catch (e) {
        repliesHtml = `<p style="color:#f87171;font-size:0.8rem;padding:8px">Failed to load replies</p>`;
    }
    const pinKey = 'channel:' + it.msg_id;
    const pinned = isPinned(pinKey);
    body.innerHTML = buildHeader(subject) +
        `<div>${repliesHtml}</div>` +
        `<div style="margin-top:12px;display:flex;gap:8px;position:sticky;bottom:-24px;background:var(--tile-bg);padding:8px 0">
            <input type="text" id="channel-reply-input" placeholder="Reply in channel…" class="modal-input" style="margin:0;flex:1"
                   autocomplete="off" onkeydown="if(event.key==='Enter'){sendChannelReply();}">
            <button onclick="toggleChannelPin()" class="btn-sm" id="channel-pin-btn" title="${pinned ? 'Unpin this conversation' : 'Pin this conversation'}">${pinned ? '📌 Pinned' : '📌 Pin'}</button>
            <button onclick="draftChannelReply()" class="btn-sm" id="channel-draft-btn" title="Let Copilot suggest a reply">✨ Draft</button>
            <button onclick="sendChannelReply()" class="btn-sm btn-primary">Reply</button>
        </div>`;
}

function toggleChannelPin() {
    const it = _activeChannelPost;
    if (!it) return;
    togglePin({
        type: 'channel', team_id: it.team_id, team_name: it.team_name,
        channel_id: it.channel_id, channel_name: it.channel_name,
        msg_id: it.msg_id, from: it.from, body: it.body, subject: it.subject || '',
        created: it.created, last_activity: it.last_activity,
    });
    const btn = document.getElementById('channel-pin-btn');
    if (btn) {
        const pinned = isPinned('channel:' + it.msg_id);
        btn.textContent = pinned ? '📌 Pinned' : '📌 Pin';
        btn.title = pinned ? 'Unpin this conversation' : 'Pin this conversation';
    }
}

async function draftChannelReply() {
    const it = _activeChannelPost;
    const input = document.getElementById('channel-reply-input');
    const btn = document.getElementById('channel-draft-btn');
    if (!it || !input) return;
    const orig = btn ? btn.textContent : '';
    if (btn) { btn.disabled = true; btn.textContent = '✨ …'; }
    try {
        const resp = await fetch('/api/teams/channel-draft', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({
                team_id: it.team_id, team_name: it.team_name,
                channel_id: it.channel_id, channel_name: it.channel_name,
                message_id: it.msg_id, post_from: it.from, post_body: it.body || '',
            }),
        });
        const data = await resp.json();
        if (data.declined) {
            showToast('Copilot had no useful reply to suggest');
        } else if (data.draft) {
            input.value = data.draft;
            input.focus();
        } else {
            showToast('Could not draft a reply');
        }
    } catch (e) {
        showToast('Draft failed');
    } finally {
        if (btn) { btn.disabled = false; btn.textContent = orig; }
    }
}

async function sendChannelReply() {
    const it = _activeChannelPost;
    const input = document.getElementById('channel-reply-input');
    if (!it || !input) return;
    const content = input.value.trim();
    if (!content) return;
    input.disabled = true;
    try {
        const resp = await fetch('/api/teams/channel-reply', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ team_id: it.team_id, channel_id: it.channel_id, message_id: it.msg_id, content }),
        });
        if (resp.ok) {
            showToast('Reply sent');
            closeModal('channel-post-modal');
            setTimeout(() => refreshChannelActivity(true), 800);
        } else {
            const err = await resp.json().catch(() => ({}));
            showToast('Failed: ' + (err.detail || 'error'));
            input.disabled = false;
        }
    } catch (e) {
        showToast('Failed to send reply');
        input.disabled = false;
    }
}

// ── Channel follow settings modal ──
let _csTeams = [];
let _csWorking = new Map();          // channel_id -> {team_id,team_name,channel_id,channel_name}
let _csLoadedChannels = new Map();   // team_id -> [channels]

async function showChannelSettings() {
    const modal = document.getElementById('channel-settings-modal');
    const body = document.getElementById('channel-settings-body');
    const search = document.getElementById('channel-search');
    if (search) search.value = '';
    body.innerHTML = `<p class="tile-placeholder" style="padding:20px;text-align:center;animation:pulse 1.5s infinite">Loading teams…</p>`;
    modal.classList.remove('hidden');
    _csWorking = new Map();
    _csLoadedChannels = new Map();
    _arConfig = null;
    const arBody = document.getElementById('autoreply-panel-body');
    const arCaret = document.getElementById('ar-panel-caret');
    if (arBody) { arBody.classList.add('hidden'); arBody.innerHTML = ''; }
    if (arCaret) arCaret.textContent = '▶';
    try {
        const [teamsResp, followsResp] = await Promise.all([
            fetch('/api/teams/teams'), fetch('/api/teams/follows'),
        ]);
        const teamsData = await teamsResp.json();
        const followsData = await followsResp.json();
        _csTeams = teamsData.teams || [];
        for (const f of (followsData.follows || [])) _csWorking.set(f.channel_id, f);
        if (teamsData.error) {
            body.innerHTML = `<p style="color:#fbbf24;padding:16px">${escHtml(teamsData.error)}</p>`;
            return;
        }
        renderChannelSettingsTeams();
        updateChannelSettingsCount();
    } catch (e) {
        body.innerHTML = `<p style="color:#f87171;padding:16px">Failed to load teams. Try again.</p>`;
    }
}

function renderChannelSettingsTeams() {
    const body = document.getElementById('channel-settings-body');
    if (!_csTeams.length) {
        body.innerHTML = `<p style="color:#888;padding:16px">No teams found.</p>`;
        return;
    }
    body.innerHTML = _csTeams.map((t, i) => `
        <div class="cs-team" data-team-idx="${i}">
            <div class="cs-team-hdr" onclick="toggleTeamExpand(${i})">
                <span class="cs-caret" id="cs-caret-${i}">▸</span>
                <span class="cs-team-name">${escHtml(t.name)}</span>
                <span class="cs-team-count" id="cs-count-${i}">${t.followed_count ? t.followed_count + ' followed' : ''}</span>
            </div>
            <div class="cs-channels hidden" id="cs-channels-${i}"></div>
        </div>`).join('');
}

async function toggleTeamExpand(i) {
    const container = document.getElementById(`cs-channels-${i}`);
    const caret = document.getElementById(`cs-caret-${i}`);
    if (!container) return;
    const opening = container.classList.contains('hidden');
    if (!opening) {
        container.classList.add('hidden');
        caret.textContent = '▸';
        return;
    }
    caret.textContent = '▾';
    container.classList.remove('hidden');
    const team = _csTeams[i];
    if (!_csLoadedChannels.has(team.id)) {
        container.innerHTML = `<p class="tile-placeholder" style="padding:10px 16px;animation:pulse 1.5s infinite">Loading channels…</p>`;
        try {
            const resp = await fetch(`/api/teams/teams/${encodeURIComponent(team.id)}/channels`);
            const data = await resp.json();
            _csLoadedChannels.set(team.id, data.channels || []);
        } catch (e) {
            container.innerHTML = `<p style="color:#f87171;padding:10px 16px">Failed to load channels</p>`;
            return;
        }
    }
    renderTeamChannels(i);
}

function renderTeamChannels(i) {
    const team = _csTeams[i];
    const container = document.getElementById(`cs-channels-${i}`);
    const channels = _csLoadedChannels.get(team.id) || [];
    if (!channels.length) {
        container.innerHTML = `<p style="color:#888;padding:8px 16px;font-size:0.8rem">No channels</p>`;
        return;
    }
    container.innerHTML = channels.map(c => {
        const checked = _csWorking.has(c.id) ? 'checked' : '';
        return `<label class="cs-channel" data-name="${escAttr((c.name || '').toLowerCase())}">
            <input type="checkbox" ${checked} onchange="toggleChannelFollow('${escAttr(team.id)}', ${i}, '${escAttr(c.id)}', this.checked)">
            <span>${escHtml(c.name)}</span>
        </label>`;
    }).join('');
}

function toggleChannelFollow(teamId, teamIdx, channelId, checked) {
    const team = _csTeams[teamIdx];
    const channels = _csLoadedChannels.get(teamId) || [];
    const ch = channels.find(c => c.id === channelId);
    if (checked) {
        _csWorking.set(channelId, {
            team_id: teamId, team_name: team.name,
            channel_id: channelId, channel_name: ch ? ch.name : '',
        });
    } else {
        _csWorking.delete(channelId);
    }
    // update this team's followed count label
    const count = [..._csWorking.values()].filter(f => f.team_id === teamId).length;
    const label = document.getElementById(`cs-count-${teamIdx}`);
    if (label) label.textContent = count ? count + ' followed' : '';
    updateChannelSettingsCount();
}

function updateChannelSettingsCount() {
    const el = document.getElementById('channel-settings-count');
    if (el) el.textContent = `${_csWorking.size} channel${_csWorking.size === 1 ? '' : 's'} followed`;
}

function filterChannelSettings() {
    const q = (document.getElementById('channel-search').value || '').toLowerCase().trim();
    document.querySelectorAll('#channel-settings-body .cs-channel').forEach(el => {
        const name = el.getAttribute('data-name') || '';
        el.style.display = (!q || name.includes(q)) ? '' : 'none';
    });
}

async function saveChannelSettings() {
    const follows = [..._csWorking.values()];
    try {
        const resp = await fetch('/api/teams/follows', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ follows }),
        });
        if (resp.ok) {
            const data = await resp.json();
            await saveAutoreplyConfig();  // persist autoreply settings too
            showToast(`Following ${data.count} channel${data.count === 1 ? '' : 's'}`);
            closeModal('channel-settings-modal');
            refreshChannelActivity(true);
            refreshDraftsBadge();
        } else {
            showToast('Failed to save channels');
        }
    } catch (e) {
        showToast('Failed to save channels');
    }
}

// ── Autoreply settings panel ──
let _arConfig = null;
const _AR_MODES = [['off', 'Off'], ['dry-run', 'Dry-run (log only)'], ['approval', 'Approval (queue for me)'], ['auto', 'Auto (send)']];

async function toggleAutoreplyPanel() {
    const body = document.getElementById('autoreply-panel-body');
    const caret = document.getElementById('ar-panel-caret');
    if (!body) return;
    if (!body.classList.contains('hidden')) {
        body.classList.add('hidden');
        caret.textContent = '▶';
        return;
    }
    caret.textContent = '▼';
    body.classList.remove('hidden');
    if (!_arConfig) {
        body.innerHTML = `<p class="tile-placeholder" style="padding:10px;animation:pulse 1.5s infinite">Loading…</p>`;
        try {
            _arConfig = await (await fetch('/api/teams/autoreply/config')).json();
        } catch (e) {
            body.innerHTML = `<p style="color:#f87171;padding:10px">Failed to load autoreply config</p>`;
            return;
        }
    }
    renderAutoreplyPanel();
}

function renderAutoreplyPanel() {
    const c = _arConfig || {};
    const trig = c.triggers || {};
    const body = document.getElementById('autoreply-panel-body');
    const modeOpts = _AR_MODES.map(([v, l]) => `<option value="${v}" ${c.mode === v ? 'selected' : ''}>${l}</option>`).join('');
    const followed = [..._csWorking.values()];
    const perChan = followed.map(f => {
        const cur = (c.per_channel || {})[f.channel_id] || 'default';
        const opts = [['default', 'Default']].concat(_AR_MODES)
            .map(([v, l]) => `<option value="${v}" ${cur === v ? 'selected' : ''}>${l}</option>`).join('');
        const curV = (c.per_channel_voice || {})[f.channel_id] || 'default';
        const voiceOpts = [['default', 'Default voice'], ['as_me', 'As me'], ['assistant', 'Assistant']]
            .map(([v, l]) => `<option value="${v}" ${curV === v ? 'selected' : ''}>${l}</option>`).join('');
        return `<div style="display:flex;align-items:center;justify-content:space-between;gap:8px;padding:3px 0">
            <span style="font-size:0.75rem;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;flex:1">${escHtml(f.channel_name || 'channel')} <span style="color:var(--text-faint)">· ${escHtml(f.team_name || '')}</span></span>
            <select data-ar-voice="${escAttr(f.channel_id)}" class="modal-input" style="width:110px;margin:0;font-size:0.72rem;padding:2px 4px" title="Voice for this channel">${voiceOpts}</select>
            <select data-ar-channel="${escAttr(f.channel_id)}" class="modal-input" style="width:130px;margin:0;font-size:0.72rem;padding:2px 4px" title="Mode for this channel">${opts}</select>
        </div>`;
    }).join('') || `<p style="font-size:0.72rem;color:var(--text-faint)">Follow channels to set per-channel overrides.</p>`;

    body.innerHTML = `
        <label style="display:block;font-size:0.72rem;color:var(--text-faint);margin:6px 0 2px">Default mode for all followed channels</label>
        <select id="ar-mode" class="modal-input" style="margin:0 0 8px">${modeOpts}</select>
        <div style="font-size:0.72rem;color:var(--text-faint);margin-bottom:2px">Only draft when a post…</div>
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;margin:2px 0">
            <input type="checkbox" id="ar-mentioned" ${trig.mentioned_only ? 'checked' : ''}> appears to @mention me</label>
        <label style="display:flex;align-items:center;gap:6px;font-size:0.78rem;margin:2px 0">
            <input type="checkbox" id="ar-questions" ${trig.questions_only ? 'checked' : ''}> looks like a question</label>
        <label style="display:block;font-size:0.72rem;color:var(--text-faint);margin:6px 0 2px">Keywords (comma-separated, optional)</label>
        <input type="text" id="ar-keywords" class="modal-input" style="margin:0 0 8px" placeholder="e.g. intune, autopilot" value="${escAttr((trig.keywords || []).join(', '))}">
        <div style="display:flex;gap:10px">
            <div style="flex:1">
                <label style="display:block;font-size:0.72rem;color:var(--text-faint);margin:0 0 2px">Max auto-sends / hour</label>
                <input type="number" id="ar-rate" min="0" max="60" class="modal-input" style="margin:0" value="${c.rate_limit_per_hour ?? 6}">
            </div>
            <div style="flex:1">
                <label style="display:block;font-size:0.72rem;color:var(--text-faint);margin:0 0 2px">Voice</label>
                <select id="ar-persona" class="modal-input" style="margin:0">
                    <option value="as_me" ${c.persona !== 'assistant' ? 'selected' : ''}>As me</option>
                    <option value="assistant" ${c.persona === 'assistant' ? 'selected' : ''}>Assistant</option>
                </select>
            </div>
        </div>
        <div style="border-top:1px solid rgba(128,128,128,0.2);margin-top:10px;padding-top:8px">
            <div style="display:flex;align-items:center;justify-content:space-between;font-size:0.72rem;color:var(--text-faint);margin-bottom:4px">
                <span>Per-channel overrides</span>
                <span style="display:flex;gap:8px"><span style="width:110px;text-align:center">voice</span><span style="width:130px;text-align:center">mode</span></span>
            </div>
            ${perChan}
        </div>
        <p style="font-size:0.68rem;color:var(--text-faint);margin-top:8px">Dry-run and Approval never send without you. Auto sends immediately, rate-limited. Copilot writes each reply and declines when it can't answer accurately.</p>`;
}

function _collectAutoreplyConfig() {
    if (!document.getElementById('ar-mode')) return null;  // panel never opened
    const per = {};
    document.querySelectorAll('[data-ar-channel]').forEach(sel => {
        if (sel.value && sel.value !== 'default') per[sel.getAttribute('data-ar-channel')] = sel.value;
    });
    const perVoice = {};
    document.querySelectorAll('[data-ar-voice]').forEach(sel => {
        if (sel.value && sel.value !== 'default') perVoice[sel.getAttribute('data-ar-voice')] = sel.value;
    });
    return {
        mode: document.getElementById('ar-mode').value,
        rate_limit_per_hour: parseInt(document.getElementById('ar-rate').value || '6', 10),
        persona: document.getElementById('ar-persona').value,
        triggers: {
            mentioned_only: document.getElementById('ar-mentioned').checked,
            questions_only: document.getElementById('ar-questions').checked,
            keywords: (document.getElementById('ar-keywords').value || '').split(',').map(s => s.trim()).filter(Boolean),
        },
        per_channel: per,
        per_channel_voice: perVoice,
    };
}

async function saveAutoreplyConfig() {
    const cfg = _collectAutoreplyConfig();
    if (!cfg) return;  // nothing to save if panel wasn't opened
    try {
        _arConfig = await (await fetch('/api/teams/autoreply/config', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(cfg),
        })).json();
    } catch (e) { /* non-fatal */ }
}

// ── Drafts review modal + badge ──
async function refreshDraftsBadge() {
    const badge = document.getElementById('autoreply-badge');
    if (!badge) return;
    try {
        const data = await (await fetch('/api/teams/autoreply/drafts')).json();
        const n = data.pending_count || 0;
        if (n > 0) { badge.textContent = n; badge.classList.remove('hidden'); }
        else badge.classList.add('hidden');
    } catch (e) { /* ignore */ }
}

async function showDraftsModal() {
    const modal = document.getElementById('channel-drafts-modal');
    const body = document.getElementById('channel-drafts-body');
    body.innerHTML = `<p class="tile-placeholder" style="padding:16px;text-align:center;animation:pulse 1.5s infinite">Loading…</p>`;
    modal.classList.remove('hidden');
    await renderDrafts();
}

async function renderDrafts() {
    const body = document.getElementById('channel-drafts-body');
    let data;
    try {
        data = await (await fetch('/api/teams/autoreply/drafts?history=true')).json();
    } catch (e) {
        body.innerHTML = `<p style="color:#f87171;padding:12px">Failed to load drafts</p>`;
        return;
    }
    const pending = data.pending || [];
    const history = data.history || [];
    let html = '';
    if (!pending.length) {
        html += `<p style="color:var(--text-faint);font-size:0.82rem;padding:6px 2px">No replies awaiting approval.</p>`;
    } else {
        html += pending.map(d => `
            <div style="border:1px solid rgba(124,77,255,0.35);border-radius:8px;padding:10px;margin-bottom:10px">
                <div style="font-size:0.72rem;color:var(--text-faint);margin-bottom:4px">📢 ${escHtml(d.channel_name)} · ${escHtml(d.team_name)}</div>
                <div style="font-size:0.76rem;color:var(--text-primary);margin-bottom:6px"><b>${escHtml(d.post_from || 'Someone')}:</b> ${escHtml(d.post_excerpt || '')}</div>
                <textarea id="draft-text-${d.id}" class="modal-input" style="margin:0 0 6px;min-height:60px;font-size:0.82rem">${escHtml(d.draft || '')}</textarea>
                <div style="display:flex;gap:6px;justify-content:flex-end">
                    <button onclick="dismissDraft('${escAttr(d.id)}')" class="btn-sm">Dismiss</button>
                    <button onclick="sendDraft('${escAttr(d.id)}')" class="btn-sm btn-primary">Send reply</button>
                </div>
            </div>`).join('');
    }
    if (history.length) {
        html += `<div style="border-top:1px solid rgba(128,128,128,0.2);margin-top:8px;padding-top:8px;font-size:0.72rem;color:var(--text-faint)">Recent activity</div>`;
        html += history.map(d => {
            const icon = d.status === 'sent' ? '✅' : d.status === 'logged' ? '📝' : d.status === 'failed' ? '⚠️' : '✖️';
            const label = d.status === 'logged' ? 'dry-run' : d.status;
            return `<div style="font-size:0.72rem;padding:4px 0;border-bottom:1px solid rgba(128,128,128,0.1)">
                ${icon} <b>${escHtml(label)}</b> · ${escHtml(d.channel_name)} — ${escHtml((d.draft || '').slice(0, 90))}${d.error ? ' · <span style="color:#f87171">' + escHtml(d.error) + '</span>' : ''}</div>`;
        }).join('');
    }
    body.innerHTML = html;
}

async function sendDraft(id) {
    const ta = document.getElementById(`draft-text-${id}`);
    const content = ta ? ta.value.trim() : null;
    try {
        const resp = await fetch(`/api/teams/autoreply/drafts/${encodeURIComponent(id)}/send`, {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ content }),
        });
        if (resp.ok) { showToast('Reply sent'); await renderDrafts(); refreshDraftsBadge(); refreshChannelActivity(true); }
        else { const e = await resp.json().catch(() => ({})); showToast('Failed: ' + (e.detail || 'error')); }
    } catch (e) { showToast('Failed to send'); }
}

async function dismissDraft(id) {
    try {
        await fetch(`/api/teams/autoreply/drafts/${encodeURIComponent(id)}/dismiss`, { method: 'POST' });
        await renderDrafts();
        refreshDraftsBadge();
    } catch (e) { showToast('Failed to dismiss'); }
}

async function showChatDetail(chatId, topic, messagesUrl) {
    const fetchUrl = messagesUrl || `/api/teams/chats/${encodeURIComponent(chatId)}/messages`;
    // Show modal immediately with loading state
    const modal = document.getElementById('teams-chat-modal');
    const body = document.getElementById('teams-chat-body');
    body.innerHTML = `
        <h3 style="margin-bottom:12px">${escHtml(topic || 'Chat')}</h3>
        <div style="max-height:400px;overflow-y:auto;border:1px solid rgba(255,255,255,0.08);border-radius:8px">
            <p class="tile-placeholder" style="animation:pulse 1.5s infinite;padding:24px;text-align:center">Loading messages…</p>
        </div>
    `;
    modal.classList.remove('hidden');
    try {
        const resp = await fetch(fetchUrl);
        const data = await resp.json();
        const messages = data.messages || [];
        const errorMsg = data.error || null;
        let content;
        if (errorMsg && messages.length === 0) {
            content = `<div style="padding:24px;text-align:center">
                <p style="color:#fbbf24;margin-bottom:12px">${escHtml(errorMsg)}</p>
                <button onclick="showChatDetail('${escJs(chatId)}', '${escJs(topic)}', '${escJs(fetchUrl)}')" class="btn-sm" style="background:rgba(255,255,255,0.1);color:#a78bfa;border:1px solid rgba(167,139,250,0.3)">↻ Retry</button>
            </div>`;
        } else if (messages.length === 0) {
            content = '<p style="color:#888;padding:16px">No messages</p>';
        } else {
            content = messages.map(m => {
                const mentionTag = m.has_mention ? ' <span style="background:rgba(124,77,255,0.2);color:#a78bfa;font-size:0.65rem;padding:1px 4px;border-radius:3px">@mention</span>' : '';
                const attTag = (m.attachments && m.attachments.length) ? m.attachments.map(a => `<span style="display:inline-flex;align-items:center;gap:3px;background:rgba(255,255,255,0.07);color:#aaa;font-size:0.7rem;padding:2px 6px;border-radius:4px;margin-top:4px">📎 ${escHtml(a)}</span>`).join(' ') : '';
                const bodyText = m.body ? escHtml(m.body) : (attTag ? '' : '<span style="color:#666;font-style:italic">empty message</span>');
                return `
                <div style="padding:8px 16px;border-bottom:1px solid rgba(255,255,255,0.05)">
                    <div style="display:flex;justify-content:space-between;align-items:center">
                        <span style="color:#a78bfa;font-weight:500;font-size:0.85rem">${escHtml(m.from)}${mentionTag}</span>
                        <span style="color:#888;font-size:0.7rem">${formatTime(m.created)}</span>
                    </div>
                    ${bodyText ? `<div style="color:#ccc;font-size:0.8rem;margin-top:4px">${bodyText}</div>` : ''}
                    ${attTag ? `<div style="margin-top:4px">${attTag}</div>` : ''}
                </div>`;
            }).join('');
        }

        const _chatPinned = isPinned('chat:' + chatId);
        body.innerHTML = `
            <h3 style="margin-bottom:12px">${escHtml(topic || 'Chat')}</h3>
            <div style="max-height:400px;overflow-y:auto;border:1px solid rgba(255,255,255,0.08);border-radius:8px">
                ${content}
            </div>
            <div style="margin-top:12px;display:flex;gap:8px">
                <input type="text" id="teams-reply-input" placeholder="Type a message..." class="modal-input" style="margin:0;flex:1"
                                    autocomplete="off" onkeydown="if(event.key==='Enter'){sendTeamsMessage('${escAttr(chatId)}');}">
                <button onclick="togglePinChat('${escJs(chatId)}');showChatDetail('${escJs(chatId)}','${escJs(topic)}'${messagesUrl ? `,'${escJs(messagesUrl)}'` : ''})" class="btn-sm" title="${_chatPinned ? 'Unpin this conversation' : 'Pin this conversation'}">${_chatPinned ? '📌 Pinned' : '📌 Pin'}</button>
                <button onclick="sendTeamsMessage('${escAttr(chatId)}')" class="btn-sm btn-primary">Send</button>
            </div>
        `;
    } catch (e) {
        body.innerHTML = `
            <h3 style="margin-bottom:12px">${escHtml(topic || 'Chat')}</h3>
            <p style="color:#f87171;padding:16px">Failed to load messages. Try again.</p>
        `;
    }
}

async function sendTeamsMessage(chatId) {
    const input = document.getElementById('teams-reply-input');
    const sendBtn = input?.parentElement?.querySelector('button');
    const content = input?.value?.trim();
    if (!content) return;
    // Immediately clear + disable to prevent double-send
    input.value = '';
    input.disabled = true;
    if (sendBtn) { sendBtn.disabled = true; sendBtn.textContent = 'Sending…'; }
    try {
        const resp = await fetch(`/api/teams/chats/${encodeURIComponent(chatId)}/send`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ content }),
        });
        if (resp.ok) {
            showToast('Message sent');
            const topic = document.querySelector('#teams-chat-body h3')?.textContent || 'Chat';
            showChatDetail(chatId, topic);
        } else {
            showToast('Failed to send message');
            input.value = content; // restore on failure
        }
    } catch (e) {
        showToast('Error sending message');
        input.value = content; // restore on failure
    } finally {
        input.disabled = false;
        if (sendBtn) { sendBtn.disabled = false; sendBtn.textContent = 'Send'; }
        input.focus();
    }
}

function showNewTeamsChat() {
    document.getElementById('teams-new-to').value = '';
    document.getElementById('teams-new-body').value = '';
    document.getElementById('teams-new-chat-modal').classList.remove('hidden');
}

async function sendNewTeamsChat() {
    const to = document.getElementById('teams-new-to')?.value?.trim();
    const body = document.getElementById('teams-new-body')?.value?.trim();
    if (!to || !body) { showToast('Enter a recipient and message'); return; }
    try {
        const resp = await fetch('/api/teams/send-to-user', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ user_upn: to, content: body }),
        });
        if (resp.ok) {
            showToast('Message sent!');
            closeModal('teams-new-chat-modal');
            refreshTeams(true);
        } else {
            const err = await resp.json().catch(() => ({}));
            showToast(err.detail || 'Failed to send');
        }
    } catch (e) {
        showToast('Error: ' + e.message);
    }
}

// ── Teams: natural language send ─────────────────────────
async function sendTeamsQuick() {
    const input = document.getElementById('teams-quick-input');
    const text = input?.value?.trim();
    if (!text) { showToast('Type something like "Send message to Dan Andersen asking..."'); return; }

    // Show composing state
    input.disabled = true;
    const origPlaceholder = input.placeholder;
    input.placeholder = 'Composing...';

    try {
        const resp = await fetch('/api/teams/compose', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ instruction: text }),
        });
        const data = await resp.json();
        if (!resp.ok) { showToast(data.detail || 'Failed to compose'); return; }

        // If intent is too vague, prompt user for more detail
        if (data.needs_detail) {
            const firstName = (data.recipient || '').split(' ')[0] || 'them';
            const topic = data.topic || '';
            input.value = `send message to ${data.recipient} `;
            input.placeholder = `What would you like to say to ${firstName} ${topic ? 'regarding ' + topic : ''}?`;
            input.focus();
            showToast(`What would you like to say to ${firstName}${topic ? ' about ' + topic : ''}? Add more detail and press Enter.`);
            return;
        }

        // Populate confirmation modal
        document.getElementById('teams-confirm-to').value = data.recipient || '';
        document.getElementById('teams-confirm-body').value = data.message || '';
        const modal = document.getElementById('teams-send-confirm-modal');
        modal.dataset.chatId = data.chat_id || '';
        modal.dataset.recipient = data.recipient || '';

        // Show/hide UPN row depending on whether contact was found
        const upnRow = document.getElementById('teams-confirm-upn-row');
        const upnInput = document.getElementById('teams-confirm-upn');
        if (data.needs_upn) {
            upnRow.classList.remove('hidden');
            upnInput.value = '';
            if (data.parse_failed) {
                // Could not parse recipient — let user fill in name and UPN
                showToast('Could not identify recipient — please enter their name and email (UPN)');
                document.getElementById('teams-confirm-to').focus();
            } else {
                upnInput.focus();
            }
        } else {
            upnRow.classList.add('hidden');
            upnInput.value = '';
        }

        modal.classList.remove('hidden');
        input.value = '';
    } catch (e) {
        showToast('Error: ' + e.message);
    } finally {
        input.disabled = false;
        input.placeholder = origPlaceholder;
    }
}

async function confirmTeamsSend() {
    const modal = document.getElementById('teams-send-confirm-modal');
    const chatId = modal.dataset.chatId;
    const recipient = modal.dataset.recipient;
    const upn = (document.getElementById('teams-confirm-upn')?.value || '').trim();
    const message = document.getElementById('teams-confirm-body').value.trim();
    if (!message) { showToast('Message cannot be empty'); return; }
    if (!chatId && !upn) { showToast('Please enter their UPN / email address'); return; }

    // Disable send button while sending
    const sendBtn = modal.querySelector('.btn-primary');
    sendBtn.disabled = true;
    sendBtn.textContent = 'Sending...';

    try {
        const body = { message, recipient };
        if (chatId) body.chat_id = chatId;
        if (upn) body.upn = upn;

        const resp = await fetch('/api/teams/send-direct', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify(body),
        });
        const data = await resp.json();
        if (resp.ok) {
            closeModal('teams-send-confirm-modal');
            showToast(`✅ Sent to ${data.resolved_to}`);
            refreshTeams(true);
        } else {
            showToast(data.detail || 'Failed to send');
        }
    } catch (e) {
        showToast('Error: ' + e.message);
    } finally {
        sendBtn.disabled = false;
        sendBtn.textContent = '✉ Send';
    }
}

// ─── SSE (Server-Sent Events) ─────────────────────────────
let eventSource = null;

let _pollTimersStarted = false;

function connectSSE() {
    if (eventSource) eventSource.close();
    eventSource = new EventSource('/api/events');

    eventSource.addEventListener('update', (e) => {
        let data;
        try { data = JSON.parse(e.data); } catch { return; }
        // Only show toast when genuinely new items arrive (not read/unread changes)
        if (data.new_count && data.new_count > 0) {
            showToast(`${data.agent}: ${data.new_count} new item(s)`);
        }
        // Always silently refresh the relevant panel
        if (data.agent === 'outlook') refreshOutlook();
    });

    // Today's schedule changed (same-day meeting sent or received) — refresh Today tile
    eventSource.addEventListener('today', () => {
        refreshToday();
    });

    eventSource.addEventListener('error', (e) => {
        // This listener also receives the native EventSource connection-error
        // event (e.g. during a server restart), which carries no data. Only
        // parse when the server actually sent an application "error" event.
        if (!e || !e.data) return;
        let data;
        try { data = JSON.parse(e.data); } catch { return; }
        console.warn('Agent error:', data);
    });

    eventSource.onerror = () => {
        // Reconnect after 5s
        setTimeout(connectSSE, 5000);
    };

    // Register poll timers only once to prevent stacking on SSE reconnects
    if (!_pollTimersStarted) {
        _pollTimersStarted = true;

        // Poll agent status every 30s
        setInterval(refreshAgentStatus, 30000);

        // Auto-refresh tiles every 60s as a fallback (SSE handles real-time)
        setInterval(() => { refreshOutlook(); }, 60000);

        // Teams sync every 60s (SSE covers real-time updates)
        setInterval(refreshTeams, 60000);
        setInterval(refreshChannelActivity, 60000);
        setInterval(refreshDraftsBadge, 90000);
    }

    refreshAgentStatus();
}

async function refreshAgentStatus() {
    try {
        const resp = await fetch('/api/agents/status');
        const data = await resp.json();
        for (const agent of data.agents) {
            const el = document.getElementById(`status-${agent.name}`);
            if (!el) continue;
            const dot = el.querySelector('.status-dot');
            const text = el.querySelector('.status-text');
            if (agent.running && !agent.last_error) {
                dot.className = 'status-dot bg-green-400';
                const countStr = agent.last_poll ? `OK (${agent.item_count})` : 'Starting...';
                text.textContent = countStr;
                // Refresh tile whenever the backend has polled since our last check
                const pollKey = `_lastPoll_${agent.name}`;
                if (agent.last_poll && agent.last_poll !== window[pollKey]) {
                    window[pollKey] = agent.last_poll;
                    if (agent.name === 'outlook') refreshOutlook();
                }
            } else if (agent.last_error) {
                dot.className = 'status-dot bg-red-400';
                text.textContent = 'Error';
                text.title = agent.last_error;
            } else {
                dot.className = 'status-dot bg-gray-500';
                text.textContent = 'Stopped';
            }
        }
    } catch (e) { /* ignore */ }
}

// ─── Helpers ──────────────────────────────────────────────
function loadAllData() {
    refreshOutlook();
    refreshTeams();
    refreshChannelActivity();
    refreshDraftsBadge();
    applyTeamsSectionState();
    renderPinnedConversations();
    refreshFiles();
    refreshAiStats();
}

async function refreshAiStats() {
    try {
        const resp = await fetch('/api/ai/stats');
        const s = await resp.json();
        const el = document.getElementById('ai-stats');
        el.textContent = `🤖 AI: ${s.total_calls || 0} calls · ${s.total_suggestions || 0} suggestions · ✅ ${s.accepted || 0} · ✖ ${s.dismissed || 0}`;
    } catch (e) { /* ignore */ }
}

function showAiStats() {
    fetch('/api/ai/stats').then(r => r.json()).then(s => {
        const last = s.last_call ? new Date(s.last_call).toLocaleString() : 'Never';
        alert(`AI Triage Stats\n\nTotal API calls: ${s.total_calls || 0}\nSuggestions generated: ${s.total_suggestions || 0}\nAccepted: ${s.accepted || 0}\nDismissed: ${s.dismissed || 0}\nLast call: ${last}`);
    });
}

// Refresh AI stats every 30s
setInterval(refreshAiStats, 30000);

function closeModal(id) {
    document.getElementById(id).classList.add('hidden');
}

function showToast(msg) {
    const toast = document.getElementById('toast');
    toast.textContent = msg;
    toast.classList.remove('hidden');
    setTimeout(() => toast.classList.add('hidden'), 3000);
}

function formatTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    const now = new Date();
    if (d.toDateString() === now.toDateString()) {
        return d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    }
    return d.toLocaleDateString([], { month: 'short', day: 'numeric' });
}

function formatMeetingTime(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    const dateStr = d.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' });
    const timeStr = d.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    return `${dateStr} at ${timeStr}`;
}

function escHtml(s) {
    if (!s) return '';
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function escAttr(s) {
    return escHtml(s).replace(/'/g, '&#39;');
}

// Escape a value for use inside a SINGLE-QUOTED JS string in an inline on*
// handler (e.g. onclick="fn('${escJs(x)}')"). The browser HTML-decodes the
// attribute BEFORE the JS parser runs, so HTML-entity escaping (escAttr) does
// NOT protect the JS string: an apostrophe like "Aaron's" decodes back to '
// and terminates the literal, throwing a SyntaxError so the handler silently
// does nothing. Escape the JS metacharacters (\ and ') and &quot; the double
// quote so the outer double-quoted attribute stays intact.
function escJs(s) {
    return (s || '')
        .replace(/&/g, '&amp;')
        .replace(/"/g, '&quot;')
        .replace(/\\/g, '\\\\')
        .replace(/'/g, "\\'")
        .replace(/\r?\n/g, ' ');
}

function _writeMailFrame(bodyContent, contentType) {
    const frame = document.getElementById('mail-body-frame');
    if (!frame) return;
    const isHtml = contentType === 'html' || /<[a-z][\s\S]*>/i.test(bodyContent);
    const doc = frame.contentDocument || frame.contentWindow.document;
    doc.open();
    if (isHtml) {
        doc.write(`<!DOCTYPE html><html><head><base target="_blank"><style>
            body { font-family: Segoe UI, Arial, sans-serif; font-size: 14px; color: #222; margin: 12px; line-height: 1.5; }
            img { max-width: 100%; height: auto; }
            a { color: #0078d4; cursor: pointer; }
            table { border-collapse: collapse; max-width: 100%; }
            td, th { padding: 4px 8px; }
        </style></head><body>${bodyContent}</body></html>`);
    } else {
        doc.write(`<!DOCTYPE html><html><head><style>
            body { font-family: Segoe UI, monospace; font-size: 13px; color: #222; margin: 12px; white-space: pre-wrap; line-height: 1.5; }
        </style></head><body>${escHtml(bodyContent)}</body></html>`);
    }
    doc.close();
    // Auto-resize iframe to content height
    setTimeout(() => {
        try {
            const h = doc.documentElement.scrollHeight;
            frame.style.height = Math.min(Math.max(h + 20, 200), 500) + 'px';
        } catch(e) {}
    }, 100);
}

// ─── Workspace Switcher ──────────────────────────────────
const WS_KEY = 'daily-hub-workspace';
const WS_ASSIGN_KEY = 'daily-hub-ws-assign';
let _currentWorkspace = localStorage.getItem(WS_KEY) || 'dashboard';
let _wsSwitching = false;  // suppress layout saves during workspace transitions

function switchWorkspace(ws) {
    _closeTrust();
    if (ws === _currentWorkspace) return;
    // Save current workspace's layout before switching
    _saveCurrentWsLayout();
    _wsSwitching = true;
    _currentWorkspace = ws;
    localStorage.setItem(WS_KEY, ws);
    _applyWorkspaceAndRestore(ws);
    _wsSwitching = false;
    // Do NOT save after restore — GridStack may have shifted tiles during
    // commit, which would overwrite the user's actual saved positions.
    // The change event handler saves when the user manually moves tiles.
}

function _saveCurrentWsLayout() {
    if (!grid) return;
    const layout = grid.getGridItems()
        .filter(el => el.style.display !== 'none')
        .map(el => ({
            id: el.getAttribute('gs-id'),
            x: parseInt(el.getAttribute('gs-x')) || 0,
            y: parseInt(el.getAttribute('gs-y')) || 0,
            w: parseInt(el.getAttribute('gs-w')) || 2,
            h: parseInt(el.getAttribute('gs-h')) || 2,
        }));
    localStorage.setItem(_wsLayoutKey(_currentWorkspace), JSON.stringify(layout));
}

function _restoreWsLayout(ws) {
    if (!grid) return;
    const saved = localStorage.getItem(_wsLayoutKey(ws));
    if (!saved) return;
    try {
        const layout = JSON.parse(saved);
        const posMap = {};
        layout.forEach(l => { if (l.id) posMap[l.id] = l; });
        grid.batchUpdate();
        grid.getGridItems().forEach(el => {
            if (el.style.display === 'none') return;
            const id = el.getAttribute('gs-id');
            if (id && posMap[id]) {
                const p = posMap[id];
                grid.update(el, { x: p.x, y: Math.max(0, p.y), w: p.w || 2, h: p.h || 2 });
            }
        });
        grid.commit();
    } catch (e) {
        console.warn('[layout] Failed to restore workspace layout:', e);
    }
}

// Combined show/hide + position restore
function _applyWorkspaceAndRestore(ws) {
    // Update button active states
    document.querySelectorAll('.ws-btn').forEach(btn => {
        btn.classList.toggle('ws-active', btn.dataset.ws === ws);
    });
    if (!grid) return;

    // Load saved positions for the target workspace
    let posMap = {};
    try {
        const saved = localStorage.getItem(_wsLayoutKey(ws));
        if (saved) {
            JSON.parse(saved).forEach(l => { if (l.id) posMap[l.id] = l; });
        }
    } catch (e) { /* use defaults */ }

    // Show/hide tiles and set positions in a single batch.
    //
    // Tiles that belong to *other* workspaces must be fully DETACHED from the
    // GridStack engine (not merely display:none). GridStack keeps a display:none
    // widget's node in its engine at its last cell, so a hidden tile that was
    // moved to the top rows in another workspace would still occupy those cells
    // here — colliding with the tiles we're restoring and shoving them down
    // (e.g. Recent Files dropping a few rows on every Skills→Dashboard switch).
    // removeWidget(el, false) drops the engine node but keeps the DOM element,
    // and makeWidget() re-attaches it (reading its gs-* attributes) on return.
    const allTiles = [...document.querySelectorAll('.grid-stack-item[data-workspace]')];
    const isMember = el => el.dataset.workspace.split(',').map(s => s.trim()).includes(ws);

    grid.batchUpdate();

    // Pass 1: fully DETACH every non-member from the engine (keep its DOM node).
    // This must happen BEFORE we re-attach members, otherwise a lingering
    // non-member node (e.g. a skill tile parked in the top rows) would still
    // occupy those cells and collide with the member we're placing, shoving it
    // down a few rows on every switch.
    allTiles.forEach(el => {
        if (!isMember(el)) {
            if (el.gridstackNode) grid.removeWidget(el, false);
            el.style.display = 'none';
        }
    });

    // Pass 2: re-attach / reposition members at their saved cells.
    allTiles.forEach(el => {
        if (!isMember(el)) return;
        const id = el.getAttribute('gs-id');
        // Prefer the saved position; otherwise fall back to the tile's authored
        // default (not its current gs-y, which GridStack may have clobbered when
        // the tile was compacted out of the initial workspace on load).
        const p = (id && posMap[id]) || (id && _defaultTilePos[id]);
        // Seed the saved position onto the element's attributes so a re-attach
        // via makeWidget() lands it directly in the right cell.
        if (p) {
            el.setAttribute('gs-x', p.x);
            el.setAttribute('gs-y', Math.max(0, p.y));
            el.setAttribute('gs-w', p.w || 2);
            el.setAttribute('gs-h', p.h || 2);
        }
        el.style.display = '';
        if (!el.gridstackNode) {
            grid.makeWidget(el);
        } else if (p) {
            grid.update(el, { x: p.x, y: Math.max(0, p.y), w: p.w || 2, h: p.h || 2, noMove: false, noResize: false });
        }
    });

    grid.commit();

    // Lazy-load the People tab's contacts the first time it's shown (and refresh
    // on each switch so external edits/adds appear without a full page reload).
    if (ws === 'people') loadPeople();
}

// Apply saved workspace assignments from localStorage onto DOM
function _restoreWsAssignments() {
    let saved = {};
    try { saved = JSON.parse(localStorage.getItem(WS_ASSIGN_KEY) || '{}'); } catch (e) { saved = {}; }
    // The People tile is a dedicated tab and must always live in the 'people'
    // workspace. If a stale/bad assignment moved it elsewhere (e.g. onto
    // Dashboard via the ⊞ dropdown), heal it here so it reappears on People.
    if (saved.people && saved.people !== 'people') {
        delete saved.people;
        try { localStorage.setItem(WS_ASSIGN_KEY, JSON.stringify(saved)); } catch (e) {}
    }
    document.querySelectorAll('.grid-stack-item[data-workspace]').forEach(el => {
        const id = el.getAttribute('gs-id');
        if (id === 'people') { el.dataset.workspace = 'people'; return; }
        if (id && saved[id]) {
            el.dataset.workspace = saved[id];
        }
    });
}

function _saveWsAssignment(tileId, wsValue) {
    const saved = JSON.parse(localStorage.getItem(WS_ASSIGN_KEY) || '{}');
    saved[tileId] = wsValue;
    localStorage.setItem(WS_ASSIGN_KEY, JSON.stringify(saved));
}

function _showWsDropdown(gridItem, anchorBtn) {
    // Close any existing dropdown
    document.querySelectorAll('.ws-dropdown').forEach(d => d.remove());

    const id = gridItem.getAttribute('gs-id');
    const current = (gridItem.dataset.workspace || 'dashboard').split(',').map(s => s.trim());

    const dropdown = document.createElement('div');
    dropdown.className = 'ws-dropdown';

    [{ key: 'dashboard', label: '🏠 Dashboard' }, { key: 'skills', label: '⚡ Skills' }].forEach(ws => {
        const lbl = document.createElement('label');
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.checked = current.includes(ws.key);
        cb.dataset.ws = ws.key;
        cb.addEventListener('change', () => {
            // Collect checked workspaces
            const checks = dropdown.querySelectorAll('input[type="checkbox"]');
            const selected = Array.from(checks).filter(c => c.checked).map(c => c.dataset.ws);
            if (selected.length === 0) {
                cb.checked = true; // prevent unchecking all
                return;
            }
            const wsVal = selected.join(',');
            gridItem.dataset.workspace = wsVal;
            _saveWsAssignment(id, wsVal);
            // Route through the detach-aware restorer so a tile removed from the
            // current workspace is fully detached (not just hidden), avoiding the
            // lingering-node collision that shoves other tiles down.
            _applyWorkspaceAndRestore(_currentWorkspace);
        });
        lbl.appendChild(cb);
        lbl.appendChild(document.createTextNode(ws.label));
        dropdown.appendChild(lbl);
    });

    // Position relative to the tile header
    const tile = gridItem.querySelector('.tile');
    if (tile) tile.style.position = 'relative';
    (tile || gridItem).appendChild(dropdown);

    // Close on outside click
    const closeHandler = (e) => {
        if (!dropdown.contains(e.target) && e.target !== anchorBtn) {
            dropdown.remove();
            document.removeEventListener('click', closeHandler, true);
        }
    };
    setTimeout(() => document.addEventListener('click', closeHandler, true), 0);
}

// ─── GridStack ────────────────────────────────────────────
let grid = null;
const LAYOUT_KEY_PREFIX = 'daily-hub-layout-v6-';
const ADDED_SKILLS_KEY = 'daily-hub-added-skills';
const REMOVED_TILES_KEY = 'daily-hub-removed-tiles';

// ─── Named dashboard layouts (like Win11 virtual desktops) ──────────────
const LAYOUTS_KEY = 'daily-hub-layouts';
const ACTIVE_LAYOUT_KEY = 'daily-hub-active-layout';
function _loadLayouts() {
    let list;
    try { list = JSON.parse(localStorage.getItem(LAYOUTS_KEY) || 'null'); } catch { list = null; }
    if (!Array.isArray(list) || !list.length) list = [{ id: 'default', name: 'Default' }];
    if (!list.some(l => l.id === 'default')) list.unshift({ id: 'default', name: 'Default' });
    return list;
}
let _layouts = _loadLayouts();
let _activeLayout = localStorage.getItem(ACTIVE_LAYOUT_KEY) || 'default';
if (!_layouts.some(l => l.id === _activeLayout)) _activeLayout = 'default';
function _saveLayouts() { localStorage.setItem(LAYOUTS_KEY, JSON.stringify(_layouts)); }

function _wsLayoutKey(ws) {
    ws = ws || _currentWorkspace;
    // Dashboard supports multiple named layouts (like virtual desktops). The
    // 'default' layout keeps the original un-suffixed key for backward-compat;
    // other layouts get a suffixed key so each stores its own arrangement.
    if (ws === 'dashboard' && _activeLayout && _activeLayout !== 'default') {
        return LAYOUT_KEY_PREFIX + 'dashboard__' + _activeLayout;
    }
    return LAYOUT_KEY_PREFIX + ws;
}

// Authored (HTML) tile positions, captured once before GridStack moves anything.
// Used as the fallback position when a workspace has no saved layout for a tile.
const _defaultTilePos = {};

// Write a workspace's saved tile positions onto the DOM gs-* attributes BEFORE
// GridStack initializes. GridStack reads these attrs on init, so tiles render
// directly in their saved spots — eliminating the visible "shift" that happened
// when positions were applied (and animated) only after init each refresh.
function _preapplySavedLayout(ws) {
    let saved;
    try { saved = JSON.parse(localStorage.getItem(_wsLayoutKey(ws)) || 'null'); } catch { saved = null; }
    if (!Array.isArray(saved)) return;
    const posMap = {};
    saved.forEach(l => { if (l && l.id) posMap[l.id] = l; });
    document.querySelectorAll('.grid-stack-item[gs-id]').forEach(el => {
        const p = posMap[el.getAttribute('gs-id')];
        if (!p) return;
        el.setAttribute('gs-x', p.x);
        el.setAttribute('gs-y', Math.max(0, p.y));
        if (p.w) el.setAttribute('gs-w', p.w);
        if (p.h) el.setAttribute('gs-h', p.h);
    });
}

function initGrid() {
    // Snapshot each tile's authored (HTML) position BEFORE GridStack.init or any
    // workspace-switch can move it. GridStack compacts on init and may push a
    // tile that isn't a member of the initial workspace down the grid (writing a
    // stale gs-y onto its element); without this snapshot, switching to that
    // tile's workspace later would restore it at the pushed-down position instead
    // of its authored spot (e.g. the People tile landing at y=13 instead of y=0).
    if (!Object.keys(_defaultTilePos).length) {
        document.querySelectorAll('.grid-stack-item[gs-id]').forEach(el => {
            _defaultTilePos[el.getAttribute('gs-id')] = {
                x: parseInt(el.getAttribute('gs-x')) || 0,
                y: parseInt(el.getAttribute('gs-y')) || 0,
                w: parseInt(el.getAttribute('gs-w')) || 2,
                h: parseInt(el.getAttribute('gs-h')) || 2,
            };
        });
    }
    // Seed saved positions into the DOM before init so nothing animates on load.
    _preapplySavedLayout(_currentWorkspace);

    grid = GridStack.init({
        column: 7,
        cellHeight: 80,
        margin: 0,
        handle: '.drag-handle',
        animate: false,
        float: true,
        resizable: { handles: 'se,sw,e,w,s' },
    }, '#tile-grid');

    // Remove hardcoded tiles the user previously deleted
    const removedTiles = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
    removedTiles.forEach(id => {
        const el = document.querySelector(`[gs-id="${id}"]`);
        if (el) grid.removeWidget(el);
    });

    // Restore dynamically added skill tiles
    const addedSkills = JSON.parse(localStorage.getItem(ADDED_SKILLS_KEY) || '[]');
    addedSkills.forEach(s => {
        if (!document.querySelector(`[gs-id="skill-${s.name}"]`)) {
            addSkillTile(s.name, s.description);
        }
    });

    // Restore the Scratchpad tile if it was added
    if (localStorage.getItem(SCRATCHPAD_ADDED_KEY) === '1'
        && !document.querySelector('[gs-id="scratchpad"]')) {
        addScratchpadTile(true);
    }

    // Layout restore happens below, after workspace visibility is applied

    // Save layout only on real user gestures (drag/resize end), never on
    // programmatic reflows. Saving on every 'change' created a feedback loop:
    // GridStack auto-reflows on load → 'change' fires async after the
    // _wsSwitching guard is cleared → the nudged layout gets saved → next
    // reload nudges again, making tiles drift down a row each time.
    const _saveLayoutOnGesture = () => {
        if (_wsSwitching) return;
        const layout = grid.getGridItems()
            .filter(el => el.style.display !== 'none')
            .map(el => ({
                id: el.getAttribute('gs-id'),
                x: parseInt(el.getAttribute('gs-x')) || 0,
                y: parseInt(el.getAttribute('gs-y')) || 0,
                w: parseInt(el.getAttribute('gs-w')) || 2,
                h: parseInt(el.getAttribute('gs-h')) || 2,
            }));
        localStorage.setItem(_wsLayoutKey(_currentWorkspace), JSON.stringify(layout));
    };
    grid.on('dragstop', _saveLayoutOnGesture);
    grid.on('resizestop', _saveLayoutOnGesture);

    // Restore workspace assignments before applying workspace visibility
    _restoreWsAssignments();

    // Apply active workspace (suppress saves during init transition)
    _wsSwitching = true;
    _applyWorkspaceAndRestore(_currentWorkspace);
    _wsSwitching = false;

    // Enable animation only now, so the initial load/restore never animates
    // (which is what made the tiles appear to shift on every refresh).
    if (grid.setAnimation) grid.setAnimation(true);
}

function resetLayout() {
    if (!confirm('Reset layout to defaults? This will remove all added skill tiles, custom positions, named layouts, and workspace assignments.')) return;
    // Remove every dashboard layout key (default + named) and the layout registry.
    _layouts.forEach(l => {
        const key = (l.id === 'default') ? LAYOUT_KEY_PREFIX + 'dashboard'
                                         : LAYOUT_KEY_PREFIX + 'dashboard__' + l.id;
        localStorage.removeItem(key);
    });
    localStorage.removeItem(LAYOUTS_KEY);
    localStorage.removeItem(ACTIVE_LAYOUT_KEY);
    localStorage.removeItem(_wsLayoutKey('dashboard'));
    localStorage.removeItem(_wsLayoutKey('skills'));
    localStorage.removeItem(ADDED_SKILLS_KEY);
    localStorage.removeItem(REMOVED_TILES_KEY);
    localStorage.removeItem(SCRATCHPAD_ADDED_KEY);
    localStorage.removeItem(WS_ASSIGN_KEY);
    localStorage.removeItem(WS_KEY);
    // Clean up old single-layout key if present
    localStorage.removeItem('daily-hub-layout-v5');
    location.reload();
}

// ═══ Privacy Mode ═══════════════════════════════════════════════════════
// Hides sensitive tile content for screen sharing. Non-destructive: it only
// overlays each sensitive tile with a placeholder; no data or layout changes.
const PRIVACY_KEY = 'daily-hub-privacy';
const PRIVACY_TILES = {
    outlook: 'Outlook', teams: 'Teams', files: 'Recent Files', today: 'Today', people: 'People'
};
function isPrivacyOn() { return localStorage.getItem(PRIVACY_KEY) === '1'; }
function togglePrivacy() { setPrivacy(!isPrivacyOn()); }
function setPrivacy(on) {
    localStorage.setItem(PRIVACY_KEY, on ? '1' : '0');
    applyPrivacy();
    if (typeof showToast === 'function') showToast(on ? '🔒 Privacy Mode on' : '🔓 Privacy Mode off');
}
function applyPrivacy() {
    const on = isPrivacyOn();
    const btn = document.getElementById('privacy-btn');
    if (btn) {
        btn.textContent = on ? '🔒 Privacy On' : '🔓 Privacy';
        btn.classList.toggle('privacy-active', on);
    }
    document.querySelectorAll('.tile[data-agent]').forEach(tile => {
        const agent = tile.getAttribute('data-agent');
        const label = PRIVACY_TILES[agent];
        if (!label) return;
        let overlay = tile.querySelector(':scope > .privacy-overlay');
        if (on) {
            if (!overlay) {
                overlay = document.createElement('div');
                overlay.className = 'privacy-overlay';
                overlay.innerHTML = `<div class="privacy-msg">🔒 ${label} hidden in Privacy Mode</div>`;
                tile.appendChild(overlay);
            }
        } else if (overlay) {
            overlay.remove();
        }
    });
}

// ═══ Named dashboard layouts ════════════════════════════════════════════
function _layoutName(id) {
    const l = _layouts.find(x => x.id === id);
    return l ? l.name : 'Default';
}
function _renderLayoutControls() {
    const nameEl = document.getElementById('layout-name');
    if (nameEl) nameEl.textContent = _layoutName(_activeLayout);
    const menu = document.getElementById('layout-menu');
    if (!menu) return;
    const items = _layouts.map(l => `
        <div class="layout-menu-item ${l.id === _activeLayout ? 'active' : ''}" onclick="switchLayout('${escAttr(l.id)}')">
            <span>${escHtml(l.name)}</span>
        </div>`).join('');
    menu.innerHTML = items + `
        <div class="layout-menu-sep"></div>
        <div class="layout-menu-item layout-menu-action" onclick="renameLayout()">✏️ Rename current</div>
        <div class="layout-menu-item layout-menu-action" onclick="resetCurrentLayout()">⟲ Reset current</div>
        <div class="layout-menu-item layout-menu-action" onclick="deleteLayout()" style="${_activeLayout === 'default' ? 'opacity:0.4;pointer-events:none' : 'color:#f87171'}">🗑️ Delete current</div>`;
}
function toggleLayoutMenu() {
    const menu = document.getElementById('layout-menu');
    if (!menu) return;
    if (menu.classList.contains('hidden')) { _renderLayoutControls(); menu.classList.remove('hidden'); }
    else menu.classList.add('hidden');
}
function _reapplyDashboard() {
    if (_currentWorkspace !== 'dashboard') return;
    _wsSwitching = true;
    _applyWorkspaceAndRestore('dashboard');
    _wsSwitching = false;
    applyPrivacy();
}
function switchLayout(id) {
    document.getElementById('layout-menu')?.classList.add('hidden');
    if (id === _activeLayout) return;
    if (_currentWorkspace === 'dashboard') _saveCurrentWsLayout();
    _activeLayout = id;
    localStorage.setItem(ACTIVE_LAYOUT_KEY, id);
    _renderLayoutControls();
    if (_currentWorkspace !== 'dashboard') { switchWorkspace('dashboard'); }
    else { _reapplyDashboard(); }
}
function newLayout() {
    const name = (prompt('Name for the new layout:', 'Layout ' + (_layouts.length)) || '').trim();
    if (!name) return;
    if (_currentWorkspace === 'dashboard') _saveCurrentWsLayout();
    const curArrangement = localStorage.getItem(_wsLayoutKey('dashboard'));
    const id = 'L' + Date.now().toString(36);
    _layouts.push({ id, name });
    _saveLayouts();
    _activeLayout = id;
    localStorage.setItem(ACTIVE_LAYOUT_KEY, id);
    // Seed the new layout with the current arrangement so it starts identical.
    if (curArrangement) localStorage.setItem(_wsLayoutKey('dashboard'), curArrangement);
    _renderLayoutControls();
    if (_currentWorkspace !== 'dashboard') switchWorkspace('dashboard');
    else _reapplyDashboard();
    if (typeof showToast === 'function') showToast(`Created layout “${name}”`);
}
function renameLayout() {
    document.getElementById('layout-menu')?.classList.add('hidden');
    const l = _layouts.find(x => x.id === _activeLayout);
    if (!l) return;
    const name = (prompt('Rename layout:', l.name) || '').trim();
    if (!name) return;
    l.name = name;
    _saveLayouts();
    _renderLayoutControls();
}
function deleteLayout() {
    document.getElementById('layout-menu')?.classList.add('hidden');
    if (_activeLayout === 'default') return;
    if (!confirm(`Delete layout “${_layoutName(_activeLayout)}”? Its saved tile arrangement will be removed.`)) return;
    localStorage.removeItem(_wsLayoutKey('dashboard'));
    _layouts = _layouts.filter(l => l.id !== _activeLayout);
    _saveLayouts();
    _activeLayout = 'default';
    localStorage.setItem(ACTIVE_LAYOUT_KEY, 'default');
    _renderLayoutControls();
    _reapplyDashboard();
    if (typeof showToast === 'function') showToast('Layout deleted');
}
function resetCurrentLayout() {
    document.getElementById('layout-menu')?.classList.add('hidden');
    if (!confirm(`Reset layout “${_layoutName(_activeLayout)}” to default tile positions?`)) return;
    localStorage.removeItem(_wsLayoutKey('dashboard'));
    _reapplyDashboard();
    if (typeof showToast === 'function') showToast('Layout reset');
}

// ═══ Trust view ═════════════════════════════════════════════════════════
function showTrustView() {
    const grid = document.getElementById('tile-grid');
    const tv = document.getElementById('trust-view');
    if (grid) grid.style.display = 'none';
    if (tv) tv.classList.remove('hidden');
    document.querySelectorAll('.ws-btn').forEach(b => b.classList.remove('ws-active'));
    document.getElementById('trust-nav-btn')?.classList.add('ws-active');
    loadTrustData();
}
function _closeTrust() {
    const tv = document.getElementById('trust-view');
    if (tv && !tv.classList.contains('hidden')) {
        tv.classList.add('hidden');
        const grid = document.getElementById('tile-grid');
        if (grid) grid.style.display = '';
        document.getElementById('trust-nav-btn')?.classList.remove('ws-active');
        // Restore the active workspace button highlight.
        document.querySelectorAll('.ws-btn').forEach(b => {
            b.classList.toggle('ws-active', b.dataset.ws === _currentWorkspace);
        });
    }
}
async function loadTrustData() {
    const invEl = document.getElementById('trust-inventory');
    const filesEl = document.getElementById('trust-files');
    try {
        const resp = await fetch('/api/trust/inventory');
        const data = await resp.json();
        const rootEl = document.getElementById('trust-root');
        if (rootEl && data.root) rootEl.textContent = '· ' + data.root;

        invEl.innerHTML = `<table class="trust-table">
            <thead><tr><th>Area</th><th>Displays</th><th>Stores locally</th><th>Sends to AI</th><th>Sensitivity</th></tr></thead>
            <tbody>${data.inventory.map(r => `
                <tr>
                    <td style="font-weight:600">${escHtml(r.area)}</td>
                    <td>${escHtml(r.displays)}</td>
                    <td>${escHtml(r.stores)}</td>
                    <td>${escHtml(r.sends_to_ai)}</td>
                    <td><span class="trust-badge sev-${escAttr(r.sensitivity)}">${escHtml(r.sensitivity)}</span></td>
                </tr>`).join('')}</tbody>
        </table>`;

        const rows = data.files.map(f => {
            const meta = f.exists ? `${f.size_human} · ${f.item_count} item${f.item_count === 1 ? '' : 's'}` : 'not created yet';
            const clearBtn = (f.clearable === 'none' || !f.exists)
                ? `<button class="trust-clear-btn" disabled>—</button>`
                : `<button class="trust-clear-btn ${f.clearable === 'data' ? 'danger' : ''}" onclick="clearTrust('${escAttr(f.name)}')" title="${f.clearable === 'data' ? 'Removes data you added' : 'Safe — rebuilds automatically'}">Clear</button>`;
            return `<div class="trust-file-row">
                <div class="trust-file-main">
                    <div class="trust-file-name">${escHtml(f.label)} <span style="font-weight:400;color:var(--text-faint);font-size:0.72rem">${escHtml(f.name)}</span></div>
                    <div class="trust-file-desc">${escHtml(f.description)}</div>
                </div>
                <span class="trust-badge sev-${escAttr(f.sensitivity)}">${escHtml(f.sensitivity)}</span>
                <span class="trust-file-meta">${escHtml(meta)}</span>
                ${clearBtn}
            </div>`;
        }).join('');
        filesEl.innerHTML = rows || '<p class="tile-placeholder">No local files.</p>';
    } catch (e) {
        invEl.innerHTML = `<p style="color:#f87171">Failed to load: ${escHtml(e.message)}</p>`;
        filesEl.innerHTML = '';
    }
}
async function clearTrust(name) {
    const isAll = name === 'all_caches';
    const msg = isAll ? 'Clear all rebuildable caches now?' : `Clear “${name}”?`;
    if (!confirm(msg)) return;
    try {
        const resp = await fetch('/api/trust/clear', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name })
        });
        const data = await resp.json();
        if (data.ok) {
            if (typeof showToast === 'function') showToast(`Cleared ${data.cleared.length} file${data.cleared.length === 1 ? '' : 's'}`);
            loadTrustData();
        } else {
            if (typeof showToast === 'function') showToast(data.error || 'Nothing cleared');
        }
    } catch (e) {
        if (typeof showToast === 'function') showToast('Clear failed: ' + e.message);
    }
}

async function addAgent() {
    const modal = document.getElementById('add-agent-modal');
    const listEl = document.getElementById('add-agent-list');
    const searchEl = document.getElementById('add-agent-search');
    searchEl.value = '';
    listEl.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading skills...</p>';
    modal.classList.remove('hidden');

    try {
        const resp = await fetch('/api/skills/list');
        const data = await resp.json();
        window._availableSkills = data.skills;
        _renderSkillList(data.skills);
        searchEl.focus();
    } catch (e) {
        listEl.innerHTML = `<p style="color:#f87171;padding:16px">Error loading skills: ${e.message}</p>`;
    }
}

// Map of hardcoded tile IDs to friendly names
const HARDCODED_TILES = {
    'outlook': 'Outlook Inbox',
    'teams': 'Teams',
    'today': 'Today',
    'files': 'Recent Files',
    'people': '👥 People'
};

function _renderSkillList(skills) {
    const listEl = document.getElementById('add-agent-list');
    const removedTiles = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
    const query = (document.getElementById('add-agent-search').value || '').toLowerCase();

    // Built-in addable tiles (not skills). Offer Scratchpad if not already added.
    let builtinHtml = '';
    const scratchpadOnGrid = !!document.querySelector('[gs-id="scratchpad"]');
    const scratchpadMatches = !query || 'scratchpad notes note'.includes(query);
    if (!scratchpadOnGrid && scratchpadMatches) {
        builtinHtml = `
        <div class="mail-item" style="cursor:pointer;padding:10px 12px" onclick="addScratchpadTile()">
            <div style="font-weight:600;font-size:0.9rem;color:#818cf8">📝 Scratchpad</div>
            <div style="font-size:0.75rem;color:#888;margin-top:2px">A quick note pad for meetings — add numbered notes, click to edit.</div>
        </div>`;
    }

    // Build removed-tile entries that match the search filter
    const removedHtml = removedTiles
        .filter(id => !query || (HARDCODED_TILES[id] || id).toLowerCase().includes(query))
        .map(id => `
        <div class="mail-item" style="cursor:pointer;padding:10px 12px" onclick="restoreHardcodedTile('${escAttr(id)}')">
            <div style="font-weight:600;font-size:0.9rem;color:#60a5fa">${escHtml(HARDCODED_TILES[id] || id)}</div>
            <div style="font-size:0.75rem;color:#888;margin-top:2px">Restore removed tile</div>
        </div>
    `).join('');

    const skillsHtml = skills.map(s => `
        <div class="mail-item" style="cursor:pointer;padding:10px 12px" onclick="addSkillTile('${escAttr(s.name)}', '${escAttr(s.description)}')">
            <div style="font-weight:600;font-size:0.9rem;color:#e0e0e0">${escHtml(s.name)}</div>
            ${s.description ? `<div style="font-size:0.75rem;color:#888;margin-top:2px">${escHtml(s.description)}</div>` : ''}
        </div>
    `).join('');

    const combined = builtinHtml + removedHtml + skillsHtml;
    listEl.innerHTML = combined || '<p class="tile-placeholder">No skills found</p>';
}

function restoreHardcodedTile(id) {
    // Remove from the removed list
    const removed = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
    const updated = removed.filter(r => r !== id);
    localStorage.setItem(REMOVED_TILES_KEY, JSON.stringify(updated));
    // Close modal and reload to restore the hardcoded HTML tile
    document.getElementById('add-agent-modal').classList.add('hidden');
    showToast(`Restoring ${HARDCODED_TILES[id] || id}...`);
    location.reload();
}

function filterSkillList() {
    const query = (document.getElementById('add-agent-search').value || '').toLowerCase();
    if (!window._availableSkills) return;
    const filtered = query
        ? window._availableSkills.filter(s => s.name.toLowerCase().includes(query) || (s.description || '').toLowerCase().includes(query))
        : window._availableSkills;
    _renderSkillList(filtered);
}

function addSkillTile(skillName, description) {
    closeModal('add-agent-modal');
    const grid = document.querySelector('.grid-stack');
    const gsInstance = grid.gridstack;

    // Check if tile already exists
    const existing = document.querySelector(`[gs-id="skill-${skillName}"]`);
    if (existing) {
        showToast(`${skillName} tile already exists`);
        return;
    }

    // Per-skill tile customizations
    const skillOverrides = {
        'customer-meeting-prep': {
            title: 'Customer Meeting Prep',
            description: 'Help prepare for your upcoming customer meetings.',
            placeholder: 'Enter customer tenant ID or customer name',
            launchLabel: '🚀 Launch Prep',
            iconStyle: 'background:rgba(59,130,246,0.15);color:#60a5fa',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M17 20h5v-2a3 3 0 00-5.356-1.857M17 20H7m10 0v-2c0-.656-.126-1.283-.356-1.857M7 20H2v-2a3 3 0 015.356-1.857M7 20v-2c0-.656.126-1.283.356-1.857m0 0a5.002 5.002 0 019.288 0M15 7a3 3 0 11-6 0 3 3 0 016 0z"/>',
        },
        'blog-reviewer': {
            title: 'Blog Reviewer',
            description: 'Review and improve blog posts before publishing.',
            placeholder: 'Paste file path (e.g., C:\\Blogs\\post.md)',
            launchLabel: '🚀 Launch Review',
            iconStyle: 'background:rgba(34,197,94,0.15);color:#4ade80',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z"/>',
        },
        'blog-from-transcript': {
            title: 'Blog from Transcript',
            description: 'Write a blog post from a transcript or video script.',
            placeholder: 'Paste transcript file path (e.g., C:\\Transcripts\\talk.md)',
            launchLabel: '🚀 Launch Blog',
            iconStyle: 'background:rgba(251,146,60,0.15);color:#fb923c',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M15.232 5.232l3.536 3.536m-2.036-5.036a2.5 2.5 0 113.536 3.536L6.5 21.036H3v-3.572L16.732 3.732z"/>',
        },
        'insight-report-reviewer': {
            title: 'Insight Report Reviewer',
            description: 'Review and improve Insight Reports before distribution.',
            placeholder: 'Paste file path (e.g., C:\\Reports\\IR.docx)',
            launchLabel: '🚀 Launch Review',
            iconStyle: 'background:rgba(99,102,241,0.15);color:#818cf8',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>',
        },
        'deck-reviewer': {
            title: 'Deck Reviewer',
            description: 'Review PowerPoint presentations before sharing.',
            placeholder: 'Paste file path (e.g., C:\\Decks\\presentation.pptx)',
            launchLabel: '🚀 Launch Review',
            iconStyle: 'background:rgba(234,179,8,0.15);color:#facc15',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M7 21h10a2 2 0 002-2V9.414a1 1 0 00-.293-.707l-5.414-5.414A1 1 0 0012.586 3H7a2 2 0 00-2 2v14a2 2 0 002 2z"/>',
        },
        'community-qa-responder': {
            title: 'Community Q&A Responder',
            description: 'Review and respond to unanswered community comments.',
            placeholder: 'Paste Tech Community or Learn page URL',
            launchLabel: '🚀 Launch Review',
        },
        'office-hours-analyzer': {
            title: 'Office Hours Analyzer',
            description: 'Analyze recurring topics from Office Hours or AMA events.',
            placeholder: 'Paste event listing URL',
            launchLabel: '🚀 Analyze',
        },
        'intune-blog-monitor': {
            title: 'Intune Blog Monitor',
            description: 'Check for new Intune and Windows IT Pro blog posts.',
            launchLabel: '🚀 Check Blogs',
        },
        'mbr-generator': {
            title: 'MBR Generator',
            description: 'Generate a Monthly Business Review from Outlook, Teams, and session history.',
            placeholder: 'Enter timeframe (e.g., June 2026, May 15–June 15)',
            launchLabel: '🚀 Generate MBR',
            inputAsContext: true,
            iconStyle: 'background:rgba(16,185,129,0.15);color:#34d399',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 17v-2m3 2v-4m3 4v-6m2 10H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/>',
        },
        'intune-cxe-request-analyzer': {
            title: 'Intune CxE Request Analyzer',
            description: 'Triage the Intune CxE customer request queue in Dynamics 365 CRM.',
            placeholder: 'Scope (optional): region or customer, e.g. EMEA, all, Yale',
            launchLabel: '🚀 Triage Requests',
            inputAsContext: true,
            iconStyle: 'background:rgba(6,182,212,0.15);color:#22d3ee',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M3 4a1 1 0 011-1h16a1 1 0 011 1v2a1 1 0 01-.293.707L15 12.414V19a1 1 0 01-.293.707l-2 2A1 1 0 0111 21v-8.586L3.293 6.707A1 1 0 013 6V4z"/>',
        },
        'intune-release-deck': {
            title: 'Intune Release Deck',
            description: 'Build a public-facing PowerPoint deck for an Intune service release from an ADO sprint query.',
            placeholder: 'Sprint / release number (optional, e.g. 2605)',
            launchLabel: '🚀 Build Deck',
            inputAsContext: true,
            iconStyle: 'background:rgba(168,85,247,0.15);color:#c084fc',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 11H5m14 0a2 2 0 012 2v6a2 2 0 01-2 2H5a2 2 0 01-2-2v-6a2 2 0 012-2m14 0V9a2 2 0 00-2-2M5 11V9a2 2 0 012-2m0 0V5a2 2 0 012-2h6a2 2 0 012 2v2M7 7h10"/>',
        },
        'meeting-to-fr': {
            description: 'Extract Feature Requests from a meeting transcript.',
            placeholder: 'Paste transcript file path (C:\\Meetings\\Transcript.docx)',
            launchLabel: '🚀 Extract FRs',
            iconStyle: 'background:rgba(251,146,60,0.15);color:#fb923c',
            iconSvg: '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 5H7a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2V7a2 2 0 00-2-2h-2M9 5a2 2 0 002 2h2a2 2 0 002-2M9 5a2 2 0 012-2h2a2 2 0 012 2m-3 7h3m-3 4h3m-6-4h.01M9 16h.01"/>',
        },
    };
    const ov = skillOverrides[skillName] || {};
    // Fallback: convert kebab-case to Title Case
    const tileTitle = ov.title || skillName.split('-').map(w => w.charAt(0).toUpperCase() + w.slice(1)).join(' ');
    const tilePlaceholder = ov.placeholder || 'Paste file path (optional)';
    const tileLaunchLabel = ov.launchLabel || '🚀 Launch';
    const tileIconStyle = ov.iconStyle || 'background:rgba(147,51,234,0.15);color:#c084fc';
    const tileIconSvg = ov.iconSvg || '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M13 10V3L4 14h7v7l9-11h-7z"/>';
    const inputAsContext = ov.inputAsContext || false;

    // Build launch onclick: send input as context (for timeframe-style inputs) or file_path
    const launchOnclick = inputAsContext
        ? `launchSkill('${escAttr(skillName)}', '', document.getElementById('skill-path-${escAttr(skillName)}').value)`
        : `launchSkill('${escAttr(skillName)}', document.getElementById('skill-path-${escAttr(skillName)}').value)`;

    const tileHtml = `
        <div class="grid-stack-item-content tile" data-agent="skill-${skillName}">
            <div class="tile-header drag-handle">
                <div class="tile-title">
                    <span class="tile-icon" style="${tileIconStyle}">
                        <svg class="w-4 h-4" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                            ${tileIconSvg}
                        </svg>
                    </span>
                    <h2>${escHtml(tileTitle)}</h2>
                </div>
                <div class="flex gap-2">
                    <button onclick="refreshSkillTile('${escAttr(skillName)}')" class="btn-sm">↻</button>
                </div>
            </div>
            <div class="tile-content" style="padding:16px;display:flex;flex-direction:column;gap:12px">
                <p style="color:#888;font-size:0.8rem">${escHtml(ov.description || description || skillName)}</p>
                <input type="text" id="skill-path-${skillName}" placeholder="${escAttr(tilePlaceholder)}" class="modal-input" style="margin:0">
                <div style="display:flex;gap:8px">
                    <button onclick="${launchOnclick}" class="btn-sm btn-primary" style="flex:1">${tileLaunchLabel}</button>
                    <button onclick="launchSkill('${escAttr(skillName)}')" class="btn-sm" style="flex:1">💬 Open Skill</button>
                </div>
            </div>
        </div>
    `;

    gsInstance.addWidget({
        id: `skill-${skillName}`,
        w: 2,
        h: 2,
        content: tileHtml,
        minW: 2,
        minH: 2,
    });

    // Tag the new tile with the skills workspace
    const newEl = document.querySelector(`[gs-id="skill-${skillName}"]`);
    if (newEl) newEl.dataset.workspace = 'dashboard,skills';

    showToast(`Added ${tileTitle} tile`);
    addCloseButtons();

    // Persist added skill tile
    const addedSkills = JSON.parse(localStorage.getItem(ADDED_SKILLS_KEY) || '[]');
    if (!addedSkills.find(s => s.name === skillName)) {
        addedSkills.push({ name: skillName, description: description || '' });
        localStorage.setItem(ADDED_SKILLS_KEY, JSON.stringify(addedSkills));
    }
}

function clearSkillTileInput(skillName) {
    const inputField = document.getElementById(`skill-path-${skillName}`);
    if (inputField) inputField.value = '';
    return Boolean(inputField);
}

function refreshSkillTile(skillName) {
    // Clear the input field for the skill
    if (clearSkillTileInput(skillName)) {
        showToast(`Tile refreshed`);
    }
}

// ─── Scratchpad Tile ──────────────────────────────────────
// A lightweight, addable note pad for jotting quick notes during meetings.
// Notes persist client-side in localStorage; each note opens in an editable
// pop-up. This is an addable tile (offered in the Add Tile modal), not a
// default tile.
const SCRATCHPAD_NOTES_KEY = 'daily-hub-scratchpad-notes';
const SCRATCHPAD_ADDED_KEY = 'daily-hub-scratchpad-added';

function _loadScratchpadNotes() {
    try { return JSON.parse(localStorage.getItem(SCRATCHPAD_NOTES_KEY) || '[]'); }
    catch { return []; }
}

function _saveScratchpadNotes(notes) {
    localStorage.setItem(SCRATCHPAD_NOTES_KEY, JSON.stringify(notes));
}

function addScratchpadTile(isRestore) {
    closeModal('add-agent-modal');
    const gridEl = document.querySelector('.grid-stack');
    const gsInstance = gridEl.gridstack;

    if (document.querySelector('[gs-id="scratchpad"]')) {
        if (!isRestore) showToast('Scratchpad already added');
        return;
    }

    const tileHtml = `
        <div class="grid-stack-item-content tile" data-agent="scratchpad">
            <div class="tile-header drag-handle">
                <div class="tile-title">
                    <span class="tile-icon" style="background:rgba(129,140,248,0.15);color:#818cf8">📝</span>
                    <h2>Scratchpad</h2>
                </div>
                <div class="flex gap-2">
                    <button onclick="addScratchpadNote()" class="btn-sm" title="Add a note">＋ Add</button>
                </div>
            </div>
            <div id="scratchpad-list" class="tile-content" style="overflow-y:auto;padding:8px 12px"></div>
        </div>
    `;

    gsInstance.addWidget({
        id: 'scratchpad',
        w: 2,
        h: 3,
        content: tileHtml,
        minW: 2,
        minH: 2,
    });

    // Show in both workspaces, like skill tiles
    const newEl = document.querySelector('[gs-id="scratchpad"]');
    if (newEl) newEl.dataset.workspace = 'dashboard,skills';

    localStorage.setItem(SCRATCHPAD_ADDED_KEY, '1');
    renderScratchpadNotes();
    addCloseButtons();

    if (!isRestore) showToast('Added Scratchpad tile');
}

function renderScratchpadNotes() {
    const list = document.getElementById('scratchpad-list');
    if (!list) return;
    const notes = _loadScratchpadNotes();
    if (!notes.length) {
        list.innerHTML = '<p class="tile-placeholder">No notes yet — click ＋ Add to jot something down</p>';
        return;
    }
    list.innerHTML = notes.map((n, i) => {
        const firstLine = (n.text || '').split('\n').find(l => l.trim()) || '';
        const preview = firstLine.trim() || '(empty note)';
        return `
        <div class="mail-item" style="cursor:pointer;padding:8px 10px;display:flex;gap:8px;align-items:flex-start" onclick="openScratchpadNote('${escAttr(n.id)}')">
            <span style="color:#818cf8;font-weight:600;flex-shrink:0">${i + 1}.</span>
            <span style="flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:#e0e0e0">${escHtml(preview)}</span>
            <button onclick="event.stopPropagation();deleteScratchpadNoteById('${escAttr(n.id)}')" class="btn-sm" title="Delete note" style="flex-shrink:0;color:#f87171;padding:0 6px;line-height:1.4">✕</button>
        </div>`;
    }).join('');
}

function deleteScratchpadNoteById(id) {
    if (!confirm('Delete this note?')) return;
    const notes = _loadScratchpadNotes().filter(n => n.id !== id);
    _saveScratchpadNotes(notes);
    renderScratchpadNotes();
    showToast('Note deleted');
}

function addScratchpadNote() {
    const notes = _loadScratchpadNotes();
    const id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
    const now = new Date().toISOString();
    notes.push({ id, text: '', created: now, updated: now });
    _saveScratchpadNotes(notes);
    renderScratchpadNotes();
    openScratchpadNote(id);
}

function openScratchpadNote(id) {
    const notes = _loadScratchpadNotes();
    const idx = notes.findIndex(n => n.id === id);
    if (idx === -1) return;
    window._scratchpadEditingId = id;
    document.getElementById('scratchpad-edit-title').textContent = `📝 Note ${idx + 1}`;
    const body = document.getElementById('scratchpad-edit-body');
    body.value = notes[idx].text || '';
    document.getElementById('scratchpad-edit-modal').classList.remove('hidden');
    setTimeout(() => body.focus(), 0);
}

function updateScratchpadNoteLive() {
    const id = window._scratchpadEditingId;
    if (!id) return;
    const notes = _loadScratchpadNotes();
    const note = notes.find(n => n.id === id);
    if (!note) return;
    note.text = document.getElementById('scratchpad-edit-body').value;
    note.updated = new Date().toISOString();
    _saveScratchpadNotes(notes);
}

function saveScratchpadNote() {
    updateScratchpadNoteLive();
    closeScratchpadEdit();
    showToast('Note saved');
}

function deleteScratchpadNote() {
    const id = window._scratchpadEditingId;
    if (!id) { closeScratchpadEdit(); return; }
    if (!confirm('Delete this note?')) return;
    const notes = _loadScratchpadNotes().filter(n => n.id !== id);
    _saveScratchpadNotes(notes);
    closeScratchpadEdit();
    showToast('Note deleted');
}

function closeScratchpadEdit() {
    renderScratchpadNotes();
    closeModal('scratchpad-edit-modal');
    window._scratchpadEditingId = null;
}


// ─── Tile Close Buttons ───────────────────────────────────
function addCloseButtons() {
    document.querySelectorAll('.tile-header').forEach(header => {
        if (header.querySelector('.tile-close')) return;
        const gridItem = header.closest('.grid-stack-item');
        if (!gridItem) return;

        // Workspace assign button — skip the People tile: it's a dedicated tab
        // (its own workspace), so it must not be reassignable to Dashboard/Skills.
        if (gridItem.getAttribute('gs-id') !== 'people') {
            const wsBtn = document.createElement('button');
            wsBtn.className = 'tile-ws-btn';
            wsBtn.innerHTML = '⊞';
            wsBtn.title = 'Assign to workspace';
            wsBtn.onclick = (e) => {
                e.stopPropagation();
                _showWsDropdown(gridItem, wsBtn);
            };
            header.appendChild(wsBtn);
        }

        // Minimize button
        const minBtn = document.createElement('button');
        minBtn.className = 'tile-minimize';
        minBtn.innerHTML = '−';
        minBtn.title = 'Minimize tile';
        minBtn.onclick = (e) => {
            e.stopPropagation();
            toggleMinimize(gridItem);
        };
        header.appendChild(minBtn);

        // Close button
        const btn = document.createElement('button');
        btn.className = 'tile-close';
        btn.innerHTML = '✕';
        btn.title = 'Remove tile';
        btn.onclick = (e) => {
            e.stopPropagation();
            const id = gridItem.getAttribute('gs-id');
            const name = header.querySelector('h2')?.textContent || id;
            if (confirm(`Remove "${name}" tile?`)) {
                grid.removeWidget(gridItem);
                // Save updated layout for current workspace
                _saveCurrentWsLayout();

                // If it's a dynamically added skill tile, remove from added list
                if (id && id.startsWith('skill-')) {
                    const skillName = id.replace('skill-', '');
                    const addedSkills = JSON.parse(localStorage.getItem(ADDED_SKILLS_KEY) || '[]');
                    const filtered = addedSkills.filter(s => s.name !== skillName);
                    localStorage.setItem(ADDED_SKILLS_KEY, JSON.stringify(filtered));
                } else if (id === 'scratchpad') {
                    // Addable Scratchpad tile — clear its added flag so it won't restore.
                    // Notes themselves are kept in localStorage in case it's re-added.
                    localStorage.removeItem(SCRATCHPAD_ADDED_KEY);
                } else if (id) {
                    // It's a hardcoded tile — track its removal
                    const removed = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
                    if (!removed.includes(id)) {
                        removed.push(id);
                        localStorage.setItem(REMOVED_TILES_KEY, JSON.stringify(removed));
                    }
                }

                showToast(`Removed ${name}`);
            }
        };
        header.appendChild(btn);
    });
}

const MINIMIZED_KEY = 'daily-hub-minimized';

function toggleMinimize(gridItem) {
    const tile = gridItem.querySelector('.tile');
    const id = gridItem.getAttribute('gs-id');
    const minBtn = tile.querySelector('.tile-minimize');
    const isMinimized = tile.classList.toggle('minimized');

    if (isMinimized) {
        gridItem.dataset.prevH = gridItem.getAttribute('gs-h');
        grid.update(gridItem, { h: 1, minH: 1 });
        minBtn.innerHTML = '+';
        minBtn.title = 'Expand tile';
    } else {
        const prevH = parseInt(gridItem.dataset.prevH) || 2;
        grid.update(gridItem, { h: prevH, minH: 2 });
        minBtn.innerHTML = '−';
        minBtn.title = 'Minimize tile';
    }

    // Persist minimized state
    const minimized = JSON.parse(localStorage.getItem(MINIMIZED_KEY) || '[]');
    if (isMinimized) {
        if (!minimized.includes(id)) minimized.push(id);
    } else {
        const idx = minimized.indexOf(id);
        if (idx !== -1) minimized.splice(idx, 1);
    }
    localStorage.setItem(MINIMIZED_KEY, JSON.stringify(minimized));
}

function restoreMinimizedState() {
    const minimized = JSON.parse(localStorage.getItem(MINIMIZED_KEY) || '[]');
    minimized.forEach(id => {
        const gridItem = document.querySelector(`.grid-stack-item[gs-id="${id}"]`);
        if (gridItem) toggleMinimize(gridItem);
    });
}

// ─── Theme System ─────────────────────────────────────────
const THEMES = [
    { id: 'dark',       label: '🌙 Dark',       swatch: '#2d2d2d' },
    { id: 'light',      label: '☀️ Light',      swatch: '#f0f2f5' },
    { id: 'purple',     label: '💜 Purple',     swatch: '#7c3aed' },
    { id: 'green',      label: '💚 Green',      swatch: '#059669' },
    { id: 'orange',     label: '🧡 Orange',     swatch: '#d97706' },
    { id: 'teal',       label: '🩵 Teal',       swatch: '#14b8d2' },
    { id: 'berry',      label: '🫐 Berry',      swatch: '#b02cb0' },
    { id: 'cranberry',  label: '🍒 Cranberry',  swatch: '#c42444' },
];

function setTheme(name) {
    document.body.classList.remove('theme-light', 'theme-purple', 'theme-green', 'theme-orange', 'theme-teal', 'theme-berry', 'theme-cranberry');
    let resolved = name;
    if (name === 'auto') {
        resolved = window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light';
    }
    if (resolved !== 'dark') document.body.classList.add(`theme-${resolved}`);
    localStorage.setItem('daily-hub-theme', name);
    renderThemeMenu(name);
}

function renderThemeMenu(active) {
    const menu = document.getElementById('theme-menu');
    if (!menu) return;
    const items = THEMES.map(t =>
        `<button class="theme-menu-item${active === t.id ? ' active' : ''}" onclick="setTheme('${t.id}');event.stopPropagation()">
            <span class="theme-swatch" style="background:${t.swatch}"></span>${t.label}
        </button>`
    ).join('');
    const autoActive = active === 'auto' ? ' active' : '';
    menu.innerHTML = items +
        `<div class="theme-menu-sep"></div>
         <button class="theme-menu-item${autoActive}" onclick="setTheme('auto');event.stopPropagation()">
            <span class="theme-swatch" style="background:linear-gradient(135deg,#2d2d2d 50%,#f0f2f5 50%)"></span>🖥️ System
         </button>`;
}

function toggleThemeMenu() {
    const menu = document.getElementById('theme-menu');
    menu.classList.toggle('hidden');
    if (!menu.classList.contains('hidden')) {
        const active = localStorage.getItem('daily-hub-theme') || 'dark';
        renderThemeMenu(active);
        // Close on outside click
        setTimeout(() => document.addEventListener('click', _closeThemeMenu, { once: true }), 0);
    }
}
function _closeThemeMenu(e) {
    const menu = document.getElementById('theme-menu');
    if (menu && !menu.contains(e.target)) menu.classList.add('hidden');
    else if (menu && !menu.classList.contains('hidden')) {
        setTimeout(() => document.addEventListener('click', _closeThemeMenu, { once: true }), 0);
    }
}

function initTheme() {
    const saved = localStorage.getItem('daily-hub-theme') || 'dark';
    // Migrate legacy 'light' value (old body.light class) — works as-is since 'light' is still a valid theme id
    setTheme(saved);
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => {
        if (localStorage.getItem('daily-hub-theme') === 'auto') setTheme('auto');
    });
}

// ─── Init ─────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
    // Clear old layout keys
    localStorage.removeItem('daily-hub-layout');
    localStorage.removeItem('daily-hub-layout-v2');
    localStorage.removeItem('daily-hub-layout-v3');
    localStorage.removeItem('daily-hub-layout-v4');
    initTheme();
    initGrid();
    addCloseButtons();
    restoreMinimizedState();
    // Named layouts + Privacy Mode: render controls and re-apply saved state
    // after the grid is built (tiles must exist for the privacy overlays).
    _renderLayoutControls();
    applyPrivacy();
    // Close the layout dropdown when clicking outside it.
    document.addEventListener('click', (e) => {
        const menu = document.getElementById('layout-menu');
        const sw = document.getElementById('layout-switcher');
        if (menu && !menu.classList.contains('hidden') && sw && !sw.contains(e.target)) {
            menu.classList.add('hidden');
        }
    });
    // Load tile data and open the event stream immediately — do NOT wait for
    // the sign-in indicator (/auth/status), which can be slow on a cold cache.
    // The auth check runs in parallel and only updates the toolbar indicator.
    loadAllData();
    connectSSE();
    checkAuth();
    renderShortcuts();

    // Auto-refresh when returning from sleep/lock/tab switch
    let _lastActive = Date.now();
    document.addEventListener('visibilitychange', () => {
        if (!document.hidden) {
            const away = Date.now() - _lastActive;
            if (away > 60000) { // gone for >1 min
                console.log(`[Daily Hub] Woke after ${Math.round(away/1000)}s — refreshing`);
                loadAllData();
                connectSSE(); // reconnect in case SSE dropped
            }
        }
        _lastActive = Date.now();
    });
});


// ─── Today Tile ───────────────────────────────────────────

async function refreshToday(forcePrep = false) {
    const content = document.getElementById('today-content');
    content.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading today\'s command center...</p>';
    
    try {
        const resp = await fetch(`/api/outlook/today${forcePrep ? '?force_prep=1' : ''}`);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        renderToday(data);
    } catch (e) {
        content.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">Error loading today: ${e.message}</p>`;
    }
}

// Toggle Today section visibility
function toggleTodaySection(sectionId) {
    const section = document.getElementById(sectionId);
    const icon = document.getElementById(`${sectionId}-icon`);
    if (section && icon) {
        const isHidden = section.style.display === 'none';
        section.style.display = isHidden ? 'block' : 'none';
        icon.textContent = isHidden ? '▼' : '▶';
    }
}

function renderToday(data) {
    const content = document.getElementById('today-content');
    
    // Debug logging
    console.log('[Today] Rendering data:', {
        conflicts: data.calendar_conflicts?.length || 0,
        today: data.todays_meetings?.length || 0,
        emails: data.emails_needing_action?.length || 0,
        prep: data.next_workday_prep?.length || 0,
        followups: data.yesterday_followups,
        priorities: data.top_priorities?.length || 0,
        workday: data.next_workday_name
    });
    
    // Weekend message
    if (data.is_weekend) {
        content.innerHTML = `
            <div style="display:flex;flex-direction:column;align-items:center;justify-content:center;height:100%;padding:24px;text-align:center">
                <div style="font-size:3rem;margin-bottom:12px">🌴</div>
                <div style="font-size:1.1rem;font-weight:600;color:#4ade80;margin-bottom:8px">Weekend Mode</div>
                <div style="color:#888;font-size:0.9rem">Enjoy your time off!</div>
            </div>
        `;
        return;
    }
    
    const sections = [];
    let sectionId = 0;
    
    // Helper to create collapsible section
    const makeCollapsible = (title, color, contentHtml, defaultOpen = true, highlight = false) => {
        const id = `today-section-${sectionId++}`;
        const bgStyle = highlight ? `background:rgba(74,222,128,0.1);border-left:3px solid #4ade80;` : '';
        return `
            <div class="today-section" style="margin-bottom:12px;${bgStyle}">
                <div onclick="toggleTodaySection('${id}')" style="cursor:pointer;display:flex;justify-content:space-between;align-items:center;font-weight:600;color:${color};font-size:0.9rem;padding:${highlight ? '12px' : '8px 0'};border-radius:${highlight ? '6px' : '0'}">
                    <span>${title}</span>
                    <span id="${id}-icon" style="transition:transform 0.2s">${defaultOpen ? '▼' : '▶'}</span>
                </div>
                <div id="${id}" style="display:${defaultOpen ? 'block' : 'none'};max-height:250px;overflow-y:auto;padding-top:8px">
                    ${contentHtml}
                </div>
            </div>
        `;
    };
    
    // 1. Calendar Conflicts (if any)
    if (data.calendar_conflicts && data.calendar_conflicts.length > 0) {
        const conflictHtml = data.calendar_conflicts.map(c => `
            <div style="padding:8px;background:rgba(239,68,68,0.1);border-radius:4px;margin-bottom:6px">
                <div style="font-weight:500;font-size:0.85rem">${escHtml(c.subject)}</div>
                <div style="font-size:0.75rem;color:#888;margin-top:2px">
                    ${formatMeetingTime(c.start)} → ${new Date(c.end).toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}
                </div>
            </div>
        `).join('');
        
        sections.push(`
            <div class="today-section" style="background:rgba(239,68,68,0.15);border-left:3px solid #f87171;padding:12px;border-radius:6px;margin-bottom:12px">
                <div style="font-weight:600;color:#f87171;margin-bottom:8px">⚠️ ${data.calendar_conflicts.length} Calendar Conflict${data.calendar_conflicts.length > 1 ? 's' : ''}</div>
                ${conflictHtml}
            </div>
        `);
    }
    
    // 2. Today's Schedule
    window._todayMeetings = {};
    if (data.todays_meetings && data.todays_meetings.length > 0) {
        const now = new Date();
        const meetingHtml = data.todays_meetings.map(m => {
            window._todayMeetings[m.id] = m;
            const start = new Date(m.start);
            const end = new Date(m.end);
            const isCurrent = now >= start && now <= end;
            const isNext = start > now && start - now < 60 * 60 * 1000; // within 1 hour
            
            const bgColor = isCurrent ? 'rgba(96,165,250,0.2)' : isNext ? 'rgba(250,204,21,0.2)' : 'rgba(255,255,255,0.05)';
            const label = isCurrent ? '▶ Now' : isNext ? '⏰ Soon' : '';
            // Show Join/Chat for any Teams meeting. The URLs live in the guarded
            // Body and are resolved on first click (then cached), so buttons appear
            // for Teams meetings even before their links are cached.
            const isTeamsMtg = m.isTeams || !!m.joinUrl || !!m.chatId;
            const joinBtn = isTeamsMtg
                ? `<button onclick="event.stopPropagation();joinMeeting('${m.id}')" class="btn-sm btn-primary" style="padding:2px 8px;font-size:0.7rem;flex-shrink:0" title="Join Teams meeting">▶ Join</button>`
                : '';
            const chatBtn = isTeamsMtg
                ? `<button onclick="event.stopPropagation();openMeetingChat('${m.id}')" class="btn-sm" style="padding:2px 8px;font-size:0.7rem;flex-shrink:0" title="Open Teams meeting chat">💬 Chat</button>`
                : '';
            
            return `
                <div onclick="openMeetingDetail('${m.id}')" style="padding:8px;background:${bgColor};border-radius:4px;margin-bottom:6px;cursor:pointer" title="Click to view details">
                    <div style="display:flex;justify-content:space-between;align-items:start;gap:8px">
                        <div style="font-weight:500;font-size:0.85rem">${escHtml(m.subject)}${label ? ` <span style="color:#60a5fa;font-size:0.7rem">${label}</span>` : ''}</div>
                        <div style="display:flex;gap:4px;flex-shrink:0">${joinBtn}${chatBtn}</div>
                    </div>
                    <div style="font-size:0.75rem;color:#888;margin-top:2px">
                        ${start.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })} → ${end.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}
                        ${m.location ? ` · 📍 ${escHtml(m.location)}` : ''}
                    </div>
                </div>
            `;
        }).join('');
        
        sections.push(makeCollapsible(`📅 Today's Schedule (${data.todays_meetings.length})`, '#60a5fa', meetingHtml));
    } else {
        sections.push(makeCollapsible('📅 Today\'s Schedule', '#60a5fa', '<div style="font-size:0.8rem;color:#888;padding:8px">No meetings scheduled today</div>'));
    }
    
    // 2b. Tasks (Microsoft To Do / Outlook Tasks)
    sections.push(makeCollapsible(`✅ Tasks (${data.tasks?.length || 0})`, '#34d399', renderTasksInner(data.tasks || [])));
    
    // 3. Emails Requiring Action
    if (data.emails_needing_action && data.emails_needing_action.length > 0) {
        const emailHtml = data.emails_needing_action.slice(0, 5).map(e => {
            const fromName = e.from?.emailAddress?.name || e.from?.emailAddress?.address || 'Unknown';
            return `
                <div style="padding:6px 0;border-bottom:1px solid rgba(255,255,255,0.05);font-size:0.8rem">
                    <div style="font-weight:500">${escHtml(e.subject || '(no subject)')}</div>
                    <div style="color:#888;font-size:0.75rem;margin-top:2px">
                        From ${escHtml(fromName)}
                        ${e.actionReason ? ` · ${escHtml(e.actionReason)}` : ''}
                    </div>
                </div>
            `;
        }).join('');
        
        sections.push(makeCollapsible(`📧 Emails Requiring Action (${data.emails_needing_action.length})`, '#facc15', emailHtml));
    }
    
    // 4. Next Workday Prep (dynamic day name)
    const nextWorkdayName = data.next_workday_name || 'Tomorrow';
    const oof = data.next_workday_oof;
    if (oof && oof.is_oof && oof.prep_skipped) {
        // User is Out of Office next workday — offer "Prep anyway" instead of
        // auto-generating prep for a day off.
        const reason = oof.reason ? escHtml(oof.reason) : 'Out of Office';
        const body = oof.has_meetings
            ? `You have meetings on the calendar that day (e.g. a customer meeting or conference), so there may still be something to prep.`
            : `Nothing on the calendar to prep — but you can generate prep anyway if you like.`;
        const oofHtml = `
            <div style="padding:10px;background:rgba(96,165,250,0.08);border-radius:6px">
                <div style="font-size:0.85rem;color:#e5e7eb;margin-bottom:4px">🏖️ You're marked <strong>Out of Office</strong> — <span style="color:#93c5fd">${reason}</span></div>
                <div style="font-size:0.75rem;color:#9ca3af;margin-bottom:10px">${body}</div>
                <button onclick="refreshToday(true)" class="btn-sm btn-primary">📋 Prep for ${escHtml(nextWorkdayName)} anyway</button>
            </div>
        `;
        sections.push(makeCollapsible(`🏖️ ${nextWorkdayName}: Out of Office`, '#60a5fa', oofHtml));
    } else if (data.next_workday_prep && data.next_workday_prep.length > 0) {
        const prepHtml = data.next_workday_prep.map(m => {
            const start = new Date(m.start);
            return `
                <div style="padding:8px;background:rgba(255,255,255,0.05);border-radius:4px;margin-bottom:6px">
                    <div style="font-weight:500;font-size:0.85rem">${escHtml(m.subject)}</div>
                    <div style="font-size:0.75rem;color:#888;margin-top:2px">
                        ${start.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}
                        ${m.location ? ` · 📍 ${escHtml(m.location)}` : ''}
                    </div>
                    ${m.prepNotes && m.prepNotes !== 'No specific preparation required.' ? `
                        <div style="font-size:0.75rem;color:#4ade80;margin-top:4px;padding-left:8px;border-left:2px solid rgba(74,222,128,0.3)">
                            ${escHtml(m.prepNotes).replace(/\n/g, '<br>')}
                        </div>
                    ` : ''}
                </div>
            `;
        }).join('');
        
        sections.push(makeCollapsible(`📋 Prep for ${nextWorkdayName} (${data.next_workday_prep.length})`, '#c084fc', prepHtml));
    }
    
    // 5. Follow-Up from Yesterday
    const hasFollowups = (data.yesterday_followups?.sent_awaiting_reply?.length > 0) || (data.yesterday_followups?.flagged?.length > 0);
    if (hasFollowups) {
        const followupParts = [];
        
        if (data.yesterday_followups.sent_awaiting_reply?.length > 0) {
            const sentHtml = data.yesterday_followups.sent_awaiting_reply.slice(0, 3).map(e => `
                <div style="font-size:0.75rem;padding:4px 0;border-bottom:1px solid rgba(255,255,255,0.05)">
                    ${escHtml(e.subject || '(no subject)')}
                </div>
            `).join('');
            followupParts.push(`
                <div style="margin-bottom:8px">
                    <div style="font-weight:500;font-size:0.8rem;color:#888;margin-bottom:4px">Sent Awaiting Reply (${data.yesterday_followups.sent_awaiting_reply.length})</div>
                    ${sentHtml}
                </div>
            `);
        }
        
        if (data.yesterday_followups.flagged?.length > 0) {
            const flaggedHtml = data.yesterday_followups.flagged.slice(0, 3).map(e => `
                <div style="font-size:0.75rem;padding:4px 0;border-bottom:1px solid rgba(255,255,255,0.05)">
                    ${escHtml(e.subject || '(no subject)')}
                </div>
            `).join('');
            followupParts.push(`
                <div>
                    <div style="font-weight:500;font-size:0.8rem;color:#888;margin-bottom:4px">Flagged Items (${data.yesterday_followups.flagged.length})</div>
                    ${flaggedHtml}
                </div>
            `);
        }
        
        sections.push(makeCollapsible('🔔 Follow-Up from Yesterday', '#fbbf24', followupParts.join(''), false)); // Collapsed by default
    }
    
    // 6. Top 3 Priorities (dynamic day name)
    if (data.top_priorities && data.top_priorities.length > 0) {
        const priorityHtml = data.top_priorities.map((p, i) => `
            <div style="display:flex;gap:8px;padding:6px 0;font-size:0.85rem">
                <span style="color:#4ade80;font-weight:600">${i + 1}.</span>
                <span>${escHtml(p)}</span>
            </div>
        `).join('');
        
        sections.push(makeCollapsible(`⏰ Top Priorities for ${nextWorkdayName}`, '#4ade80', priorityHtml, true, true)); // Highlighted
    }
    
    content.innerHTML = sections.join('');
}

// ── Today: Tasks (Microsoft To Do / Outlook Tasks) ──────────────
function renderTasksInner(tasks) {
    const rows = tasks.length
        ? tasks.map(taskRowHtml).join('')
        : '<div style="font-size:0.8rem;color:#888;padding:8px">No open tasks 🎉</div>';
    return `
        <div id="today-tasks-list">${rows}</div>
        <div style="display:flex;gap:6px;align-items:center;margin-top:8px;padding-top:8px;border-top:1px solid rgba(255,255,255,0.06)">
            <input type="text" id="today-task-input" autocomplete="off" placeholder="Add a task…"
                style="flex:1;font-size:0.78rem;padding:6px 10px;background:rgba(255,255,255,0.06);border:1px solid rgba(255,255,255,0.1);border-radius:6px;color:#e0e0e0;outline:none"
                onkeydown="if(event.key==='Enter')addTodayTask()">
            <button onclick="addTodayTask()" class="btn-sm btn-primary" style="padding:4px 10px;font-size:0.75rem" title="Add task">+</button>
        </div>
    `;
}

function taskRowHtml(t) {
    let dueHtml = '';
    if (t.dueDate) {
        const due = new Date(t.dueDate);
        const today = new Date(); today.setHours(0, 0, 0, 0);
        const overdue = due < today;
        const dueStr = due.toLocaleDateString([], { month: 'short', day: 'numeric' });
        dueHtml = `<div style="font-size:0.72rem;color:${overdue ? '#f87171' : '#888'};margin-top:1px">📅 ${overdue ? 'Overdue · ' : ''}${dueStr}</div>`;
    }
    const high = t.importance === 2 ? '<span style="color:#f87171;font-size:0.7rem"> ❗</span>' : '';
    return `
        <div class="today-task-row" data-id="${escAttr(t.id)}" style="display:flex;align-items:flex-start;gap:8px;padding:6px 0;border-bottom:1px solid rgba(255,255,255,0.05)">
            <input type="checkbox" onclick="completeTodayTask('${escAttr(t.id)}', this)" style="margin-top:2px;cursor:pointer">
            <div style="flex:1;font-size:0.82rem">
                <div>${escHtml(t.subject)}${high}</div>
                ${dueHtml}
            </div>
        </div>
    `;
}

async function reloadTodayTasks() {
    try {
        const resp = await fetch('/api/outlook/tasks');
        if (!resp.ok) return;
        const data = await resp.json();
        const tasks = data.tasks || [];
        const list = document.getElementById('today-tasks-list');
        if (list) {
            list.innerHTML = tasks.length
                ? tasks.map(taskRowHtml).join('')
                : '<div style="font-size:0.8rem;color:#888;padding:8px">No open tasks 🎉</div>';
        }
    } catch (e) { /* non-fatal */ }
}

async function completeTodayTask(entryId, checkbox) {
    if (checkbox) checkbox.disabled = true;
    const row = checkbox ? checkbox.closest('.today-task-row') : null;
    if (row) row.style.opacity = '0.4';
    try {
        const resp = await fetch(`/api/outlook/tasks/${encodeURIComponent(entryId)}/complete`, { method: 'POST' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        if (row) row.remove();
        showToast('Task completed ✅');
    } catch (e) {
        if (checkbox) checkbox.disabled = false;
        if (row) row.style.opacity = '1';
        showToast('Could not complete task');
    }
}

async function addTodayTask() {
    const input = document.getElementById('today-task-input');
    if (!input) return;
    const subject = input.value.trim();
    if (!subject) return;
    input.disabled = true;
    try {
        const resp = await fetch('/api/outlook/tasks', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ subject })
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        input.value = '';
        await reloadTodayTasks();
        showToast('Task added');
    } catch (e) {
        showToast('Could not add task');
    } finally {
        input.disabled = false;
        input.focus();
    }
}

// ── Today: clickable meetings (detail + Teams join) ─────────────
// Join/chat URLs live in the guarded Outlook Body, so they're resolved on demand
// (once per meeting) via /appointment, then cached server-side and in-memory so
// subsequent clicks/refreshes are instant with no Outlook security prompt.
async function _resolveMeetingLinks(meetingId) {
    const store = window._todayMeetings || {};
    const m = store[meetingId] || {};
    if (m.joinUrl || m.chatId || m._linksResolved) return m;
    try {
        const resp = await fetch(`/api/outlook/appointment/${encodeURIComponent(meetingId)}`);
        if (resp.ok) {
            const d = await resp.json();
            m.joinUrl = d.joinUrl || m.joinUrl || '';
            m.chatUrl = d.chatUrl || m.chatUrl || '';
            m.chatId = d.chatId || m.chatId || '';
            m._linksResolved = true;
            store[meetingId] = m;
            window._todayMeetings = store;
        }
    } catch (e) { /* leave unresolved; caller shows a toast */ }
    return m;
}

async function joinMeeting(meetingId) {
    let m = (window._todayMeetings || {})[meetingId] || {};
    if (!m.joinUrl) {
        showToast('Resolving Teams link…');
        m = await _resolveMeetingLinks(meetingId);
    }
    if (m.joinUrl) window.open(m.joinUrl, '_blank');
    else showToast('No Teams join link for this meeting');
}

async function openMeetingChat(meetingId) {
    let m = (window._todayMeetings || {})[meetingId] || {};
    if (!m.chatId) {
        showToast('Resolving meeting chat…');
        m = await _resolveMeetingLinks(meetingId);
    }
    if (m.chatId) {
        showChatDetail(m.chatId, m.subject || 'Meeting Chat', `/api/teams/chat-messages/${encodeURIComponent(m.chatId)}`);
    } else {
        showToast('No Teams chat available for this meeting');
    }
}

async function openMeetingDetail(meetingId) {
    const cached = (window._todayMeetings || {})[meetingId] || {};
    const modal = document.getElementById('meeting-detail-modal');
    const body = document.getElementById('meeting-detail-body');
    if (!modal || !body) return;
    body.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading meeting…</p>';
    modal.classList.remove('hidden');

    try {
        const resp = await fetch(`/api/outlook/appointment/${encodeURIComponent(meetingId)}`);
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const m = await resp.json();
        const start = m.start ? new Date(m.start) : (cached.start ? new Date(cached.start) : null);
        const end = m.end ? new Date(m.end) : (cached.end ? new Date(cached.end) : null);
        const timeStr = start && end
            ? `${start.toLocaleDateString([], { weekday: 'short', month: 'short', day: 'numeric' })}, ${start.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })} → ${end.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' })}`
            : '';
        const joinUrl = m.joinUrl || cached.joinUrl || '';
        const chatId = m.chatId || cached.chatId || '';
        // Warm the in-memory cache so the Today list's Join/Chat buttons work
        // instantly (no re-resolve) after the detail modal has been opened.
        if (window._todayMeetings && window._todayMeetings[meetingId]) {
            const t = window._todayMeetings[meetingId];
            if (joinUrl) t.joinUrl = joinUrl;
            if (m.chatUrl || cached.chatUrl) t.chatUrl = m.chatUrl || cached.chatUrl;
            if (chatId) t.chatId = chatId;
            t._linksResolved = true;
        }
        const meta = [];
        if (timeStr) meta.push(`🕑 ${escHtml(timeStr)}`);
        if (m.location) meta.push(`📍 ${escHtml(m.location)}`);
        if (m.organizer) meta.push(`👤 ${escHtml(m.organizer)}`);

        body.innerHTML = `
            <div style="font-size:1.05rem;font-weight:600;margin-bottom:8px">${escHtml(m.subject || cached.subject || '(No subject)')}</div>
            <div style="font-size:0.8rem;color:#888;margin-bottom:12px;line-height:1.6">${meta.join('<br>')}</div>
            ${(joinUrl || chatId) ? `<div style="display:flex;gap:8px;margin-bottom:12px">
                ${joinUrl ? `<button onclick="window.open('${escAttr(joinUrl)}','_blank')" class="btn-sm btn-primary">▶ Join Teams Meeting</button>` : ''}
                ${chatId ? `<button onclick="openMeetingChat('${meetingId}')" class="btn-sm">💬 Open Chat</button>` : ''}
            </div>` : ''}
            ${m.requiredAttendees ? `<div style="font-size:0.78rem;color:#aaa;margin-bottom:10px"><span style="color:#888">Attendees:</span> ${escHtml(m.requiredAttendees)}</div>` : ''}
            <div style="font-size:0.82rem;line-height:1.6;white-space:pre-wrap;word-break:break-word;border-top:1px solid rgba(255,255,255,0.08);padding-top:12px">${linkify(escHtml(m.body || 'No description.'))}</div>
        `;
    } catch (e) {
        body.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:8px">Error loading meeting: ${e.message}</p>`;
    }
}

function linkify(text) {
    return text.replace(/(https?:\/\/[^\s<]+)/g, '<a href="$1" target="_blank" style="color:#60a5fa;text-decoration:underline">$1</a>');
}

// ─── Recent Files Tile ────────────────────────────────────
window._recentFiles = [];

const FILE_BADGES = {
    doc: ['W', '#2b579a'], docx: ['W', '#2b579a'], dot: ['W', '#2b579a'], dotx: ['W', '#2b579a'],
    xls: ['X', '#217346'], xlsx: ['X', '#217346'], xlsm: ['X', '#217346'], csv: ['X', '#217346'],
    ppt: ['P', '#c43e1c'], pptx: ['P', '#c43e1c'], pps: ['P', '#c43e1c'], ppsx: ['P', '#c43e1c']
};
function _fileBadge(ext) {
    const [letter, color] = FILE_BADGES[(ext || '').toLowerCase()] || ['F', '#6b7280'];
    return `<span style="display:inline-flex;align-items:center;justify-content:center;width:18px;height:18px;border-radius:3px;background:${color};color:#fff;font-size:0.62rem;font-weight:700;flex-shrink:0;margin-right:6px;vertical-align:-3px">${letter}</span>`;
}

function _fileTimeAgo(iso) {
    if (!iso) return '';
    const d = new Date(iso);
    const sec = Math.floor((Date.now() - d) / 1000);
    if (sec < 60) return 'just now';
    const min = Math.floor(sec / 60); if (min < 60) return `${min}m ago`;
    const hr = Math.floor(min / 60); if (hr < 24) return `${hr}h ago`;
    const day = Math.floor(hr / 24); if (day < 7) return `${day}d ago`;
    return d.toLocaleDateString([], { month: 'short', day: 'numeric' });
}

function _getHiddenFiles() {
    try { return JSON.parse(localStorage.getItem('daily-hub-hidden-files') || '[]'); } catch { return []; }
}
function hideFile(path) {
    const hidden = _getHiddenFiles();
    if (!hidden.includes(path)) hidden.push(path);
    localStorage.setItem('daily-hub-hidden-files', JSON.stringify(hidden));
    renderFiles(window._recentFiles);
}
function unhideFile(path) {
    const hidden = _getHiddenFiles().filter(p => p !== path);
    localStorage.setItem('daily-hub-hidden-files', JSON.stringify(hidden));
    renderFiles(window._recentFiles);
    showHiddenFilesModal();
}
function unhideAllFiles() {
    localStorage.removeItem('daily-hub-hidden-files');
    renderFiles(window._recentFiles);
    closeModal('hidden-files-modal');
}

// Pinned files: stored as full file objects so they stay on top even if they
// later drop out of the recent (MRU) list. Persisted per-browser.
const PINNED_FILES_KEY = 'daily-hub-pinned-files';
function _getPinnedFiles() {
    try { return JSON.parse(localStorage.getItem(PINNED_FILES_KEY) || '[]'); } catch { return []; }
}
function _savePinnedFiles(list) {
    localStorage.setItem(PINNED_FILES_KEY, JSON.stringify(list));
}
function togglePinDisp(i) {
    const f = (window._filesDisplay || [])[i];
    if (!f) return;
    let pinned = _getPinnedFiles();
    if (pinned.some(p => p.path === f.path)) {
        pinned = pinned.filter(p => p.path !== f.path);
        showToast('Unpinned');
    } else {
        pinned.unshift({ path: f.path, name: f.name, ext: f.ext, dir: f.dir, modified: f.modified });
        showToast('Pinned to top');
    }
    _savePinnedFiles(pinned);
    renderFiles(window._recentFiles);
}
function openFileDisp(i) { const f = (window._filesDisplay || [])[i]; if (f) openFilePath(f.path); }
function revealFileDisp(i) { const f = (window._filesDisplay || [])[i]; if (f) revealFilePath(f.path); }
function hideFileDisp(i) { const f = (window._filesDisplay || [])[i]; if (f) hideFile(f.path); }

async function browseFiles() {
    showToast('Opening file picker…');
    try {
        const resp = await fetch('/api/files/browse', { method: 'POST' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        if (data.status === 'opened' && data.file) {
            if (!window._recentFiles.some(f => f.path === data.file.path)) {
                window._recentFiles.unshift(data.file);
                renderFiles(window._recentFiles);
            }
            showToast('Opening ' + data.file.name);
        }
    } catch (e) {
        showToast('Could not open file picker');
    }
}

// ─── Shortcuts ────────────────────────────────────────────
// User-defined launchers for any app/file. Stored per-browser in
// localStorage so the shared app ships with zero personal shortcuts.
// Each shortcut carries independent `header`/`tile` placement flags.
const SHORTCUTS_KEY = 'daily-hub-shortcuts';

// The Power Apps brand logo, inlined as an SVG data URI so PowerApps URL
// shortcuts render the real icon (not a stand-in emoji). A magenta→purple
// rounded diamond matching the Power Apps mark.
const POWERAPPS_ICON = 'data:image/svg+xml,' + encodeURIComponent(
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 32 32">' +
    '<defs><linearGradient id="pa" x1="0" y1="0" x2="1" y2="1">' +
    '<stop offset="0" stop-color="#F35BA6"/>' +
    '<stop offset="1" stop-color="#742774"/>' +
    '</linearGradient></defs>' +
    '<g transform="rotate(45 16 16)">' +
    '<rect x="7" y="7" width="18" height="18" rx="4.5" fill="url(#pa)"/>' +
    '<rect x="7" y="7" width="18" height="9" rx="4.5" fill="#ffffff" fill-opacity="0.16"/>' +
    '</g></svg>'
);

// Whether a shortcut should render the Power Apps logo: a PowerApps URL with no
// real extracted icon and no deliberately-chosen custom emoji (older shortcuts
// carry the generic 🔗 or the interim 📱 default — both upgrade to the logo).
function _usesPowerAppsIcon(s) {
    if (!s || s.icon) return false;
    if (!/powerapps\.(com|us)/i.test(s.path || '')) return false;
    return !s.emoji || s.emoji === '🔗' || s.emoji === '📱';
}

function _getShortcuts() {
    try {
        const list = JSON.parse(localStorage.getItem(SHORTCUTS_KEY) || '[]');
        // Migrate older shortcuts (no placement flags) → show in both.
        return list.map(s => ({
            ...s,
            header: s.header === undefined ? true : s.header,
            tile: s.tile === undefined ? true : s.tile,
        }));
    } catch { return []; }
}
function _saveShortcuts(list) {
    localStorage.setItem(SHORTCUTS_KEY, JSON.stringify(list));
}

// source = 'header' or 'tile' — only used to pick a sensible default placement.
async function addShortcut(source = 'tile') {
    showToast('Opening picker…');
    let data;
    try {
        const resp = await fetch('/api/launcher/browse', { method: 'POST' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        data = await resp.json();
    } catch (e) {
        showToast('Could not open picker');
        return;
    }
    if (!data || data.status !== 'selected') return;  // cancelled

    const label = (prompt('Name this shortcut:', data.name) || '').trim();
    if (!label) return;  // user cancelled the name prompt

    // Prefer the real extracted app icon; only ask for an emoji if none.
    const icon = data.icon || '';
    const emoji = icon ? '' : ((prompt('Optional emoji (leave blank for 🚀):', '') || '').trim() || '🚀');

    const where = (prompt(
        'Show this shortcut where?\n  H = header bar\n  T = tile\n  B = both',
        source === 'header' ? 'H' : 'T'
    ) || '').trim().toUpperCase();
    if (!where) return;  // cancelled
    const header = where.startsWith('H') || where.startsWith('B');
    const tile = where.startsWith('T') || where.startsWith('B');
    if (!header && !tile) { showToast('Enter H, T, or B'); return; }

    const list = _getShortcuts();
    list.push({ id: 'sc-' + Date.now(), label, emoji, icon, path: data.path, header, tile });
    _saveShortcuts(list);
    renderShortcuts();
    showToast('Shortcut added');
}

// Adds a shortcut to a website or Power BI report (any URL). Unlike file
// shortcuts, there's no native picker — the user types/pastes a URL. Launching
// posts the URL to /api/launcher/open, which opens it in the default browser.
async function addUrlShortcut(source = 'tile') {
    let url = (prompt('Enter a website or Power BI report URL:', 'https://') || '').trim();
    if (!url || url === 'https://') return;  // cancelled / empty
    // Assume https if the user omitted a scheme (e.g. pasted "app.powerbi.com/…").
    if (!/^[a-zA-Z][a-zA-Z0-9+.\-]*:\/\//.test(url) && !/^[a-zA-Z][a-zA-Z0-9+.\-]*:/.test(url)) {
        url = 'https://' + url;
    }

    let host = url;
    try { host = new URL(url).hostname.replace(/^www\./, ''); } catch { /* keep raw */ }
    const isPbi = /powerbi\.com|\.pbix?$/i.test(url);
    const isPowerApps = /powerapps\.(com|us)/i.test(url);
    const label = (prompt('Name this shortcut:', host) || '').trim();
    if (!label) return;

    // PowerApps URLs default to the Power Apps logo (rendered from the URL, so
    // no emoji is stored unless the user picks one to override it).
    let emoji;
    if (isPowerApps) {
        emoji = (prompt('Optional emoji (leave blank for the Power Apps icon):', '') || '').trim();
    } else {
        const defaultEmoji = isPbi ? '📊' : '🔗';
        emoji = (prompt(`Optional emoji (leave blank for ${defaultEmoji}):`, '') || '').trim() || defaultEmoji;
    }

    const where = (prompt(
        'Show this shortcut where?\n  H = header bar\n  T = tile\n  B = both',
        source === 'header' ? 'H' : 'T'
    ) || '').trim().toUpperCase();
    if (!where) return;
    const header = where.startsWith('H') || where.startsWith('B');
    const tile = where.startsWith('T') || where.startsWith('B');
    if (!header && !tile) { showToast('Enter H, T, or B'); return; }

    const list = _getShortcuts();
    list.push({ id: 'sc-' + Date.now(), label, emoji, icon: '', path: url, kind: 'url', header, tile });
    _saveShortcuts(list);
    renderShortcuts();
    showToast('Shortcut added');
}

// Adds a special "Copilot CLI" shortcut. Unlike file shortcuts, launching it
// opens the session picker (launchCopilotCLI) so the user can resume a session.
// Only one may exist at a time; the ⌨️ CLI add button hides while it's present.
function addCopilotShortcut() {
    if (_getShortcuts().some(s => s.kind === 'copilot-cli')) {
        showToast('Copilot CLI shortcut already exists');
        renderShortcuts();
        return;
    }
    const where = (prompt(
        'Show Copilot CLI shortcut where?\n  H = header bar\n  T = tile\n  B = both',
        'B'
    ) || '').trim().toUpperCase();
    if (!where) return;
    const header = where.startsWith('H') || where.startsWith('B');
    const tile = where.startsWith('T') || where.startsWith('B');
    if (!header && !tile) { showToast('Enter H, T, or B'); return; }

    const list = _getShortcuts();
    list.push({ id: 'sc-' + Date.now(), label: 'Copilot CLI', emoji: '⌨️', icon: '', path: '', kind: 'copilot-cli', header, tile });
    _saveShortcuts(list);
    renderShortcuts();
    showToast('Copilot CLI shortcut added');
}

// Rename any shortcut (including the Copilot CLI one).
function renameShortcut(id) {
    const list = _getShortcuts();
    const sc = list.find(s => s.id === id);
    if (!sc) return;
    const label = (prompt('Rename shortcut:', sc.label) || '').trim();
    if (!label || label === sc.label) return;
    sc.label = label;
    _saveShortcuts(list);
    renderShortcuts();
}

async function launchShortcut(id) {
    const sc = _getShortcuts().find(s => s.id === id);
    if (!sc) return;
    // Copilot CLI is special: open the session picker so the user can resume.
    if (sc.kind === 'copilot-cli') { launchCopilotCLI(); return; }
    showToast('Launching ' + sc.label + '…');
    try {
        const resp = await fetch('/api/launcher/open', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ path: sc.path }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
    } catch (e) {
        showToast('Could not launch ' + sc.label);
    }
}

// location = 'header' | 'tile' — clears just that placement; drops the
// shortcut entirely only when it's no longer shown anywhere.
function removeShortcut(id, location) {
    let list = _getShortcuts();
    const sc = list.find(s => s.id === id);
    if (!sc) return;
    if (location === 'header') sc.header = false;
    else if (location === 'tile') sc.tile = false;
    else { sc.header = false; sc.tile = false; }
    list = list.filter(s => s.header || s.tile);
    _saveShortcuts(list);
    renderShortcuts();
}

function renderShortcuts() {
    const list = _getShortcuts();
    // Hide the ⌨️ CLI add button while a Copilot CLI shortcut already exists.
    const cliBtn = document.getElementById('add-cli-btn');
    if (cliBtn) cliBtn.style.display = list.some(s => s.kind === 'copilot-cli') ? 'none' : '';
    // Icon markup: real extracted PNG if available; the Power Apps logo for
    // PowerApps URL shortcuts (see _usesPowerAppsIcon); else the emoji fallback.
    const iconHtml = (s, px) => {
        const src = s.icon || (_usesPowerAppsIcon(s) ? POWERAPPS_ICON : '');
        return src
            ? `<img src="${src}" alt="" style="width:${px}px;height:${px}px;flex-shrink:0;vertical-align:middle">`
            : `<span style="flex-shrink:0">${_escHtml(s.emoji)}</span>`;
    };
    const tipOf = (s) => s.kind === 'copilot-cli' ? 'Copilot CLI — resume or start a session' : s.path;

    // Header buttons (right of Launch Copilot CLI)
    const header = document.getElementById('header-shortcuts');
    if (header) {
        header.innerHTML = list.filter(s => s.header).map(s => `
            <span class="hdr-sc" style="display:inline-flex;align-items:center;flex-shrink:0">
                <button onclick="launchShortcut('${s.id}')" title="${_escHtml(tipOf(s))}"
                    class="hdr-sc-launch bg-white/10 hover:bg-white/20 text-white pl-3 pr-2 py-1 rounded-l-md text-xs transition"
                    style="display:inline-flex;align-items:center;gap:5px">
                    ${iconHtml(s, 14)} ${_escHtml(s.label)}
                </button>
                <button onclick="renameShortcut('${s.id}')" title="Rename"
                    class="hdr-sc-action bg-white/10 hover:bg-white/20 px-1 py-1 text-xs transition" style="color:#aaa">✎</button>
                <button onclick="removeShortcut('${s.id}','header')" title="Remove from header bar"
                    class="hdr-sc-action bg-white/10 hover:bg-white/20 pl-1 pr-2 py-1 rounded-r-md text-xs transition"
                    style="color:#aaa">✕</button>
            </span>`).join('');
    }

    // Shortcuts tile
    const tile = document.getElementById('shortcuts-list');
    if (tile) {
        const tileList = list.filter(s => s.tile);
        if (!tileList.length) {
            tile.innerHTML = '<p class="tile-placeholder">No shortcuts yet — click ＋ Add to pin an app or file</p>';
        } else {
            tile.innerHTML = tileList.map(s => `
                <div class="mail-item sc-row" data-sc-id="${s.id}" style="display:flex;align-items:center;gap:8px">
                    <button onclick="launchShortcut('${s.id}')" title="${_escHtml(tipOf(s))}"
                        style="flex:1;min-width:0;display:flex;align-items:center;gap:8px;background:none;border:none;color:var(--text-primary);cursor:pointer;text-align:left;padding:0">
                        <span style="font-size:1.1rem;flex-shrink:0;display:inline-flex">${iconHtml(s, 20)}</span>
                        <span class="truncate" style="font-size:0.85rem">${_escHtml(s.label)}</span>
                    </button>
                    <button onclick="renameShortcut('${s.id}');event.stopPropagation()" title="Rename"
                        class="sc-action"
                        style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.8rem;flex-shrink:0;padding:2px 3px"
                        onmouseover="this.style.color='var(--text-primary)'" onmouseout="this.style.color='var(--text-muted)'">✎</button>
                    <button onclick="removeShortcut('${s.id}','tile');event.stopPropagation()" title="Remove from tile"
                        class="sc-action"
                        style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.8rem;flex-shrink:0;padding:2px 3px"
                        onmouseover="this.style.color='#f87171'" onmouseout="this.style.color='var(--text-muted)'">✕</button>
                    <span class="sc-drag-handle sc-action" title="Drag to reorder"
                        style="cursor:grab;color:var(--text-muted);flex-shrink:0;padding:2px 3px;font-size:0.9rem;user-select:none"
                        onmouseover="this.style.color='var(--text-primary)'" onmouseout="this.style.color='var(--text-muted)'">☰</span>
                </div>`).join('');
            _wireShortcutDrag(tile);
        }
    }
}

// Moves shortcut `draggedId` to sit just before/after `targetId` in the master
// list, then persists + re-renders. Operating on the full list (by the target's
// real position) keeps header-only shortcuts correctly interleaved even though
// the tile only shows tile-flagged ones.
function _reorderShortcut(draggedId, targetId, placeBefore) {
    if (!draggedId || !targetId || draggedId === targetId) return;
    const list = _getShortcuts();
    const from = list.findIndex(s => s.id === draggedId);
    if (from === -1) return;
    const [moved] = list.splice(from, 1);
    let to = list.findIndex(s => s.id === targetId);
    if (to === -1) { list.splice(from, 0, moved); return; }
    if (!placeBefore) to += 1;
    list.splice(to, 0, moved);
    _saveShortcuts(list);
    renderShortcuts();
}

// Wires HTML5 drag-and-drop reordering onto the shortcut rows in `container`.
// Dragging is initiated only from the ☰ handle so the row's launch/rename/remove
// buttons stay clickable.
function _wireShortcutDrag(container) {
    let draggedId = null;
    container.querySelectorAll('.sc-row').forEach(row => {
        const handle = row.querySelector('.sc-drag-handle');
        if (handle) {
            // Only allow the drag gesture to start from the handle.
            handle.addEventListener('mousedown', () => { row.setAttribute('draggable', 'true'); });
            handle.addEventListener('mouseup', () => { row.removeAttribute('draggable'); });
        }
        row.addEventListener('dragstart', (e) => {
            draggedId = row.dataset.scId;
            e.dataTransfer.effectAllowed = 'move';
            try { e.dataTransfer.setData('text/plain', draggedId); } catch {}
            row.style.opacity = '0.4';
        });
        row.addEventListener('dragend', () => {
            row.style.opacity = '';
            row.removeAttribute('draggable');
            container.querySelectorAll('.sc-row').forEach(r => { r.style.borderTop = ''; r.style.borderBottom = ''; });
        });
        row.addEventListener('dragover', (e) => {
            e.preventDefault();
            e.dataTransfer.dropEffect = 'move';
            const rect = row.getBoundingClientRect();
            const before = (e.clientY - rect.top) < rect.height / 2;
            row.style.borderTop = before ? '2px solid #60a5fa' : '';
            row.style.borderBottom = before ? '' : '2px solid #60a5fa';
        });
        row.addEventListener('dragleave', () => { row.style.borderTop = ''; row.style.borderBottom = ''; });
        row.addEventListener('drop', (e) => {
            e.preventDefault();
            const rect = row.getBoundingClientRect();
            const before = (e.clientY - rect.top) < rect.height / 2;
            const targetId = row.dataset.scId;
            const dragId = draggedId || (e.dataTransfer && e.dataTransfer.getData('text/plain'));
            _reorderShortcut(dragId, targetId, before);
        });
    });
}

// ── People tab: contacts with Teams call / chat + Outlook email ──────────────
// Contacts live server-side (people.json) and each carries an SMTP address that
// the actions below turn into deep links. Teams call/chat use the documented
// deep-link format; email opens the in-app Outlook compose modal (/api/outlook/send).
async function loadPeople() {
    const el = document.getElementById('people-list');
    if (!el) return;
    if (!el.children.length || el.querySelector('.tile-placeholder')) {
        el.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading contacts…</p>';
    }
    try {
        const resp = await fetch('/api/people');
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        window._people = data.contacts || [];
        renderPeople(window._people);
        loadGroups();
    } catch (e) {
        el.innerHTML = '<p class="tile-placeholder">Could not load contacts</p>';
    }
}

function renderPeople(contacts) {
    const el = document.getElementById('people-list');
    if (!el) return;
    if (!contacts || !contacts.length) {
        el.innerHTML = '<p class="tile-placeholder">No contacts yet — click ＋ Add Contact</p>';
        return;
    }
    el.innerHTML = contacts.map(c => {
        const email = escJs(c.email || '');
        const target = escJs(c.im || c.email || '');  // Teams chat/call target (IM address wins)
        const phone = escJs(c.phone || '');
        const initials = ((c.name || c.email || '?').trim()[0] || '?').toUpperCase();
        const ext = c.external
            ? `<span title="External contact" style="font-size:0.65rem;color:var(--text-muted);border:1px solid var(--text-muted);border-radius:4px;padding:0 4px;flex-shrink:0">ext</span>`
            : '';
        const phoneBtn = c.phone
            ? `<button onclick="phoneContact('${phone}')" title="Call ${_escHtml(c.phone)}" class="sc-action"
                style="background:none;border:none;cursor:pointer;font-size:0.95rem;flex-shrink:0;padding:2px 4px">📱</button>`
            : '';
        return `
        <div class="mail-item people-row" data-pc-id="${escAttr(c.id)}" style="display:flex;align-items:center;gap:8px">
            <span class="pc-drag-handle" title="Drag to reorder"
                style="cursor:grab;color:var(--text-muted);flex-shrink:0;padding:2px 2px;font-size:0.9rem;user-select:none"
                onmouseover="this.style.color='var(--text-primary)'" onmouseout="this.style.color='var(--text-muted)'">☰</span>
            <button onclick="openEditContact('${escJs(c.id)}')" title="Click to edit"
                style="flex:1;min-width:0;display:flex;align-items:center;gap:8px;background:none;border:none;color:var(--text-primary);cursor:pointer;text-align:left;padding:0">
                <span style="width:26px;height:26px;border-radius:50%;background:rgba(52,211,153,0.18);color:#34d399;display:inline-flex;align-items:center;justify-content:center;font-size:0.75rem;font-weight:600;flex-shrink:0">${_escHtml(initials)}</span>
                <span style="flex:1;min-width:0;display:flex;flex-direction:column;line-height:1.15">
                    <span class="truncate" style="font-size:0.85rem;display:flex;align-items:center;gap:6px">${_escHtml(c.name || c.email)}${ext}</span>
                    <span class="truncate" style="font-size:0.7rem;color:var(--text-muted)">${_escHtml(c.email)}</span>
                </span>
            </button>
            <button onclick="callContact('${target}');event.stopPropagation()" title="Call on Teams" class="sc-action"
                style="background:none;border:none;cursor:pointer;font-size:0.95rem;flex-shrink:0;padding:2px 4px">📞</button>
            <button onclick="chatContact('${email}','${escJs(c.name || c.email)}','${target}');event.stopPropagation()" title="Chat on Teams" class="sc-action"
                style="background:none;border:none;cursor:pointer;font-size:0.95rem;flex-shrink:0;padding:2px 4px">💬</button>
            ${phoneBtn}
            <button onclick="emailContact('${email}');event.stopPropagation()" title="Email in Outlook" class="sc-action"
                style="background:none;border:none;cursor:pointer;font-size:0.95rem;flex-shrink:0;padding:2px 4px">✉️</button>
            <button onclick="deleteContact('${escJs(c.id)}');event.stopPropagation()" title="Remove contact" class="sc-action"
                style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.8rem;flex-shrink:0;padding:2px 4px"
                onmouseover="this.style.color='#f87171'" onmouseout="this.style.color='var(--text-muted)'">✕</button>
        </div>`;
    }).join('');
    _wirePeopleDrag(el);
}

// target = a Teams IM/SIP address or an email; email = SMTP for mailto.
function callContact(target) {
    if (!target) return;
    window.open(`https://teams.microsoft.com/l/call/0/0?users=${encodeURIComponent(target)}`, '_blank');
}
// Open an in-app compose modal to send a Teams message (via agency.exe
// SendMessageToUser) instead of bouncing out to the Teams web/desktop app.
// email = SMTP/UPN used to send; deepTarget = im||email for the "Open in Teams" fallback.
let _peopleChatEmail = '';
function chatContact(email, name, deepTarget) {
    if (!email) return;
    _peopleChatEmail = email;
    const title = document.getElementById('people-chat-title');
    const sub = document.getElementById('people-chat-sub');
    const body = document.getElementById('people-chat-body');
    const status = document.getElementById('people-chat-status');
    const openLink = document.getElementById('people-chat-openteams');
    if (title) title.textContent = name || email;
    if (sub) sub.textContent = email;
    if (body) body.value = '';
    if (status) { status.textContent = ''; status.style.color = 'var(--text-muted)'; }
    if (openLink) openLink.href = `https://teams.microsoft.com/l/chat/0/0?users=${encodeURIComponent(deepTarget || email)}`;
    const modal = document.getElementById('people-chat-modal');
    if (modal) modal.classList.remove('hidden');
    if (body) setTimeout(() => body.focus(), 50);
}

async function sendPeopleChat() {
    const body = document.getElementById('people-chat-body');
    const status = document.getElementById('people-chat-status');
    const content = (body?.value || '').trim();
    if (!content) { if (status) { status.style.color = '#fbbf24'; status.textContent = 'Type a message first.'; } return; }
    if (!_peopleChatEmail) return;
    if (status) { status.style.color = 'var(--text-muted)'; status.textContent = 'Sending…'; }
    try {
        const resp = await fetch('/api/teams/send-to-user', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ user_upn: _peopleChatEmail, content }),
        });
        if (resp.ok) {
            closeModal('people-chat-modal');
            showToast('Message sent on Teams');
        } else {
            const err = await resp.json().catch(() => ({}));
            if (status) { status.style.color = '#f87171'; status.textContent = (err.detail || `Failed (HTTP ${resp.status})`) + ' — try "Open in Teams".'; }
        }
    } catch (e) {
        if (status) { status.style.color = '#f87171'; status.textContent = 'Error: ' + String(e.message || e) + ' — try "Open in Teams".'; }
    }
}
function phoneContact(phone) {
    if (!phone) return;
    window.location.href = `tel:${phone.replace(/\s+/g, '')}`;
}
function emailContact(email) {
    if (!email) return;
    // Open the in-app Outlook compose modal (sends via /api/outlook/send)
    // pre-filled with the recipient, instead of launching the mailto: handler.
    const form = document.getElementById('compose-form');
    if (form) form.reset();
    const toEl = document.getElementById('email-to');
    if (toEl) toEl.value = email;
    const modal = document.getElementById('compose-modal');
    if (modal) modal.classList.remove('hidden');
    const subjEl = document.getElementById('email-subject');
    if (subjEl) subjEl.focus();
}

let _editingContactId = null;

function openAddContact() {
    _editingContactId = null;
    const title = document.getElementById('contact-modal-title');
    if (title) title.textContent = '👥 Add Contact';
    const dn = document.getElementById('contact-display-name');
    const n = document.getElementById('contact-name');
    const e = document.getElementById('contact-email');
    const p = document.getElementById('contact-phone');
    const im = document.getElementById('contact-im');
    const s = document.getElementById('contact-status');
    const h = document.getElementById('contact-email-hint');
    if (dn) dn.value = '';
    if (n) n.value = '';
    if (e) e.value = '';
    if (p) p.value = '';
    if (im) im.value = '';
    if (s) { s.textContent = ''; s.style.color = 'var(--text-muted)'; }
    if (h) h.textContent = '';
    hideContactResults();
    const modal = document.getElementById('add-contact-modal');
    if (modal) modal.classList.remove('hidden');
    if (n) setTimeout(() => n.focus(), 50);
}

// Open the modal pre-filled to edit an existing contact (all fields editable).
function openEditContact(id) {
    const c = (window._people || []).find(x => x.id === id);
    if (!c) return;
    _editingContactId = id;
    const title = document.getElementById('contact-modal-title');
    if (title) title.textContent = '✎ Edit Contact';
    const dn = document.getElementById('contact-display-name');
    const n = document.getElementById('contact-name');
    const e = document.getElementById('contact-email');
    const p = document.getElementById('contact-phone');
    const im = document.getElementById('contact-im');
    const s = document.getElementById('contact-status');
    if (dn) dn.value = c.name || '';
    if (n) n.value = '';
    if (e) e.value = c.email || '';
    if (p) p.value = c.phone || '';
    if (im) im.value = c.im || '';
    if (s) { s.textContent = ''; s.style.color = 'var(--text-muted)'; }
    hideContactResults();
    const modal = document.getElementById('add-contact-modal');
    if (modal) modal.classList.remove('hidden');
    if (dn) setTimeout(() => { dn.focus(); dn.select(); }, 50);
}

// Debounced live directory search as the user types a name/alias.
let _contactSearchTimer = null;
let _contactSearchSeq = 0;
function scheduleContactSearch() {
    if (_contactSearchTimer) clearTimeout(_contactSearchTimer);
    const q = (document.getElementById('contact-name')?.value || '').trim();
    if (q.length < 2) { hideContactResults(); return; }
    _contactSearchTimer = setTimeout(() => runContactSearch(q, false), 350);
}

function hideContactResults() {
    const box = document.getElementById('contact-results');
    if (box) { box.classList.add('hidden'); box.innerHTML = ''; }
}

// Explicit "Search" button / Enter.
async function resolveContact() {
    const q = (document.getElementById('contact-name')?.value || '').trim();
    if (!q) { const s = document.getElementById('contact-status'); if (s) s.textContent = 'Enter a name or alias first'; return; }
    await runContactSearch(q, true);
}

async function runContactSearch(query, explicit) {
    const status = document.getElementById('contact-status');
    const seq = ++_contactSearchSeq;
    if (status && explicit) { status.style.color = 'var(--text-muted)'; status.textContent = 'Searching your contacts…'; }
    try {
        const resp = await fetch(`/api/people/search?q=${encodeURIComponent(query)}`);
        const d = await resp.json();
        if (seq !== _contactSearchSeq) return; // a newer keystroke superseded this
        const people = d.people || [];
        renderContactResults(people);
        if (status) {
            if (people.length) { status.style.color = 'var(--text-muted)'; status.textContent = `${people.length} match${people.length === 1 ? '' : 'es'} — click one, or type an email manually.`; }
            else if (explicit) { status.style.color = 'var(--text-muted)'; status.textContent = 'No match — try their alias (e.g. danderse), the exact full name, or enter the email manually.'; }
            else { status.textContent = ''; }
        }
    } catch (e) {
        if (seq !== _contactSearchSeq) return;
        if (status && explicit) { status.style.color = '#f87171'; status.textContent = 'Search failed — enter the email manually.'; }
    }
}

function renderContactResults(people) {
    const box = document.getElementById('contact-results');
    if (!box) return;
    if (!people.length) { hideContactResults(); return; }
    box.innerHTML = people.map(p => {
        const sub = [p.jobTitle, p.department].filter(Boolean).join(' · ');
        return `<div onclick="pickContactResult('${escJs(p.name)}','${escJs(p.email)}')"
             style="padding:7px 10px;cursor:pointer;border-bottom:1px solid var(--border)"
             onmouseover="this.style.background='var(--bg-hover,rgba(255,255,255,0.06))'"
             onmouseout="this.style.background='transparent'">
            <div style="font-size:13px;font-weight:500">${_escHtml(p.name)}</div>
            <div style="font-size:11px;color:var(--text-muted)">${_escHtml(p.email)}${sub ? ' — ' + _escHtml(sub) : ''}</div>
        </div>`;
    }).join('');
    box.classList.remove('hidden');
}

function pickContactResult(name, email) {
    const dn = document.getElementById('contact-display-name');
    const e = document.getElementById('contact-email');
    if (e) e.value = email || '';
    // Only fill the display name if the user hasn't already set one, so a
    // manually-typed name (e.g. "Heather Poulsen") is never clobbered.
    if (dn && !dn.value.trim()) dn.value = name || '';
    hideContactResults();
    const status = document.getElementById('contact-status');
    if (status) { status.style.color = '#34d399'; status.textContent = `Selected: ${email}`; }
}

async function saveContact() {
    const name = (document.getElementById('contact-display-name')?.value || '').trim();
    const email = (document.getElementById('contact-email')?.value || '').trim();
    const phone = (document.getElementById('contact-phone')?.value || '').trim();
    const im = (document.getElementById('contact-im')?.value || '').trim();
    const status = document.getElementById('contact-status');
    if (!email || !email.includes('@')) {
        if (status) { status.style.color = '#f87171'; status.textContent = 'A valid email address is required.'; }
        return;
    }
    const external = !/@microsoft\.com$/i.test(email);
    const editing = _editingContactId;
    try {
        const resp = await fetch(editing ? `/api/people/${encodeURIComponent(editing)}` : '/api/people', {
            method: editing ? 'PUT' : 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name, email, external, phone, im }),
        });
        if (!resp.ok) {
            const err = await resp.json().catch(() => ({}));
            throw new Error(err.detail || `HTTP ${resp.status}`);
        }
        _editingContactId = null;
        closeModal('add-contact-modal');
        showToast(editing ? 'Contact updated' : 'Contact added');
        loadPeople();
    } catch (e) {
        if (status) { status.style.color = '#f87171'; status.textContent = String(e.message || e); }
    }
}

async function deleteContact(id) {
    if (!id) return;
    try {
        const resp = await fetch(`/api/people/${encodeURIComponent(id)}`, { method: 'DELETE' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        window._people = (window._people || []).filter(c => c.id !== id);
        renderPeople(window._people);
        // Backend purges the contact from any groups; re-render so member
        // counts/lists drop it (renderGroups filters unknown ids too).
        renderGroups(window._groups);
        showToast('Contact removed');
    } catch (e) {
        showToast('Could not remove contact');
    }
}

// Drag-to-reorder for contact rows. Mirrors the Shortcuts tile: the drag gesture
// starts only from the ☰ handle so the row's edit/action buttons stay clickable.
// On drop, the new order is persisted server-side via /api/people/reorder.
function _wirePeopleDrag(container) {
    let draggedId = null;
    container.querySelectorAll('.people-row').forEach(row => {
        const handle = row.querySelector('.pc-drag-handle');
        if (handle) {
            handle.addEventListener('mousedown', () => { row.setAttribute('draggable', 'true'); });
            handle.addEventListener('mouseup', () => { row.removeAttribute('draggable'); });
        }
        row.addEventListener('dragstart', (e) => {
            draggedId = row.dataset.pcId;
            e.dataTransfer.effectAllowed = 'move';
            try { e.dataTransfer.setData('text/plain', draggedId); } catch {}
            row.style.opacity = '0.4';
        });
        row.addEventListener('dragend', () => {
            row.style.opacity = '';
            row.removeAttribute('draggable');
            container.querySelectorAll('.people-row').forEach(r => { r.style.borderTop = ''; r.style.borderBottom = ''; });
        });
        row.addEventListener('dragover', (e) => {
            e.preventDefault();
            e.dataTransfer.dropEffect = 'move';
            const rect = row.getBoundingClientRect();
            const before = (e.clientY - rect.top) < rect.height / 2;
            row.style.borderTop = before ? '2px solid #34d399' : '';
            row.style.borderBottom = before ? '' : '2px solid #34d399';
        });
        row.addEventListener('dragleave', () => { row.style.borderTop = ''; row.style.borderBottom = ''; });
        row.addEventListener('drop', (e) => {
            e.preventDefault();
            const rect = row.getBoundingClientRect();
            const before = (e.clientY - rect.top) < rect.height / 2;
            const targetId = row.dataset.pcId;
            const dragId = draggedId || (e.dataTransfer && e.dataTransfer.getData('text/plain'));
            _reorderContact(dragId, targetId, before);
        });
    });
}

function _reorderContact(dragId, targetId, placeBefore) {
    if (!dragId || dragId === targetId) return;
    const list = window._people || [];
    const from = list.findIndex(c => c.id === dragId);
    if (from === -1) return;
    const [moved] = list.splice(from, 1);
    let to = list.findIndex(c => c.id === targetId);
    if (to === -1) { list.splice(from, 0, moved); return; }
    if (!placeBefore) to += 1;
    list.splice(to, 0, moved);
    window._people = list;
    renderPeople(list);
    // Persist the new order (fire-and-forget; UI already reflects it).
    fetch('/api/people/reorder', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ ids: list.map(c => c.id) }),
    }).catch(() => showToast('Could not save new order'));
}

// ── People groups: manual collections for group chat / call / email ─────────
// Groups live server-side (groups.json) as {id, name, memberIds:[contactId]}.
// Members reference contacts by id, so a group's chat/call/email actions resolve
// each member's live email/IM from window._people. Group chat & call use Teams
// multi-user deep links (SendMessageToUser is single-recipient only); group
// email reuses the in-app Outlook compose modal with a comma-separated To.
const _expandedGroups = {};

function _contactById(id) { return (window._people || []).find(c => c.id === id); }

function _groupMembers(groupId) {
    const g = (window._groups || []).find(x => x.id === groupId);
    if (!g) return [];
    return (g.memberIds || []).map(_contactById).filter(Boolean);
}

async function loadGroups() {
    try {
        const resp = await fetch('/api/people/groups');
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        window._groups = data.groups || [];
    } catch (e) {
        window._groups = window._groups || [];
    }
    renderGroups(window._groups);
}

function renderGroups(groups) {
    const el = document.getElementById('people-groups');
    if (!el) return;
    if (!groups || !groups.length) { el.innerHTML = ''; return; }
    const actBtn = 'background:none;border:none;cursor:pointer;font-size:0.95rem;flex-shrink:0;padding:2px 4px';
    el.innerHTML = groups.map(g => {
        const members = (g.memberIds || []).map(_contactById).filter(Boolean);
        const count = members.length;
        const expanded = !!_expandedGroups[g.id];
        const gid = escAttr(g.id);
        const gidJs = escJs(g.id);
        const memberRows = expanded ? members.map(m => `
            <div style="display:flex;align-items:center;gap:6px;padding:2px 6px 2px 34px;font-size:0.75rem;color:var(--text-muted)">
                <span class="truncate" style="flex:1;min-width:0">${_escHtml(m.name || m.email)}</span>
                <button onclick="removeGroupMember('${gidJs}','${escJs(m.id)}');event.stopPropagation()" title="Remove from group"
                    style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.7rem;padding:0 2px">✕</button>
            </div>`).join('') : '';
        return `
        <div class="people-group" data-group-id="${gid}">
            <div class="mail-item group-row" data-group-id="${gid}" style="display:flex;align-items:center;gap:8px;background:rgba(129,140,248,0.07)">
                <button onclick="toggleGroup('${gidJs}')" title="${expanded ? 'Collapse' : 'Expand'}"
                    style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.75rem;flex-shrink:0;width:14px;padding:0">${expanded ? '▾' : '▸'}</button>
                <button onclick="openGroupEdit('${gidJs}')" title="Rename / edit members"
                    style="flex:1;min-width:0;display:flex;align-items:center;gap:8px;background:none;border:none;color:var(--text-primary);cursor:pointer;text-align:left;padding:0">
                    <span style="width:26px;height:26px;border-radius:50%;background:rgba(129,140,248,0.18);color:#818cf8;display:inline-flex;align-items:center;justify-content:center;font-size:0.8rem;flex-shrink:0">👪</span>
                    <span class="truncate" style="flex:1;min-width:0;font-size:0.85rem;font-weight:500">${_escHtml(g.name)} <span style="color:var(--text-muted);font-size:0.7rem;font-weight:400">(${count})</span></span>
                </button>
                <button onclick="groupCall('${gidJs}');event.stopPropagation()" title="Call group on Teams" class="sc-action" style="${actBtn}">📞</button>
                <button onclick="groupChat('${gidJs}');event.stopPropagation()" title="Group chat on Teams" class="sc-action" style="${actBtn}">💬</button>
                <button onclick="groupEmail('${gidJs}');event.stopPropagation()" title="Email group in Outlook" class="sc-action" style="${actBtn}">✉️</button>
                <button onclick="deleteGroup('${gidJs}');event.stopPropagation()" title="Delete group" class="sc-action"
                    style="background:none;border:none;color:var(--text-muted);cursor:pointer;font-size:0.8rem;flex-shrink:0;padding:2px 4px"
                    onmouseover="this.style.color='#f87171'" onmouseout="this.style.color='var(--text-muted)'">✕</button>
            </div>
            ${memberRows}
        </div>`;
    }).join('');
    _wireGroupDrop(el);
}

function toggleGroup(id) {
    _expandedGroups[id] = !_expandedGroups[id];
    renderGroups(window._groups);
}

function _updateGroupLocal(group) {
    const list = window._groups || (window._groups = []);
    const i = list.findIndex(x => x.id === group.id);
    if (i >= 0) list[i] = group; else list.push(group);
    renderGroups(list);
}

async function newGroup() {
    const name = prompt('Group name:');
    if (name === null) return;
    const nm = name.trim();
    if (!nm) return;
    try {
        const resp = await fetch('/api/people/groups', {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name: nm }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        (window._groups || (window._groups = [])).push(data.group);
        _expandedGroups[data.group.id] = true;
        renderGroups(window._groups);
        showToast('Group created — drag contacts in, or click it to add members');
    } catch (e) {
        showToast('Could not create group');
    }
}

async function deleteGroup(id) {
    const g = (window._groups || []).find(x => x.id === id);
    if (!g) return;
    if (!confirm(`Delete group "${g.name}"? (Contacts are not removed.)`)) return;
    try {
        const resp = await fetch(`/api/people/groups/${encodeURIComponent(id)}`, { method: 'DELETE' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        window._groups = (window._groups || []).filter(x => x.id !== id);
        renderGroups(window._groups);
        showToast('Group removed');
    } catch (e) {
        showToast('Could not remove group');
    }
}

async function addGroupMember(groupId, contactId) {
    try {
        const resp = await fetch(`/api/people/groups/${encodeURIComponent(groupId)}/members`, {
            method: 'POST',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ contact_id: contactId }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        _expandedGroups[groupId] = true;
        _updateGroupLocal(data.group);
        const c = _contactById(contactId);
        showToast(`Added ${c ? (c.name || c.email) : 'contact'} to group`);
    } catch (e) {
        showToast('Could not add to group');
    }
}

async function removeGroupMember(groupId, contactId) {
    try {
        const resp = await fetch(`/api/people/groups/${encodeURIComponent(groupId)}/members/${encodeURIComponent(contactId)}`, { method: 'DELETE' });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        _updateGroupLocal(data.group);
    } catch (e) {
        showToast('Could not update group');
    }
}

function groupCall(id) {
    const members = _groupMembers(id);
    if (!members.length) { showToast('Add members to the group first'); return; }
    const users = members.map(m => m.im || m.email).filter(Boolean).map(encodeURIComponent).join(',');
    window.open(`https://teams.microsoft.com/l/call/0/0?users=${users}`, '_blank');
}

function groupChat(id) {
    const g = (window._groups || []).find(x => x.id === id);
    const members = _groupMembers(id);
    if (!members.length) { showToast('Add members to the group first'); return; }
    const users = members.map(m => m.im || m.email).filter(Boolean).map(encodeURIComponent).join(',');
    const topic = encodeURIComponent(g ? g.name : 'Group');
    window.open(`https://teams.microsoft.com/l/chat/0/0?users=${users}&topicName=${topic}`, '_blank');
}

function groupEmail(id) {
    const members = _groupMembers(id);
    if (!members.length) { showToast('Add members to the group first'); return; }
    const emails = members.map(m => m.email).filter(Boolean).join(', ');
    // Reuse the in-app Outlook compose modal (sends via /api/outlook/send).
    const form = document.getElementById('compose-form');
    if (form) form.reset();
    const toEl = document.getElementById('email-to');
    if (toEl) toEl.value = emails;
    const modal = document.getElementById('compose-modal');
    if (modal) modal.classList.remove('hidden');
    const subjEl = document.getElementById('email-subject');
    if (subjEl) subjEl.focus();
}

let _editingGroupId = null;
function openGroupEdit(id) {
    const g = (window._groups || []).find(x => x.id === id);
    if (!g) return;
    _editingGroupId = id;
    const titleEl = document.getElementById('group-edit-title');
    if (titleEl) titleEl.textContent = g.name || 'Edit Group';
    const nameEl = document.getElementById('group-name-input');
    if (nameEl) nameEl.value = g.name || '';
    const memberSet = new Set(g.memberIds || []);
    const listEl = document.getElementById('group-members-list');
    const contacts = window._people || [];
    if (listEl) {
        listEl.innerHTML = contacts.length
            ? contacts.map(c => `
                <label style="display:flex;align-items:center;gap:8px;padding:4px 6px;cursor:pointer;font-size:0.85rem">
                    <input type="checkbox" data-cid="${escAttr(c.id)}" ${memberSet.has(c.id) ? 'checked' : ''}>
                    <span class="truncate">${_escHtml(c.name || c.email)}</span>
                </label>`).join('')
            : '<p class="tile-placeholder" style="padding:8px">No contacts yet — add contacts first.</p>';
    }
    const modal = document.getElementById('group-edit-modal');
    if (modal) modal.classList.remove('hidden');
    if (nameEl) setTimeout(() => { nameEl.focus(); nameEl.select(); }, 50);
}

async function saveGroup() {
    if (!_editingGroupId) return;
    const name = (document.getElementById('group-name-input')?.value || '').trim();
    const checks = document.querySelectorAll('#group-members-list input[type=checkbox]');
    const member_ids = Array.from(checks).filter(c => c.checked).map(c => c.dataset.cid);
    try {
        const resp = await fetch(`/api/people/groups/${encodeURIComponent(_editingGroupId)}`, {
            method: 'PUT',
            headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ name, member_ids }),
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        _updateGroupLocal(data.group);
        closeModal('group-edit-modal');
        _editingGroupId = null;
        showToast('Group saved');
    } catch (e) {
        showToast('Could not save group');
    }
}

// Make group rows accept dropped contacts (drag a contact onto a group to add).
function _wireGroupDrop(container) {
    container.querySelectorAll('.group-row').forEach(row => {
        row.addEventListener('dragover', (e) => {
            e.preventDefault();
            e.dataTransfer.dropEffect = 'copy';
            row.style.outline = '2px dashed #818cf8';
            row.style.outlineOffset = '-2px';
        });
        row.addEventListener('dragleave', () => { row.style.outline = ''; });
        row.addEventListener('drop', (e) => {
            e.preventDefault();
            row.style.outline = '';
            const cid = e.dataTransfer && e.dataTransfer.getData('text/plain');
            const gid = row.dataset.groupId;
            if (cid && gid) addGroupMember(gid, cid);
        });
    });
}

async function refreshFiles() {
    const el = document.getElementById('files-list');
    if (!el) return;
    // Only show the loading placeholder on first load — otherwise re-render in
    // place so the tile doesn't flash on every wake/visibility refresh.
    if (!el.children.length || el.querySelector('.tile-placeholder')) {
        el.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading recent files…</p>';
    }
    try {
        const resp = await fetch('/api/files/recent');
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        const data = await resp.json();
        window._recentFiles = data.files || [];
        renderFiles(window._recentFiles);
    } catch (e) {
        // Only surface an error if the tile has no real content yet
        if (!el.children.length || el.querySelector('.tile-placeholder')) {
            el.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">Error loading files: ${e.message}</p>`;
        }
    }
}

function renderFiles(files) {
    const el = document.getElementById('files-list');
    if (!el) return;
    const hidden = _getHiddenFiles();
    const pinned = _getPinnedFiles();
    const pinnedPaths = new Set(pinned.map(p => p.path));
    const live = files || [];
    const liveByPath = {};
    live.forEach(f => { liveByPath[f.path] = f; });

    // Pinned files first (refreshed from live data when present), always shown.
    const pinnedDisplay = pinned.map(p => liveByPath[p.path] || p);
    // Then non-pinned, non-hidden recent files.
    const others = live.filter(f => !pinnedPaths.has(f.path) && !hidden.includes(f.path));
    const hiddenCount = live.filter(f => !pinnedPaths.has(f.path) && hidden.includes(f.path)).length;

    const displayList = pinnedDisplay.concat(others);
    window._filesDisplay = displayList;

    const hiddenFooter = hiddenCount > 0
        ? `<div style="text-align:center;padding:6px"><button onclick="showHiddenFilesModal()" style="background:none;border:none;color:#888;cursor:pointer;font-size:0.7rem">${hiddenCount} hidden file${hiddenCount > 1 ? 's' : ''} — manage</button></div>`
        : '';

    if (!displayList.length) {
        el.innerHTML = '<p class="tile-placeholder">No recent files</p>' + hiddenFooter;
        return;
    }

    el.innerHTML = displayList.map((f, i) => {
        const isPinned = pinnedPaths.has(f.path);
        const accent = isPinned ? 'border-left:2px solid #fbbf24;padding-left:6px;' : '';
        const pinBtn = `<button onclick="event.stopPropagation();togglePinDisp(${i})" title="${isPinned ? 'Unpin' : 'Pin to top'}" style="background:none;border:none;color:${isPinned ? '#fbbf24' : '#666'};cursor:pointer;font-size:0.75rem;padding:0 2px">📌</button>`;
        const hideBtn = isPinned ? '' : `<button onclick="event.stopPropagation();hideFileDisp(${i})" title="Hide this file" style="background:none;border:none;color:#666;cursor:pointer;font-size:0.7rem;padding:0 2px">✕</button>`;
        return `
            <div class="mail-item" onclick="openFileDisp(${i})" title="${escHtml(f.path)}" style="cursor:pointer;${accent}">
                <div class="flex justify-between items-start">
                    <div class="mail-from" style="min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${_fileBadge(f.ext)}${escHtml(f.name)}</div>
                    <span style="display:flex;align-items:center;gap:6px;white-space:nowrap;flex-shrink:0">
                        <span style="color:#888;font-size:0.7rem">${_fileTimeAgo(f.modified)}</span>
                        ${pinBtn}
                        <button onclick="event.stopPropagation();revealFileDisp(${i})" title="Show in folder" style="background:none;border:none;color:#666;cursor:pointer;font-size:0.75rem;padding:0 2px">📁</button>
                        ${hideBtn}
                    </span>
                </div>
                <div class="mail-preview" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${escHtml(f.dir)}</div>
            </div>`;
    }).join('') + hiddenFooter;
}

function openFileIdx(i) { const f = window._recentFiles[i]; if (f) openFilePath(f.path); }
function revealFileIdx(i) { const f = window._recentFiles[i]; if (f) revealFilePath(f.path); }
function hideFileIdx(i) { const f = window._recentFiles[i]; if (f) hideFile(f.path); }
function unhideFileByIdx(i) { const f = window._recentFiles[i]; if (f) unhideFile(f.path); }

async function openFilePath(path) {
    try {
        const resp = await fetch('/api/files/open', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ path })
        });
        if (!resp.ok) throw new Error(`HTTP ${resp.status}`);
        showToast('Opening…');
    } catch (e) { showToast('Could not open file'); }
}
async function revealFilePath(path) {
    try {
        await fetch('/api/files/reveal', {
            method: 'POST', headers: { 'Content-Type': 'application/json' },
            body: JSON.stringify({ path })
        });
    } catch (e) { showToast('Could not reveal file'); }
}

function showHiddenFilesModal() {
    const hidden = _getHiddenFiles();
    const hiddenFiles = (window._recentFiles || []).filter(f => hidden.includes(f.path));
    const body = document.getElementById('hidden-files-body');
    if (!hiddenFiles.length) { closeModal('hidden-files-modal'); return; }
    body.innerHTML = hiddenFiles.map(f => {
        const idx = window._recentFiles.indexOf(f);
        return `
            <div class="mail-item" style="display:flex;justify-content:space-between;align-items:center">
                <div style="flex:1;min-width:0">
                    <div class="mail-from" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${_fileBadge(f.ext)}${escHtml(f.name)}</div>
                    <div class="mail-preview" style="overflow:hidden;text-overflow:ellipsis;white-space:nowrap">${escHtml(f.dir)}</div>
                </div>
                <button onclick="unhideFileByIdx(${idx})" class="btn-sm" style="font-size:0.7rem;padding:2px 8px;flex-shrink:0">Restore</button>
            </div>`;
    }).join('');
    body.innerHTML += `<div style="text-align:center;padding:8px"><button onclick="unhideAllFiles()" class="btn-sm" style="font-size:0.7rem">Restore All</button></div>`;
    document.getElementById('hidden-files-modal').classList.remove('hidden');
}
