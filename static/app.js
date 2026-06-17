/* Daily Hub — Frontend Logic */

// ─── Auth ─────────────────────────────────────────────────
async function checkAuth() {
    try {
        const resp = await fetch('/auth/status');
        const data = await resp.json();
        const statusEl = document.getElementById('auth-status');
        const btnEl = document.getElementById('auth-btn');
        statusEl.textContent = data.crm_authenticated
            ? `● ${data.az_user || 'Connected'}`
            : '● Outlook only (CRM: run az login)';
        statusEl.classList.add('text-green-300');
        btnEl.classList.add('hidden');
        loadAllData();
        connectSSE();
    } catch (e) {
        console.error('Auth check failed:', e);
    }
}

// Auth handled by Azure CLI — no browser login needed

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
        list.innerHTML = '<p class="text-gray-500 text-sm p-4">No messages</p>';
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
    try { return JSON.parse(localStorage.getItem('agent-hub-hidden-sessions') || '[]'); } catch { return []; }
}
function hideSession(sessionId) {
    const hidden = _getHiddenSessions();
    if (!hidden.includes(sessionId)) hidden.push(sessionId);
    localStorage.setItem('agent-hub-hidden-sessions', JSON.stringify(hidden));
    launchCopilotCLI();  // refresh the list
}
function unhideSession(sessionId) {
    let hidden = _getHiddenSessions();
    hidden = hidden.filter(id => id !== sessionId);
    localStorage.setItem('agent-hub-hidden-sessions', JSON.stringify(hidden));
    showHiddenSessionsModal();  // refresh manage modal
    launchCopilotCLI();  // refresh main list behind modal
}
function unhideAllSessions() {
    localStorage.removeItem('agent-hub-hidden-sessions');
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
            showToast(`Launched ${skill} in terminal`);
        } else {
            const err = await resp.json();
            showToast(`Failed: ${err.detail || 'Unknown error'}`);
        }
    } catch (e) {
        showToast(`Error launching skill: ${e.message}`);
    }
}

function openCrmRecord(idx) {
    const r = window._crmRequests[idx];
    if (!r) return;
    const modal = document.getElementById('crm-detail-modal');
    const content = document.getElementById('crm-detail-body');

    const displayTitle = (r.title || '').replace(/^CxE Security\s*[-–—]\s*Customer Assistance\s*[-–—]?\s*/i, '').trim() || r.title;

    content.innerHTML = `
        <div style="border-bottom:1px solid rgba(255,255,255,0.1);padding-bottom:12px;margin-bottom:12px">
            <div style="font-size:1.1rem;font-weight:600;margin-bottom:8px">${escHtml(displayTitle)}</div>
            <div style="display:flex;gap:12px;flex-wrap:wrap;align-items:center;margin-bottom:8px">
                ${r.region ? `<span style="background:rgba(96,165,250,0.15);color:#60a5fa;padding:2px 8px;border-radius:4px;font-size:0.8rem;font-weight:500">🌐 ${escHtml(r.region)}</span>` : ''}
                ${r.status ? `<span style="background:rgba(0,120,212,0.15);color:#60a5fa;padding:2px 8px;border-radius:4px;font-size:0.8rem">${escHtml(r.status)}</span>` : ''}
                ${r.request_type ? `<span style="background:rgba(147,51,234,0.15);color:#c084fc;padding:2px 8px;border-radius:4px;font-size:0.8rem">${escHtml(r.request_type)}</span>` : ''}
            </div>
        </div>
        <div style="display:grid;grid-template-columns:auto 1fr;gap:6px 16px;font-size:0.85rem;margin-bottom:16px">
            <span style="color:#888">Customer</span><span>${escHtml(r.customer || 'N/A')}</span>
            <span style="color:#888">Requestor</span><span>${escHtml(r.requestor || 'N/A')}</span>
            <span style="color:#888">Region</span><span>${escHtml(r.region || 'N/A')}</span>
            <span style="color:#888">Created</span><span>${formatTime(r.created)}</span>
            ${r.license_type ? `<span style="color:#888">License</span><span>${escHtml(r.license_type)}</span>` : ''}
            ${r.deploy_intent ? `<span style="color:#888">Deploy Intent</span><span>${escHtml(r.deploy_intent)}</span>` : ''}
        </div>
        ${r.description ? `<div style="border-top:1px solid rgba(255,255,255,0.1);padding-top:12px;margin-bottom:16px;flex:1;min-height:0;display:flex;flex-direction:column">
            <div style="color:#888;font-size:0.8rem;margin-bottom:4px;flex-shrink:0">Objective</div>
            <div style="font-size:0.85rem;color:#ccc;line-height:1.5;overflow-y:auto;flex:1;min-height:60px;max-height:40vh;padding-right:4px">${escHtml(r.description)}</div>
        </div>` : ''}
        <div style="display:flex;gap:8px;padding-top:12px;border-top:1px solid rgba(255,255,255,0.1);flex-shrink:0">
            ${r.url ? `<button onclick="window.open('${escHtml(r.url)}', '_blank')" class="btn-sm btn-primary">🔗 Open in CRM</button>` : ''}
            <button onclick="closeModal('crm-detail-modal'); analyzeCrmRequest(${idx})" class="btn-sm" style="background:rgba(147,51,234,0.2);color:#c084fc">🔍 Analyze</button>
        </div>
    `;
    modal.classList.remove('hidden');
}

function analyzeCrmRequest(idx) {
    const r = window._crmRequests[idx];
    if (!r) return;
    const context = [
        `Customer: ${r.customer || 'N/A'}`,
        `Title: ${r.title || 'N/A'}`,
        `Status: ${r.status || 'N/A'}`,
        `Region: ${r.region || 'N/A'}`,
        `Requestor: ${r.requestor || 'N/A'}`,
        `Request Type: ${r.request_type || 'N/A'}`,
        `License Type: ${r.license_type || 'N/A'}`,
        `Deploy Intent: ${r.deploy_intent || 'N/A'}`,
        `Description: ${r.description || 'N/A'}`,
        `URL: ${r.url || 'N/A'}`,
    ].join('\n');
    launchSkill('intune-cxe-request-analyzer', '', context);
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
    try { return JSON.parse(localStorage.getItem('agent-hub-hidden-chats') || '[]'); } catch { return []; }
}
function hideTeamsChat(chatId) {
    const hidden = _getHiddenChats();
    if (!hidden.includes(chatId)) hidden.push(chatId);
    localStorage.setItem('agent-hub-hidden-chats', JSON.stringify(hidden));
    _teamsLastJson = '';          // force re-render on next fetch
    refreshTeams(true);
}
function unhideAllTeamsChats() {
    localStorage.removeItem('agent-hub-hidden-chats');
    _teamsLastJson = '';          // force re-render on next fetch
    refreshTeams(true);
}
function unhideTeamsChat(chatId) {
    const hidden = _getHiddenChats().filter(id => id !== chatId);
    localStorage.setItem('agent-hub-hidden-chats', JSON.stringify(hidden));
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
        return `
        <div class="mail-item"${unread} onclick="showChatDetail('${escAttr(c.id)}', '${escAttr(c.topic)}')">
            <div class="flex justify-between items-start">
                <div class="mail-from">${typeIcon} ${escHtml(c.topic || 'Chat')}${c.has_unread ? ' <span style="color:#a78bfa;font-size:0.7rem">● new</span>' : ''}</div>
                <span style="display:flex;align-items:center;gap:6px;white-space:nowrap">
                    <span style="color:#888;font-size:0.7rem">${timeStr}</span>
                    <button onclick="event.stopPropagation();hideTeamsChat('${escAttr(c.id)}')" title="Hide this chat" style="background:none;border:none;color:#666;cursor:pointer;font-size:0.7rem;padding:0 2px">✕</button>
                </span>
            </div>
            <div class="mail-preview">${escHtml(c.last_from ? c.last_from + ': ' : '')}${escHtml(c.last_message || '')}</div>
        </div>`;
    }).join('');
    if (hiddenCount > 0) {
        list.innerHTML += `<div style="text-align:center;padding:6px"><button onclick="showHiddenChatsModal()" style="background:none;border:none;color:#888;cursor:pointer;font-size:0.7rem">${hiddenCount} hidden chat${hiddenCount > 1 ? 's' : ''} — manage</button></div>`;
    }
}

async function showChatDetail(chatId, topic) {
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
        const resp = await fetch(`/api/teams/chats/${encodeURIComponent(chatId)}/messages`);
        const data = await resp.json();
        const messages = data.messages || [];
        const errorMsg = data.error || null;
        let content;
        if (errorMsg && messages.length === 0) {
            content = `<div style="padding:24px;text-align:center">
                <p style="color:#fbbf24;margin-bottom:12px">${escHtml(errorMsg)}</p>
                <button onclick="showChatDetail('${escAttr(chatId)}', '${escAttr(topic)}')" class="btn-sm" style="background:rgba(255,255,255,0.1);color:#a78bfa;border:1px solid rgba(167,139,250,0.3)">↻ Retry</button>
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

        body.innerHTML = `
            <h3 style="margin-bottom:12px">${escHtml(topic || 'Chat')}</h3>
            <div style="max-height:400px;overflow-y:auto;border:1px solid rgba(255,255,255,0.08);border-radius:8px">
                ${content}
            </div>
            <div style="margin-top:12px;display:flex;gap:8px">
                <input type="text" id="teams-reply-input" placeholder="Type a message..." class="modal-input" style="margin:0;flex:1"
                                    autocomplete="off" onkeydown="if(event.key==='Enter'){sendTeamsMessage('${escAttr(chatId)}');}">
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

function escAttr(s) { return (s || '').replace(/'/g, "\\'").replace(/"/g, '&quot;'); }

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

// ─── CRM ──────────────────────────────────────────────────
async function refreshCRM() {
    const list = document.getElementById('crm-list');
    if (!list) return;  // CRM tile not present
    // Only show loading placeholder if tile is empty (avoid flicker on re-poll)
    if (!list.children.length || list.querySelector('.tile-placeholder')) {
        list.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading...</p>';
    }
    try {
        const resp = await fetch('/api/crm/requests?top=50');
        if (resp.status === 401) { list.innerHTML = '<p class="tile-placeholder">Sign in required</p>'; return; }
        const data = await resp.json();
        if (data.error) {
            list.innerHTML = `<div style="padding:20px 16px;text-align:center">
                <p style="color:#facc15;font-size:0.85rem;margin-bottom:8px">⚠ ${escHtml(data.error)}</p>
            </div>`;
            return;
        }
        renderCRM(data.requests);
    } catch (e) {
        // Only show error if tile has no real content yet (first load)
        if (!list.children.length || list.querySelector('.tile-placeholder')) {
            list.innerHTML = `<p style="color:#f87171;font-size:0.85rem;padding:16px">Error: ${e.message}</p>`;
        }
    }
}

function renderCRM(requests) {
    const list = document.getElementById('crm-list');
    const badge = document.getElementById('crm-badge');

    // Store all requests for filtering
    window._crmAllRequests = requests;

    if (requests.length > 0) {
        badge.textContent = requests.length;
        badge.classList.remove('hidden');
    } else {
        badge.classList.add('hidden');
    }

    // Build filter chips from available regions
    _buildCrmFilters(requests);

    // Apply current filter
    const activeFilter = document.querySelector('.crm-filter-chip.active');
    const filter = activeFilter ? activeFilter.dataset.filter : 'all';
    _renderCrmFiltered(filter);
}

function _buildCrmFilters(requests) {
    const container = document.getElementById('crm-filters');
    if (!container) return;
    const regions = [...new Set(requests.map(r => r.region).filter(Boolean))].sort();

    container.innerHTML = `
        <span style="font-size:0.7rem;color:#888">Filter:</span>
        <button class="crm-filter-chip active" data-filter="all" onclick="filterCRM('all')">All (${requests.length})</button>
        ${regions.map(reg => {
            const count = requests.filter(r => r.region === reg).length;
            return `<button class="crm-filter-chip" data-filter="region:${reg}" onclick="filterCRM('region:${escHtml(reg)}')">${escHtml(reg)} (${count})</button>`;
        }).join('')}
    `;
}

function filterCRM(filter) {
    // Update active chip
    document.querySelectorAll('.crm-filter-chip').forEach(c => c.classList.remove('active'));
    const chip = document.querySelector(`.crm-filter-chip[data-filter="${filter}"]`);
    if (chip) chip.classList.add('active');
    _renderCrmFiltered(filter);
}

function _renderCrmFiltered(filter) {
    const list = document.getElementById('crm-list');
    let requests = window._crmAllRequests || [];

    if (filter && filter !== 'all') {
        const [type, value] = filter.split(':');
        if (type === 'region') requests = requests.filter(r => r.region === value);
    }

    if (!requests.length) {
        list.innerHTML = '<p class="tile-placeholder">No matching requests</p>';
        return;
    }

    // Update stored requests so click handlers use filtered indices
    window._crmRequests = requests;

    list.innerHTML = requests.map((r, idx) => {
        const regionTag = r.region ? `(${r.region})` : '';
        const customerLabel = [regionTag, r.customer].filter(Boolean).join(' ');
        const displayTitle = (r.title || '').replace(/^CxE Security\s*[-–—]\s*Customer Assistance\s*[-–—]?\s*/i, '').trim() || r.title;
        return `
            <div class="crm-item" onclick="openCrmRecord(${idx})" style="cursor:pointer">
                <div class="flex justify-between items-start">
                    <div class="crm-title" style="flex:1">${escHtml(displayTitle)}</div>
                    ${r.status ? `<span class="crm-status" style="background:rgba(0,120,212,0.15);color:#60a5fa;margin-left:8px;white-space:nowrap">${escHtml(r.status)}</span>` : ''}
                </div>
                ${customerLabel ? `<div class="crm-customer" style="color:#60a5fa;font-size:0.8rem;margin-top:2px">👤 ${escHtml(customerLabel)}</div>` : ''}
                <div style="display:flex;gap:8px;margin-top:3px;flex-wrap:wrap;align-items:center">
                    <span class="crm-ticket">${formatTime(r.created)}</span>
                </div>
            </div>
        `;
    }).join('');
}

// ─── SSE (Server-Sent Events) ─────────────────────────────
let eventSource = null;

let _pollTimersStarted = false;

function connectSSE() {
    if (eventSource) eventSource.close();
    eventSource = new EventSource('/api/events');

    eventSource.addEventListener('update', (e) => {
        const data = JSON.parse(e.data);
        // Only show toast when genuinely new items arrive (not read/unread changes)
        if (data.new_count && data.new_count > 0) {
            showToast(`${data.agent}: ${data.new_count} new item(s)`);
        }
        // Always silently refresh the relevant panel
        if (data.agent === 'outlook') refreshOutlook();
        else if (data.agent === 'crm') refreshCRM();
    });

    eventSource.addEventListener('error', (e) => {
        const data = JSON.parse(e.data);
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
        setInterval(() => { refreshOutlook(); refreshCRM(); }, 60000);

        // Teams sync every 60s (SSE covers real-time updates)
        setInterval(refreshTeams, 60000);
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
                    else if (agent.name === 'crm') refreshCRM();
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
    refreshCRM();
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
const WS_KEY = 'agent-hub-workspace';
const WS_ASSIGN_KEY = 'agent-hub-ws-assign';
let _currentWorkspace = localStorage.getItem(WS_KEY) || 'dashboard';
let _wsSwitching = false;  // suppress layout saves during workspace transitions

function switchWorkspace(ws) {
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

    // Show/hide tiles and set positions in a single batch
    grid.batchUpdate();
    document.querySelectorAll('.grid-stack-item[data-workspace]').forEach(el => {
        const tileWsList = el.dataset.workspace.split(',').map(s => s.trim());
        if (tileWsList.includes(ws)) {
            el.style.display = '';
            const id = el.getAttribute('gs-id');
            const p = id && posMap[id];
            if (p) {
                grid.update(el, { x: p.x, y: Math.max(0, p.y), w: p.w || 2, h: p.h || 2, noMove: false, noResize: false });
            } else {
                grid.update(el, { noMove: false, noResize: false });
            }
        } else {
            el.style.display = 'none';
        }
    });
    grid.commit();
}

function _applyWorkspace(ws) {
    // Update button active states
    document.querySelectorAll('.ws-btn').forEach(btn => {
        btn.classList.toggle('ws-active', btn.dataset.ws === ws);
    });
    if (!grid) return;
    grid.batchUpdate();
    document.querySelectorAll('.grid-stack-item[data-workspace]').forEach(el => {
        const tileWsList = el.dataset.workspace.split(',').map(s => s.trim());
        if (tileWsList.includes(ws)) {
            el.style.display = '';
            grid.update(el, { noMove: false, noResize: false });
        } else {
            el.style.display = 'none';
        }
    });
    grid.commit();
}

// Apply saved workspace assignments from localStorage onto DOM
function _restoreWsAssignments() {
    const saved = JSON.parse(localStorage.getItem(WS_ASSIGN_KEY) || '{}');
    document.querySelectorAll('.grid-stack-item[data-workspace]').forEach(el => {
        const id = el.getAttribute('gs-id');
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
            _applyWorkspace(_currentWorkspace);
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
const LAYOUT_KEY_PREFIX = 'agent-hub-layout-v6-';
const ADDED_SKILLS_KEY = 'agent-hub-added-skills';
const REMOVED_TILES_KEY = 'agent-hub-removed-tiles';

function _wsLayoutKey(ws) { return LAYOUT_KEY_PREFIX + (ws || _currentWorkspace); }

function initGrid() {
    grid = GridStack.init({
        column: 7,
        cellHeight: 80,
        margin: 0,
        handle: '.drag-handle',
        animate: true,
        float: true,
        resizable: { handles: 'se,sw,e,w,s' },
    }, '#tile-grid');

    // First-run: hide CRM tile for new installs (no saved layout = new user)
    const FIRST_RUN_KEY = 'agent-hub-initialized';
    if (!localStorage.getItem(FIRST_RUN_KEY)) {
        localStorage.setItem(FIRST_RUN_KEY, '1');
        const defaultHidden = ['crm'];
        const existing = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
        const merged = [...new Set([...existing, ...defaultHidden])];
        localStorage.setItem(REMOVED_TILES_KEY, JSON.stringify(merged));
    }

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

    // Layout restore happens below, after workspace visibility is applied

    // Save layout on change — only visible tiles, per workspace
    grid.on('change', () => {
        if (_wsSwitching) return;  // don't save during workspace transitions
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
    });

    // Restore workspace assignments before applying workspace visibility
    _restoreWsAssignments();

    // Apply active workspace (suppress saves during init transition)
    _wsSwitching = true;
    _applyWorkspaceAndRestore(_currentWorkspace);
    _wsSwitching = false;
}

function resetLayout() {
    if (!confirm('Reset layout to defaults? This will remove all added skill tiles, custom positions, and workspace assignments.')) return;
    localStorage.removeItem(_wsLayoutKey('dashboard'));
    localStorage.removeItem(_wsLayoutKey('skills'));
    localStorage.removeItem(ADDED_SKILLS_KEY);
    localStorage.removeItem(REMOVED_TILES_KEY);
    localStorage.removeItem(WS_ASSIGN_KEY);
    localStorage.removeItem(WS_KEY);
    // Clean up old single-layout key if present
    localStorage.removeItem('agent-hub-layout-v5');
    location.reload();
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
    'crm': 'CRM Requests',
    'today': 'Today'
};

function _renderSkillList(skills) {
    const listEl = document.getElementById('add-agent-list');
    const removedTiles = JSON.parse(localStorage.getItem(REMOVED_TILES_KEY) || '[]');
    const query = (document.getElementById('add-agent-search').value || '').toLowerCase();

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

    const combined = removedHtml + skillsHtml;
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
        'meeting-to-fr': {
            title: 'Extract FRs from Meeting Transcript',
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

function refreshSkillTile(skillName) {
    // Clear the input field for the skill
    const inputField = document.getElementById(`skill-path-${skillName}`);
    if (inputField) {
        inputField.value = '';
        showToast(`Tile refreshed`);
    }
}

// ─── Tile Close Buttons ───────────────────────────────────
function addCloseButtons() {
    document.querySelectorAll('.tile-header').forEach(header => {
        if (header.querySelector('.tile-close')) return;
        const gridItem = header.closest('.grid-stack-item');
        if (!gridItem) return;

        // Workspace assign button
        const wsBtn = document.createElement('button');
        wsBtn.className = 'tile-ws-btn';
        wsBtn.innerHTML = '⊞';
        wsBtn.title = 'Assign to workspace';
        wsBtn.onclick = (e) => {
            e.stopPropagation();
            _showWsDropdown(gridItem, wsBtn);
        };
        header.appendChild(wsBtn);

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

const MINIMIZED_KEY = 'agent-hub-minimized';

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
    localStorage.setItem('agent-hub-theme', name);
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
        const active = localStorage.getItem('agent-hub-theme') || 'dark';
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
    const saved = localStorage.getItem('agent-hub-theme') || 'dark';
    // Migrate legacy 'light' value (old body.light class) — works as-is since 'light' is still a valid theme id
    setTheme(saved);
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', () => {
        if (localStorage.getItem('agent-hub-theme') === 'auto') setTheme('auto');
    });
}

// ─── Init ─────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
    // Clear old layout keys
    localStorage.removeItem('agent-hub-layout');
    localStorage.removeItem('agent-hub-layout-v2');
    localStorage.removeItem('agent-hub-layout-v3');
    localStorage.removeItem('agent-hub-layout-v4');
    initTheme();
    initGrid();
    addCloseButtons();
    restoreMinimizedState();
    checkAuth();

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

async function refreshToday() {
    const content = document.getElementById('today-content');
    content.innerHTML = '<p class="tile-placeholder" style="animation:pulse 1.5s infinite">Loading today\'s command center...</p>';
    
    try {
        const resp = await fetch('/api/outlook/today');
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
    if (data.todays_meetings && data.todays_meetings.length > 0) {
        const now = new Date();
        const meetingHtml = data.todays_meetings.map(m => {
            const start = new Date(m.start);
            const end = new Date(m.end);
            const isCurrent = now >= start && now <= end;
            const isNext = start > now && start - now < 60 * 60 * 1000; // within 1 hour
            
            const bgColor = isCurrent ? 'rgba(96,165,250,0.2)' : isNext ? 'rgba(250,204,21,0.2)' : 'rgba(255,255,255,0.05)';
            const label = isCurrent ? '▶ Now' : isNext ? '⏰ Soon' : '';
            
            return `
                <div style="padding:8px;background:${bgColor};border-radius:4px;margin-bottom:6px">
                    <div style="display:flex;justify-content:space-between;align-items:start">
                        <div style="font-weight:500;font-size:0.85rem">${escHtml(m.subject)}${label ? ` <span style="color:#60a5fa;font-size:0.7rem">${label}</span>` : ''}</div>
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
    if (data.next_workday_prep && data.next_workday_prep.length > 0) {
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
