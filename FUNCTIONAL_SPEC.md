# Daily Hub Functional Specification

## 1. Purpose

Daily Hub is a local-first personal command center for Microsoft 365 work. It brings Outlook, Teams, calendar context, tasks, recent files, people, shortcuts, scratchpad notes, Copilot/Scout skills, AI-assisted replies, privacy controls, and trust/data visibility into one local web app.

The app is designed for day-to-day productivity, customer/meeting preparation, quick communication, and safe screen sharing.

## 2. Product principles

- **Local-first:** Daily Hub runs locally on the user's machine and stores runtime preferences locally.
- **Review-first AI:** AI may draft, rewrite, or suggest, but user approval is required before sending.
- **Privacy-aware by default:** The app exposes work data, so it must provide clear privacy and trust controls.
- **M365-aware:** Outlook, Teams, calendar, and recent file experiences should work with the user's Microsoft 365 context.
- **Screen-share friendly:** Sensitive content can be hidden quickly without destroying user layout or data.
- **Configurable workspace:** The dashboard layout should adapt to the user's preferred daily workflow.

## 3. Application structure

Daily Hub runs as a local Node.js web app.

- **Local URL:** `http://127.0.0.1:5050`
- **Main entry point:** `server.js`
- **Frontend:** `public/index.html`, `public/app.js`, `public/styles.css`
- **Local runtime data:** `data/`
- **Configuration:** `config.json`
- **Startup scripts:** `start-daily-hub.cmd`, `start-daily-hub.vbs`

## 4. Major views

### 4.1 Dashboard

The Dashboard is the main working surface. It contains user-configurable tiles for:

- Outlook
- Teams
- Today
- People
- Shortcuts
- Scratchpad
- Recent Files

Dashboard tiles can be:

- moved on a snap-to-grid canvas
- resized
- minimized/collapsed
- restored
- reset to default positions

The Dashboard supports named layout presets.

### 4.2 Skills

The Skills page is a tile-based skill launcher.

Default behavior:

- Skills page starts blank.
- User adds skill tiles from a picker.
- Added skill tiles persist locally.
- Skill tiles can be resized and reordered.
- Skill tile names are inferred from skill slugs, e.g. `blog-from-transcript` becomes **Blog From Transcript**.

Each skill tile supports:

- choosing runtime: Copilot CLI or Scout invocation
- optional file path
- optional context/instructions
- launch action

### 4.3 Trust

The Trust page explains what data Daily Hub displays, stores, and sends to AI-backed operations.

It includes:

- data inventory by feature area
- local files summary
- sensitivity/risk notes
- local data export
- local data clear controls

## 5. Header controls

The title bar includes:

- **Dashboard** view switch
- **Skills** view switch
- **Trust** view switch
- **Layout selector**
- **+** to create a new dashboard layout
- **Privacy Mode**
- **Reset Dashboard**
- **Refresh all tiles**
- **Theme**
- **AI Reply Settings**

The title bar should remain compact and avoid excessive buttons.

## 6. Dashboard layouts

Daily Hub supports multiple dashboard layouts, similar conceptually to Windows virtual desktops.

Each layout stores:

- tile positions
- tile sizes
- minimized/collapsed state

Behavior:

- One default layout exists initially.
- The default layout can be renamed.
- The `+` button creates a new layout from the current arrangement.
- Users can switch layouts from the Layout dropdown.
- Users can rename, delete, or reset the current layout.
- Skills layout is independent from Dashboard layouts.

## 7. Privacy Mode

Privacy Mode hides sensitive tile content for screen sharing.

When enabled, sensitive areas display placeholder messages instead of blurred text.

Hidden areas include:

- Outlook list
- Teams chats
- Teams channels
- Teams conversation pane
- People
- Recent Files
- Today's meetings
- Tomorrow prep

Examples:

- **Outlook hidden in Privacy Mode**
- **Recent Files hidden in Privacy Mode**
- **Teams conversation hidden in Privacy Mode**

Privacy Mode does not delete data or change layouts.

## 8. Outlook tile

### 8.1 Inbox display

The Outlook tile shows recent inbox messages.

For each email, the tile may display:

- sender
- received time
- subject
- preview
- AI recommendation
- action buttons

If the inbox is empty, Daily Hub rotates friendly Inbox Zero messages, such as:

- **Inbox Zero Achieved**
- **Enjoy your empty Inbox**
- **No mail waiting. Nice work.**

### 8.2 Email open behavior

Clicking an email opens an in-app modal reader.

The modal shows:

- sender
- subject
- received date/time
- body
- Reply
- Reply All
- Forward
- Open in Outlook

### 8.3 Compose and send

Outlook supports:

- new email
- reply
- reply all
- forward
- AI rewrite before sending

Email sending uses Outlook desktop automation for explicit user-initiated sends to avoid WorkIQ command-line JSON parsing issues.

### 8.4 Meeting requests

Meeting requests should behave like Outlook meeting requests.

For meeting request messages, Outlook shows:

- meeting title
- meeting day/time
- Accept
- Maybe / Tentative
- Decline

Opening a meeting request modal should also show:

- meeting title
- meeting day/time
- Accept
- Maybe
- Decline

Responding to a meeting opens a response modal.

For each response type, the modal supports:

- with reply
- without reply
- optional reply message

After successful response:

- meeting request is removed from inbox where possible
- Outlook tile refreshes
- Today tile refreshes

### 8.5 Meeting cancellations

Meeting cancellations should show a cancellation-specific action.

Expected behavior:

- show cancellation state
- allow removing or processing the canceled meeting
- refresh Outlook and Today after action

### 8.6 AI email recommendations

Daily Hub recommends actions for emails:

- Delete
- Action
- Move
- Read

Each recommendation includes a brief reason.

If a recommendation is wrong, the user can teach why.

Feedback is stored locally and used in future recommendation prompts.

## 9. Teams tile

### 9.1 Chats

Teams shows actual recent Teams chat threads using the local Teams agency path.

Chats should:

- appear most recent first
- include 1:1 chats, group chats, and meeting chats
- be collapsible to make channels easier to access
- support pinning conversations to the top
- open the thread in the reading pane when clicked

### 9.2 Teams reading pane

Selecting a chat opens its recent thread in the right pane.

The reading pane shows:

- sender
- message time
- message body
- reply action

### 9.3 Quick AI chat compose

Teams supports free-text command-style compose.

Example:

`send message to Aaron Hamilton asking about his weekend`

Expected behavior:

1. Resolve recipient.
2. Ask AI to draft a natural message in the user's voice.
3. Open the chat compose modal.
4. Let the user review/edit.
5. Send only after approval.

### 9.4 Followed channels

The user can choose which Teams channels to sync into Daily Hub.

Channel picker behavior:

- searchable
- grouped by Team
- collapsible Team sections
- multi-select checkboxes
- followed channel choices persist locally

### 9.5 Channel threads

The channel list shows summaries.

Clicking a channel thread opens:

- root post
- all available replies
- reply button

AI Compose for channel replies should read the whole thread and draft an actual answer. It should not merely reword the original question.

## 10. Today tile

The Today tile provides daily context.

Sections:

- today's meetings
- prep for tomorrow
- tasks

### 10.1 Today's meetings

Meeting rows show:

- subject
- local time
- all-day state
- OOF/vacation entries
- conflict highlight when overlapping timed meetings exist

Hover actions:

- Join
- Chat
- Open

Buttons appear only when the relevant meeting link exists.

### 10.2 Prep for tomorrow

Prep for tomorrow should generate focused bullets for actual meetings.

It should skip:

- OOF
- vacation
- all-day holds
- non-meeting blocks

Each prep item should identify what the user should review, decide, ask, or prepare.

### 10.3 Tasks

Tasks are stored locally.

Supported task actions:

- add task
- mark done
- reopen
- delete

## 11. People tile

People shows a compact list of contacts.

For each person:

- display name
- email
- Email action
- Chat action

People can be reordered using a hover drag handle.

Email and Chat actions open in-app modals rather than launching external apps directly.

## 12. Shortcuts tile

Shortcuts can launch:

- local apps
- local files
- local shortcuts
- URLs

Features:

- add shortcut manually
- browse for local file/app target
- edit shortcut
- remove shortcut
- reorder shortcuts with drag handle
- show default/associated icon where possible

URL shortcuts open directly in the browser.

Local app shortcuts are launched through the local server.

## 13. Scratchpad tile

Scratchpad supports persistent local quick notes.

Supported actions:

- add note
- edit note
- delete note

Notes are stored locally.

## 14. Recent Files tile

Recent Files shows Microsoft 365 files only.

Expected file types:

- Word
- Excel
- PowerPoint

Recent Files excludes:

- SharePoint `.aspx` status pages
- non-document links
- noisy local temp files

Supported actions:

- open file/link
- pin file
- hide file
- restore hidden files

Privacy Mode hides the entire Recent Files list.

## 15. AI Reply Settings

AI reply automation supports staged trust.

Modes:

- Off
- Suggest for review
- Auto-send later / disabled by default

Default behavior is review-first.

No AI-generated message should be sent without user approval unless the user explicitly enables a future auto-send mode.

## 16. Trust and data handling

Daily Hub may display or store sensitive data, including EUPII and business-sensitive content.

Sensitive areas include:

- Outlook subjects, senders, recipients, bodies
- Teams chat/channel messages
- People names/emails
- Recent file names/paths/URLs
- Calendar titles and OOF/vacation details
- AI teaching feedback

Runtime data is local and must not be committed.

Git should exclude:

- `.env`
- token caches
- logs
- `data/*`
- local runtime files

## 17. Nonfunctional requirements

### 17.1 Stability

- Core tiles should remain usable even if one integration fails.
- AI failures should not break reading or manual send flows.
- Errors should surface clearly in the UI.
- Long operations should not leave buttons stuck indefinitely.

### 17.2 Performance

- Avoid unnecessary repeated M365 calls.
- Cache where reasonable.
- Keep UI responsive while background data refreshes.

### 17.3 Security and privacy

- Do not commit runtime data or secrets.
- Make privacy controls obvious.
- Keep user approval in front of outbound messages.
- Do not expose private calendar/email/chat details in outbound content unless the user explicitly sends them.

### 17.4 Maintainability

- Keep app structure simple.
- Prefer clear local files over hidden state.
- Document data files and their purpose.
- Keep feature behavior discoverable from UI labels.

## 18. Current open risks / follow-ups

- Meeting request handling depends on matching message requests to calendar events; all-day and forwarded requests need robust matching.
- Teams channel replies depend on available agency/Graph responses.
- Some integrations can be affected by WorkIQ policy allowlists.
- Shortcut launching differs between URLs, GUI apps, and console apps.
- AI prompts must be kept narrow to avoid leaking or overusing sensitive context.

