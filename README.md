# Daily Hub

Daily Hub is a local-first command center for Outlook, Teams, recent files, Copilot skills, and AI-assisted replies.

Run:

```powershell
cd C:\Users\jolurie\DailyHub
node server.js
```

Open `http://localhost:5050`.

## Design principles

- Outlook background reads use WorkIQ/Microsoft Graph, not desktop Outlook COM.
- The browser receives updates through one server-side polling loop and Server-Sent Events.
- AI reply automation is phased: `off`, `suggest`, or future `auto`. The default is `suggest`, which fills an editable inline reply box and never sends without approval.
- The app keeps the same default origin, `localhost:5050`, so Edge site data and tile layout can remain stable.
