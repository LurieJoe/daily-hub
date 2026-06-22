"""Generate Excalidraw diagrams for Daily Hub documentation."""
import json
import os

DOCS = os.path.dirname(os.path.abspath(__file__))


def arch_diagram():
    els = []
    uid = [0]

    def nid(p="e"):
        uid[0] += 1
        return f"{p}{uid[0]}"

    def box(x, y, w, h, stroke, bg, sid=None, bound_text=None):
        i = sid or nid("box")
        el = {
            "type": "rectangle", "x": x, "y": y, "width": w, "height": h,
            "strokeColor": stroke, "backgroundColor": bg,
            "fillStyle": "solid" if bg == "transparent" else "hachure",
            "strokeWidth": 2, "roundness": {"type": 3}, "id": i,
        }
        if bound_text:
            el["boundElements"] = [{"type": "text", "id": bound_text}]
        els.append(el)
        return i

    def txt(x, y, w, h, text, size=14, sid=None, container=None, align="center", valign="middle"):
        i = sid or nid("txt")
        el = {
            "type": "text", "x": x, "y": y, "width": w, "height": h,
            "text": text, "fontSize": size, "fontFamily": 1,
            "strokeColor": "#000000", "id": i,
            "textAlign": align, "verticalAlign": valign,
        }
        if container:
            el["containerId"] = container
        els.append(el)
        return i

    def arrow(x1, y1, x2, y2, stroke="#495057", sb=None, eb=None):
        i = nid("arr")
        el = {
            "type": "arrow", "x": x1, "y": y1, "width": x2 - x1, "height": y2 - y1,
            "strokeColor": stroke, "strokeWidth": 2,
            "points": [[0, 0], [x2 - x1, y2 - y1]], "id": i,
        }
        if sb:
            el["startBinding"] = {"elementId": sb, "focus": 0, "gap": 4}
        if eb:
            el["endBinding"] = {"elementId": eb, "focus": 0, "gap": 4}
        els.append(el)

    # Title
    txt(50, 20, 600, 70, "Daily Hub \u2014 System Architecture", 28)

    # Browser Layer
    box(50, 100, 1300, 140, "#0078D4", "transparent")
    txt(60, 105, 300, 35, "\U0001f5a5\ufe0f Browser Dashboard", 16, align="left", valign="top")

    tiles = [
        "\U0001f4e7 Outlook\nInbox", "\U0001f4ac Teams\nChat",
        "\U0001f4c5 Today\nCommand Center", "\U0001f4c4 Recent\nFiles",
        "\u26a1 Skills\nLauncher", "\U0001f916 AI\nTriage",
    ]
    tile_ids = []
    for idx, t in enumerate(tiles):
        tx = 80 + idx * 210
        tid = nid("tile")
        ttid = nid("tiletxt")
        box(tx, 140, 180, 80, "#0078D4", "#CFE4FA", tid, ttid)
        txt(tx + 10, 150, 160, 60, t, 13, ttid, tid)
        tile_ids.append(tid)

    # FastAPI Layer
    box(50, 320, 1300, 160, "#107C10", "transparent")
    txt(60, 325, 400, 35, "\u2699\ufe0f FastAPI Server (localhost:5050)", 16, align="left", valign="top")

    routers = [
        "outlook_router\n(COM bridge)", "teams_router\n(MCP proxy)",
        "outlook_router\n(/today endpoint)", "files_router\n(local FS)",
        "skills_router\n(terminal launch)", "triage_engine\n(Copilot CLI)",
    ]
    router_ids = []
    for idx, r in enumerate(routers):
        rx = 80 + idx * 210
        rid = nid("router")
        rtid = nid("routertxt")
        box(rx, 360, 180, 80, "#107C10", "#DFF6DD", rid, rtid)
        txt(rx + 10, 370, 160, 60, r, 12, rtid, rid)
        router_ids.append(rid)

    # Backend Layer
    backends = [
        ("Desktop Outlook\n(pywin32 COM)", "#e67700", "#fff3bf"),
        ("agency.exe\n(MCP HTTP :9100)", "#e67700", "#fff3bf"),
        ("Calendar Agent\n(COM + AI)", "#5C2D91", "#E8DAEF"),
        ("Files Agent\n(Recent + OneDrive)", "#495057", "#dee2e6"),
        ("Windows Terminal\n(subprocess)", "#495057", "#dee2e6"),
        ("GitHub Copilot CLI\n(subprocess)", "#5C2D91", "#E8DAEF"),
    ]
    backend_ids = []
    for idx, (label, stroke, bg) in enumerate(backends):
        bx = 80 + idx * 210
        bid = nid("backend")
        btid = nid("backendtxt")
        box(bx, 560, 180, 80, stroke, bg, bid, btid)
        txt(bx + 10, 570, 160, 60, label, 12, btid, bid)
        backend_ids.append(bid)

    # Arrows
    for idx in range(6):
        cx = 170 + idx * 210
        arrow(cx, 220, cx, 360, "#495057", tile_ids[idx], router_ids[idx])
        arrow(cx, 440, cx, 560, "#495057", router_ids[idx], backend_ids[idx])

    txt(50, 680, 900, 35,
        "Colors: \U0001f7e6 Frontend  \U0001f7e9 Server  \U0001f7e7 External Services  \U0001f7ea AI/Intelligence  \u2b1c System",
        12, align="left")

    return {"type": "excalidraw", "version": 2, "source": "claude", "elements": els,
            "appState": {"viewBackgroundColor": "#ffffff"}}


def compose_flow():
    els = []
    uid = [0]

    def nid(p="e"):
        uid[0] += 1
        return f"{p}{uid[0]}"

    def box(x, y, w, h, stroke, bg, sid=None, bound_text=None):
        i = sid or nid("box")
        el = {
            "type": "rectangle", "x": x, "y": y, "width": w, "height": h,
            "strokeColor": stroke, "backgroundColor": bg,
            "fillStyle": "solid" if bg == "transparent" else "hachure",
            "strokeWidth": 2, "roundness": {"type": 3}, "id": i,
        }
        if bound_text:
            el["boundElements"] = [{"type": "text", "id": bound_text}]
        els.append(el)
        return i

    def diamond(x, y, w, h, stroke, bg, sid=None, bound_text=None):
        i = sid or nid("dia")
        el = {
            "type": "diamond", "x": x, "y": y, "width": w, "height": h,
            "strokeColor": stroke, "backgroundColor": bg,
            "fillStyle": "hachure", "strokeWidth": 2, "id": i,
        }
        if bound_text:
            el["boundElements"] = [{"type": "text", "id": bound_text}]
        els.append(el)
        return i

    def txt(x, y, w, h, text, size=14, sid=None, container=None, align="center", valign="middle"):
        i = sid or nid("txt")
        el = {
            "type": "text", "x": x, "y": y, "width": w, "height": h,
            "text": text, "fontSize": size, "fontFamily": 1,
            "strokeColor": "#000000", "id": i,
            "textAlign": align, "verticalAlign": valign,
        }
        if container:
            el["containerId"] = container
        els.append(el)
        return i

    def arrow(x1, y1, x2, y2, stroke="#495057"):
        els.append({
            "type": "arrow", "x": x1, "y": y1, "width": x2 - x1, "height": y2 - y1,
            "strokeColor": stroke, "strokeWidth": 2,
            "points": [[0, 0], [x2 - x1, y2 - y1]], "id": nid("arr"),
        })

    txt(50, 20, 700, 70, "Teams Compose \u2014 Natural Language Flow", 28)

    # User input
    t1 = nid(); t1t = nid()
    box(370, 100, 300, 60, "#0078D4", "#CFE4FA", t1, t1t)
    txt(380, 110, 280, 40, "User types natural language\ne.g. \"message Dan about project\"", 12, t1t, t1)

    arrow(520, 160, 520, 210)

    # Parse
    t2 = nid(); t2t = nid()
    box(400, 210, 240, 50, "#107C10", "#DFF6DD", t2, t2t)
    txt(410, 220, 220, 30, "Parse recipient + intent", 13, t2t, t2)

    arrow(520, 260, 520, 310)

    # Decision 1
    d1 = nid(); d1t = nid()
    diamond(420, 310, 200, 100, "#e67700", "#fff3bf", d1, d1t)
    txt(450, 340, 140, 40, "Recipient\nfound?", 13, d1t, d1)

    # NO → parse failed
    arrow(420, 360, 170, 360, "#D13438")
    txt(260, 330, 50, 30, "No", 12)
    pf = nid(); pft = nid()
    box(20, 330, 250, 70, "#D13438", "#FDE7E9", pf, pft)
    txt(30, 335, 230, 60, "needs_upn: true\nShow modal with UPN input\n\"Enter name and email\"", 11, pft, pf)

    # YES → decision 2
    arrow(520, 410, 520, 460)
    txt(530, 420, 40, 30, "Yes", 12)

    d2 = nid(); d2t = nid()
    diamond(420, 460, 200, 100, "#5C2D91", "#E8DAEF", d2, d2t)
    txt(450, 490, 140, 40, "Actionable\nintent?", 13, d2t, d2)

    # Right: AI compose
    arrow(620, 510, 800, 510, "#107C10")
    txt(660, 475, 140, 30, ">5 words OR\naction verb", 11)
    ai = nid(); ait = nid()
    box(800, 480, 260, 60, "#107C10", "#DFF6DD", ai, ait)
    txt(810, 485, 240, 50, "AI Compose via Copilot CLI\n\u2192 Show Confirmation Modal", 12, ait, ai)

    # Left: vague intent
    arrow(420, 510, 170, 510, "#F7630C")
    txt(240, 475, 130, 30, "\u22645 words, no\naction verb", 11)
    vg = nid(); vgt = nid()
    box(20, 480, 250, 70, "#F7630C", "#FFF4CE", vg, vgt)
    txt(30, 485, 230, 60, "needs_detail: true\nPrompt: \"What would you\nlike to say about {topic}?\"", 11, vgt, vg)

    # Send
    arrow(930, 540, 930, 600)
    send = nid(); sendt = nid()
    box(800, 600, 260, 50, "#0078D4", "#CFE4FA", send, sendt)
    txt(810, 610, 240, 30, "\u2705 Send via Teams MCP", 13, sendt, send)

    return {"type": "excalidraw", "version": 2, "source": "claude", "elements": els,
            "appState": {"viewBackgroundColor": "#ffffff"}}


def today_flow():
    els = []
    uid = [0]

    def nid(p="e"):
        uid[0] += 1
        return f"{p}{uid[0]}"

    def box(x, y, w, h, stroke, bg, sid=None, bound_text=None):
        i = sid or nid("box")
        el = {
            "type": "rectangle", "x": x, "y": y, "width": w, "height": h,
            "strokeColor": stroke, "backgroundColor": bg,
            "fillStyle": "solid" if bg == "transparent" else "hachure",
            "strokeWidth": 2, "roundness": {"type": 3}, "id": i,
        }
        if bound_text:
            el["boundElements"] = [{"type": "text", "id": bound_text}]
        els.append(el)
        return i

    def txt(x, y, w, h, text, size=14, sid=None, container=None, align="center", valign="middle"):
        i = sid or nid("txt")
        el = {
            "type": "text", "x": x, "y": y, "width": w, "height": h,
            "text": text, "fontSize": size, "fontFamily": 1,
            "strokeColor": "#000000", "id": i,
            "textAlign": align, "verticalAlign": valign,
        }
        if container:
            el["containerId"] = container
        els.append(el)
        return i

    def arrow(x1, y1, x2, y2, stroke="#495057"):
        els.append({
            "type": "arrow", "x": x1, "y": y1, "width": x2 - x1, "height": y2 - y1,
            "strokeColor": stroke, "strokeWidth": 2,
            "points": [[0, 0], [x2 - x1, y2 - y1]], "id": nid("arr"),
        })

    txt(50, 20, 900, 70, "Today Command Center \u2014 Parallel AI Pipeline", 28)

    # Trigger
    trig = nid(); trigt = nid()
    box(400, 100, 240, 50, "#0078D4", "#CFE4FA", trig, trigt)
    txt(410, 110, 220, 30, "User clicks \u21bb Refresh", 14, trigt, trig)

    arrow(520, 150, 520, 200)

    # Gather
    g = nid(); gt = nid()
    box(300, 200, 440, 50, "#107C10", "#DFF6DD", g, gt)
    txt(310, 210, 420, 30, "Gather: Calendar + Inbox (parallel COM calls)", 13, gt, g)

    arrow(520, 250, 520, 310)
    txt(380, 270, 280, 35, "\u2193 Fan out: asyncio.gather()", 13)

    # Parallel tasks container
    box(30, 310, 1040, 130, "#5C2D91", "transparent")

    tasks = [
        ("\u26a0\ufe0f Calendar\nConflicts", "Overlap\ndetection"),
        ("\U0001f4e7 Action\nEmails", "AI: needs\nresponse?"),
        ("\U0001f4cb Meeting\nPrep", "AI: customer\nvs internal"),
        ("\U0001f504 Follow-\nups", "Sent emails\nawaiting reply"),
        ("\u2b50 Top 3\nPriorities", "AI: customer-\nfirst logic"),
    ]
    for idx, (label, sub) in enumerate(tasks):
        tx = 50 + idx * 205
        tid = nid(); ttid = nid()
        box(tx, 330, 180, 90, "#5C2D91", "#E8DAEF", tid, ttid)
        txt(tx + 10, 335, 160, 80, f"{label}\n{sub}", 11, ttid, tid)

    # Fan-in arrows
    for idx in range(5):
        tx = 140 + idx * 205
        arrow(tx, 420, 520, 480, "#5C2D91")

    # Render
    r = nid(); rt = nid()
    box(330, 480, 380, 50, "#0078D4", "#CFE4FA", r, rt)
    txt(340, 490, 360, 30, "Render collapsible sections in Today tile", 13, rt, r)

    arrow(520, 530, 520, 580)

    # Output sections
    box(80, 580, 880, 90, "#0078D4", "transparent")
    secs = [
        "\u26a0\ufe0f Calendar\nConflicts",
        "\U0001f4c5 Today's\nSchedule",
        "\U0001f4e7 Action\nEmails",
        "\U0001f4cb Meeting\nPrep",
        "\u2b50 Priorities",
    ]
    for idx, s in enumerate(secs):
        sx = 100 + idx * 170
        sid = nid(); stid = nid()
        box(sx, 600, 150, 55, "#0078D4", "#CFE4FA", sid, stid)
        txt(sx + 10, 605, 130, 45, s, 11, stid, sid)

    # Smart features
    txt(50, 700, 900, 120,
        "Smart Features:\n"
        "\u2022 Weekend detection \u2192 \"Enjoy your time off!\"\n"
        "\u2022 Monday scans 3 days (covers weekend), Tue-Fri scans 1 day\n"
        "\u2022 Excludes tentative meetings from prep\n"
        "\u2022 Customer meetings get detailed prep, internal gets lighter notes",
        12, align="left", valign="top")

    return {"type": "excalidraw", "version": 2, "source": "claude", "elements": els,
            "appState": {"viewBackgroundColor": "#ffffff"}}


if __name__ == "__main__":
    for name, fn in [("architecture", arch_diagram), ("teams-compose-flow", compose_flow), ("today-flow", today_flow)]:
        path = os.path.join(DOCS, f"{name}.excalidraw")
        with open(path, "w") as f:
            json.dump(fn(), f, indent=2)
        print(f"Created {path}")
