"""Daily Hub — main FastAPI application."""

import asyncio
import json
import logging
from contextlib import asynccontextmanager

from fastapi import FastAPI, Request
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, RedirectResponse, JSONResponse
from sse_starlette.sse import EventSourceResponse

from config import settings
from agents.base import subscribe, unsubscribe
from agents.outlook_agent import OutlookAgent
from agents.mail_mcp import start_mail_proxy, stop_mail_proxy
from agents.triage_engine import get_triage_stats
from routers import auth_router, outlook_router, teams_router, skills_router, files_router, launcher_router, people_router, trust_router

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(name)s] %(message)s")
logger = logging.getLogger("daily-hub")

# Agent instances
outlook_agent = OutlookAgent()
all_agents = [outlook_agent]


@asynccontextmanager
async def lifespan(app: FastAPI):
    """Start agents on app startup, stop on shutdown."""
    logger.info("Daily Hub starting...")
    await start_mail_proxy()
    await outlook_agent.start(lambda: None)  # COM-based, no token needed
    await teams_router.start_agency_proxy()
    # Warm the Teams chats cache in the background so the user's first view is
    # instant (and any stale-agency recycle happens off the request path).
    asyncio.create_task(teams_router.warm_chats())
    from agents import channel_autoreply
    channel_autoreply.start_autoreply_loop()
    yield
    logger.info("Daily Hub shutting down...")
    from agents import channel_autoreply
    channel_autoreply.stop_autoreply_loop()
    for agent in all_agents:
        await agent.stop()
    stop_mail_proxy()
    teams_router.stop_agency_proxy()


app = FastAPI(title="Daily Hub", version="1.0.0", lifespan=lifespan)

# Routers
app.include_router(auth_router.router)
app.include_router(outlook_router.router)
app.include_router(teams_router.router)
app.include_router(skills_router.router)
app.include_router(files_router.router)
app.include_router(launcher_router.router)
app.include_router(people_router.router)
app.include_router(trust_router.router)


# SSE endpoint for real-time updates
@app.get("/api/events")
async def events():
    """Server-Sent Events stream for real-time agent updates."""
    queue = subscribe()

    async def event_generator():
        try:
            while True:
                event = await asyncio.wait_for(queue.get(), timeout=30)
                yield {"event": event.get("type", "update"), "data": json.dumps(event)}
        except asyncio.TimeoutError:
            yield {"event": "ping", "data": "{}"}
        except asyncio.CancelledError:
            pass
        finally:
            unsubscribe(queue)

    return EventSourceResponse(event_generator())


# Agent status endpoint
@app.get("/api/agents/status")
async def agent_status():
    """Get status of all agents."""
    return {"agents": [a.status() for a in all_agents]}


@app.get("/api/ai/stats")
async def ai_stats():
    """Get global AI usage stats across the dashboard."""
    return get_triage_stats()


# Serve frontend
app.mount("/static", StaticFiles(directory="static"), name="static")


@app.get("/")
async def root():
    return FileResponse("static/index.html")


def _port_listener_pids() -> set[int]:
    """PIDs currently holding a LISTENING socket on our port (empty on error)."""
    import subprocess
    port = settings.PORT
    pids: set[int] = set()
    try:
        result = subprocess.run(
            ["netstat", "-ano", "-p", "TCP"],
            capture_output=True, text=True, timeout=5,
        )
        for line in result.stdout.splitlines():
            if "LISTENING" not in line:
                continue
            parts = line.split()
            # Local address is column 1 (e.g. 127.0.0.1:5050); match the port
            # exactly so 5050 doesn't also catch 50500, and so we ignore remote
            # addresses on ESTABLISHED/TIME_WAIT lines.
            if len(parts) >= 2 and parts[1].rsplit(":", 1)[-1] == str(port):
                try:
                    pid = int(parts[-1])
                except ValueError:
                    continue
                if pid > 0:
                    pids.add(pid)
    except Exception as e:
        logger.warning(f"Could not check for stale port: {e}")
    return pids


def _kill_stale_port():
    """Free our port so startup never fails with WinError 10048.

    Kills any process still LISTENING on the port, then polls until the socket
    is actually released before returning. Killing is asynchronous, so a plain
    kill-and-return races uvicorn's bind (a stale instance from a previous run —
    common after a crash/relaunch — would otherwise make the app "not launch").
    """
    import subprocess, time
    port = settings.PORT
    for _ in range(12):  # ~6s worst case
        pids = _port_listener_pids()
        if not pids:
            return
        for pid in pids:
            logger.info(f"Killing stale process on port {port} (PID {pid})")
            subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                           capture_output=True, timeout=5)
        time.sleep(0.5)
    if _port_listener_pids():
        logger.warning(
            f"Port {port} still has a listener after kill attempts — "
            f"bind may fail. Close the other instance manually."
        )


if __name__ == "__main__":
    import uvicorn
    _kill_stale_port()
    uvicorn.run("main:app", host=settings.HOST, port=settings.PORT)
