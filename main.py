"""Agent Hub — main FastAPI application."""

import asyncio
import json
import logging
from contextlib import asynccontextmanager

from fastapi import FastAPI, Request
from fastapi.staticfiles import StaticFiles
from fastapi.responses import FileResponse, RedirectResponse, JSONResponse
from sse_starlette.sse import EventSourceResponse

from config import settings
from auth.msal_auth import get_crm_token_silent
from agents.base import subscribe, unsubscribe
from agents.outlook_agent import OutlookAgent
from agents.crm_agent import CRMAgent
from agents.triage_engine import get_triage_stats
from routers import auth_router, outlook_router, crm_router, teams_router, skills_router

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(name)s] %(message)s")
logger = logging.getLogger("agent-hub")

# Agent instances
outlook_agent = OutlookAgent()
crm_agent = CRMAgent()
all_agents = [outlook_agent, crm_agent]


@asynccontextmanager
async def lifespan(app: FastAPI):
    """Start agents on app startup, stop on shutdown."""
    logger.info("Agent Hub starting...")
    await outlook_agent.start(lambda: None)  # COM-based, no token needed
    await crm_agent.start(get_crm_token_silent)
    await teams_router.start_agency_proxy()
    yield
    logger.info("Agent Hub shutting down...")
    for agent in all_agents:
        await agent.stop()
    teams_router.stop_agency_proxy()


app = FastAPI(title="Agent Hub", version="1.0.0", lifespan=lifespan)

# Routers
app.include_router(auth_router.router)
app.include_router(outlook_router.router)
app.include_router(crm_router.router)
app.include_router(teams_router.router)
app.include_router(skills_router.router)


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


def _kill_stale_port():
    """Kill any existing process holding our port so startup never fails."""
    import subprocess, re
    port = settings.PORT
    try:
        result = subprocess.run(
            ["netstat", "-ano", "-p", "TCP"],
            capture_output=True, text=True, timeout=5,
        )
        for line in result.stdout.splitlines():
            if f":{port}" in line and "LISTENING" in line:
                parts = line.split()
                pid = int(parts[-1])
                if pid > 0:
                    logger.info(f"Killing stale process on port {port} (PID {pid})")
                    subprocess.run(["taskkill", "/F", "/PID", str(pid)],
                                   capture_output=True, timeout=5)
    except Exception as e:
        logger.warning(f"Could not check for stale port: {e}")


if __name__ == "__main__":
    import uvicorn
    _kill_stale_port()
    uvicorn.run("main:app", host=settings.HOST, port=settings.PORT)
