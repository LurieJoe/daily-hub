"""Base agent class with polling loop and SSE event emission."""

import asyncio
import hashlib
import json
import logging
from datetime import datetime, timezone
from typing import Any

logger = logging.getLogger("agent-hub")

# Global event queue for SSE — listeners subscribe to this
_event_subscribers: list[asyncio.Queue] = []


def subscribe() -> asyncio.Queue:
    q: asyncio.Queue = asyncio.Queue()
    _event_subscribers.append(q)
    return q


def unsubscribe(q: asyncio.Queue) -> None:
    if q in _event_subscribers:
        _event_subscribers.remove(q)


async def broadcast(event: dict[str, Any]) -> None:
    """Push an event to all SSE subscribers."""
    for q in _event_subscribers:
        await q.put(event)


class BaseAgent:
    """Base class for all polling agents."""

    name: str = "base"
    poll_interval: int = 60  # seconds

    requires_token: bool = True  # Override to False for COM-based agents

    def __init__(self):
        self._running = False
        self._task: asyncio.Task | None = None
        self.last_poll: datetime | None = None
        self.last_error: str | None = None
        self.item_count: int = 0
        self._prev_count: int = 0
        self._prev_fingerprint: str | None = None
        self._seen_ids: set[str] = set()

    async def poll(self, token: str) -> list[dict]:
        """Override: fetch new items from the service. Return list of items."""
        raise NotImplementedError

    async def start(self, token_getter):
        """Start the polling loop. token_getter is a callable that returns a valid token."""
        self._running = True
        self._task = asyncio.create_task(self._loop(token_getter))
        logger.info(f"[{self.name}] Agent started (interval={self.poll_interval}s)")

    async def stop(self):
        self._running = False
        if self._task:
            self._task.cancel()
            self._task = None
        logger.info(f"[{self.name}] Agent stopped")

    async def _loop(self, token_getter):
        consecutive_errors = 0
        while self._running:
            try:
                if self.requires_token:
                    token = token_getter()
                    if not token:
                        self.last_error = "No auth token available"
                        await asyncio.sleep(self.poll_interval)
                        continue
                else:
                    token = None

                items = await self.poll(token)
                new_count = len(items)
                self.last_poll = datetime.now(timezone.utc)
                self.last_error = None
                consecutive_errors = 0

                # Build a fingerprint of the data to detect real changes
                fp = hashlib.md5(json.dumps(items, sort_keys=True, default=str).encode()).hexdigest()
                has_changed = fp != self._prev_fingerprint and self._prev_fingerprint is not None

                # Detect genuinely new items (IDs we haven't seen before)
                current_ids = {item.get("id", str(i)) for i, item in enumerate(items)}
                new_ids = current_ids - self._seen_ids if self._seen_ids else set()
                self._seen_ids = current_ids

                if has_changed and new_count > 0:
                    await broadcast({
                        "agent": self.name,
                        "type": "update",
                        "count": new_count,
                        "new_count": len(new_ids),
                        "items": items[:10],
                        "timestamp": self.last_poll.isoformat(),
                    })
                self._prev_fingerprint = fp
                self._prev_count = new_count
                self.item_count = new_count
            except Exception as e:
                self.last_error = str(e)
                consecutive_errors += 1
                if consecutive_errors <= 2:
                    logger.exception(f"[{self.name}] Poll error")
                elif consecutive_errors == 3:
                    logger.warning(f"[{self.name}] Repeated errors, suppressing logs. Last: {e}")
                await broadcast({
                    "agent": self.name,
                    "type": "error",
                    "message": str(e),
                    "timestamp": datetime.now(timezone.utc).isoformat(),
                })
            # Back off if repeatedly failing
            wait = min(self.poll_interval * (2 ** min(consecutive_errors, 4)), 600) if consecutive_errors > 2 else self.poll_interval
            await asyncio.sleep(wait)

    def status(self) -> dict:
        return {
            "name": self.name,
            "running": self._running,
            "last_poll": self.last_poll.isoformat() if self.last_poll else None,
            "last_error": self.last_error,
            "item_count": self.item_count,
            "poll_interval": self.poll_interval,
        }
