"""Simple in-memory cache for AI results to avoid repeated expensive Copilot CLI calls."""
from datetime import datetime, timedelta
from typing import Optional, Any
import logging

logger = logging.getLogger("agent-hub")

# In-memory cache: {cache_key: {"data": ..., "timestamp": ...}}
_cache: dict[str, dict] = {}

# Cache TTL: 30 minutes
CACHE_TTL_MINUTES = 30


def get_cached(cache_key: str) -> Optional[Any]:
    """Retrieve cached data if it exists and is not expired."""
    if cache_key not in _cache:
        return None
    
    entry = _cache[cache_key]
    age = datetime.now() - entry["timestamp"]
    
    if age > timedelta(minutes=CACHE_TTL_MINUTES):
        # Expired
        del _cache[cache_key]
        logger.info(f"[cache] Expired: {cache_key} (age: {age.total_seconds():.0f}s)")
        return None
    
    logger.info(f"[cache] Hit: {cache_key} (age: {age.total_seconds():.0f}s)")
    return entry["data"]


def set_cached(cache_key: str, data: Any) -> None:
    """Store data in cache with current timestamp."""
    _cache[cache_key] = {
        "data": data,
        "timestamp": datetime.now()
    }
    logger.info(f"[cache] Set: {cache_key}")


def clear_cache() -> None:
    """Clear all cached data."""
    count = len(_cache)
    _cache.clear()
    logger.info(f"[cache] Cleared {count} entries")


def get_cache_stats() -> dict:
    """Return cache statistics."""
    return {
        "entries": len(_cache),
        "keys": list(_cache.keys()),
        "oldest_age_seconds": min(
            [(datetime.now() - entry["timestamp"]).total_seconds() for entry in _cache.values()],
            default=0
        )
    }
