"""Guard-free mailbox reads through Microsoft's authenticated Mail MCP service."""

import asyncio
import json
import logging
import os
import socket
import subprocess
from typing import Any

import httpx

logger = logging.getLogger("daily-hub")

AGENCY_EXE = os.path.join(os.environ["APPDATA"], "agency", "CurrentVersion", "agency.exe")
MAIL_MCP_PORT = 9101

_mail_proc: subprocess.Popen | bool | None = None
_mcp_initialized = False
_mcp_id = 0
_mcp_lock = asyncio.Lock()
_call_lock = asyncio.Lock()


def _proxy_alive() -> bool:
    if isinstance(_mail_proc, subprocess.Popen):
        return _mail_proc.poll() is None
    if _mail_proc is True:
        try:
            with socket.create_connection(("127.0.0.1", MAIL_MCP_PORT), timeout=1):
                return True
        except OSError:
            return False
    return False


async def start_mail_proxy() -> None:
    """Start or reuse the local authenticated Mail MCP proxy."""
    global _mail_proc, _mcp_initialized
    if _proxy_alive():
        return
    _mail_proc = None
    _mcp_initialized = False

    try:
        async with httpx.AsyncClient(timeout=5.0) as client:
            response = await client.post(
                f"http://127.0.0.1:{MAIL_MCP_PORT}/",
                json={
                    "jsonrpc": "2.0",
                    "id": 0,
                    "method": "initialize",
                    "params": {
                        "protocolVersion": "2024-11-05",
                        "capabilities": {},
                        "clientInfo": {"name": "daily-hub-probe", "version": "1.0"},
                    },
                },
            )
            if response.status_code == 200:
                _mail_proc = True
                logger.info("[outlook] Reusing Mail MCP proxy on port 9101")
                return
    except Exception:
        pass

    if not os.path.isfile(AGENCY_EXE):
        raise RuntimeError(f"agency.exe not found at {AGENCY_EXE}")

    _mail_proc = subprocess.Popen(
        [
            AGENCY_EXE,
            "mcp",
            "mail",
            "--transport",
            "http",
            "--port",
            str(MAIL_MCP_PORT),
        ],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        creationflags=subprocess.CREATE_NO_WINDOW,
    )
    for _ in range(20):
        await asyncio.sleep(1)
        if isinstance(_mail_proc, subprocess.Popen) and _mail_proc.poll() is not None:
            stderr = _mail_proc.stderr.read().decode(errors="replace")
            _mail_proc = None
            raise RuntimeError(f"Mail MCP proxy exited during startup: {stderr}")
        if _proxy_alive():
            logger.info("[outlook] Mail MCP proxy ready on port 9101")
            return
    raise RuntimeError("Mail MCP proxy did not become ready")


def stop_mail_proxy() -> None:
    """Stop the Mail MCP proxy only when Daily Hub started it."""
    global _mail_proc, _mcp_initialized
    if isinstance(_mail_proc, subprocess.Popen) and _mail_proc.poll() is None:
        _mail_proc.terminate()
        try:
            _mail_proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            _mail_proc.kill()
    _mail_proc = None
    _mcp_initialized = False


def _parse_sse_response(body: str) -> dict:
    for line in reversed(body.strip().splitlines()):
        line = line.strip()
        if line.startswith("data: "):
            return json.loads(line[6:])
    raise RuntimeError("Mail MCP returned an empty response")


async def _initialize() -> None:
    global _mcp_id, _mcp_initialized
    async with _mcp_lock:
        if _mcp_initialized:
            return
        _mcp_id += 1
        async with httpx.AsyncClient(timeout=20.0) as client:
            response = await client.post(
                f"http://127.0.0.1:{MAIL_MCP_PORT}/",
                json={
                    "jsonrpc": "2.0",
                    "id": _mcp_id,
                    "method": "initialize",
                    "params": {
                        "protocolVersion": "2024-11-05",
                        "capabilities": {},
                        "clientInfo": {"name": "daily-hub", "version": "1.0"},
                    },
                },
            )
            response.raise_for_status()
        _mcp_initialized = True


async def _call(tool_name: str, arguments: dict[str, Any], timeout: float = 60.0) -> Any:
    global _mcp_id
    async with _call_lock:
        if not _proxy_alive():
            await start_mail_proxy()
        await _initialize()
        _mcp_id += 1
        async with httpx.AsyncClient(timeout=timeout) as client:
            response = await client.post(
                f"http://127.0.0.1:{MAIL_MCP_PORT}/",
                json={
                    "jsonrpc": "2.0",
                    "id": _mcp_id,
                    "method": "tools/call",
                    "params": {"name": tool_name, "arguments": arguments},
                },
            )
            response.raise_for_status()
        rpc = _parse_sse_response(response.text)
        if "error" in rpc:
            raise RuntimeError(rpc["error"].get("message", str(rpc["error"])))
        parts = rpc.get("result", {}).get("content", [])
        text = parts[0].get("text", "") if parts else ""
        if not text:
            return {}
        if not text.lstrip().startswith(("{", "[")):
            raise RuntimeError(text)
        payload = json.loads(text)
        if isinstance(payload, dict) and payload.get("rawResponse"):
            return json.loads(payload["rawResponse"])
        return payload


async def search_messages(query_parameters: str, prefer_text_body: bool = True) -> list[dict]:
    payload = await _call(
        "SearchMessagesQueryParameters",
        {
            "queryParameters": query_parameters,
            "preferTextBody": prefer_text_body,
        },
        timeout=90.0,
    )
    return payload.get("value", []) if isinstance(payload, dict) else []


async def get_message(message_id: str, prefer_html: bool = True) -> dict:
    payload = await _call(
        "GetMessage",
        {
            "id": message_id,
            "preferHtml": prefer_html,
            "bodyPreviewOnly": False,
        },
        timeout=90.0,
    )
    return payload.get("data", {}) if isinstance(payload, dict) else {}


async def reply_to_message(message_id: str, body: str) -> None:
    await _call(
        "ReplyToMessage",
        {
            "id": message_id,
            "comment": body,
            "preferHtml": False,
            "sendImmediately": True,
        },
        timeout=90.0,
    )


async def delete_message(message_id: str) -> None:
    await _call("DeleteMessage", {"id": message_id})


async def send_message(to: list[str], subject: str, body: str) -> None:
    await _call(
        "SendEmailWithAttachments",
        {
            "to": to,
            "subject": subject,
            "body": body,
            "contentType": "Text",
        },
        timeout=90.0,
    )
