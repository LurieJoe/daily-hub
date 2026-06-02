"""Teams Chat Agent — polls chats and @mentions, supports sending messages."""

import httpx
import os
import logging
import webbrowser
import secrets
import hashlib
import base64
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs
import threading
from agents.base import BaseAgent

logger = logging.getLogger("agent-hub")
GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0"


class CallbackHandler(BaseHTTPRequestHandler):
    """Handles OAuth callback from browser."""
    auth_code = None
    
    def do_GET(self):
        query = parse_qs(urlparse(self.path).query)
        if 'code' in query:
            CallbackHandler.auth_code = query['code'][0]
            self.send_response(200)
            self.send_header('Content-type', 'text/html')
            self.end_headers()
            self.wfile.write(b'<html><body><h1>Sign-in successful!</h1><p>You can close this window and return to Agent Hub.</p></body></html>')
        else:
            self.send_response(400)
            self.end_headers()
    
    def log_message(self, format, *args):
        pass  # Suppress HTTP server logs


class TeamsAgent(BaseAgent):
    name = "teams"
    poll_interval = 30
    requires_token = False  # We handle auth internally

    def __init__(self):
        super().__init__()
        self._last_seen_message_ids: set[str] = set()
        self._token: str | None = None
        self._client_id = os.getenv("TEAMS_CLIENT_ID")
        if not self._client_id:
            raise ValueError("TEAMS_CLIENT_ID not set in .env — create your Azure app first")

    async def get_token(self) -> str:
        """Get access token via authorization code + PKCE flow (opens browser)."""
        if self._token:
            return self._token
        
        import msal
        scopes = ["Chat.Read", "User.Read"]
        authority = "https://login.microsoftonline.com/organizations"
        redirect_uri = "http://localhost:8888/callback"
        
        app = msal.PublicClientApplication(
            client_id=self._client_id,
            authority=authority
        )
        
        # Try to get cached token
        accounts = app.get_accounts()
        if accounts:
            result = app.acquire_token_silent(scopes, account=accounts[0])
            if result and "access_token" in result:
                self._token = result["access_token"]
                logger.info(f"[teams] Using cached token for {accounts[0]['username']}")
                return self._token
        
        # No cache — do authorization code + PKCE flow
        # Generate PKCE challenge
        code_verifier = base64.urlsafe_b64encode(secrets.token_bytes(32)).decode('utf-8').rstrip('=')
        code_challenge = base64.urlsafe_b64encode(
            hashlib.sha256(code_verifier.encode('utf-8')).digest()
        ).decode('utf-8').rstrip('=')
        
        auth_url = app.get_authorization_request_url(
            scopes,
            redirect_uri=redirect_uri,
            code_challenge=code_challenge,
            code_challenge_method='S256'
        )
        
        logger.info(f"[teams] Opening browser for sign-in...")
        print(f"\n*** TEAMS SIGN-IN: Opening browser... (If it doesn't open, visit: {auth_url})\n")
        
        # Start local callback server
        server = HTTPServer(('localhost', 8888), CallbackHandler)
        server_thread = threading.Thread(target=server.handle_request, daemon=True)
        server_thread.start()
        
        # Open browser
        webbrowser.open(auth_url)
        
        # Wait for callback
        server_thread.join(timeout=120)
        
        if not CallbackHandler.auth_code:
            raise Exception("Teams sign-in timed out or was cancelled")
        
        # Exchange code for token
        result = app.acquire_token_by_authorization_code(
            CallbackHandler.auth_code,
            scopes,
            redirect_uri=redirect_uri,
            code_verifier=code_verifier
        )
        
        if "access_token" not in result:
            raise Exception(f"Teams login failed: {result.get('error_description', result)}")
        
        self._token = result["access_token"]
        logger.info(f"[teams] Signed in successfully")
        return self._token

    async def poll(self, token: str) -> list[dict]:
        """Fetch recent chat messages across all chats."""
        # Get token if we don't have one (first poll)
        if not self._token:
            self._token = await self.get_token()
        
        chats = await get_recent_chats(self._token, top=10)
        new_messages = []
        for chat in chats:
            messages = await get_chat_messages(self._token, chat["id"], top=5)
            for msg in messages:
                if msg["id"] not in self._last_seen_message_ids:
                    self._last_seen_message_ids.add(msg["id"])
                    new_messages.append(msg)
        # Keep set bounded
        if len(self._last_seen_message_ids) > 500:
            self._last_seen_message_ids = set(list(self._last_seen_message_ids)[-200:])
        return new_messages


async def get_recent_chats(token: str, top: int = 20) -> list[dict]:
    """Get recent chats."""
    async with httpx.AsyncClient(timeout=15.0) as client:
        resp = await client.get(
            f"{GRAPH_BASE_URL}/me/chats",
            headers={"Authorization": f"Bearer {token}"},
            params={
                "$top": str(top),
                "$orderby": "lastMessagePreview/createdDateTime desc",
                "$expand": "lastMessagePreview",
                "$select": "id,topic,chatType,lastMessagePreview",
            },
        )
        if resp.status_code == 403:
            raise PermissionError("Chat.Read scope requires admin consent. Ask your IT admin to approve Chat.Read permission for the Agent Hub app.")
        resp.raise_for_status()
        chats_raw = resp.json().get("value", [])
        return [
            {
                "id": c["id"],
                "topic": c.get("topic") or _chat_type_label(c.get("chatType", "")),
                "chat_type": c.get("chatType", ""),
                "last_message": _extract_preview(c.get("lastMessagePreview")),
            }
            for c in chats_raw
        ]


async def get_chat_messages(token: str, chat_id: str, top: int = 10) -> list[dict]:
    """Get messages from a specific chat."""
    async with httpx.AsyncClient() as client:
        resp = await client.get(
            f"{GRAPH_BASE_URL}/me/chats/{chat_id}/messages",
            headers={"Authorization": f"Bearer {token}"},
            params={
                "$top": str(top),
                "$orderby": "createdDateTime desc",
            },
        )
        resp.raise_for_status()
        messages = resp.json().get("value", [])
        return [
            {
                "id": m["id"],
                "chat_id": chat_id,
                "from": m.get("from", {}).get("user", {}).get("displayName", "Unknown")
                if m.get("from") else "System",
                "body": _clean_body(m.get("body", {}).get("content", "")),
                "created": m.get("createdDateTime", ""),
                "mentions": [
                    mention.get("mentioned", {}).get("user", {}).get("displayName", "")
                    for mention in m.get("mentions", [])
                ],
                "has_mention": len(m.get("mentions", [])) > 0,
            }
            for m in messages
            if m.get("messageType") == "message"
        ]


async def send_chat_message(token: str, chat_id: str, content: str) -> bool:
    """Send a message to a chat."""
    async with httpx.AsyncClient() as client:
        resp = await client.post(
            f"{GRAPH_BASE_URL}/me/chats/{chat_id}/messages",
            headers={
                "Authorization": f"Bearer {token}",
                "Content-Type": "application/json",
            },
            json={
                "body": {"contentType": "text", "content": content},
            },
        )
        return resp.status_code == 201


def _chat_type_label(chat_type: str) -> str:
    return {"oneOnOne": "1:1 Chat", "group": "Group Chat", "meeting": "Meeting Chat"}.get(
        chat_type, "Chat"
    )


def _extract_preview(preview: dict | None) -> str:
    if not preview:
        return ""
    body = preview.get("body", {}).get("content", "")
    return _clean_body(body)[:150]


def _clean_body(html: str) -> str:
    """Rough strip of HTML tags for display."""
    import re
    text = re.sub(r"<[^>]+>", "", html)
    text = text.replace("&nbsp;", " ").replace("&amp;", "&").replace("&lt;", "<").replace("&gt;", ">")
    return text.strip()
