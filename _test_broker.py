"""Quick test: WAM broker auth for Teams Graph API."""
import msal, json, httpx, base64, ctypes, re

CANDIDATES = [
    ("Microsoft Office", "d3590ed6-52b3-4102-aeff-aad2292ab01c"),
    ("Visual Studio", "872cd9fa-d31f-45e0-9eab-6e460a02d1f1"),
    ("Microsoft Teams", "1fec8e78-bce4-4aaf-ab1b-5451cc387264"),
    ("Azure PowerShell", "1950a258-227b-4e31-a9cf-717495945fc2"),
    ("Graph PowerShell SDK", "14d82eec-204b-4c2f-b7e8-296a70dab67e"),
    ("Microsoft Edge", "ecd6b820-32c2-49b6-98a6-444530e5a77a"),
    ("Microsoft Graph Explorer", "de8bc8b5-d9f9-48b1-a8ad-b748da725064"),
]
AUTHORITY = "https://login.microsoftonline.com/72f988bf-86f1-41af-91ab-2d7cd011db47"
scopes = ["https://graph.microsoft.com/Chat.Read", "https://graph.microsoft.com/User.Read"]

for name, client_id in CANDIDATES:
    print(f"\n--- Trying {name} ({client_id[:8]}...) ---")
    try:
        app = msal.PublicClientApplication(client_id, authority=AUTHORITY, allow_broker=True)
        hwnd = ctypes.windll.user32.GetForegroundWindow()
        result = app.acquire_token_interactive(scopes, parent_window_handle=hwnd)
        if "access_token" in result:
            token = result["access_token"]
            payload = token.split(".")[1] + "=="
            claims = json.loads(base64.b64decode(payload))
            print(f"  SUCCESS! Scopes: {claims.get('scp', 'NONE')}")
            
            # Test
            r = httpx.get("https://graph.microsoft.com/v1.0/me/chats?$top=1",
                          headers={"Authorization": f"Bearer {token}"}, timeout=15)
            print(f"  GET /me/chats: {r.status_code}")
            if r.status_code == 200:
                chat = r.json()["value"][0]
                cid = chat["id"]
                r2 = httpx.get(f"https://graph.microsoft.com/v1.0/me/chats/{cid}/messages?$top=2",
                               headers={"Authorization": f"Bearer {token}"}, timeout=15)
                print(f"  GET messages: {r2.status_code}")
                if r2.status_code == 200:
                    for m in r2.json()["value"][:2]:
                        fr = m.get("from") or {}
                        user = fr.get("user") or {}
                        sender = user.get("displayName", "system")
                        body_raw = (m.get("body") or {}).get("content", "") or ""
                        body = re.sub(r"<[^>]+>", "", body_raw)[:60]
                        print(f"    {sender}: {body}")
            break  # Found a working one
        else:
            err = result.get("error_description", result.get("error", "?"))[:150]
            print(f"  Failed: {err}")
    except Exception as e:
        print(f"  Error: {e}")

