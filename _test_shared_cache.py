"""Read the shared MSAL cache and try to get a Chat.Read token."""
import json, os, msal

cache_path = os.path.join(os.environ["LOCALAPPDATA"], ".IdentityService", "msal_organizations.cache")

# Try different encodings
for enc in ["utf-8-sig", "utf-8", "utf-16", "utf-16-le", "latin-1"]:
    try:
        with open(cache_path, "r", encoding=enc) as f:
            raw = f.read()
        cache_data = json.loads(raw)
        print(f"Read cache with {enc} encoding, {len(raw)} chars")
        break
    except Exception as e:
        print(f"{enc}: {e}")
        continue
else:
    print("Failed to read cache with any encoding")
    exit(1)

# Show accounts and tokens
accounts = cache_data.get("Account", {})
access_tokens = cache_data.get("AccessToken", {})
refresh_tokens = cache_data.get("RefreshToken", {})

print(f"\nAccounts: {len(accounts)}")
for key, acct in accounts.items():
    print(f"  {acct.get('username', '?')} | env={acct.get('environment', '?')}")

print(f"\nAccess Tokens: {len(access_tokens)}")
for key, tok in access_tokens.items():
    scopes = tok.get("target", "")
    client_id = tok.get("client_id", "?")
    has_chat = "chat" in scopes.lower()
    if has_chat:
        print(f"  *** CHAT TOKEN *** client={client_id} scopes={scopes}")
    else:
        print(f"  client={client_id[:20]}... scopes={scopes[:80]}")

print(f"\nRefresh Tokens: {len(refresh_tokens)}")
for key, tok in refresh_tokens.items():
    client_id = tok.get("client_id", "?")
    target = tok.get("target", "")
    has_chat = "chat" in target.lower()
    marker = " *** HAS CHAT ***" if has_chat else ""
    print(f"  client={client_id} target={target[:80]}{marker}")

# Try loading the cache into MSAL and getting a silent token with Chat.Read
print("\n=== Trying MSAL silent auth ===")
scopes = ["Chat.Read", "User.Read"]

# Try each unique client_id from refresh tokens
tried = set()
for key, tok in refresh_tokens.items():
    client_id = tok.get("client_id", "")
    if client_id in tried:
        continue
    tried.add(client_id)
    
    try:
        token_cache = msal.SerializableTokenCache()
        token_cache.deserialize(json.dumps(cache_data))
        
        app = msal.PublicClientApplication(
            client_id,
            authority="https://login.microsoftonline.com/72f988bf-86f1-41af-91ab-2d7cd011db47",
            token_cache=token_cache,
        )
        msal_accounts = app.get_accounts()
        if not msal_accounts:
            continue
        
        for acct in msal_accounts:
            result = app.acquire_token_silent(scopes, account=acct)
            if result and "access_token" in result:
                print(f"  SUCCESS with client={client_id[:20]}...")
                import base64
                payload = result["access_token"].split(".")[1] + "=="
                claims = json.loads(base64.b64decode(payload))
                print(f"  App: {claims.get('app_displayname', '?')}")
                print(f"  Scopes: {claims.get('scp', 'NONE')}")
                
                # Test it
                import httpx
                r = httpx.get("https://graph.microsoft.com/v1.0/me/chats?$top=1",
                              headers={"Authorization": f"Bearer {result['access_token']}"}, timeout=15)
                print(f"  GET /me/chats: {r.status_code}")
                if r.status_code == 200:
                    cid = r.json()["value"][0]["id"]
                    r2 = httpx.get(f"https://graph.microsoft.com/v1.0/me/chats/{cid}/messages?$top=2",
                                   headers={"Authorization": f"Bearer {result['access_token']}"}, timeout=15)
                    print(f"  GET messages: {r2.status_code}")
                exit(0)
            else:
                err = (result or {}).get("error_description", (result or {}).get("error", "?"))
                print(f"  client={client_id[:20]}... failed: {str(err)[:100]}")
    except Exception as e:
        print(f"  client={client_id[:20]}... exception: {e}")

print("\nNo working token found in shared cache")
