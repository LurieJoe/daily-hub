"""Inspect shared MSAL token cache for Chat.Read tokens."""
import json, os

cache_path = os.path.join(os.environ["LOCALAPPDATA"], ".IdentityService", "msal_organizations.cache")
with open(cache_path, "r") as f:
    cache = json.load(f)

for section in ["Account", "AccessToken", "RefreshToken"]:
    items = cache.get(section, {})
    print(f"\n=== {section} ({len(items)} entries) ===")
    for key in list(items.keys())[:10]:
        entry = items[key]
        if section == "Account":
            print(f"  {entry.get('username', '?')} | {entry.get('environment', '?')}")
        elif section == "AccessToken":
            scopes = entry.get("target", "?")
            client = entry.get("client_id", "?")[:12]
            has_chat = "chat" in scopes.lower()
            marker = " *** HAS CHAT ***" if has_chat else ""
            print(f"  client={client}... scopes={scopes[:100]}{marker}")
        elif section == "RefreshToken":
            client = entry.get("client_id", "?")[:12]
            print(f"  client={client}...")
