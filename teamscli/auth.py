import msal
import requests
from pathlib import Path

# Teams mobile app — pre-consented in every Microsoft 365 tenant for api.spaces.skype.com.
CLIENT_ID = "1fec8e78-bce4-4aaf-ab1b-5451cc387264"
AUTHORITY = "https://login.microsoftonline.com/organizations"
SCOPES = ["https://api.spaces.skype.com/.default"]

CONFIG_DIR = Path.home() / ".teamscli"
CACHE_FILE = CONFIG_DIR / "token_cache.bin"


def _load_app():
    cache = msal.SerializableTokenCache()
    if CACHE_FILE.exists():
        cache.deserialize(CACHE_FILE.read_text())
    app = msal.PublicClientApplication(CLIENT_ID, authority=AUTHORITY, token_cache=cache)
    return app, cache


def _persist(cache):
    CONFIG_DIR.mkdir(exist_ok=True)
    if cache.has_state_changed:
        CACHE_FILE.write_text(cache.serialize())


def _exchange_skype_token(aad_token: str) -> tuple:
    """Return (skype_token, chat_service_url).

    The authsvc response includes regionGtms.chatService — the correct regional
    messaging host for this tenant, e.g. https://emea.ng.msg.teams.microsoft.com.
    """
    resp = requests.post(
        "https://authsvc.teams.microsoft.com/v1.0/authz",
        headers={"Authorization": f"Bearer {aad_token}"},
        timeout=15,
    )
    resp.raise_for_status()
    data = resp.json()
    token = data.get("tokens", {}).get("skypeToken") or data.get("skypeToken")
    if not token:
        raise SystemExit(f"Skype token exchange failed — unexpected response: {str(data)[:200]}")
    chat_url = (data.get("regionGtms") or {}).get("chatService", "").rstrip("/")
    return token, chat_url


def _device_flow(app, cache) -> str:
    flow = app.initiate_device_flow(scopes=SCOPES)
    if "user_code" not in flow:
        raise SystemExit(f"Failed to start device flow: {flow.get('error_description', 'unknown error')}")
    print(flow["message"])
    result = app.acquire_token_by_device_flow(flow)
    if "access_token" not in result:
        raise SystemExit(f"Authentication failed: {result.get('error_description', 'unknown error')}")
    _persist(cache)
    return result["access_token"]


def get_tokens() -> tuple:
    """Return (aad_token, skype_token, chat_service_url), prompting device-code login if needed."""
    app, cache = _load_app()
    accounts = app.get_accounts()
    if accounts:
        result = app.acquire_token_silent(SCOPES, account=accounts[0])
        if result and "access_token" in result:
            _persist(cache)
            aad = result["access_token"]
            skype, chat_url = _exchange_skype_token(aad)
            return aad, skype, chat_url
    aad = _device_flow(app, cache)
    skype, chat_url = _exchange_skype_token(aad)
    return aad, skype, chat_url


def login():
    """Force a new device-code login and cache the result."""
    app, cache = _load_app()
    _device_flow(app, cache)
    print("Logged in successfully.")


def logout():
    if CACHE_FILE.exists():
        CACHE_FILE.unlink()
    print("Logged out.")


def is_logged_in() -> bool:
    app, _ = _load_app()
    return bool(app.get_accounts())
