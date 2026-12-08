import os
from pathlib import Path

from dotenv import load_dotenv
from msal import PublicClientApplication, SerializableTokenCache

load_dotenv()

CLIENT_ID = os.getenv("MS_CLIENT_ID")
TENANT_ID = os.getenv("MS_TENANT_ID")

SCOPES = [
    "Mail.Send",
    "User.Read",
]

CACHE_FILE = Path(__file__).with_name(
    ".outlook_token_cache.bin"
)

if not CLIENT_ID or not TENANT_ID:
    raise RuntimeError(
        "MS_CLIENT_ID or MS_TENANT_ID is missing from .env"
    )

cache = SerializableTokenCache()

if CACHE_FILE.exists():
    cache.deserialize(
        CACHE_FILE.read_text(
            encoding="utf-8"
        )
    )

authority = (
    "https://login.microsoftonline.com/"
    f"{TENANT_ID}"
)

ms_app = PublicClientApplication(
    CLIENT_ID,
    authority=authority,
    token_cache=cache,
)

result = None

accounts = ms_app.get_accounts()

if accounts:
    result = ms_app.acquire_token_silent(
        SCOPES,
        account=accounts[0],
    )

if not result:
    flow = ms_app.initiate_device_flow(
        scopes=SCOPES
    )

    if "user_code" not in flow:
        raise RuntimeError(
            str(flow)
        )

    print()
    print(flow["message"])
    print()

    result = ms_app.acquire_token_by_device_flow(
        flow
    )

if cache.has_state_changed:
    CACHE_FILE.write_text(
        cache.serialize(),
        encoding="utf-8",
    )

if result and "access_token" in result:
    print()
    print("Outlook connected successfully.")
else:
    print()
    print("Outlook connection failed.")
    print(
        result.get(
            "error_description",
            result
        )
    )