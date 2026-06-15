"""Daily Hub configuration loaded from .env file."""

import os
from dotenv import load_dotenv

load_dotenv()


class Settings:
    # Dynamics 365 CRM
    CRM_BASE_URL: str = "https://m365crm.crm.dynamics.com"
    CRM_SCOPES: list[str] = [
        "https://m365crm.crm.dynamics.com/user_impersonation",
    ]
    CRM_ENTITY: str = "m365_cpcxesecurities"  # plural of m365_cpcxesecurity

    # Polling intervals (seconds)
    OUTLOOK_POLL_INTERVAL: int = int(os.getenv("OUTLOOK_POLL_INTERVAL", "60"))
    CRM_POLL_INTERVAL: int = int(os.getenv("CRM_POLL_INTERVAL", "1800"))

    # Server
    HOST: str = os.getenv("HOST", "127.0.0.1")
    PORT: int = int(os.getenv("PORT", "5050"))


settings = Settings()
