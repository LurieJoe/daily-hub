"""Daily Hub configuration loaded from .env file."""

import os
from dotenv import load_dotenv

load_dotenv()


class Settings:
    # Polling intervals (seconds)
    OUTLOOK_POLL_INTERVAL: int = int(os.getenv("OUTLOOK_POLL_INTERVAL", "60"))

    # Server
    HOST: str = os.getenv("HOST", "127.0.0.1")
    PORT: int = int(os.getenv("PORT", "5050"))


settings = Settings()
