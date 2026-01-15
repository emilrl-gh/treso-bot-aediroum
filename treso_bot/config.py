from __future__ import annotations

import os
from dataclasses import dataclass
from pathlib import Path
from typing import Optional

from dotenv import load_dotenv


@dataclass
class Settings:
    """Runtime configuration for the Discord bot."""

    token: str
    workbook_path: Path
    guild_id: Optional[int] = None
    default_status: str = "À déposer"


def load_settings(env_path: Path | None = None) -> Settings:
    """
    Load configuration from environment variables (optionally from a .env file).

    Required:
      - DISCORD_TOKEN: Bot token from the Discord developer portal.
      - WORKBOOK_PATH: Absolute path to the Excel file (e.g., the Nextcloud copy).

    Optional:
      - GUILD_ID: Restrict slash-command sync to a single server for faster updates.
      - DEFAULT_STATUS: Status value written to column I (defaults to "A deposer").
    """

    load_dotenv(env_path)

    token = os.getenv("DISCORD_TOKEN")
    workbook_path_raw = os.getenv("WORKBOOK_PATH")

    if not token:
        raise ValueError("DISCORD_TOKEN is required.")
    if not workbook_path_raw:
        raise ValueError("WORKBOOK_PATH is required.")

    guild_id_raw = os.getenv("GUILD_ID")
    guild_id = int(guild_id_raw) if guild_id_raw else None

    default_status = os.getenv("DEFAULT_STATUS", "À déposer")

    return Settings(
        token=token,
        workbook_path=Path(workbook_path_raw).expanduser(),
        guild_id=guild_id,
        default_status=default_status,
    )
