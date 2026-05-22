"""Streamlit frontend for WAA — Workforce Analytics Agent Dashboard."""
from __future__ import annotations

from pathlib import Path

from dotenv import load_dotenv

from waa_ui import render_app

load_dotenv(dotenv_path=Path(__file__).resolve().parent / ".env")


def main() -> None:
    render_app()


if __name__ == "__main__":
    main()
