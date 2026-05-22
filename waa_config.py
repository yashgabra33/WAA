"""Configuration helpers for WAA.

This module centralises metric validation and required column loading so the
Streamlit app remains focused on presentation.
"""
from __future__ import annotations

import json
from pathlib import Path

import pandas as pd


def load_metric_config() -> dict:
    """Load metric configuration from metric_config.json."""
    config_path = Path(__file__).resolve().parent / "metric_config.json"
    if not config_path.exists():
        raise FileNotFoundError(f"Metric configuration file not found: {config_path}")
    try:
        return json.loads(config_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ValueError(f"Invalid JSON in metric_config.json: {exc}") from exc


def validate_required_columns(df: pd.DataFrame, config: dict | None = None) -> None:
    """Validate that the uploaded RIS file includes required columns."""
    if config is None:
        config = load_metric_config()
    required = config.get("required_columns", [])
    missing = [col for col in required if col not in df.columns]
    if missing:
        raise ValueError("Missing required columns: " + ", ".join(missing))
