"""Export helpers for WAA.

Provides Excel and PowerPoint export integration for the Streamlit frontend.
"""
from __future__ import annotations

import importlib.util
import tempfile
import subprocess
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd


def build_excel_with_waa_agent(ris_bytes: bytes) -> bytes:
    script_path = Path(__file__).resolve().parent / "waa_agent.py"
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        input_path = tmpdir_path / "RIS_Synthetic.xlsx"
        output_path = tmpdir_path / f"WAA_Dashboard_{datetime.today().strftime('%Y%m%d')}.xlsx"

        input_path.write_bytes(ris_bytes)

        result = subprocess.run(
            [sys.executable, str(script_path)],
            cwd=str(tmpdir_path),
            capture_output=True,
            text=True,
        )

        if result.returncode != 0:
            raise RuntimeError(
                f"waa_agent.py failed with exit code {result.returncode}\n"
                f"stdout:\n{result.stdout}\n"
                f"stderr:\n{result.stderr}"
            )

        if not output_path.exists():
            raise FileNotFoundError(f"waa_agent.py did not produce {output_path.name}")

        return output_path.read_bytes()


def build_pptx(p: dict) -> bytes:
    """Generate the WAA PowerPoint from a completed pipeline results dict."""
    try:
        from pptx_export import build_pptx as _build
        return _build(p)
    except ImportError:
        pass

    script_path = Path(__file__).resolve().parent / "pptx_export.py"
    if not script_path.exists():
        raise FileNotFoundError(
            "pptx_export.py not found. Place it in the same directory as the app."
        )

    spec = importlib.util.spec_from_file_location("pptx_export", script_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.build_pptx(p)
