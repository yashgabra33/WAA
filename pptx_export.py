"""
WAA PowerPoint generator — Python wrapper.

Serialises the pipeline results dict to JSON, calls the Node.js
generate_pptx.js script, and returns the .pptx bytes.
"""
from __future__ import annotations

import json
import shutil
import subprocess
import sys
import tempfile
from datetime import datetime
from pathlib import Path

import pandas as pd


# ── Which keys from the pipeline dict to serialise ───────────────────────────
_SCALAR_KEYS = [
    "HC", "Billable_HC", "Bench_HC", "Contract_HC",
    "Billable_pct", "Bench_pct", "Contract_pct", "NonBill_pct",
    "avg_exp", "onsite_hc", "offshore_hc",
    "campus_hc", "lateral_hc",
    "avg_bench_age", "long_bench",
]

_DF_KEYS = [
    "sl", "geo", "etype", "grade", "country", "task_dist",
    "aging", "bench_loc", "bench_sl",
    "contract_ssl", "contract_loc", "contract_grade",
    "rm",
]


def _serialise_pipeline(p: dict) -> dict:
    """Convert pipeline results to a JSON-safe dict."""
    out: dict = {}

    for k in _SCALAR_KEYS:
        v = p.get(k)
        if isinstance(v, float):
            out[k] = round(v, 2)
        elif v is None:
            out[k] = 0
        else:
            out[k] = v

    for k in _DF_KEYS:
        df = p.get(k)
        if isinstance(df, pd.DataFrame) and not df.empty:
            out[k] = json.loads(df.to_json(orient="records"))
        else:
            out[k] = []

    return out


def build_pptx(p: dict) -> bytes:
    """
    Generate the WAA PowerPoint from a completed pipeline results dict.

    Returns the raw .pptx bytes (suitable for st.download_button).
    Raises RuntimeError if generation fails.
    """
    script_path = Path(__file__).resolve().parent / "generate_pptx.js"
    node_modules = Path(__file__).resolve().parent / "node_modules"

    if not script_path.exists():
        raise FileNotFoundError(
            f"generate_pptx.js not found at {script_path}. "
            "Ensure it is placed in the same directory as app.py."
        )
    if not node_modules.exists():
        raise FileNotFoundError(
            f"node_modules not found at {node_modules}. "
            "Run `npm install pptxgenjs` in the app directory."
        )

    node_executable = shutil.which("node")
    if not node_executable:
        raise FileNotFoundError(
            "Node.js is not installed or not on PATH. Install Node.js 16+ to generate PPTX."
        )

    payload = _serialise_pipeline(p)

    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir_path = Path(tmpdir)
        data_path   = tmpdir_path / "waa_data.json"
        output_path = tmpdir_path / f"WAA_Dashboard_{datetime.today().strftime('%Y%m%d')}.pptx"

        data_path.write_text(json.dumps(payload, ensure_ascii=False), encoding="utf-8")

        result = subprocess.run(
            [node_executable, str(script_path), str(data_path), str(output_path)],
            cwd=str(Path(script_path).parent),   # so require('pptxgenjs') resolves
            capture_output=True,
            text=True,
        )

        if result.returncode != 0:
            raise RuntimeError(
                f"generate_pptx.js failed (exit {result.returncode})\n"
                f"stdout:\n{result.stdout}\n"
                f"stderr:\n{result.stderr}"
            )

        if not output_path.exists():
            raise FileNotFoundError(
                "generate_pptx.js did not produce the expected output file."
            )

        return output_path.read_bytes()