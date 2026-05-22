"""Azure OpenAI helper functions for WAA."""
from __future__ import annotations

import json
import os
import urllib.error
import urllib.request

import pandas as pd

AZURE_OPENAI_ENDPOINT = os.getenv("AZURE_OPENAI_ENDPOINT", "")
AZURE_OPENAI_API_KEY = os.getenv("AZURE_OPENAI_API_KEY", "")
AZURE_OPENAI_DEPLOYMENT = os.getenv("AZURE_OPENAI_DEPLOYMENT", "gpt-4.1-mini")
AZURE_OPENAI_API_VERSION = os.getenv("AZURE_OPENAI_API_VERSION", "2024-12-01-preview")


def _df_to_string(df: pd.DataFrame, cols: list[str] | None = None) -> str:
    if df.empty:
        return "N/A"
    if cols:
        df = df[[c for c in cols if c in df.columns]]
    return df.head(15).to_string(index=False)


def build_data_context(p: dict) -> str:
    return f"""
Workforce Analytics Data Summary
=================================
Total HC            : {p.get('HC', 'N/A')}
Billable HC         : {p.get('Billable_HC', 'N/A')}  ({p.get('Billable_pct', 'N/A')}%)
Bench HC            : {p.get('Bench_HC', 'N/A')}  ({p.get('Bench_pct', 'N/A')}%)
Contract HC         : {p.get('Contract_HC', 'N/A')}  ({p.get('Contract_pct', 'N/A')}%)
Non-Billable %      : {p.get('NonBill_pct', 'N/A')}%
Avg Experience      : {p.get('avg_exp', 'N/A')} years
Onsite HC           : {p.get('onsite_hc', 'N/A')}
Offshore HC         : {p.get('offshore_hc', 'N/A')}
Campus Hires HC     : {p.get('campus_hc', 'N/A')}
Lateral Hires HC    : {p.get('lateral_hc', 'N/A')}
Avg Bench Age       : {p.get('avg_bench_age', 'N/A')} days
Long Bench (>90d)   : {p.get('long_bench', 'N/A')}

--- HC by Service Line ---
{_df_to_string(p.get('sl', pd.DataFrame()))}

--- HC by Marketing Geo ---
{_df_to_string(p.get('geo', pd.DataFrame()))}

--- HC by Grade (top 15) ---
{_df_to_string(p.get('grade', pd.DataFrame()))}

--- HC by Country (top 15) ---
{_df_to_string(p.get('country', pd.DataFrame()))}

--- Task Type Distribution ---
{_df_to_string(p.get('task_dist', pd.DataFrame()))}

--- Bench Aging Buckets ---
{_df_to_string(p.get('aging', pd.DataFrame()))}

--- Bench HC by Country ---
{_df_to_string(p.get('bench_loc', pd.DataFrame()))}

--- Bench HC by Service Line ---
{_df_to_string(p.get('bench_sl', pd.DataFrame()))}

--- Contract HC by Sub-Service Line ---
{_df_to_string(p.get('contract_ssl', pd.DataFrame()))}

--- Contract HC by Country ---
{_df_to_string(p.get('contract_loc', pd.DataFrame()))}

--- Contract HC by Grade ---
{_df_to_string(p.get('contract_grade', pd.DataFrame()))}

--- RM Scorecard (top 15 by Billable %) ---
{_df_to_string(p.get('rm', pd.DataFrame()))}
""".strip()


def azure_gpt_query(prompt: str, p: dict, endpoint: str | None = None, api_key: str | None = None, deployment: str | None = None) -> str:
    if not prompt:
        raise ValueError("A prompt is required.")

    endpoint = (endpoint or AZURE_OPENAI_ENDPOINT or "").rstrip("/")
    api_key = api_key or AZURE_OPENAI_API_KEY
    deployment = deployment or AZURE_OPENAI_DEPLOYMENT

    if not endpoint or not api_key or not deployment:
        raise ValueError("Azure endpoint, API key, and deployment name are required.")

    url = (
        f"{endpoint}/openai/deployments/{deployment}/chat/completions"
        f"?api-version={AZURE_OPENAI_API_VERSION}"
    )

    payload = {
        "messages": [
            {"role": "system", "content": (
                "You are a workforce analytics assistant. "
                "Answer questions accurately and concisely using only the "
                "data provided by the user. Do not make up numbers."
            )},
            {"role": "user", "content": (
                f"Here is the current workforce data:\n\n{build_data_context(p)}"
                f"\n\nQuestion: {prompt}"
            )},
        ],
        "temperature": 0.0,
        "max_tokens": 600,
    }

    req = urllib.request.Request(
        url,
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json", "api-key": api_key},
        method="POST",
    )

    try:
        with urllib.request.urlopen(req, timeout=180) as resp:
            response = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        body = exc.read().decode("utf-8", errors="replace")
        raise RuntimeError(f"Azure OpenAI request failed ({exc.code}): {body}") from exc
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Azure OpenAI request failed: {exc}") from exc

    try:
        return response["choices"][0]["message"]["content"].strip()
    except (KeyError, IndexError) as exc:
        raise RuntimeError(f"Unexpected response format: {response}") from exc
