"""Streamlit UI components for WAA.

This module owns page configuration, sidebar controls, dashboard rendering,
chat integration, and export triggers.
"""
from __future__ import annotations

import io
import os
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from waa_config import validate_required_columns
from waa_exports import build_excel_with_waa_agent, build_pptx
from waa_pipeline import EMP_ID, run_pipeline
from waa_chat import azure_gpt_query


CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=DM+Sans:wght@300;400;500;600;700&family=DM+Mono:wght@400;500&display=swap');

html, body, [class*="css"] { font-family: 'DM Sans', sans-serif; }

.stApp { background: #080f1c; color: #dde4f0; }

section[data-testid="stSidebar"] {
    background: #0d1729;
    border-right: 1px solid #1e2d48;
}
section[data-testid="stSidebar"] * { color: #b8c4d8 !important; }
section[data-testid="stSidebar"] .stMarkdown h3 { color: #e8931a !important; }

.kpi-row { display: flex; gap: 10px; flex-wrap: wrap; margin: 10px 0 18px; }
.kpi-card {
    background: #0d1729;
    border: 1px solid #1e2d48;
    border-radius: 6px;
    padding: 14px 18px;
    flex: 1; min-width: 120px;
    position: relative; overflow: hidden;
    transition: transform 0.15s;
}
.kpi-card::before {
    content: '';
    position: absolute; top: 0; left: 0;
    width: 3px; height: 100%;
    background: var(--accent, #e8931a);
}
.kpi-card:hover { transform: translateY(-2px); }
.kpi-label {
    font-family: 'DM Mono', monospace;
    font-size: 9px; letter-spacing: 1.8px;
    text-transform: uppercase; color: #7a8aaa;
    margin-bottom: 6px;
}
.kpi-value {
    font-family: 'DM Serif Display', serif;
    font-size: 30px; color: #f0f5ff;
    line-height: 1;
}
.kpi-sub {
    font-size: 10px; color: #4a5a7a;
    margin-top: 4px; font-style: italic;
}

.sec-label {
    font-family: 'DM Mono', monospace;
    font-size: 9px; letter-spacing: 2.5px;
    text-transform: uppercase; color: #e8931a;
    margin: 20px 0 10px;
    padding-bottom: 5px;
    border-bottom: 1px solid #1e2d48;
}

.waa-title {
    font-family: 'DM Serif Display', serif;
    font-size: 42px; color: #f0f5ff;
    line-height: 1; margin: 0;
}
.waa-subtitle {
    font-family: 'DM Mono', monospace;
    font-size: 10px; letter-spacing: 2px;
    color: #e8931a; text-transform: uppercase;
    margin-top: 4px;
}
.waa-meta {
    font-size: 11px; color: #4a5a7a;
    margin-top: 8px; font-style: italic;
}

.alert {
    border-radius: 4px; padding: 9px 14px;
    font-size: 12px; margin-bottom: 12px;
    font-family: 'DM Mono', monospace;
}
.alert-warn  { background: #1a1200; border-left: 3px solid #e8931a; color: #f0c060; }
.alert-error { background: #1a0808; border-left: 3px solid #c0392b; color: #f08080; }
.alert-ok    { background: #081a10; border-left: 3px solid #0e7a7a; color: #60d0c0; }

.stDownloadButton > button {
    background: #e8931a !important; color: #080f1c !important;
    font-family: 'DM Mono', monospace !important;
    font-weight: 700 !important; font-size: 11px !important;
    letter-spacing: 0.8px !important; border: none !important;
    border-radius: 3px !important;
}
.stDownloadButton > button:hover { background: #c0780e !important; }

.stButton > button[kind="primary"] {
    background: #e8931a !important; color: #080f1c !important;
    font-family: 'DM Mono', monospace !important;
    font-weight: 700 !important; font-size: 11px !important;
    letter-spacing: 0.8px !important; border: none !important;
}

button[data-baseweb="tab"] {
    font-family: 'DM Mono', monospace !important;
    font-size: 10px !important; letter-spacing: 1.2px !important;
    text-transform: uppercase !important;
}

.stDataFrame { border: 1px solid #1e2d48 !important; border-radius: 6px; }

#MainMenu, footer { visibility: hidden; }
</style>
"""

NAV = "#0B3D91"
TEAL = "#0E7A7A"
AMB = "#E8931A"
CRIM = "#C0392B"
SLT = "#4A4A6A"
STL = "#1F6FBF"

CHART_BG = "rgba(0,0,0,0)"
CHART_FONT = dict(family="DM Sans", color="#b8c4d8", size=11)
CHART_TITLE_FONT = dict(family="DM Serif Display", color="#f0f5ff", size=14)
GRID_COLOR = "#1e2d48"


def configure_page() -> None:
    st.set_page_config(page_title="WAA · Workforce Analytics", page_icon="📊", layout="wide")
    st.markdown(CSS, unsafe_allow_html=True)


def _set_chat_trigger() -> None:
    st.session_state["chat_trigger"] = True


def _set_pptx_trigger() -> None:
    st.session_state["pptx_trigger"] = True


def plotly_base() -> dict:
    return dict(
        paper_bgcolor=CHART_BG,
        plot_bgcolor=CHART_BG,
        font=CHART_FONT,
        title_font=CHART_TITLE_FONT,
        xaxis=dict(gridcolor=GRID_COLOR, linecolor=GRID_COLOR,
                   tickfont=dict(color="#7a8aaa", size=10)),
        yaxis=dict(gridcolor=GRID_COLOR, linecolor=GRID_COLOR,
                   tickfont=dict(color="#7a8aaa", size=10)),
        margin=dict(l=10, r=10, t=44, b=10),
        legend=dict(font=dict(color="#b8c4d8", size=10)),
    )


def render_sidebar() -> tuple[object | None, bool]:
    with st.sidebar:
        st.markdown(
            """
            <div style="font-family:'DM Serif Display',serif; font-size:22px; color:#e8931a;
                        margin-bottom:2px;">WAA</div>
            <div style="font-family:'DM Mono',monospace; font-size:9px; letter-spacing:2px;
                        color:#4a5a7a; text-transform:uppercase; margin-bottom:20px;">
                Workforce Analytics Agent
            </div>
            """,
            unsafe_allow_html=True,
        )
        st.divider()

        st.markdown('<div class="sec-label" style="margin-top:0;">Upload Data</div>',
                    unsafe_allow_html=True)
        ris_file = st.file_uploader("RIS File (.xlsx)", type=["xlsx", "xls"],
                                    help="Resource Information System export")
        st.divider()

        ready = bool(ris_file)
        run_btn = st.button("▶  RUN PIPELINE", type="primary",
                            use_container_width=True, disabled=not ready)
        if not ready:
            st.caption("Upload RIS file to enable.")

        st.divider()
        st.markdown('<div class="sec-label" style="margin-top:0;">GPT CHATBOT</div>',
                    unsafe_allow_html=True)
        st.text_input("Azure OpenAI Endpoint", key="azure_endpoint",
                      value=os.getenv("AZURE_OPENAI_ENDPOINT", ""))
        st.text_input("Azure API Key", key="azure_api_key",
                      value=os.getenv("AZURE_OPENAI_API_KEY", ""), type="password")
        st.text_input("Deployment name", key="azure_deployment",
                      value=os.getenv("AZURE_OPENAI_DEPLOYMENT", "gpt-4.1-mini"))
        st.text_area("Prompt", key="chat_prompt", height=120,
                     placeholder="Ask questions like: how many total workforce count do we have?")
        st.button(
            "🤖 Ask GPT", type="primary", use_container_width=True,
            disabled=not st.session_state.get("run_complete", False),
            on_click=_set_chat_trigger,
        )
        if not st.session_state.get("run_complete", False):
            st.caption("Run the pipeline first to enable the chatbot.")

        st.divider()
        st.markdown(
            """
            <div style="font-family:'DM Mono',monospace; font-size:9px; color:#4a5a7a; line-height:1.9;">
                <b style="color:#e8931a">WORKFORCE OVERVIEW</b><br>
                HC · Billable · Bench · Contract<br><br>
                <b style="color:#e8931a">BENCH DASHBOARD</b><br>
                Aging · Country · Service Line<br><br>
                <b style="color:#e8931a">CONTRACT DASHBOARD</b><br>
                SSL · Country · Grade<br><br>
                <b style="color:#e8931a">RM DASHBOARD</b><br>
                Billable % · Bench HC scorecard
            </div>
            """,
            unsafe_allow_html=True,
        )
    return ris_file, run_btn


def process_run(ris_file: object | None, run_btn: bool) -> None:
    if run_btn and ris_file:
        with st.spinner("Processing RIS data…"):
            try:
                df_raw = pd.read_excel(ris_file, dtype={EMP_ID: str})
                df_raw.columns = df_raw.columns.str.strip()
                validate_required_columns(df_raw)
                p = run_pipeline(df_raw)
                ris_bytes = ris_file.getvalue() if hasattr(ris_file, "getvalue") else ris_file.read()
                p["excel_bytes"] = build_excel_with_waa_agent(ris_bytes)
                st.session_state["p"] = p
                st.session_state["run_complete"] = True
                st.session_state.pop("pptx_bytes", None)
                st.session_state["pptx_error"] = ""
            except Exception as exc:
                st.error(f"Pipeline failed: {exc}")
                st.exception(exc)
                st.session_state["run_complete"] = False


def handle_pptx_trigger() -> None:
    pptx_trigger = st.session_state.pop("pptx_trigger", False)
    if st.session_state.get("run_complete") and pptx_trigger:
        with st.spinner("Building PowerPoint presentation… (this takes ~10 seconds)"):
            try:
                pptx_bytes = build_pptx(st.session_state["p"])
                st.session_state["pptx_bytes"] = pptx_bytes
                st.session_state["pptx_error"] = ""
            except Exception as exc:
                st.session_state["pptx_bytes"] = None
                st.session_state["pptx_error"] = str(exc)


def handle_chat_trigger() -> None:
    chat_trigger = st.session_state.get("chat_trigger", False)
    if st.session_state.get("run_complete") and chat_trigger:
        prompt = (
            st.session_state.get("chat_prompt_main", "").strip()
            or st.session_state.get("chat_prompt", "").strip()
        )
        with st.spinner("Sending prompt to Azure GPT…"):
            try:
                response = azure_gpt_query(
                    prompt,
                    st.session_state["p"],
                    st.session_state.get("azure_endpoint", ""),
                    st.session_state.get("azure_api_key", ""),
                    st.session_state.get("azure_deployment", ""),
                )
                st.session_state["chat_response"] = response
                st.session_state["chat_error"] = ""
            except Exception as exc:
                st.session_state["chat_response"] = ""
                st.session_state["chat_error"] = str(exc)
            finally:
                st.session_state["chat_trigger"] = False


def render_landing_page() -> None:
    st.markdown(
        """
        <div style="padding: 52px 0 28px;">
            <div class="waa-title">Workforce<br>Analytics</div>
            <div class="waa-subtitle">WAA Dashboard · Team Aurora</div>
            <div class="waa-meta" style="max-width:500px; margin-top:12px;">
                Upload your RIS Excel file in the sidebar and run the pipeline to generate
                a live analytics dashboard with interactive charts across all four views —
                plus a downloadable formatted Excel workbook and PowerPoint presentation.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    c1, c2 = st.columns(2)
    with c1:
        st.markdown(
            """
            <div class="sec-label">Four analytical views</div>
            <div style="font-size:13px; color:#7a8aaa; line-height:2.1;">
                <span style="color:#e8931a">◆</span> Workforce Overview — HC, billable, bench, grades<br>
                <span style="color:#e8931a">◆</span> Bench Dashboard — aging, location, SL<br>
                <span style="color:#e8931a">◆</span> Contract Dashboard — SSL, country, grade mix<br>
                <span style="color:#e8931a">◆</span> RM Dashboard — billable % scorecard
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            """
            <div class="sec-label">Outputs</div>
            <div style="font-size:13px; color:#7a8aaa; line-height:2.1;">
                <span style="color:#0e7a7a">◆</span> 14+ interactive Plotly charts<br>
                <span style="color:#0e7a7a">◆</span> Filterable data tables<br>
                <span style="color:#0e7a7a">◆</span> Downloadable formatted Excel workbook<br>
                <span style="color:#0e7a7a">◆</span> 8-slide PowerPoint presentation<br>
                <span style="color:#0e7a7a">◆</span> CSV export from any table
            </div>
            """,
            unsafe_allow_html=True,
        )
    st.stop()


def _render_export_buttons(p: dict) -> None:
    hdr_l, hdr_r = st.columns([6, 2])
    with hdr_l:
        st.markdown(f"""
        <div class="waa-title" style="font-size:28px;">Workforce Analytics Dashboard</div>
        <div class="waa-meta">
            Generated {datetime.today().strftime('%d %B %Y')} · {p['HC']:,} employees
        </div>""", unsafe_allow_html=True)

    with hdr_r:
        fname_xlsx = f"WAA_Dashboard_{datetime.today().strftime('%Y%m%d')}.xlsx"
        st.download_button(
            "⬇  DOWNLOAD EXCEL", data=p["excel_bytes"], file_name=fname_xlsx,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary", use_container_width=True,
        )

        pptx_bytes = st.session_state.get("pptx_bytes")
        pptx_error = st.session_state.get("pptx_error", "")

        if pptx_bytes:
            fname_pptx = f"WAA_Dashboard_{datetime.today().strftime('%Y%m%d')}.pptx"
            st.download_button(
                "📊  DOWNLOAD PPTX", data=pptx_bytes, file_name=fname_pptx,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary", use_container_width=True,
            )
        else:
            st.button(
                "📊  EXPORT TO PPT",
                type="primary",
                use_container_width=True,
                on_click=_set_pptx_trigger,
                help="Generate an 8-slide PowerPoint presentation from the current data",
            )

        if pptx_error:
            st.error(f"PPT export failed: {pptx_error}")


def _render_kpi_strip(p: dict) -> None:
    kpis = [
        ("TOTAL HC", f"{p['HC']:,}", "unique employees", NAV, "info"),
        ("BILLABLE %", f"{p['Billable_pct']}%", f"{int(p['Billable_HC'])} wtd HC", TEAL, "ok"),
        ("BENCH %", f"{p['Bench_pct']}%", f"{p['Bench_HC']} on bench", AMB, "warn"),
        ("CONTRACT %", f"{p['Contract_pct']}%", f"{p['Contract_HC']} contractors", SLT, "warn"),
        ("AVG EXPERIENCE", f"{p['avg_exp']} yrs", "across workforce", STL, "info"),
        ("LONG BENCH >90d", f"{p['long_bench']}", "immediate action", CRIM, "error"),
        ("ONSITE HC", f"{p['onsite_hc']}", "on-site", STL, "info"),
        ("OFFSHORE HC", f"{p['offshore_hc']}", "offshore", TEAL, "ok"),
    ]
    cards_html = "".join([
        (
            f'<div class="kpi-card" style="--accent:{color};">'
            f'<div class="kpi-label">{lbl}</div>'
            f'<div class="kpi-value">{val}</div>'
            f'<div class="kpi-sub">{sub}</div></div>'
        )
        for lbl, val, sub, color, _ in kpis
    ])
    st.markdown(f'<div class="kpi-row">{cards_html}</div>', unsafe_allow_html=True)


def render_dashboard(p: dict) -> None:
    _render_export_buttons(p)
    st.divider()
    _render_kpi_strip(p)
    st.divider()

    tabs = st.tabs(["🏢 WORKFORCE", "⏳ BENCH", "📄 CONTRACT", "👤 RM SCORECARD"])

    with tabs[0]:
        _render_workforce_tab(p)
    with tabs[1]:
        _render_bench_tab(p)
    with tabs[2]:
        _render_contract_tab(p)
    with tabs[3]:
        _render_rm_tab(p)

    st.divider()
    _render_gpt_chat_section()


def _render_workforce_tab(p: dict) -> None:
    st.markdown('<div class="sec-label">HC by Service Line · Geography · Employee Type</div>',
                unsafe_allow_html=True)
    c1, c2, c3 = st.columns([2, 2, 1.2])
    with c1:
        fig = go.Figure(go.Bar(
            y=p["sl"]["Resource Based SL"], x=p["sl"]["HC"],
            orientation="h", marker_color=STL,
            text=p["sl"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=11),
        ))
        fig.update_layout(title="HC by Service Line", height=360,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        fig = go.Figure(go.Bar(
            y=p["geo"]["Marketing Geo"], x=p["geo"]["HC"],
            orientation="h", marker_color=TEAL,
            text=p["geo"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=11),
        ))
        fig.update_layout(title="HC by Marketing Geo", height=360,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c3:
        fig = go.Figure(go.Pie(
            labels=p["etype"]["Employee Type"], values=p["etype"]["HC"],
            hole=0.45,
            marker=dict(colors=[STL, AMB], line=dict(color="#080f1c", width=2)),
            textfont=dict(family="DM Mono", size=10),
        ))
        fig.update_layout(title="Employee vs Contractor", height=360,
                          paper_bgcolor=CHART_BG, font=CHART_FONT,
                          title_font=CHART_TITLE_FONT,
                          margin=dict(l=5, r=5, t=44, b=5),
                          legend=dict(font=dict(color="#b8c4d8", size=10)))
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec-label">Grade Distribution · Country · Task Type</div>',
                unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        fig = go.Figure(go.Bar(
            x=p["grade"]["Grade"], y=p["grade"]["HC"],
            marker_color=SLT,
            text=p["grade"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="HC by Grade", height=320,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        fig = go.Figure(go.Bar(
            y=p["country"]["Country"], x=p["country"]["HC"],
            orientation="h", marker_color="#0B3D91",
            text=p["country"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="HC by Country (Top 15)", height=320,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c3:
        fig = go.Figure(go.Pie(
            labels=p["task_dist"]["Task Type"], values=p["task_dist"]["HC"],
            hole=0.4,
            marker=dict(colors=px.colors.qualitative.Bold,
                        line=dict(color="#080f1c", width=2)),
            textfont=dict(family="DM Mono", size=10),
        ))
        fig.update_layout(title="Task Type Distribution", height=320,
                          paper_bgcolor=CHART_BG, font=CHART_FONT,
                          title_font=CHART_TITLE_FONT,
                          margin=dict(l=5, r=5, t=44, b=5),
                          legend=dict(font=dict(color="#b8c4d8", size=10)))
        st.plotly_chart(fig, use_container_width=True)

    if "Campus/Lateral" in p["df"].columns:
        st.markdown('<div class="sec-label">Hiring Channel</div>', unsafe_allow_html=True)
        hire_data = pd.DataFrame({
            "Type": ["CAMPUS", "LATERAL"],
            "Count": [p["campus_hc"], p["lateral_hc"]],
        })
        fig = go.Figure(go.Bar(
            x=hire_data["Type"], y=hire_data["Count"],
            marker_color=[TEAL, AMB],
            text=hire_data["Count"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=13),
            width=0.4,
        ))
        fig.update_layout(title="Campus vs Lateral Hire",
                          height=240, showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with st.expander("📋 Full Service Line Table"):
        st.dataframe(p["sl"], use_container_width=True, hide_index=True)
        buf = io.BytesIO()
        p["sl"].to_csv(buf, index=False)
        buf.seek(0)
        st.download_button("⬇ CSV", buf.getvalue(), "sl_breakdown.csv", "text/csv")


def _render_bench_tab(p: dict) -> None:
    bench_kpis = [
        ("BENCH HC", p["Bench_HC"], "on bench currently", AMB, "--accent:#e8931a"),
        ("AVG BENCH AGE", f"{p['avg_bench_age']}d", "days average", STL, "--accent:#1F6FBF"),
        ("LONG BENCH >90d", p["long_bench"], "critical — act now", CRIM, "--accent:#c0392b"),
        ("BENCH %", f"{p['Bench_pct']}%", "of total workforce", SLT, "--accent:#4a4a6a"),
    ]
    cards = "".join([
        (
            f'<div class="kpi-card" style="--accent:{color};">'
            f'<div class="kpi-label">{lbl}</div>'
            f'<div class="kpi-value">{val}</div>'
            f'<div class="kpi-sub">{sub}</div></div>'
        )
        for lbl, val, sub, color, _ in bench_kpis
    ])
    st.markdown(f'<div class="kpi-row">{cards}</div>', unsafe_allow_html=True)

    if p["long_bench"] > 0:
        st.markdown(
            f'<div class="alert alert-error">⚠ {p["long_bench"]} employee(s) on bench for >90 days. '
            f'Immediate RM intervention required.</div>', unsafe_allow_html=True)

    st.markdown('<div class="sec-label">Bench Distribution</div>', unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        aging = p["aging"].copy()
        aging["Bucket"] = aging["Bucket"].astype(str)
        BUCKET_COLORS = {
            "<30 days": "#0e7a7a",
            "31-60 days": "#e8931a",
            "61-90 days": "#1F6FBF",
            ">90 days": "#c0392b",
        }
        colors = [BUCKET_COLORS.get(b, "#4a5a7a") for b in aging["Bucket"]]
        fig = go.Figure(go.Bar(
            x=aging["Bucket"], y=aging["HC"],
            marker_color=colors,
            text=aging["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=12), width=0.5,
        ))
        fig.update_layout(title="Bench Aging Buckets",
                          xaxis_title="Tenure on Bench", yaxis_title="Headcount",
                          height=340, showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        fig = go.Figure(go.Bar(
            y=p["bench_loc"]["Country"], x=p["bench_loc"]["Bench_HC"],
            orientation="h", marker_color=CRIM,
            text=p["bench_loc"]["Bench_HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="Bench HC by Country", height=340,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c3:
        fig = go.Figure(go.Bar(
            y=p["bench_sl"]["Resource Based SL"], x=p["bench_sl"]["Bench_HC"],
            orientation="h", marker_color=TEAL,
            text=p["bench_sl"]["Bench_HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="Bench HC by Service Line", height=340,
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec-label">Bench Detail</div>', unsafe_allow_html=True)
    bench_df = p["bench"].copy()
    col1, col2 = st.columns(2)
    with col1:
        bucket_filter = st.multiselect(
            "Filter Aging Bucket",
            options=bench_df["Bucket"].astype(str).unique().tolist(),
            default=bench_df["Bucket"].astype(str).unique().tolist(),
        )
    with col2:
        sl_options = (bench_df["Resource Based SL"].unique().tolist()
                      if "Resource Based SL" in bench_df.columns else [])
        sl_filter = st.multiselect("Filter Service Line",
                                   options=sl_options, default=sl_options)

    view = bench_df[bench_df["Bucket"].astype(str).isin(bucket_filter)]
    if sl_filter and "Resource Based SL" in view.columns:
        view = view[view["Resource Based SL"].isin(sl_filter)]

    show_cols = [c for c in [EMP_ID, "Grade", "Resource Based SL",
                              "Country", "Bench aging", "Bucket", "RM"]
                 if c in view.columns]
    st.dataframe(view[show_cols], use_container_width=True, hide_index=True, height=300)
    buf = io.BytesIO()
    view[show_cols].to_csv(buf, index=False)
    buf.seek(0)
    st.download_button("⬇ Download Bench CSV", buf.getvalue(),
                       "bench_detail.csv", "text/csv")


def _render_contract_tab(p: dict) -> None:
    contract_kpis = [
        ("CONTRACT HC", p["Contract_HC"], "total contractors", SLT, ""),
        ("CONTRACT %", f"{p['Contract_pct']}%", "of workforce", AMB, ""),
        ("NON-BILL %", f"{p['NonBill_pct']}%", "not billable", CRIM, ""),
    ]
    cards = "".join([
        (
            f'<div class="kpi-card" style="--accent:{color};">'
            f'<div class="kpi-label">{lbl}</div>'
            f'<div class="kpi-value">{val}</div>'
            f'<div class="kpi-sub">{sub}</div></div>'
        )
        for lbl, val, sub, color, _ in contract_kpis
    ])
    st.markdown(f'<div class="kpi-row">{cards}</div>', unsafe_allow_html=True)

    st.markdown('<div class="sec-label">Contract Workforce Distribution</div>',
                unsafe_allow_html=True)
    c1, c2, c3 = st.columns(3)
    with c1:
        fig = go.Figure(go.Bar(
            y=p["contract_ssl"]["Resource Based SSL"],
            x=p["contract_ssl"]["HC"],
            orientation="h", marker_color=SLT,
            text=p["contract_ssl"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="Contract HC by Sub-Service Line",
                          height=380, showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        fig = go.Figure(go.Bar(
            x=p["contract_loc"]["Country"], y=p["contract_loc"]["HC"],
            marker_color=TEAL,
            text=p["contract_loc"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="Contract HC by Country",
                          height=380, showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with c3:
        fig = go.Figure(go.Bar(
            x=p["contract_grade"]["Grade"], y=p["contract_grade"]["HC"],
            marker_color="#0B3D91",
            text=p["contract_grade"]["HC"], textposition="outside",
            textfont=dict(color="#f0f5ff", size=10), width=0.5,
        ))
        fig.update_layout(title="Contract HC by Grade",
                          height=380, showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    with st.expander("📋 Contract Detail Table"):
        contract_df = p["contract"]
        show_cols = [c for c in [EMP_ID, "Grade", "Resource Based SSL",
                                  "Country", "RM"] if c in contract_df.columns]
        st.dataframe(contract_df[show_cols], use_container_width=True,
                     hide_index=True, height=320)
        buf = io.BytesIO()
        contract_df[show_cols].to_csv(buf, index=False)
        buf.seek(0)
        st.download_button("⬇ CSV", buf.getvalue(), "contract_detail.csv", "text/csv")


def _render_rm_tab(p: dict) -> None:
    rm = p["rm"].copy()
    st.markdown('<div class="sec-label">Resource Manager Performance</div>',
                unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("RMs", len(rm))
    c2.metric("Avg Billable %", f"{rm['Billable %'].mean():.1f}%")
    c3.metric("Best Billable %", f"{rm['Billable %'].max():.1f}%")
    c4.metric("Total Managed HC", int(rm["Total HC"].sum()))

    col1, col2 = st.columns(2)
    with col1:
        rm_sorted = rm.sort_values("Billable %", ascending=True)
        colors = [CRIM if v < 50 else (AMB if v < 70 else TEAL)
                  for v in rm_sorted["Billable %"]]
        fig = go.Figure(go.Bar(
            y=rm_sorted["RM"], x=rm_sorted["Billable %"],
            orientation="h", marker_color=colors,
            text=rm_sorted["Billable %"].apply(lambda x: f"{x:.1f}%"),
            textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.add_vline(x=70, line_dash="dash", line_color=AMB,
                      annotation_text="70% target",
                      annotation_font_color=AMB, annotation_font_size=10)
        fig.update_layout(
            title="Billable % by Resource Manager",
            xaxis=dict(range=[0, 105], gridcolor=GRID_COLOR,
                       linecolor=GRID_COLOR, tickfont=dict(color="#7a8aaa")),
            yaxis=dict(gridcolor=GRID_COLOR, linecolor=GRID_COLOR,
                       tickfont=dict(color="#7a8aaa", size=10)),
            height=max(340, len(rm) * 28),
            showlegend=False,
            **{k: v for k, v in plotly_base().items() if k not in ("xaxis", "yaxis")},
        )
        st.plotly_chart(fig, use_container_width=True)

    with col2:
        rm_sorted2 = rm.sort_values("Bench HC", ascending=True)
        fig = go.Figure(go.Bar(
            y=rm_sorted2["RM"], x=rm_sorted2["Bench HC"],
            orientation="h", marker_color=CRIM,
            text=rm_sorted2["Bench HC"].apply(lambda x: int(x)),
            textposition="outside",
            textfont=dict(color="#f0f5ff", size=10),
        ))
        fig.update_layout(title="Bench HC by Resource Manager",
                          height=max(340, len(rm) * 28),
                          showlegend=False, **plotly_base())
        st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec-label">Efficiency Scatter — Total HC vs Billable %</div>',
                unsafe_allow_html=True)
    fig = px.scatter(
        rm, x="Total HC", y="Billable %", size="Bench HC",
        color="Bench %", color_continuous_scale="RdYlGn_r",
        hover_name="RM", hover_data=["Bench HC", "Billable HC"],
        labels={"Total HC": "Total Managed HC", "Billable %": "Billable % of team"},
    )
    fig.add_hline(y=70, line_dash="dash", line_color=AMB,
                  annotation_text="70% billable target",
                  annotation_font_color=AMB, annotation_font_size=10)
    fig.update_layout(
        title="RM Efficiency: Managed HC vs Billable % (bubble = Bench HC)",
        height=400, **plotly_base(),
        coloraxis_colorbar=dict(title="Bench %",
                                tickfont=dict(color="#7a8aaa", size=9)),
    )
    st.plotly_chart(fig, use_container_width=True)

    st.markdown('<div class="sec-label">Full RM Scorecard</div>', unsafe_allow_html=True)
    search = st.text_input("Search RM", placeholder="Type RM name…")
    view = rm if not search else rm[rm["RM"].str.contains(search, case=False, na=False)]

    def _style_rm(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        idx = row.index.tolist()
        if "Billable %" in idx:
            bp = row["Billable %"]
            styles[idx.index("Billable %")] = (
                "background-color:#081a10;color:#6ee7b7" if bp >= 70
                else "background-color:#1a0a00;color:#fbbf24" if bp >= 50
                else "background-color:#1a0808;color:#fca5a5"
            )
        if "Bench HC" in idx:
            bh = row["Bench HC"]
            styles[idx.index("Bench HC")] = (
                "background-color:#1a0808;color:#fca5a5" if bh > 5
                else "background-color:#1a1200;color:#fde68a" if bh > 2
                else ""
            )
        return styles

    st.dataframe(view.style.apply(_style_rm, axis=1),
                 use_container_width=True, hide_index=True, height=350)
    buf = io.BytesIO()
    view.to_csv(buf, index=False)
    buf.seek(0)
    st.download_button("⬇ Download RM Scorecard CSV", buf.getvalue(),
                       "rm_scorecard.csv", "text/csv")


def _render_gpt_chat_section() -> None:
    st.markdown('<div class="sec-label">GPT Chat Interface</div>', unsafe_allow_html=True)
    c1, c2 = st.columns([4, 1])
    with c1:
        st.text_area(
            "Ask a question about the workforce data",
            key="chat_prompt_main",
            height=120,
            placeholder="e.g. How many total workforce count do we have? What is the billable percentage?",
        )
    with c2:
        st.button(
            "🤖 Ask GPT",
            type="primary",
            use_container_width=True,
            disabled=not st.session_state.get("run_complete", False),
            on_click=_set_chat_trigger,
        )

    chat_response = st.session_state.get("chat_response")
    chat_error = st.session_state.get("chat_error")
    if chat_response or chat_error:
        st.markdown('<div class="sec-label">GPT Chatbot Response</div>', unsafe_allow_html=True)
        if chat_error:
            st.error(chat_error)
        if chat_response:
            st.markdown(chat_response)


def render_app() -> None:
    configure_page()
    ris_file, run_btn = render_sidebar()
    process_run(ris_file, run_btn)
    handle_pptx_trigger()
    handle_chat_trigger()

    if not st.session_state.get("run_complete"):
        render_landing_page()
        return

    render_dashboard(st.session_state["p"])
