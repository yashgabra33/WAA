"""Workforce analytics pipeline for WAA.

This module performs RIS data cleaning, metric calculation and summary table
creation. It is intentionally separated from the Streamlit UI.
"""
from __future__ import annotations

import pandas as pd

EMP_ID = "Employee Email ID"


def run_pipeline(df_raw: pd.DataFrame) -> dict:
    """Run the workforce analytics pipeline and return the result dictionary."""
    df = df_raw.copy()
    df.columns = df.columns.str.strip()
    df = df.drop_duplicates(subset=[EMP_ID])

    text_cols = [
        "Grade", "Project Type", "Task Type", "Country",
        "Customer Name", "Resource Based SL", "Resource Based SSL",
        "RM", "Marketing Geo", "Location Category",
        "Campus/Lateral", "Hiring Channel",
    ]
    for c in text_cols:
        if c in df.columns:
            df[c] = df[c].astype(str).str.upper().str.strip()

    df["% Allocation"] = pd.to_numeric(df.get("% Allocation"), errors="coerce").fillna(0)
    df["Bench aging"] = pd.to_numeric(df.get("Bench aging"), errors="coerce").fillna(0)
    df["Total Experience"] = pd.to_numeric(df.get("Total Experience"), errors="coerce").fillna(0)

    HC = df[EMP_ID].nunique()

    bill = df[(df["Task Type"] == "BE") & (df["Grade"] != "3PS")].copy()
    bill["Weight"] = bill["% Allocation"] / 100
    Billable_HC = round(bill["Weight"].sum(), 2)

    bench = df[(df["Project Type"] == "BENCH") &
               (df["Task Type"] == "NE") &
               (~df["Grade"].isin(["3PS", "INT"]))].copy()
    Bench_HC = bench[EMP_ID].nunique()

    contract = df[df["Grade"].isin(["3PS", "3PT", "FTE", "GAP", "INT"])].copy()
    Contract_HC = contract[EMP_ID].nunique()

    Billable_pct = round(Billable_HC / HC * 100, 2) if HC else 0
    Bench_pct = round(Bench_HC / HC * 100, 2) if HC else 0
    Contract_pct = round(Contract_HC / HC * 100, 2) if HC else 0
    NonBill_pct = round(100 - Billable_pct, 2)
    avg_exp = round(df["Total Experience"].mean(), 1)

    onsite_hc = df[df["Location Category"].str.contains("ONSITE", na=False)][EMP_ID].nunique()
    offshore_hc = df[df["Location Category"].str.contains("OFFSHORE", na=False)][EMP_ID].nunique()
    campus_hc = df[df["Campus/Lateral"].str.contains("CAMPUS", na=False)][EMP_ID].nunique()
    lateral_hc = df[df["Campus/Lateral"].str.contains("LATERAL", na=False)][EMP_ID].nunique()

    avg_bench_age = round(bench["Bench aging"].mean(), 1) if Bench_HC else 0
    long_bench = bench[bench["Bench aging"] > 90][EMP_ID].nunique()

    sl = (df.groupby("Resource Based SL")
            .agg(HC=(EMP_ID, "nunique"))
            .reset_index()
            .sort_values("HC", ascending=False))

    geo = (df.groupby("Marketing Geo")
            .agg(HC=(EMP_ID, "nunique"))
            .reset_index()
            .sort_values("HC", ascending=False))

    etype = pd.DataFrame({
        "Employee Type": ["EMPLOYEE", "CONTRACTOR"],
        "HC": [HC - Contract_HC, Contract_HC],
    })

    grade = (df.groupby("Grade")
               .agg(HC=(EMP_ID, "nunique"))
               .reset_index()
               .sort_values("HC", ascending=False)
               .head(15))

    country = (df.groupby("Country")
                 .agg(HC=(EMP_ID, "nunique"))
                 .reset_index()
                 .sort_values("HC", ascending=False)
                 .head(15))

    task_dist = (df.groupby("Task Type")
                  .agg(HC=(EMP_ID, "nunique"))
                  .reset_index()
                  .sort_values("HC", ascending=False))

    bench["Bucket"] = pd.cut(
        bench["Bench aging"],
        bins=[-1, 30, 60, 90, 9999],
        labels=["<30 days", "31-60 days", "61-90 days", ">90 days"],
    )
    aging = bench.groupby("Bucket", observed=True).size().reset_index(name="HC")
    bench_loc = (bench.groupby("Country")
                     .agg(Bench_HC=(EMP_ID, "nunique"))
                     .reset_index()
                     .sort_values("Bench_HC", ascending=False))
    bench_sl = (bench.groupby("Resource Based SL")
                    .agg(Bench_HC=(EMP_ID, "nunique"))
                    .reset_index()
                    .sort_values("Bench_HC", ascending=False))

    contract_ssl = (contract.groupby("Resource Based SSL")
                          .agg(HC=(EMP_ID, "nunique"))
                          .reset_index()
                          .sort_values("HC", ascending=False))
    contract_loc = (contract.groupby("Country")
                          .agg(HC=(EMP_ID, "nunique"))
                          .reset_index()
                          .sort_values("HC", ascending=False))
    contract_grade = (contract.groupby("Grade")
                             .agg(HC=(EMP_ID, "nunique"))
                             .reset_index()
                             .sort_values("HC", ascending=False))

    rm_total = df.groupby("RM").agg(Total_HC=(EMP_ID, "nunique")).reset_index()
    rm_bill = bill.groupby("RM").agg(Billable_HC=("Weight", "sum")).reset_index()
    rm_bench = bench.groupby("RM").agg(Bench_HC=(EMP_ID, "nunique")).reset_index()
    rm = (rm_total.merge(rm_bill, on="RM", how="left")
                 .merge(rm_bench, on="RM", how="left")
                 .fillna(0))
    rm["Billable HC"] = rm["Billable_HC"].round(1)
    rm["Billable %"] = (rm["Billable_HC"] / rm["Total_HC"] * 100).round(1)
    rm["Bench %"] = (rm["Bench_HC"] / rm["Total_HC"] * 100).round(1)
    rm = rm[["RM", "Total_HC", "Billable HC", "Billable %", "Bench_HC", "Bench %"]].rename(
        columns={"Bench_HC": "Bench HC", "Total_HC": "Total HC"}
    )
    rm = rm.sort_values("Billable %", ascending=False)

    return {
        "df": df,
        "bill": bill,
        "bench": bench,
        "contract": contract,
        "HC": HC,
        "Billable_HC": Billable_HC,
        "Bench_HC": Bench_HC,
        "Contract_HC": Contract_HC,
        "Billable_pct": Billable_pct,
        "Bench_pct": Bench_pct,
        "Contract_pct": Contract_pct,
        "NonBill_pct": NonBill_pct,
        "avg_exp": avg_exp,
        "onsite_hc": onsite_hc,
        "offshore_hc": offshore_hc,
        "campus_hc": campus_hc,
        "lateral_hc": lateral_hc,
        "avg_bench_age": avg_bench_age,
        "long_bench": long_bench,
        "sl": sl,
        "geo": geo,
        "etype": etype,
        "grade": grade,
        "country": country,
        "task_dist": task_dist,
        "aging": aging,
        "bench_loc": bench_loc,
        "bench_sl": bench_sl,
        "contract_ssl": contract_ssl,
        "contract_loc": contract_loc,
        "contract_grade": contract_grade,
        "rm": rm,
    }
