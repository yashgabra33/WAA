# ===============================================================
# WAA DASHBOARD v4 — Fully Readable Charts (titles + axes + labels)
# ===============================================================

import pandas as pd
import numpy as np
from datetime import datetime
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.title import Title
from openpyxl.chart.text import Text, RichText
from openpyxl.chart.label import DataLabelList
from openpyxl.drawing.text import (
    Paragraph, ParagraphProperties, RegularTextRun, CharacterProperties,
    RichTextProperties
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# ===============================================================
# FILES
# ===============================================================

INPUT_FILE  = "RIS_Synthetic.xlsx"
OUTPUT_FILE = f"WAA_Dashboard_{datetime.today().strftime('%Y%m%d')}.xlsx"

# ===============================================================
# PALETTE
# ===============================================================

NAVY        = "0B3D91"
STEEL       = "1F6FBF"
TEAL        = "0E7A7A"
AMBER       = "E8931A"
CRIMSON     = "C0392B"
SLATE       = "4A4A6A"
LIGHT_BLUE  = "D6E8FF"
LIGHT_TEAL  = "D0F0F0"
MID_GREY    = "D9D9D9"
LIGHT_GREY  = "F5F5F7"
WHITE       = "FFFFFF"
FONT_DARK   = "1A1A2E"

# ===============================================================
# RICH-TEXT HELPERS FOR CHART ELEMENTS
# ===============================================================

def _rich_title(text, bold=True, sz=1200, color=None):
    """Build a chart Title object with custom font size (sz in 1/100 pt)."""
    rPr = CharacterProperties(b=bold, sz=sz)
    if color:
        from openpyxl.drawing.fill import ColorChoice
        # solidFill via XML workaround — just set color via solidFill string
        pass  # colour via theme is fine for now
    run  = RegularTextRun(t=text, rPr=rPr)
    para = Paragraph(r=[run])
    rich = RichText(p=[para])
    return Title(tx=Text(rich=rich), overlay=False)


def _axis_title(text, bold=True, sz=900):
    """Build an axis Title with slightly smaller bold font."""
    rPr = CharacterProperties(b=bold, sz=sz)
    run  = RegularTextRun(t=text, rPr=rPr)
    para = Paragraph(r=[run])
    rich = RichText(p=[para])
    return Title(tx=Text(rich=rich), overlay=False)


def _tick_font(axis, sz=800):
    """Apply a font size to the tick labels of an axis via txPr."""
    from openpyxl.chart.text import RichText as ChartRichText
    rPr    = CharacterProperties(sz=sz)
    para   = Paragraph(r=[RegularTextRun(t="", rPr=rPr)])
    bodyPr = RichTextProperties()
    axis.txPr = ChartRichText(bodyPr=bodyPr, p=[para])


# ===============================================================
# CELL STYLE HELPERS
# ===============================================================

def cell_border():
    s = Side(style="thin", color=MID_GREY)
    return Border(left=s, right=s, top=s, bottom=s)

def thick_border():
    s = Side(style="medium", color="888888")
    return Border(left=s, right=s, top=s, bottom=s)

def solid_fill(color):
    return PatternFill("solid", fgColor=color)

def hdr_font(color=WHITE, size=10, bold=True):
    return Font(name="Arial", color=color, bold=bold, size=size)

def body_font(color=FONT_DARK, size=10, bold=False):
    return Font(name="Arial", color=color, bold=bold, size=size)

def center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def set_col_width(ws, col_letter, width):
    ws.column_dimensions[col_letter].width = width

def set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height


def write_section_header(ws, row, col, text, color=NAVY, colspan=2):
    c = ws.cell(row, col, text)
    c.fill = solid_fill(color)
    c.font = hdr_font(WHITE, 11)
    c.alignment = center()
    c.border = thick_border()
    if colspan > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row, end_column=col + colspan - 1)
        for cc in range(col + 1, col + colspan):
            ws.cell(row, cc).border = thick_border()


def style_table(ws, header_row, data_rows, col_start, col_end, accent=NAVY):
    for c in range(col_start, col_end + 1):
        cell = ws.cell(header_row, c)
        cell.fill  = solid_fill(accent)
        cell.font  = hdr_font()
        cell.alignment = center()
        cell.border = cell_border()
    for r_idx, r in enumerate(data_rows):
        bg = LIGHT_GREY if r_idx % 2 == 0 else WHITE
        for c in range(col_start, col_end + 1):
            cell = ws.cell(r, c)
            cell.fill  = solid_fill(bg)
            cell.font  = body_font()
            cell.alignment = center()
            cell.border = cell_border()


# ===============================================================
# CHART FACTORY — every chart gets a visible title + labelled axes
# ===============================================================

def make_bar_chart(ws,
                   chart_title, x_title, y_title,
                   data_col, cat_col,
                   header_row, first_data_row, last_data_row,
                   color=NAVY, direction="col",
                   height=12, width=16,
                   y_max=None):
    """
    direction : "col" = vertical bars,  "bar" = horizontal bars

    For VERTICAL bars:   x-axis = categories (service lines, buckets …)
                         y-axis = numeric values (headcount)
    For HORIZONTAL bars: x-axis = numeric values (headcount)   [ValAx]
                         y-axis = categories                   [CatAx]
    openpyxl maps  chart.x_axis → ValAx for horizontal,
                   chart.y_axis → CatAx for horizontal.
    We set titles accordingly.
    """
    chart = BarChart()
    chart.type    = direction
    chart.legend  = None
    chart.height  = height
    chart.width   = width
    chart.style   = 2   # clean white background

    # ── chart title (large, bold) ──────────────────────────────
    chart.title = _rich_title(chart_title, bold=True, sz=1100)

    # ── axis titles + tick-label font ─────────────────────────
    if direction == "col":
        # vertical: x=categories, y=values
        chart.x_axis.title = _axis_title(x_title)
        chart.y_axis.title = _axis_title(y_title)
        chart.y_axis.scaling.min = 0
        if y_max:
            chart.y_axis.scaling.max = y_max
        chart.y_axis.numFmt  = "General"
        chart.x_axis.numFmt  = "General"
        _tick_font(chart.x_axis, sz=800)
        _tick_font(chart.y_axis, sz=800)
        # make sure category labels are not deleted
        chart.x_axis.delete = False
        chart.y_axis.delete = False
    else:
        # horizontal: openpyxl swaps x/y semantics
        # x_axis becomes the VALUE axis, y_axis the CATEGORY axis
        chart.x_axis.title = _axis_title(x_title)   # value label
        chart.y_axis.title = _axis_title(y_title)   # category label
        chart.x_axis.scaling.min = 0
        if y_max:
            chart.x_axis.scaling.max = y_max
        chart.x_axis.numFmt  = "General"
        chart.y_axis.numFmt  = "General"
        _tick_font(chart.x_axis, sz=800)
        _tick_font(chart.y_axis, sz=800)
        chart.x_axis.delete = False
        chart.y_axis.delete = False

    # ── data + categories ─────────────────────────────────────
    data_ref = Reference(ws, min_col=data_col, min_row=header_row,   max_row=last_data_row)
    cats_ref = Reference(ws, min_col=cat_col,  min_row=first_data_row, max_row=last_data_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    # ── bar colour ────────────────────────────────────────────
    chart.series[0].graphicalProperties.solidFill           = color
    chart.series[0].graphicalProperties.line.solidFill      = color

    # ── data labels (show actual value on every bar) ──────────
    dLbls = DataLabelList()
    dLbls.showVal     = True
    dLbls.showCatName = False
    dLbls.showSerName = False
    dLbls.showLegendKey = False
    # position: "outEnd" works for col charts; "outEnd" also fine for bar
    dLbls.position    = "outEnd"
    chart.series[0].dLbls = dLbls

    return chart


def make_pie_chart(ws,
                   chart_title,
                   data_col, cat_col,
                   header_row, first_data_row, last_data_row,
                   height=11, width=13):
    chart = PieChart()
    chart.title  = _rich_title(chart_title, bold=True, sz=1100)
    chart.height = height
    chart.width  = width
    chart.style  = 10

    data_ref = Reference(ws, min_col=data_col, min_row=header_row,    max_row=last_data_row)
    cats_ref = Reference(ws, min_col=cat_col,  min_row=first_data_row, max_row=last_data_row)
    chart.add_data(data_ref, titles_from_data=True)
    chart.set_categories(cats_ref)

    # Show category name + value + percentage
    dLbls = DataLabelList()
    dLbls.showVal      = True
    dLbls.showPercent  = True
    dLbls.showCatName  = True
    dLbls.showSerName  = False
    dLbls.showLegendKey = False
    dLbls.separator    = "\n"
    chart.series[0].dLbls = dLbls

    return chart


# ===============================================================
# LOAD & CLEAN
# ===============================================================

df = pd.read_excel(INPUT_FILE)
df.columns = df.columns.str.strip()

EMP_ID = "Employee Email ID"
df = df.drop_duplicates(subset=[EMP_ID])

text_cols = ["Grade", "Project Type", "Task Type", "Country",
             "Customer Name", "Resource Based SL", "Resource Based SSL",
             "RM", "Marketing Geo", "Location Category",
             "Campus/Lateral", "Hiring Channel"]
for c in text_cols:
    if c in df.columns:
        df[c] = df[c].astype(str).str.upper().str.strip()

df["% Allocation"]     = pd.to_numeric(df["% Allocation"],     errors="coerce").fillna(0)
df["Bench aging"]      = pd.to_numeric(df["Bench aging"],      errors="coerce").fillna(0)
df["Total Experience"] = pd.to_numeric(df["Total Experience"], errors="coerce").fillna(0)

# ===============================================================
# METRICS
# ===============================================================

HC = df[EMP_ID].nunique()

bill = df[(df["Task Type"] == "BE") & (df["Grade"] != "3PS")].copy()
bill["Weight"] = bill["% Allocation"] / 100
Billable_HC = round(bill["Weight"].sum(), 2)

bench = df[(df["Project Type"] == "BENCH") &
           (df["Task Type"] == "NE") &
           (~df["Grade"].isin(["3PS", "INT"]))].copy()
Bench_HC = bench[EMP_ID].nunique()

contract    = df[df["Grade"].isin(["3PS", "3PT", "FTE", "GAP", "INT"])].copy()
Contract_HC = contract[EMP_ID].nunique()

Billable_pct = round(Billable_HC / HC * 100, 2)
Bench_pct    = round(Bench_HC    / HC * 100, 2)
Contract_pct = round(Contract_HC / HC * 100, 2)
NonBill_pct  = round(100 - Billable_pct, 2)
avg_exp      = round(df["Total Experience"].mean(), 1)

onsite_hc   = df[df["Location Category"].str.contains("ONSITE",   na=False)][EMP_ID].nunique()
offshore_hc = df[df["Location Category"].str.contains("OFFSHORE",  na=False)][EMP_ID].nunique()
campus_hc   = df[df["Campus/Lateral"].str.contains("CAMPUS",  na=False)][EMP_ID].nunique()
lateral_hc  = df[df["Campus/Lateral"].str.contains("LATERAL", na=False)][EMP_ID].nunique()

avg_bench_age = round(bench["Bench aging"].mean(), 1)
long_bench    = bench[bench["Bench aging"] > 90][EMP_ID].nunique()

# ===============================================================
# TABLES
# ===============================================================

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
    "HC": [HC - Contract_HC, Contract_HC]
})

grade   = (df.groupby("Grade")
              .agg(HC=(EMP_ID, "nunique"))
              .reset_index()
              .sort_values("HC", ascending=False)
              .head(15))

country = (df.groupby("Country")
              .agg(HC=(EMP_ID, "nunique"))
              .reset_index()
              .sort_values("HC", ascending=False)
              .head(15))

bench["Bucket"] = pd.cut(
    bench["Bench aging"],
    bins=[-1, 30, 60, 90, 9999],
    labels=["<30 days", "31-60 days", "61-90 days", ">90 days"]
)
aging     = bench.groupby("Bucket", observed=True).size().reset_index(name="HC")
bench_loc = (bench.groupby("Country")
                  .agg(Bench_HC=(EMP_ID, "nunique"))
                  .reset_index()
                  .sort_values("Bench_HC", ascending=False))
bench_sl  = (bench.groupby("Resource Based SL")
                  .agg(Bench_HC=(EMP_ID, "nunique"))
                  .reset_index()
                  .sort_values("Bench_HC", ascending=False))

contract_ssl   = (contract.groupby("Resource Based SSL")
                          .agg(HC=(EMP_ID, "nunique"))
                          .reset_index()
                          .sort_values("HC", ascending=False))
contract_loc   = (contract.groupby("Country")
                          .agg(HC=(EMP_ID, "nunique"))
                          .reset_index()
                          .sort_values("HC", ascending=False))
contract_grade = (contract.groupby("Grade")
                          .agg(HC=(EMP_ID, "nunique"))
                          .reset_index()
                          .sort_values("HC", ascending=False))

task_dist = (df.groupby("Task Type")
               .agg(HC=(EMP_ID, "nunique"))
               .reset_index()
               .sort_values("HC", ascending=False))

rm_total = df.groupby("RM").agg(Total_HC=(EMP_ID, "nunique")).reset_index()
rm_bill  = bill.groupby("RM").agg(Billable_HC=("Weight", "sum")).reset_index()
rm_bench = bench.groupby("RM").agg(Bench_HC=(EMP_ID, "nunique")).reset_index()
rm = (rm_total
      .merge(rm_bill,  on="RM", how="left")
      .merge(rm_bench, on="RM", how="left")
      .fillna(0))
rm["Billable HC"] = rm["Billable_HC"].round(1)
rm["Billable %"]  = (rm["Billable_HC"] / rm["Total_HC"] * 100).round(1)
rm["Bench %"]     = (rm["Bench_HC"]    / rm["Total_HC"] * 100).round(1)
rm = rm[["RM", "Total_HC", "Billable HC", "Billable %", "Bench_HC", "Bench %"]].rename(
    columns={"Bench_HC": "Bench HC", "Total_HC": "Total HC"})
rm = rm.sort_values("Billable %", ascending=False)

# ===============================================================
# LAYOUT CONSTANTS  (all 1-indexed Excel rows/cols)
# ===============================================================

OV_KPI1_ROW      = 5
OV_KPI1_VAL_ROW  = 6
OV_KPI2_ROW      = 8
OV_KPI2_VAL_ROW  = 9
OV_SEC_HDR_ROW   = 11
OV_TBL_HDR_ROW   = 13
OV_TBL_DATA_START= 14

SL_COL1, SL_COL2   = 1, 2
GEO_COL1, GEO_COL2 = 5, 6
ET_COL1,  ET_COL2  = 9, 10

SECOND_BLOCK_START = OV_TBL_DATA_START + max(len(sl), len(geo), len(etype)) + 3

GRD_COL1, GRD_COL2 = 1, 2
CTR_COL1, CTR_COL2 = 5, 6
TSK_COL1, TSK_COL2 = 9, 10

CHART_ROW_OV = SECOND_BLOCK_START + max(len(grade), len(country), len(task_dist)) + 4

# Bench / Contract / RM shared rows
B_SEC_ROW    = 3;  B_HDR_ROW    = 4;  B_DATA_START    = 5
C_SEC_ROW    = 3;  C_HDR_ROW    = 4;  C_DATA_START    = 5
RM_SEC_ROW   = 3;  RM_HDR_ROW   = 4;  RM_DATA_START   = 5

# ===============================================================
# WRITE RAW DATA
# ===============================================================

with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
    # Workforce Overview — first block
    sl.to_excel(writer, sheet_name="Workforce Overview",
                startrow=OV_TBL_HDR_ROW - 1, startcol=SL_COL1 - 1, index=False)
    geo.to_excel(writer, sheet_name="Workforce Overview",
                 startrow=OV_TBL_HDR_ROW - 1, startcol=GEO_COL1 - 1, index=False)
    etype.to_excel(writer, sheet_name="Workforce Overview",
                   startrow=OV_TBL_HDR_ROW - 1, startcol=ET_COL1 - 1, index=False)
    # second block
    grade.to_excel(writer, sheet_name="Workforce Overview",
                   startrow=SECOND_BLOCK_START - 1, startcol=GRD_COL1 - 1, index=False)
    country.to_excel(writer, sheet_name="Workforce Overview",
                     startrow=SECOND_BLOCK_START - 1, startcol=CTR_COL1 - 1, index=False)
    task_dist.to_excel(writer, sheet_name="Workforce Overview",
                       startrow=SECOND_BLOCK_START - 1, startcol=TSK_COL1 - 1, index=False)

    # Bench Dashboard
    aging.to_excel(writer, sheet_name="Bench Dashboard",
                   startrow=B_HDR_ROW - 1, startcol=0, index=False)
    bench_loc.to_excel(writer, sheet_name="Bench Dashboard",
                       startrow=B_HDR_ROW - 1, startcol=4, index=False)
    bench_sl.to_excel(writer, sheet_name="Bench Dashboard",
                      startrow=B_HDR_ROW - 1, startcol=8, index=False)

    # Contract Dashboard
    contract_ssl.to_excel(writer, sheet_name="Contract Dashboard",
                          startrow=C_HDR_ROW - 1, startcol=0, index=False)
    contract_loc.to_excel(writer, sheet_name="Contract Dashboard",
                          startrow=C_HDR_ROW - 1, startcol=4, index=False)
    contract_grade.to_excel(writer, sheet_name="Contract Dashboard",
                            startrow=C_HDR_ROW - 1, startcol=8, index=False)

    # RM Dashboard
    rm.to_excel(writer, sheet_name="RM Dashboard",
                startrow=RM_HDR_ROW - 1, startcol=0, index=False)

# ===============================================================
# LOAD & FORMAT
# ===============================================================

wb = load_workbook(OUTPUT_FILE)

# ============================================================
# SHEET 1 — WORKFORCE OVERVIEW
# ============================================================

ws = wb["Workforce Overview"]
ws.sheet_view.showGridLines = False
ws.sheet_properties.tabColor = NAVY

# Title rows 1-2
ws.merge_cells("A1:K2")
ws["A1"].value     = "WORKFORCE ANALYTICS DASHBOARD"
ws["A1"].fill      = solid_fill(NAVY)
ws["A1"].font      = Font(name="Arial", color=WHITE, bold=True, size=18)
ws["A1"].alignment = center()
set_row_height(ws, 1, 10)
set_row_height(ws, 2, 36)

ws.merge_cells("A3:K3")
ws["A3"].value = (f"Generated: {datetime.today().strftime('%d %B %Y')}  |  "
                  f"Source: RIS Synthetic Data  |  Total Headcount: {HC:,}")
ws["A3"].fill      = solid_fill(STEEL)
ws["A3"].font      = Font(name="Arial", color=WHITE, size=9)
ws["A3"].alignment = center()
set_row_height(ws, 3, 18)
set_row_height(ws, 4, 8)

# KPI row 1
kpi1 = [
    (1, "TOTAL HC",        f"{HC:,}",            NAVY),
    (2, "BILLABLE %",      f"{Billable_pct}%",    TEAL),
    (3, "BENCH %",         f"{Bench_pct}%",       AMBER),
    (4, "CONTRACT %",      f"{Contract_pct}%",    SLATE),
    (5, "AVG EXPERIENCE",  f"{avg_exp} yrs",      STEEL),
    (6, "LONG BENCH >90d", f"{long_bench}",       CRIMSON),
    (7, "BENCH HC",        f"{Bench_HC}",         AMBER),
    (8, "BILLABLE HC",     f"{int(Billable_HC)}", TEAL),
]
for col_num, label, value, bg in kpi1:
    lbl = ws.cell(OV_KPI1_ROW, col_num, label)
    lbl.fill = solid_fill(bg);  lbl.font = Font(name="Arial", color=WHITE, bold=True, size=9)
    lbl.alignment = center();   lbl.border = cell_border()
    val = ws.cell(OV_KPI1_VAL_ROW, col_num, value)
    val.fill = solid_fill(LIGHT_BLUE)
    val.font = Font(name="Arial", color=bg, bold=True, size=14)
    val.alignment = center();   val.border = cell_border()
set_row_height(ws, OV_KPI1_ROW, 20);  set_row_height(ws, OV_KPI1_VAL_ROW, 36)
set_row_height(ws, 7, 8)

# KPI row 2
kpi2 = [
    (1, "ONSITE HC",    f"{onsite_hc}",    STEEL),
    (2, "OFFSHORE HC",  f"{offshore_hc}",  TEAL),
    (3, "CAMPUS HIRE",  f"{campus_hc}",    SLATE),
    (4, "LATERAL HIRE", f"{lateral_hc}",   CRIMSON),
    (5, "NON-BILL %",   f"{NonBill_pct}%", AMBER),
    (6, "CONTRACT HC",  f"{Contract_HC}",  SLATE),
]
for col_num, label, value, bg in kpi2:
    lbl = ws.cell(OV_KPI2_ROW, col_num, label)
    lbl.fill = solid_fill(bg);  lbl.font = Font(name="Arial", color=WHITE, bold=True, size=9)
    lbl.alignment = center();   lbl.border = cell_border()
    val = ws.cell(OV_KPI2_VAL_ROW, col_num, value)
    val.fill = solid_fill(LIGHT_TEAL)
    val.font = Font(name="Arial", color=bg, bold=True, size=13)
    val.alignment = center();   val.border = cell_border()
set_row_height(ws, OV_KPI2_ROW, 20);  set_row_height(ws, OV_KPI2_VAL_ROW, 32)
set_row_height(ws, 10, 8)

# Section headers row 11
write_section_header(ws, OV_SEC_HDR_ROW, SL_COL1,  "HC BY SERVICE LINE", NAVY,  2)
write_section_header(ws, OV_SEC_HDR_ROW, GEO_COL1, "HC BY GEOGRAPHY",    STEEL, 2)
write_section_header(ws, OV_SEC_HDR_ROW, ET_COL1,  "EMPLOYEE TYPE",      TEAL,  2)
set_row_height(ws, OV_SEC_HDR_ROW, 22)
set_row_height(ws, 12, 5)

# Style first block tables
sl_data_rows  = list(range(OV_TBL_DATA_START, OV_TBL_DATA_START + len(sl)))
geo_data_rows = list(range(OV_TBL_DATA_START, OV_TBL_DATA_START + len(geo)))
et_data_rows  = list(range(OV_TBL_DATA_START, OV_TBL_DATA_START + len(etype)))
style_table(ws, OV_TBL_HDR_ROW, sl_data_rows,  SL_COL1, SL_COL2, NAVY)
style_table(ws, OV_TBL_HDR_ROW, geo_data_rows, GEO_COL1, GEO_COL2, STEEL)
style_table(ws, OV_TBL_HDR_ROW, et_data_rows,  ET_COL1, ET_COL2, TEAL)
for r in range(OV_TBL_HDR_ROW, OV_TBL_DATA_START + max(len(sl), len(geo), len(etype)) + 1):
    set_row_height(ws, r, 17)

# Second block
sb_sec_row   = SECOND_BLOCK_START - 2
sb_hdr_row   = SECOND_BLOCK_START
sb_data_start= SECOND_BLOCK_START + 1
set_row_height(ws, sb_sec_row - 1, 10)
write_section_header(ws, sb_sec_row, GRD_COL1, "HC BY GRADE",    SLATE, 2)
write_section_header(ws, sb_sec_row, CTR_COL1, "HC BY COUNTRY",  NAVY,  2)
write_section_header(ws, sb_sec_row, TSK_COL1, "TASK TYPE DIST", TEAL,  2)
set_row_height(ws, sb_sec_row, 22)

grd_rows = list(range(sb_data_start, sb_data_start + len(grade)))
ctr_rows = list(range(sb_data_start, sb_data_start + len(country)))
tsk_rows = list(range(sb_data_start, sb_data_start + len(task_dist)))
style_table(ws, sb_hdr_row, grd_rows, GRD_COL1, GRD_COL2, SLATE)
style_table(ws, sb_hdr_row, ctr_rows, CTR_COL1, CTR_COL2, NAVY)
style_table(ws, sb_hdr_row, tsk_rows, TSK_COL1, TSK_COL2, TEAL)
for r in range(sb_hdr_row, sb_data_start + max(len(grade), len(country), len(task_dist)) + 1):
    set_row_height(ws, r, 17)

for col, w in [("A",24),("B",10),("C",4),("D",4),
               ("E",22),("F",10),("G",4),("H",4),
               ("I",18),("J",10),("K",10)]:
    set_col_width(ws, col, w)

# ── Charts — Workforce Overview ────────────────────────────────
sl_last  = OV_TBL_DATA_START + len(sl)  - 1
geo_last = OV_TBL_DATA_START + len(geo) - 1
et_last  = OV_TBL_DATA_START + len(etype) - 1

ws.add_chart(
    make_bar_chart(ws,
        chart_title="Headcount by Service Line",
        x_title="Service Line", y_title="Headcount (# employees)",
        data_col=SL_COL2, cat_col=SL_COL1,
        header_row=OV_TBL_HDR_ROW, first_data_row=OV_TBL_DATA_START, last_data_row=sl_last,
        color=STEEL, direction="col", height=13, width=17),
    f"A{CHART_ROW_OV}")

ws.add_chart(
    make_bar_chart(ws,
        chart_title="Headcount by Marketing Geography",
        x_title="Headcount (# employees)", y_title="Geography",
        data_col=GEO_COL2, cat_col=GEO_COL1,
        header_row=OV_TBL_HDR_ROW, first_data_row=OV_TBL_DATA_START, last_data_row=geo_last,
        color=TEAL, direction="bar", height=13, width=15),
    f"J{CHART_ROW_OV}")

ws.add_chart(
    make_pie_chart(ws,
        chart_title="Employee vs Contractor Split",
        data_col=ET_COL2, cat_col=ET_COL1,
        header_row=OV_TBL_HDR_ROW, first_data_row=OV_TBL_DATA_START, last_data_row=et_last,
        height=11, width=13),
    f"R{CHART_ROW_OV}")

# ============================================================
# SHEET 2 — BENCH DASHBOARD
# ============================================================

ws2 = wb["Bench Dashboard"]
ws2.sheet_view.showGridLines = False
ws2.sheet_properties.tabColor = AMBER

ws2.merge_cells("A1:L2")
ws2["A1"].value = (f"BENCH ANALYTICS  |  Total Bench HC: {Bench_HC}  |  "
                   f"Avg Bench Age: {avg_bench_age} days  |  Long Bench (>90d): {long_bench}")
ws2["A1"].fill      = solid_fill(AMBER)
ws2["A1"].font      = Font(name="Arial", color=WHITE, bold=True, size=12)
ws2["A1"].alignment = center()
set_row_height(ws2, 1, 10);  set_row_height(ws2, 2, 28)

write_section_header(ws2, B_SEC_ROW, 1, "BENCH AGING BUCKETS",   NAVY,  2)
write_section_header(ws2, B_SEC_ROW, 5, "BENCH BY COUNTRY",      STEEL, 2)
write_section_header(ws2, B_SEC_ROW, 9, "BENCH BY SERVICE LINE", TEAL,  2)
set_row_height(ws2, B_SEC_ROW, 22)

aging_rows = list(range(B_DATA_START, B_DATA_START + len(aging)))
bloc_rows  = list(range(B_DATA_START, B_DATA_START + len(bench_loc)))
bsl_rows   = list(range(B_DATA_START, B_DATA_START + len(bench_sl)))
style_table(ws2, B_HDR_ROW, aging_rows, 1, 2, NAVY)
style_table(ws2, B_HDR_ROW, bloc_rows,  5, 6, STEEL)
style_table(ws2, B_HDR_ROW, bsl_rows,   9, 10, TEAL)

for r in range(B_HDR_ROW, B_DATA_START + max(len(aging), len(bench_loc), len(bench_sl)) + 2):
    set_row_height(ws2, r, 17)
for col, w in [("A",20),("B",10),("C",4),("D",4),
               ("E",20),("F",10),("G",4),("H",4),
               ("I",22),("J",10)]:
    set_col_width(ws2, col, w)

bench_chart_row = B_DATA_START + max(len(aging), len(bench_loc), len(bench_sl)) + 3

ws2.add_chart(
    make_bar_chart(ws2,
        chart_title="Bench Headcount by Aging Bucket",
        x_title="Aging Bucket (days on bench)", y_title="Headcount (# employees)",
        data_col=2, cat_col=1,
        header_row=B_HDR_ROW, first_data_row=B_DATA_START, last_data_row=B_DATA_START + len(aging) - 1,
        color=AMBER, direction="col", height=13, width=15),
    f"A{bench_chart_row}")

ws2.add_chart(
    make_bar_chart(ws2,
        chart_title="Bench Headcount by Country",
        x_title="Headcount (# employees)", y_title="Country",
        data_col=6, cat_col=5,
        header_row=B_HDR_ROW, first_data_row=B_DATA_START, last_data_row=B_DATA_START + len(bench_loc) - 1,
        color=CRIMSON, direction="bar", height=13, width=15),
    f"J{bench_chart_row}")

ws2.add_chart(
    make_bar_chart(ws2,
        chart_title="Bench Headcount by Service Line",
        x_title="Headcount (# employees)", y_title="Service Line",
        data_col=10, cat_col=9,
        header_row=B_HDR_ROW, first_data_row=B_DATA_START, last_data_row=B_DATA_START + len(bench_sl) - 1,
        color=TEAL, direction="bar", height=13, width=15),
    f"R{bench_chart_row}")

# ============================================================
# SHEET 3 — CONTRACT DASHBOARD
# ============================================================

ws3 = wb["Contract Dashboard"]
ws3.sheet_view.showGridLines = False
ws3.sheet_properties.tabColor = SLATE

ws3.merge_cells("A1:L2")
ws3["A1"].value = (f"CONTRACT WORKFORCE ANALYTICS  |  "
                   f"Total Contract HC: {Contract_HC}  ({Contract_pct}% of workforce)")
ws3["A1"].fill      = solid_fill(SLATE)
ws3["A1"].font      = Font(name="Arial", color=WHITE, bold=True, size=12)
ws3["A1"].alignment = center()
set_row_height(ws3, 1, 10);  set_row_height(ws3, 2, 28)

write_section_header(ws3, C_SEC_ROW, 1, "BY SUB-SERVICE LINE", NAVY,  2)
write_section_header(ws3, C_SEC_ROW, 5, "BY COUNTRY",          STEEL, 2)
write_section_header(ws3, C_SEC_ROW, 9, "BY GRADE",            TEAL,  2)
set_row_height(ws3, C_SEC_ROW, 22)

cssl_rows   = list(range(C_DATA_START, C_DATA_START + len(contract_ssl)))
cloc_rows   = list(range(C_DATA_START, C_DATA_START + len(contract_loc)))
cgrade_rows = list(range(C_DATA_START, C_DATA_START + len(contract_grade)))
style_table(ws3, C_HDR_ROW, cssl_rows,   1, 2, NAVY)
style_table(ws3, C_HDR_ROW, cloc_rows,   5, 6, STEEL)
style_table(ws3, C_HDR_ROW, cgrade_rows, 9, 10, TEAL)

for r in range(C_HDR_ROW, C_DATA_START + max(len(contract_ssl), len(contract_loc), len(contract_grade)) + 2):
    set_row_height(ws3, r, 17)
for col, w in [("A",28),("B",10),("C",4),("D",4),
               ("E",20),("F",10),("G",4),("H",4),
               ("I",16),("J",10)]:
    set_col_width(ws3, col, w)

c_chart_row = C_DATA_START + max(len(contract_ssl), len(contract_loc), len(contract_grade)) + 3

ws3.add_chart(
    make_bar_chart(ws3,
        chart_title="Contract HC by Sub-Service Line",
        x_title="Headcount (# employees)", y_title="Sub-Service Line",
        data_col=2, cat_col=1,
        header_row=C_HDR_ROW, first_data_row=C_DATA_START, last_data_row=C_DATA_START + len(contract_ssl) - 1,
        color=SLATE, direction="bar", height=13, width=15),
    f"A{c_chart_row}")

ws3.add_chart(
    make_bar_chart(ws3,
        chart_title="Contract HC by Country",
        x_title="Country", y_title="Headcount (# employees)",
        data_col=6, cat_col=5,
        header_row=C_HDR_ROW, first_data_row=C_DATA_START, last_data_row=C_DATA_START + len(contract_loc) - 1,
        color=TEAL, direction="col", height=13, width=15),
    f"J{c_chart_row}")

ws3.add_chart(
    make_bar_chart(ws3,
        chart_title="Contract HC by Grade",
        x_title="Grade", y_title="Headcount (# employees)",
        data_col=10, cat_col=9,
        header_row=C_HDR_ROW, first_data_row=C_DATA_START, last_data_row=C_DATA_START + len(contract_grade) - 1,
        color=NAVY, direction="col", height=13, width=13),
    f"R{c_chart_row}")

# ============================================================
# SHEET 4 — RM DASHBOARD
# ============================================================

ws4 = wb["RM Dashboard"]
ws4.sheet_view.showGridLines = False
ws4.sheet_properties.tabColor = TEAL

ws4.merge_cells("A1:L2")
ws4["A1"].value     = "RESOURCE MANAGER PERFORMANCE DASHBOARD"
ws4["A1"].fill      = solid_fill(TEAL)
ws4["A1"].font      = Font(name="Arial", color=WHITE, bold=True, size=14)
ws4["A1"].alignment = center()
set_row_height(ws4, 1, 10);  set_row_height(ws4, 2, 30)

write_section_header(ws4, RM_SEC_ROW, 1, "RM SCORECARD — Sorted by Billable %", NAVY, 6)
set_row_height(ws4, RM_SEC_ROW, 22)

rm_data_rows = list(range(RM_DATA_START, RM_DATA_START + len(rm)))
style_table(ws4, RM_HDR_ROW, rm_data_rows, 1, 6, NAVY)
for r in range(RM_HDR_ROW, RM_DATA_START + len(rm) + 1):
    set_row_height(ws4, r, 17)

bill_col_ltr = get_column_letter(4)
ws4.conditional_formatting.add(
    f"{bill_col_ltr}{RM_DATA_START}:{bill_col_ltr}{RM_DATA_START + len(rm) - 1}",
    ColorScaleRule(
        start_type="min",        start_color="C0392B",
        mid_type="percentile",   mid_value=50, mid_color="F7DC6F",
        end_type="max",          end_color="27AE60"))

for col, w in [("A",28),("B",10),("C",12),("D",12),("E",10),("F",10)]:
    set_col_width(ws4, col, w)

rm_chart_row = RM_DATA_START + len(rm) + 3
rm_last      = RM_DATA_START + len(rm) - 1

ws4.add_chart(
    make_bar_chart(ws4,
        chart_title="Billable % by Resource Manager",
        x_title="Billable % (target: higher is better)", y_title="Resource Manager",
        data_col=4, cat_col=1,
        header_row=RM_HDR_ROW, first_data_row=RM_DATA_START, last_data_row=rm_last,
        color=TEAL, direction="bar",
        height=max(13, len(rm) * 0.7), width=19, y_max=100),
    f"A{rm_chart_row}")

ws4.add_chart(
    make_bar_chart(ws4,
        chart_title="Bench HC by Resource Manager",
        x_title="Bench Headcount (# employees)", y_title="Resource Manager",
        data_col=5, cat_col=1,
        header_row=RM_HDR_ROW, first_data_row=RM_DATA_START, last_data_row=rm_last,
        color=CRIMSON, direction="bar",
        height=max(13, len(rm) * 0.7), width=19),
    f"M{rm_chart_row}")

# ============================================================
# UNIFORM ROW HEIGHT PASS
# ============================================================

for ws_item in wb.worksheets:
    for row in ws_item.iter_rows():
        rn = row[0].row
        if ws_item.row_dimensions[rn].height in (0, None, 15):
            ws_item.row_dimensions[rn].height = 17

# ============================================================
# SAVE
# ============================================================

wb.save(OUTPUT_FILE)
print("=" * 52)
print("  WAA Dashboard v4 — Created Successfully")
print(f"  Output: {OUTPUT_FILE}")
print("=" * 52)