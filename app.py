# -*- coding: utf-8 -*-
"""
Created on Tue Feb 17 18:56:08 2026

@author: xiaoa
"""

# -*- coding: utf-8 -*-
"""
Insights from Market FTT Washers — Plotly Dash App
Includes:
- Simple clean hero header (left title + right brand badge)
- Project dropdown monthly trend (Card 1)
- Calendar view (Card 2)
- Machine threshold selector (Card 3)
- Histogram (Card 4)
"""

import re
import glob
from pathlib import Path
from typing import Optional, Dict, List

import pandas as pd

from dash import Dash, dcc, html, Input, Output
import dash_bootstrap_components as dbc
import plotly.graph_objects as go
import plotly.express as px


# =========================================================
# CONFIG
# =========================================================
DATA_DIR = "./"
APP_TITLE = "Insights from Market FTT Washers"
APP_BRAND = "FPA Fabric Care"
external_stylesheets = [dbc.themes.MINTY]


# =========================================================
# HELPERS
# =========================================================
def extract_yyyymm(fname: str) -> Optional[int]:
    m = re.search(r"(20\d{4})", Path(fname).name)
    return int(m.group(1)) if m else None

def yyyymm_to_month_end(yyyymm: int) -> pd.Timestamp:
    yy = yyyymm // 100
    mm = yyyymm % 100
    if mm == 12:
        return pd.Timestamp(yy + 1, 1, 1) - pd.Timedelta(days=1)
    return pd.Timestamp(yy, mm + 1, 1) - pd.Timedelta(days=1)


def read_xlsx(path: str, sheet: str) -> pd.DataFrame:
    return pd.read_excel(path, sheet_name=sheet, engine="openpyxl")

def ensure_cols(df: pd.DataFrame, cols: List[str], context: str):
    missing = [c for c in cols if c not in df.columns]
    if missing:
        raise RuntimeError(f"Missing columns {missing} in {context}")

def pick_col(df: pd.DataFrame, choices: List[str], ctx: str) -> str:
    for c in choices:
        if c in df.columns:
            return c
    raise RuntimeError(f"No matching column among {choices} in {ctx}")

def filter_by_date(df, col, s, e):
    if s is None or e is None:
        return df
    mask = (df[col] >= pd.to_datetime(s)) & (df[col] <= pd.to_datetime(e))
    return df.loc[mask]


# =========================================================
# LOAD FILES
# =========================================================
files = sorted(glob.glob(str(Path(DATA_DIR) / "*.xlsx")))
file_map = {ym: f for f in files if (ym := extract_yyyymm(f))}

if not file_map:
    raise RuntimeError("No valid *.xlsx with YYYYMM found.")


# =========================================================
# SUMMARY (PROJECT‑BASED)
# =========================================================
summary_rows = []

for yyyymm, f in sorted(file_map.items()):
    df = read_xlsx(f, "summary")
    proj_col = pick_col(df, ["Project name", "Project Name", "project_name"], f)
    val_col = pick_col(df, ["value", "Value", "VALUE"], f)

    tmp = df[[proj_col, val_col]].dropna()
    for _, r in tmp.iterrows():
        summary_rows.append({
            "project": str(r[proj_col]),
            "value": float(r[val_col]),
            "yyyymm": yyyymm,
            "month_end": yyyymm_to_month_end(yyyymm),
        })

summary_all_df = pd.DataFrame(summary_rows)
projects = sorted(summary_all_df["project"].unique().tolist())
_default_project = projects[0]

def summary_df_for(p):
    df = summary_all_df[summary_all_df["project"] == p]
    return df.sort_values("month_end").reset_index(drop=True)


# =========================================================
# CALENDAR (UNCHANGED)
# =========================================================
calendar_frames = []
for f in file_map.values():
    df = read_xlsx(f, "calendar_pivot")
    ensure_cols(df, ["calendar_day_NZ", "record_count"], f)
    calendar_frames.append(df[["calendar_day_NZ", "record_count"]])

calendar_df = pd.concat(calendar_frames)
calendar_df["calendar_day_NZ"] = pd.to_datetime(calendar_df["calendar_day_NZ"])
calendar_df = calendar_df.dropna().sort_values("calendar_day_NZ")

cal_min_date = calendar_df["calendar_day_NZ"].min().date()
cal_max_date = calendar_df["calendar_day_NZ"].max().date()


# =========================================================
# MACHINE (UNCHANGED)
# =========================================================
latest_yyyymm = max(file_map.keys())
machine_df = read_xlsx(file_map[latest_yyyymm], "machine_pivot")
ensure_cols(machine_df, ["hb_mac", "usage_total_machine"], "machine_pivot")

machine_df = machine_df.dropna(subset=["hb_mac"]).copy()
machine_df["hb_mac"] = machine_df["hb_mac"].astype(str)

machine_base_agg = (
    machine_df.groupby("hb_mac", as_index=False)["usage_total_machine"]
              .sum()
              .sort_values("usage_total_machine", ascending=False)
)

# =========================================================
# HISTOGRAM (UNCHANGED)
# =========================================================
anon_frames = []
for f in file_map.values():
    df = read_xlsx(f, "anonymized_data")
    ensure_cols(df, ["calendar_day_NZ", "load_size_detected"], f)
    anon_frames.append(df[["calendar_day_NZ", "load_size_detected"]])

anon_df = pd.concat(anon_frames)
anon_df["calendar_day_NZ"] = pd.to_datetime(anon_df["calendar_day_NZ"])
anon_df = anon_df.dropna()
anon_df = anon_df[
    anon_df["load_size_detected"].between(0, 9)
].copy()
anon_df.sort_values("calendar_day_NZ", inplace=True)

hist_min_date = anon_df["calendar_day_NZ"].min().date()
hist_max_date = anon_df["calendar_day_NZ"].max().date()


# ===== KPIs for the latest month =====
latest_month_end = yyyymm_to_month_end(latest_yyyymm)
latest_month_start = latest_month_end.replace(day=1)
latest_month_label = latest_month_end.strftime("%b. %Y")  # e.g., "Oct. 2025"

# Connected FTT washers in latest month:
# Sum of 'value' across all projects for the latest yyyymm in 'summary' sheet
kpi_connected = int(
    summary_all_df.loc[summary_all_df["yyyymm"] == latest_yyyymm, "value"].iloc[0]
)

# Cycle Runs in latest month:
# Sum of record_count in calendar_df within the latest month date range
kpi_cycles = int(
    calendar_df.loc[
        (calendar_df["calendar_day_NZ"] >= latest_month_start) &
        (calendar_df["calendar_day_NZ"] <= latest_month_end),
        "record_count"
    ].sum()
)

# Small helper to render KPI cards
def kpi_card(title: str, value: int) -> dbc.Card:
    return dbc.Card(
        dbc.CardBody(
            [
                html.Div(title, className="small", style={"color": "black"}),   # ← title in black
                html.H2(f"{value:,}", className="mb-0 fw-bold", style={"color": "black"}),  # ← value in black
            ]
        ),
        className="mb-3 shadow-sm",
    )

# =========================================================
# FIGURES
# =========================================================
def build_summary_fig(df, project):
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df["month_end"], y=df["value"],
        mode="lines+markers",
        line=dict(width=2, color="#1f77b4"),
        marker=dict(size=6),
        name=project,
    ))
    fig.update_layout(
        title=f"Monthly Trend — {project}",
        xaxis_title="Month (Month‑End)",
        yaxis_title="Connected Washers",
        height=420,
        margin=dict(l=40,r=20,t=60,b=40),
        hovermode="x unified",
    )
    fig.update_xaxes(tickformat="%Y %b")
    return fig


def build_calendar_fig(df):
    fig = go.Figure()
    fig.add_trace(go.Scatter(
        x=df["calendar_day_NZ"], y=df["record_count"],
        mode="lines+markers",
        line=dict(color="#1f77b4"),
        marker=dict(size=4),
    ))
    fig.update_layout(
        title="Records per Calendar Day",
        xaxis_title="Calendar Day",
        yaxis_title="Cycle Runs",
        height=420,
        hovermode="x unified",
        margin=dict(l=40,r=20,t=60,b=40),
    )
    return fig


def build_machine_fig(df, yyyymm):
    title = f"Machine Usage (Latest: {yyyymm})"
    fig = go.Figure()
    fig.add_trace(go.Bar(
        x=df["hb_mac"], y=df["usage_total_machine"],
        marker_color="#1f77b4"
    ))
    fig.update_layout(
        title=title,
        xaxis_title="Machine",
        yaxis_title="Usage Count",
        height=520,
        margin=dict(l=40,r=20,t=60,b=120),
        bargap=0.1,
    )
    fig.update_xaxes(tickangle=-60)
    return fig


def build_hist_fig(df):
    fig = px.histogram(
        df, x="load_size_detected",
        histnorm="probability",
        range_x=[0,9],
    )
    fig.update_traces(
        xbins=dict(start=0, end=9, size=0.2),
        marker_line_color="white",
        marker_color="#1f77b4",
        marker_line_width=1,
    )
    fig.update_layout(
        title="Load Size Distribution (Probability)",
        xaxis_title="Load Size (kg)",
        yaxis_title="Probability",
        height=420,
        margin=dict(l=40,r=20,t=60,b=40),
    )
    return fig


# =========================================================
# DASH APP
# =========================================================
app = Dash(__name__, external_stylesheets=external_stylesheets)
server = app.server

# Match the page title (hero) background
HERO_BG = "linear-gradient(180deg, #E5ECF6 0%, #D6E3F1 100%)"  # same as hero background
HERO_FG = "black"  # header text color on that light gradient

# Visible solid border color (dark blue-gray that complements the hero gradient)
CARD_BORDER_COLOR = "#7A94B8"  # tweak to "#6B86AB" (darker) or "#8DA5C4" (lighter) if you like

CARD_BORDER_STYLE = {
    "border": f"1px solid {CARD_BORDER_COLOR}",
    "borderRadius": "0.5rem",
}


# =========================================================
# HERO HEADER (simple, clean, reliable)
# =========================================================
hero_header = html.Div(
    style={
        "background": HERO_BG,
        "color": "white",
        "padding": "40px 0 70px",
        "textAlign": "center",
        "position": "relative",
        "marginBottom": "20px",
    },
    children=[
        dbc.Row(
            [
                dbc.Col(
                    html.H1("Insights from Market FTT Washers",
                            style={"fontWeight": 700, "fontSize": "38px", "margin": 0}),
                    md=9, sm=12
                ),
                dbc.Col(
                    html.Div(
                        [
                            html.Span("FPA", style={
                                "display": "inline-block",
                                "padding": "6px 10px",
                                "background": "black",
                                "color": "white",
                                "borderRadius": "6px",
                                "fontWeight": 700,
                                "marginRight": "8px",
                            }),
                            html.Span("Fabric Care", style={"color": "#4A5568"}),
                        ],
                        style={
                            "display": "inline-flex",
                            "alignItems": "center",
                            "background": "rgba(255,255,255,.2)",
                            "padding": "6px 14px",
                            "borderRadius": "999px",
                            "fontWeight": 600,
                        },
                    ),
                    md=3, sm=12,
                    style={"textAlign": "right", "paddingTop": "12px"},
                )
            ],
            className="g-0",
        )
    ]
)


# =========================================================
# LAYOUT
# =========================================================
app.layout = dbc.Container(
    fluid=True,
    children=[
        # Full-width hero header (leave as-is)
        hero_header,

        # Everything below uses 80% page width (centered)
        html.Div(
                [
                # --- KPI row (narrow, black text, month label with dot) ---
                dbc.Row(
                        [
                        dbc.Col(
                            kpi_card(
                                f"Connected FTT washers in {latest_month_label}",
                                kpi_connected
                            ),
                            md=4, sm=12
                        ),
                        dbc.Col(
                            kpi_card(
                                f"Cycle Runs in {latest_month_label}",
                                kpi_cycles
                            ),
                            md=4, sm=12
                        ),
                        ],
                        className="mt-2 mb-2"
                        ),

                # ---------- CARD 1 ----------
                dbc.Card([
                        dbc.CardHeader(
                            "Monthly Connected Washer Trend by Project",
                            style={"background": HERO_BG, "color": HERO_FG}
                            ),
                        
                        dbc.CardBody([
                            dbc.Row([
                                dbc.Col(
                                        [html.Label("Project", className="fw-semibold"),
                                        dcc.Dropdown(
                                        id="summary-project",
                                        options=[{"label": p, "value": p} for p in projects],
                                        value=_default_project,
                                        clearable=False
                                        ),
                                        ],
                                        md=2, sm=12
                                        ),
                                dbc.Col(
                                        dcc.Graph(id="summary-graph"),
                                        md=10, sm=12
                                        )
                                    ])
                                    ]),
                        ],
                        className="mb-4",
                        style=CARD_BORDER_STYLE
                        ),

                # ---------- CARD 2 ----------
                dbc.Card([
                        dbc.CardHeader(
                            "Calendar View",
                            style={"background": HERO_BG, "color": HERO_FG}
                            ),
                        
                        dbc.CardBody([
                                dbc.Row([
                                        dbc.Col([
                                                html.Label("Date Range"),
                                                dcc.DatePickerRange(
                                                id="calendar-date-range",
                                                min_date_allowed=cal_min_date,
                                                max_date_allowed=cal_max_date,
                                                start_date=cal_min_date,
                                                end_date=cal_max_date,
                                                ),],
                                                md=3
                                                ),
                                        dbc.Col(
                                                dcc.Graph(id="calendar-graph"),
                                                md=9
                                                )
                                    ])
                                ]),
                    ],
                    className="mb-4",
                    style=CARD_BORDER_STYLE
                    ),

                # ---------- CARD 3 ----------
                dbc.Card([
                        dbc.CardHeader(
                            id="machine-card-header",
                            className="fw-bold",
                            style={"background": HERO_BG, "color": HERO_FG},
                            children=(
                                f"Machine Usage (Latest: {latest_yyyymm}) — > 30 cycles: "
                                f"{len(machine_base_agg[machine_base_agg['usage_total_machine'] > 30])} machines"
                            ),),
                        
                        dbc.CardBody([
                                dbc.Row([
                                        dbc.Col([
                                                html.Label("Threshold (cycles/month)"),
                                                dcc.Dropdown(
                                                id="machine-threshold",
                                                options=[{"label": str(v), "value": v} for v in [30, 60, 90,120]],
                                                value=30,
                                                clearable=False
                                                ),],
                                                md=2
                                                ),
                                        dbc.Col(
                                                dcc.Graph(id="machine-graph"),
                                                md=10
                                                )
                                        ])
                                ]),
                        ],
                        
                        className="mb-4",
                        style=CARD_BORDER_STYLE
                        ),

                # ---------- CARD 4 ----------
                dbc.Card([
                        dbc.CardHeader(
                            "Load Size Distribution (Probability)",
                            style={"background": HERO_BG, "color": HERO_FG}
                            ),
                        
                        dbc.CardBody([
                                dbc.Row([
                                        dbc.Col([
                                                html.Label("Date Range"),
                                                dcc.DatePickerRange(
                                                id="hist-date-range",
                                                min_date_allowed=hist_min_date,
                                                max_date_allowed=hist_max_date,
                                                start_date=hist_min_date,
                                                end_date=hist_max_date,
                                                )],
                                                md=3
                                                ),
                                        dbc.Col(
                                                dcc.Graph(id="hist-graph"),
                                                md=9
                                                )
                                    ])
                            ])
                        ],
                        className="mb-4",
                        style=CARD_BORDER_STYLE
                        ),
            
            ],
            style={
                    "width": "80%",       # constrain to 80% of page width
                    "margin": "0 auto",   # center horizontally
                    },
        ), # html.Div
    ]
) #app.layout

# =========================================================
# CALLBACKS
# =========================================================
@app.callback(
    Output("summary-graph", "figure"),
    Input("summary-project", "value")
)
def update_summary(project):
    df = summary_df_for(project)
    return build_summary_fig(df, project)


@app.callback(
    Output("calendar-graph", "figure"),
    Input("calendar-date-range", "start_date"),
    Input("calendar-date-range", "end_date")
)
def update_calendar(s, e):
    df = filter_by_date(calendar_df, "calendar_day_NZ", s, e)
    return build_calendar_fig(df)


@app.callback(
    Output("machine-graph", "figure"),
    Output("machine-card-header", "children"),
    Input("machine-threshold", "value"),
)
def update_machine(threshold):
    df = machine_base_agg[machine_base_agg["usage_total_machine"] > threshold]
    count = len(df)
    fig = build_machine_fig(df, latest_yyyymm)
    header = f"Machine Usage (Latest: {latest_yyyymm}) — > {threshold} cycles: {count} machines"
    return fig, header


@app.callback(
    Output("hist-graph", "figure"),
    Input("hist-date-range", "start_date"),
    Input("hist-date-range", "end_date"),
)
def update_hist(s, e):
    df = filter_by_date(anon_df, "calendar_day_NZ", s, e)
    return build_hist_fig(df)


# =========================================================
# MAIN
# =========================================================
server = app.server
