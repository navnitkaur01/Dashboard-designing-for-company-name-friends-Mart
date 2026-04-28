"""
Tax-Wise Sales Dashboard — Plotly Dash  (Fixed & Enhanced)
=============================================================
Install : pip install dash dash-bootstrap-components pandas openpyxl plotly
Run     : python generate_dashboard.py
Browser : http://127.0.0.1:1431

Place this file in the SAME folder as: Tax_wise_Sales_Enriched.xlsx
"""

import pathlib, sys
import pandas as pd
import plotly.graph_objects as go
from dash import Dash, dcc, html, Input, Output, dash_table
import dash_bootstrap_components as dbc

# ─────────────────────────────────────────────
# LOAD & VALIDATE
# ─────────────────────────────────────────────
XLSX = "Tax_wise_Sales_Enriched.xlsx"
if not pathlib.Path(XLSX).exists():
    sys.exit(f"\n❌  '{XLSX}' not found in: {pathlib.Path().resolve()}\n"
             "    Put the Excel file in the same folder as this script.\n")

print("📂  Loading data …")
df  = pd.read_excel(XLSX, sheet_name="Enriched Sales Data")
df2 = pd.read_excel(XLSX, sheet_name="Monthly Summary")

df["Date"]  = pd.to_datetime(df["Date"])
df["DateS"] = df["Date"].dt.strftime("%Y-%m-%d")
df = df.sort_values("Date").reset_index(drop=True)

QUARTERS  = ["All"] + df["FY Quarter"].unique().tolist()
MONTHS_DD = ["All"] + df["Month"].unique().tolist()
CATS      = ["All", "🔴 Low", "🟡 Medium", "🟢 High"]

# ─────────────────────────────────────────────
# COLOUR PALETTE
# ─────────────────────────────────────────────
BG     = "#0d1117"
CARD   = "#161b22"
CARD2  = "#1c2330"
BORDER = "#30363d"
BLUE   = "#58a6ff"
GREEN  = "#3fb950"
RED    = "#f78166"
PURPLE = "#d2a8ff"
ORANGE = "#ffa657"
MUTED  = "#8b949e"
TEXT   = "#e6edf3"
YELLOW = "#e3b341"

# ✅ ROOT-CAUSE FIX:
#    xaxis / yaxis are REMOVED from BASE_LAYOUT.
#    The original code put them here, then individual chart calls to
#    update_layout(**PLOTLY_LAYOUT, yaxis=...) caused:
#      TypeError: got multiple values for keyword argument 'yaxis'
#    That single exception silently killed EVERY KPI and graph.
#    Now axis styling is applied via update_xaxes / update_yaxes.
BASE_LAYOUT = dict(
    paper_bgcolor=CARD,
    plot_bgcolor=CARD,
    font=dict(color=TEXT, size=11),
    margin=dict(l=48, r=20, t=36, b=44),
    legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color=MUTED, size=10)),
    hoverlabel=dict(bgcolor=CARD2, bordercolor=BORDER,
                    font=dict(color=TEXT, size=11)),
)

XAXIS_STYLE = dict(gridcolor=BORDER, tickfont=dict(color=MUTED, size=9),
                   linecolor=BORDER, zeroline=False)
YAXIS_STYLE = dict(gridcolor=BORDER, tickfont=dict(color=MUTED, size=9),
                   linecolor=BORDER, zeroline=False)


def apply_base(fig, height=300, **extra):
    """Apply base layout + common axis style + any extra keys (no collisions)."""
    fig.update_layout(**BASE_LAYOUT, height=height, **extra)
    fig.update_xaxes(**XAXIS_STYLE)
    fig.update_yaxes(**YAXIS_STYLE)
    return fig


def inr(n):
    try:
        v = float(n)
        return "—" if pd.isna(v) else f"₹{int(v):,}"
    except Exception:
        return "—"


def pct_lbl(a, b):
    try:
        return f"{a / b * 100:.1f}% of sales" if b else "—"
    except Exception:
        return "—"


# ─────────────────────────────────────────────
# APP
# ─────────────────────────────────────────────
app = Dash(
    __name__,
    external_stylesheets=[dbc.themes.CYBORG],
    title="Tax-Wise Sales Dashboard",
    suppress_callback_exceptions=True,
)


def card(children, style=None):
    base = dict(backgroundColor=CARD, border=f"1px solid {BORDER}",
                borderRadius="12px", padding="18px 20px", marginBottom="0")
    if style:
        base.update(style)
    return html.Div(children, style=base)


def kpi_card(icon, label, val_id, sub_id, accent):
    return html.Div([
        html.Div(icon, style=dict(fontSize="1.4rem", marginBottom="6px")),
        html.Div(label, style=dict(fontSize=".7rem", color=MUTED,
                                   textTransform="uppercase", letterSpacing=".07em")),
        html.Div(id=val_id, children="—",
                 style=dict(fontSize="1.5rem", fontWeight="700", color=TEXT)),
        html.Div(id=sub_id, children="",
                 style=dict(fontSize=".74rem", color=MUTED, marginTop="4px")),
    ], style=dict(
        backgroundColor=CARD, border=f"1px solid {BORDER}", borderRadius="12px",
        padding="18px 20px", borderTop=f"3px solid {accent}",
        flex="1", minWidth="170px",
    ))


DD_STYLE = dict(backgroundColor=CARD2, color=TEXT,
                border=f"1px solid {BORDER}", borderRadius="8px", fontSize=".82rem")

app.layout = html.Div(
    style=dict(backgroundColor=BG, minHeight="100vh",
               fontFamily="'Segoe UI', system-ui, sans-serif", color=TEXT),
    children=[

    # ── HEADER ──────────────────────────────────────────
    html.Div(style=dict(
        background="linear-gradient(135deg,#0d1117 0%,#161f35 55%,#0d1117 100%)",
        borderBottom=f"1px solid {BORDER}", padding="18px 32px",
        display="flex", alignItems="center", justifyContent="space-between",
        position="sticky", top="0", zIndex="200",
    ), children=[
        html.Div([
            html.H1("📊 Tax-Wise Sales Dashboard",
                    style=dict(fontSize="1.45rem", fontWeight="700", margin="0",
                               background=f"linear-gradient(90deg,{BLUE},{GREEN})",
                               WebkitBackgroundClip="text",
                               WebkitTextFillColor="transparent")),
            html.P("Financial Year 2025–26  ·  GST Sales Intelligence",
                   style=dict(color=MUTED, fontSize=".82rem", margin="3px 0 0")),
        ]),
        html.Div(style=dict(display="flex", gap="10px", flexWrap="wrap"), children=[
            html.Span("353 Trading Days", style=dict(
                backgroundColor=CARD2, border=f"1px solid {BORDER}",
                padding="5px 13px", borderRadius="20px",
                fontSize=".75rem", color=MUTED)),
            html.Span("FY 2025-26", style=dict(
                backgroundColor=CARD2, border=f"1px solid {BORDER}",
                padding="5px 13px", borderRadius="20px",
                fontSize=".75rem", color=MUTED)),
            html.Span("12 Months · 4 Quarters", style=dict(
                backgroundColor=CARD2, border=f"1px solid {BORDER}",
                padding="5px 13px", borderRadius="20px",
                fontSize=".75rem", color=MUTED)),
        ]),
    ]),

    # ── FILTERS ─────────────────────────────────────────
    html.Div(style=dict(
        padding="12px 32px", backgroundColor=CARD,
        borderBottom=f"1px solid {BORDER}",
        display="flex", gap="14px", flexWrap="wrap", alignItems="center",
    ), children=[
        html.Span("FILTER :", style=dict(color=MUTED, fontSize=".75rem",
                                         fontWeight="700", letterSpacing=".07em")),
        dcc.Dropdown(id="fqtr",
            options=[{"label": "All Quarters" if q == "All" else q, "value": q}
                     for q in QUARTERS],
            value="All", clearable=False, searchable=False,
            style=dict(width="190px", **DD_STYLE)),
        dcc.Dropdown(id="fmon",
            options=[{"label": "All Months" if m == "All" else m, "value": m}
                     for m in MONTHS_DD],
            value="All", clearable=False, searchable=False,
            style=dict(width="165px", **DD_STYLE)),
        dcc.Dropdown(id="fcat",
            options=[{"label": "All Categories" if c == "All" else c, "value": c}
                     for c in CATS],
            value="All", clearable=False, searchable=False,
            style=dict(width="190px", **DD_STYLE)),
        html.Span(id="filter_count", style=dict(color=MUTED, fontSize=".77rem")),
    ]),

    # ── MAIN ────────────────────────────────────────────
    html.Div(style=dict(padding="22px 32px", display="flex",
                         flexDirection="column", gap="20px"), children=[

        # KPI ROW
        html.Div(style=dict(display="flex", gap="14px", flexWrap="wrap"), children=[
            kpi_card("💰", "Total Sales",         "kpi_sales",   "kpi_sales_sub",   BLUE),
            kpi_card("🏛️", "Total GST Collected", "kpi_gst",     "kpi_gst_sub",     PURPLE),
            kpi_card("📋", "Total Taxable",        "kpi_taxable", "kpi_taxable_sub", GREEN),
            kpi_card("🔓", "Non-Taxable",          "kpi_nontax",  "kpi_nontax_sub",  ORANGE),
            kpi_card("📈", "Avg Daily Sales",      "kpi_avg",     "kpi_avg_sub",     "#79c0ff"),
            kpi_card("🏆", "Peak Day Sales",       "kpi_peak",    "kpi_peak_sub",    RED),
        ]),

        # QUARTER PROGRESS CARDS
        html.Div(id="quarter_row",
                 style=dict(display="flex", gap="14px", flexWrap="wrap")),

        # ROW 1 : Monthly Overview + GST Slab Donut
        html.Div(style=dict(display="grid", gridTemplateColumns="2fr 1fr", gap="18px"),
                 children=[
            card([
                html.Div("Monthly Sales Overview",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Total Sales vs GST per month",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_monthly", config={"displayModeBar": False}),
            ]),
            card([
                html.Div("GST by Tax Slab",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Total GST collected per slab",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_gst_slab", config={"displayModeBar": False}),
            ]),
        ]),

        # ROW 2 : Daily Trend + Taxable Slab
        html.Div(style=dict(display="grid", gridTemplateColumns="2fr 1fr", gap="18px"),
                 children=[
            card([
                html.Div("Daily Sales Trend",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Total Sales with 7-Day Moving Average",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_daily", config={"displayModeBar": False}),
            ]),
            card([
                html.Div("Taxable Sales by Slab",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Breakup of taxable turnover",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_taxable", config={"displayModeBar": False}),
            ]),
        ]),

        # ROW 3 : MoM + DoW + Category Mix
        html.Div(style=dict(display="grid", gridTemplateColumns="1fr 1fr 1fr", gap="18px"),
                 children=[
            card([
                html.Div("Month-on-Month Growth %",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Sales growth vs previous month",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_mom", config={"displayModeBar": False}),
            ]),
            card([
                html.Div("Avg Sales by Day of Week",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Average daily sales per weekday  ·  🟠 = weekend",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_dow", config={"displayModeBar": False}),
            ]),
            card([
                html.Div("Sales Category Mix",
                         style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
                html.Div("Distribution of High / Medium / Low days",
                         style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
                dcc.Graph(id="g_cat", config={"displayModeBar": False}),
            ]),
        ]),

        # ROW 4 : Cumulative Sales
        card([
            html.Div("Cumulative Sales Trajectory",
                     style=dict(fontWeight="600", marginBottom="2px", color=TEXT)),
            html.Div("Running total of sales across the financial year",
                     style=dict(fontSize=".74rem", color=MUTED, marginBottom="10px")),
            dcc.Graph(id="g_cumulative", config={"displayModeBar": False}),
        ]),

        # DATA TABLE
        card([
            html.Div(style=dict(display="flex", justifyContent="space-between",
                                alignItems="center", marginBottom="14px",
                                flexWrap="wrap", gap="10px"), children=[
                html.Div([
                    html.Div("Daily Sales Data",
                             style=dict(fontWeight="600", color=TEXT)),
                    html.Div(id="tbl_info",
                             style=dict(fontSize=".74rem", color=MUTED, marginTop="2px")),
                ]),
            ]),
            dash_table.DataTable(
                id="data_table",
                columns=[
                    {"name": "Date",         "id": "DateS"},
                    {"name": "Day",          "id": "Day of Week"},
                    {"name": "Month",        "id": "Month"},
                    {"name": "Quarter",      "id": "FY Quarter"},
                    {"name": "Total Sales",  "id": "Total Sales (₹)",
                     "type": "numeric", "format": {"specifier": ",.0f"}},
                    {"name": "Total GST",    "id": "Total GST (₹)",
                     "type": "numeric", "format": {"specifier": ",.0f"}},
                    {"name": "Taxable",      "id": "Total Taxable (₹)",
                     "type": "numeric", "format": {"specifier": ",.0f"}},
                    {"name": "Non-Taxable",  "id": "Non-Taxable (₹)",
                     "type": "numeric", "format": {"specifier": ",.0f"}},
                    {"name": "Dom. Slab",    "id": "Dominant GST Slab"},
                    {"name": "7D Avg",       "id": "7-Day Moving Avg",
                     "type": "numeric", "format": {"specifier": ",.0f"}},
                    {"name": "Category",     "id": "Sales Category"},
                    {"name": "Type",         "id": "Is Weekend?"},
                ],
                page_size=15,
                sort_action="native",
                filter_action="native",
                style_table={"overflowX": "auto"},
                style_header=dict(
                    backgroundColor=CARD2, color=MUTED, fontWeight="700",
                    fontSize="11px", textTransform="uppercase",
                    letterSpacing=".06em", border=f"1px solid {BORDER}",
                ),
                style_cell=dict(
                    backgroundColor=CARD, color=TEXT,
                    border=f"1px solid {BORDER}", fontSize="12px",
                    padding="9px 12px",
                    fontFamily="'Segoe UI', system-ui, sans-serif",
                    whiteSpace="nowrap",
                ),
                # ✅ FIX: column_id at the "if" dict level, NOT inside filter_query
                style_data_conditional=[
                    {"if": {"row_index": "odd"}, "backgroundColor": CARD2},
                    {"if": {"column_id": "Total Sales (₹)"},
                     "color": BLUE, "fontWeight": "600"},
                    {"if": {"column_id": "Total GST (₹)"},   "color": PURPLE},
                    {"if": {"column_id": "Non-Taxable (₹)"}, "color": ORANGE},
                    {"if": {"filter_query": '{Sales Category} = "🟢 High"',
                            "column_id": "Sales Category"}, "color": GREEN},
                    {"if": {"filter_query": '{Sales Category} = "🟡 Medium"',
                            "column_id": "Sales Category"}, "color": YELLOW},
                    {"if": {"filter_query": '{Sales Category} = "🔴 Low"',
                            "column_id": "Sales Category"}, "color": RED},
                ],
                style_filter=dict(backgroundColor=CARD2, color=TEXT,
                                  border=f"1px solid {BORDER}", fontSize="11px"),
            ),
        ]),

    ]),
])


# ─────────────────────────────────────────────
# HELPER
# ─────────────────────────────────────────────
def filter_df(qtr, mon, cat):
    d = df.copy()
    if qtr != "All":
        d = d[d["FY Quarter"] == qtr]
    if mon != "All":
        d = d[d["Month"] == mon]
    if cat != "All":
        d = d[d["Sales Category"] == cat]
    return d


# ─────────────────────────────────────────────
# CALLBACK
# ─────────────────────────────────────────────
@app.callback(
    Output("filter_count",   "children"),
    Output("kpi_sales",      "children"), Output("kpi_sales_sub",   "children"),
    Output("kpi_gst",        "children"), Output("kpi_gst_sub",     "children"),
    Output("kpi_taxable",    "children"), Output("kpi_taxable_sub", "children"),
    Output("kpi_nontax",     "children"), Output("kpi_nontax_sub",  "children"),
    Output("kpi_avg",        "children"), Output("kpi_avg_sub",     "children"),
    Output("kpi_peak",       "children"), Output("kpi_peak_sub",    "children"),
    Output("quarter_row",    "children"),
    Output("g_monthly",      "figure"),
    Output("g_gst_slab",     "figure"),
    Output("g_daily",        "figure"),
    Output("g_taxable",      "figure"),
    Output("g_mom",          "figure"),
    Output("g_dow",          "figure"),
    Output("g_cat",          "figure"),
    Output("g_cumulative",   "figure"),
    Output("data_table",     "data"),
    Output("tbl_info",       "children"),
    Input("fqtr", "value"),
    Input("fmon", "value"),
    Input("fcat", "value"),
)
def update_all(qtr, mon, cat):
    d = filter_df(qtr, mon, cat)
    n = max(len(d), 1)

    # ── KPIs ────────────────────────────────────────────
    ts   = d["Total Sales (₹)"].sum()
    tg   = d["Total GST (₹)"].sum()
    tt   = d["Total Taxable (₹)"].sum()
    tnt  = d["Non-Taxable (₹)"].sum()
    avg  = ts / n
    peak = d["Total Sales (₹)"].max() if len(d) else 0
    fc   = f"({len(d)} of {len(df)} records)" if len(d) < len(df) else ""

    # ── Quarter progress cards ───────────────────────────
    q_agg   = df.groupby("FY Quarter")["Total Sales (₹)"].sum()
    q_gst   = df.groupby("FY Quarter")["Total GST (₹)"].sum()
    max_s   = float(q_agg.max()) if len(q_agg) else 1
    q_color = {"Q1 (Apr-Jun)": BLUE, "Q2 (Jul-Sep)": GREEN,
               "Q3 (Oct-Dec)": ORANGE, "Q4 (Jan-Mar)": PURPLE}
    q_cards = []
    for q_name in ["Q1 (Apr-Jun)", "Q2 (Jul-Sep)", "Q3 (Oct-Dec)", "Q4 (Jan-Mar)"]:
        col   = q_color[q_name]
        s     = float(q_agg.get(q_name, 0))
        g     = float(q_gst.get(q_name, 0))
        pct_w = f"{s / max_s * 100:.1f}%" if max_s else "0%"
        q_cards.append(html.Div(style=dict(
            backgroundColor=CARD, border=f"1px solid {BORDER}",
            borderRadius="12px", padding="16px 18px", flex="1", minWidth="180px",
        ), children=[
            html.Div(q_name, style=dict(fontSize=".72rem", color=MUTED, fontWeight="700",
                                         textTransform="uppercase", letterSpacing=".06em")),
            html.Div(inr(s), style=dict(fontSize="1.2rem", fontWeight="700",
                                         color=col, margin="7px 0 3px")),
            html.Div(f"GST: {inr(g)}", style=dict(fontSize=".75rem", color=MUTED)),
            html.Div(style=dict(height="4px", borderRadius="2px",
                                backgroundColor=BORDER, marginTop="11px",
                                overflow="hidden"), children=[
                html.Div(style=dict(height="100%", width=pct_w,
                                    backgroundColor=col, borderRadius="2px")),
            ]),
        ]))

    # ── Monthly Sales ────────────────────────────────────
    months_lbl = [m.replace(" 2025", "").replace(" 2026", "") for m in df2["Month"]]
    fig_monthly = go.Figure()
    fig_monthly.add_bar(
        name="Total Sales (₹)", x=months_lbl, y=df2["Total Sales (₹)"],
        marker_color="rgba(88,166,255,.70)",
        marker_line_color=BLUE, marker_line_width=1,
        hovertemplate="<b>%{x}</b><br>Sales: ₹%{y:,.0f}<extra></extra>",
    )
    fig_monthly.add_bar(
        name="Total GST (₹)", x=months_lbl, y=df2["Total GST (₹)"],
        marker_color="rgba(210,168,255,.70)",
        marker_line_color=PURPLE, marker_line_width=1, yaxis="y2",
        hovertemplate="<b>%{x}</b><br>GST: ₹%{y:,.0f}<extra></extra>",
    )
    apply_base(fig_monthly, height=300, barmode="group", hovermode="x unified",
               yaxis2=dict(overlaying="y", side="right",
                           gridcolor="rgba(0,0,0,0)",
                           tickfont=dict(color=MUTED, size=9), showgrid=False,
                           title=dict(text="GST (₹)", font=dict(color=MUTED, size=9))))

    # ── GST Slab Donut ───────────────────────────────────
    gst_vals = [d["GST @5% Total"].sum(), d["GST @12% Total"].sum(),
                d["GST @18% Total"].sum(), d["GST @28% Total"].sum()]
    fig_gst  = go.Figure(go.Pie(
        labels=["GST @5%", "GST @12%", "GST @18%", "GST @28%"],
        values=gst_vals, hole=0.60,
        marker=dict(colors=[BLUE, GREEN, ORANGE, PURPLE],
                    line=dict(color=CARD, width=3)),
        textfont=dict(color=TEXT, size=11),
        hovertemplate="<b>%{label}</b><br>₹%{value:,.0f}<br>%{percent}<extra></extra>",
    ))
    fig_gst.update_layout(
        paper_bgcolor=CARD, plot_bgcolor=CARD, font=dict(color=TEXT),
        margin=dict(l=10, r=10, t=20, b=10),
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color=MUTED, size=10)),
        hoverlabel=dict(bgcolor=CARD2, bordercolor=BORDER, font=dict(color=TEXT, size=11)),
        height=300,
    )

    # ── Daily Trend ──────────────────────────────────────
    avg7 = d["7-Day Moving Avg"].replace(0, None)
    fig_daily = go.Figure()
    fig_daily.add_trace(go.Scatter(
        x=d["DateS"], y=d["Total Sales (₹)"], name="Total Sales",
        line=dict(color=GREEN, width=1.5), fill="tozeroy",
        fillcolor="rgba(63,185,80,.08)", mode="lines",
        hovertemplate="<b>%{x}</b><br>Sales: ₹%{y:,.0f}<extra></extra>",
    ))
    fig_daily.add_trace(go.Scatter(
        x=d["DateS"], y=avg7, name="7-Day Avg",
        line=dict(color=ORANGE, width=2, dash="dot"), mode="lines",
        hovertemplate="<b>%{x}</b><br>7D Avg: ₹%{y:,.0f}<extra></extra>",
    ))
    apply_base(fig_daily, height=300, hovermode="x unified")

    # ── Taxable Slab Horizontal Bar ───────────────────────
    t_vals = [d["Taxable @5% (₹)"].sum(), d["Taxable @12% (₹)"].sum(),
              d["Taxable @18% (₹)"].sum(), d["Taxable @28% (₹)"].sum()]
    fig_tax = go.Figure(go.Bar(
        x=t_vals, y=["@5%", "@12%", "@18%", "@28%"], orientation="h",
        marker_color=["rgba(88,166,255,.70)", "rgba(63,185,80,.70)",
                      "rgba(255,166,87,.70)", "rgba(210,168,255,.70)"],
        marker_line_color=[BLUE, GREEN, ORANGE, PURPLE], marker_line_width=2,
        hovertemplate="<b>%{y}</b><br>₹%{x:,.0f}<extra></extra>",
    ))
    apply_base(fig_tax, height=300, showlegend=False)
    # Override yaxis AFTER apply_base — no collision possible this way
    fig_tax.update_yaxes(gridcolor="rgba(0,0,0,0)",
                         tickfont=dict(color=TEXT, size=11))

    # ── MoM Growth ───────────────────────────────────────
    mom_vals = (df2["MoM Growth %"].fillna(0) * 100).round(2).tolist()
    m_fill   = ["rgba(63,185,80,.75)" if v >= 0 else "rgba(247,129,102,.75)"
                for v in mom_vals]
    m_line   = [GREEN if v >= 0 else RED for v in mom_vals]
    fig_mom  = go.Figure(go.Bar(
        x=months_lbl, y=mom_vals,
        marker_color=m_fill, marker_line_color=m_line, marker_line_width=1.5,
        hovertemplate="<b>%{x}</b><br>Growth: %{y:.2f}%<extra></extra>",
    ))
    apply_base(fig_mom, height=300, showlegend=False)
    # Override yaxis AFTER apply_base — no collision possible this way
    fig_mom.update_yaxes(title=dict(text="Growth %", font=dict(color=MUTED, size=10)))

    # ── Day of Week Avg ───────────────────────────────────
    day_order = ["Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"]
    day_abbr  = ["Mon","Tue","Wed","Thu","Fri","Sat","Sun"]
    dow = d.groupby("Day of Week")["Total Sales (₹)"].mean().reindex(day_order).fillna(0)
    fig_dow = go.Figure(go.Bar(
        x=day_abbr, y=dow.values,
        marker_color=["rgba(88,166,255,.75)" if day not in ("Saturday","Sunday")
                      else "rgba(255,166,87,.75)" for day in day_order],
        marker_line_color=[BLUE if day not in ("Saturday","Sunday")
                           else ORANGE for day in day_order],
        marker_line_width=1.5,
        hovertemplate="<b>%{x}</b><br>Avg Sales: ₹%{y:,.0f}<extra></extra>",
    ))
    apply_base(fig_dow, height=300, showlegend=False)

    # ── Sales Category Donut ─────────────────────────────
    cat_counts = d["Sales Category"].value_counts()
    cat_order  = ["🟢 High", "🟡 Medium", "🔴 Low"]
    cat_vals   = [int(cat_counts.get(c, 0)) for c in cat_order]
    fig_cat    = go.Figure(go.Pie(
        labels=cat_order, values=cat_vals, hole=0.60,
        marker=dict(colors=[GREEN, YELLOW, RED],
                    line=dict(color=CARD, width=3)),
        textfont=dict(color=TEXT, size=11),
        hovertemplate="<b>%{label}</b><br>%{value} days<br>%{percent}<extra></extra>",
    ))
    fig_cat.update_layout(
        paper_bgcolor=CARD, plot_bgcolor=CARD, font=dict(color=TEXT),
        margin=dict(l=10, r=10, t=20, b=10),
        legend=dict(bgcolor="rgba(0,0,0,0)", font=dict(color=MUTED, size=10)),
        hoverlabel=dict(bgcolor=CARD2, bordercolor=BORDER, font=dict(color=TEXT, size=11)),
        height=300,
    )

    # ── Cumulative Sales ─────────────────────────────────
    cum_d = d.sort_values("DateS")
    fig_cumulative = go.Figure()
    fig_cumulative.add_trace(go.Scatter(
        x=cum_d["DateS"], y=cum_d["Total Sales (₹)"].cumsum(),
        line=dict(color=BLUE, width=2.5),
        fill="tozeroy", fillcolor="rgba(88,166,255,.07)", mode="lines",
        hovertemplate="<b>%{x}</b><br>Cumulative: ₹%{y:,.0f}<extra></extra>",
    ))
    apply_base(fig_cumulative, height=260, hovermode="x unified", showlegend=False)

    # ── Table ─────────────────────────────────────────────
    tbl_cols = ["DateS","Day of Week","Month","FY Quarter",
                "Total Sales (₹)","Total GST (₹)","Total Taxable (₹)",
                "Non-Taxable (₹)","Dominant GST Slab","7-Day Moving Avg",
                "Sales Category","Is Weekend?"]
    tbl_data = d[tbl_cols].copy()
    tbl_data["7-Day Moving Avg"] = tbl_data["7-Day Moving Avg"].round(0)

    return (
        fc,
        inr(ts),   f"{len(d)} trading days",
        inr(tg),   pct_lbl(tg, ts),
        inr(tt),   pct_lbl(tt, ts),
        inr(tnt),  pct_lbl(tnt, ts),
        inr(avg),  "per trading day",
        inr(peak), "single-day record",
        q_cards,
        fig_monthly, fig_gst,  fig_daily,
        fig_tax,    fig_mom,   fig_dow, fig_cat, fig_cumulative,
        tbl_data.to_dict("records"),
        f"Showing {len(tbl_data)} of {len(df)} records",
    )


if __name__ == "__main__":
    print("\n✅  Dashboard ready!  Open ➜  http://127.0.0.1:1431\n")
    app.run(debug=False, port=2352)