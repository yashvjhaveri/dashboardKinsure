"""Broker sales dashboard: Home (level 0) plus six drill-down paths ending in a DN table.

Run:  python app.py path/to/SalesRegister.xlsx   ->  http://127.0.0.1:8050
Click any bar, slice or column to cross-filter the whole page; click it again to undo.
Then use "Explore ..." to drill down; click bars to go deeper, breadcrumbs to go back.
"""
import sys

import pandas as pd
import plotly.graph_objects as go
from dash import ALL, Dash, Input, Output, State, ctx, dash_table, dcc, html, no_update
from dash.dash_table.Format import Format, Group, Scheme
from dash.exceptions import PreventUpdate

from data_prep import load_sales_register

DATA_PATH = sys.argv[1] if len(sys.argv) > 1 else "SalesRegister.xlsx"
DF = load_sales_register(DATA_PATH)
DF = DF[DF["in_scope"]].copy()
MIN_DATE, MAX_DATE = DF["posted"].min(), DF["posted"].max()

INK, ACCENT, MUTED, OTHER = "#1D2A33", "#0E7C86", "#C7D3D6", "#A9B4B8"
DONUT_COLORS = [ACCENT, "#6FB7BD", "#C7D3D6"]
FONT = "Segoe UI, Inter, system-ui, sans-serif"
TOP_N = 8

# graph id -> (field it filters, chart kind)
CHARTS = {
    "g-trend": ("bucket", "trend"),
    "g-class": ("ChartClass", "bar"),
    "g-insurer": ("Insurer", "bar"),
    "g-login": ("Login", "bar"),
    "g-ctype": ("Client Type", "donut"),
    "g-newren": ("new_renew", "donut"),
}
FIELD_LABEL = {"bucket": "Period", "ChartClass": "Class", "Insurer": "Insurer", "Login": "Login",
               "Client Type": "Client type", "new_renew": "Business", "ARiS Classification": "Segment",
               "Ins Class": "Product", "Client Name": "Client", "group": "Client group",
               "Insured Name": "Insured", "seg": "Client segment", "Non-renewable Policy": "Cover type",
               "expiry_month": "Expiry month", "wk": "Week", "day": "Day"}

# Drill paths: home chart -> fields to walk through. After the last field comes the DN table.
PATHS = {
    "g-class": ["ChartClass", "ARiS Classification", "Ins Class", "Insurer", "Client Name"],
    "g-insurer": ["Insurer", "Ins Class", "group", "Client Name"],
    "g-login": ["Login", "ChartClass", "seg", "Client Name"],
    "g-ctype": ["Client Type", "group", "Client Name", "Insured Name"],
    "g-newren": ["new_renew", "Non-renewable Policy", "expiry_month", "Client Name"],
}  # g-trend depends on the time grain, see levels_for()
TREND_LEVELS = {"D": ["bucket"], "W": ["bucket", "day"], "M": ["bucket", "wk", "day"]}
SIDE_PANEL = {"g-insurer"}  # paths that also show invoice status and payment method
TIME_FIELDS = {"bucket", "wk", "day", "expiry_month"}  # shown as columns, in date order
DRILL_TOP_N = 12
KPI_IDS = ["k-prem", "k-pol", "k-cli", "k-new", "k-col"]


# ---------- helpers ----------
def fmt_tzs(v):
    sign, a = ("-" if v < 0 else ""), abs(v)
    for div, suffix, dp in ((1e9, "B", 2), (1e6, "M", 1), (1e3, "K", 1)):
        if a >= div:
            return f"{sign}{a / div:,.{dp}f}{suffix}"
    return f"{v:,.0f}"


def fmt_val(v, metric):
    return f"{v:,.0f}" if metric == "count" else fmt_tzs(v)


def grain_for(start, end):
    days = (end - start).days
    return "D" if days <= 45 else "W" if days <= 180 else "M"


def bucket_labels(s, grain):
    if grain == "D":
        return s.dt.strftime("%d %b")
    if grain == "W":
        return "Wk " + (s - pd.to_timedelta(s.dt.weekday, unit="D")).dt.strftime("%d %b")
    return s.dt.strftime("%Y-%m")


def measure(d, field, metric):
    if metric == "count":
        return d.groupby(field)["Dnno"].nunique()  # policies = distinct DN, not rows
    return d.groupby(field)["prem"].sum()


def apply_sel(d, sel, skip=None):
    for field, value in sel.items():
        if field != skip:
            d = d[d[field] == value]
    return d


def top_n(s, selected, n=TOP_N):
    s = s.sort_values(ascending=False)
    head = s.iloc[:n]
    if selected in s.index and selected not in head.index:
        head = pd.concat([head.iloc[:-1], s[[selected]]])
    rest = s.drop(head.index).sum()
    return pd.concat([head, pd.Series({"Other": rest})]) if len(s) > len(head) else head


def bar_colors(labels, selected):
    return [OTHER if l == "Other" else ACCENT if selected in (None, l) else MUTED for l in labels]


def base_layout(fig, height):
    fig.update_layout(height=height, margin=dict(l=4, r=48, t=6, b=4), paper_bgcolor="white",
                      plot_bgcolor="white", font=dict(family=FONT, size=12, color=INK),
                      showlegend=False, hoverlabel=dict(font_family=FONT))
    return fig


def empty_fig(height):
    fig = go.Figure()
    fig.add_annotation(text="No data for this selection", showarrow=False, font=dict(color=OTHER))
    fig.update_xaxes(visible=False)
    fig.update_yaxes(visible=False)
    return base_layout(fig, height)


def bar_fig(s, selected, metric, horizontal=True, height=250):
    if s.empty:
        return empty_fig(height)
    labels, vals = list(s.index), list(s.values)
    kw = dict(x=vals, y=labels, orientation="h") if horizontal else dict(x=labels, y=vals)
    fig = go.Figure(go.Bar(**kw, marker_color=bar_colors(labels, selected),
                           text=[fmt_val(v, metric) for v in vals], textposition="outside",
                           cliponaxis=False, hovertemplate="<b>%{" + ("y" if horizontal else "x")
                           + "}</b><br>%{text}<extra></extra>"))
    base_layout(fig, height)
    if horizontal:
        fig.update_xaxes(visible=False)
        fig.update_yaxes(autorange="reversed", automargin=True, showgrid=False, ticks="")
    else:
        fig.update_yaxes(visible=False)
        fig.update_xaxes(type="category", tickangle=-45, showgrid=False)
        fig.update_layout(margin=dict(l=4, r=4, t=20, b=4))
    return fig


def donut_fig(s, selected, metric, height=230):
    s = s.clip(lower=0)  # a donut cannot show credit-note negatives
    if s.empty or s.sum() == 0:
        return empty_fig(height)
    labels = list(s.index)
    colors = [DONUT_COLORS[i % 3] if selected in (None, l) else MUTED for i, l in enumerate(labels)]
    fig = go.Figure(go.Pie(labels=labels, values=list(s.values), hole=0.62, sort=False,
                           marker=dict(colors=colors, line=dict(color="white", width=2)),
                           textinfo="percent", hovertemplate="<b>%{label}</b><br>%{value:,.0f}<extra></extra>"))
    base_layout(fig, height)
    fig.update_layout(showlegend=True, legend=dict(orientation="v", x=1.0, y=0.5),
                      margin=dict(l=4, r=4, t=6, b=4))
    return fig


def get_base(start, end, branches, units, grain):
    base = DF[(DF["posted"] >= start) & (DF["posted"] <= end)]
    if branches:
        base = base[base["Branch"].isin(branches)]
    if units:
        base = base[base["biz_unit"].isin(units)]
    p = base["posted"]
    return base.assign(bucket=bucket_labels(p, grain), wk=bucket_labels(p, "W"), day=p.dt.strftime("%d %b %Y"))


def levels_for(drill):
    return TREND_LEVELS[drill["grain"]] if drill["chart"] == "g-trend" else PATHS[drill["chart"]]


def effective_sel(sel, drill):
    """Home filters plus the values picked while drilling."""
    return {**(sel or {}), **{f: v for f, v in (drill or {}).get("picks", [])}}


# ---------- the whole view as one pure function (easy to test) ----------
def build_view(start, end, branches, units, metric, sel):
    grain = grain_for(start, end)
    base = get_base(start, end, branches, units, grain)

    d = apply_sel(base, sel)
    prem, clients = d["prem"].sum(), d["Client Name"].nunique()
    billed = d.loc[d["prem"] > 0, "prem"].sum()
    new_clients = d.loc[d["is_new_client"], "Client Name"].nunique()
    kpis = [
        (fmt_tzs(prem), "TZS, net of credit notes"),
        (f"{d['Dnno'].nunique():,}", "distinct debit notes"),
        (f"{clients:,}", "active clients"),
        (f"{new_clients:,}", f"{new_clients / clients:.0%} of clients" if clients else "-"),
        (f"{d['paid'].sum() / billed:.1%}" if billed else "-", "of billed premium (credit notes excluded)"),
    ]

    figs = {}
    for gid, (field, kind) in CHARTS.items():
        s = measure(apply_sel(base, sel, skip=field), field, metric)  # a chart ignores its own filter
        selected = sel.get(field)
        if kind == "trend":
            order = base.groupby("bucket")["posted"].min().sort_values().index  # chronological, not alphabetical
            figs[gid] = bar_fig(s.reindex([b for b in order if b in s.index]), selected, metric, horizontal=False, height=230)
        elif kind == "bar":
            figs[gid] = bar_fig(top_n(s, selected), selected, metric)
        else:
            figs[gid] = donut_fig(s, selected, metric)
    return kpis, figs, {"D": "daily", "W": "weekly", "M": "monthly"}[grain]


# ---------- drill-down view (pure function, easy to test) ----------
TABLE_COLS = [
    dict(name="DN", id="dn", type="text"), dict(name="Posted", id="posted", type="text"), dict(name="Cover note", id="cover", type="text"),
    dict(name="Client", id="client", type="text"), dict(name="Insurer", id="insurer", type="text"), dict(name="Product", id="product", type="text"),
    dict(name="From", id="from", type="text"), dict(name="To", id="to", type="text"), dict(name="Type", id="type", type="text"),
    dict(name="Premium (TZS)", id="prem", type="numeric",
         format=Format(precision=0, scheme=Scheme.fixed, group=Group.yes)),
    dict(name="Paid (TZS)", id="paid", type="numeric",
         format=Format(precision=0, scheme=Scheme.fixed, group=Group.yes)),
]


def dn_table_rows(d):
    t = d.sort_values("posted", ascending=False)
    rows = pd.DataFrame({
        "dn": t["Dnno"].astype(str), "posted": t["posted"].dt.strftime("%Y-%m-%d"),
        "cover": t["Cover Note"].astype("Int64").astype("string"), "client": t["Client Name"],
        "insurer": t["Insurer"], "product": t["Ins Class"], "from": t["Period_From"].dt.strftime("%Y-%m-%d"),
        "to": t["Period_To"].dt.strftime("%Y-%m-%d"), "type": t["CNote Type"],
        "prem": t["prem"].round(0), "paid": t["paid"].round(0)})
    return rows.astype(object).where(rows.notna(), "").to_dict("records")


def drill_view(start, end, branches, units, metric, sel, drill):
    """Everything the drill panel shows, given home filters (sel) and the drill state."""
    levels, picks = levels_for(drill), drill["picks"]
    base = get_base(start, end, branches, units, drill["grain"])
    d = apply_sel(base, effective_sel(sel, drill))
    out = dict(level=len(picks) + 1, levels=levels, side=drill["chart"] in SIDE_PANEL)
    if out["level"] >= len(levels):  # last stop: the documents themselves
        out.update(kind="table", rows=dn_table_rows(d),
                   summary=f"{len(d):,} lines across {d['Dnno'].nunique():,} debit notes")
        return out
    field = levels[out["level"]]
    s = measure(d, field, metric)
    if field in TIME_FIELDS:
        order = s.index.sort_values() if field == "expiry_month" else \
            d.groupby(field)["posted"].min().sort_values().index
        fig = bar_fig(s.reindex([x for x in order if x in s.index]), None, metric, horizontal=False, height=330)
    else:
        s = top_n(s, None, DRILL_TOP_N)
        fig = bar_fig(s, None, metric, height=max(240, 34 * len(s) + 24))
    out.update(kind="chart", field=field, fig=fig)
    if out["side"]:
        out["side1"] = donut_fig(measure(d, "invoice_status", metric), None, metric, height=210)
        out["side2"] = bar_fig(top_n(measure(d, "pay_method", metric), None), None, metric, height=230)
    return out


# ---------- layout ----------
CARD = dict(background="white", border="1px solid #E3E8EA", borderRadius="6px", padding="14px 16px")
HIDE = dict(display="none")
GRID6 = dict(display="grid", gridTemplateColumns="repeat(6, 1fr)", gap="12px")
BTN = dict(border="1px solid #C7D3D6", background="white", borderRadius="4px", padding="4px 12px",
           cursor="pointer", color=INK, fontFamily=FONT)
BTN_ACCENT = dict(BTN, background=ACCENT, color="white", border=f"1px solid {ACCENT}")


def span(n):
    return dict(CARD, gridColumn=f"span {n}")


def card(title, body, n, extra=None):
    head = html.Div([html.Span(title, style=dict(fontWeight=600)), extra if extra is not None else ""],
                    style=dict(display="flex", justifyContent="space-between", marginBottom="6px"))
    return html.Div([head, body], style=span(n))


def graph(gid):
    return dcc.Graph(id=gid, config=dict(displayModeBar=False), style=dict(height="auto"))


def kpi(kid, label):
    return html.Div([html.Div(label, style=dict(color="#5B6B73", fontSize="13px")),
                     html.Div(id=kid)], style=CARD)


def small_title(text):
    return html.Div(text, style=dict(fontWeight=600, marginBottom="4px"))


app = Dash(__name__, title="Sales overview")
app.layout = html.Div(style=dict(background="#F3F5F6", minHeight="100vh", padding="20px 28px",
                                 fontFamily=FONT, color=INK), children=[
    dcc.Store(id="store", data={}), dcc.Store(id="drill", data=None), dcc.Store(id="last", data=None),
    html.Div(style=dict(display="flex", gap="16px", alignItems="center", flexWrap="wrap",
                        marginBottom="14px"), children=[
        html.H2("Sales overview", style=dict(margin=0, marginRight="auto", fontWeight=600)),
        dcc.DatePickerRange(id="dates", start_date=MIN_DATE, end_date=MAX_DATE,
                            min_date_allowed=MIN_DATE, max_date_allowed=MAX_DATE, display_format="DD MMM YYYY"),
        dcc.Dropdown(id="branch", options=sorted(DF["Branch"].unique()), multi=True,
                     placeholder="All branches", style=dict(minWidth="170px")),
        dcc.Dropdown(id="unit", options=sorted(DF["biz_unit"].unique()), multi=True,
                     placeholder="All business units", style=dict(minWidth="190px")),
        dcc.RadioItems(id="metric", value="count", inline=True, inputStyle=dict(marginRight="4px"),
                       labelStyle=dict(marginRight="12px"),
                       options=[{"label": "Policies", "value": "count"},
                                {"label": "Premium (TZS)", "value": "premium"}]),
    ]),
    html.Div(style=dict(display="grid", gridTemplateColumns="repeat(5, 1fr)", gap="12px",
                        marginBottom="12px"), children=[
        kpi("k-prem", "Net premium"), kpi("k-pol", "Policies"), kpi("k-cli", "Clients"),
        kpi("k-new", "New clients"), kpi("k-col", "Collected")]),
    html.Div(style=dict(display="flex", gap="10px", alignItems="center", margin="0 0 12px",
                        fontSize="13px", color="#5B6B73", flexWrap="wrap"), children=[
        html.Div(id="sel-bar"),
        html.Button("Clear filters", id="btn-clear", n_clicks=0, style=BTN),
        html.Button(id="btn-drill", n_clicks=0, style=HIDE)]),

    # Home
    html.Div(id="home-grid", style=GRID6, children=[
        card("Trend over time", graph("g-trend"), 6, html.Span(id="trend-grain", style=dict(color="#5B6B73"))),
        card("By class", graph("g-class"), 2),
        card("Top insurers", graph("g-insurer"), 2),
        card("Top logins", graph("g-login"), 2),
        card("Client type", graph("g-ctype"), 3),
        card("New vs renewal", graph("g-newren"), 3),
    ]),

    # Drill-down
    html.Div(id="drill-view", style=HIDE, children=[
        html.Div(style=dict(display="flex", gap="8px", alignItems="center", flexWrap="wrap",
                            marginBottom="12px"), children=[
            html.Button("Back", id="btn-back", n_clicks=0, style=BTN),
            html.Button("Home", id="btn-home", n_clicks=0, style=BTN),
            html.Div(id="crumbs", style=dict(display="flex", gap="6px", alignItems="center",
                                             flexWrap="wrap", marginLeft="8px"))]),
        html.Div(style=GRID6, children=[
            html.Div(id="drill-main", style=HIDE, children=[
                html.Div(id="drill-title", style=dict(fontWeight=600, marginBottom="6px")), graph("g-drill")]),
            html.Div(id="drill-side", style=HIDE, children=[
                small_title("Insurer invoice"), graph("g-side1"), small_title("Payment method"), graph("g-side2")]),
            html.Div(id="drill-table", style=HIDE, children=[
                html.Div(id="tbl-count", style=dict(fontWeight=600, marginBottom="8px")),
                dash_table.DataTable(
                    id="t-drill", columns=TABLE_COLS, data=[], page_size=15, sort_action="native",
                    export_format="csv", style_table=dict(overflowX="auto"),
                    style_header=dict(fontWeight=600, background="#F3F5F6", border="none"),
                    style_cell=dict(fontFamily=FONT, fontSize="12.5px", padding="5px 8px", border="none",
                                    borderBottom="1px solid #E3E8EA", textAlign="left"),
                    style_cell_conditional=[{"if": {"column_id": c["id"]}, "textAlign": "right" if c.get("type") == "numeric" else "left"}
                                            for c in TABLE_COLS])]),
        ]),
    ]),
])


# ---------- callbacks: home ----------
@app.callback(
    [Output("store", "data")] + [Output(g, "clickData") for g in CHARTS] + [Output("last", "data")],
    [Input(g, "clickData") for g in CHARTS] + [Input("btn-clear", "n_clicks")],
    State("store", "data"), prevent_initial_call=True)
def on_click(*args):
    sel, trig = dict(args[-1] or {}), ctx.triggered_id
    reset = [None] * len(CHARTS)  # lets the same bar be clicked again to toggle it off
    if trig == "btn-clear":
        return [{}] + reset + [None]
    click = args[list(CHARTS).index(trig)] if trig in CHARTS else None
    if not click:
        return [no_update] * (2 + len(CHARTS))
    field, kind = CHARTS[trig]
    p = click["points"][0]
    value = p["label"] if kind == "donut" else p["x"] if kind == "trend" else p["y"]
    last = no_update
    if value != "Other":
        if sel.get(field) == value:
            sel.pop(field)
            last = None
        else:
            sel[field] = value
            last = trig
    return [sel] + reset + [last]


HOME_OUTPUTS = ([Output(k, "children") for k in KPI_IDS] + [Output(g, "figure") for g in CHARTS]
                + [Output("sel-bar", "children"), Output("trend-grain", "children"),
                   Output("btn-drill", "children"), Output("btn-drill", "style"),
                   Output("home-grid", "style"), Output("drill-view", "style")])


@app.callback(HOME_OUTPUTS,
              Input("dates", "start_date"), Input("dates", "end_date"), Input("branch", "value"),
              Input("unit", "value"), Input("metric", "value"), Input("store", "data"),
              Input("drill", "data"), Input("last", "data"))
def render(start, end, branches, units, metric, sel, drill, last):
    eff = effective_sel(sel, drill)
    kpis, figs, grain = build_view(pd.Timestamp(start or MIN_DATE), pd.Timestamp(end or MAX_DATE),
                                   branches, units, metric, eff)
    cards = [[html.Div(v, style=dict(fontSize="26px", fontWeight=600, margin="4px 0 2px")),
              html.Div(sub, style=dict(color="#5B6B73", fontSize="12px"))] for v, sub in kpis]
    bar = ", ".join(f"{FIELD_LABEL[f]}: {v}" for f, v in eff.items()) or \
        "No chart filters. Click a bar, slice or column to filter the page."
    root = CHARTS[last][0] if last in CHARTS else None
    can_drill = drill is None and root in (sel or {})
    btn_text = f"Explore {sel[root]} in detail" if can_drill else ""
    return (cards + [figs[g] for g in CHARTS]
            + [bar, f"({grain})", btn_text, BTN_ACCENT if can_drill else HIDE,
               HIDE if drill else GRID6, {} if drill else HIDE])


# ---------- callbacks: drill-down ----------
@app.callback(
    Output("drill", "data"), Output("g-drill", "clickData"),
    Input("btn-drill", "n_clicks"), Input("btn-back", "n_clicks"), Input("btn-home", "n_clicks"),
    Input("btn-clear", "n_clicks"), Input("g-drill", "clickData"),
    Input({"type": "crumb", "index": ALL}, "n_clicks"),
    State("drill", "data"), State("last", "data"), State("store", "data"),
    State("dates", "start_date"), State("dates", "end_date"), prevent_initial_call=True)
def on_nav(_d, _b, _h, _c, click, _crumbs, drill, last, sel, start, end):
    trig = ctx.triggered_id
    if isinstance(trig, dict):  # breadcrumb: keep the first `index` picks
        if not ctx.triggered[0]["value"] or not drill:
            raise PreventUpdate
        return {**drill, "picks": drill["picks"][:trig["index"]]}, None
    if trig in ("btn-clear", "btn-home"):
        return None, None
    if trig == "btn-drill":
        if last not in CHARTS or CHARTS[last][0] not in (sel or {}):
            raise PreventUpdate
        grain = grain_for(pd.Timestamp(start or MIN_DATE), pd.Timestamp(end or MAX_DATE))
        return {"chart": last, "grain": grain, "picks": []}, None
    if not drill:
        raise PreventUpdate
    if trig == "btn-back":
        return (None if not drill["picks"] else {**drill, "picks": drill["picks"][:-1]}), None
    if trig == "g-drill" and click:
        levels, n = levels_for(drill), len(drill["picks"])
        if n + 1 >= len(levels):
            raise PreventUpdate
        field, p = levels[n + 1], click["points"][0]
        value = p["x"] if field in TIME_FIELDS else p["y"]
        if value == "Other":
            return no_update, None
        return {**drill, "picks": drill["picks"] + [[field, value]]}, None
    raise PreventUpdate


@app.callback(
    Output("crumbs", "children"), Output("drill-title", "children"), Output("g-drill", "figure"),
    Output("drill-main", "style"), Output("drill-side", "style"), Output("drill-table", "style"),
    Output("t-drill", "data"), Output("tbl-count", "children"),
    Output("g-side1", "figure"), Output("g-side2", "figure"),
    Input("dates", "start_date"), Input("dates", "end_date"), Input("branch", "value"),
    Input("unit", "value"), Input("metric", "value"), Input("store", "data"), Input("drill", "data"))
def render_drill(start, end, branches, units, metric, sel, drill):
    if not drill:
        raise PreventUpdate
    v = drill_view(pd.Timestamp(start or MIN_DATE), pd.Timestamp(end or MAX_DATE),
                   branches, units, metric, sel or {}, drill)
    root = v["levels"][0]
    labels = [f"{FIELD_LABEL[root]}: {sel[root]}"] + [f"{FIELD_LABEL[f]}: {x}" for f, x in drill["picks"]]
    crumbs = []
    for i, text in enumerate(labels):
        if i:
            crumbs.append(html.Span("/", style=dict(color=OTHER)))
        current = i == len(labels) - 1
        crumbs.append(html.Button(text, id={"type": "crumb", "index": i}, n_clicks=0,
                                  style=dict(BTN, fontWeight=600 if current else 400, padding="2px 10px")))
    if v["kind"] == "table":
        return (crumbs, "", no_update, HIDE, HIDE, span(6), v["rows"], v["summary"], no_update, no_update)
    side = v["side"]
    title = [html.Span(f"{FIELD_LABEL[v['field']]} breakdown"),
             html.Span("  click a bar to narrow down", style=dict(color="#5B6B73", fontWeight=400,
                                                                    fontSize="12px"))]
    return (crumbs, title, v["fig"], span(4 if side else 6), span(2) if side else HIDE, HIDE,
            no_update, no_update, v.get("side1", no_update), v.get("side2", no_update))


if __name__ == "__main__":
    app.run(debug=True)
