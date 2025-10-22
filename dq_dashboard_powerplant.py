# dq_dashboard_powerplant_fixed.py
# Dummy Multi-page Data Quality Dashboard (Power Plant Assets)
# Fixes for running in Thonny / Python 3.11
# Run: python dq_dashboard_powerplant_fixed.py

import random
import string
from datetime import datetime, date, timedelta

import numpy as np
import pandas as pd

import dash
from dash import dcc, html, Input, Output, State, dash_table
import dash_bootstrap_components as dbc
import plotly.express as px

# -----------------------
# Helpers
# -----------------------
def random_asset_id(n=6):
    return "".join(random.choices(string.ascii_uppercase + string.digits, k=n))


def is_positive_number(x):
    try:
        return float(x) > 0
    except Exception:
        return False


def is_valid_manufacturer(x, valid_set):
    return isinstance(x, str) and x in valid_set


def is_valid_serial(x):
    return isinstance(x, str) and x.startswith("SN-")


def is_valid_date(x):
    return isinstance(x, (datetime, date))


# -----------------------
# Dummy data generator
# -----------------------
def make_dummy_data(n_assets=300, seed=42):
    random.seed(seed)
    np.random.seed(seed)
    asset_types = ["Turbine", "Generator", "Transformer", "Boiler", "Switchgear"]
    units = [f"Unit-{i:02d}" for i in range(1, 11)]
    statuses = ["Active", "Standby", "Retired", "UnderMaintenance"]

    rows = []
    for i in range(n_assets):
        assetnum = random_asset_id(8)
        atype = random.choice(asset_types)
        unit = random.choice(units)
        status = np.random.choice(statuses, p=[0.6, 0.15, 0.1, 0.15])
        install_age_years = int(np.random.exponential(scale=8))
        install_date = (datetime.now() - timedelta(days=max(0, install_age_years) * 365)).date()

        # attributes (some missing/invalid intentionally)
        capacity_mw = None if random.random() < 0.08 else round(abs(np.random.normal(loc=50, scale=30)), 2)
        manufacturer = random.choice(["ABB", "Siemens", "GE", "Mitsubishi", None])
        serial_no = None if random.random() < 0.12 else f"SN-{random_asset_id(6)}"
        last_maintenance = None if random.random() < 0.25 else (datetime.now() - timedelta(days=random.randint(10, 800))).date()

        # add a few invalids
        if random.random() < 0.02 and capacity_mw is not None:
            capacity_mw = -abs(capacity_mw)
        if random.random() < 0.02:
            manufacturer = "UnknownCo123"

        rows.append(
            {
                "AssetNum": assetnum,
                "AssetType": atype,
                "Unit": unit,
                "Status": status,
                "InstallDate": install_date,
                "Capacity_MW": capacity_mw,
                "Manufacturer": manufacturer,
                "SerialNo": serial_no,
                "LastMaintenance": last_maintenance,
            }
        )

    df = pd.DataFrame(rows)
    return df


# -----------------------
# Data quality computations
# -----------------------
VALID_MANUFACTURERS = {"ABB", "Siemens", "GE", "Mitsubishi"}


def compute_data_quality_scores(df: pd.DataFrame):
    fields = ["Capacity_MW", "Manufacturer", "SerialNo", "LastMaintenance", "InstallDate"]
    total_rows = len(df) if len(df) > 0 else 1

    completeness = {f: df[f].notna().sum() / total_rows for f in fields}

    validity = {}
    validity["Capacity_MW"] = df["Capacity_MW"].apply(lambda x: is_positive_number(x)).mean()
    validity["Manufacturer"] = df["Manufacturer"].apply(lambda x: is_valid_manufacturer(x, VALID_MANUFACTURERS)).mean()
    validity["SerialNo"] = df["SerialNo"].apply(is_valid_serial).mean()
    validity["LastMaintenance"] = df["LastMaintenance"].apply(is_valid_date).mean()
    validity["InstallDate"] = df["InstallDate"].apply(is_valid_date).mean()

    uniqueness = {"AssetNum": df["AssetNum"].nunique() / total_rows}

    overall_completeness = np.mean(list(completeness.values()))
    overall_validity = np.mean(list(validity.values()))
    overall_uniqueness = np.mean(list(uniqueness.values()))
    overall_score = np.mean([overall_completeness, overall_validity, overall_uniqueness])

    # per-unit summary
    unit_summary = []
    for unit, g in df.groupby("Unit"):
        tn = len(g)
        comp = np.mean([g[f].notna().sum() / tn for f in fields])
        val = np.mean(
            [
                g["Capacity_MW"].apply(lambda x: is_positive_number(x)).sum() / tn,
                g["Manufacturer"].apply(lambda x: is_valid_manufacturer(x, VALID_MANUFACTURERS)).sum() / tn,
                g["SerialNo"].apply(is_valid_serial).sum() / tn,
                g["LastMaintenance"].apply(is_valid_date).sum() / tn,
                g["InstallDate"].apply(is_valid_date).sum() / tn,
            ]
        )
        uniq = g["AssetNum"].nunique() / tn
        unit_summary.append({"Unit": unit, "Count": tn, "Completeness": comp, "Validity": val, "Uniqueness": uniq, "DQ_Score": np.mean([comp, val, uniq])})

    df_unit = pd.DataFrame(unit_summary).sort_values("DQ_Score", ascending=False).reset_index(drop=True)

    return {
        "overall": {"Completeness": overall_completeness, "Validity": overall_validity, "Uniqueness": overall_uniqueness, "DQ_Score": overall_score},
        "per_field_completeness": completeness,
        "per_field_validity": validity,
        "per_field_uniqueness": uniqueness,
        "unit_summary": df_unit,
    }


# -----------------------
# Asset-level DQ score (reusable)
# -----------------------
def asset_level_dq_score(row):
    fields = ["Capacity_MW", "Manufacturer", "SerialNo", "LastMaintenance", "InstallDate"]
    completeness = row[fields].notna().mean()
    vcount = 0
    vcount += 1 if is_positive_number(row["Capacity_MW"]) else 0
    vcount += 1 if is_valid_manufacturer(row["Manufacturer"], VALID_MANUFACTURERS) else 0
    vcount += 1 if is_valid_serial(row["SerialNo"]) else 0
    vcount += 1 if is_valid_date(row["LastMaintenance"]) else 0
    vcount += 1 if is_valid_date(row["InstallDate"]) else 0
    validity = vcount / 5.0
    return np.mean([completeness, validity])


# -----------------------
# Prepare initial data & app
# -----------------------
df_assets = make_dummy_data(300)
dq = compute_data_quality_scores(df_assets)
df_unit_summary = dq["unit_summary"]

BS = dbc.themes.BOOTSTRAP
app = dash.Dash(__name__, external_stylesheets=[BS], suppress_callback_exceptions=True)
server = app.server


# -----------------------
# UI layout pieces
# -----------------------
def header():
    return dbc.NavbarSimple(
        children=[
            dbc.NavItem(dbc.NavLink("Landing", href="/")),
            dbc.NavItem(dbc.NavLink("Detail", href="/detail")),
            dbc.NavItem(dbc.NavLink("Use Case 1", href="/usecase1")),
            dbc.NavItem(dbc.NavLink("Use Case 2", href="/usecase2")),
        ],
        brand="Dashboard Asesmen Kualitas Data Aset Pembangkit - PLN (Dummy)",
        color="dark",
        dark=True,
        sticky="top",
    )


def df_for_display(df):
    """Return a copy suitable for DataTable (dates -> strings)."""
    d = df.copy()
    for col in ["InstallDate", "LastMaintenance"]:
        if col in d.columns:
            d[col] = d[col].astype(str)
    return d


# Page 1: Landing
def landing_page():
    overall = dq["overall"]
    per_field_compl = dq["per_field_completeness"]
    per_field_val = dq["per_field_validity"]

    cards = dbc.Row(
        [
            dbc.Col(dbc.Card(dbc.CardBody([html.H6("Completeness (avg)"), html.H3(f"{overall['Completeness']*100:.1f}%")])), width=3),
            dbc.Col(dbc.Card(dbc.CardBody([html.H6("Validity (avg)"), html.H3(f"{overall['Validity']*100:.1f}%")])), width=3),
            dbc.Col(dbc.Card(dbc.CardBody([html.H6("Uniqueness (AssetNum)"), html.H3(f"{overall['Uniqueness']*100:.1f}%")])), width=3),
            dbc.Col(dbc.Card(dbc.CardBody([html.H6("Overall DQ Score"), html.H3(f"{overall['DQ_Score']*100:.1f}%")])), width=3),
        ],
        className="mb-3",
    )

    field_df = pd.DataFrame({"field": list(per_field_compl.keys()), "completeness": [v for v in per_field_compl.values()], "validity": [v for v in per_field_val.values()]})
    field_df = field_df.melt(id_vars="field", var_name="metric", value_name="value")

    fig_fields = px.bar(field_df, x="field", y="value", color="metric", barmode="group", title="Per-field Completeness & Validity")
    top_units = df_unit_summary.head(5)
    bottom_units = df_unit_summary.tail(5)
    fig_top = px.bar(top_units, x="Unit", y="DQ_Score", title="Top 5 Unit by DQ Score")
    fig_bottom = px.bar(bottom_units, x="Unit", y="DQ_Score", title="Bottom 5 Unit by DQ Score")

    layout = html.Div(
        [
            header(),
            dbc.Container(
                [
                    html.Br(),
                    html.H4("Landing Page — Snapshot Kualitas Data"),
                    cards,
                    dbc.Row([dbc.Col(dcc.Graph(figure=fig_fields), width=8), dbc.Col([dcc.Graph(figure=fig_top), dcc.Graph(figure=fig_bottom)], width=4)]),
                    html.Hr(),
                    html.H6("Contoh data (10 baris)"),
                    dash_table.DataTable(
                        id="tbl-sample",
                        columns=[{"name": c, "id": c} for c in df_assets.columns],
                        data=df_for_display(df_assets.head(10)).to_dict("records"),
                        page_size=10,
                        style_table={"overflowX": "auto"},
                    ),
                    html.Br(),
                    dbc.Row([dbc.Col(dbc.Button("Refresh Dummy Data", id="btn-refresh", color="primary"), width=2), dbc.Col(html.Div(id="refresh-output"), width=10)]),
                ],
                fluid=True,
            ),
        ]
    )
    return layout


# Page 2: Detail
def detail_page():
    asset_types = [{"label": t, "value": t} for t in sorted(df_assets["AssetType"].unique())]
    units = [{"label": u, "value": u} for u in sorted(df_assets["Unit"].unique())]

    layout = html.Div(
        [
            header(),
            dbc.Container(
                [
                    html.Br(),
                    html.H4("Detail Page — Analisis Mendalam"),
                    dbc.Row(
                        [
                            dbc.Col([html.Label("Pilih AssetType"), dcc.Dropdown(id="filter-assettype", options=asset_types, multi=True, placeholder="All"), html.Br(), html.Label("Pilih Unit"), dcc.Dropdown(id="filter-unit", options=units, multi=True, placeholder="All")], width=3),
                            dbc.Col([dcc.Graph(id="fig-dq-per-dimension"), dcc.Graph(id="fig-capacity-dist")], width=9),
                        ]
                    ),
                    html.Hr(),
                    html.H5("Data Table (filtered)"),
                    dash_table.DataTable(id="tbl-detail", columns=[{"name": c, "id": c} for c in df_assets.columns] + [{"name": "DQ_Score", "id": "DQ_Score"}], page_size=10, style_table={"overflowX": "auto"}),
                ],
                fluid=True,
            ),
        ]
    )
    return layout


# Page 3: Use Case 1 (Maintenance prioritization)
def usecase1_page():
    df_uc = df_assets.copy()
    df_uc["DQ_Score"] = df_uc.apply(asset_level_dq_score, axis=1)
    df_uc["InstallAgeYears"] = df_uc["InstallDate"].apply(lambda d: (datetime.now().date().year - d.year) if is_valid_date(d) else None)
    def priority(r):
        if (r["DQ_Score"] < 0.5) and ( (r["InstallAgeYears"] and r["InstallAgeYears"] >= 15) or (not is_valid_date(r["LastMaintenance"])) ):
            return "High"
        if r["DQ_Score"] < 0.7:
            return "Medium"
        return "Low"
    df_uc["MaintenancePriority"] = df_uc.apply(priority, axis=1)
    fig_prio = px.histogram(df_uc, x="MaintenancePriority", title="Maintenance Priority (Use Case 1)")

    layout = html.Div([header(), dbc.Container([html.Br(), html.H4("Use Case 1 — Prioritisasi Maintenance (contoh)"), html.P("Contoh: prioritaskan aset dengan DQ rendah dan usia instalasi tinggi / catatan maintenance kosong."), dcc.Graph(figure=fig_prio), dash_table.DataTable(id="tbl-uc1", columns=[{"name": c, "id": c} for c in ["AssetNum", "AssetType", "Unit", "DQ_Score", "InstallAgeYears", "LastMaintenance", "MaintenancePriority"]], data=df_for_display(df_uc.sort_values(["MaintenancePriority","DQ_Score"], ascending=[True,True])).to_dict("records"), page_size=10, style_table={"overflowX": "auto"})], fluid=True)])

    return layout


# Page 4: Use Case 2 (Investment screening)
def usecase2_page():
    df_uc2 = df_assets.copy()
    df_uc2["Capacity_MW_filled"] = df_uc2["Capacity_MW"].fillna(0)
    df_uc2["DQ_Score"] = df_uc2.apply(asset_level_dq_score, axis=1)
    df_uc2["InvestmentFlag"] = df_uc2.apply(lambda r: "Investigate" if (r["Capacity_MW_filled"] >= 80 and r["DQ_Score"] < 0.6) else ("Ready" if (r["Capacity_MW_filled"] >= 80 and r["DQ_Score"] >= 0.6) else "NoAction"), axis=1)
    fig_inv = px.pie(df_uc2["InvestmentFlag"].value_counts().reset_index(), values="InvestmentFlag", names="index", title="Investment Flags (Use Case 2)")

    layout = html.Div([header(), dbc.Container([html.Br(), html.H4("Use Case 2 — Investment Screening (contoh)"), html.P("Contoh: aset berkapasitas besar tapi DQ rendah perlu investigasi sebelum keputusan investasi."), dcc.Graph(figure=fig_inv), dash_table.DataTable(id="tbl-uc2", columns=[{"name": c, "id": c} for c in ["AssetNum", "AssetType", "Unit", "Capacity_MW", "DQ_Score", "InvestmentFlag"]], data=df_for_display(df_uc2.sort_values(["InvestmentFlag","Capacity_MW_filled"], ascending=[True,False])).to_dict("records"), page_size=10, style_table={"overflowX": "auto"})], fluid=True)])

    return layout


# App layout + router
app.layout = html.Div([dcc.Location(id="url", refresh=False), html.Div(id="page-content")])

@app.callback(Output("page-content", "children"), [Input("url", "pathname")])
def display_page(pathname):
    if pathname == "/":
        return landing_page()
    elif pathname == "/detail":
        return detail_page()
    elif pathname == "/usecase1":
        return usecase1_page()
    elif pathname == "/usecase2":
        return usecase2_page()
    else:
        return html.Div([header(), dbc.Container([html.H3("404: Page not found")])])


# Refresh dummy data (updates global df_assets & dq)
@app.callback([Output("tbl-sample", "data"), Output("refresh-output", "children")], [Input("btn-refresh", "n_clicks")], [State("tbl-sample", "data")])
def refresh_dummy(n_clicks, current):
    global df_assets, dq, df_unit_summary
    if not n_clicks:
        return df_for_display(df_assets.head(10)).to_dict("records"), ""
    new_seed = random.randint(0, 999999)
    df_assets = make_dummy_data(300, seed=new_seed)
    dq = compute_data_quality_scores(df_assets)
    df_unit_summary = dq["unit_summary"]
    text = html.Div([f"Dummy data refreshed at {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (seed={new_seed})"])
    return df_for_display(df_assets.head(10)).to_dict("records"), text


# Detail filtering callback
@app.callback([Output("fig-dq-per-dimension", "figure"), Output("fig-capacity-dist", "figure"), Output("tbl-detail", "data")], [Input("filter-assettype", "value"), Input("filter-unit", "value")])
def update_detail(assettypes, units_sel):
    dff = df_assets.copy()
    if assettypes:
        dff = dff[dff["AssetType"].isin(assettypes)]
    if units_sel:
        dff = dff[dff["Unit"].isin(units_sel)]

    fields = ["Capacity_MW", "Manufacturer", "SerialNo", "LastMaintenance", "InstallDate"]
    comp = {f: dff[f].notna().mean() for f in fields}
    val = {
        "Capacity_MW": dff["Capacity_MW"].apply(lambda x: is_positive_number(x)).mean(),
        "Manufacturer": dff["Manufacturer"].apply(lambda x: is_valid_manufacturer(x, VALID_MANUFACTURERS)).mean(),
        "SerialNo": dff["SerialNo"].apply(is_valid_serial).mean(),
        "LastMaintenance": dff["LastMaintenance"].apply(is_valid_date).mean(),
        "InstallDate": dff["InstallDate"].apply(is_valid_date).mean(),
    }
    df_dim = pd.DataFrame({"field": list(comp.keys()), "completeness": list(comp.values()), "validity": list(val.values())}).melt(id_vars="field", var_name="metric", value_name="value")
    fig1 = px.bar(df_dim, x="field", y="value", color="metric", barmode="group", title="Completeness & Validity (filtered)")
    fig2 = px.histogram(dff, x="Capacity_MW", nbins=30, title="Capacity Distribution (filtered)")

    dff2 = dff.copy()
    dff2["DQ_Score"] = dff2.apply(asset_level_dq_score, axis=1)
    return fig1, fig2, df_for_display(dff2).to_dict("records")


if __name__ == "__main__":
    print("Starting Dash server at http://127.0.0.1:8050")
    # use_reloader=False -> important for Thonny to avoid double process
    app.run(debug=False, port=8050, use_reloader=False)
