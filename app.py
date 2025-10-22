# ===========================================================
# DASHBOARD ASESMEN KUALITAS DATA ASET PEMBANGKIT PLN
# ===========================================================
import pandas as pd
from dash import Dash, dcc, html, dash_table, Input, Output
import plotly.express as px

# -----------------------------------------------------------
# 1. LOAD DATA
# -----------------------------------------------------------
df = pd.read_csv("data/data_aset_pembangkit.csv")

# -----------------------------------------------------------
# 2. HITUNG DIMENSI KUALITAS DATA
# -----------------------------------------------------------
mandatory_cols = ["assetnum","nama_aset","klasifikasi_sistem","unit_pembangkit",
                  "nama_pembangkit","jenis_pembangkit","unit_induk","organisasi",
                  "merk","tahun_buat","nomor_seri","tanggal_beli","tanggal_operasi",
                  "harga_beli","spesifikasi_teknis","keterangan"]

validity_cols = ["assetnum","nama_aset","merk","tanggal_beli",
                 "harga_beli","spesifikasi_teknis","keterangan"]

unique_cols = ["assetnum","nomor_seri"]

def calc_completeness(df):
    filled = df[mandatory_cols].notna().sum(axis=0)
    completeness = filled / len(df)
    return completeness.mean() * 100

def calc_validity(df):
    valid = 0
    total = len(df) * len(validity_cols)
    for col in validity_cols:
        if col in ["harga_beli"]:
            valid += df[col].apply(lambda x: isinstance(x,(int,float)) or str(x).isdigit()).sum()
        elif col in ["tanggal_beli","tanggal_operasi"]:
            valid += pd.to_datetime(df[col], errors='coerce').notna().sum()
        else:
            valid += df[col].notna().sum()
    return (valid / total) * 100

def calc_uniqueness(df):
    uniq_score = 0
    for col in unique_cols:
        uniq_score += df[col].nunique() / len(df)
    return (uniq_score / len(unique_cols)) * 100

summary_df = df.groupby("jenis_pembangkit").apply(
    lambda g: pd.Series({
        "Completeness": calc_completeness(g),
        "Validity": calc_validity(g),
        "Uniqueness": calc_uniqueness(g)
    })
).reset_index()

summary_df["Overall Score"] = summary_df[["Completeness","Validity","Uniqueness"]].mean(axis=1)

# -----------------------------------------------------------
# 3. DASH APP SETUP
# -----------------------------------------------------------
app = Dash(__name__, suppress_callback_exceptions=True, title="Dashboard Asesmen Kualitas Data Aset Pembangkit PLN")

# -----------------------------------------------------------
# 4. PAGE DEFINITIONS
# -----------------------------------------------------------

# PAGE 1: LANDING PAGE
page1 = html.Div([
    html.H1("📊 Dashboard Asesmen Kualitas Data Aset Pembangkit PLN", style={'textAlign':'center'}),
    html.Hr(),
    html.H3("Summary per Jenis Pembangkit"),
    dcc.Graph(
        id='bar-summary',
        figure=px.bar(summary_df, x='jenis_pembangkit', y=['Completeness','Validity','Uniqueness','Overall Score'],
                      barmode='group', title='Hasil Asesmen per Jenis Pembangkit (%)')
    ),
    html.Div([
        dash_table.DataTable(
            data=summary_df.round(2).to_dict('records'),
            columns=[{"name": i, "id": i} for i in summary_df.columns],
            style_table={'overflowX': 'auto'},
            style_cell={'textAlign': 'center'}
        )
    ])
])

# PAGE 2: DIMENSION DETAIL
page2 = html.Div([
    html.H2("🔍 Analisis per Dimensi Kualitas Data"),
    dcc.Dropdown(
        id='dropdown-dimensi',
        options=[
            {'label':'Completeness','value':'Completeness'},
            {'label':'Validity','value':'Validity'},
            {'label':'Uniqueness','value':'Uniqueness'}
        ],
        value='Completeness'
    ),
    dcc.Graph(id='graph-dimensi')
])

# PAGE 3: ATTRIBUTE DETAIL
page3 = html.Div([
    html.H2("🧩 Analisis per Atribut Data Utama"),
    dcc.Dropdown(
        id='dropdown-atribut',
        options=[{'label':c,'value':c} for c in mandatory_cols],
        value='assetnum'
    ),
    dcc.Graph(id='graph-atribut')
])

# PAGE 4: DATA TABLE
page4 = html.Div([
    html.H2("📋 Data Aset Pembangkit"),
    dash_table.DataTable(
        data=df.to_dict('records'),
        columns=[{"name": i, "id": i} for i in df.columns],
        page_size=10,
        style_table={'overflowX': 'auto'},
        style_cell={'textAlign': 'left'}
    )
])

# -----------------------------------------------------------
# 5. LAYOUT NAVIGATION
# -----------------------------------------------------------
app.layout = html.Div([
    dcc.Location(id='url'),
    html.Div([
        dcc.Link('🏠 Landing Page | ', href='/'),
        dcc.Link('📈 Dimensi | ', href='/page-2'),
        dcc.Link('📊 Atribut | ', href='/page-3'),
        dcc.Link('📄 Data | ', href='/page-4')
    ], style={'textAlign':'center','marginBottom':20}),
    html.Div(id='page-content')
])

# -----------------------------------------------------------
# 6. CALLBACKS
# -----------------------------------------------------------
@app.callback(Output('page-content', 'children'),
              Input('url', 'pathname'))
def display_page(pathname):
    if pathname == '/page-2':
        return page2
    elif pathname == '/page-3':
        return page3
    elif pathname == '/page-4':
        return page4
    else:
        return page1

@app.callback(Output('graph-dimensi','figure'),
              Input('dropdown-dimensi','value'))
def update_dimensi_chart(dimensi):
    fig = px.bar(summary_df, x='jenis_pembangkit', y=dimensi, title=f'{dimensi} per Jenis Pembangkit')
    fig.update_layout(yaxis_title='Persentase (%)')
    return fig

@app.callback(Output('graph-atribut','figure'),
              Input('dropdown-atribut','value'))
def update_atribut_chart(col):
    missing = df[col].isna().sum()
    filled = len(df) - missing
    fig = px.pie(values=[filled, missing], names=['Terisi','Kosong'],
                 title=f'Kelengkapan Data Atribut: {col}')
    return fig

# -----------------------------------------------------------
# 7. RUN APP
# -----------------------------------------------------------
if __name__ == '__main__':
    app.run_server(debug=False)
