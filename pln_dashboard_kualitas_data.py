import dash
from dash import dcc, html
from dash.dependencies import Input, Output
import dash_bootstrap_components as dbc
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import random

# --- 1. GENERASI DATA DUMMY ---
# Inisialisasi data dummy untuk simulasi
np.random.seed(42)
N_ASSETS = 1000
ASSET_TYPES = ['Turbin Gas', 'Boiler', 'Generator', 'Transformator', 'Pompa']
UNITS = ['Suralaya', 'Paiton', 'Muara Karang', 'Gresik', 'Tanjung Jati B']
DIMENSIONS = ['Completeness', 'Accuracy', 'Timeliness', 'Consistency']

data = {
    'unit_pembangkit': np.random.choice(UNITS, N_ASSETS),
    'jenis_aset': np.random.choice(ASSET_TYPES, N_ASSETS),
    'dimensi_kualitas': np.random.choice(DIMENSIONS, N_ASSETS),
    'score_kualitas': np.clip(np.random.normal(75, 15, N_ASSETS), 40, 99).round(1),
    'jumlah_isu': np.random.randint(0, 50, N_ASSETS),
    'usia_tahun': np.random.randint(1, 30, N_ASSETS),
    'efisiensi_operasional': np.clip(np.random.normal(85, 5, N_ASSETS), 70, 95).round(1),
    'prioritas_perbaikan': np.random.choice(['High', 'Medium', 'Low'], N_ASSETS, p=[0.2, 0.4, 0.4])
}
df = pd.DataFrame(data)

# Tambahkan kolom kriteria untuk Use Case 1 & 2
# Use Case 1: Prioritas Pemeliharaan (Score Rendah & Usia Tinggi)
df['prioritas_pemeliharaan'] = df['usia_tahun'] * (100 - df['score_kualitas'])
df['perlu_perawatan'] = np.where(df['prioritas_pemeliharaan'] > 1000, 'Tinggi', 'Normal')

# Use Case 2: Prioritas Penggantian (Efisiensi Rendah & Usia Tinggi)
df['prioritas_penggantian'] = df['usia_tahun'] / df['efisiensi_operasional']
df['direkomendasi_ganti'] = np.where((df['usia_tahun'] > 20) & (df['efisiensi_operasional'] < 80), 'Ganti/Hapus', 'Pertahankan')

# --- 2. INISIALISASI APLIKASI DASH ---
# Menggunakan tema cerulean dari Dash Bootstrap Components
app = dash.Dash(__name__, external_stylesheets=[dbc.themes.CERULEAN])
server = app.server

# --- 3. KOMPONEN LAYOUT BERSAMA ---

NAV_STYLE = {
    "padding": "2rem 1rem",
    "background-color": "#f8f9fa",
    "height": "100vh",
    "position": "fixed",
    "width": "18rem",
}

CONTENT_STYLE = {
    "margin-left": "20rem",
    "margin-right": "2rem",
    "padding": "2rem 1rem",
}

def create_sidebar():
    """Membuat sidebar navigasi."""
    return html.Div(
        [
            html.H2("DQ Aset PLN", className="display-4 text-primary"),
            html.Hr(),
            html.P(
                "Asesmen Kualitas Data Pembangkit", className="lead"
            ),
            dbc.Nav(
                [
                    dbc.NavLink("1. Landing Page (Global)", href="/", active="exact"),
                    dbc.NavLink("2. Detail Kualitas Data", href="/detail", active="exact"),
                    html.Hr(),
                    dbc.NavLink("3. Use Case 1: Prioritas Pemeliharaan", href="/usecase-1", active="exact"),
                    dbc.NavLink("4. Use Case 2: Prioritas Penggantian", href="/usecase-2", active="exact"),
                ],
                vertical=True,
                pills=True,
            ),
        ],
        style=NAV_STYLE,
    )

# --- 4. DEFINISI KONTEN HALAMAN ---

# --------------------------
# Page 1: Landing Page (Global Overview)
# --------------------------
def page_1_layout():
    """Layout untuk Landing Page."""
    # Hitung rata-rata skor kualitas data global
    global_score = df['score_kualitas'].mean().round(1)
    
    # Unit dengan Jumlah Isu Tertinggi
    unit_issues = df.groupby('unit_pembangkit')['jumlah_isu'].sum().sort_values(ascending=False).head(5)

    # Plot Rata-rata Skor Kualitas Data
    fig_gauge = go.Figure(go.Indicator(
        mode="gauge+number",
        value=global_score,
        domain={'x': [0, 1], 'y': [0, 1]},
        title={'text': "Skor Kualitas Data Global", 'font': {'size': 18}},
        gauge={'axis': {'range': [None, 100], 'tickwidth': 1, 'tickcolor': "darkblue"},
               'bar': {'color': "#007bff"},
               'bgcolor': "white",
               'steps': [
                   {'range': [0, 60], 'color': "red"},
                   {'range': [60, 80], 'color': "yellow"},
                   {'range': [80, 100], 'color': "green"}],
               'threshold': {'line': {'color': "red", 'width': 4}, 'thickness': 0.75, 'value': 70}}
    ))
    fig_gauge.update_layout(height=300, margin=dict(t=50, b=0, l=0, r=0))

    # Plot Unit dengan Isu Terbanyak
    fig_bar = px.bar(
        x=unit_issues.index, 
        y=unit_issues.values, 
        title="Top 5 Unit dengan Isu Data Terbanyak",
        labels={'x': 'Unit Pembangkit', 'y': 'Total Jumlah Isu'},
        color_discrete_sequence=['#ffc107']
    )
    fig_bar.update_layout(xaxis={'categoryorder':'total descending'}, title_x=0.5)

    return html.Div([
        html.H1("Landing Page: Gambaran Umum Kualitas Data Aset", className="text-center mb-4 text-primary"),
        html.P("Ringkasan dan *insight* cepat mengenai kondisi kualitas data aset pembangkit di seluruh unit PLN.", className="lead"),
        dbc.Row([
            dbc.Col(dbc.Card(dcc.Graph(figure=fig_gauge), body=True, className="shadow"), md=4),
            dbc.Col(dbc.Card(dbc.CardBody([
                html.H4("Insight Cepat", className="card-title"),
                html.P(f"Rata-rata Kualitas Data: {global_score} (Sedang)", className="card-text"),
                html.P(f"Dimensi Terburuk: Completeness (Rata-rata {df[df['dimensi_kualitas'] == 'Completeness']['score_kualitas'].mean().round(1)})", className="card-text text-danger"),
                html.P(f"Unit Pembangkit dengan isu terbanyak: {unit_issues.index[0]}", className="card-text text-warning"),
            ])), md=8),
        ], className="mb-4"),

        dbc.Row([
            dbc.Col(dbc.Card(dcc.Graph(figure=fig_bar), body=True, className="shadow"), md=12),
        ])
    ])

# --------------------------
# Page 2: Detail Page (Analisis Mendalam)
# --------------------------
def page_2_layout():
    """Layout untuk Detail Page."""
    return html.Div([
        html.H1("Detail Page: Analisis Mendalam Kualitas Data", className="text-center mb-4 text-primary"),
        html.P("Analisis mendalam per jenis aset, unit, dan dimensi, dilengkapi dengan rekomendasi *actionable*.", className="lead"),
        
        dbc.Row([
            dbc.Col(dcc.Dropdown(
                id='unit-dropdown',
                options=[{'label': i, 'value': i} for i in UNITS],
                value=UNITS[0],
                placeholder="Pilih Unit Pembangkit",
                multi=False,
            ), md=3),
            dbc.Col(dcc.Dropdown(
                id='asset-dropdown',
                options=[{'label': i, 'value': i} for i in ASSET_TYPES],
                value=ASSET_TYPES[0],
                placeholder="Pilih Jenis Aset",
                multi=False,
            ), md=3),
            dbc.Col(dcc.Dropdown(
                id='dimension-dropdown',
                options=[{'label': i, 'value': i} for i in DIMENSIONS],
                value=DIMENSIONS[0],
                placeholder="Pilih Dimensi Kualitas",
                multi=False,
            ), md=3),
        ], className="mb-4"),

        dbc.Row([
            dbc.Col(dbc.Card(dcc.Graph(id='detail-score-gauge'), body=True, className="shadow"), md=4),
            dbc.Col(dbc.Card(dcc.Graph(id='detail-issue-bar'), body=True, className="shadow"), md=8),
        ], className="mb-4"),

        dbc.Card([
            dbc.CardHeader(html.H4("Tabel Isu Kualitas Data yang Actionable", className="mb-0")),
            dbc.CardBody(html.Div(id='actionable-issues-table', style={'maxHeight': '400px', 'overflowY': 'scroll'})),
        ], className="shadow mb-4"),
    ])

# --------------------------
# Page 3: Use Case 1 (Prioritas Pemeliharaan)
# --------------------------
def page_3_layout():
    """Layout untuk Use Case 1."""
    return html.Div([
        html.H1("Use Case 1: Prioritas Pemeliharaan Aset Pembangkit", className="text-center mb-4 text-primary"),
        html.P("Menggunakan data Usia Aset dan Skor Kualitas Data untuk memprioritaskan jadwal pemeliharaan.", className="lead"),

        dbc.Card(dcc.Graph(id='uc1-scatter'), body=True, className="shadow mb-4"),
        
        dbc.Card([
            dbc.CardHeader(html.H4("Rekomendasi Aset Prioritas Tinggi untuk Pemeliharaan", className="mb-0 text-danger")),
            dbc.CardBody(html.Div(id='uc1-table', style={'maxHeight': '300px', 'overflowY': 'scroll'})),
        ], className="shadow"),
    ])

# --------------------------
# Page 4: Use Case 2 (Prioritas Penggantian/Penghapusan)
# --------------------------
def page_4_layout():
    """Layout untuk Use Case 2."""
    return html.Div([
        html.H1("Use Case 2: Prioritas Penggantian/Penghapusan Aset", className="text-center mb-4 text-primary"),
        html.P("Implementasi data Usia dan Efisiensi Operasional untuk pengambilan keputusan investasi penggantian aset.", className="lead"),
        
        dbc.Card(dcc.Graph(id='uc2-scatter'), body=True, className="shadow mb-4"),

        dbc.Card([
            dbc.CardHeader(html.H4("Rekomendasi Aset untuk Penggantian/Penghapusan", className="mb-0 text-danger")),
            dbc.CardBody(html.Div(id='uc2-table', style={'maxHeight': '300px', 'overflowY': 'scroll'})),
        ], className="shadow"),
    ])


# --- 5. STRUKTUR APLIKASI UTAMA ---
app.layout = html.Div([
    dcc.Location(id='url', refresh=False),
    create_sidebar(),
    html.Div(id='page-content', style=CONTENT_STYLE)
])

# Callback untuk routing
@app.callback(Output('page-content', 'children'),
              [Input('url', 'pathname')])
def display_page(pathname):
    if pathname == '/detail':
        return page_2_layout()
    elif pathname == '/usecase-1':
        return page_3_layout()
    elif pathname == '/usecase-2':
        return page_4_layout()
    else: # Landing Page
        return page_1_layout()

# --- 6. CALLBACKS UNTUK DETAIL PAGE (PAGE 2) ---

@app.callback(
    [
        Output('detail-score-gauge', 'figure'),
        Output('detail-issue-bar', 'figure'),
        Output('actionable-issues-table', 'children')
    ],
    [
        Input('unit-dropdown', 'value'),
        Input('asset-dropdown', 'value'),
        Input('dimension-dropdown', 'value')
    ]
)
def update_detail_page(unit, asset, dimension):
    if not all([unit, asset, dimension]):
        # Jika belum ada input, gunakan rata-rata global
        filtered_df = df.copy()
    else:
        # Filter data berdasarkan input
        filtered_df = df[
            (df['unit_pembangkit'] == unit) &
            (df['jenis_aset'] == asset) &
            (df['dimensi_kualitas'] == dimension)
        ]

    # 1. Update Gauge Score
    score = filtered_df['score_kualitas'].mean().round(1) if not filtered_df.empty else 0
    fig_gauge = go.Figure(go.Indicator(
        mode="gauge+number",
        value=score,
        title={'text': f"Skor Kualitas Data", 'font': {'size': 18}},
        gauge={'axis': {'range': [None, 100]},
               'steps': [
                   {'range': [0, 60], 'color': "red"},
                   {'range': [60, 80], 'color': "yellow"},
                   {'range': [80, 100], 'color': "green"}]}
    ))
    fig_gauge.update_layout(height=300, margin=dict(t=50, b=0, l=0, r=0))

    # 2. Update Issue Bar Chart
    issue_counts = filtered_df.groupby('prioritas_perbaikan')['jumlah_isu'].sum().reset_index()
    fig_bar = px.bar(
        issue_counts, 
        x='prioritas_perbaikan', 
        y='jumlah_isu', 
        title="Distribusi Isu Data berdasarkan Prioritas",
        category_orders={"prioritas_perbaikan": ["High", "Medium", "Low"]},
        labels={'prioritas_perbaikan': 'Prioritas', 'jumlah_isu': 'Jumlah Isu Data'},
        color='prioritas_perbaikan',
        color_discrete_map={'High': 'red', 'Medium': 'orange', 'Low': 'green'}
    )
    fig_bar.update_layout(title_x=0.5)

    # 3. Actionable Issues Table (Data yang memiliki skor di bawah 60)
    actionable_df = filtered_df[filtered_df['score_kualitas'] < 60].sort_values(by='score_kualitas').head(10)
    
    if actionable_df.empty:
        table = html.P("Tidak ditemukan isu kualitas data yang kritis pada filter ini (Skor > 60).")
    else:
        table_data = actionable_df[[
            'unit_pembangkit', 'jenis_aset', 'dimensi_kualitas', 'score_kualitas', 'jumlah_isu'
        ]].rename(columns={
            'unit_pembangkit': 'Unit', 
            'jenis_aset': 'Aset', 
            'dimensi_kualitas': 'Dimensi', 
            'score_kualitas': 'Skor', 
            'jumlah_isu': 'Isu'
        })
        
        table = dbc.Table.from_dataframe(
            table_data, 
            striped=True, 
            bordered=True, 
            hover=True, 
            responsive=True,
            className="table-sm"
        )

    return fig_gauge, fig_bar, table

# --- 7. CALLBACKS UNTUK USE CASES (PAGE 3 & 4) ---

# Use Case 1: Prioritas Pemeliharaan
@app.callback(
    [Output('uc1-scatter', 'figure'), Output('uc1-table', 'children')],
    [Input('url', 'pathname')] # Hanya trigger saat halaman diakses
)
def update_usecase_1(pathname):
    df_uc1 = df.groupby(['unit_pembangkit', 'jenis_aset']).agg(
        rata_score=('score_kualitas', 'mean'),
        rata_usia=('usia_tahun', 'mean'),
        perlu_perawatan=('perlu_perawatan', lambda x: (x == 'Tinggi').sum())
    ).reset_index()

    df_uc1['Prioritas_Mentah'] = df_uc1['rata_usia'] * (100 - df_uc1['rata_score'])
    df_uc1['Kategori_Prioritas'] = np.select(
        [df_uc1['Prioritas_Mentah'] > 1000, df_uc1['Prioritas_Mentah'] > 500],
        ['Sangat Tinggi (Data Kurang Baik & Usia Tua)', 'Tinggi'],
        default='Normal'
    )
    
    # Scatter Plot: Usia Aset vs Rata-rata Skor Kualitas
    fig_scatter = px.scatter(
        df_uc1, 
        x='rata_usia', 
        y='rata_score', 
        size='Prioritas_Mentah',
        color='Kategori_Prioritas',
        color_discrete_map={'Sangat Tinggi (Data Kurang Baik & Usia Tua)': 'red', 'Tinggi': 'orange', 'Normal': 'blue'},
        hover_data=['unit_pembangkit', 'jenis_aset'],
        title="Matriks Prioritas Pemeliharaan (Usia vs Kualitas Data Aset)",
        labels={'rata_usia': 'Rata-rata Usia Aset (Tahun)', 'rata_score': 'Rata-rata Skor Kualitas Data'}
    )
    fig_scatter.update_layout(title_x=0.5)

    # Tabel Prioritas Tinggi
    df_high_priority = df_uc1[df_uc1['Kategori_Prioritas'].isin(['Sangat Tinggi (Data Kurang Baik & Usia Tua)', 'Tinggi'])].sort_values('Prioritas_Mentah', ascending=False).head(15)
    
    table_data = df_high_priority[['unit_pembangkit', 'jenis_aset', 'rata_usia', 'rata_score', 'Kategori_Prioritas']].round(1).rename(columns={
        'unit_pembangkit': 'Unit', 
        'jenis_aset': 'Aset', 
        'rata_usia': 'Rata-Rata Usia (Tahun)', 
        'rata_score': 'Rata-Rata Skor DQ', 
        'Kategori_Prioritas': 'Prioritas Pemeliharaan'
    })
    
    table = dbc.Table.from_dataframe(
        table_data, striped=True, bordered=True, hover=True, responsive=True
    )
    
    return fig_scatter, table

# Use Case 2: Prioritas Penggantian/Penghapusan
@app.callback(
    [Output('uc2-scatter', 'figure'), Output('uc2-table', 'children')],
    [Input('url', 'pathname')] # Hanya trigger saat halaman diakses
)
def update_usecase_2(pathname):
    df_uc2 = df.groupby(['unit_pembangkit', 'jenis_aset']).agg(
        rata_efisiensi=('efisiensi_operasional', 'mean'),
        rata_usia=('usia_tahun', 'mean'),
        direkomendasi_ganti=('direkomendasi_ganti', lambda x: (x == 'Ganti/Hapus').sum())
    ).reset_index()

    # Kriteria: Usia > 20 dan Efisiensi < 80
    df_uc2['Kategori_Investasi'] = np.select(
        [(df_uc2['rata_usia'] > 20) & (df_uc2['rata_efisiensi'] < 80)],
        ['Prioritas Tinggi (Ganti/Hapus)'],
        default='Pertahankan'
    )
    
    # Scatter Plot: Usia Aset vs Efisiensi Operasional
    fig_scatter = px.scatter(
        df_uc2, 
        x='rata_usia', 
        y='rata_efisiensi', 
        color='Kategori_Investasi',
        color_discrete_map={'Prioritas Tinggi (Ganti/Hapus)': 'red', 'Pertahankan': 'green'},
        size='rata_usia',
        hover_data=['unit_pembangkit', 'jenis_aset'],
        title="Matriks Keputusan Penggantian Aset (Usia vs Efisiensi Operasional)",
        labels={'rata_usia': 'Rata-rata Usia Aset (Tahun)', 'rata_efisiensi': 'Rata-rata Efisiensi Operasional (%)'}
    )
    fig_scatter.add_hline(y=80, line_dash="dash", line_color="gray", annotation_text="Batas Efisiensi Kritis (80%)")
    fig_scatter.add_vline(x=20, line_dash="dash", line_color="gray", annotation_text="Batas Usia Kritis (20 Tahun)")
    fig_scatter.update_layout(title_x=0.5)


    # Tabel Prioritas Tinggi
    df_replace_priority = df_uc2[df_uc2['Kategori_Investasi'] == 'Prioritas Tinggi (Ganti/Hapus)'].sort_values('rata_usia', ascending=False)
    
    table_data = df_replace_priority[['unit_pembangkit', 'jenis_aset', 'rata_usia', 'rata_efisiensi', 'Kategori_Investasi']].round(1).rename(columns={
        'unit_pembangkit': 'Unit', 
        'jenis_aset': 'Aset', 
        'rata_usia': 'Rata-Rata Usia (Tahun)', 
        'rata_efisiensi': 'Rata-Rata Efisiensi (%)', 
        'Kategori_Investasi': 'Rekomendasi'
    })
    
    if table_data.empty:
        table = html.P("Tidak ada aset yang memenuhi kriteria Prioritas Tinggi untuk Penggantian/Penghapusan (Usia > 20 Tahun & Efisiensi < 80%).")
    else:
        table = dbc.Table.from_dataframe(
            table_data, striped=True, bordered=True, hover=True, responsive=True
        )
    
    return fig_scatter, table


# --- 8. JALANKAN APLIKASI ---
if __name__ == '__main__':
    # Pastikan Anda menjalankan ini di Thonny dengan cara klik Run
    # Dash akan berjalan pada http://127.0.0.1:8050/
    print("Dashboard Dash akan berjalan. Buka http://127.0.0.1:8050/ di browser Anda.")
    app.run(debug=True)
