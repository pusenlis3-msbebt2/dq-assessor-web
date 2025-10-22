import dash
from dash import dcc, html, Input, Output, State, dash_table
import dash_bootstrap_components as dbc
import pandas as pd
import plotly.express as px
import io
import base64

app = dash.Dash(__name__, external_stylesheets=[dbc.themes.BOOTSTRAP])
app.title = 'Dashboard Asesmen Kualitas Data Aset Pembangkit - PLN'

# Layout utama
app.layout = dbc.Container([
    html.H2('📊 Dashboard Asesmen Kualitas Data Aset Pembangkit - PLN', className='text-center my-4'),

    # Upload data section
    dbc.Card([
        dbc.CardHeader('Unggah Data Asesmen (.csv, .xls, .xlsx)'),
        dbc.CardBody([
            dcc.Upload(
                id='upload-data',
                children=html.Div([
                    'Drag & Drop atau ', html.A('Pilih File')
                ]),
                style={
                    'width': '100%', 'height': '60px', 'lineHeight': '60px',
                    'borderWidth': '1px', 'borderStyle': 'dashed', 'borderRadius': '5px',
                    'textAlign': 'center', 'margin': '10px'
                },
                multiple=False
            ),
            html.Div(id='upload-status', className='text-success fw-bold mt-2')
        ])
    ], className='mb-4'),

    # Filter dan grafik utama
    dbc.Row([
        dbc.Col([
            html.Label('Pilih Unit Induk:'),
            dcc.Dropdown(id='unit-dropdown', multi=False, placeholder='Pilih Unit Induk'),

            html.Label('Pilih Jenis Aset:'),
            dcc.Dropdown(id='asset-dropdown', multi=False, placeholder='Pilih Jenis Aset'),

            html.Label('Pilih Dimensi Kualitas Data:'),
            dcc.Dropdown(id='dimension-dropdown', options=[
                {'label': d, 'value': d} for d in ['Accuracy', 'Completeness', 'Consistency', 'Timeliness', 'Uniqueness', 'Validity']
            ], multi=False, placeholder='Pilih Dimensi')
        ], width=3),

        dbc.Col([
            dcc.Graph(id='quality-score-graph')
        ], width=9)
    ]),

    html.Hr(),
    html.Div(id='data-preview'),

    html.Hr(),
    dbc.Button('🔽 Ekspor Dashboard ke HTML (Offline Preview)', id='export-html-btn', color='primary', className='mt-3'),
    html.Div(id='export-status', className='text-info mt-2')
])

# Fungsi untuk membaca file upload
def parse_contents(contents, filename):
    content_type, content_string = contents.split(',')
    decoded = base64.b64decode(content_string)
    try:
        if filename.endswith('.csv'):
            df = pd.read_csv(io.StringIO(decoded.decode('utf-8')))
        elif filename.endswith(('.xls', '.xlsx')):
            df = pd.read_excel(io.BytesIO(decoded))
        else:
            return None, 'Format file tidak didukung. Unggah file .csv atau .xlsx'
        return df, f'Data berhasil dimuat: {filename} (total {len(df)} baris)'
    except Exception as e:
        return None, f'Gagal memuat data: {e}'

# Callback untuk proses upload data
@app.callback(
    [Output('upload-status', 'children'),
     Output('unit-dropdown', 'options'),
     Output('asset-dropdown', 'options'),
     Output('data-preview', 'children')],
    Input('upload-data', 'contents'),
    State('upload-data', 'filename')
)
def update_output(contents, filename):
    if contents is None:
        return '', [], [], ''

    df, status = parse_contents(contents, filename)
    if df is None:
        return status, [], [], ''

    unit_options = [{'label': u, 'value': u} for u in sorted(df['Unit Induk'].dropna().unique())]
    asset_options = [{'label': a, 'value': a} for a in sorted(df['Jenis Aset'].dropna().unique())]

    table = dash_table.DataTable(
        columns=[{"name": i, "id": i} for i in df.columns[:8]],  # preview 8 kolom pertama
        data=df.head(5).to_dict('records'),
        style_table={'overflowX': 'auto'},
        style_cell={'textAlign': 'left', 'padding': '5px'},
    )

    return status, unit_options, asset_options, html.Div([
        html.H5('Preview Data:'),
        table
    ])

# Callback contoh untuk grafik placeholder
@app.callback(
    Output('quality-score-graph', 'figure'),
    [Input('unit-dropdown', 'value'), Input('asset-dropdown', 'value'), Input('dimension-dropdown', 'value')]
)
def update_graph(unit, asset, dimension):
    if not dimension:
        return px.bar(title='Pilih dimensi kualitas data untuk melihat grafik')

    dummy_df = pd.DataFrame({
        'Kategori': ['Akurasi', 'Kelengkapan', 'Konsistensi', 'Ketepatan Waktu', 'Keunikan', 'Validitas'],
        'Nilai': [85, 90, 80, 70, 95, 88]
    })
    fig = px.bar(dummy_df, x='Kategori', y='Nilai', title=f'Skor {dimension} Data Aset')
    fig.update_layout(yaxis_range=[0, 100])
    return fig

# Callback untuk ekspor dashboard ke HTML offline
@app.callback(
    Output('export-status', 'children'),
    Input('export-html-btn', 'n_clicks'),
    prevent_initial_call=True
)
def export_to_html(n):
    dummy_df = pd.DataFrame({
        'Dimensi': ['Completeness', 'Validity', 'Uniqueness'],
        'Skor': [82, 64, 91]
    })
    fig = px.bar(dummy_df, x='Dimensi', y='Skor', title='Preview Skor Kualitas Data Aset')

    html_str = f"""
    <html>
    <head><title>Dashboard PLN (Offline Preview)</title></head>
    <body>
        <h2>Dashboard Asesmen Kualitas Data Aset Pembangkit PLN</h2>
        <p>Mode Offline Preview</p>
        {fig.to_html(full_html=False, include_plotlyjs='cdn')}
    </body>
    </html>
    """

    file_path = 'dashboard_preview.html'
    with open(file_path, 'w', encoding='utf-8') as f:
        f.write(html_str)

    return f'✅ Dashboard offline berhasil dibuat: {file_path}. Silakan buka file tersebut secara manual di browser.'

# Jalankan aplikasi (bisa digunakan online atau ekspor offline)
if __name__ == '__main__':
    app.run(debug=False)
