import pandas as pd
import plotly.express as px
import dash
from dash import dcc, html, dash_table, Input, Output, State
import base64, io, plotly.io as pio

# === Layout dasar aplikasi ===
app = dash.Dash(__name__, suppress_callback_exceptions=True)

# --- Fungsi bantu untuk upload file ---
def parse_contents(contents, filename):
    content_type, content_string = contents.split(',')
    decoded = base64.b64decode(content_string)

    try:
        if filename.endswith('.csv'):
            df = pd.read_csv(io.StringIO(decoded.decode('utf-8')))
        elif filename.endswith('.xls') or filename.endswith('.xlsx'):
            df = pd.read_excel(io.BytesIO(decoded))
        else:
            return None
    except Exception:
        return None
    return df

# --- Dummy data (untuk tampilan awal offline) ---
def create_dummy_data():
    data = {
        "assetnum": [f"A{i:04d}" for i in range(1, 101)],
        "nama aset": [f"Aset {i}" for i in range(1, 101)],
        "klasifikasi sistem": ["Boiler", "Turbin", "Generator", "Pompa"] * 25,
        "nomor unit pembangkit": [f"{i%3:02d}" for i in range(1, 101)],
        "nama pembangkit": ["Suralaya", "Paiton", "Saguling", "Muara Tawar"] * 25,
        "jenis pembangkit": ["PLTU", "PLTA", "PLTGU", "PLTD"] * 25,
        "Unit Induk": ["P2B", "NTT", "NTB", "Sumatera"] * 25,
        "Organisasi": ["PLN", "PIP", "PNP", "PLN"] * 25,
        "Merk": ["Siemens", "Mitsubishi", "ABB", "GE"] * 25,
        "Tahun Buat": [2000 + (i % 20) for i in range(1, 101)],
        "Nomor Seri": [f"SN{i:05d}" for i in range(1, 101)],
        "Tanggal Beli": pd.date_range("2010-01-01", periods=100, freq="365D"),
        "Tanggal Operasi": pd.date_range("2011-01-01", periods=100, freq="365D"),
        "Harga Beli": [1000000 * (1 + i % 5) for i in range(1, 101)],
        "Spesifikasi Teknis": ["OK"] * 100,
        "Keterangan": ["Baik", "Cukup", "Kurang", "Baik"] * 25
    }
    return pd.DataFrame(data)

# --- Fungsi perhitungan dimensi kualitas data ---
def calculate_quality_scores(df):
    total = len(df)
    completeness = df.notna().mean().mean() * 100
    validity = completeness * 0.75  # asumsi dummy
    uniqueness = df.nunique().mean() / total * 100
    return completeness, validity, uniqueness

# === Layout utama dengan tabs ===
app.layout = html.Div([
    html.H1("Dashboard Asesmen Kualitas Data Aset Pembangkit PLN", style={"textAlign": "center"}),
    dcc.Upload(
        id='upload-data',
        children=html.Div(['📂 Drag & Drop atau ', html.A('Pilih File (.csv / .xls / .xlsx)')]),
        style={
            'width': '98%', 'height': '60px', 'lineHeight': '60px',
            'borderWidth': '2px', 'borderStyle': 'dashed',
            'borderRadius': '10px', 'textAlign': 'center', 'margin': '10px'
        },
        multiple=False
    ),
    html.Div(id='output-data-upload'),
])

# === Callback Upload File ===
@app.callback(Output('output-data-upload', 'children'),
              Input('upload-data', 'contents'),
              State('upload-data', 'filename'))
def update_output(contents, filename):
    if contents is not None:
        df = parse_contents(contents, filename)
    else:
        df = create_dummy_data()

    completeness, validity, uniqueness = calculate_quality_scores(df)

    # Grafik ringkasan
    summary_df = pd.DataFrame({
        "Dimensi": ["Completeness", "Validity", "Uniqueness"],
        "Skor (%)": [completeness, validity, uniqueness]
    })
    fig_summary = px.bar(summary_df, x="Dimensi", y="Skor (%)", color="Dimensi",
                         text_auto=".1f", title="Ringkasan Skor Kualitas Data")

    table = dash_table.DataTable(
        columns=[{"name": c, "id": c} for c in df.columns],
        data=df.head(10).to_dict('records'),
        page_size=10, style_table={'overflowX': 'auto'}
    )

    return html.Div([
        html.H2("📊 Hasil Asesmen Kualitas Data"),
        dcc.Graph(figure=fig_summary),
        html.H3("🧾 Cuplikan Data"),
        table,
        html.P("⚡ File berhasil diproses secara offline.")
    ])

# === Jalankan offline ===
if __name__ == "__main__":
    # Render layout Dash menjadi HTML statis
    html_output = app.index()
    with open("dashboard_aset_pembangkit_offline.html", "w", encoding="utf-8") as f:
        f.write(html_output)
    print("✅ File dashboard offline berhasil dibuat: dashboard_aset_pembangkit_offline.html")
    print("➡️  Silakan buka file tersebut langsung di browser.")
