import pandas as pd
import streamlit as st
import plotly.express as px
from pathlib import Path
from decimal import Decimal, ROUND_DOWN, InvalidOperation

st.set_page_config(
    page_title="Dashboard Kertas Kerja Non Petikemas 2026",
    page_icon="",
    layout="wide",
    initial_sidebar_state="expanded"
)

# =========================
# FUNGSI FORMAT
# =========================
def format_produksi(nilai):
    if pd.isna(nilai):
        return "0.000"

    try:
        angka = Decimal(str(nilai))
        angka = angka.quantize(Decimal("0.001"), rounding=ROUND_DOWN)
        return f"{angka:,.3f}"
    except (InvalidOperation, ValueError):
        return "0.000"


def format_integer(nilai):
    if pd.isna(nilai):
        return "0"

    return f"{int(nilai):,}"


def batas_axis(nilai_series, faktor=1.30):
    nilai_max = pd.to_numeric(nilai_series, errors="coerce").max()

    if pd.isna(nilai_max) or nilai_max <= 0:
        return 1

    return float(nilai_max) * faktor


def rapikan_grafik_horizontal(fig, data_plot, tinggi_min=600):
    fig.update_traces(
        textposition="outside",
        cliponaxis=False,
        texttemplate="%{customdata[0]}"
    )

    fig.update_layout(
        height=max(tinggi_min, len(data_plot) * 40),
        title_x=0,
        xaxis=dict(
            tickformat=",.3f",
            automargin=True,
            range=[0, batas_axis(data_plot["JUMLAH PRODUKSI"])]
        ),
        yaxis=dict(
            categoryorder="total ascending",
            automargin=True
        ),
        margin=dict(l=20, r=280, t=90, b=50),
        uniformtext_minsize=9,
        uniformtext_mode="show"
    )

    return fig


def rapikan_grafik_vertikal(fig, data_plot, tinggi_min=540):
    fig.update_traces(
        textposition="outside",
        cliponaxis=False,
        texttemplate="%{customdata[0]}"
    )

    fig.update_layout(
        height=max(tinggi_min, len(data_plot) * 45),
        title_x=0,
        xaxis=dict(
            automargin=True,
            tickangle=-20
        ),
        yaxis=dict(
            tickformat=",.3f",
            automargin=True,
            range=[0, batas_axis(data_plot["JUMLAH PRODUKSI"], faktor=1.20)]
        ),
        margin=dict(l=20, r=80, t=100, b=80),
        uniformtext_minsize=9,
        uniformtext_mode="show"
    )

    return fig


# =========================
# STYLE DASHBOARD
# =========================
st.markdown("""
<style>
    .block-container {
        padding-top: 2rem;
        padding-left: 2.5rem;
        padding-right: 2.5rem;
        padding-bottom: 2rem;
    }

    section[data-testid="stSidebar"] {
        background-color: #eef3f8;
    }

    .main-title {
        font-size: 42px;
        font-weight: 800;
        color: #1f2937;
        margin-bottom: 8px;
    }

    .subtitle {
        font-size: 16px;
        color: #4b5563;
        line-height: 1.7;
        margin-bottom: 24px;
    }

    .section-title {
        font-size: 26px;
        font-weight: 750;
        color: #1f2937;
        margin-top: 18px;
        margin-bottom: 12px;
    }

    div[data-testid="stMetric"] {
        background-color: #ffffff;
        padding: 18px;
        border-radius: 14px;
        box-shadow: 0 4px 16px rgba(0,0,0,0.06);
    }

    div[data-testid="stMetricValue"] {
        font-size: 28px !important;
        line-height: 1.2 !important;
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }

    div[data-testid="stMetricValue"] > div {
        white-space: normal !important;
        overflow: visible !important;
        text-overflow: clip !important;
    }

    .info-box {
        background-color: #eff6ff;
        padding: 16px 20px;
        border-radius: 12px;
        border-left: 5px solid #2563eb;
        color: #1e3a8a;
        line-height: 1.7;
    }
</style>
""", unsafe_allow_html=True)

# =========================
# HEADER
# =========================
st.markdown(
    '<div class="main-title">Dashboard Kertas Kerja Non Petikemas 2026</div>',
    unsafe_allow_html=True
)


# =========================
# AKSES DATA
# =========================
EXCEL_FILE = "kertas_kerja_non_pk_2026.xlsx"
SHEET_NAME = "DATA DETAIL"

excel_path = Path(__file__).parent / EXCEL_FILE

if not excel_path.exists():
    st.error(f"File Excel tidak ditemukan: {excel_path}")
    st.write("Pastikan file Excel berada satu folder dengan file dashboard.py.")
    st.stop()

# =========================
# LOAD DATA
# =========================
@st.cache_data(ttl=10)
def load_data(file_path, sheet_name, last_modified):
    df = pd.read_excel(
        file_path,
        sheet_name=sheet_name
    )

    df.columns = (
        df.columns
        .astype(str)
        .str.strip()
        .str.upper()
    )

    return df


last_modified = excel_path.stat().st_mtime
df = load_data(excel_path, SHEET_NAME, last_modified)

# =========================
# KOLOM UTAMA YANG DIPAKAI
# =========================
kolom_wajib = [
    "NOMOR PPK",
    "NAMA KAPAL",
    "NAMA BARANG",
    "KEMASAN BARANG",
    "DERMAGA",
    "JUMLAH PRODUKSI",
    "SATUAN",
    "TANGGAL APPV"
]

kolom_opsional = [
    "AGENT NAME",
    "NAMA TERTAGIH",
    "NAMA PBM",
    "SIFAT BARANG",
    "JENIS_BM",
    "LN/DN",
    "DISTRIBUSI BARANG",
    "POL",
    "POD",
    "TERMINAL",
    "NO PRANOTA",
    "PBM",
    "TARIF",
    "TAGIHAN",
    "NAMA JASA",
    "COA ARUS",
    "COA PROD"
]

kolom_tidak_ada = [kolom for kolom in kolom_wajib if kolom not in df.columns]

if len(kolom_tidak_ada) > 0:
    st.error("Ada kolom wajib yang belum ditemukan:")
    st.write(kolom_tidak_ada)
    st.write("Cek lagi nama kolom di Excel. Kemungkinan ada perbedaan nama atau spasi tersembunyi.")
    st.stop()

kolom_dipakai = kolom_wajib + [kolom for kolom in kolom_opsional if kolom in df.columns]
df = df[kolom_dipakai].copy()

# =========================
# CLEANING DATA
# =========================
df = df.dropna(how="all")

kolom_teks = [
    "NAMA KAPAL",
    "NAMA BARANG",
    "KEMASAN BARANG",
    "DERMAGA",
    "SATUAN"
]

for kolom in kolom_opsional:
    if kolom in df.columns and kolom not in ["TARIF", "TAGIHAN"]:
        kolom_teks.append(kolom)

for kolom in kolom_teks:
    if kolom in df.columns:
        df[kolom] = df[kolom].astype(str).str.strip().str.upper()

df["JUMLAH PRODUKSI"] = pd.to_numeric(df["JUMLAH PRODUKSI"], errors="coerce")

if "TARIF" in df.columns:
    df["TARIF"] = pd.to_numeric(df["TARIF"], errors="coerce")

if "TAGIHAN" in df.columns:
    df["TAGIHAN"] = pd.to_numeric(df["TAGIHAN"], errors="coerce")

df = df.dropna(
    subset=[
        "NAMA BARANG",
        "KEMASAN BARANG",
        "DERMAGA",
        "JUMLAH PRODUKSI",
        "SATUAN"
    ]
)

df = df[df["NAMA BARANG"] != "NAN"]
df = df[df["KEMASAN BARANG"] != "NAN"]
df = df[df["DERMAGA"] != "NAN"]
df = df[df["SATUAN"] != "NAN"]

# =========================
# KONVERSI TANGGAL APPV
# =========================
if pd.api.types.is_datetime64_any_dtype(df["TANGGAL APPV"]):
    df["TANGGAL APPV DATE"] = pd.to_datetime(df["TANGGAL APPV"], errors="coerce")
else:
    tanggal_numeric = pd.to_numeric(df["TANGGAL APPV"], errors="coerce")

    tanggal_dari_angka = pd.to_datetime(
        tanggal_numeric,
        origin="1899-12-30",
        unit="D",
        errors="coerce"
    )

    tanggal_dari_teks = pd.to_datetime(
        df["TANGGAL APPV"].where(tanggal_numeric.isna()),
        errors="coerce",
        dayfirst=True
    )

    df["TANGGAL APPV DATE"] = tanggal_dari_teks.fillna(tanggal_dari_angka)

df = df.dropna(subset=["TANGGAL APPV DATE"])

df["TAHUN"] = df["TANGGAL APPV DATE"].dt.year
df["BULAN"] = df["TANGGAL APPV DATE"].dt.month
df["PERIODE"] = df["TANGGAL APPV DATE"].dt.strftime("%Y-%m")

# =========================
# SIDEBAR FILTER
# =========================
st.sidebar.header("Filter Data")

if st.sidebar.button("Refresh Data Excel"):
    st.cache_data.clear()
    st.rerun()

daftar_periode = sorted(df["PERIODE"].dropna().unique())
daftar_kapal = sorted(df["NAMA KAPAL"].dropna().unique())
daftar_kemasan = sorted(df["KEMASAN BARANG"].dropna().unique())
daftar_dermaga = sorted(df["DERMAGA"].dropna().unique())
daftar_satuan = sorted(df["SATUAN"].dropna().unique())
daftar_komoditi = sorted(df["NAMA BARANG"].dropna().unique())

periode_pilih = st.sidebar.multiselect(
    "Pilih Periode",
    options=daftar_periode,
    default=daftar_periode
)

satuan_pilih = st.sidebar.selectbox(
    "Pilih Satuan Analisis",
    options=daftar_satuan
)

kemasan_dipilih = st.sidebar.multiselect(
    "Pilih Kemasan Barang",
    options=daftar_kemasan,
    default=daftar_kemasan
)

dermaga_pilih = st.sidebar.multiselect(
    "Pilih Dermaga",
    options=daftar_dermaga,
    default=daftar_dermaga
)

kapal_pilih = st.sidebar.multiselect(
    "Pilih Nama Kapal",
    options=daftar_kapal,
    default=daftar_kapal
)

komoditi_pilih = st.sidebar.multiselect(
    "Pilih Komoditi",
    options=daftar_komoditi,
    default=daftar_komoditi
)

main_df = df[
    (df["PERIODE"].isin(periode_pilih)) &
    (df["SATUAN"] == satuan_pilih) &
    (df["KEMASAN BARANG"].isin(kemasan_dipilih)) &
    (df["DERMAGA"].isin(dermaga_pilih)) &
    (df["NAMA KAPAL"].isin(kapal_pilih)) &
    (df["NAMA BARANG"].isin(komoditi_pilih))
].copy()

if main_df.empty:
    st.warning("Tidak ada data sesuai filter yang dipilih.")
    st.stop()

# =========================
# RINGKASAN DATA
# =========================
total_produksi = main_df["JUMLAH PRODUKSI"].sum()
jumlah_komoditi = main_df["NAMA BARANG"].nunique()
jumlah_kapal = main_df["NAMA KAPAL"].nunique()
jumlah_kemasan = main_df["KEMASAN BARANG"].nunique()
jumlah_dermaga = main_df["DERMAGA"].nunique()

jumlah_rincian_produksi = (
    main_df
    .groupby(["PERIODE", "KEMASAN BARANG", "NAMA BARANG"])
    .size()
    .reset_index()
    .shape[0]
)

jumlah_data = len(main_df)

# Metric dibuat 2 baris agar angka panjang tidak kepotong
col1, col2, col3 = st.columns(3)

with col1:
    st.metric(f"Total Produksi ({satuan_pilih})", format_produksi(total_produksi))

with col2:
    st.metric("Jumlah Komoditi", format_integer(jumlah_komoditi))

with col3:
    st.metric("Jumlah Kapal", format_integer(jumlah_kapal))

col4, col5, col6 = st.columns(3)

with col4:
    st.metric("Kemasan Barang", format_integer(jumlah_kemasan))

with col5:
    st.metric("Jumlah Dermaga", format_integer(jumlah_dermaga))

with col6:
    st.metric("Jumlah Data", format_integer(jumlah_data))


st.divider()

# =========================
# TAB DASHBOARD
# =========================
tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "Overview",
        "Komoditi",
        "Kemasan Barang",
        "Kapal & Lokasi",
        "Data"
    ]
)

# =========================
# TAB 1: OVERVIEW
# =========================
with tab1:
    st.markdown(
        '<div class="section-title">Overview Kertas Kerja Non Petikemas</div>',
        unsafe_allow_html=True
    )

    col_a, col_b = st.columns(2)

    with col_a:
        produksi_per_kemasan = (
            main_df
            .groupby("KEMASAN BARANG", as_index=False)["JUMLAH PRODUKSI"]
            .sum()
            .sort_values("JUMLAH PRODUKSI", ascending=False)
        )

        produksi_per_kemasan["LABEL PRODUKSI"] = produksi_per_kemasan["JUMLAH PRODUKSI"].apply(format_produksi)

        fig_kemasan_overview = px.bar(
            produksi_per_kemasan,
            x="KEMASAN BARANG",
            y="JUMLAH PRODUKSI",
            text="LABEL PRODUKSI",
            custom_data=["LABEL PRODUKSI"],
            title=f"Produksi berdasarkan Kemasan Barang Tertinggi ({satuan_pilih})",
            template="plotly_white"
        )

        fig_kemasan_overview.update_traces(
            hovertemplate=(
                "<b>Kemasan Barang:</b> %{x}<br>"
                f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
                "%{customdata[0]}<extra></extra>"
            )
        )

        fig_kemasan_overview = rapikan_grafik_vertikal(
            fig_kemasan_overview,
            produksi_per_kemasan,
            tinggi_min=540
        )

        fig_kemasan_overview.update_layout(
            xaxis_title="Kemasan Barang",
            yaxis_title=f"Jumlah Produksi ({satuan_pilih})"
        )

        st.plotly_chart(
            fig_kemasan_overview,
            use_container_width=True,
            key="chart_overview_kemasan_barang"
        )

    with col_b:
        komoditi_overview = (
            main_df
            .groupby("NAMA BARANG", as_index=False)["JUMLAH PRODUKSI"]
            .sum()
            .sort_values("JUMLAH PRODUKSI", ascending=False)
        )

        komoditi_overview["LABEL PRODUKSI"] = komoditi_overview["JUMLAH PRODUKSI"].apply(format_produksi)

        fig_komoditi_overview = px.bar(
            komoditi_overview,
            x="JUMLAH PRODUKSI",
            y="NAMA BARANG",
            orientation="h",
            text="LABEL PRODUKSI",
            custom_data=["LABEL PRODUKSI"],
            title=f"Komoditi berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
            template="plotly_white"
        )

        fig_komoditi_overview.update_traces(
            hovertemplate=(
                "<b>Komoditi:</b> %{y}<br>"
                f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
                "%{customdata[0]}<extra></extra>"
            )
        )

        fig_komoditi_overview = rapikan_grafik_horizontal(
            fig_komoditi_overview,
            komoditi_overview,
            tinggi_min=540
        )

        fig_komoditi_overview.update_layout(
            xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
            yaxis_title="Komoditi"
        )

        st.plotly_chart(
            fig_komoditi_overview,
            use_container_width=True,
            key="chart_overview_komoditi"
        )
# =========================
# TAB 2: KOMODITI
# =========================
with tab2:
    st.markdown(
        f'<div class="section-title">Komoditi berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})</div>',
        unsafe_allow_html=True
    )

    komoditi_urut = (
        main_df
        .groupby("NAMA BARANG", as_index=False)["JUMLAH PRODUKSI"]
        .sum()
        .sort_values("JUMLAH PRODUKSI", ascending=False)
    )

    komoditi_urut["LABEL PRODUKSI"] = komoditi_urut["JUMLAH PRODUKSI"].apply(format_produksi)

    fig_komoditi = px.bar(
        komoditi_urut,
        x="JUMLAH PRODUKSI",
        y="NAMA BARANG",
        orientation="h",
        text="LABEL PRODUKSI",
        custom_data=["LABEL PRODUKSI"],
        title=f"Komoditi berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
        template="plotly_white"
    )

    fig_komoditi.update_traces(
        hovertemplate=(
            "<b>Komoditi:</b> %{y}<br>"
            f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
            "%{customdata[0]}<extra></extra>"
        )
    )

    fig_komoditi = rapikan_grafik_horizontal(
        fig_komoditi,
        komoditi_urut,
        tinggi_min=650
    )

    fig_komoditi.update_layout(
        xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
        yaxis_title="Komoditi"
    )

    st.plotly_chart(
        fig_komoditi,
        use_container_width=True,
        key="chart_komoditi"
    )

    komoditi_tampil = komoditi_urut[["NAMA BARANG", "JUMLAH PRODUKSI"]].copy()
    komoditi_tampil["JUMLAH PRODUKSI"] = komoditi_tampil["JUMLAH PRODUKSI"].apply(format_produksi)

    komoditi_tampil = komoditi_tampil.rename(columns={
        "NAMA BARANG": "KOMODITI",
        "JUMLAH PRODUKSI": f"JUMLAH PRODUKSI ({satuan_pilih})"
    })

    st.dataframe(komoditi_tampil, use_container_width=True)

    if not komoditi_urut.empty:
        komoditi_tertinggi = komoditi_urut.iloc[0]["NAMA BARANG"]
        produksi_tertinggi = komoditi_urut.iloc[0]["JUMLAH PRODUKSI"]


# =========================
# TAB 3: KEMASAN BARANG
# =========================
with tab3:
    st.markdown(
        f'<div class="section-title">Analisis berdasarkan Kemasan Barang ({satuan_pilih})</div>',
        unsafe_allow_html=True
    )

    produksi_kemasan = (
        main_df
        .groupby("KEMASAN BARANG", as_index=False)["JUMLAH PRODUKSI"]
        .sum()
        .sort_values("JUMLAH PRODUKSI", ascending=False)
    )

    produksi_kemasan["LABEL PRODUKSI"] = produksi_kemasan["JUMLAH PRODUKSI"].apply(format_produksi)

    fig_kemasan = px.bar(
        produksi_kemasan,
        x="KEMASAN BARANG",
        y="JUMLAH PRODUKSI",
        text="LABEL PRODUKSI",
        custom_data=["LABEL PRODUKSI"],
        title=f"Produksi berdasarkan Kemasan Barang Tertinggi ({satuan_pilih})",
        template="plotly_white"
    )

    fig_kemasan.update_traces(
        hovertemplate=(
            "<b>Kemasan Barang:</b> %{x}<br>"
            f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
            "%{customdata[0]}<extra></extra>"
        )
    )

    fig_kemasan = rapikan_grafik_vertikal(
        fig_kemasan,
        produksi_kemasan,
        tinggi_min=560
    )

    fig_kemasan.update_layout(
        xaxis_title="Kemasan Barang",
        yaxis_title=f"Jumlah Produksi ({satuan_pilih})"
    )

    st.plotly_chart(
        fig_kemasan,
        use_container_width=True,
        key="chart_kemasan_barang"
    )

    st.divider()

    kemasan_tersedia = sorted(main_df["KEMASAN BARANG"].dropna().unique())

    kemasan_dipilih_detail = st.selectbox(
        "Pilih Kemasan Barang untuk melihat komoditi",
        options=kemasan_tersedia,
        key="selectbox_kemasan_barang_detail"
    )

    komoditi_per_kemasan = (
        main_df[main_df["KEMASAN BARANG"] == kemasan_dipilih_detail]
        .groupby("NAMA BARANG", as_index=False)["JUMLAH PRODUKSI"]
        .sum()
        .sort_values("JUMLAH PRODUKSI", ascending=False)
    )

    komoditi_per_kemasan["LABEL PRODUKSI"] = komoditi_per_kemasan["JUMLAH PRODUKSI"].apply(format_produksi)

    fig_komoditi_kemasan = px.bar(
        komoditi_per_kemasan,
        x="JUMLAH PRODUKSI",
        y="NAMA BARANG",
        orientation="h",
        text="LABEL PRODUKSI",
        custom_data=["LABEL PRODUKSI"],
        title=f"Komoditi untuk {kemasan_dipilih_detail} berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
        template="plotly_white"
    )

    fig_komoditi_kemasan.update_traces(
        hovertemplate=(
            "<b>Komoditi:</b> %{y}<br>"
            f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
            "%{customdata[0]}<extra></extra>"
        )
    )

    fig_komoditi_kemasan = rapikan_grafik_horizontal(
        fig_komoditi_kemasan,
        komoditi_per_kemasan,
        tinggi_min=650
    )

    fig_komoditi_kemasan.update_layout(
        xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
        yaxis_title="Komoditi"
    )

    st.plotly_chart(
        fig_komoditi_kemasan,
        use_container_width=True,
        key="chart_komoditi_per_kemasan_barang"
    )

    komoditi_per_kemasan_tampil = komoditi_per_kemasan[["NAMA BARANG", "JUMLAH PRODUKSI"]].copy()
    komoditi_per_kemasan_tampil["JUMLAH PRODUKSI"] = komoditi_per_kemasan_tampil["JUMLAH PRODUKSI"].apply(format_produksi)

    komoditi_per_kemasan_tampil = komoditi_per_kemasan_tampil.rename(columns={
        "NAMA BARANG": "KOMODITI",
        "JUMLAH PRODUKSI": f"JUMLAH PRODUKSI ({satuan_pilih})"
    })

    st.dataframe(komoditi_per_kemasan_tampil, use_container_width=True)

# =========================
# TAB 4: KAPAL & LOKASI
# =========================
with tab4:
    st.markdown(
        f'<div class="section-title">Analisis Kapal, Terminal, Dermaga, dan Tren Bulanan ({satuan_pilih})</div>',
        unsafe_allow_html=True
    )

    col_kapal, col_terminal = st.columns(2)

    with col_kapal:
        kapal_urut = (
            main_df
            .groupby("NAMA KAPAL", as_index=False)["JUMLAH PRODUKSI"]
            .sum()
            .sort_values("JUMLAH PRODUKSI", ascending=False)
        )

        kapal_urut["LABEL PRODUKSI"] = kapal_urut["JUMLAH PRODUKSI"].apply(format_produksi)

        fig_kapal = px.bar(
            kapal_urut,
            x="JUMLAH PRODUKSI",
            y="NAMA KAPAL",
            orientation="h",
            text="LABEL PRODUKSI",
            custom_data=["LABEL PRODUKSI"],
            title=f"Kapal berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
            template="plotly_white"
        )

        fig_kapal.update_traces(
            hovertemplate=(
                "<b>Nama Kapal:</b> %{y}<br>"
                f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
                "%{customdata[0]}<extra></extra>"
            )
        )

        fig_kapal = rapikan_grafik_horizontal(
            fig_kapal,
            kapal_urut,
            tinggi_min=650
        )

        fig_kapal.update_layout(
            xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
            yaxis_title="Nama Kapal"
        )

        st.plotly_chart(
            fig_kapal,
            use_container_width=True,
            key="chart_kapal"
        )

    with col_terminal:
        if "TERMINAL" in main_df.columns:
            terminal_df = main_df[main_df["TERMINAL"] != "NAN"].copy()

            terminal_urut = (
                terminal_df
                .groupby("TERMINAL", as_index=False)["JUMLAH PRODUKSI"]
                .sum()
                .sort_values("JUMLAH PRODUKSI", ascending=False)
            )

            if not terminal_urut.empty:
                terminal_urut["LABEL PRODUKSI"] = terminal_urut["JUMLAH PRODUKSI"].apply(format_produksi)

                fig_terminal = px.bar(
                    terminal_urut,
                    x="JUMLAH PRODUKSI",
                    y="TERMINAL",
                    orientation="h",
                    text="LABEL PRODUKSI",
                    custom_data=["LABEL PRODUKSI"],
                    title=f"Terminal berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
                    template="plotly_white"
                )

                fig_terminal.update_traces(
                    hovertemplate=(
                        "<b>Terminal:</b> %{y}<br>"
                        f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
                        "%{customdata[0]}<extra></extra>"
                    )
                )

                fig_terminal = rapikan_grafik_horizontal(
                    fig_terminal,
                    terminal_urut,
                    tinggi_min=650
                )

                fig_terminal.update_layout(
                    xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
                    yaxis_title="Terminal"
                )

                st.plotly_chart(
                    fig_terminal,
                    use_container_width=True,
                    key="chart_terminal"
                )

            else:
                st.info("Data TERMINAL tidak tersedia/valid pada filter yang dipilih.")
        else:
            st.info("Kolom TERMINAL tidak tersedia pada data.")

    st.divider()

    st.markdown(
        f'<div class="section-title">Analisis Dermaga berdasarkan Jumlah Produksi ({satuan_pilih})</div>',
        unsafe_allow_html=True
    )

    dermaga_urut = (
        main_df
        .groupby("DERMAGA", as_index=False)["JUMLAH PRODUKSI"]
        .sum()
        .sort_values("JUMLAH PRODUKSI", ascending=False)
    )

    dermaga_urut["LABEL PRODUKSI"] = dermaga_urut["JUMLAH PRODUKSI"].apply(format_produksi)

    fig_dermaga = px.bar(
        dermaga_urut,
        x="JUMLAH PRODUKSI",
        y="DERMAGA",
        orientation="h",
        text="LABEL PRODUKSI",
        custom_data=["LABEL PRODUKSI"],
        title=f"Dermaga berdasarkan Jumlah Produksi Tertinggi ({satuan_pilih})",
        template="plotly_white"
    )

    fig_dermaga.update_traces(
        hovertemplate=(
            "<b>Dermaga:</b> %{y}<br>"
            f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
            "%{customdata[0]}<extra></extra>"
        )
    )

    fig_dermaga = rapikan_grafik_horizontal(
        fig_dermaga,
        dermaga_urut,
        tinggi_min=650
    )

    fig_dermaga.update_layout(
        xaxis_title=f"Jumlah Produksi ({satuan_pilih})",
        yaxis_title="Dermaga"
    )

    st.plotly_chart(
        fig_dermaga,
        use_container_width=True,
        key="chart_dermaga"
    )

    dermaga_tampil = dermaga_urut.copy()
    dermaga_tampil["JUMLAH PRODUKSI"] = dermaga_tampil["JUMLAH PRODUKSI"].apply(format_produksi)

    dermaga_tampil = dermaga_tampil.rename(columns={
        "JUMLAH PRODUKSI": f"JUMLAH PRODUKSI ({satuan_pilih})"
    })

    st.dataframe(dermaga_tampil, use_container_width=True)

    st.divider()

    tren_bulanan = (
        main_df
        .groupby("PERIODE", as_index=False)["JUMLAH PRODUKSI"]
        .sum()
        .sort_values("PERIODE")
    )

    tren_bulanan["LABEL PRODUKSI"] = tren_bulanan["JUMLAH PRODUKSI"].apply(format_produksi)

    fig_tren = px.line(
        tren_bulanan,
        x="PERIODE",
        y="JUMLAH PRODUKSI",
        markers=True,
        text="LABEL PRODUKSI",
        custom_data=["LABEL PRODUKSI"],
        title=f"Tren Jumlah Produksi Bulanan ({satuan_pilih})",
        template="plotly_white"
    )

    fig_tren.update_traces(
        textposition="top center",
        cliponaxis=False,
        texttemplate="%{customdata[0]}",
        hovertemplate=(
            "<b>Periode:</b> %{x}<br>"
            f"<b>Jumlah Produksi ({satuan_pilih}):</b> "
            "%{customdata[0]}<extra></extra>"
        )
    )

    fig_tren.update_layout(
        height=560,
        title_x=0,
        xaxis_title="Periode",
        yaxis_title=f"Jumlah Produksi ({satuan_pilih})",
        xaxis=dict(automargin=True),
        yaxis=dict(
            tickformat=",.3f",
            automargin=True,
            range=[0, batas_axis(tren_bulanan["JUMLAH PRODUKSI"], faktor=1.20)]
        ),
        margin=dict(l=20, r=80, t=100, b=60),
        uniformtext_minsize=9,
        uniformtext_mode="show"
    )

    st.plotly_chart(
        fig_tren,
        use_container_width=True,
        key="chart_tren_bulanan"
    )

    tren_bulanan_tampil = tren_bulanan[["PERIODE", "JUMLAH PRODUKSI"]].copy()
    tren_bulanan_tampil["JUMLAH PRODUKSI"] = tren_bulanan_tampil["JUMLAH PRODUKSI"].apply(format_produksi)

    st.dataframe(
        tren_bulanan_tampil.rename(columns={
            "JUMLAH PRODUKSI": f"JUMLAH PRODUKSI ({satuan_pilih})"
        }),
        use_container_width=True
    )

# =========================
# TAB 5: DATA
# =========================
with tab5:
    st.markdown(
        '<div class="section-title">Data Setelah Cleaning dan Filter</div>',
        unsafe_allow_html=True
    )

    data_tampil = main_df.rename(columns={
        "NAMA BARANG": "KOMODITI",
        "JUMLAH PRODUKSI": f"JUMLAH PRODUKSI ({satuan_pilih})"
    }).copy()

    kolom_produksi_tampil = f"JUMLAH PRODUKSI ({satuan_pilih})"
    data_tampil[kolom_produksi_tampil] = data_tampil[kolom_produksi_tampil].apply(format_produksi)

    st.dataframe(data_tampil, use_container_width=True)

    with st.expander("Rincian Produksi berdasarkan Periode, Kemasan Barang, Dermaga, dan Komoditi"):
        rincian_produksi = (
            main_df
            .groupby(["PERIODE", "KEMASAN BARANG", "DERMAGA", "NAMA BARANG"], as_index=False)["JUMLAH PRODUKSI"]
            .sum()
            .sort_values(
                ["PERIODE", "KEMASAN BARANG", "DERMAGA", "JUMLAH PRODUKSI"],
                ascending=[True, True, True, False]
            )
        )

        rincian_produksi["JUMLAH PRODUKSI"] = rincian_produksi["JUMLAH PRODUKSI"].apply(format_produksi)

        rincian_produksi = rincian_produksi.rename(columns={
            "NAMA BARANG": "KOMODITI",
            "JUMLAH PRODUKSI": f"TOTAL JUMLAH PRODUKSI ({satuan_pilih})"
        })

        st.dataframe(rincian_produksi, use_container_width=True)

    with st.expander("Cek Konversi Tanggal APPV"):
        st.dataframe(
            main_df[
                [
                    "TANGGAL APPV",
                    "TANGGAL APPV DATE",
                    "TAHUN",
                    "BULAN",
                    "PERIODE"
                ]
            ].head(50),
            use_container_width=True
        )

    with st.expander("Ringkasan Dermaga"):
        dermaga_count = (
            main_df
            .groupby("DERMAGA", as_index=False)
            .agg(
                JUMLAH_BARIS=("DERMAGA", "count"),
                TOTAL_PRODUKSI=("JUMLAH PRODUKSI", "sum")
            )
            .sort_values("TOTAL_PRODUKSI", ascending=False)
        )

        dermaga_count["TOTAL_PRODUKSI"] = dermaga_count["TOTAL_PRODUKSI"].apply(format_produksi)

        dermaga_count = dermaga_count.rename(columns={
            "TOTAL_PRODUKSI": f"TOTAL JUMLAH PRODUKSI ({satuan_pilih})"
        })

        st.dataframe(dermaga_count, use_container_width=True)

    with st.expander("Ringkasan Kemasan Barang"):
        kemasan_count = (
            main_df
            .groupby("KEMASAN BARANG", as_index=False)
            .agg(
                JUMLAH_BARIS=("KEMASAN BARANG", "count"),
                TOTAL_PRODUKSI=("JUMLAH PRODUKSI", "sum")
            )
            .sort_values("TOTAL_PRODUKSI", ascending=False)
        )

        kemasan_count["TOTAL_PRODUKSI"] = kemasan_count["TOTAL_PRODUKSI"].apply(format_produksi)

        kemasan_count = kemasan_count.rename(columns={
            "TOTAL_PRODUKSI": f"TOTAL JUMLAH PRODUKSI ({satuan_pilih})"
        })

        st.dataframe(kemasan_count, use_container_width=True)

    with st.expander("Ringkasan Komoditi"):
        komoditi_count = (
            main_df
            .groupby("NAMA BARANG", as_index=False)
            .agg(
                JUMLAH_BARIS=("NAMA BARANG", "count"),
                TOTAL_PRODUKSI=("JUMLAH PRODUKSI", "sum")
            )
            .sort_values("TOTAL_PRODUKSI", ascending=False)
        )

        komoditi_count["TOTAL_PRODUKSI"] = komoditi_count["TOTAL_PRODUKSI"].apply(format_produksi)

        komoditi_count = komoditi_count.rename(columns={
            "NAMA BARANG": "KOMODITI",
            "TOTAL_PRODUKSI": f"TOTAL JUMLAH PRODUKSI ({satuan_pilih})"
        })

        st.dataframe(komoditi_count, use_container_width=True)

    with st.expander("Daftar Kolom"):
        st.write(list(main_df.columns))

