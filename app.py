"""UMKMind: Smart Market Basket Analysis untuk Rekomendasi Bundling Produk UMKM."""

from __future__ import annotations

import html
import re
import textwrap
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# -----------------------------------------------------------------------------
# 1. Konfigurasi Halaman & Gaya CSS Dark Mode (Deep Ocean Coastal)
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="UMKMind - Smart Market Basket Analysis",
    page_icon="🛍️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output_umkmmind"
EXCEL_PATH = OUTPUT_DIR / "hasil_umkmmind.xlsx"

NAV_PAGES: list[tuple[str, str]] = [
    ("Ringkasan Eksekutif", "📊"),
    ("Eksplorasi Apriori", "🔗"),
    ("Simulator Bundling", "🛒"),
    ("Pola Musiman & Strategi", "📅"),
    ("Asisten Chatbot", "🤖"),
]

# Daftar PNG tervalidasi non-clustering/non-RFM (strictly academic filter)
ALLOWED_GALLERY_PNGS: list[tuple[str, str, str]] = [
    (
        "01_top_produk.png",
        "Top 10 Produk Terlaris (Pendapatan & Popularitas)",
        "REGENCY CAKESTAND 3 TIER memimpin dari sisi pendapatan, sedangkan WHITE HANGING HEART T-LIGHT HOLDER dan JUMBO BAG RED RETROSPOT mendominasi frekuensi transaksi.",
    ),
    (
        "02_tren_bulanan.png",
        "Tren Penjualan Bulanan (Des 2010 – 9 Des 2011)",
        "Penjualan memuncak pada kuartal akhir (Sep–Nov). Catatan: Desember 2011 hanya memuat transaksi hingga tanggal 9 Desember 2011.",
    ),
    (
        "03_heatmap_hari_jam.png",
        "Pola Waktu Belanja Pelanggan (Hari × Jam)",
        "Aktivitas keranjang belanja paling padat terjadi pada hari kerja (Selasa–Kamis) pukul 10:00–14:00, memuncak sekitar pukul 12:00 siang.",
    ),
    (
        "04_top_negara.png",
        "Top 10 Wilayah Negara berdasarkan Pendapatan",
        "United Kingdom mendominasi (~90,3% transaksi), diikuti pasar ekspor potensial seperti Netherlands, EIRE, Germany, dan France.",
    ),
    (
        "05_rules_scatter.png",
        "Peta Sebaran Association Rules (Support vs Confidence)",
        "Sebaran seluruh aturan Apriori; titik berwarna lebih terang dan berukuran besar menunjukkan pasangan produk dengan kekuatan asosiasi (Lift) tertinggi.",
    ),
    (
        "06_jaringan_produk.png",
        "Jaringan Keterkaitan Produk (Top 25 Lift Tertinggi)",
        "Klaster asosiasi produk sekeluarga terlihat sangat kuat, seperti seri Herb Marker, Regency Tea Plate, Wooden Christmas, dan Jam Jar.",
    ),
    (
        "08_heatmap_produk_bulan.png",
        "Heatmap Musiman Produk Terlaris per Bulan",
        "Indeks musiman (> 1,0) memperlihatkan produk dengan lonjakan permintaan khas pada bulan tertentu untuk persiapan stok lebih awal.",
    ),
    (
        "10_bundling_terbaik.png",
        "Top 10 Kombinasi Paket Bundling Terbaik",
        "Peringkat pasangan produk berdasarkan skor gabungan Lift, Support, dan Confidence untuk prioritas paket bundling UMKM.",
    ),
]

FORBIDDEN_TERMS = (
    "segmen",
    "rfm",
    "k-means",
    "kmeans",
    "cluster",
    "klasifikasi",
    "vip / loyal",
    "pasif (lama tidak beli)",
    "aktif baru / reguler",
    "potensial (naik kelas)",
    "pelanggan terbaik",
    "pelanggan pasif",
)

MONTH_ORDER = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]
DAY_ORDER = ["Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Minggu"]
TIME_ORDER = ["Pagi (<12)", "Siang (12-14)", "Sore (15-17)", "Malam (>=18)"]


def render_html(markup: str) -> None:
    """Safely render multiline HTML without Markdown code-block indentation issues."""
    cleaned = "\n".join(line.strip() for line in textwrap.dedent(markup).splitlines() if line.strip())
    st.markdown(cleaned, unsafe_allow_html=True)


def inject_custom_css() -> None:
    """Inject Deep Ocean Coastal Dark Mode CSS, Top Navbar styling, and Plus Jakarta Sans."""
    css = """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    /* Hide Streamlit default chrome & sidebar completely */
    #MainMenu {visibility: hidden !important;}
    footer {visibility: hidden !important;}
    header[data-testid="stHeader"] {display: none !important;}
    section[data-testid="stSidebar"] {display: none !important;}
    div[data-testid="stSidebarCollapsedControl"] {display: none !important;}

    /* Base dark ocean canvas & Plus Jakarta Sans typography */
    html, body, .stApp {
        background: radial-gradient(circle at 15% 0%, #0B2545 0%, #061121 48%, #040B17 100%) !important;
        color: #F0F9FF !important;
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }
    .stApp p, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp label,
    .stApp input, .stApp textarea, .stApp button, .stApp select {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
    }
    .block-container {
        padding-top: 1.15rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 1380px !important;
    }

    /* Top Glassmorphic Shell & Ocean Header Banner */
    .top-ocean-banner {
        background: linear-gradient(135deg, #082F49 0%, #0369A1 60%, #0891B2 100%);
        border-radius: 16px;
        padding: 1.35rem 1.75rem;
        border: 1px solid rgba(56, 189, 248, 0.30);
        box-shadow: 0 12px 32px rgba(2, 132, 199, 0.22);
        margin-bottom: 0.9rem;
        position: relative;
        overflow: hidden;
    }
    .top-ocean-row {
        display: flex;
        flex-wrap: wrap;
        justify-content: space-between;
        align-items: center;
        gap: 1rem;
    }
    .brand-cluster {
        display: flex;
        align-items: center;
        gap: 1rem;
    }
    .brand-logo {
        width: 50px;
        height: 50px;
        border-radius: 14px;
        background: rgba(255, 255, 255, 0.14);
        backdrop-filter: blur(8px);
        border: 1px solid rgba(255, 255, 255, 0.25);
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 1.55rem;
        flex-shrink: 0;
    }
    .hero-title {
        font-size: 1.52rem;
        font-weight: 800;
        color: #FFFFFF;
        margin: 0 0 0.2rem 0;
        line-height: 1.25;
        letter-spacing: -0.01em;
    }
    .hero-subtitle {
        font-size: 0.90rem;
        color: #E0F2FE;
        margin: 0;
        line-height: 1.45;
    }
    .status-pill {
        display: inline-flex;
        align-items: center;
        gap: 0.45rem;
        background: rgba(6, 17, 33, 0.55);
        backdrop-filter: blur(10px);
        border: 1px solid rgba(56, 189, 248, 0.35);
        color: #7DD3FC;
        padding: 0.42rem 0.9rem;
        border-radius: 999px;
        font-size: 0.78rem;
        font-weight: 700;
        white-space: nowrap;
    }
    .status-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #22D3EE;
        box-shadow: 0 0 8px #22D3EE;
        display: inline-block;
    }

    /* Glassmorphic Top Pill Navbar Container */
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.navbar-marker) {
        background: rgba(15, 33, 56, 0.85) !important;
        backdrop-filter: blur(12px) !important;
        -webkit-backdrop-filter: blur(12px) !important;
        border: 1px solid rgba(56, 189, 248, 0.22) !important;
        border-radius: 16px !important;
        padding: 0.55rem 0.7rem !important;
        margin-bottom: 1.15rem !important;
        box-shadow: 0 8px 24px rgba(2, 12, 27, 0.45) !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.navbar-marker) button[kind="primary"] {
        background: linear-gradient(135deg, #0284C7 0%, #06B6D4 100%) !important;
        border: 1px solid rgba(125, 211, 252, 0.55) !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        border-radius: 11px !important;
        box-shadow: 0 4px 16px rgba(6, 182, 212, 0.35) !important;
        min-height: 2.65rem !important;
        transition: all 0.2s ease !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.navbar-marker) button[kind="secondary"] {
        background: transparent !important;
        border: 1px solid transparent !important;
        color: #94A3B8 !important;
        font-weight: 600 !important;
        border-radius: 11px !important;
        min-height: 2.65rem !important;
        transition: all 0.2s ease !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.navbar-marker) button[kind="secondary"]:hover {
        background: rgba(56, 189, 248, 0.12) !important;
        border-color: rgba(56, 189, 248, 0.28) !important;
        color: #F0F9FF !important;
    }

    /* Dark Elevated Bento & Chart Containers */
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.ocean-card-marker) {
        background: #0F2138 !important;
        border: 1px solid rgba(56, 189, 248, 0.20) !important;
        border-radius: 16px !important;
        padding: 1rem 1.15rem !important;
        box-shadow: 0 6px 20px rgba(2, 12, 27, 0.35) !important;
        margin-bottom: 0.85rem !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.filter-card-marker) {
        background: linear-gradient(180deg, rgba(15, 33, 56, 0.95) 0%, rgba(14, 30, 52, 0.95) 100%) !important;
        border: 1px solid rgba(56, 189, 248, 0.25) !important;
        border-radius: 16px !important;
        padding: 0.95rem 1.25rem !important;
        box-shadow: 0 6px 22px rgba(2, 12, 27, 0.40) !important;
        margin-bottom: 1.2rem !important;
    }
    .filter-header {
        font-size: 0.82rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        color: #38BDF8;
        margin-bottom: 0.35rem;
    }

    /* KPI Cards with Hover Glow */
    .kpi-card {
        background: linear-gradient(180deg, #0F2138 0%, #0E1E34 100%);
        border: 1px solid rgba(56, 189, 248, 0.20);
        border-radius: 16px;
        padding: 1.2rem 1.3rem;
        box-shadow: 0 6px 18px rgba(2, 12, 27, 0.35);
        transition: transform 0.2s ease, border-color 0.2s ease, box-shadow 0.2s ease;
        height: 100%;
    }
    .kpi-card:hover {
        transform: translateY(-4px);
        border-color: #38BDF8;
        box-shadow: 0 8px 24px rgba(14, 165, 233, 0.18);
    }
    .kpi-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 0.65rem;
    }
    .kpi-icon-badge {
        width: 40px;
        height: 40px;
        border-radius: 12px;
        background: rgba(56, 189, 248, 0.15);
        border: 1px solid rgba(56, 189, 248, 0.28);
        display: flex;
        align-items: center;
        justify-content: center;
        font-size: 1.15rem;
    }
    .kpi-icon-badge.gold {
        background: rgba(251, 191, 36, 0.14);
        border-color: rgba(251, 191, 36, 0.32);
    }
    .kpi-label {
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #94A3B8;
    }
    .kpi-value {
        font-size: 1.95rem;
        font-weight: 800;
        color: #F0F9FF;
        line-height: 1.15;
        margin-bottom: 0.3rem;
    }
    .kpi-sub {
        font-size: 0.82rem;
        color: #94A3B8;
    }

    /* Section Headings */
    .section-heading {
        font-size: 1.12rem;
        font-weight: 700;
        color: #F0F9FF;
        margin: 1.15rem 0 0.65rem 0;
        padding-bottom: 0.45rem;
        border-bottom: 1px solid rgba(56, 189, 248, 0.20);
        display: flex;
        align-items: center;
        gap: 0.5rem;
    }

    /* Bundling & Simulator Cards */
    .bundle-card {
        background: linear-gradient(180deg, #132944 0%, #0E1E34 100%);
        border: 1px solid rgba(56, 189, 248, 0.22);
        border-radius: 16px;
        padding: 1.25rem 1.35rem;
        box-shadow: 0 6px 20px rgba(2, 12, 27, 0.35);
        margin-bottom: 0.85rem;
        transition: transform 0.2s ease, border-color 0.2s ease;
        height: 100%;
    }
    .bundle-card:hover {
        transform: translateY(-3px);
        border-color: #38BDF8;
    }
    .gold-badge {
        display: inline-flex;
        align-items: center;
        gap: 0.35rem;
        background: rgba(251, 191, 36, 0.16);
        border: 1px solid rgba(251, 191, 36, 0.42);
        color: #FBBF24;
        font-size: 0.74rem;
        font-weight: 700;
        padding: 0.22rem 0.7rem;
        border-radius: 999px;
        margin-bottom: 0.6rem;
    }
    .ocean-badge {
        display: inline-flex;
        align-items: center;
        gap: 0.35rem;
        background: rgba(56, 189, 248, 0.15);
        border: 1px solid rgba(56, 189, 248, 0.35);
        color: #38BDF8;
        font-size: 0.74rem;
        font-weight: 700;
        padding: 0.22rem 0.7rem;
        border-radius: 999px;
        margin-bottom: 0.6rem;
    }
    .lift-glow-pill {
        display: inline-block;
        background: rgba(34, 211, 238, 0.16);
        border: 1px solid rgba(34, 211, 238, 0.50);
        color: #22D3EE;
        box-shadow: 0 0 12px rgba(34, 211, 238, 0.20);
        font-size: 0.78rem;
        font-weight: 700;
        padding: 0.22rem 0.65rem;
        border-radius: 999px;
    }
    .lift-glow-pill.gold {
        background: rgba(251, 191, 36, 0.16);
        border-color: rgba(251, 191, 36, 0.55);
        color: #FBBF24;
        box-shadow: 0 0 12px rgba(251, 191, 36, 0.22);
    }
    .bundle-title {
        font-size: 1.02rem;
        font-weight: 700;
        color: #F0F9FF;
        margin-bottom: 0.65rem;
        line-height: 1.45;
    }
    .bundle-metrics {
        display: flex;
        flex-wrap: wrap;
        gap: 0.45rem;
        margin-bottom: 0.75rem;
        align-items: center;
    }
    .metric-pill {
        background: rgba(6, 17, 33, 0.65);
        color: #CBD5E1;
        border: 1px solid rgba(148, 163, 184, 0.24);
        border-radius: 8px;
        padding: 0.22rem 0.6rem;
        font-size: 0.79rem;
        font-weight: 600;
    }
    .conf-bar-wrap {
        margin: 0.55rem 0 0.8rem 0;
    }
    .conf-bar-header {
        display: flex;
        justify-content: space-between;
        font-size: 0.80rem;
        color: #94A3B8;
        margin-bottom: 0.3rem;
        font-weight: 600;
    }
    .conf-bar-header span strong {
        color: #38BDF8;
    }
    .conf-bar-track {
        width: 100%;
        height: 9px;
        background: rgba(6, 17, 33, 0.75);
        border-radius: 999px;
        overflow: hidden;
        border: 1px solid rgba(56, 189, 248, 0.18);
    }
    .conf-bar-fill {
        height: 100%;
        border-radius: 999px;
        background: linear-gradient(90deg, #0284C7 0%, #38BDF8 55%, #22D3EE 100%);
        box-shadow: 0 0 10px rgba(34, 211, 238, 0.45);
    }
    .promo-tip-box {
        background: rgba(14, 165, 233, 0.12);
        border: 1px solid rgba(56, 189, 248, 0.26);
        border-radius: 12px;
        padding: 0.7rem 0.9rem;
        font-size: 0.86rem;
        color: #E2E8F0;
        line-height: 1.5;
    }

    /* Gallery PNG Frame & Dark Insight Caption */
    div[data-testid="stImage"] {
        background: #F8FAFC !important;
        padding: 10px !important;
        border-radius: 12px !important;
        border: 1px solid rgba(56, 189, 248, 0.25) !important;
        box-shadow: 0 4px 14px rgba(0, 0, 0, 0.25) !important;
    }
    div[data-testid="stImage"] img {
        border-radius: 8px !important;
    }
    .gallery-title {
        font-size: 0.96rem;
        font-weight: 700;
        color: #F0F9FF;
        margin-bottom: 0.55rem;
    }
    .gallery-insight {
        background: rgba(6, 17, 33, 0.72);
        border: 1px solid rgba(56, 189, 248, 0.18);
        border-radius: 10px;
        padding: 0.7rem 0.9rem;
        margin-top: 0.65rem;
        font-size: 0.84rem;
        color: #CBD5E1;
        line-height: 1.5;
    }

    /* Strategy Cards */
    .strategy-card {
        background: linear-gradient(180deg, #132944 0%, #0E1E34 100%);
        border: 1px solid rgba(56, 189, 248, 0.20);
        border-radius: 14px;
        padding: 1.05rem 1.2rem;
        box-shadow: 0 4px 14px rgba(2, 12, 27, 0.30);
        margin-bottom: 0.8rem;
    }
    .strategy-cat {
        display: inline-block;
        background: rgba(34, 211, 238, 0.14);
        color: #22D3EE;
        border: 1px solid rgba(34, 211, 238, 0.32);
        font-size: 0.74rem;
        font-weight: 700;
        padding: 0.18rem 0.65rem;
        border-radius: 999px;
        margin-bottom: 0.5rem;
    }
    .strategy-body {
        color: #E2E8F0;
        font-size: 0.91rem;
        line-height: 1.55;
    }

    /* Quick Prompt Chip Buttons in Chatbot */
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.quick-prompts-marker) button {
        border: 1px solid rgba(56, 189, 248, 0.40) !important;
        background: rgba(14, 165, 233, 0.12) !important;
        color: #E0F2FE !important;
        border-radius: 999px !important;
        font-size: 0.80rem !important;
        font-weight: 600 !important;
        padding: 0.4rem 0.8rem !important;
        transition: all 0.18s ease !important;
    }
    div[data-testid="stVerticalBlockBorderWrapper"]:has(.quick-prompts-marker) button:hover {
        background: rgba(56, 189, 248, 0.24) !important;
        border-color: #38BDF8 !important;
        transform: translateY(-2px) !important;
    }

    /* Chat Message Bubbles */
    div[data-testid="stChatMessage"] {
        background: #0F2138 !important;
        border: 1px solid rgba(56, 189, 248, 0.20) !important;
        border-radius: 14px !important;
        padding: 0.9rem 1.1rem !important;
        margin-bottom: 0.65rem !important;
    }

    /* Footer Disclaimer Box */
    .footer-box {
        background: rgba(15, 33, 56, 0.82);
        border: 1px solid rgba(56, 189, 248, 0.22);
        border-left: 4px solid #38BDF8;
        border-radius: 14px;
        padding: 1rem 1.25rem;
        margin-top: 2rem;
        color: #CBD5E1;
        font-size: 0.86rem;
        line-height: 1.55;
    }
    .footer-box strong {
        color: #38BDF8;
    }
    </style>
    """
    render_html(css)


# -----------------------------------------------------------------------------
# 2. Pembersihan Data & Pemisahan Ketat Akademik
# -----------------------------------------------------------------------------
def clean_mlxtend_str(value: Any) -> str:
    """Clean mlxtend frozenset string formatting into readable product names."""
    if pd.isna(value):
        return ""
    text = str(value).strip()
    match = re.match(r"^frozenset\(\{(.*)\}\)$", text)
    if match:
        inner = match.group(1).strip()
        items = [re.sub(r"^['\"]|['\"]$", "", part.strip()) for part in inner.split(",") if part.strip()]
        return " + ".join(items)
    text = re.sub(r"frozenset\((.*?)\)", r"\1", text)
    return text.strip()


def contains_forbidden_term(text: Any) -> bool:
    """Return True if text relates to customer segmentation, RFM, or clustering."""
    if pd.isna(text):
        return False
    lowered = str(text).lower()
    return any(term in lowered for term in FORBIDDEN_TERMS)


def split_itemset(text: str) -> list[str]:
    """Split a '+'-joined itemset string into trimmed individual product names."""
    return [part.strip() for part in str(text).split(" + ") if part.strip()]


@st.cache_data(show_spinner="Memuat data hasil pemodelan UMKMind...")
def load_umkmind_data(excel_path_str: str) -> dict[str, pd.DataFrame]:
    """Load only non-segmentation/non-RFM sheets from hasil_umkmmind.xlsx."""
    xl = pd.ExcelFile(excel_path_str, engine="openpyxl")
    valid_sheets = {
        "Produk_Terlaris",
        "Frequent_Itemsets",
        "Association_Rules",
        "Afinitas_Waktu_Tempat_Orang",
        "Rules_per_Konteks",
        "Rekomendasi_Bundling",
        "Rekomendasi",
    }
    data: dict[str, pd.DataFrame] = {}
    for sheet in valid_sheets:
        if sheet in xl.sheet_names:
            df = xl.parse(sheet)
            unnamed_cols = [c for c in df.columns if str(c).startswith("Unnamed:")]
            if unnamed_cols:
                df = df.drop(columns=unnamed_cols)
            data[sheet] = df

    if "Produk_Terlaris" in data:
        df_pt = data["Produk_Terlaris"].copy()
        df_pt["Produk"] = df_pt["Produk"].apply(clean_mlxtend_str)
        data["Produk_Terlaris"] = df_pt

    if "Frequent_Itemsets" in data:
        df_fi = data["Frequent_Itemsets"].copy()
        df_fi["itemset"] = df_fi["itemset"].apply(clean_mlxtend_str)
        data["Frequent_Itemsets"] = df_fi

    if "Association_Rules" in data:
        df_ar = data["Association_Rules"].copy()
        df_ar["antecedent"] = df_ar["antecedent"].apply(clean_mlxtend_str)
        df_ar["consequent"] = df_ar["consequent"].apply(clean_mlxtend_str)
        df_ar["support_pct"] = df_ar["support"] * 100.0
        df_ar["confidence_pct"] = df_ar["confidence"] * 100.0
        df_ar["rule_label"] = df_ar["antecedent"] + " → " + df_ar["consequent"]
        data["Association_Rules"] = df_ar

    if "Rekomendasi_Bundling" in data:
        df_rb = data["Rekomendasi_Bundling"].copy()
        df_rb["antecedent"] = df_rb["antecedent"].apply(clean_mlxtend_str)
        df_rb["consequent"] = df_rb["consequent"].apply(clean_mlxtend_str)
        df_rb["confidence_pct"] = df_rb["confidence"] * 100.0
        df_rb["support_pct"] = df_rb["support"] * 100.0
        data["Rekomendasi_Bundling"] = df_rb.sort_values("skor_bundling", ascending=False).reset_index(drop=True)

    if "Afinitas_Waktu_Tempat_Orang" in data:
        df_af = data["Afinitas_Waktu_Tempat_Orang"].copy()
        df_af["Produk"] = df_af["Produk"].apply(clean_mlxtend_str)
        allowed_dims = {"Bulan", "Hari", "Waktu", "Musim", "Negara"}
        mask_dim = df_af["Dimensi"].isin(allowed_dims)
        mask_clean = ~(
            df_af["Dimensi"].apply(contains_forbidden_term)
            | df_af["Grup"].apply(contains_forbidden_term)
        )
        data["Afinitas_Waktu_Tempat_Orang"] = df_af[mask_dim & mask_clean].reset_index(drop=True)

    if "Rules_per_Konteks" in data:
        df_rk = data["Rules_per_Konteks"].copy()
        df_rk["antecedent"] = df_rk["antecedent"].apply(clean_mlxtend_str)
        df_rk["consequent"] = df_rk["consequent"].apply(clean_mlxtend_str)
        allowed_ctx = {"Musim", "Negara", "TipeHari", "Waktu"}
        mask_ctx = df_rk["Konteks"].isin(allowed_ctx)
        mask_clean = ~(
            df_rk["Konteks"].apply(contains_forbidden_term)
            | df_rk["Grup"].apply(contains_forbidden_term)
        )
        data["Rules_per_Konteks"] = df_rk[mask_ctx & mask_clean].reset_index(drop=True)

    if "Rekomendasi" in data:
        df_rec = data["Rekomendasi"].copy()
        mask_non_orang = ~df_rec["Kategori"].astype(str).str.strip().str.lower().str.startswith("orang:")
        mask_clean = ~(
            df_rec["Kategori"].apply(contains_forbidden_term)
            | df_rec["Rekomendasi"].apply(contains_forbidden_term)
        )
        data["Rekomendasi"] = df_rec[mask_non_orang & mask_clean].reset_index(drop=True)

    return data


# -----------------------------------------------------------------------------
# 3. Helper Komponen UI, Filter Bar, Grafik Plotly Dark Mode & Simulator
# -----------------------------------------------------------------------------
def style_dark_plotly(fig: go.Figure, height: int = 400) -> go.Figure:
    """Apply consistent Deep Ocean Coastal Dark Mode styling to Plotly figures."""
    fig.update_layout(
        template="plotly_dark",
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Plus Jakarta Sans, sans-serif", color="#E2E8F0", size=12),
        title_font=dict(family="Plus Jakarta Sans, sans-serif", color="#F0F9FF", size=15),
        hoverlabel=dict(
            bgcolor="#0B192E",
            bordercolor="#38BDF8",
            font=dict(family="Plus Jakarta Sans, sans-serif", color="#F0F9FF", size=12),
        ),
        margin=dict(l=18, r=18, t=50, b=20),
    )
    fig.update_xaxes(
        showgrid=True,
        gridcolor="rgba(148, 163, 184, 0.15)",
        zerolinecolor="rgba(148, 163, 184, 0.2)",
        tickfont=dict(color="#CBD5E1"),
        title_font=dict(color="#94A3B8"),
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor="rgba(148, 163, 184, 0.15)",
        zerolinecolor="rgba(148, 163, 184, 0.2)",
        tickfont=dict(color="#CBD5E1"),
        title_font=dict(color="#94A3B8"),
    )
    return fig


def render_kpi_card(label: str, value: str, subtitle: str, icon: str, gold: bool = False) -> None:
    """Render a glowing dark-ocean KPI card."""
    badge_cls = "kpi-icon-badge gold" if gold else "kpi-icon-badge"
    render_html(
        f"""
        <div class="kpi-card">
            <div class="kpi-top">
                <span class="kpi-label">{html.escape(label)}</span>
                <span class="{badge_cls}">{icon}</span>
            </div>
            <div class="kpi-value">{html.escape(value)}</div>
            <div class="kpi-sub">{html.escape(subtitle)}</div>
        </div>
        """
    )


def render_horizontal_filter_bar(df_rules: pd.DataFrame, key_prefix: str) -> pd.DataFrame:
    """Render horizontal dark glass filter bar replacing the old sidebar."""
    with st.container(border=True):
        render_html('<div class="filter-card-marker"></div>')
        render_html(
            '<div class="filter-header">🎛️ Filter Global Apriori &amp; Ekspor Aturan Asosiasi</div>'
        )
        c1, c2, c3, c4 = st.columns([1.0, 1.0, 1.0, 0.95])

        with c1:
            sup_val = st.slider(
                "Min. Support",
                min_value=0.010,
                max_value=0.045,
                value=float(st.session_state.min_sup),
                step=0.001,
                format="%.3f",
                key=f"{key_prefix}_sup",
                help="Proporsi transaksi yang memuat kombinasi produk secara bersamaan.",
            )
            st.session_state.min_sup = sup_val

        with c2:
            conf_val = st.slider(
                "Min. Confidence",
                min_value=0.30,
                max_value=0.95,
                value=float(st.session_state.min_conf),
                step=0.05,
                format="%.2f",
                key=f"{key_prefix}_conf",
                help="Peluang bersyarat produk B ikut dibeli ketika produk A dibeli.",
            )
            st.session_state.min_conf = conf_val

        with c3:
            lift_val = st.slider(
                "Min. Lift",
                min_value=2.0,
                max_value=50.0,
                value=float(st.session_state.min_lift),
                step=0.5,
                format="%.1f",
                key=f"{key_prefix}_lift",
                help="Kekuatan asosiasi dibanding pembelian acak (Lift > 1 = asosiasi positif).",
            )
            st.session_state.min_lift = lift_val

        filtered = df_rules[
            (df_rules["support"] >= st.session_state.min_sup)
            & (df_rules["confidence"] >= st.session_state.min_conf)
            & (df_rules["lift"] >= st.session_state.min_lift)
        ].copy()

        with c4:
            st.caption(f"Aturan Aktif: **{len(filtered):,}** / {len(df_rules):,}")
            export_cols = [
                "antecedent",
                "consequent",
                "n_transaksi",
                "support",
                "confidence",
                "lift",
                "leverage",
                "conviction",
            ]
            csv_bytes = filtered[export_cols].to_csv(index=False).encode("utf-8")
            st.download_button(
                label="📥 Unduh Rules (CSV)",
                data=csv_bytes,
                file_name="umkmind_association_rules_terfilter.csv",
                mime="text/csv",
                key=f"{key_prefix}_dl",
                width="stretch",
            )

    return filtered


def build_product_catalog(df_rules: pd.DataFrame, df_bundling: pd.DataFrame) -> list[str]:
    """Build sorted unique individual product names appearing in association rules."""
    counts: dict[str, int] = {}
    for col in ("antecedent", "consequent"):
        for val in df_rules[col]:
            for item in split_itemset(val):
                counts[item] = counts.get(item, 0) + 1
    for col in ("antecedent", "consequent"):
        if col in df_bundling.columns:
            for val in df_bundling[col]:
                for item in split_itemset(val):
                    counts[item] = counts.get(item, 0) + 5
    return [item for item, _ in sorted(counts.items(), key=lambda x: (-x[1], x[0]))]


def find_bundling_matches(
    selected_items: list[str],
    df_rules: pd.DataFrame,
    df_bundling: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Find direct and companion association rules for selected cart items."""
    selected_set = set(selected_items)
    price_lookup: dict[tuple[str, str], dict[str, float]] = {}
    for _, row in df_bundling.iterrows():
        price_lookup[(row["antecedent"], row["consequent"])] = {
            "harga_A": float(row["harga_A"]),
            "harga_B": float(row["harga_B"]),
            "harga_bundle_normal": float(row["harga_bundle_normal"]),
        }

    direct_rows = []
    companion_rows = []

    for _, row in df_rules.iterrows():
        ante_items = set(split_itemset(row["antecedent"]))
        cons_items = set(split_itemset(row["consequent"]))

        if cons_items.issubset(selected_set):
            continue

        row_dict = row.to_dict()
        prices = price_lookup.get((row["antecedent"], row["consequent"]))
        if prices:
            row_dict.update(prices)

        if ante_items.issubset(selected_set):
            row_dict["match_type"] = "Kecocokan Langsung Keranjang"
            direct_rows.append(row_dict)
        elif ante_items.intersection(selected_set):
            extra_needed = sorted(ante_items - selected_set)
            row_dict["match_type"] = f"Kombinasi bersama: {', '.join(extra_needed)}"
            companion_rows.append(row_dict)

    df_direct = pd.DataFrame(direct_rows)
    if not df_direct.empty:
        df_direct = df_direct.sort_values(["confidence", "lift"], ascending=[False, False]).reset_index(drop=True)

    df_companion = pd.DataFrame(companion_rows)
    if not df_companion.empty:
        df_companion = df_companion.sort_values(["lift", "confidence"], ascending=[False, False]).reset_index(drop=True)

    return df_direct, df_companion


def get_promo_action_html(confidence: float, lift: float, bundle_price: float | None = None) -> str:
    """Generate practical UMKM promo recommendation HTML text safely."""
    price_hint = ""
    if bundle_price is not None and bundle_price > 0:
        promo_price = bundle_price * 0.90
        price_hint = (
            f" Harga normal <strong>£{bundle_price:.2f}</strong> → "
            f"saran harga paket diskon 10%: <strong>£{promo_price:.2f}</strong>."
        )

    if lift >= 20 and confidence >= 0.70:
        return (
            "Satukan dalam <strong>Paket Bundling Hemat (diskon 5–10%)</strong> "
            "dan pajang berdampingan di rak utama/etalase depan." + price_hint
        )
    if confidence >= 0.50:
        return (
            "Terapkan <strong>Cross-Selling Kasir &amp; Checkout</strong>: "
            "tawarkan langsung produk pasangan sebagai pelengkap dengan potongan bundling." + price_hint
        )
    return (
        "Tempatkan di <strong>rak berdekatan</strong> atau buat label "
        "<em>'Sering Dibeli Bersama'</em> untuk mendorong pembelian impulsif." + price_hint
    )


def render_simulator_card(
    badge_text: str,
    title_html: str,
    conf_pct: float,
    lift_val: float,
    extra_pill: str,
    promo_html: str,
) -> None:
    """Render a modern Dark Ocean simulator recommendation card with cyan gradient confidence bar."""
    lift_cls = "lift-glow-pill gold" if lift_val >= 20 else "lift-glow-pill"
    clamped_conf = max(0.0, min(100.0, conf_pct))
    render_html(
        f"""
        <div class="bundle-card">
            <div class="bundle-metrics" style="justify-content: space-between; margin-bottom: 0.5rem;">
                <span class="ocean-badge">{html.escape(badge_text)}</span>
                <span class="{lift_cls}">⚡ Lift {lift_val:.2f}x</span>
            </div>
            <div class="bundle-title">{title_html}</div>
            <div class="bundle-metrics">
                <span class="metric-pill">{html.escape(extra_pill)}</span>
            </div>
            <div class="conf-bar-wrap">
                <div class="conf-bar-header">
                    <span>Peluang Dibeli Bersamaan (Confidence)</span>
                    <span><strong>{conf_pct:.1f}%</strong></span>
                </div>
                <div class="conf-bar-track">
                    <div class="conf-bar-fill" style="width: {clamped_conf:.1f}%;"></div>
                </div>
            </div>
            <div class="promo-tip-box">
                💡 <strong>Saran Aksi Promo:</strong> {promo_html}
            </div>
        </div>
        """
    )


# -----------------------------------------------------------------------------
# 4. Mesin Chatbot Lokal Berbasis Data Excel (100% Non-API & Non-Segmen)
# -----------------------------------------------------------------------------
def get_quick_prompts(data: dict[str, pd.DataFrame]) -> list[str]:
    """Generate 5 quick prompt questions using actual top products in the dataset."""
    df_pt = data["Produk_Terlaris"]
    df_ar = data["Association_Rules"]
    df_rb = data["Rekomendasi_Bundling"]

    prompts: list[str] = []
    candidates = [
        "WHITE HANGING HEART T-LIGHT HOLDER",
        "JUMBO BAG RED RETROSPOT",
        "REGENCY CAKESTAND 3 TIER",
    ]
    available_pt = set(df_pt["Produk"].head(20).tolist())
    available_ar_text = " | ".join(df_ar["antecedent"].tolist() + df_ar["consequent"].tolist())

    for prod in candidates:
        if prod in available_pt and prod in available_ar_text:
            prompts.append(f"Bundling {prod}?")
            if len(prompts) >= 2:
                break

    if not df_rb.empty:
        top_pair_item = df_rb.iloc[0]["antecedent"]
        prompts.append(f"Pasangan {top_pair_item}?")

    prompts.extend(
        [
            "Rules dengan Lift tertinggi?",
            "Tren bulanan & waktu ramai?",
        ]
    )
    return prompts[:5]


def answer_chatbot_query(query: str, data: dict[str, pd.DataFrame]) -> str:
    """Answer user questions strictly from loaded non-segmentation Excel DataFrames."""
    q = query.strip()
    q_low = q.lower()

    df_ar = data["Association_Rules"]
    df_rb = data["Rekomendasi_Bundling"]
    df_pt = data["Produk_Terlaris"]
    df_af = data["Afinitas_Waktu_Tempat_Orang"]
    df_rk = data["Rules_per_Konteks"]
    df_rec = data["Rekomendasi"]

    # Guardrail akademik: tolak pertanyaan segmentasi/RFM/clustering secara sopan
    if any(w in q_low for w in ("rfm", "segmen", "cluster", "kmeans", "k-means", "klasifikasi", "vip", "loyal")):
        return (
            "Maaf, asisten **UMKMind** difokuskan 100% pada **Exploratory Data Analysis (EDA)**, "
            "**Association Rule Mining (Apriori)**, **Rekomendasi Bundling**, serta **Pola Afinitas Waktu & Wilayah**. "
            "Topik segmentasi pelanggan/RFM/clustering berada di luar cakupan analisis dasbor ini.\n\n"
            "Silakan tanyakan seputar pasangan bundling produk, nilai Support/Confidence/Lift, produk terlaris, atau pola musiman & negara!"
        )

    catalog = build_product_catalog(df_ar, df_rb)
    top_pt_names = df_pt["Produk"].head(150).tolist()
    all_searchable_products = list(dict.fromkeys(catalog + top_pt_names))

    matched_product = None
    best_score = 0
    q_tokens = set(re.findall(r"[a-z0-9']+", q_low))
    stopwords = {
        "apa", "rekomendasi", "bundling", "untuk", "produk", "pasangan",
        "terbaik", "jika", "beli", "membeli", "bagaimana", "tentang", "dan", "yang", "di",
    }
    meaningful_q_tokens = q_tokens - stopwords

    for prod in all_searchable_products:
        prod_low = prod.lower()
        if prod_low in q_low:
            matched_product = prod
            best_score = 100
            break
        prod_tokens = set(re.findall(r"[a-z0-9']+", prod_low))
        overlap = len(meaningful_q_tokens & prod_tokens)
        if overlap >= 2 and overlap > best_score:
            best_score = overlap
            matched_product = prod

    if matched_product is not None:
        lines = [f"### 🛍️ Analisis Produk: **{matched_product}**"]
        pt_row = df_pt[df_pt["Produk"] == matched_product]
        if not pt_row.empty:
            r = pt_row.iloc[0]
            lines.append(
                f"- **Performa Penjualan:** Terjual **{int(r['Qty']):,} unit** di **{int(r['Transaksi']):,} transaksi** "
                f"(Total Pendapatan: **£{float(r['Pendapatan']):,.2f}**)."
            )

        df_direct, df_comp = find_bundling_matches([matched_product], df_ar, df_rb)
        if not df_direct.empty:
            lines.append("\n**Rekomendasi Pasangan Bundling Langsung (Apriori):**")
            for _, r in df_direct.head(4).iterrows():
                lines.append(
                    f"- **+{r['consequent']}** — Peluang dibeli bersamaan **{r['confidence']*100:.1f}%**, "
                    f"kekuatan asosiasi **Lift {r['lift']:.2f}x** (Support {r['support']*100:.2f}%, {int(r['n_transaksi'])} transaksi)."
                )
        elif not df_comp.empty:
            lines.append("\n**Kombinasi Keranjang yang Melibatkan Produk Ini:**")
            for _, r in df_comp.head(4).iterrows():
                other_items = [item for item in split_itemset(r["antecedent"]) if item != matched_product]
                companion_text = " + ".join(other_items) if other_items else r["antecedent"]
                lines.append(
                    f"- Jika dibeli bersama **{companion_text}** → tawarkan **{r['consequent']}** "
                    f"(Confidence **{r['confidence']*100:.1f}%**, Lift **{r['lift']:.2f}x**)."
                )
        else:
            rev = df_ar[df_ar["consequent"].apply(lambda x: matched_product in split_itemset(x))].sort_values(
                ["lift", "confidence"], ascending=False
            )
            if not rev.empty:
                lines.append("\n**Sering Menjadi Produk Rekomendasi Saat Pelanggan Membeli:**")
                for _, r in rev.head(3).iterrows():
                    lines.append(
                        f"- **{r['antecedent']}** → **{r['consequent']}** "
                        f"(Confidence **{r['confidence']*100:.1f}%**, Lift **{r['lift']:.2f}x**)."
                    )
            else:
                lines.append(
                    "\n- Produk ini merupakan item populer tunggal yang belum membentuk aturan Apriori di atas ambang minimum support (1%)."
                )

        af_prod = df_af[(df_af["Produk"] == matched_product) & (df_af["Afinitas"] > 1.2)].sort_values("Afinitas", ascending=False)
        if not af_prod.empty:
            top_af = af_prod.iloc[0]
            lines.append(
                f"\n**Pola Afinitas Khas:** Sangat menonjol pada **{top_af['Dimensi']} {top_af['Grup']}** "
                f"(indeks afinitas **{top_af['Afinitas']:.2f}x** rata-rata pasar)."
            )
        return "\n".join(lines)

    if any(w in q_low for w in ("lift", "confidence", "aturan", "rule", "bundling", "paket", "kombinasi", "pasangan")):
        top_lift = df_ar.sort_values("lift", ascending=False).head(5)
        top_bundle = df_rb.head(3)
        lines = ["### 🔗 Top Paket Bundling & Association Rules Terbaik"]
        lines.append("**Top 3 Paket Bundling Unggulan (Skor Bundling Tertinggi):**")
        for idx, r in top_bundle.iterrows():
            lines.append(
                f"{idx+1}. **{r['antecedent']} + {r['consequent']}** — "
                f"Confidence **{r['confidence']*100:.1f}%**, Lift **{r['lift']:.2f}x**, "
                f"Harga Normal £{r['harga_bundle_normal']:.2f} (Skor: {r['skor_bundling']:.3f})."
            )
        lines.append("\n**Top 5 Aturan Asosiasi dengan Nilai Lift Tertinggi:**")
        for _, r in top_lift.iterrows():
            lines.append(
                f"- `{r['antecedent']}` → `{r['consequent']}` | "
                f"Lift **{r['lift']:.2f}x**, Confidence **{r['confidence']*100:.1f}%**, Support {r['support']*100:.2f}%."
            )
        return "\n".join(lines)

    if any(w in q_low for w in ("terlaris", "populer", "top produk", "pendapatan", "omzet", "laku", "performa")):
        top_rev = df_pt.sort_values("Pendapatan", ascending=False).head(5)
        top_trx = df_pt.sort_values("Transaksi", ascending=False).head(5)
        lines = ["### 🏆 Ringkasan Produk Terpopuler & Penghasil Pendapatan"]
        lines.append("**Top 5 Berdasarkan Pendapatan (£):**")
        for _, r in top_rev.iterrows():
            lines.append(
                f"- **{r['Produk']}**: £{float(r['Pendapatan']):,.2f} ({int(r['Qty']):,} unit, {int(r['Transaksi']):,} transaksi)"
            )
        lines.append("\n**Top 5 Berdasarkan Frekuensi Transaksi:**")
        for _, r in top_trx.iterrows():
            lines.append(
                f"- **{r['Produk']}**: {int(r['Transaksi']):,} transaksi (£{float(r['Pendapatan']):,.2f})"
            )
        return "\n".join(lines)

    if any(w in q_low for w in ("tren", "bulan", "desember", "musim", "waktu", "hari", "jam", "negara", "wilayah", "uk", "united kingdom", "france", "eire", "germany", "ramai")):
        bulan_agg = df_af[df_af["Dimensi"] == "Bulan"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_month = bulan_agg.sort_values("Transaksi", ascending=False).iloc[0]
        hari_agg = df_af[df_af["Dimensi"] == "Hari"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_day = hari_agg.sort_values("Transaksi", ascending=False).iloc[0]
        waktu_agg = df_af[df_af["Dimensi"] == "Waktu"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_time = waktu_agg.sort_values("Transaksi", ascending=False).iloc[0]

        neg_af = df_af[(df_af["Dimensi"] == "Negara") & (df_af["Grup"] != "United Kingdom")].sort_values("Afinitas", ascending=False).head(3)
        musim_rules = df_rk[df_rk["Konteks"] == "Musim"].sort_values("lift", ascending=False).head(2)

        lines = [
            "### 📅 Ringkasan Pola Musiman, Waktu & Wilayah",
            f"- **Puncak Bulanan:** Bulan **{peak_month['Grup']}** mencatat aktivitas tertinggi ({int(peak_month['Transaksi']):,} transaksi pada top produk musiman).",
            "- **Catatan Desember 2011:** Penurunan angka di bulan Desember terjadi karena dataset hanya mencatat transaksi sampai **9 Desember 2011**, bukan penurunan performa penjualan.",
            f"- **Hari & Jam Puncak:** Hari **{peak_day['Grup']}** dan rentang waktu **{peak_time['Grup']}** (puncak sekitar pukul 12:00 siang).",
            "- **Wilayah/Negara:** United Kingdom mendominasi (~90,3% transaksi). Di pasar internasional non-UK, produk khas unggulan antara lain:",
        ]
        for _, r in neg_af.iterrows():
            lines.append(f"  - **{r['Grup']}**: `{r['Produk']}` (afinitas **{r['Afinitas']:.2f}x** rata-rata pasar)")
        if not musim_rules.empty:
            lines.append("- **Aturan Asosiasi Musim Liburan:**")
            for _, r in musim_rules.iterrows():
                lines.append(
                    f"  - [{r['Grup']}] `{r['antecedent']}` → `{r['consequent']}` (Lift **{r['lift']:.2f}x**, Conf **{r['confidence']*100:.1f}%**)"
                )
        return "\n".join(lines)

    if any(w in q_low for w in ("strategi", "aksi", "saran", "promo", "diskon", "umkm", "stok", "eksekusi")):
        lines = ["### 🎯 Strategi Aksi Praktis untuk Pemilik UMKM"]
        for _, r in df_rec.head(6).iterrows():
            lines.append(f"- **[{r['Kategori']}]** {r['Rekomendasi']}")
        return "\n".join(lines)

    return (
        "Halo! Saya **Asisten Analitik UMKMind** (berjalan 100% lokal dari data hasil pemodelan Excel). "
        "Anda dapat menanyakan hal-hal berikut:\n"
        "- **Rekomendasi bundling produk tertentu**, misal: *\"Bundling JUMBO BAG RED RETROSPOT?\"*\n"
        "- **Aturan Apriori tertinggi**, misal: *\"Rules dengan Lift tertinggi?\"*\n"
        "- **Produk terlaris & omzet**, misal: *\"Apa produk terpopuler berdasarkan pendapatan?\"*\n"
        "- **Pola waktu, musiman & negara**, misal: *\"Tren bulanan & waktu ramai?\"*\n"
        "- **Strategi bisnis UMKM**, misal: *\"Apa strategi aksi promo UMKM yang disarankan?\"*"
    )


# -----------------------------------------------------------------------------
# 5. Render Halaman per Menu Navigasi Atas
# -----------------------------------------------------------------------------
def render_page_ringkasan(data: dict[str, pd.DataFrame]) -> None:
    """Render Page 1: Ringkasan Eksekutif."""
    df_rules = data["Association_Rules"]
    df_bundling = data["Rekomendasi_Bundling"]

    filtered_rules = render_horizontal_filter_bar(df_rules, key_prefix="exec")

    total_active = len(filtered_rules)
    max_lift = f"{filtered_rules['lift'].max():.2f}x" if total_active > 0 else "—"
    avg_conf = f"{filtered_rules['confidence'].mean() * 100:.1f}%" if total_active > 0 else "—"
    total_bundles = len(df_bundling)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        render_kpi_card(
            "Association Rules Aktif",
            f"{total_active:,}",
            f"Dari {len(df_rules):,} total aturan Apriori",
            "🔗",
        )
    with c2:
        render_kpi_card(
            "Nilai Lift Tertinggi",
            max_lift,
            "Kekuatan asosiasi pasangan terkuat",
            "⚡",
            gold=True,
        )
    with c3:
        render_kpi_card(
            "Rata-rata Confidence",
            avg_conf,
            "Peluang pembelian produk pasangan",
            "🎯",
        )
    with c4:
        render_kpi_card(
            "Paket Bundling Unggulan",
            f"{total_bundles}",
            "Rekomendasi paket siap jual UMKM",
            "🎁",
            gold=True,
        )

    render_html('<div class="section-heading">🏆 Top 3 Rekomendasi Bundling Terbaik untuk UMKM</div>')
    top3 = df_bundling.head(3)
    b_cols = st.columns(3)
    for idx, (_, row) in enumerate(top3.iterrows()):
        normal_price = float(row["harga_bundle_normal"])
        promo_price = normal_price * 0.90
        conf_pct = float(row["confidence"]) * 100
        with b_cols[idx]:
            render_html(
                f"""
                <div class="bundle-card">
                    <div class="gold-badge">★ TOP BUNDLING #{idx + 1} • Skor {row['skor_bundling']:.3f}</div>
                    <div class="bundle-title">{html.escape(row['antecedent'])}<br/>+ {html.escape(row['consequent'])}</div>
                    <div class="bundle-metrics">
                        <span class="lift-glow-pill gold">Lift {row['lift']:.1f}x</span>
                        <span class="metric-pill">Support {row['support']*100:.2f}%</span>
                    </div>
                    <div class="conf-bar-wrap">
                        <div class="conf-bar-header">
                            <span>Confidence</span>
                            <span><strong>{conf_pct:.1f}%</strong></span>
                        </div>
                        <div class="conf-bar-track">
                            <div class="conf-bar-fill" style="width: {min(100.0, conf_pct):.1f}%;"></div>
                        </div>
                    </div>
                    <div class="promo-tip-box">
                        <strong>Nilai Paket:</strong> Harga normal £{normal_price:.2f} (£{row['harga_A']:.2f} + £{row['harga_B']:.2f})
                        → Saran bundling diskon 10%: <strong>£{promo_price:.2f}</strong>.
                    </div>
                </div>
                """
            )

    render_html('<div class="section-heading">🖼️ Galeri Visualisasi Analitik (EDA, Apriori &amp; Bundling)</div>')
    st.caption("Visualisasi hasil pemodelan EDA, Association Rules, Pola Musiman/Wilayah, dan Bundling dalam bingkai kontras tinggi.")

    valid_images = [
        (OUTPUT_DIR / fname, title, caption)
        for fname, title, caption in ALLOWED_GALLERY_PNGS
        if (OUTPUT_DIR / fname).exists()
    ]
    for i in range(0, len(valid_images), 2):
        cols = st.columns(2)
        for col_idx in range(2):
            if i + col_idx < len(valid_images):
                img_path, title, caption = valid_images[i + col_idx]
                with cols[col_idx]:
                    with st.container(border=True):
                        render_html('<div class="ocean-card-marker"></div>')
                        render_html(f'<div class="gallery-title">{html.escape(title)}</div>')
                        st.image(str(img_path), width="stretch")
                        render_html(f'<div class="gallery-insight">💡 {html.escape(caption)}</div>')


def render_page_apriori(data: dict[str, pd.DataFrame]) -> None:
    """Render Page 2: Eksplorasi Apriori."""
    df_rules = data["Association_Rules"]
    filtered_rules = render_horizontal_filter_bar(df_rules, key_prefix="apriori")

    render_html('<div class="section-heading">🔗 Eksplorasi Interaktif Association Rules (Algoritma Apriori)</div>')
    st.caption(
        f"Filter aktif: Support ≥ {st.session_state.min_sup:.3f} | "
        f"Confidence ≥ {st.session_state.min_conf:.2f} | "
        f"Lift ≥ {st.session_state.min_lift:.1f} "
        f"({len(filtered_rules):,} aturan ditemukan)"
    )

    if filtered_rules.empty:
        st.warning(
            "Tidak ada Association Rules yang memenuhi kombinasi filter saat ini. "
            "Silakan turunkan slider Min. Support, Min. Confidence, atau Min. Lift pada Filter Bar di atas."
        )
        return

    col_scatter, col_bar = st.columns([1.15, 1.0])

    with col_scatter:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            fig_scatter = px.scatter(
                filtered_rules,
                x="support",
                y="confidence",
                size="lift",
                color="lift",
                color_continuous_scale=[[0.0, "#0EA5E9"], [0.5, "#22D3EE"], [1.0, "#FBBF24"]],
                hover_name="rule_label",
                hover_data={
                    "antecedent": True,
                    "consequent": True,
                    "support": ":.4f",
                    "confidence": ":.2%",
                    "lift": ":.2f",
                    "n_transaksi": ":,",
                    "rule_label": False,
                },
                labels={
                    "support": "Support",
                    "confidence": "Confidence",
                    "lift": "Lift",
                    "n_transaksi": "Jumlah Transaksi",
                },
                title="Peta Support vs Confidence (Warna & Ukuran = Lift)",
            )
            style_dark_plotly(fig_scatter, height=440)
            fig_scatter.update_yaxes(tickformat=".0%")
            st.plotly_chart(fig_scatter, width="stretch")

    with col_bar:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            top10_lift = filtered_rules.sort_values("lift", ascending=False).head(10).iloc[::-1]
            fig_bar = px.bar(
                top10_lift,
                x="lift",
                y="rule_label",
                orientation="h",
                color="confidence_pct",
                color_continuous_scale=[[0.0, "#0369A1"], [0.5, "#38BDF8"], [1.0, "#22D3EE"]],
                hover_data={
                    "antecedent": True,
                    "consequent": True,
                    "support": ":.4f",
                    "confidence_pct": ":.1f",
                    "lift": ":.2f",
                    "rule_label": False,
                },
                labels={
                    "lift": "Nilai Lift (x)",
                    "rule_label": "Aturan Asosiasi",
                    "confidence_pct": "Confidence (%)",
                },
                title="Top 10 Association Rules berdasarkan Lift Tertinggi",
            )
            style_dark_plotly(fig_bar, height=440)
            fig_bar.update_yaxes(tickfont=dict(size=10, color="#E2E8F0"))
            st.plotly_chart(fig_bar, width="stretch")

    with st.container(border=True):
        render_html('<div class="ocean-card-marker"></div>')
        st.markdown("#### 📋 Tabel Interaktif Association Rules")
        search_rule = st.text_input(
            "Cari nama produk (antecedent atau consequent):",
            placeholder="Contoh: HERB MARKER, JUMBO BAG, REGENCY TEACUP...",
        )

        table_df = filtered_rules.copy()
        if search_rule.strip():
            kw = search_rule.strip()
            table_df = table_df[
                table_df["antecedent"].str.contains(kw, case=False, regex=False)
                | table_df["consequent"].str.contains(kw, case=False, regex=False)
            ]

        table_df = table_df.sort_values("lift", ascending=False).reset_index(drop=True)
        max_sup_val = max(float(table_df["support_pct"].max()) * 1.05, 5.0) if not table_df.empty else 5.0

        display_df = table_df[
            [
                "antecedent",
                "consequent",
                "n_transaksi",
                "support_pct",
                "confidence_pct",
                "lift",
                "leverage",
                "conviction",
            ]
        ]

        st.dataframe(
            display_df,
            width="stretch",
            height=430,
            hide_index=True,
            column_config={
                "antecedent": st.column_config.TextColumn("Produk Pemicu (Antecedent)", width="large"),
                "consequent": st.column_config.TextColumn("Produk Rekomendasi (Consequent)", width="large"),
                "n_transaksi": st.column_config.NumberColumn("Transaksi", format="%d"),
                "support_pct": st.column_config.ProgressColumn(
                    "Support (%)",
                    format="%.2f%%",
                    min_value=0.0,
                    max_value=max_sup_val,
                ),
                "confidence_pct": st.column_config.ProgressColumn(
                    "Confidence (%)",
                    format="%.1f%%",
                    min_value=0.0,
                    max_value=100.0,
                ),
                "lift": st.column_config.NumberColumn("Lift", format="%.2fx"),
                "leverage": st.column_config.NumberColumn("Leverage", format="%.4f"),
                "conviction": st.column_config.NumberColumn("Conviction", format="%.2f"),
            },
        )


def render_page_simulator(data: dict[str, pd.DataFrame]) -> None:
    """Render Page 3: Simulator Bundling & Cross-Selling."""
    df_rules = data["Association_Rules"]
    df_bundling = data["Rekomendasi_Bundling"]

    render_html('<div class="section-heading">🛒 Simulator Kasir &amp; Keranjang Bundling UMKM</div>')
    st.caption(
        "Pilih satu atau beberapa produk di keranjang pelanggan untuk mendapatkan rekomendasi pasangan bundling "
        "berbasis peluang Confidence dan kekuatan asosiasi Lift."
    )

    with st.container(border=True):
        render_html('<div class="ocean-card-marker"></div>')
        product_catalog = build_product_catalog(df_rules, df_bundling)
        default_product = ["JUMBO BAG RED RETROSPOT"] if "JUMBO BAG RED RETROSPOT" in product_catalog else product_catalog[:1]

        col_sel, col_chk = st.columns([2.4, 1.0])
        with col_sel:
            selected_cart = st.multiselect(
                "Cari & pilih produk yang dibeli pelanggan:",
                options=product_catalog,
                default=default_product,
                placeholder="Ketik nama produk, misal: HERB MARKER THYME, REGENCY TEACUP, WHITE HANGING HEART...",
            )
        with col_chk:
            st.markdown("<div style='height: 1.65rem;'></div>", unsafe_allow_html=True)
            use_global_filter = st.checkbox(
                f"Terapkan filter global (Sup≥{st.session_state.min_sup:.3f}, Conf≥{st.session_state.min_conf:.2f}, Lift≥{st.session_state.min_lift:.1f})",
                value=False,
            )

    if use_global_filter:
        source_rules = df_rules[
            (df_rules["support"] >= st.session_state.min_sup)
            & (df_rules["confidence"] >= st.session_state.min_conf)
            & (df_rules["lift"] >= st.session_state.min_lift)
        ]
    else:
        source_rules = df_rules

    if not selected_cart:
        st.info("Pilih minimal satu produk di atas untuk menyimulasikan rekomendasi cross-selling di kasir UMKM.")
        return

    df_direct, df_companion = find_bundling_matches(selected_cart, source_rules, df_bundling)

    if not df_direct.empty:
        st.success(f"Ditemukan **{len(df_direct)}** rekomendasi pasangan langsung untuk keranjang saat ini!")
        sim_cols = st.columns(2)
        for idx, row in df_direct.head(6).iterrows():
            conf_pct = float(row["confidence"]) * 100
            lift_val = float(row["lift"])
            bundle_price = row.get("harga_bundle_normal") if pd.notna(row.get("harga_bundle_normal")) else None
            promo_html = get_promo_action_html(float(row["confidence"]), lift_val, bundle_price)
            title_html = (
                f"Jika pelanggan membeli <strong>{html.escape(row['antecedent'])}</strong>, tawarkan bundling dengan "
                f"<span style='color:#38BDF8;'>{html.escape(row['consequent'])}</span>"
            )
            with sim_cols[idx % 2]:
                render_simulator_card(
                    badge_text=f"Cross-Selling #{idx + 1} • {row['match_type']}",
                    title_html=title_html,
                    conf_pct=conf_pct,
                    lift_val=lift_val,
                    extra_pill=f"Muncul di {int(row['n_transaksi']):,} transaksi • Support {row['support']*100:.2f}%",
                    promo_html=promo_html,
                )

    if not df_companion.empty:
        heading = (
            "🧩 Peluang Bundling Tambahan (Jika Digabung dengan Produk Lain)"
            if not df_direct.empty
            else "🧩 Rekomendasi Bundling Kombinasi Multi-Produk"
        )
        render_html(f'<div class="section-heading">{heading}</div>')
        if df_direct.empty:
            st.caption("Produk terpilih membentuk aturan sangat kuat ketika digabung dengan satu produk pemicu lainnya:")
        comp_cols = st.columns(2)
        for idx, row in df_companion.head(4).iterrows():
            conf_pct = float(row["confidence"]) * 100
            lift_val = float(row["lift"])
            promo_html = get_promo_action_html(float(row["confidence"]), lift_val, None)
            title_html = (
                f"Jika pelanggan membeli <strong>{html.escape(row['antecedent'])}</strong>, tawarkan bundling dengan "
                f"<span style='color:#22D3EE;'>{html.escape(row['consequent'])}</span>"
            )
            with comp_cols[idx % 2]:
                render_simulator_card(
                    badge_text=row["match_type"],
                    title_html=title_html,
                    conf_pct=conf_pct,
                    lift_val=lift_val,
                    extra_pill=f"Muncul di {int(row['n_transaksi']):,} transaksi • Support {row['support']*100:.2f}%",
                    promo_html=promo_html,
                )

    if df_direct.empty and df_companion.empty:
        rev_matches = source_rules[
            source_rules["consequent"].apply(lambda x: bool(set(split_itemset(x)) & set(selected_cart)))
        ].sort_values(["lift", "confidence"], ascending=False)
        if not rev_matches.empty:
            st.info("Produk terpilih sering menjadi **item pasangan yang direkomendasikan** ketika pelanggan membeli produk berikut:")
            rev_cols = st.columns(2)
            for idx, (_, row) in enumerate(rev_matches.head(4).iterrows()):
                conf_pct = float(row["confidence"]) * 100
                lift_val = float(row["lift"])
                title_html = (
                    f"Saat pelanggan membeli <strong>{html.escape(row['antecedent'])}</strong>, mereka juga mengambil "
                    f"<span style='color:#38BDF8;'>{html.escape(row['consequent'])}</span>"
                )
                with rev_cols[idx % 2]:
                    render_simulator_card(
                        badge_text=f"Asosiasi Terbalik #{idx + 1}",
                        title_html=title_html,
                        conf_pct=conf_pct,
                        lift_val=lift_val,
                        extra_pill=f"Muncul di {int(row['n_transaksi']):,} transaksi",
                        promo_html="Pajang kedua produk di zona rak berdekatan atau jadikan paket promo silang.",
                    )
        else:
            st.warning("Belum ditemukan aturan asosiasi untuk kombinasi produk tersebut pada filter aktif.")


def render_page_musiman_strategi(data: dict[str, pd.DataFrame]) -> None:
    """Render Page 4: Pola Musiman & Rekomendasi Strategi."""
    df_afinitas = data["Afinitas_Waktu_Tempat_Orang"]
    df_rekomendasi = data["Rekomendasi"]

    render_html('<div class="section-heading">📅 Analisis Pola Musiman, Waktu Operasional &amp; Wilayah</div>')
    st.caption("Visualisasi interaktif dari sheet Afinitas (dimensi Bulan, Hari, Waktu, Musim, Negara) tanpa data segmen/cluster.")

    df_bulan = df_afinitas[df_afinitas["Dimensi"] == "Bulan"].copy()
    bulan_summary = (
        df_bulan.groupby("Grup", as_index=False)
        .agg(Total_Transaksi=("Transaksi", "sum"), Rata_Afinitas=("Afinitas", "mean"))
    )
    bulan_summary["Grup"] = pd.Categorical(bulan_summary["Grup"], categories=MONTH_ORDER, ordered=True)
    bulan_summary = bulan_summary.sort_values("Grup")

    col_m1, col_m2 = st.columns([1.15, 1.0])
    with col_m1:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            fig_bulan = go.Figure()
            bar_colors = [
                "#64748B" if g == "Des" else ("#22D3EE" if g == "Nov" else "#38BDF8")
                for g in bulan_summary["Grup"]
            ]
            fig_bulan.add_trace(
                go.Bar(
                    x=bulan_summary["Grup"],
                    y=bulan_summary["Total_Transaksi"],
                    marker_color=bar_colors,
                    name="Total Transaksi",
                    hovertemplate="<b>Bulan %{x}</b><br>Total Transaksi: %{y:,}<extra></extra>",
                )
            )
            des_val = int(bulan_summary.loc[bulan_summary["Grup"] == "Des", "Total_Transaksi"].iloc[0])
            fig_bulan.add_annotation(
                x="Des",
                y=des_val,
                text="Des 2011 hanya s/d 9 Des 2011<br>(bukan penurunan penjualan)",
                showarrow=True,
                arrowhead=2,
                arrowcolor="#FBBF24",
                ax=-58,
                ay=-58,
                bgcolor="rgba(11, 25, 46, 0.92)",
                bordercolor="#FBBF24",
                font=dict(size=11, color="#FDE68A"),
            )
            fig_bulan.update_layout(
                title="Tren Aktivitas Transaksi Produk Unggulan per Bulan",
                xaxis_title="Bulan",
                yaxis_title="Akumulasi Transaksi",
            )
            style_dark_plotly(fig_bulan, height=390)
            st.plotly_chart(fig_bulan, width="stretch")
            st.info(
                "📌 **Catatan Data Desember 2011:** Penurunan pada bulan Desember terjadi karena data transaksi "
                "hanya tercatat hingga **9 Desember 2011** (bukan penurunan performa penjualan)."
            )

    with col_m2:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            top_seasonal_prods = (
                df_bulan.groupby("Produk")["Afinitas"].max().sort_values(ascending=False).head(10).index.tolist()
            )
            heat_df = df_bulan[df_bulan["Produk"].isin(top_seasonal_prods)].pivot_table(
                index="Produk", columns="Grup", values="Afinitas", aggfunc="mean"
            )
            heat_df = heat_df.reindex(columns=[m for m in MONTH_ORDER if m in heat_df.columns])
            fig_heat = px.imshow(
                heat_df,
                color_continuous_scale=[[0.0, "#082F49"], [0.5, "#0EA5E9"], [1.0, "#22D3EE"]],
                aspect="auto",
                labels=dict(x="Bulan", y="Produk", color="Indeks Afinitas"),
                title="Indeks Afinitas Musiman Top 10 Produk (>1 = Lebih Khas)",
            )
            style_dark_plotly(fig_heat, height=455)
            fig_heat.update_yaxes(tickfont=dict(size=9, color="#E2E8F0"))
            st.plotly_chart(fig_heat, width="stretch")

    # Wilayah / Negara dengan toggle Sembunyikan UK
    render_html('<div class="section-heading">🌍 Distribusi Wilayah &amp; Produk Khas per Negara</div>')
    with st.container(border=True):
        render_html('<div class="ocean-card-marker"></div>')
        hide_uk = st.checkbox(
            "Sembunyikan United Kingdom",
            value=False,
            help="United Kingdom mendominasi ~90,3% transaksi; aktifkan untuk membandingkan negara lain secara jelas.",
        )

        df_negara = df_afinitas[df_afinitas["Dimensi"] == "Negara"].copy()
        df_negara_plot = df_negara[df_negara["Grup"] != "United Kingdom"].copy() if hide_uk else df_negara.copy()

        negara_summary = (
            df_negara_plot.groupby("Grup", as_index=False)
            .agg(
                Total_Transaksi=("Transaksi", "sum"),
                Produk_Khas=("Produk", "count"),
                Afinitas_Tertinggi=("Afinitas", "max"),
            )
            .sort_values("Total_Transaksi", ascending=True)
        )

        col_g1, col_g2 = st.columns([1.1, 1.0])
        with col_g1:
            fig_negara = px.bar(
                negara_summary,
                x="Total_Transaksi",
                y="Grup",
                orientation="h",
                color="Afinitas_Tertinggi",
                color_continuous_scale=[[0.0, "#0369A1"], [0.5, "#38BDF8"], [1.0, "#FBBF24"]],
                text="Total_Transaksi",
                hover_data={"Produk_Khas": True, "Afinitas_Tertinggi": ":.2f"},
                labels={
                    "Total_Transaksi": "Total Transaksi Produk Afinitas",
                    "Grup": "Negara / Wilayah",
                    "Afinitas_Tertinggi": "Afinitas Maks (x)",
                },
                title=(
                    "Perbandingan Wilayah Non-UK (United Kingdom Disembunyikan)"
                    if hide_uk
                    else "Distribusi Transaksi per Wilayah/Negara (UK ~90,3%)"
                ),
            )
            fig_negara.update_traces(texttemplate="%{text:,}", textposition="outside", textfont=dict(color="#E2E8F0"))
            style_dark_plotly(fig_negara, height=360)
            fig_negara.update_layout(margin=dict(l=18, r=55, t=50, b=20))
            st.plotly_chart(fig_negara, width="stretch")

        with col_g2:
            st.markdown("#### Produk Khas Berdasarkan Wilayah (Afinitas Tertinggi)")
            top_geo_prods = df_negara_plot.sort_values("Afinitas", ascending=False).head(8)[
                ["Grup", "Produk", "Transaksi", "Afinitas"]
            ]
            st.dataframe(
                top_geo_prods,
                width="stretch",
                hide_index=True,
                height=315,
                column_config={
                    "Grup": st.column_config.TextColumn("Wilayah"),
                    "Produk": st.column_config.TextColumn("Produk Khas"),
                    "Transaksi": st.column_config.NumberColumn("Transaksi", format="%d"),
                    "Afinitas": st.column_config.NumberColumn("Indeks Afinitas", format="%.2fx"),
                },
            )

    # Hari & Waktu Operasional
    col_t1, col_t2 = st.columns(2)
    with col_t1:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            df_hari = df_afinitas[df_afinitas["Dimensi"] == "Hari"].copy()
            hari_sum = df_hari.groupby("Grup", as_index=False)["Transaksi"].sum()
            hari_sum["Grup"] = pd.Categorical(hari_sum["Grup"], categories=DAY_ORDER, ordered=True)
            hari_sum = hari_sum.sort_values("Grup")
            fig_hari = px.bar(
                hari_sum,
                x="Grup",
                y="Transaksi",
                color="Transaksi",
                color_continuous_scale=[[0.0, "#082F49"], [0.5, "#0EA5E9"], [1.0, "#38BDF8"]],
                title="Pola Volume Transaksi Berdasarkan Hari",
                labels={"Grup": "Hari", "Transaksi": "Akumulasi Transaksi"},
            )
            style_dark_plotly(fig_hari, height=330)
            fig_hari.update_layout(showlegend=False)
            st.plotly_chart(fig_hari, width="stretch")

    with col_t2:
        with st.container(border=True):
            render_html('<div class="ocean-card-marker"></div>')
            df_waktu = df_afinitas[df_afinitas["Dimensi"] == "Waktu"].copy()
            waktu_sum = df_waktu.groupby("Grup", as_index=False)["Transaksi"].sum()
            waktu_sum["Grup"] = pd.Categorical(waktu_sum["Grup"], categories=TIME_ORDER, ordered=True)
            waktu_sum = waktu_sum.sort_values("Grup")
            fig_waktu = px.bar(
                waktu_sum,
                x="Grup",
                y="Transaksi",
                color="Transaksi",
                color_continuous_scale=[[0.0, "#0E7490"], [0.5, "#06B6D4"], [1.0, "#22D3EE"]],
                title="Pola Volume Transaksi Berdasarkan Waktu Belanja",
                labels={"Grup": "Rentang Waktu", "Transaksi": "Akumulasi Transaksi"},
            )
            style_dark_plotly(fig_waktu, height=330)
            fig_waktu.update_layout(showlegend=False)
            st.plotly_chart(fig_waktu, width="stretch")

    render_html('<div class="section-heading">🎯 Kartu Rekomendasi Strategi Aksi UMKM</div>')
    st.caption("Strategi praktis dari sheet Rekomendasi (khusus Kombinasi Produk, Cross-Selling, Waktu, Wilayah & Stok).")

    rec_cols = st.columns(2)
    for idx, (_, row) in enumerate(df_rekomendasi.iterrows()):
        with rec_cols[idx % 2]:
            render_html(
                f"""
                <div class="strategy-card">
                    <div class="strategy-cat">#{int(row['No'])} • {html.escape(str(row['Kategori']))}</div>
                    <div class="strategy-body">{html.escape(str(row['Rekomendasi']))}</div>
                </div>
                """
            )


def render_page_chatbot(data: dict[str, pd.DataFrame]) -> None:
    """Render Page 5: Asisten Chatbot UMKMind."""
    render_html('<div class="section-heading">🤖 Asisten Chatbot UMKMind (Berbasis Data Lokal)</div>')
    st.caption(
        "Tanyakan rekomendasi bundling produk, aturan Lift/Confidence tertinggi, produk terpopuler, "
        "pola musiman/wilayah, atau strategi aksi UMKM. Berjalan 100% lokal tanpa API key eksternal."
    )

    if "chat_messages" not in st.session_state:
        st.session_state.chat_messages = [
            {
                "role": "assistant",
                "content": (
                    "Halo! Saya **Asisten Analitik UMKMind**. Saya membaca langsung data hasil pemodelan "
                    "`hasil_umkmmind.xlsx` (EDA, Apriori, Bundling, serta Pola Waktu & Wilayah). "
                    "Silakan klik salah satu pertanyaan cepat di bawah atau ketik pertanyaan Anda!"
                ),
            }
        ]

    with st.container(border=False):
        render_html('<div class="quick-prompts-marker"></div>')
        st.markdown("**⚡ Pertanyaan Cepat (Quick Prompts):**")
        quick_prompts = get_quick_prompts(data)
        qp_cols = st.columns(len(quick_prompts))
        triggered_prompt: str | None = None
        for idx, prompt_text in enumerate(quick_prompts):
            with qp_cols[idx]:
                if st.button(prompt_text, key=f"qp_{idx}", width="stretch"):
                    triggered_prompt = prompt_text

    for msg in st.session_state.chat_messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    user_input = st.chat_input("Ketik pertanyaan Anda seputar bundling, produk, atau tren UMKM...")
    active_query = triggered_prompt or user_input

    if active_query:
        st.session_state.chat_messages.append({"role": "user", "content": active_query})
        with st.chat_message("user"):
            st.markdown(active_query)

        bot_reply = answer_chatbot_query(active_query, data)
        st.session_state.chat_messages.append({"role": "assistant", "content": bot_reply})
        with st.chat_message("assistant"):
            st.markdown(bot_reply)


# -----------------------------------------------------------------------------
# 6. Aplikasi Utama dengan Top Pill Navbar
# -----------------------------------------------------------------------------
def main() -> None:
    inject_custom_css()

    if not EXCEL_PATH.exists():
        st.error(f"File data hasil pemodelan tidak ditemukan di: `{EXCEL_PATH}`")
        st.stop()

    data = load_umkmind_data(str(EXCEL_PATH))

    # Session state defaults for Top Navbar & Global Apriori Filters
    if "active_page" not in st.session_state:
        st.session_state.active_page = NAV_PAGES[0][0]
    if "min_sup" not in st.session_state:
        st.session_state.min_sup = 0.010
    if "min_conf" not in st.session_state:
        st.session_state.min_conf = 0.40
    if "min_lift" not in st.session_state:
        st.session_state.min_lift = 3.0

    # Deep Ocean Top Banner
    render_html(
        """
        <div class="top-ocean-banner">
            <div class="top-ocean-row">
                <div class="brand-cluster">
                    <div class="brand-logo">🛍️</div>
                    <div>
                        <h1 class="hero-title">UMKMind: Smart Market Basket Analysis untuk Rekomendasi Bundling Produk UMKM</h1>
                        <p class="hero-subtitle">
                            Dasbor analitik Market Basket Analysis (Apriori) untuk strategi paket bundling, cross-selling kasir, serta pemetaan pola musiman &amp; wilayah.
                        </p>
                    </div>
                </div>
                <div class="status-pill">
                    <span class="status-dot"></span>
                    <span>Mode Lokal • 2.312 Rules Aktif</span>
                </div>
            </div>
        </div>
        """
    )

    # Top Pill Navbar (5 Horizontal Pages)
    with st.container(border=True):
        render_html('<div class="navbar-marker"></div>')
        nav_cols = st.columns(len(NAV_PAGES))
        for idx, (page_name, icon) in enumerate(NAV_PAGES):
            is_active = st.session_state.active_page == page_name
            with nav_cols[idx]:
                if st.button(
                    f"{icon}  {page_name}",
                    key=f"nav_{page_name}",
                    type="primary" if is_active else "secondary",
                    width="stretch",
                ):
                    st.session_state.active_page = page_name
                    st.rerun()

    # Render active page
    current = st.session_state.active_page
    if current == "Ringkasan Eksekutif":
        render_page_ringkasan(data)
    elif current == "Eksplorasi Apriori":
        render_page_apriori(data)
    elif current == "Simulator Bundling":
        render_page_simulator(data)
    elif current == "Pola Musiman & Strategi":
        render_page_musiman_strategi(data)
    elif current == "Asisten Chatbot":
        render_page_chatbot(data)

    # Footer wajib sesuai spesifikasi
    render_html(
        """
        <div class="footer-box">
            <strong>ℹ️ Catatan Metodologi &amp; Dataset:</strong><br/>
            UMKMind merupakan prototipe analitik Market Basket Analysis (Apriori) untuk UMKM menggunakan dataset simulasi
            Online Retail (mata uang Poundsterling £, periode transaksi 1 Desember 2010 – 9 Desember 2011).
            Metode Apriori menganalisis seluruh keranjang transaksi valid berbasis InvoiceNo tanpa bergantung pada kelengkapan CustomerID.
        </div>
        """
    )


if __name__ == "__main__":
    main()
