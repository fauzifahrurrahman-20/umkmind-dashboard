"""UMKMind: Smart Market Basket Analysis untuk Rekomendasi Bundling Produk UMKM.

Versi Final Siap Expo — Standalone Clean Light Mode (100% Market Basket Analysis / Apriori).
"""

from __future__ import annotations

import html
import re
import textwrap
import time
from pathlib import Path
from typing import Any

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# -----------------------------------------------------------------------------
# 1. Konfigurasi Halaman, Path & Konstanta Akademik
# -----------------------------------------------------------------------------
st.set_page_config(
    page_title="UMKMind — Smart Market Basket Analysis",
    page_icon="🛍️",
    layout="wide",
    initial_sidebar_state="expanded",
)

BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR / "output_umkmmind"
EXCEL_PATH = OUTPUT_DIR / "hasil_umkmmind.xlsx"

NAV_PAGES: list[tuple[str, str, str]] = [
    ("Beranda & Ringkasan", "beranda", "🏠"),
    ("Eksplorasi Apriori", "apriori", "🕸️"),
    ("Simulator Bundling", "simulator", "🛍️"),
    ("Pola Musiman & Strategi", "musiman", "📅"),
    ("Asisten Chatbot", "chatbot", "💬"),
]

# 8 visualisasi tervalidasi non-clustering & non-RFM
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
        "Sebaran seluruh aturan Apriori; titik berukuran besar menunjukkan pasangan produk dengan kekuatan asosiasi (Lift) tertinggi.",
    ),
    (
        "06_jaringan_produk.png",
        "Jaringan Keterkaitan Produk (Top 25 Lift Tertinggi)",
        "Keterkaitan produk sekeluarga terlihat sangat kuat, seperti seri Herb Marker, Regency Tea Plate, Wooden Christmas, dan Jam Jar.",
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


# -----------------------------------------------------------------------------
# 2. Helper UI, SVG Icons & Global Clean Light Mode CSS (100% Anti-Bug Kontras)
# -----------------------------------------------------------------------------
def render_html(markup: str) -> None:
    """Render HTML safely without accidental Markdown code-block indentation bugs."""
    cleaned = "\n".join(line.strip() for line in textwrap.dedent(markup).splitlines() if line.strip())
    st.markdown(cleaned, unsafe_allow_html=True)


def svg_icon(name: str, size: int = 16, color: str = "currentColor") -> str:
    """Return crisp inline monoline SVG icon."""
    icons = {
        "sparkles": '<path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9L12 3z"/><path d="M19 3l.8 2.2L22 6l-2.2.8L19 9l-.8-2.2L16 6l2.2-.8L19 3z"/>',
        "home": '<path d="M3 10.5L12 3l9 7.5"/><path d="M5 9.5V20h14V9.5"/><path d="M9.5 20v-6h5v6"/>',
        "network": '<circle cx="12" cy="5" r="2.5"/><circle cx="5" cy="18" r="2.5"/><circle cx="19" cy="18" r="2.5"/><path d="M10.8 7.2L6.2 15.8M13.2 7.2l4.6 8.6M7.5 18h9"/>',
        "bag": '<path d="M6 8h12l1 12H5L6 8z"/><path d="M9 8V6a3 3 0 0 1 6 0v2"/>',
        "calendar": '<rect x="3" y="4" width="18" height="17" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/>',
        "chat": '<path d="M21 11.5a8.5 8.5 0 0 1-8.5 8.5c-1.5 0-2.9-.4-4.2-1L3 20l1.2-4.6A8.5 8.5 0 1 1 21 11.5z"/>',
        "zap": '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>',
        "target": '<circle cx="12" cy="12" r="9"/><circle cx="12" cy="12" r="5"/><circle cx="12" cy="12" r="1.5"/>',
        "gift": '<rect x="3" y="8" width="18" height="4" rx="1"/><path d="M12 8v13M5 12v9h14v-9"/><path d="M12 8H8.5a2 2 0 1 1 0-4C11 4 12 8 12 8zm0 0h3.5a2 2 0 1 0 0-4C13 4 12 8 12 8z"/>',
        "trophy": '<path d="M8 21h8M12 17v4M7 4h10v5a5 5 0 0 1-10 0V4z"/><path d="M7 6H4v2a3 3 0 0 0 3 3M17 6h3v2a3 3 0 0 1-3 3"/>',
        "bulb": '<path d="M9 18h6M10 22h4M12 2a7 7 0 0 0-4 12.7V17h8v-2.3A7 7 0 0 0 12 2z"/>',
        "globe": '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3a13 13 0 0 1 0 18M12 3a13 13 0 0 0 0 18"/>',
        "sliders": '<path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M2 14h4M10 8h4M18 16h4"/>',
        "image": '<rect x="3" y="4" width="18" height="16" rx="2"/><circle cx="8.5" cy="9.5" r="1.5"/><path d="M21 15l-5-5L5 20"/>',
    }
    path = icons.get(name, icons["sparkles"])
    return (
        f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" '
        f'stroke="{color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" '
        f'style="flex-shrink:0; display:inline-block; vertical-align:middle;">{path}</svg>'
    )


def inject_global_css() -> None:
    """Inject complete, high-contrast Clean Light Mode CSS (Coastal Blue & Teal)."""
    css = """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    :root {
        --bg-page: #F0F7FF;
        --bg-card: #FFFFFF;
        --bg-soft: #F8FAFC;
        --border-soft: #E2E8F0;
        --border-ocean: #BAE6FD;
        --text-main: #0F172A;
        --text-sub: #475569;
        --text-muted: #64748B;
        --ocean: #0284C7;
        --ocean-dark: #0369A1;
        --teal: #0D9488;
        --gold: #D97706;
        --shadow-card: 0 4px 20px rgba(15, 23, 42, 0.05);
        --shadow-hover: 0 10px 28px rgba(2, 132, 199, 0.12);
    }

    /* 1. Kunci Light Mode di Seluruh Container Utama */
    html, body, .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, sans-serif !important;
        background-color: var(--bg-page) !important;
        color: var(--text-main) !important;
    }

    [data-testid="stHeader"] {
        background-color: rgba(240, 247, 255, 0.88) !important;
        backdrop-filter: blur(8px);
    }

    #MainMenu, footer, [data-testid="stDecoration"] {
        visibility: hidden !important;
        display: none !important;
    }

    .block-container {
        padding-top: 1.4rem !important;
        padding-bottom: 2.5rem !important;
        max-width: 1360px !important;
    }

    /* 2. Paksa Kontras Teks Umum (Anti Teks Putih di Latar Putih) */
    .stMarkdown, .stMarkdown p, .stMarkdown li, .stMarkdown span,
    h1, h2, h3, h4, h5, h6, label, .stCaption, [data-testid="stCaptionContainer"] p {
        color: var(--text-main);
    }

    [data-testid="stCaptionContainer"] p {
        color: var(--text-sub) !important;
    }

    /* 3. Sidebar Putih Bersih Gaya Modern Portal */
    section[data-testid="stSidebar"] {
        background-color: #FFFFFF !important;
        border-right: 1px solid var(--border-soft) !important;
        box-shadow: 2px 0 16px rgba(15, 23, 42, 0.03) !important;
    }

    section[data-testid="stSidebar"] > div {
        background-color: #FFFFFF !important;
        padding-top: 1.2rem !important;
    }

    .sidebar-brand-card {
        background: linear-gradient(135deg, #F0F9FF 0%, #ECFEFF 100%);
        border: 1px solid #BAE6FD;
        border-radius: 16px;
        padding: 16px;
        margin-bottom: 18px;
    }

    .sidebar-brand-top {
        display: flex;
        align-items: center;
        gap: 12px;
        margin-bottom: 8px;
    }

    .sidebar-brand-icon {
        width: 42px;
        height: 42px;
        border-radius: 12px;
        background: linear-gradient(135deg, #0284C7 0%, #0D9488 100%);
        display: flex;
        align-items: center;
        justify-content: center;
        color: #FFFFFF;
        box-shadow: 0 4px 12px rgba(2, 132, 199, 0.28);
    }

    .sidebar-brand-title {
        font-size: 1.25rem;
        font-weight: 800;
        color: #0F172A !important;
        letter-spacing: -0.02em;
        line-height: 1.1;
    }

    .sidebar-brand-sub {
        font-size: 0.72rem;
        font-weight: 700;
        color: #0284C7 !important;
        text-transform: uppercase;
        letter-spacing: 0.05em;
    }

    .sidebar-brand-tag {
        font-size: 0.8rem;
        color: #475569 !important;
        margin: 0;
        line-height: 1.45;
    }

    .sidebar-menu-label {
        font-size: 0.72rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.08em;
        color: #64748B !important;
        margin: 6px 4px 10px 4px;
    }

    .sidebar-quote-card {
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #0D9488;
        border-radius: 12px;
        padding: 14px;
        font-size: 0.82rem;
        color: #334155 !important;
        line-height: 1.5;
        margin-top: 8px;
    }

    .sidebar-quote-head {
        display: flex;
        align-items: center;
        gap: 6px;
        font-weight: 700;
        color: #0F766E !important;
        margin-bottom: 6px;
    }

    /* Tombol Navigasi Sidebar */
    section[data-testid="stSidebar"] .stButton > button {
        border-radius: 12px !important;
        padding: 0.62rem 0.9rem !important;
        font-weight: 600 !important;
        font-size: 0.9rem !important;
        justify-content: flex-start !important;
        transition: all 0.2s ease !important;
        margin-bottom: 4px !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #0284C7 0%, #0D9488 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        box-shadow: 0 4px 12px rgba(2, 132, 199, 0.25) !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="primary"] p {
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="secondary"] {
        background-color: #F8FAFC !important;
        color: #334155 !important;
        border: 1px solid transparent !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="secondary"] p {
        color: #334155 !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="secondary"]:hover {
        background-color: #E0F2FE !important;
        border-color: #BAE6FD !important;
        color: #0369A1 !important;
    }

    section[data-testid="stSidebar"] .stButton > button[kind="secondary"]:hover p {
        color: #0369A1 !important;
    }

    /* 4. Override Global Widget Streamlit (Anti Kotak Hitam / Teks Hilang) */
    .stButton > button[kind="primary"] {
        background: linear-gradient(135deg, #0284C7 0%, #0D9488 100%) !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 12px !important;
        font-weight: 700 !important;
        padding: 0.55rem 1.1rem !important;
        box-shadow: 0 4px 14px rgba(2, 132, 199, 0.22) !important;
    }

    .stButton > button[kind="primary"] p {
        color: #FFFFFF !important;
    }

    .stButton > button[kind="secondary"], .stDownloadButton > button {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 12px !important;
        font-weight: 600 !important;
        padding: 0.52rem 1rem !important;
    }

    .stButton > button[kind="secondary"] p, .stDownloadButton > button p {
        color: #0F172A !important;
    }

    .stButton > button[kind="secondary"]:hover, .stDownloadButton > button:hover {
        background-color: #F0F9FF !important;
        border-color: #0284C7 !important;
        color: #0369A1 !important;
    }

    .stButton > button[kind="secondary"]:hover p, .stDownloadButton > button:hover p {
        color: #0369A1 !important;
    }

    /* Selectbox, Multiselect, TextInput */
    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    .stTextInput input {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border-color: #CBD5E1 !important;
        border-radius: 12px !important;
    }

    [data-baseweb="select"] span,
    [data-baseweb="select"] input,
    [data-baseweb="input"] input {
        color: #0F172A !important;
        -webkit-text-fill-color: #0F172A !important;
    }

    /* Dropdown Popup Menu */
    [data-baseweb="popover"], [data-baseweb="menu"], ul[role="listbox"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 12px !important;
        box-shadow: 0 12px 30px rgba(15, 23, 42, 0.12) !important;
    }

    li[role="option"] {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
    }

    li[role="option"]:hover, li[role="option"][aria-selected="true"] {
        background-color: #E0F2FE !important;
        color: #0369A1 !important;
    }

    /* Tag Multiselect */
    [data-baseweb="tag"] {
        background-color: #E0F2FE !important;
        color: #0369A1 !important;
        border-radius: 8px !important;
    }

    [data-baseweb="tag"] span {
        color: #0369A1 !important;
    }

    /* Checkbox & Slider Labels */
    .stCheckbox label p, .stSlider label p, .stSelectbox label p, .stMultiSelect label p, .stTextInput label p {
        color: #0F172A !important;
        font-weight: 600 !important;
    }

    /* Chat Input & Chat Bubbles (Wajib Terang!) */
    [data-testid="stBottom"], [data-testid="stBottomBlockContainer"] {
        background-color: #F0F7FF !important;
    }

    [data-testid="stChatInput"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 16px !important;
    }

    [data-testid="stChatInput"] textarea {
        background-color: #FFFFFF !important;
        color: #0F172A !important;
        -webkit-text-fill-color: #0F172A !important;
    }

    [data-testid="stChatMessage"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 16px !important;
        padding: 1rem 1.2rem !important;
        box-shadow: var(--shadow-card) !important;
        margin-bottom: 0.75rem !important;
    }

    [data-testid="stChatMessage"] p, [data-testid="stChatMessage"] li {
        color: #0F172A !important;
    }

    /* Alert / Info / Success Box */
    [data-testid="stAlert"] {
        border-radius: 14px !important;
        border-width: 1px !important;
    }
    [data-testid="stAlert"] p {
        color: #0F172A !important;
    }

    /* 5. Styling Kartu Putih Bersih (Bordered Containers) */
    [data-testid="stVerticalBlockBorderWrapper"] {
        background-color: #FFFFFF !important;
        border: 1px solid #E2E8F0 !important;
        border-radius: 18px !important;
        box-shadow: var(--shadow-card) !important;
        padding: 1.15rem 1.25rem !important;
    }

    /* Top Bar Card */
    .st-key-topbar_card [data-testid="stVerticalBlockBorderWrapper"],
    .st-key-topbar_card {
        border-radius: 16px !important;
    }

    .topbar-badges {
        display: flex;
        align-items: center;
        justify-content: flex-end;
        gap: 10px;
        flex-wrap: wrap;
        height: 100%;
        padding-top: 2px;
    }

    .dataset-pill {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: #F0F9FF;
        color: #0369A1 !important;
        border: 1px solid #BAE6FD;
        border-radius: 999px;
        padding: 6px 14px;
        font-size: 0.8rem;
        font-weight: 700;
    }

    .active-model-pill {
        display: inline-flex;
        align-items: center;
        gap: 7px;
        background: #ECFDF5;
        color: #047857 !important;
        border: 1px solid #A7F3D0;
        border-radius: 999px;
        padding: 6px 14px;
        font-size: 0.8rem;
        font-weight: 700;
    }

    .green-dot {
        width: 8px;
        height: 8px;
        border-radius: 50%;
        background: #10B981;
        box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.25);
        display: inline-block;
    }

    /* 6. Hero Banner Gradien Biru Pantai & Teal (Teks 100% Putih) */
    .st-key-hero_card {
        background: linear-gradient(135deg, #0369A1 0%, #0284C7 55%, #0D9488 100%) !important;
        border: none !important;
        border-radius: 22px !important;
        padding: 2rem 2.2rem !important;
        box-shadow: 0 14px 34px rgba(2, 132, 199, 0.24) !important;
        margin-bottom: 1.25rem !important;
    }

    .st-key-hero_card [data-testid="stVerticalBlockBorderWrapper"] {
        background: transparent !important;
        border: none !important;
        box-shadow: none !important;
        padding: 0 !important;
    }

    .hero-pill-badge {
        display: inline-flex;
        align-items: center;
        gap: 7px;
        background: rgba(255, 255, 255, 0.18);
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.35);
        border-radius: 999px;
        padding: 5px 14px;
        font-size: 0.74rem;
        font-weight: 700;
        letter-spacing: 0.06em;
        margin-bottom: 14px;
    }

    .hero-headline {
        font-size: 2.25rem !important;
        font-weight: 800 !important;
        color: #FFFFFF !important;
        letter-spacing: -0.03em;
        line-height: 1.15;
        margin: 0 0 10px 0 !important;
    }

    .hero-desc {
        font-size: 1rem;
        color: rgba(255, 255, 255, 0.92) !important;
        max-width: 720px;
        line-height: 1.6;
        margin: 0 0 20px 0 !important;
    }

    /* Tombol Khusus di Atas Hero Banner */
    .st-key-hero_card .stButton > button[kind="primary"] {
        background: #FFFFFF !important;
        color: #0369A1 !important;
        border: none !important;
        box-shadow: 0 6px 18px rgba(15, 23, 42, 0.16) !important;
    }
    .st-key-hero_card .stButton > button[kind="primary"] p {
        color: #0369A1 !important;
        font-weight: 800 !important;
    }
    .st-key-hero_card .stButton > button[kind="primary"]:hover {
        background: #F0F9FF !important;
        transform: translateY(-1px);
    }

    .st-key-hero_card .stButton > button[kind="secondary"] {
        background: rgba(255, 255, 255, 0.16) !important;
        color: #FFFFFF !important;
        border: 1px solid rgba(255, 255, 255, 0.45) !important;
    }
    .st-key-hero_card .stButton > button[kind="secondary"] p {
        color: #FFFFFF !important;
        font-weight: 700 !important;
    }
    .st-key-hero_card .stButton > button[kind="secondary"]:hover {
        background: rgba(255, 255, 255, 0.26) !important;
    }

    /* 7. Page Header & Section Heading */
    .page-header-wrap {
        margin: 0.75rem 0 1.1rem 0;
    }

    .page-breadcrumb {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        font-size: 0.78rem;
        font-weight: 700;
        color: #0284C7 !important;
        text-transform: uppercase;
        letter-spacing: 0.06em;
        margin-bottom: 4px;
    }

    .page-main-title {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0F172A !important;
        letter-spacing: -0.025em;
        margin: 0 0 4px 0;
    }

    .page-sub-title {
        font-size: 0.94rem;
        color: #475569 !important;
        margin: 0;
    }

    .section-heading {
        display: flex;
        align-items: center;
        gap: 9px;
        font-size: 1.15rem;
        font-weight: 800;
        color: #0F172A !important;
        margin: 1.35rem 0 0.65rem 0;
        letter-spacing: -0.015em;
    }

    .section-heading-icon {
        width: 30px;
        height: 30px;
        border-radius: 9px;
        background: #E0F2FE;
        color: #0284C7;
        display: inline-flex;
        align-items: center;
        justify-content: center;
    }

    /* 8. Custom KPI Cards */
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 18px;
        padding: 18px 20px;
        box-shadow: var(--shadow-card);
        transition: transform 0.2s ease, box-shadow 0.2s ease, border-color 0.2s ease;
        height: 100%;
    }

    .kpi-card:hover {
        transform: translateY(-3px);
        box-shadow: var(--shadow-hover);
        border-color: #7DD3FC;
    }

    .kpi-top {
        display: flex;
        align-items: center;
        justify-content: space-between;
        margin-bottom: 12px;
    }

    .kpi-label {
        font-size: 0.82rem;
        font-weight: 700;
        color: #475569 !important;
    }

    .kpi-icon-box {
        width: 36px;
        height: 36px;
        border-radius: 10px;
        display: flex;
        align-items: center;
        justify-content: center;
    }
    .kpi-icon-blue { background: #E0F2FE; color: #0284C7; }
    .kpi-icon-teal { background: #CCFBF1; color: #0D9488; }
    .kpi-icon-gold { background: #FEF3C7; color: #D97706; }

    .kpi-value {
        font-size: 1.85rem;
        font-weight: 800;
        color: #0F172A !important;
        letter-spacing: -0.03em;
        line-height: 1.1;
        margin-bottom: 8px;
    }

    .kpi-bottom {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 6px;
        flex-wrap: wrap;
    }

    .kpi-sub {
        font-size: 0.78rem;
        color: #64748B !important;
        font-weight: 500;
    }

    .kpi-trend {
        font-size: 0.72rem;
        font-weight: 700;
        padding: 3px 9px;
        border-radius: 999px;
    }
    .kpi-trend-up { background: #DCFCE7; color: #15803D !important; }
    .kpi-trend-down { background: #FEE2E2; color: #B91C1C !important; }
    .kpi-trend-neutral { background: #F1F5F9; color: #475569 !important; }

    /* 9. Bento Spotlight Bundling Card & Circular Gauge */
    .spotlight-header {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        margin-bottom: 14px;
        flex-wrap: wrap;
    }

    .spotlight-title {
        display: inline-flex;
        align-items: center;
        gap: 8px;
        font-size: 1.02rem;
        font-weight: 800;
        color: #0F172A !important;
    }

    .gold-badge {
        background: #FEF3C7;
        color: #B45309 !important;
        border: 1px solid #FDE68A;
        padding: 4px 11px;
        border-radius: 999px;
        font-size: 0.76rem;
        font-weight: 800;
    }

    .gauge-row {
        display: flex;
        align-items: center;
        gap: 18px;
        flex-wrap: wrap;
        margin-bottom: 14px;
    }

    .gauge-circle {
        width: 108px;
        height: 108px;
        border-radius: 50%;
        display: flex;
        align-items: center;
        justify-content: center;
        flex-shrink: 0;
        box-shadow: inset 0 2px 6px rgba(15, 23, 42, 0.08);
    }

    .gauge-inner {
        width: 82px;
        height: 82px;
        border-radius: 50%;
        background: #FFFFFF;
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.06);
    }

    .gauge-pct {
        font-size: 1.2rem;
        font-weight: 800;
        color: #0284C7 !important;
        line-height: 1.1;
    }

    .gauge-cap {
        font-size: 0.66rem;
        font-weight: 700;
        color: #64748B !important;
        text-transform: uppercase;
    }

    .spotlight-pair {
        font-size: 0.96rem;
        font-weight: 800;
        color: #0F172A !important;
        line-height: 1.4;
        margin-bottom: 10px;
    }

    .pill-row {
        display: flex;
        align-items: center;
        gap: 7px;
        flex-wrap: wrap;
    }

    .lift-pill {
        display: inline-flex;
        align-items: center;
        gap: 5px;
        background: #FEF3C7;
        color: #B45309 !important;
        border: 1px solid #FDE68A;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        font-weight: 800;
    }

    .metric-pill {
        background: #F1F5F9;
        color: #334155 !important;
        border: 1px solid #E2E8F0;
        padding: 4px 10px;
        border-radius: 999px;
        font-size: 0.76rem;
        font-weight: 600;
    }

    .promo-tip-box {
        display: flex;
        align-items: flex-start;
        gap: 10px;
        background: #F0F9FF;
        border: 1px solid #BAE6FD;
        border-radius: 12px;
        padding: 12px 14px;
        font-size: 0.84rem;
        color: #0F172A !important;
        line-height: 1.5;
    }

    .mini-rank-row {
        display: flex;
        justify-content: space-between;
        align-items: center;
        gap: 10px;
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 8px 12px;
        margin-top: 7px;
        font-size: 0.8rem;
        color: #1E293B !important;
    }

    /* 10. Galeri PNG, Filter Header, Product Simulator Card & Strategy Card */
    .filter-header {
        display: flex;
        align-items: center;
        gap: 8px;
        font-size: 0.88rem;
        font-weight: 800;
        color: #0369A1 !important;
        margin-bottom: 10px;
    }

    .gallery-title {
        font-size: 0.96rem;
        font-weight: 800;
        color: #0F172A !important;
        margin-bottom: 10px;
    }

    .gallery-insight {
        display: flex;
        align-items: flex-start;
        gap: 8px;
        background: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 10px;
        padding: 10px 12px;
        margin-top: 10px;
        font-size: 0.82rem;
        color: #334155 !important;
        line-height: 1.5;
    }

    .sim-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #0284C7;
        border-radius: 16px;
        padding: 18px 20px;
        box-shadow: var(--shadow-card);
        margin-bottom: 14px;
    }

    .sim-badge {
        display: inline-block;
        background: #E0F2FE;
        color: #0369A1 !important;
        font-size: 0.74rem;
        font-weight: 800;
        padding: 4px 11px;
        border-radius: 999px;
        margin-bottom: 10px;
    }

    .sim-title {
        font-size: 0.96rem;
        color: #0F172A !important;
        line-height: 1.5;
        margin-bottom: 12px;
    }

    .conf-bar-track {
        width: 100%;
        height: 9px;
        background: #E2E8F0;
        border-radius: 999px;
        overflow: hidden;
        margin: 6px 0 12px 0;
    }

    .conf-bar-fill {
        height: 100%;
        background: linear-gradient(90deg, #0284C7 0%, #0D9488 100%);
        border-radius: 999px;
    }

    .strategy-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 4px solid #0284C7;
        border-radius: 14px;
        padding: 16px 18px;
        box-shadow: var(--shadow-card);
        margin-bottom: 12px;
    }

    .strategy-cat {
        font-size: 0.75rem;
        font-weight: 800;
        text-transform: uppercase;
        letter-spacing: 0.05em;
        color: #0284C7 !important;
        margin-bottom: 6px;
    }

    .strategy-body {
        font-size: 0.88rem;
        color: #1E293B !important;
        line-height: 1.55;
    }

    .empty-state-box {
        background: #FFFFFF;
        border: 1.5px dashed #CBD5E1;
        border-radius: 18px;
        padding: 2.2rem 1.5rem;
        text-align: center;
        margin: 1rem 0;
    }

    .empty-state-title {
        font-size: 1.1rem;
        font-weight: 800;
        color: #0F172A !important;
        margin-bottom: 6px;
    }

    .empty-state-desc {
        font-size: 0.9rem;
        color: #475569 !important;
        max-width: 520px;
        margin: 0 auto;
    }

    /* 11. Official Footer Clean UMKMind */
    .official-footer {
        margin-top: 2.4rem;
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 18px;
        padding: 18px 24px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        flex-wrap: wrap;
        gap: 14px;
        box-shadow: var(--shadow-card);
    }

    .footer-brand {
        display: flex;
        align-items: center;
        gap: 10px;
        font-weight: 800;
        color: #0F172A !important;
        font-size: 0.95rem;
    }

    .footer-meta {
        font-size: 0.8rem;
        color: #475569 !important;
        line-height: 1.5;
    }
    </style>
    """
    st.markdown(css, unsafe_allow_html=True)


def show_opening_splash() -> None:
    """Display clean 1.3s animated opening splash screen once per session."""
    if st.session_state.get("splash_shown", False):
        return

    placeholder = st.empty()
    splash_html = """
    <style>
    @keyframes splashFadeUp {
        0% { opacity: 0; transform: translateY(14px) scale(0.96); }
        100% { opacity: 1; transform: translateY(0) scale(1); }
    }
    @keyframes splashProgress {
        0% { width: 8%; }
        100% { width: 100%; }
    }
    .splash-overlay {
        position: fixed;
        inset: 0;
        z-index: 999999;
        background: linear-gradient(160deg, #FFFFFF 0%, #F0F9FF 55%, #ECFEFF 100%);
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        font-family: 'Plus Jakarta Sans', -apple-system, sans-serif;
    }
    .splash-card {
        text-align: center;
        animation: splashFadeUp 0.55s ease-out forwards;
        padding: 24px;
    }
    .splash-icon {
        width: 72px;
        height: 72px;
        border-radius: 20px;
        background: linear-gradient(135deg, #0369A1 0%, #0284C7 55%, #0D9488 100%);
        display: flex;
        align-items: center;
        justify-content: center;
        margin: 0 auto 18px auto;
        box-shadow: 0 14px 32px rgba(2, 132, 199, 0.28);
        color: #FFFFFF;
    }
    .splash-title {
        font-size: 2.1rem;
        font-weight: 800;
        color: #0F172A;
        letter-spacing: -0.03em;
        margin: 0 0 6px 0;
    }
    .splash-sub {
        font-size: 0.96rem;
        font-weight: 500;
        color: #475569;
        margin: 0 0 22px 0;
    }
    .splash-bar-bg {
        width: 240px;
        height: 6px;
        background: #E2E8F0;
        border-radius: 999px;
        overflow: hidden;
        margin: 0 auto;
    }
    .splash-bar-fill {
        height: 100%;
        background: linear-gradient(90deg, #0284C7 0%, #0D9488 100%);
        border-radius: 999px;
        animation: splashProgress 1.15s ease-in-out forwards;
    }
    </style>
    <div class="splash-overlay">
        <div class="splash-card">
            <div class="splash-icon">
                <svg width="36" height="36" viewBox="0 0 24 24" fill="none" stroke="#FFFFFF" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">
                    <path d="M6 8h12l1 12H5L6 8z"/><path d="M9 8V6a3 3 0 0 1 6 0v2"/>
                </svg>
            </div>
            <div class="splash-title">UMKMind</div>
            <div class="splash-sub">Smart Market Basket Analysis untuk Bundling Produk UMKM</div>
            <div class="splash-bar-bg"><div class="splash-bar-fill"></div></div>
        </div>
    </div>
    """
    placeholder.markdown(splash_html, unsafe_allow_html=True)
    time.sleep(1.25)
    placeholder.empty()
    st.session_state.splash_shown = True


def render_page_header(page_name: str, title: str, subtitle: str, icon_name: str) -> None:
    render_html(
        f"""
        <div class="page-header-wrap">
            <div class="page-breadcrumb">{svg_icon(icon_name, 14, "#0284C7")}<span>{html.escape(page_name)}</span></div>
            <h2 class="page-main-title">{html.escape(title)}</h2>
            <p class="page-sub-title">{html.escape(subtitle)}</p>
        </div>
        """
    )


def render_section_heading(title: str, icon_name: str = "sparkles") -> None:
    render_html(
        f"""
        <div class="section-heading">
            <span class="section-heading-icon">{svg_icon(icon_name, 16, "#0284C7")}</span>
            <span>{html.escape(title)}</span>
        </div>
        """
    )


def render_kpi_card(
    label: str,
    value: str,
    subtext: str,
    icon_name: str,
    trend_text: str,
    trend_dir: str = "neutral",
    variant: str = "blue",
) -> None:
    color_map = {"blue": "#0284C7", "teal": "#0D9488", "gold": "#D97706"}
    icon_cls = f"kpi-icon-{variant}" if variant in color_map else "kpi-icon-blue"
    trend_cls = f"kpi-trend-{trend_dir}" if trend_dir in ("up", "down", "neutral") else "kpi-trend-neutral"
    render_html(
        f"""
        <div class="kpi-card">
            <div class="kpi-top">
                <span class="kpi-label">{html.escape(label)}</span>
                <div class="kpi-icon-box {icon_cls}">{svg_icon(icon_name, 18, color_map.get(variant, "#0284C7"))}</div>
            </div>
            <div class="kpi-value">{html.escape(value)}</div>
            <div class="kpi-bottom">
                <span class="kpi-sub">{html.escape(subtext)}</span>
                <span class="kpi-trend {trend_cls}">{html.escape(trend_text)}</span>
            </div>
        </div>
        """
    )


def render_empty_state(title: str, description: str) -> None:
    render_html(
        f"""
        <div class="empty-state-box">
            <div style="margin-bottom:10px;">{svg_icon("target", 34, "#94A3B8")}</div>
            <div class="empty-state-title">{html.escape(title)}</div>
            <div class="empty-state-desc">{html.escape(description)}</div>
        </div>
        """
    )


def render_simulator_product_card(
    badge_text: str,
    title_html: str,
    conf_pct: float,
    lift_val: float,
    extra_pill: str,
    promo_html: str,
    harga_a: float | None = None,
    harga_b: float | None = None,
    harga_normal: float | None = None,
) -> None:
    bar_width = min(100.0, max(4.0, conf_pct))
    price_pills = ""
    if harga_normal is not None and harga_normal > 0:
        promo_price = harga_normal * 0.90
        price_pills = (
            f'<span class="metric-pill">Normal £{harga_normal:.2f}</span>'
            f'<span class="metric-pill" style="background:#DCFCE7; color:#15803D !important; border-color:#86EFAC; font-weight:800;">'
            f'Paket 10% £{promo_price:.2f}</span>'
        )
    elif harga_a is not None and harga_b is not None:
        price_pills = f'<span class="metric-pill">Item £{harga_a:.2f} + £{harga_b:.2f}</span>'

    render_html(
        f"""
        <div class="sim-card">
            <span class="sim-badge">{html.escape(badge_text)}</span>
            <div class="sim-title">{title_html}</div>
            <div style="display:flex; justify-content:space-between; font-size:0.78rem; font-weight:700; color:#475569;">
                <span>Peluang Dibeli Bersama (Confidence)</span>
                <span style="color:#0284C7;">{conf_pct:.1f}%</span>
            </div>
            <div class="conf-bar-track"><div class="conf-bar-fill" style="width:{bar_width:.1f}%;"></div></div>
            <div class="pill-row" style="margin-bottom:12px;">
                <span class="lift-pill">{svg_icon("zap", 13, "#B45309")}Lift {lift_val:.2f}x</span>
                <span class="metric-pill">{html.escape(extra_pill)}</span>
                {price_pills}
            </div>
            <div class="promo-tip-box">
                {svg_icon("bulb", 15, "#0284C7")}
                <div>{promo_html}</div>
            </div>
        </div>
        """
    )


def render_strategy_card(no: int, category: str, recommendation: str) -> None:
    render_html(
        f"""
        <div class="strategy-card">
            <div class="strategy-cat">#{no} • {html.escape(category)}</div>
            <div class="strategy-body">{html.escape(recommendation)}</div>
        </div>
        """
    )


def render_official_footer() -> None:
    render_html(
        f"""
        <div class="official-footer">
            <div class="footer-brand">
                <div class="sidebar-brand-icon" style="width:34px; height:34px; border-radius:10px;">
                    {svg_icon("bag", 17, "#FFFFFF")}
                </div>
                <div>
                    <div>UMKMind Analytics Portal</div>
                    <div style="font-size:0.74rem; font-weight:600; color:#0284C7 !important;">Smart Market Basket Analysis • Algoritma Apriori</div>
                </div>
            </div>
            <div class="footer-meta">
                Sumber Data: Hasil Pemodelan UCI Online Retail (Des 2010 – 9 Des 2011 • 38 Negara).<br/>
                Fokus eksklusif pada EDA, Association Rules (Apriori), Rekomendasi Bundling, serta Pola Waktu & Wilayah.
            </div>
        </div>
        """
    )


def style_plotly_chart(
    fig: go.Figure,
    height: int = 380,
    ref_x: float | None = None,
    ref_x_label: str | None = None,
    ref_y: float | None = None,
    ref_y_label: str | None = None,
) -> go.Figure:
    """Enforce crisp Light Mode styling on every Plotly chart."""
    fig.update_layout(
        template="plotly_white",
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family="Plus Jakarta Sans, sans-serif", color="#0F172A", size=12),
        title_font=dict(size=14, color="#0F172A", family="Plus Jakarta Sans, sans-serif"),
        margin=dict(l=16, r=18, t=46, b=18),
        hoverlabel=dict(bgcolor="#FFFFFF", bordercolor="#CBD5E1", font=dict(color="#0F172A", size=12)),
        coloraxis_colorbar=dict(
            title_font=dict(color="#0F172A", size=11),
            tickfont=dict(color="#334155", size=10),
        ),
    )
    fig.update_xaxes(
        showgrid=True,
        gridcolor="#E2E8F0",
        zerolinecolor="#CBD5E1",
        linecolor="#CBD5E1",
        tickfont=dict(color="#334155"),
        title_font=dict(color="#0F172A"),
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor="#E2E8F0",
        zerolinecolor="#CBD5E1",
        linecolor="#CBD5E1",
        tickfont=dict(color="#334155"),
        title_font=dict(color="#0F172A"),
    )
    if ref_x is not None:
        fig.add_vline(
            x=ref_x,
            line_dash="dot",
            line_color="#64748B",
            annotation_text=ref_x_label or "",
            annotation_position="top right",
            annotation_font=dict(size=10, color="#475569"),
        )
    if ref_y is not None:
        fig.add_hline(
            y=ref_y,
            line_dash="dot",
            line_color="#64748B",
            annotation_text=ref_y_label or "",
            annotation_position="top left",
            annotation_font=dict(size=10, color="#475569"),
        )
    return fig


# -----------------------------------------------------------------------------
# 3. Pembersihan Data & Pemisahan Ketat Akademik (Strict Non-RFM / Non-Cluster)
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
# 4. Filter Global, Katalog Produk & Pencocokan Bundling
# -----------------------------------------------------------------------------
def render_horizontal_filter_bar(df_rules: pd.DataFrame, key_prefix: str) -> pd.DataFrame:
    """Render horizontal filter card for Apriori thresholds + CSV export."""
    with st.container(border=True, key=f"filter_card_{key_prefix}"):
        render_html(
            f'<div class="filter-header">{svg_icon("sliders", 15, "#0284C7")}<span>Filter Global Apriori & Ekspor Data</span></div>'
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
                c
                for c in ["antecedent", "consequent", "n_transaksi", "support", "confidence", "lift", "leverage", "conviction"]
                if c in filtered.columns
            ]
            csv_bytes = filtered[export_cols].to_csv(index=False).encode("utf-8")
            st.download_button(
                label="Unduh Rules (CSV)",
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
            "harga_A": float(row.get("harga_A", 0.0)),
            "harga_B": float(row.get("harga_B", 0.0)),
            "harga_bundle_normal": float(row.get("harga_bundle_normal", 0.0)),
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
            row_dict["match_type"] = "Kecocokan Langsung"
            direct_rows.append(row_dict)
        elif ante_items.intersection(selected_set):
            extra_needed = sorted(ante_items - selected_set)
            row_dict["match_type"] = f"Bersama: {', '.join(extra_needed)}"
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
            "Terapkan <strong>Cross-Selling Kasir & Checkout</strong>: "
            "tawarkan langsung produk pasangan sebagai pelengkap dengan potongan bundling." + price_hint
        )
    return (
        "Tempatkan di <strong>rak berdekatan</strong> atau buat label "
        "<em>'Sering Dibeli Bersama'</em> untuk mendorong pembelian impulsif." + price_hint
    )


# -----------------------------------------------------------------------------
# 5. Mesin Chatbot Lokal Berbasis Data Excel (100% Non-API & Non-Segmen)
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
        lines = [f"### Analisis Produk: **{matched_product}**"]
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
        lines = ["### Top Paket Bundling & Association Rules Terbaik"]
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
        lines = ["### Ringkasan Produk Terpopuler & Penghasil Pendapatan"]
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

    if any(
        w in q_low
        for w in (
            "tren", "bulan", "desember", "musim", "waktu", "hari", "jam",
            "negara", "wilayah", "uk", "united kingdom", "france", "eire", "germany", "ramai",
        )
    ):
        bulan_agg = df_af[df_af["Dimensi"] == "Bulan"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_month = bulan_agg.sort_values("Transaksi", ascending=False).iloc[0]
        hari_agg = df_af[df_af["Dimensi"] == "Hari"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_day = hari_agg.sort_values("Transaksi", ascending=False).iloc[0]
        waktu_agg = df_af[df_af["Dimensi"] == "Waktu"].groupby("Grup", as_index=False)["Transaksi"].sum()
        peak_time = waktu_agg.sort_values("Transaksi", ascending=False).iloc[0]

        neg_af = (
            df_af[(df_af["Dimensi"] == "Negara") & (df_af["Grup"] != "United Kingdom")]
            .sort_values("Afinitas", ascending=False)
            .head(3)
        )
        musim_rules = df_rk[df_rk["Konteks"] == "Musim"].sort_values("lift", ascending=False).head(2)

        lines = [
            "### Ringkasan Pola Musiman, Waktu & Wilayah",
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
        lines = ["### Strategi Aksi Praktis untuk Pemilik UMKM"]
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
# 6. Render 5 Halaman Utama
# -----------------------------------------------------------------------------
def render_page_beranda(data: dict[str, pd.DataFrame]) -> None:
    """Page 1: Hero Banner, 4 KPI Cards, Asymmetric Bento Grid, & EDA Gallery."""
    df_rules = data["Association_Rules"]
    df_bundling = data["Rekomendasi_Bundling"]

    render_page_header(
        page_name="Beranda & Ringkasan",
        title="Ringkasan Eksekutif Analitik Keranjang Belanja",
        subtitle="Ikhtisar performa aturan asosiasi Apriori, paket bundling prioritas, dan visualisasi EDA utama.",
        icon_name="home",
    )

    with st.container(border=True, key="hero_card"):
        render_html(
            f"""
            <div class="hero-pill-badge">{svg_icon("sparkles", 13, "#FFFFFF")}<span>SMART MARKET BASKET ANALYSIS • APRIORI</span></div>
            <h1 class="hero-headline">Kenali Pola Belanja Pelangganmu.</h1>
            <p class="hero-desc">
                Temukan kombinasi produk yang paling sering dibeli bersamaan, rancang paket bundling bernilai tinggi,
                dan tingkatkan rata-rata nilai keranjang UMKM berbasis bukti transaksi nyata.
            </p>
            """
        )
        cta1, cta2, _ = st.columns([1.05, 1.1, 2.2])
        with cta1:
            if st.button("Simulasi Bundling →", key="hero_cta_sim", type="primary", width="stretch"):
                st.session_state.active_page = "Simulator Bundling"
                st.rerun()
        with cta2:
            if st.button("Lihat Analisis Apriori", key="hero_cta_apriori", type="secondary", width="stretch"):
                st.session_state.active_page = "Eksplorasi Apriori"
                st.rerun()

    filtered_rules = df_rules[
        (df_rules["support"] >= st.session_state.min_sup)
        & (df_rules["confidence"] >= st.session_state.min_conf)
        & (df_rules["lift"] >= st.session_state.min_lift)
    ]
    total_all = len(df_rules)
    total_active = len(filtered_rules)
    coverage_pct = (total_active / total_all * 100.0) if total_all > 0 else 0.0

    base_avg_lift = float(df_rules["lift"].mean()) if total_all > 0 else 1.0
    base_avg_conf = float(df_rules["confidence"].mean()) * 100.0 if total_all > 0 else 0.0

    if total_active > 0:
        cur_max_lift = float(filtered_rules["lift"].max())
        lift_vs_avg = ((cur_max_lift - base_avg_lift) / base_avg_lift) * 100.0 if base_avg_lift else 0.0
        max_lift_str = f"{cur_max_lift:.2f}x"
        lift_trend = f"+{lift_vs_avg:.0f}% vs avg"
        lift_dir = "up"

        cur_avg_conf = float(filtered_rules["confidence"].mean()) * 100.0
        conf_diff = cur_avg_conf - base_avg_conf
        avg_conf_str = f"{cur_avg_conf:.1f}%"
        conf_trend = f"{conf_diff:+.1f}% vs avg"
        conf_dir = "up" if conf_diff >= 0 else "down"
    else:
        max_lift_str, lift_trend, lift_dir = "—", "0 aturan", "neutral"
        avg_conf_str, conf_trend, conf_dir = "—", "0 aturan", "neutral"

    bundle_avg_conf = float(df_bundling["confidence"].mean()) * 100.0 if not df_bundling.empty else 0.0
    bundle_diff = bundle_avg_conf - base_avg_conf

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        render_kpi_card(
            "Total Rules Aktif",
            f"{total_active:,}",
            f"Dari {total_all:,} aturan",
            "network",
            trend_text=f"{coverage_pct:.1f}% cakupan",
            trend_dir="neutral",
            variant="blue",
        )
    with k2:
        render_kpi_card(
            "Nilai Lift Tertinggi",
            max_lift_str,
            f"Avg dataset {base_avg_lift:.1f}x",
            "zap",
            trend_text=lift_trend,
            trend_dir=lift_dir,
            variant="gold",
        )
    with k3:
        render_kpi_card(
            "Rata-rata Confidence",
            avg_conf_str,
            f"Avg dataset {base_avg_conf:.1f}%",
            "target",
            trend_text=conf_trend,
            trend_dir=conf_dir,
            variant="blue",
        )
    with k4:
        render_kpi_card(
            "Paket Bundling Unggulan",
            f"{len(df_bundling)}",
            f"Avg Conf {bundle_avg_conf:.1f}%",
            "gift",
            trend_text=f"{bundle_diff:+.1f}% vs avg",
            trend_dir="up",
            variant="teal",
        )

    render_html("<div style='height: 14px;'></div>")

    # Grid 2 Kolom Asimetris (1 : 1.35)
    bento_left, bento_right = st.columns([1.0, 1.35])

    with bento_left:
        with st.container(border=True, key="bento_left_card"):
            if not df_bundling.empty:
                top1 = df_bundling.iloc[0]
                conf_pct = float(top1["confidence"]) * 100.0
                lift_val = float(top1["lift"])
                normal_price = float(top1.get("harga_bundle_normal", 0.0))
                promo_price = normal_price * 0.90
                deg = min(360.0, max(0.0, conf_pct * 3.6))

                price_note = (
                    f" Gabungkan jadi paket hemat dari harga normal <strong>£{normal_price:.2f}</strong> "
                    f"menjadi <strong>£{promo_price:.2f}</strong> (diskon 10%)."
                    if normal_price > 0
                    else ""
                )

                render_html(
                    f"""
                    <div class="spotlight-header">
                        <div class="spotlight-title">{svg_icon("trophy", 18, "#D97706")}<span>Sorotan Bundling Terbaik #1</span></div>
                        <span class="gold-badge">Skor {top1['skor_bundling']:.3f}</span>
                    </div>
                    <div class="gauge-row">
                        <div class="gauge-circle" style="background: conic-gradient(#0284C7 0deg, #0D9488 {deg:.1f}deg, #E2E8F0 {deg:.1f}deg 360deg);">
                            <div class="gauge-inner">
                                <span class="gauge-pct">{conf_pct:.1f}%</span>
                                <span class="gauge-cap">Confidence</span>
                            </div>
                        </div>
                        <div style="flex:1; min-width: 180px;">
                            <div class="spotlight-pair">
                                {html.escape(top1['antecedent'])}<br/>
                                <span style="color:#0D9488;">+ {html.escape(top1['consequent'])}</span>
                            </div>
                            <div class="pill-row">
                                <span class="lift-pill">{svg_icon("zap", 13, "#B45309")}Lift {lift_val:.1f}x</span>
                                <span class="metric-pill">Sup {top1['support']*100:.2f}%</span>
                                <span class="metric-pill">{int(top1['n_transaksi']):,} trx</span>
                            </div>
                        </div>
                    </div>
                    <div class="promo-tip-box">
                        {svg_icon("bulb", 16, "#0284C7")}
                        <div>
                            <strong>Insight Bisnis UMKM:</strong> <strong>{conf_pct:.0f}%</strong> pembeli <em>{html.escape(top1['antecedent'])}</em>
                            juga membeli <em>{html.escape(top1['consequent'])}</em>.{price_note}
                        </div>
                    </div>
                    """
                )

                for idx, (_, r) in enumerate(df_bundling.iloc[1:3].iterrows(), start=2):
                    render_html(
                        f"""
                        <div class="mini-rank-row">
                            <span><strong>#{idx}</strong> {html.escape(r['antecedent'])} + {html.escape(r['consequent'])}</span>
                            <span style="color:#0284C7; font-weight:800; white-space:nowrap;">Lift {r['lift']:.1f}x • {r['confidence']*100:.0f}%</span>
                        </div>
                        """
                    )

    with bento_right:
        with st.container(border=True, key="bento_right_card"):
            hdr_c1, hdr_c2 = st.columns([2.2, 1.0])
            with hdr_c1:
                render_html(
                    f'<div class="spotlight-title">{svg_icon("network", 18, "#0284C7")}<span>Peta Asosiasi Produk (Support vs Confidence)</span></div>'
                )
            with hdr_c2:
                if st.button("Lihat Detail →", key="bento_detail_btn", type="secondary", width="stretch"):
                    st.session_state.active_page = "Eksplorasi Apriori"
                    st.rerun()

            plot_df = filtered_rules if not filtered_rules.empty else df_rules
            fig_home = px.scatter(
                plot_df,
                x="support",
                y="confidence",
                size="lift",
                color="lift",
                color_continuous_scale=[[0.0, "#38BDF8"], [0.5, "#0284C7"], [1.0, "#0D9488"]],
                hover_name="rule_label",
                hover_data={
                    "support": ":.4f",
                    "confidence": ":.1%",
                    "lift": ":.2f",
                    "rule_label": False,
                },
                labels={"support": "Support", "confidence": "Confidence", "lift": "Lift"},
            )
            style_plotly_chart(
                fig_home,
                height=340,
                ref_x=float(plot_df["support"].mean()),
                ref_x_label=f"Avg Sup: {plot_df['support'].mean():.3f}",
                ref_y=float(plot_df["confidence"].mean()),
                ref_y_label=f"Avg Conf: {plot_df['confidence'].mean()*100:.1f}%",
            )
            fig_home.update_yaxes(tickformat=".0%")
            fig_home.update_layout(margin=dict(l=12, r=12, t=22, b=14))
            st.plotly_chart(fig_home, width="stretch")

    render_section_heading("Galeri Visualisasi Analitik (EDA, Apriori & Bundling)", "image")
    st.caption("Kumpulan grafik hasil pemodelan EDA, Association Rules, Pola Musiman/Wilayah, dan Bundling.")

    valid_images = [
        (OUTPUT_DIR / fname, title, caption)
        for fname, title, caption in ALLOWED_GALLERY_PNGS
        if (OUTPUT_DIR / fname).exists()
    ]
    for i in range(0, len(valid_images), 2):
        cols = st.columns(2)
        for col_idx in range(2):
            if i + col_idx < len(valid_images):
                img_idx = i + col_idx
                img_path, title, caption = valid_images[img_idx]
                with cols[col_idx]:
                    with st.container(border=True, key=f"gallery_card_{img_idx}"):
                        render_html(f'<div class="gallery-title">{html.escape(title)}</div>')
                        st.image(str(img_path), width="stretch")
                        render_html(
                            f'<div class="gallery-insight">{svg_icon("bulb", 15, "#0284C7")}<span>{html.escape(caption)}</span></div>'
                        )


def render_page_apriori(data: dict[str, pd.DataFrame]) -> None:
    """Page 2: Eksplorasi Apriori Interaktif."""
    df_rules = data["Association_Rules"]

    render_page_header(
        page_name="Eksplorasi Apriori",
        title="Eksplorasi Interaktif Association Rules",
        subtitle="Saring aturan asosiasi berdasarkan Support, Confidence, dan Lift serta telusuri hubungan antarproduk.",
        icon_name="network",
    )

    filtered_rules = render_horizontal_filter_bar(df_rules, key_prefix="apriori")

    if filtered_rules.empty:
        render_empty_state(
            title="Tidak Ada Aturan Asosiasi yang Cocok",
            description=(
                "Kombinasi ambang batas Support, Confidence, dan Lift saat ini terlalu ketat sehingga "
                "menghasilkan 0 aturan. Turunkan slider di atas atau reset ke filter default."
            ),
        )
        _, btn_col, _ = st.columns([1.4, 1.0, 1.4])
        with btn_col:
            if st.button("Reset Filter Default", key="reset_apriori_filters", type="primary", width="stretch"):
                st.session_state.min_sup = 0.010
                st.session_state.min_conf = 0.40
                st.session_state.min_lift = 3.0
                st.rerun()
        return

    col_scatter, col_bar = st.columns([1.3, 1.0])

    with col_scatter:
        with st.container(border=True, key="apriori_scatter_card"):
            fig_scatter = px.scatter(
                filtered_rules,
                x="support",
                y="confidence",
                size="lift",
                color="lift",
                color_continuous_scale=[[0.0, "#38BDF8"], [0.5, "#0284C7"], [1.0, "#D97706"]],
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
            style_plotly_chart(
                fig_scatter,
                height=440,
                ref_x=float(filtered_rules["support"].mean()),
                ref_x_label=f"Avg Sup: {filtered_rules['support'].mean():.3f}",
                ref_y=float(filtered_rules["confidence"].mean()),
                ref_y_label=f"Avg Conf: {filtered_rules['confidence'].mean()*100:.1f}%",
            )
            fig_scatter.update_yaxes(tickformat=".0%")
            st.plotly_chart(fig_scatter, width="stretch")

    with col_bar:
        with st.container(border=True, key="apriori_bar_card"):
            top10_lift = filtered_rules.sort_values("lift", ascending=False).head(10).iloc[::-1]
            fig_bar = px.bar(
                top10_lift,
                x="lift",
                y="rule_label",
                orientation="h",
                color="confidence_pct",
                color_continuous_scale=[[0.0, "#7DD3FC"], [0.5, "#0284C7"], [1.0, "#0D9488"]],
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
                title="Top 10 Association Rules berdasarkan Lift",
            )
            style_plotly_chart(
                fig_bar,
                height=440,
                ref_x=float(filtered_rules["lift"].mean()),
                ref_x_label=f"Avg Lift: {filtered_rules['lift'].mean():.1f}x",
            )
            fig_bar.update_yaxes(tickfont=dict(size=10))
            st.plotly_chart(fig_bar, width="stretch")

    with st.container(border=True, key="apriori_table_card"):
        render_section_heading("Tabel Interaktif Association Rules", "sliders")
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

        if table_df.empty:
            render_empty_state(
                title="Pencarian Produk Tidak Ditemukan",
                description=f"Tidak ada aturan yang mengandung kata kunci '{search_rule}'. Coba kata kunci produk lain.",
            )
            return

        table_df = table_df.sort_values("lift", ascending=False).reset_index(drop=True)
        max_sup_val = max(float(table_df["support_pct"].max()) * 1.05, 5.0)

        display_cols = [
            c
            for c in [
                "antecedent",
                "consequent",
                "n_transaksi",
                "support_pct",
                "confidence_pct",
                "lift",
                "leverage",
                "conviction",
            ]
            if c in table_df.columns
        ]

        st.dataframe(
            table_df[display_cols],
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
    """Page 3: Simulator Bundling & Cross-Selling UMKM."""
    df_rules = data["Association_Rules"]
    df_bundling = data["Rekomendasi_Bundling"]

    render_page_header(
        page_name="Simulator Bundling",
        title="Simulator Kasir & Keranjang Bundling UMKM",
        subtitle="Pilih produk di keranjang pelanggan untuk menghasilkan kartu rekomendasi bundling dan saran promo instan.",
        icon_name="bag",
    )

    with st.container(border=True, key="simulator_ctrl_card"):
        product_catalog = build_product_catalog(df_rules, df_bundling)
        if "simulator_cart" not in st.session_state:
            st.session_state.simulator_cart = (
                ["JUMBO BAG RED RETROSPOT"] if "JUMBO BAG RED RETROSPOT" in product_catalog else product_catalog[:1]
            )

        col_sel, col_chk = st.columns([2.4, 1.0])
        with col_sel:
            selected_cart = st.multiselect(
                "Cari & pilih produk yang dibeli pelanggan:",
                options=product_catalog,
                default=[p for p in st.session_state.simulator_cart if p in product_catalog],
                placeholder="Ketik nama produk, misal: HERB MARKER THYME, REGENCY TEACUP, WHITE HANGING HEART...",
            )
            st.session_state.simulator_cart = selected_cart
        with col_chk:
            render_html("<div style='height: 1.75rem;'></div>")
            use_global_filter = st.checkbox(
                f"Terapkan filter global (Sup≥{st.session_state.min_sup:.3f}, Conf≥{st.session_state.min_conf:.2f}, Lift≥{st.session_state.min_lift:.1f})",
                value=False,
            )

    source_rules = (
        df_rules[
            (df_rules["support"] >= st.session_state.min_sup)
            & (df_rules["confidence"] >= st.session_state.min_conf)
            & (df_rules["lift"] >= st.session_state.min_lift)
        ]
        if use_global_filter
        else df_rules
    )

    if not selected_cart:
        render_empty_state(
            title="Keranjang Simulasi Masih Kosong",
            description="Pilih minimal satu produk pada kolom pencarian di atas untuk menampilkan rekomendasi pasangan bundling.",
        )
        return

    df_direct, df_companion = find_bundling_matches(selected_cart, source_rules, df_bundling)

    if not df_direct.empty:
        st.success(f"Ditemukan **{len(df_direct)}** rekomendasi pasangan langsung untuk keranjang saat ini.")
        sim_cols = st.columns(2)
        for idx, row in df_direct.head(6).iterrows():
            conf_pct = float(row["confidence"]) * 100
            lift_val = float(row["lift"])
            bundle_price = row.get("harga_bundle_normal") if pd.notna(row.get("harga_bundle_normal")) else None
            harga_a = row.get("harga_A") if pd.notna(row.get("harga_A")) else None
            harga_b = row.get("harga_B") if pd.notna(row.get("harga_B")) else None
            promo_html = get_promo_action_html(float(row["confidence"]), lift_val, bundle_price)
            title_html = (
                f"Jika pelanggan membeli <strong>{html.escape(row['antecedent'])}</strong>, tawarkan bundling dengan "
                f"<span style='color:#0284C7; font-weight:800;'>{html.escape(row['consequent'])}</span>"
            )
            with sim_cols[idx % 2]:
                render_simulator_product_card(
                    badge_text=f"Bundling #{idx + 1} • {row['match_type']}",
                    title_html=title_html,
                    conf_pct=conf_pct,
                    lift_val=lift_val,
                    extra_pill=f"{int(row['n_transaksi']):,} transaksi • Sup {row['support']*100:.2f}%",
                    promo_html=promo_html,
                    harga_a=float(harga_a) if harga_a is not None else None,
                    harga_b=float(harga_b) if harga_b is not None else None,
                    harga_normal=float(bundle_price) if bundle_price is not None else None,
                )

    if not df_companion.empty:
        heading = (
            "Peluang Bundling Tambahan (Jika Digabung Produk Lain)"
            if not df_direct.empty
            else "Rekomendasi Bundling Kombinasi Multi-Produk"
        )
        render_section_heading(heading, "gift")
        comp_cols = st.columns(2)
        for idx, row in df_companion.head(4).iterrows():
            conf_pct = float(row["confidence"]) * 100
            lift_val = float(row["lift"])
            promo_html = get_promo_action_html(float(row["confidence"]), lift_val, None)
            title_html = (
                f"Jika pelanggan membeli <strong>{html.escape(row['antecedent'])}</strong>, tawarkan bundling dengan "
                f"<span style='color:#0D9488; font-weight:800;'>{html.escape(row['consequent'])}</span>"
            )
            with comp_cols[idx % 2]:
                render_simulator_product_card(
                    badge_text=row["match_type"],
                    title_html=title_html,
                    conf_pct=conf_pct,
                    lift_val=lift_val,
                    extra_pill=f"{int(row['n_transaksi']):,} transaksi • Sup {row['support']*100:.2f}%",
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
                    f"<span style='color:#0284C7; font-weight:800;'>{html.escape(row['consequent'])}</span>"
                )
                with rev_cols[idx % 2]:
                    render_simulator_product_card(
                        badge_text=f"Asosiasi Terbalik #{idx + 1}",
                        title_html=title_html,
                        conf_pct=conf_pct,
                        lift_val=lift_val,
                        extra_pill=f"{int(row['n_transaksi']):,} transaksi",
                        promo_html="Pajang kedua produk di zona rak berdekatan atau jadikan paket promo silang.",
                    )
        else:
            render_empty_state(
                title="Belum Ada Pasangan untuk Filter Saat Ini",
                description="Coba nonaktifkan filter global atau tambahkan produk populer lain ke keranjang simulasi.",
            )


def render_page_musiman_strategi(data: dict[str, pd.DataFrame]) -> None:
    """Page 4: Pola Musiman, Waktu Operasional, Wilayah & Strategi UMKM."""
    df_afinitas = data["Afinitas_Waktu_Tempat_Orang"]
    df_rekomendasi = data["Rekomendasi"]

    render_page_header(
        page_name="Pola Musiman & Strategi",
        title="Pola Musiman, Waktu Operasional & Rekomendasi Strategi",
        subtitle="Analisis afinitas waktu (bulan, hari, jam), distribusi wilayah negara, dan kartu aksi bisnis UMKM.",
        icon_name="calendar",
    )

    df_bulan = df_afinitas[df_afinitas["Dimensi"] == "Bulan"].copy()
    bulan_summary = (
        df_bulan.groupby("Grup", as_index=False)
        .agg(Total_Transaksi=("Transaksi", "sum"), Rata_Afinitas=("Afinitas", "mean"))
    )
    bulan_summary["Grup"] = pd.Categorical(bulan_summary["Grup"], categories=MONTH_ORDER, ordered=True)
    bulan_summary = bulan_summary.sort_values("Grup")

    col_m1, col_m2 = st.columns([1.25, 1.0])
    with col_m1:
        with st.container(border=True, key="musiman_bulan_card"):
            fig_bulan = go.Figure()
            bar_colors = [
                "#94A3B8" if g == "Des" else ("#0D9488" if g == "Nov" else "#0284C7")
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
            des_rows = bulan_summary.loc[bulan_summary["Grup"] == "Des", "Total_Transaksi"]
            if not des_rows.empty:
                des_val = int(des_rows.iloc[0])
                fig_bulan.add_annotation(
                    x="Des",
                    y=des_val,
                    text="Des 2011 hanya s/d 9 Des 2011<br>(bukan penurunan penjualan)",
                    showarrow=True,
                    arrowhead=2,
                    arrowcolor="#D97706",
                    ax=-58,
                    ay=-58,
                    bgcolor="#FEF3C7",
                    bordercolor="#D97706",
                    font=dict(size=11, color="#92400E"),
                )
            fig_bulan.update_layout(
                title="Tren Aktivitas Transaksi Produk Unggulan per Bulan",
                xaxis_title="Bulan",
                yaxis_title="Akumulasi Transaksi",
            )
            avg_bulan = float(bulan_summary["Total_Transaksi"].mean()) if not bulan_summary.empty else None
            style_plotly_chart(
                fig_bulan,
                height=385,
                ref_y=avg_bulan,
                ref_y_label=f"Rata-rata: {avg_bulan:,.0f}" if avg_bulan else None,
            )
            st.plotly_chart(fig_bulan, width="stretch")
            st.info(
                "**Catatan Data Desember 2011:** Penurunan pada bulan Desember terjadi karena data transaksi "
                "hanya tercatat hingga **9 Desember 2011** (bukan penurunan performa penjualan)."
            )

    with col_m2:
        with st.container(border=True, key="musiman_heat_card"):
            top_seasonal_prods = (
                df_bulan.groupby("Produk")["Afinitas"].max().sort_values(ascending=False).head(10).index.tolist()
            )
            heat_df = df_bulan[df_bulan["Produk"].isin(top_seasonal_prods)].pivot_table(
                index="Produk", columns="Grup", values="Afinitas", aggfunc="mean"
            )
            heat_df = heat_df.reindex(columns=[m for m in MONTH_ORDER if m in heat_df.columns])
            fig_heat = px.imshow(
                heat_df,
                color_continuous_scale=[[0.0, "#F0F9FF"], [0.5, "#38BDF8"], [1.0, "#0369A1"]],
                aspect="auto",
                labels=dict(x="Bulan", y="Produk", color="Indeks Afinitas"),
                title="Indeks Afinitas Musiman Top 10 Produk (>1 = Khas)",
            )
            style_plotly_chart(fig_heat, height=455)
            fig_heat.update_yaxes(tickfont=dict(size=9))
            st.plotly_chart(fig_heat, width="stretch")

    render_section_heading("Distribusi Wilayah & Produk Khas per Negara", "globe")
    with st.container(border=True, key="wilayah_card"):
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

        col_g1, col_g2 = st.columns([1.15, 1.0])
        with col_g1:
            fig_negara = px.bar(
                negara_summary,
                x="Total_Transaksi",
                y="Grup",
                orientation="h",
                color="Afinitas_Tertinggi",
                color_continuous_scale=[[0.0, "#7DD3FC"], [0.5, "#0284C7"], [1.0, "#0D9488"]],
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
            fig_negara.update_traces(
                texttemplate="%{text:,}",
                textposition="outside",
                textfont=dict(color="#0F172A"),
            )
            avg_neg = float(negara_summary["Total_Transaksi"].mean()) if not negara_summary.empty else None
            style_plotly_chart(
                fig_negara,
                height=360,
                ref_x=avg_neg,
                ref_x_label=f"Avg: {avg_neg:,.0f}" if avg_neg else None,
            )
            fig_negara.update_layout(margin=dict(l=16, r=55, t=48, b=18))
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

    col_t1, col_t2 = st.columns(2)
    with col_t1:
        with st.container(border=True, key="hari_card"):
            df_hari = df_afinitas[df_afinitas["Dimensi"] == "Hari"].copy()
            hari_sum = df_hari.groupby("Grup", as_index=False)["Transaksi"].sum()
            hari_sum["Grup"] = pd.Categorical(hari_sum["Grup"], categories=DAY_ORDER, ordered=True)
            hari_sum = hari_sum.sort_values("Grup")
            fig_hari = px.bar(
                hari_sum,
                x="Grup",
                y="Transaksi",
                color="Transaksi",
                color_continuous_scale=[[0.0, "#BAE6FD"], [0.5, "#0284C7"], [1.0, "#0369A1"]],
                title="Pola Volume Transaksi Berdasarkan Hari",
                labels={"Grup": "Hari", "Transaksi": "Akumulasi Transaksi"},
            )
            avg_hari = float(hari_sum["Transaksi"].mean()) if not hari_sum.empty else None
            style_plotly_chart(fig_hari, height=330, ref_y=avg_hari, ref_y_label=f"Avg: {avg_hari:,.0f}" if avg_hari else None)
            fig_hari.update_layout(showlegend=False)
            st.plotly_chart(fig_hari, width="stretch")

    with col_t2:
        with st.container(border=True, key="waktu_card"):
            df_waktu = df_afinitas[df_afinitas["Dimensi"] == "Waktu"].copy()
            waktu_sum = df_waktu.groupby("Grup", as_index=False)["Transaksi"].sum()
            waktu_sum["Grup"] = pd.Categorical(waktu_sum["Grup"], categories=TIME_ORDER, ordered=True)
            waktu_sum = waktu_sum.sort_values("Grup")
            fig_waktu = px.bar(
                waktu_sum,
                x="Grup",
                y="Transaksi",
                color="Transaksi",
                color_continuous_scale=[[0.0, "#A5F3FC"], [0.5, "#0D9488"], [1.0, "#0F766E"]],
                title="Pola Volume Transaksi Berdasarkan Waktu Belanja",
                labels={"Grup": "Rentang Waktu", "Transaksi": "Akumulasi Transaksi"},
            )
            avg_waktu = float(waktu_sum["Transaksi"].mean()) if not waktu_sum.empty else None
            style_plotly_chart(fig_waktu, height=330, ref_y=avg_waktu, ref_y_label=f"Avg: {avg_waktu:,.0f}" if avg_waktu else None)
            fig_waktu.update_layout(showlegend=False)
            st.plotly_chart(fig_waktu, width="stretch")

    render_section_heading("Kartu Rekomendasi Strategi Aksi UMKM", "target")
    st.caption("Strategi praktis dari sheet Rekomendasi (khusus Kombinasi Produk, Cross-Selling, Waktu, Wilayah & Stok).")

    rec_cols = st.columns(2)
    for idx, (_, row) in enumerate(df_rekomendasi.iterrows()):
        with rec_cols[idx % 2]:
            render_strategy_card(
                no=int(row["No"]),
                category=str(row["Kategori"]),
                recommendation=str(row["Rekomendasi"]),
            )


def render_page_chatbot(data: dict[str, pd.DataFrame]) -> None:
    """Page 5: Asisten Chatbot UMKMind."""
    render_page_header(
        page_name="Asisten Chatbot",
        title="Asisten Analitik UMKMind (Berbasis Data Lokal)",
        subtitle="Tanyakan rekomendasi bundling, aturan Lift tertinggi, produk terpopuler, atau pola musiman 100% lokal.",
        icon_name="chat",
    )

    welcome_msg = {
        "role": "assistant",
        "content": (
            "Halo! Saya **Asisten Analitik UMKMind**. Saya membaca langsung data hasil pemodelan "
            "`hasil_umkmmind.xlsx` (EDA, Apriori, Bundling, serta Pola Waktu & Wilayah). "
            "Silakan klik salah satu pertanyaan cepat di bawah atau ketik pertanyaan Anda!"
        ),
    }

    if "chat_messages" not in st.session_state:
        st.session_state.chat_messages = [welcome_msg]

    with st.container(border=True, key="quick_prompts_card"):
        hdr1, hdr2 = st.columns([3.5, 0.8])
        with hdr1:
            render_html(
                f'<div class="filter-header" style="margin-bottom:6px;">{svg_icon("zap", 15, "#0284C7")}<span>Pertanyaan Cepat (Quick Prompts)</span></div>'
            )
        with hdr2:
            if st.button("Reset Chat", key="reset_chat_btn", type="secondary", width="stretch"):
                st.session_state.chat_messages = [welcome_msg]
                st.rerun()

        quick_prompts = get_quick_prompts(data)
        qp_cols = st.columns(len(quick_prompts))
        triggered_prompt: str | None = None
        for idx, prompt_text in enumerate(quick_prompts):
            with qp_cols[idx]:
                if st.button(prompt_text, key=f"qp_{idx}", type="secondary", width="stretch"):
                    triggered_prompt = prompt_text

    for msg in st.session_state.chat_messages:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    user_input = st.chat_input("Ketik pertanyaan Anda seputar bundling, produk, atau tren UMKM...")
    active_query = triggered_prompt or user_input

    if active_query:
        st.session_state.chat_messages.append({"role": "user", "content": active_query})
        bot_reply = answer_chatbot_query(active_query, data)
        st.session_state.chat_messages.append({"role": "assistant", "content": bot_reply})
        st.rerun()


# -----------------------------------------------------------------------------
# 7. Aplikasi Utama (Splash + Sidebar + Top Bar + Konten + Footer)
# -----------------------------------------------------------------------------
def main() -> None:
    if "active_page" not in st.session_state:
        st.session_state.active_page = NAV_PAGES[0][0]
    if "min_sup" not in st.session_state:
        st.session_state.min_sup = 0.010
    if "min_conf" not in st.session_state:
        st.session_state.min_conf = 0.40
    if "min_lift" not in st.session_state:
        st.session_state.min_lift = 3.0

    inject_global_css()
    show_opening_splash()

    if not EXCEL_PATH.exists():
        st.error(f"File data hasil pemodelan tidak ditemukan di: `{EXCEL_PATH}`")
        st.stop()

    data = load_umkmind_data(str(EXCEL_PATH))
    df_rules = data["Association_Rules"]
    df_bundling = data["Rekomendasi_Bundling"]

    # Sidebar Navigasi Kiri Modern (100% Clean Light Mode)
    with st.sidebar:
        render_html(
            f"""
            <div class="sidebar-brand-card">
                <div class="sidebar-brand-top">
                    <div class="sidebar-brand-icon">{svg_icon("bag", 20, "#FFFFFF")}</div>
                    <div>
                        <div class="sidebar-brand-title">UMKMind</div>
                        <div class="sidebar-brand-sub">Apriori Analytics</div>
                    </div>
                </div>
                <p class="sidebar-brand-tag">Kenali Pola Belanja, Tingkatkan Bundling UMKM</p>
            </div>
            <div class="sidebar-menu-label">Navigasi Utama</div>
            """
        )

        for page_name, slug, emoji in NAV_PAGES:
            is_active = st.session_state.active_page == page_name
            if st.button(
                f"{emoji}  {page_name}",
                key=f"side_nav_{slug}",
                type="primary" if is_active else "secondary",
                width="stretch",
            ):
                st.session_state.active_page = page_name
                st.rerun()

        st.divider()
        render_html(
            f"""
            <div class="sidebar-quote-card">
                <div class="sidebar-quote-head">{svg_icon("bulb", 15, "#0F766E")}<span>Tips Strategi UMKM</span></div>
                <div>Satu paket bundling tepat guna mampu menaikkan rata-rata nilai keranjang belanja tanpa perlu biaya akuisisi pelanggan baru.</div>
            </div>
            """
        )

    # Top Utility Bar (Quick Search + Dataset & Status Pills)
    product_catalog = build_product_catalog(df_rules, df_bundling)
    with st.container(border=True, key="topbar_card"):
        tb_search, tb_status = st.columns([1.45, 1.0])
        with tb_search:
            quick_search = st.selectbox(
                "Quick Product Search",
                options=product_catalog,
                index=None,
                placeholder="Cari cepat produk untuk simulasi bundling (contoh: JUMBO BAG RED RETROSPOT)...",
                label_visibility="collapsed",
                key="top_quick_search",
            )
            if quick_search and quick_search != st.session_state.get("_last_quick_search"):
                st.session_state._last_quick_search = quick_search
                st.session_state.simulator_cart = [quick_search]
                st.session_state.active_page = "Simulator Bundling"
                st.rerun()

        with tb_status:
            render_html(
                f"""
                <div class="topbar-badges">
                    <span class="dataset-pill">{svg_icon("globe", 14, "#0369A1")}<span>Online Retail • 38 Negara</span></span>
                    <span class="active-model-pill"><span class="green-dot"></span><span>Model Apriori Aktif</span></span>
                </div>
                """
            )

    # Render Halaman Aktif
    current = st.session_state.active_page
    if current == "Beranda & Ringkasan":
        render_page_beranda(data)
    elif current == "Eksplorasi Apriori":
        render_page_apriori(data)
    elif current == "Simulator Bundling":
        render_page_simulator(data)
    elif current == "Pola Musiman & Strategi":
        render_page_musiman_strategi(data)
    elif current == "Asisten Chatbot":
        render_page_chatbot(data)

    # Official Clean Footer
    render_official_footer()


if __name__ == "__main__":
    main()