import io
import re
from datetime import datetime
import numpy as np
import pandas as pd
import openpyxl
import streamlit as st
import plotly.express as px
from sklearn.preprocessing import MinMaxScaler
from sklearn.cluster import KMeans
from sklearn.metrics import silhouette_score

# ==============================================================================
# KONFIGURASI HALAMAN
# ==============================================================================
st.set_page_config(
    page_title="PT. XYZ - Customer Intelligence",
    page_icon="🚚",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# CSS CUSTOM: LATAR PUTIH & SELURUH TULISAN AREA UTAMA BERWARNA HITAM
# ==============================================================================
st.markdown(
    """
    <style>
    .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main {
        background-color: #FFFFFF !important;
        color: #000000 !important;
    }

    .block-container {
        padding-top: 2.5rem !important;
        padding-bottom: 2rem !important;
    }

    [data-testid="stHeader"] {
        background-color: #FFFFFF !important;
    }

    .main h1, .main h2, .main h3, .main h4, .main h5, .main h6,
    .main p, .main span, .main label, .main div, .main li,
    [data-testid="stMarkdownContainer"] p,
    [data-testid="stMarkdownContainer"] li,
    [data-testid="stMarkdownContainer"] span,
    [data-testid="stMarkdownContainer"] h1,
    [data-testid="stMarkdownContainer"] h2,
    [data-testid="stMarkdownContainer"] h3,
    [data-testid="stWidgetLabel"] label,
    [data-testid="stWidgetLabel"] p {
        color: #000000 !important;
    }

    /* Sidebar navy gelap dengan teks putih */
    [data-testid="stSidebar"] {
        background-color: #0F1E36 !important;
    }
    [data-testid="stSidebar"] h1,
    [data-testid="stSidebar"] h2,
    [data-testid="stSidebar"] h3,
    [data-testid="stSidebar"] p,
    [data-testid="stSidebar"] span,
    [data-testid="stSidebar"] label,
    [data-testid="stSidebar"] div {
        color: #FFFFFF !important;
    }

    .sidebar-info-box {
        background-color: #172A46;
        border: 1px solid #263E63;
        border-radius: 10px;
        padding: 14px 16px;
        margin-top: 16px;
        font-size: 0.9rem;
        line-height: 1.5;
        color: #E2E8F0 !important;
    }

    /* Area File Uploader terang dengan tulisan hitam */
    [data-testid="stFileUploader"] {
        background-color: #F8FAFC !important;
        border: 1.5px dashed #94A3B8 !important;
        border-radius: 12px !important;
        padding: 12px !important;
    }
    [data-testid="stFileUploader"] section {
        background-color: #F8FAFC !important;
    }
    [data-testid="stFileUploader"] section > div,
    [data-testid="stFileUploader"] small,
    [data-testid="stFileUploader"] span {
        color: #000000 !important;
    }
    [data-testid="stFileUploader"] button {
        background-color: #FFFFFF !important;
        color: #000000 !important;
        border: 1px solid #CBD5E1 !important;
        font-weight: 600 !important;
    }

    /* Kartu KPI Ringkasan Analisis */
    .kpi-card {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 20px 22px;
        box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
        margin-bottom: 10px;
    }
    .kpi-label {
        font-size: 0.88rem;
        font-weight: 600;
        color: #1E293B !important;
        margin-bottom: 8px;
    }
    .kpi-value {
        font-size: 2rem;
        font-weight: 700;
        color: #000000 !important;
        line-height: 1.2;
    }

    /* Kotak status menunggu file */
    .empty-state-box {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-radius: 12px;
        padding: 28px 24px;
        text-align: center;
        margin-top: 16px;
        color: #000000 !important;
    }

    /* Kartu rekomendasi Customer Treatment */
    .treatment-card {
        background-color: #F8FAFC;
        border: 1px solid #CBD5E1;
        border-left: 5px solid #1D4ED8;
        border-radius: 10px;
        padding: 18px 20px;
        margin-bottom: 16px;
        color: #000000 !important;
    }
    .treatment-card h4 {
        margin-top: 0;
        margin-bottom: 8px;
        color: #000000 !important;
        font-weight: 700;
    }
    .treatment-card p, .treatment-card li {
        color: #000000 !important;
        font-size: 0.95rem;
        line-height: 1.55;
    }

    /* Tabel HTML terang dengan tulisan hitam */
    table.custom-table {
        width: 100%;
        border-collapse: collapse;
        margin-top: 8px;
        margin-bottom: 16px;
        font-size: 0.9rem;
        background-color: #FFFFFF;
        color: #000000;
    }
    table.custom-table th {
        background-color: #F1F5F9;
        color: #000000 !important;
        font-weight: 700;
        text-align: left;
        padding: 10px 12px;
        border: 1px solid #CBD5E1;
    }
    table.custom-table td {
        padding: 9px 12px;
        border: 1px solid #E2E8F0;
        color: #000000 !important;
        background-color: #FFFFFF;
    }
    table.custom-table tr:nth-child(even) td {
        background-color: #F8FAFC;
    }

    /* Tombol download & aksi */
    .stDownloadButton button, .stButton button {
        background-color: #0F1E36 !important;
        color: #FFFFFF !important;
        border-radius: 8px !important;
        border: none !important;
        font-weight: 600 !important;
    }
    .stDownloadButton button p, .stButton button p {
        color: #FFFFFF !important;
    }

    /* Input teks & selectbox */
    input, select, textarea, [data-baseweb="select"] > div {
        color: #000000 !important;
        background-color: #FFFFFF !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# FUNGSI PREPROCESSING DATA MENTAH -> RFM -> K-MEANS (k = 3)
# ==============================================================================
BULAN_ID = {
    "jan": "01", "januari": "01",
    "feb": "02", "peb": "02", "februari": "02",
    "mar": "03", "maret": "03",
    "apr": "04", "april": "04",
    "mei": "05", "may": "05",
    "jun": "06", "juni": "06",
    "jul": "07", "juli": "07",
    "agu": "08", "ags": "08", "aug": "08", "agustus": "08",
    "sep": "09", "sept": "09", "september": "09",
    "okt": "10", "oct": "10", "oktober": "10",
    "nov": "11", "nop": "11", "november": "11",
    "des": "12", "dec": "12", "desember": "12",
}

SHIPPER_MAP = {
    "WINGS": "WINGS SURYA",
    "ALP": "ALP PETRO",
    "TPC": "TPC INDO",
    "ECO PRIMA": "ECO PRIMA ENERGI",
}

def parse_tanggal_py(val, tahun_default=None):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, float) and np.isnan(val):
        return None

    dt = None
    if isinstance(val, datetime):
        dt = val
    elif isinstance(val, (pd.Timestamp, np.datetime64)):
        ts = pd.to_datetime(val, errors="coerce")
        dt = None if pd.isna(ts) else ts.to_pydatetime()
    elif isinstance(val, (int, float, np.number)):
        num = float(val)
        if 40000 <= num <= 55000:
            ts = pd.to_datetime(num, unit="D", origin="1899-12-30", errors="coerce")
            dt = None if pd.isna(ts) else ts.to_pydatetime()
        else:
            ts = pd.to_datetime(str(int(num)), format="%Y%m%d", errors="coerce")
            dt = None if pd.isna(ts) else ts.to_pydatetime()
    else:
        s = str(val).strip().lower()
        if not s or s in ["nan", "nat", "none", "-"]:
            return None
        if re.fullmatch(r"\d{5}(\.0+)?", s):
            num = float(s)
            if 40000 <= num <= 55000:
                ts = pd.to_datetime(num, unit="D", origin="1899-12-30", errors="coerce")
                return None if pd.isna(ts) else ts.to_pydatetime()
        for k, v in BULAN_ID.items():
            s = re.sub(rf"\b{k}\b", v, s)
        ts = pd.to_datetime(s, dayfirst=True, errors="coerce")
        dt = None if pd.isna(ts) else ts.to_pydatetime()

    if dt is not None and tahun_default is not None:
        if dt.year < 2000 or dt.year > 2100:
            try:
                dt = dt.replace(year=int(tahun_default))
            except ValueError:
                pass
    return dt

def parse_nominal_py(val):
    if val is None or isinstance(val, bool):
        return None
    if isinstance(val, (int, float, np.number)):
        f = float(val)
        return None if np.isnan(f) else f
    s = str(val).strip()
    s = re.sub(r"(?i)rp\.?\s*", "", s).replace(" ", "")
    if not s or s.lower() in ["nan", "none", "-"]:
        return None
    if "," in s and "." in s:
        if s.rfind
