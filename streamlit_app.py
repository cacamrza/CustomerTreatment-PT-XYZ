import io
import re
from datetime import datetime, date
import numpy as np
import pandas as pd
import openpyxl
import streamlit as st
import plotly.express as px
import plotly.graph_objects as go
from sklearn.preprocessing import MinMaxScaler
from sklearn.cluster import KMeans
from sklearn.metrics import silhouette_score

# ==============================================================================
# KONFIGURASI HALAMAN
# ==============================================================================
st.set_page_config(
    page_title="PT. XYZ | Enterprise Customer Intelligence",
    page_icon="🚢",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ==============================================================================
# CSS CUSTOM: EXECUTIVE CORPORATE THEME (PUTIH BERSIH, TEKS HITAM TAJAM, NAVY ACCENT)
# ==============================================================================
st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Plus+Jakarta+Sans:wght@400;500;600;700;800&display=swap');

    html, body, [class*="css"] {
        font-family: 'Plus Jakarta Sans', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif !important;
    }

    .stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], .main {
        background-color: #F8FAFC !important;
        color: #000000 !important;
    }

    .block-container {
        padding-top: 1.8rem !important;
        padding-bottom: 3rem !important;
        max-width: 1320px !important;
    }

    [data-testid="stHeader"] {
        background-color: rgba(248, 250, 252, 0.85) !important;
        backdrop-filter: blur(8px);
    }

    /* Seluruh teks utama berwarna hitam pekat agar tajam & formal */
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

    /* Sidebar Executive Navy */
    [data-testid="stSidebar"] {
        background: linear-gradient(180deg, #0B192C 0%, #10243E 100%) !important;
        border-right: 1px solid #1E3A5F;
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

    /* Styling Radio Navigasi di Sidebar menjadi Tombol Menu Modern */
    [data-testid="stSidebar"] [role="radiogroup"] {
        gap: 8px;
    }
    [data-testid="stSidebar"] [role="radiogroup"] label {
        background-color: rgba(255, 255, 255, 0.04);
        border: 1px solid rgba(255, 255, 255, 0.08);
        border-radius: 10px;
        padding: 10px 14px !important;
        transition: all 0.2s ease;
    }
    [data-testid="stSidebar"] [role="radiogroup"] label:hover {
        background-color: rgba(255, 255, 255, 0.12);
        border-color: rgba(255, 255, 255, 0.25);
    }

    .sidebar-brand-box {
        background: rgba(255, 255, 255, 0.06);
        border: 1px solid rgba(255, 255, 255, 0.12);
        border-radius: 12px;
        padding: 16px 16px;
        margin-bottom: 12px;
    }
    .sidebar-info-box {
        background-color: rgba(15, 39, 68, 0.9);
        border: 1px solid #264873;
        border-left: 4px solid #38BDF8;
        border-radius: 10px;
        padding: 14px 16px;
        margin-top: 12px;
        font-size: 0.86rem;
        line-height: 1.55;
        color: #E2E8F0 !important;
    }

    /* Top Executive Banner */
    .exec-banner {
        background: linear-gradient(135deg, #FFFFFF 0%, #F1F5F9 100%);
        border: 1px solid #CBD5E1;
        border-left: 6px solid #0F1E36;
        border-radius: 14px;
        padding: 22px 26px;
        margin-bottom: 20px;
        box-shadow: 0 4px 14px rgba(15, 30, 54, 0.04);
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 12px;
    }
    .exec-badge {
        display: inline-block;
        background-color: #E0E7FF;
        color: #1E3A8A !important;
        font-size: 0.74rem;
        font-weight: 700;
        letter-spacing: 0.8px;
        text-transform: uppercase;
        padding: 4px 10px;
        border-radius: 6px;
        margin-bottom: 6px;
    }
    .exec-title {
        font-size: 1.55rem;
        font-weight: 800;
        color: #000000 !important;
        margin: 0;
        line-height: 1.25;
    }
    .exec-subtitle {
        font-size: 0.92rem;
        color: #1E293B !important;
        margin-top: 4px;
        margin-bottom: 0;
    }

    /* Section Card Wrapper */
    .section-header {
        font-size: 1.15rem;
        font-weight: 700;
        color: #000000 !important;
        margin-top: 8px;
        margin-bottom: 12px;
        padding-bottom: 8px;
        border-bottom: 2px solid #E2E8F0;
        display: flex;
        align-items: center;
        gap: 8px;
    }

    /* Area File Uploader terang dengan aksen elegan */
    [data-testid="stFileUploader"] {
        background-color: #FFFFFF !important;
        border: 1.5px dashed #64748B !important;
        border-radius: 14px !important;
        padding: 16px !important;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.03);
    }
    [data-testid="stFileUploader"] section {
        background-color: #FFFFFF !important;
    }
    [data-testid="stFileUploader"] section > div,
    [data-testid="stFileUploader"] small,
    [data-testid="stFileUploader"] span {
        color: #000000 !important;
    }
    [data-testid="stFileUploader"] button {
        background-color: #0F1E36 !important;
        color: #FFFFFF !important;
        border: none !important;
        border-radius: 8px !important;
        font-weight: 600 !important;
        padding: 6px 16px !important;
    }
    /* Chip file yang diunggah agar tetap terang & teks hitam */
    [data-testid="stFileUploaderFile"] {
        background-color: #F1F5F9 !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 8px !important;
    }
    [data-testid="stFileUploaderFileName"],
    [data-testid="stFileUploaderFileData"] small {
        color: #000000 !important;
    }

    /* Kartu KPI Eksekutif */
    .kpi-card {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #0F1E36;
        border-radius: 14px;
        padding: 20px 22px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.04);
        transition: transform 0.15s ease, box-shadow 0.15s ease;
        height: 100%;
    }
    .kpi-card:hover {
        transform: translateY(-2px);
        box-shadow: 0 8px 20px rgba(15, 23, 42, 0.07);
    }
    .kpi-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        margin-bottom: 10px;
    }
    .kpi-label {
        font-size: 0.84rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.5px;
        color: #334155 !important;
    }
    .kpi-icon {
        background-color: #F1F5F9;
        color: #0F1E36 !important;
        font-size: 1rem;
        padding: 5px 9px;
        border-radius: 8px;
        font-weight: 700;
    }
    .kpi-value {
        font-size: 1.95rem;
        font-weight: 800;
        color: #000000 !important;
        line-height: 1.15;
        margin-bottom: 6px;
    }
    .kpi-foot {
        font-size: 0.8rem;
        color: #475569 !important;
        font-weight: 500;
    }

    /* Metadata & Control Bar */
    .control-panel {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 16px 20px;
        margin-top: 12px;
        margin-bottom: 14px;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.03);
    }
    .meta-pill {
        display: inline-block;
        background-color: #F1F5F9;
        border: 1px solid #CBD5E1;
        border-radius: 8px;
        padding: 6px 12px;
        font-size: 0.84rem;
        font-weight: 600;
        color: #000000 !important;
        margin-right: 8px;
        margin-bottom: 6px;
    }

    /* Kotak status menunggu file */
    .empty-state-box {
        background-color: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-radius: 14px;
        padding: 36px 28px;
        text-align: center;
        margin-top: 18px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.03);
    }

    /* Kartu Strategi Customer Treatment */
    .treatment-card {
        background-color: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-left: 6px solid #1D4ED8;
        border-radius: 14px;
        padding: 22px 24px;
        margin-bottom: 18px;
        box-shadow: 0 4px 12px rgba(15, 23, 42, 0.04);
    }
    .treatment-header {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 10px;
        margin-bottom: 12px;
        padding-bottom: 10px;
        border-bottom: 1px solid #E2E8F0;
    }
    .treatment-title {
        font-size: 1.12rem;
        font-weight: 800;
        color: #000000 !important;
        margin: 0;
    }
    .treatment-badge {
        font-size: 0.82rem;
        font-weight: 700;
        padding: 5px 12px;
        border-radius: 999px;
        color: #000000 !important;
        background-color: #F1F5F9;
        border: 1px solid #CBD5E1;
    }
    .treatment-account-box {
        background-color: #F8FAFC;
        border: 1px solid #E2E8F0;
        border-radius: 8px;
        padding: 10px 14px;
        font-size: 0.88rem;
        margin-bottom: 12px;
        color: #000000 !important;
    }
    .treatment-card p, .treatment-card li {
        color: #000000 !important;
        font-size: 0.94rem;
        line-height: 1.6;
    }

    /* Tabel HTML Corporate dengan tulisan hitam */
    table.custom-table {
        width: 100%;
        border-collapse: separate;
        border-spacing: 0;
        margin-top: 6px;
        margin-bottom: 16px;
        font-size: 0.88rem;
        background-color: #FFFFFF;
        color: #000000;
        border: 1px solid #CBD5E1;
        border-radius: 10px;
        overflow: hidden;
    }
    table.custom-table th {
        background-color: #0F1E36;
        color: #FFFFFF !important;
        font-weight: 700;
        text-align: left;
        padding: 11px 14px;
        border-bottom: 1px solid #1E3A5F;
        letter-spacing: 0.3px;
    }
    table.custom-table td {
        padding: 10px 14px;
        border-bottom: 1px solid #E2E8F0;
        color: #000000 !important;
        background-color: #FFFFFF;
    }
    table.custom-table tr:last-child td {
        border-bottom: none;
    }
    table.custom-table tr:nth-child(even) td {
        background-color: #F8FAFC;
    }
    table.custom-table tr:hover td {
        background-color: #EFF6FF;
    }

    /* Tombol download & aksi */
    .stDownloadButton button, .stButton button {
        background-color: #0F1E36 !important;
        color: #FFFFFF !important;
        border-radius: 10px !important;
        border: none !important;
        font-weight: 700 !important;
        padding: 0.55rem 1.2rem !important;
        box-shadow: 0 2px 6px rgba(15, 30, 54, 0.15) !important;
    }
    .stDownloadButton button:hover, .stButton button:hover {
        background-color: #1E3A8A !important;
    }
    .stDownloadButton button p, .stButton button p {
        color: #FFFFFF !important;
    }

    /* Input teks, date_input & selectbox agar tetap terang & teks hitam */
    input, select, textarea,
    [data-baseweb="select"] > div,
    [data-baseweb="input"] > div,
    [data-testid="stDateInput"] > div > div {
        color: #000000 !important;
        background-color: #FFFFFF !important;
        border-color: #CBD5E1 !important;
        border-radius: 8px !important;
    }
    [data-testid="stDateInput"] svg {
        fill: #000000 !important;
    }

    /* Expander formal */
    [data-testid="stExpander"] {
        background-color: #FFFFFF !important;
        border: 1px solid #CBD5E1 !important;
        border-radius: 10px !important;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# FUNGSI PREPROCESSING DATA MENTAH -> RFM -> K-MEANS DINAMIS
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
    'WINGS': 'WINGS SURYA',
    'WINGS SURYA (SOETTA)': 'WINGS SURYA',
    'ALP': 'ALP PETRO',
    'TPC': 'TPC INDO',
    'ECO PRIMA': 'ECO PRIMA ENERGI',
    'AKTIF': 'AKTIF INDONESIA',
    'AKTIF INDO': 'AKTIF INDONESIA',
    'CAKRAWALA': 'CAKRAWALA DINAMIS',
    'CBO (PINDAHAN APRIL)': 'CBO',
    'CV JASA PLASTIK': 'JASA PLASTIK',
    'JASA PLASTIK (PINDAHAN APRIL)': 'JASA PLASTIK',
    'DEWATA': 'DEWATA INDUSTRINDO',
    'FUGUI (SARANA)': 'FUGUI/SARANA',
    'HARMONY': 'HARMONY PILAR',
    'K LINE': 'KLINE',
    'KLINE ( DIC )': 'KLINE (DIC)',
    'KHARISMA': 'KHARISMA BARU',
    'MEKABOX': 'SURABAYA MEKABOX',
    'SBY MEKABOX': 'SURABAYA MEKABOX',
    'MOTASA': 'MOTASA INDONESIA',
    'MST JAKARTA': 'MSTJKT',
    'MST JKT': 'MSTJKT',
    'MULTI ATHA': 'MULTI ARTHA',
    'MULTI DTA': 'MULTI DUTA',
    'MULTI PACK': 'MULTIPACK',
    'PERTERNAKAN SAWO': 'PETERNAKAN SAWO',
    'PUTRA BAKTHI': 'PUTRA BHAKTI',
    'PUTRA BAKTI': 'PUTRA BHAKTI',
    'REPO SMART': 'DEPO SMART LOGISTIK INDONESIA',
    'SAMAGAT': 'SAMAGATA',
    'SUMBER ENERGY': 'SUMBER ENERGY INDUSTRY',
    'TAS CENTER': 'TAS CENTRE',
    'TIMUR INDAH': 'TIMUR INDAH STEEL',
    'TIRAS TOYOBO': 'TRIAS TOYOBO',
    'TRIAS TOYOBOYO': 'TRIAS TOYOBO',
    'TRIANUGERAH': 'TRIANUGERAH METALINDO',
    'TRI JAYA': 'TRIJAYA',
    'TRIJAYA (TAG. GARASI)': 'TRIJAYA',
    'UNGGUL': 'UNGGUL NIAGA',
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
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "." in s and len(s.split(".")[-1]) == 3:
        s = s.replace(".", "")
    elif "," in s and len(s.split(",")[-1]) == 3:
        s = s.replace(",", "")
    else:
        s = s.replace(",", ".")
    try:
        f = float(s)
        return None if np.isnan(f) else f
    except ValueError:
        return None

def standardize_shipper_py(name):
    s = str(name).upper().strip()
    s = re.sub(r"\(\s*MANUAL\s*\)", "", s)
    s = re.sub(r"\s+", " ", s).strip()
    return SHIPPER_MAP.get(s, s)

def ekstrak_baris_mentah(sheet_rows, tahun_default=None):
    hdr_idx = None
    for idx in range(min(25, len(sheet_rows))):
        row_vals = [str(x).strip().lower() if x is not None else "" for x in sheet_rows[idx]]
        has_shipper = any("shipper" in v or "pelanggan" in v or "customer" in v for v in row_vals)
        has_total = any(v == "total" or "shipping" in v for v in row_vals)
        if has_shipper and has_total:
            hdr_idx = idx
            break

    if hdr_idx is None:
        return []

    headers = [str(x).strip().lower() if x is not None else "" for x in sheet_rows[hdr_idx]]

    idx_shipper = next((i for i, cl in enumerate(headers) if "shipper" in cl or "pelanggan" in cl or "customer" in cl), None)
    idx_faktur = next((i for i, cl in enumerate(headers) if ("no" in cl and "faktur" in cl) or "invoice" in cl), None)
    idx_tgl = next((i for i, cl in enumerate(headers) if (("tgl" in cl or "tanggal" in cl) and "faktur" in cl) or "date" in cl), None)
    if idx_tgl is None:
        idx_tgl = next((i for i, cl in enumerate(headers) if "tgl" in cl or "tanggal" in cl), None)

    idx_total = next((i for i, cl in enumerate(headers) if cl == "total"), None)
    if idx_total is None:
        idx_total = next(
            (i for i, cl in enumerate(headers) if ("shipping" in cl or "tagihan" in cl) and "tgl" not in cl and "tanggal" not in cl),
            None,
        )

    if idx_shipper is None or idx_tgl is None or idx_total is None:
        return []

    min_len = max(idx_shipper, idx_tgl, idx_total) + 1
    extracted = []
    for k, r in enumerate(sheet_rows[hdr_idx + 1:]):
        if r is None or len(r) < min_len:
            continue
        val_ship = r[idx_shipper]
        val_fak = r[idx_faktur] if (idx_faktur is not None and len(r) > idx_faktur and r[idx_faktur] is not None) else f"INV-{k+1}"
        val_tgl = r[idx_tgl]
        val_tot = r[idx_total]
        extracted.append((val_ship, val_fak, val_tgl, val_tot, tahun_default))

    return extracted

@st.cache_data(show_spinner=False)
def bersihkan_data_mentah_v7(file_bytes_list):
    all_records = []
    total_sheets = 0

    for fname, fbytes in file_bytes_list:
        tahun_match = re.search(r"20\d{2}", fname)
        tahun_default = int(tahun_match.group(0)) if tahun_match else None
        fl = fname.lower()

        if fl.endswith(".csv"):
            df_csv = pd.read_csv(io.BytesIO(fbytes), header=None, dtype=str)
            total_sheets += 1
            all_records.extend(ekstrak_baris_mentah(df_csv.values.tolist(), tahun_default))
        elif fl.endswith((".xlsx", ".xlsm")):
            wb = openpyxl.load_workbook(io.BytesIO(fbytes), data_only=True, read_only=True)
            for sheet in wb.sheetnames:
                total_sheets += 1
                ws = wb[sheet]
                sheet_rows = list(ws.iter_rows(values_only=True))
                all_records.extend(ekstrak_baris_mentah(sheet_rows, tahun_default))
            wb.close()
        else:
            xls = pd.ExcelFile(io.BytesIO(fbytes))
            for sheet in xls.sheet_names:
                total_sheets += 1
                df_xls = pd.read_excel(xls, sheet_name=sheet, header=None, dtype=str)
                all_records.extend(ekstrak_baris_mentah(df_xls.values.tolist(), tahun_default))

    if not all_records:
        raise ValueError(
            "Kolom wajib (Shipper, Tgl. Faktur, dan Total) tidak ditemukan pada file yang diunggah."
        )

    # Tahap 1: Penggabungan Data Mentah
    n1 = len(all_records)
    u1 = len({str(r[0]).strip() for r in all_records if r[0] is not None and str(r[0]).strip() != ""})

    # Tahap 2: Penghapusan Baris Kosong & Rekapitulasi ('TOTAL')
    t2 = []
    for r in all_records:
        if r[0] is None or r[3] is None:
            continue
        s_str = str(r[0]).strip()
        if not s_str or s_str.lower() in ["nan", "none"]:
            continue
        if s_str.upper() in ["TOTAL", "GRAND TOTAL", "SUBTOTAL", "SHIPPER"]:
            continue
        t2.append((s_str, r[1], r[2], r[3], r[4]))
    n2 = len(t2)
    u2 = len({r[0] for r in t2})

    # Tahap 3: Penghapusan Transaksi Batal ('BATAL')
    t3 = [
        r for r in t2
        if "BATAL" not in r[0].upper() and "BATAL" not in str(r[1]).upper()
    ]
    n3 = len(t3)
    u3 = len({r[0] for r in t3})

    # Tahap 4: Standardisasi & Koreksi Tanggal Faktur
    t4 = []
    for s_str, fak, tgl_raw, tot_raw, thn in t3:
        dt = parse_tanggal_py(tgl_raw, thn)
        if dt is not None:
            t4.append((s_str, fak, dt, tot_raw))
    n4 = len(t4)
    u4 = len({r[0] for r in t4})

    # Tahap 5: Penyaringan Nilai Shipping Cost > 0
    t5 = []
    for s_str, fak, dt, tot_raw in t4:
        nom = parse_nominal_py(tot_raw)
        if nom is not None and nom > 0:
            t5.append((s_str, fak, dt, nom))
    n5 = len(t5)
    u5 = len({r[0] for r in t5})

    # Tahap 6: Standardisasi Nama Shipper & Deduplikasi
    seen = set()
    clean_rows = []
    for s_str, fak, dt, nom in t5:
        s_clean = standardize_shipper_py(s_str)
        f_clean = str(fak).strip()
        dedup_key = (s_clean, f_clean, dt.strftime("%Y-%m-%d"), nom)
        if dedup_key not in seen:
            seen.add(dedup_key)
            clean_rows.append((s_clean, f_clean, dt, nom))
            
    n6 = len(clean_rows)
    u6 = len({r[0] for r in clean_rows})

    if n6 == 0:
        raise ValueError("Tidak ada baris transaksi valid setelah proses pembersihan data.")

    df_clean = pd.DataFrame({
        "Shipper_Clean": pd.Series([r[0] for r in clean_rows], dtype="string"),
        "No_Faktur_Str": pd.Series([r[1] for r in clean_rows], dtype="string"),
        "Tgl_Clean": pd.to_datetime([r[2] for r in clean_rows]),
        "Total_Clean": pd.Series([r[3] for r in clean_rows], dtype="float64"),
    })

    tabel_prep = pd.DataFrame({
        "Tahap Data Preprocessing": [
            "1. Penggabungan Data Mentah",
            "2. Penghapusan Baris Kosong & Rekapitulasi (TOTAL)",
            "3. Penghapusan Transaksi Dibatalkan (BATAL)",
            "4. Standardisasi & Koreksi Tanggal Faktur",
            "5. Penyaringan Nilai Shipping Cost > 0",
            "6. Standardisasi Nama Shipper & Deduplikasi",
        ],
        "Jumlah Baris": [f"{x:,}".replace(",", ".") for x in [n1, n2, n3, n4, n5, n6]],
        "Shipper Unik": [f"{x:,}".replace(",", ".") for x in [u1, u2, u3, u4, u5, u6]],
    })

    return df_clean, tabel_prep, total_sheets

@st.cache_data(show_spinner=False)
def hitung_rfm_dan_clustering_v8(df_clean, tgl_acuan_date, total_sheets, mode_k="Otomatis (Silhouette Terbaik)", k_manual=3):
    tgl_acuan_ts = pd.Timestamp(tgl_acuan_date)

    df_rfm = df_clean.groupby("Shipper_Clean", as_index=False).agg(
        Tgl_Terakhir=("Tgl_Clean", "max"),
        Recency=("Tgl_Clean", lambda x: max(0, int((tgl_acuan_ts - x.max()).days))),
        Frequency=("No_Faktur_Str", "count"),
        Monetary=("Total_Clean", "sum"),
    )

    # Normalisasi Min-Max [0, 1]
    scaler = MinMaxScaler()
    rfm_scaled = scaler.fit_transform(df_rfm[["Recency", "Frequency", "Monetary"]].to_numpy(dtype=float))
    df_rfm["R_norm"] = rfm_scaled[:, 0]
    df_rfm["F_norm"] = rfm_scaled[:, 1]
    df_rfm["M_norm"] = rfm_scaled[:, 2]

    n_samples = len(df_rfm)
    if n_samples <= 2:
        k_opt = max(1, n_samples)
        km = KMeans(n_clusters=k_opt, init="k-means++", n_init=20, max_iter=300, random_state=42)
        df_rfm["Cluster_Raw"] = km.fit_predict(rfm_scaled)
        sil_score = 0.0
    elif mode_k == "Otomatis (Silhouette Terbaik)":
        max_k = min(6, n_samples - 1)
        best_k = 2
        best_sil = -1.0
        best_labels = None
        for k_try in range(2, max_k + 1):
            km_try = KMeans(n_clusters=k_try, init="k-means++", n_init=20, max_iter=300, random_state=42)
            labels_try = km_try.fit_predict(rfm_scaled)
            if len(set(labels_try)) > 1:
                sil_try = float(silhouette_score(rfm_scaled, labels_try))
                if sil_try > best_sil:
                    best_sil = sil_try
                    best_k = k_try
                    best_labels = labels_try
        k_opt = best_k
        sil_score = max(0.0, best_sil)
        df_rfm["Cluster_Raw"] = best_labels if best_labels is not None else 0
    else:
        k_opt = min(int(k_manual), n_samples)
        km = KMeans(n_clusters=k_opt, init="k-means++", n_init=20, max_iter=300, random_state=42)
        df_rfm["Cluster_Raw"] = km.fit_predict(rfm_scaled)
        sil_score = float(silhouette_score(rfm_scaled, df_rfm["Cluster_Raw"])) if n_samples > k_opt and len(set(df_rfm["Cluster_Raw"])) > 1 else 0.0

    # Urutkan klaster otomatis berdasarkan rata-rata Recency terkecil -> terbesar
    order_k = df_rfm.groupby("Cluster_Raw")["Recency"].mean().sort_values(ascending=True).index.tolist()
    kode_map = {order_k[i]: f"Cluster {i+1}" for i in range(len(order_k))}

    def label_segmen(idx, total_k):
        if total_k == 2:
            return ["Pelanggan Aktif / Utama", "Pelanggan Pasif / Berisiko"][idx]
        elif total_k == 3:
            return ["Pelanggan Utama", "Pelanggan Aktif Reguler", "Pelanggan Pasif / Berisiko"][idx]
        elif total_k == 4:
            return ["Pelanggan Utama", "Pelanggan Loyal Reguler", "Pelanggan Potensial / Berkembang", "Pelanggan Pasif / Berisiko"][idx]
        else:
            if idx == 0:
                return "Pelanggan Utama"
            elif idx == total_k - 1:
                return "Pelanggan Pasif / Berisiko"
            elif idx == 1:
                return "Pelanggan Loyal Reguler"
            else:
                return f"Pelanggan Reguler Tingkat {idx}"

    nama_map = {f"Cluster {i+1}": label_segmen(i, len(order_k)) for i in range(len(order_k))}

    df_rfm["Cluster"] = df_rfm["Cluster_Raw"].map(kode_map)
    df_rfm["Kategori_Segmen"] = df_rfm["Cluster"].map(nama_map).fillna("Segmen Pelanggan")
    df_rfm = df_rfm.sort_values(by=["Monetary", "Frequency", "Recency"], ascending=[False, False, True]).reset_index(drop=True)

    meta = {
        "total_sheets": total_sheets,
        "total_transaksi_valid": int(len(df_clean)),
        "total_shipper": int(len(df_rfm)),
        "total_monetary": float(df_clean["Total_Clean"].sum()),
        "jumlah_segmen": int(k_opt),
        "tgl_acuan": tgl_acuan_ts.strftime("%d-%m-%Y"),
        "silhouette": sil_score,
        "mode_k": mode_k,
    }
    return df_rfm, meta

def format_rupiah_singkat(nilai):
    if nilai >= 1e9:
        return f"Rp {nilai / 1e9:,.2f} M".replace(",", "X").replace(".", ",").replace("X", ".")
    elif nilai >= 1e6:
        return f"Rp {nilai / 1e6:,.1f} Jt".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"Rp {nilai:,.0f}".replace(",", ".")

def format_rupiah_penuh(nilai):
    return f"Rp {nilai:,.0f}".replace(",", ".")

def render_tabel_putih(df):
    html = df.to_html(index=False, classes="custom-table", border=0)
    st.markdown(f"<div style='overflow-x:auto;'>{html}</div>", unsafe_allow_html=True)

# ==============================================================================
# SIDEBAR NAVIGATION (EXECUTIVE CORPORATE SIDEBAR)
# ==============================================================================
with st.sidebar:
    st.markdown(
        """
        <div class="sidebar-brand-box">
            <div style="font-size:1.35rem; font-weight:800; letter-spacing:0.4px; color:#FFFFFF !important;">🚢 PT. XYZ</div>
            <div style="font-size:0.74rem; font-weight:700; letter-spacing:1.5px; color:#38BDF8 !important; margin-top:3px;">CUSTOMER INTELLIGENCE</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(
        "<p style='font-size:0.73rem; font-weight:700; letter-spacing:1.2px; color:#94A3B8 !important; margin-bottom:6px;'>NAVIGASI WORKSPACE</p>",
        unsafe_allow_html=True,
    )
    menu = st.radio(
        "Pilih Halaman",
        ["📊  Ringkasan Eksekutif", "🧩  Segmentasi Pelanggan", "🎯  Customer Treatment"],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.markdown(
        """
        <div class="sidebar-info-box">
            <div style="font-weight:700; color:#FFFFFF !important; margin-bottom:4px;">Panduan Penggunaan</div>
            Unggah buku penjualan mentah PT. XYZ untuk menjalankan pembersihan data otomatis, perhitungan model <b>RFM</b>, klasterisasi <b>K-Means</b>, serta penyusunan strategi <i>customer treatment</i>.
        </div>
        """,
        unsafe_allow_html=True,
    )

# ==============================================================================
# TOP EXECUTIVE HEADER BANNER
# ==============================================================================
st.markdown(
    """
    <div class="exec-banner">
        <div>
            <div class="exec-badge">Corporate Analytics & CRM Dashboard</div>
            <h1 class="exec-title">Customer Segmentation & Treatment Intelligence</h1>
            <p class="exec-subtitle">Sistem Otomatisasi Preprocessing Data Transaksi, Pemodelan RFM, dan Segmentasi K-Means PT. XYZ</p>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# ==============================================================================
# AREA UTAMA: UPLOAD DATA TRANSAKSI MENTAH
# ==============================================================================
st.markdown('<div class="section-header">1. Sumber Data Transaksi & Parameter Analisis</div>', unsafe_allow_html=True)

uploaded_files = st.file_uploader(
    "Unggah buku penjualan mentah PT. XYZ (format .xlsx, .xls, atau .csv — mendukung multi-file sekaligus)",
    type=["xlsx", "xlsm", "xls", "csv"],
    accept_multiple_files=True,
)

if not uploaded_files:
    st.markdown(
        """
        <div class="empty-state-box">
            <div style="font-size:2.2rem; margin-bottom:8px;">📂</div>
            <h3 style="margin-top:0; margin-bottom:8px; font-weight:800;">Menunggu Unggahan Buku Penjualan</h3>
            <p style="margin-bottom:0; max-width:680px; margin-left:auto; margin-right:auto; color:#334155 !important;">
                Silakan pilih satu atau beberapa file laporan transaksi mentah pada area di atas.<br>
                Sistem akan menjalankan <b>6 tahap pembersihan data</b>, membangun matriks <b>Recency–Frequency–Monetary (RFM)</b>, dan memetakan pelanggan ke dalam segmen strategis.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

try:
    with st.spinner("Memproses buku penjualan mentah, membersihkan anomali, dan menghitung matriks RFM..."):
        file_payload = [(f.name, f.getvalue()) for f in uploaded_files]
        df_clean, tabel_prep, total_sheets = bersihkan_data_mentah_v7(file_payload)
        nama_dataset = ", ".join([f.name for f in uploaded_files])
except Exception as e:
    st.error(f"Gagal memproses file mentah: {e}")
    st.stop()

# Panel Kontrol Parameter RFM & Status Data
st.markdown('<div class="control-panel">', unsafe_allow_html=True)
col_tgl1, col_k, col_tgl2 = st.columns([1.05, 1.15, 2.1])
with col_tgl1:
    default_tgl_acuan = df_clean["Tgl_Clean"].max().date()
    tgl_acuan_input = st.date_input(
        "Tanggal Acuan RFM:",
        value=default_tgl_acuan,
        format="DD/MM/YYYY",
        help="Ubah tanggal acuan ini untuk menghitung ulang nilai Recency secara real-time.",
    )

with col_k:
    mode_k = st.selectbox(
        "Penentuan Jumlah Cluster:",
        ["Otomatis (Silhouette Terbaik)", "Atur Jumlah Cluster Manual"],
        help="Secara default sistem mencari jumlah cluster terbaik berdasarkan nilai Silhouette Score tertinggi (2–6 cluster), atau Anda dapat mengaturnya secara manual.",
    )
    k_manual = 3
    if mode_k == "Atur Jumlah Cluster Manual":
        max_slider = max(2, min(8, int(df_clean["Shipper_Clean"].nunique())))
        k_manual = st.number_input("Jumlah Cluster (k):", min_value=2, max_value=max_slider, value=min(3, max_slider), step=1)

df_rfm, meta = hitung_rfm_dan_clustering_v8(df_clean, tgl_acuan_input, total_sheets, mode_k=mode_k, k_manual=k_manual)

with col_tgl2:
    st.markdown(
        f"""
        <div style="padding-top:4px;">
            <div style="font-size:0.82rem; font-weight:700; color:#334155 !important; margin-bottom:8px; text-transform:uppercase; letter-spacing:0.4px;">Status Pemrosesan & Kualitas Klaster</div>
            <span class="meta-pill">✅ {meta['total_sheets']} Sheet Terbaca</span>
            <span class="meta-pill">🧾 {meta['total_transaksi_valid']:,} Transaksi Valid</span>
            <span class="meta-pill">🏢 {meta['total_shipper']} Shipper Unik</span>
            <span class="meta-pill">📅 Acuan RFM: {meta['tgl_acuan']}</span>
            <span class="meta-pill">🎯 {meta['jumlah_segmen']} Cluster Terbentuk</span>
            <span class="meta-pill">📐 Silhouette Score: {meta['silhouette']:.4f}</span>
            <div style="font-size:0.82rem; color:#475569 !important; margin-top:6px;"><b>File aktif:</b> {nama_dataset}</div>
        </div>
        """.replace(",", "."),
        unsafe_allow_html=True,
    )
st.markdown("</div>", unsafe_allow_html=True)

with st.expander("📋 Audit Trail: Rekapitulasi 6 Tahap Data Preprocessing (Data Mentah → Siap RFM)", expanded=False):
    render_tabel_putih(tabel_prep)

# ==============================================================================
# HALAMAN 1: RINGKASAN EKSEKUTIF
# ==============================================================================
if menu == "📊  Ringkasan Eksekutif":
    st.markdown('<div class="section-header">2. Ringkasan Kinerja Pelanggan & Kontribusi Segmen</div>', unsafe_allow_html=True)

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f"""
            <div class="kpi-card" style="border-top-color:#0F1E36;">
                <div class="kpi-top">
                    <span class="kpi-label">Total Pelanggan</span>
                    <span class="kpi-icon">🏢</span>
                </div>
                <div class="kpi-value">{meta['total_shipper']:,}</div>
                <div class="kpi-foot">Shipper unik terverifikasi</div>
            </div>
            """.replace(",", "."),
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="kpi-card" style="border-top-color:#2563EB;">
                <div class="kpi-top">
                    <span class="kpi-label">Transaksi Valid</span>
                    <span class="kpi-icon">🧾</span>
                </div>
                <div class="kpi-value">{meta['total_transaksi_valid']:,}</div>
                <div class="kpi-foot">Faktur bersih setelah deduplikasi</div>
            </div>
            """.replace(",", "."),
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""
            <div class="kpi-card" style="border-top-color:#059669;">
                <div class="kpi-top">
                    <span class="kpi-label">Total Shipping Cost</span>
                    <span class="kpi-icon">💰</span>
                </div>
                <div class="kpi-value">{format_rupiah_singkat(meta['total_monetary'])}</div>
                <div class="kpi-foot">{format_rupiah_penuh(meta['total_monetary'])}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""
            <div class="kpi-card" style="border-top-color:#D97706;">
                <div class="kpi-top">
                    <span class="kpi-label">Segmen Terbentuk</span>
                    <span class="kpi-icon">🎯</span>
                </div>
                <div class="kpi-value">{meta['jumlah_segmen']} Cluster</div>
                <div class="kpi-foot">Silhouette Score: {meta['silhouette']:.4f}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )

    st.markdown("<br>", unsafe_allow_html=True)

    ringkasan_cluster = (
        df_rfm.groupby(["Cluster", "Kategori_Segmen"])
        .agg(
            Jumlah_Pelanggan=("Shipper_Clean", "count"),
            Total_Pendapatan=("Monetary", "sum"),
        )
        .reset_index()
        .sort_values("Cluster")
    )
    ringkasan_cluster["Label_Lengkap"] = ringkasan_cluster["Cluster"] + " (" + ringkasan_cluster["Kategori_Segmen"] + ")"

    palette_korporat = ["#1D4ED8", "#EA580C", "#059669", "#7C3AED", "#0891B2", "#DC2626", "#D97706", "#4F46E5"]
    clusters_sorted = sorted(ringkasan_cluster["Cluster"].unique().tolist(), key=lambda x: int(x.split()[-1]))
    color_map = {c: palette_korporat[i % len(palette_korporat)] for i, c in enumerate(clusters_sorted)}

    col_left, col_right = st.columns(2)

    with col_left:
        st.markdown("#### Proporsi Jumlah Pelanggan per Segmen")
        fig_pie = px.pie(
            ringkasan_cluster,
            names="Cluster",
            values="Jumlah_Pelanggan",
            color="Cluster",
            color_discrete_map=color_map,
            hole=0.52,
        )
        fig_pie.update_traces(
            textposition="inside",
            textinfo="percent+label",
            textfont=dict(color="#FFFFFF", size=13, family="Plus Jakarta Sans"),
            marker=dict(line=dict(color="#FFFFFF", width=2)),
        )
        fig_pie.update_layout(
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            font=dict(color="#000000", size=13, family="Plus Jakarta Sans"),
            legend=dict(orientation="h", yanchor="bottom", y=-0.15, xanchor="center", x=0.5, font=dict(color="#000000")),
            margin=dict(t=20, b=40, l=20, r=20),
            annotations=[dict(text=f"<b>{meta['total_shipper']}</b><br>Shipper", x=0.5, y=0.5, font_size=15, font_color="#000000", showarrow=False)],
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    with col_right:
        st.markdown("#### Perbandingan Jumlah Pelanggan per Cluster")
        fig_bar = px.bar(
            ringkasan_cluster,
            x="Cluster",
            y="Jumlah_Pelanggan",
            color="Cluster",
            color_discrete_map=color_map,
            text="Jumlah_Pelanggan",
        )
        fig_bar.update_traces(
            textposition="outside",
            textfont=dict(color="#000000", size=13, family="Plus Jakarta Sans"),
            width=0.48,
        )
        fig_bar.update_layout(
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            font=dict(color="#000000", size=13, family="Plus Jakarta Sans"),
            showlegend=False,
            xaxis=dict(
                title=dict(text="Segmen Cluster", font=dict(color="#000000", size=13)),
                tickfont=dict(color="#000000", size=12),
                showgrid=False,
            ),
            yaxis=dict(
                title=dict(text="Jumlah Pelanggan (Shipper)", font=dict(color="#000000", size=13)),
                tickfont=dict(color="#000000", size=12),
                gridcolor="#E2E8F0",
                range=[0, ringkasan_cluster["Jumlah_Pelanggan"].max() * 1.18],
            ),
            margin=dict(t=25, b=30, l=20, r=20),
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    st.markdown("#### Kontribusi Pendapatan (Shipping Cost) per Segmen")
    ringkasan_cluster["Pendapatan_Miliar"] = ringkasan_cluster["Total_Pendapatan"] / 1e9
    ringkasan_cluster["Persen_Pendapatan"] = ringkasan_cluster["Total_Pendapatan"] / ringkasan_cluster["Total_Pendapatan"].sum() * 100
    ringkasan_cluster["Label_Bar"] = ringkasan_cluster.apply(
        lambda r: f"Rp {r['Pendapatan_Miliar']:.2f} M ({r['Persen_Pendapatan']:.1f}%)", axis=1
    )

    fig_rev = px.bar(
        ringkasan_cluster,
        x="Cluster",
        y="Pendapatan_Miliar",
        color="Cluster",
        color_discrete_map=color_map,
        text="Label_Bar",
    )
    fig_rev.update_traces(
        textposition="outside",
        textfont=dict(color="#000000", size=13, family="Plus Jakarta Sans"),
        width=0.45,
    )
    fig_rev.update_layout(
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(color="#000000", size=13, family="Plus Jakarta Sans"),
        showlegend=False,
        xaxis=dict(
            title=dict(text="Segmen Cluster", font=dict(color="#000000", size=13)),
            tickfont=dict(color="#000000", size=12),
            showgrid=False,
        ),
        yaxis=dict(
            title=dict(text="Total Pendapatan (Miliar Rupiah)", font=dict(color="#000000", size=13)),
            tickfont=dict(color="#000000", size=12),
            gridcolor="#E2E8F0",
            range=[0, ringkasan_cluster["Pendapatan_Miliar"].max() * 1.2],
        ),
        margin=dict(t=25, b=30, l=20, r=20),
    )
    st.plotly_chart(fig_rev, use_container_width=True)

# ==============================================================================
# HALAMAN 2: SEGMENTASI PELANGGAN
# ==============================================================================
elif menu == "🧩  Segmentasi Pelanggan":
    st.markdown('<div class="section-header">2. Profil Karakteristik & Hasil Segmentasi Pelanggan</div>', unsafe_allow_html=True)

    profil_cluster = (
        df_rfm.groupby(["Cluster", "Kategori_Segmen"])
        .agg(
            Jumlah_Shipper=("Shipper_Clean", "count"),
            Rata_Rata_Recency_Hari=("Recency", "mean"),
            Rata_Rata_Frequency=("Frequency", "mean"),
            Rata_Rata_Monetary_Rp=("Monetary", "mean"),
            Total_Monetary_Rp=("Monetary", "sum"),
        )
        .reset_index()
        .sort_values("Cluster")
    )
    profil_cluster["Proporsi_Pendapatan (%)"] = (
        profil_cluster["Total_Monetary_Rp"] / profil_cluster["Total_Monetary_Rp"].sum() * 100
    ).round(2)

    profil_tampil = profil_cluster.copy()
    profil_tampil["Rata_Rata_Recency_Hari"] = profil_tampil["Rata_Rata_Recency_Hari"].map(lambda x: f"{x:,.2f} hari".replace(",", "."))
    profil_tampil["Rata_Rata_Frequency"] = profil_tampil["Rata_Rata_Frequency"].map(lambda x: f"{x:,.2f}x".replace(",", "."))
    profil_tampil["Rata_Rata_Monetary_Rp"] = profil_tampil["Rata_Rata_Monetary_Rp"].map(format_rupiah_penuh)
    profil_tampil["Total_Monetary_Rp"] = profil_tampil["Total_Monetary_Rp"].map(format_rupiah_penuh)
    profil_tampil["Proporsi_Pendapatan (%)"] = profil_tampil["Proporsi_Pendapatan (%)"].map(lambda x: f"{x:.2f}%")
    profil_tampil.columns = [
        "Cluster",
        "Kategori Segmen",
        "Jumlah Shipper",
        "Rata-Rata Recency",
        "Rata-Rata Frequency",
        "Rata-Rata Monetary",
        "Total Monetary",
        "Kontribusi Omzet",
    ]

    st.markdown("#### Ringkasan Profil Pusat Klaster (Centroid Karakteristik)")
    render_tabel_putih(profil_tampil)

    st.markdown("#### Direktori Hasil Segmentasi Seluruh Shipper")
    col_f1, col_f2 = st.columns([1, 2])
    with col_f1:
        pilih_cluster = st.selectbox(
            "Filter Segmen Cluster:",
            ["Semua Cluster"] + sorted(df_rfm["Cluster"].unique().tolist()),
        )
    with col_f2:
        cari_nama = st.text_input("Pencarian Nama Pelanggan (Shipper):", placeholder="Masukkan nama perusahaan atau kata kunci...")

    df_tampil = df_rfm.copy()
    if pilih_cluster != "Semua Cluster":
        df_tampil = df_tampil[df_tampil["Cluster"] == pilih_cluster]
    if cari_nama.strip():
        df_tampil = df_tampil[df_tampil["Shipper_Clean"].str.contains(cari_nama.strip().upper(), na=False)]

    df_tampil_fmt = pd.DataFrame({
        "Nama Shipper": df_tampil["Shipper_Clean"],
        "Transaksi Terakhir": df_tampil["Tgl_Terakhir"].dt.strftime("%d-%m-%Y"),
        "Recency (Hari)": df_tampil["Recency"],
        "Frequency": df_tampil["Frequency"],
        "Monetary (Rp)": df_tampil["Monetary"].map(format_rupiah_penuh),
        "R (Norm)": df_tampil["R_norm"].round(4),
        "F (Norm)": df_tampil["F_norm"].round(4),
        "M (Norm)": df_tampil["M_norm"].round(4),
        "Cluster": df_tampil["Cluster"],
        "Kategori Segmen": df_tampil["Kategori_Segmen"],
    })
    render_tabel_putih(df_tampil_fmt)

    # Ekspor Excel Multi-Sheet Profesional
    kolom_export = [
        "Shipper_Clean",
        "Tgl_Terakhir",
        "Recency",
        "Frequency",
        "Monetary",
        "R_norm",
        "F_norm",
        "M_norm",
        "Cluster",
        "Kategori_Segmen",
    ]
    buffer_excel = io.BytesIO()
    df_export = df_rfm.copy()
    df_export["Tgl_Terakhir"] = df_export["Tgl_Terakhir"].dt.strftime("%d-%m-%Y")
    with pd.ExcelWriter(buffer_excel, engine="openpyxl") as writer:
        tabel_prep.to_excel(writer, sheet_name="1_Data_Preprocessing", index=False)
        profil_cluster.to_excel(writer, sheet_name="2_Profil_Cluster", index=False)
        df_export[kolom_export].to_excel(writer, sheet_name="3_Hasil_Segmentasi_RFM", index=False)

    st.download_button(
        label="📥 Unduh Laporan Lengkap Preprocessing & Segmentasi (.xlsx)",
        data=buffer_excel.getvalue(),
        file_name=f"Laporan_Segmentasi_RFM_PT_XYZ_{meta['tgl_acuan']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# HALAMAN 3: CUSTOMER TREATMENT
# ==============================================================================
elif menu == "🎯  Customer Treatment":
    st.markdown('<div class="section-header">2. Ide Perlakuan Pelanggan (Customer Treatment) PT. XYZ</div>', unsafe_allow_html=True)
    st.markdown(
        "Supaya gampang dipraktikkan di lapangan, berikut cara memperlakukan tiap kelompok pelanggan berdasarkan kebiasaan order mereka dan kondisi operasional pengiriman kontainer 20' maupun 40' di PT. XYZ."
    )

    stat_c = (
        df_rfm.groupby(["Cluster", "Kategori_Segmen"])
        .agg(
            jml=("Shipper_Clean", "count"),
            omzet=("Monetary", "sum"),
            avg_r=("Recency", "mean"),
            avg_f=("Frequency", "mean"),
        )
        .reset_index()
    )
    stat_c["urut"] = stat_c["Cluster"].apply(lambda x: int(x.split()[-1]))
    stat_c = stat_c.sort_values("urut").reset_index(drop=True)
    total_omzet = df_rfm["Monetary"].sum()
    total_k = len(stat_c)

    border_colors = ["#1D4ED8", "#EA580C", "#059669", "#7C3AED", "#0891B2", "#DC2626"]
    badge_styles = [
        ("background-color:#DBEAFE; border-color:#93C5FD;"),
        ("background-color:#FFEDD5; border-color:#FDBA74;"),
        ("background-color:#D1FAE5; border-color:#6EE7B7;"),
        ("background-color:#EDE9FE; border-color:#C4B5FD;"),
        ("background-color:#CFFAFE; border-color:#67E8F9;"),
        ("background-color:#FEE2E2; border-color:#FCA5A5;"),
    ]

    for idx, row in stat_c.iterrows():
        kode = row["Cluster"]
        kategori = row["Kategori_Segmen"]
        jml = int(row["jml"])
        pct = (row["omzet"] / total_omzet * 100) if total_omzet > 0 else 0.0
        avg_r = row["avg_r"]
        daftar_top = ", ".join(df_rfm[df_rfm["Cluster"] == kode]["Shipper_Clean"].head(5).tolist())
        b_col = border_colors[idx % len(border_colors)]
        b_sty = badge_styles[idx % len(badge_styles)]

        if idx == 0:
            subjudul = f"{kode} — {kategori} (Pelanggan Paling Setia & Paling Besar)"
            label_akun = "Siapa saja mereka?"
            inti = "Dijaga betul-betul jangan sampai kabur ke jasa ekspedisi lain, karena pemasukan utama perusahaan datang dari kelompok ini."
            poin_html = """
                <li><b>Kasih PIC (Orang Khusus) yang Gampang Dihubungi:</b> Siapkan satu staf khusus yang selalu siap sedia kalau mereka butuh bantuan soal jadwal truk atau ada kendala mendadak di lapangan.</li>
                <li><b>Dahulukan Truk & Kontainer untuk Mereka:</b> Pastikan stok truk dan kontainer ukuran 20 <i>feet</i> maupun 40 <i>feet</i> selalu aman buat mereka, apalagi pas lagi ramai-ramainya pengiriman di bulan Mei, Juli, dan Desember.</li>
                <li><b>Truk Datang Pagi & Dokumen Cepat Beres:</b> Usahakan truk sudah sampai di pabrik sebelum jam 07.00 pagi biar bongkar-muat lancar, dan bantu urus dokumen bea cukai (seperti SPPB atau E-COO) secepat mungkin.</li>
                <li><b>Tawarkan Kontrak Harga Tahunan & Tagihan yang Rapi:</b> Beri kepastian harga lewat kontrak tahunan supaya mereka tenang, ditambah catatan tagihan bulanan yang jelas dan gampang dicek bagian keuangan mereka.</li>
            """
        elif idx == total_k - 1:
            subjudul = f"{kode} — {kategori} (Sudah Lama Tidak Order)"
            label_akun = "Pelanggan Lama yang Dulu Ordernya Besar:"
            inti = "Ajak mereka balik order lagi tanpa keluar banyak biaya operasional dan tenaga sales."
            poin_html = """
                <li><b>Tawarkan Harga Promo Rute Balik via WhatsApp/Email:</b> Kirim penawaran harga spesial lewat WhatsApp resmi atau email dengan memanfaatkan truk yang kebetulan kosong saat perjalanan balik di area Surabaya, Sidoarjo, Gresik, Mojokerto, dan Pasuruan.</li>
                <li><b>Telepon Langsung 10–15 Mantan Pelanggan Terbesar:</b> Hubungi pelanggan lama yang dulu transaksinya paling besar untuk ngobrol santai—tanyakan apakah dulu ada kendala harga, jadwal truk, atau memang pengiriman mereka sedang musiman.</li>
                <li><b>Sales Datang ke Lokasi Kalau Sudah Ada Respons:</b> Supaya hemat waktu dan bensin, tim sales cukup mengunjungi pelanggan yang memang membalas pesan promo atau minta dibuatkan penawaran harga.</li>
            """
        else:
            subjudul = f"{kode} — {kategori} (Pelanggan Rutin yang Masih Bisa Ditingkatkan)"
            label_akun = "Contoh Pelanggan Teratas:"
            inti = "Mereka sudah pernah dan cukup rutin pakai jasa kita, jadi tugas kita bikin mereka makin sering kirim barang dan mau coba layanan kita yang lain."
            poin_html = """
                <li><b>Kasih Diskon Kalau Pengirimannya Nambah:</b> Beri potongan harga bertahap kalau dalam 3 bulan jumlah pengiriman mereka naik dibanding sebelumnya.</li>
                <li><b>Tawarkan Paket Lengkap (Truk + Urus Dokumen):</b> Kalau selama ini mereka cuma sewa truknya saja, tawarkan sekalian jasa pengurusan dokumen ekspor-impor biar mereka tidak perlu repot mengurus di tempat lain.</li>
                <li><b>Ajak Pakai Rute Sekalian Jalan:</b> Kalau mereka biasanya cuma kirim barang impor, tawarkan juga layanan untuk ekspor atau pakai kontainer arah balik dengan harga yang lebih bersahabat.</li>
                <li><b>Rutin Sapa Sebulan Sekali:</b> Hubungi mereka minimal sebulan sekali—terutama menjelang bulan-bulan sibuk—untuk menanyakan rencana pengiriman berikutnya sebelum mereka cari vendor lain.</li>
            """

        st.markdown(
            f"""
            <div class="treatment-card" style="border-left-color: {b_col};">
                <div class="treatment-header">
                    <h4 class="treatment-title">{subjudul}</h4>
                    <span class="treatment-badge" style="{b_sty}">{jml} Perusahaan • Sumbang {pct:.2f}% Pemasukan • Terakhir Order Rata-Rata {avg_r:.1f} Hari Lalu</span>
                </div>
                <div class="treatment-account-box"><b>{label_akun}</b> {daftar_top}</div>
                <p><b>Intinya harus ngapain?</b> {inti}</p>
                <ul>{poin_html}</ul>
            </div>
            """,
            unsafe_allow_html=True,
        )
