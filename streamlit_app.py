import io
import re
from datetime import datetime, date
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

    /* Input teks, date_input & selectbox */
    input, select, textarea, [data-baseweb="select"] > div, [data-baseweb="input"] > div {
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
def bersihkan_data_mentah_v6(file_bytes_list):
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
        if re.search(r"\bTOTAL\b|SHIPPER", s_str.upper()):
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
        dedup_key = (s_clean, f_clean, dt.strftime("%Y-%m-%d"), round(nom, 2))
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
        "Tahap Preprocessing": [
            "1. Penggabungan Data Mentah",
            "2. Penghapusan Baris Kosong & TOTAL",
            "3. Penghapusan Transaksi BATAL",
            "4. Standardisasi & Koreksi Tanggal Faktur",
            "5. Filter Shipping Cost > 0",
            "6. Standardisasi Nama Shipper & Deduplikasi",
        ],
        "Jumlah Baris Data": [n1, n2, n3, n4, n5, n6],
        "Shipper Unik": [u1, u2, u3, u4, u5, u6],
    })

    return df_clean, tabel_prep, total_sheets

@st.cache_data(show_spinner=False)
def hitung_rfm_dan_clustering_v6(df_clean, tgl_acuan_date, total_sheets):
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

    # K-Means Clustering (k = 3)
    k_opt = min(3, len(df_rfm))
    km = KMeans(n_clusters=k_opt, init="k-means++", n_init=20, max_iter=300, random_state=42)
    df_rfm["Cluster_Raw"] = km.fit_predict(rfm_scaled)
    sil_score = float(silhouette_score(rfm_scaled, df_rfm["Cluster_Raw"])) if len(df_rfm) > k_opt else 0.0

    # Urutkan klaster otomatis berdasarkan rata-rata Recency terkecil -> terbesar
    order_k = df_rfm.groupby("Cluster_Raw")["Recency"].mean().sort_values(ascending=True).index.tolist()
    kode_map = {order_k[i]: f"Cluster {i+1}" for i in range(len(order_k))}
    nama_map = {
        "Cluster 1": "Pelanggan Utama",
        "Cluster 2": "Pelanggan Aktif Reguler",
        "Cluster 3": "Pelanggan Pasif / Berisiko",
    }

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
    }
    return df_rfm, meta

def format_rupiah_singkat(nilai):
    if nilai >= 1e9:
        return f"Rp {nilai / 1e9:,.2f} M".replace(",", "X").replace(".", ",").replace("X", ".")
    elif nilai >= 1e6:
        return f"Rp {nilai / 1e6:,.1f} Jt".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"Rp {nilai:,.0f}".replace(",", ".")

def render_tabel_putih(df):
    html = df.to_html(index=False, classes="custom-table", border=0)
    st.markdown(f"<div style='overflow-x:auto;'>{html}</div>", unsafe_allow_html=True)

# ==============================================================================
# SIDEBAR NAVIGATION
# ==============================================================================
with st.sidebar:
    st.markdown("## 🚚 PT. XYZ")
    st.markdown(
        "<p style='font-size:0.8rem; letter-spacing:1.2px; color:#94A3B8 !important; margin-top:-10px;'>CUSTOMER INTELLIGENCE</p>",
        unsafe_allow_html=True,
    )
    st.markdown("---")
    st.markdown(
        "<p style='font-size:0.78rem; font-weight:700; letter-spacing:1px; color:#CBD5E1 !important;'>WORKSPACE</p>",
        unsafe_allow_html=True,
    )
    menu = st.radio(
        "Pilih Halaman",
        ["Ringkasan", "Segmentasi Pelanggan", "Customer Treatment"],
        label_visibility="collapsed",
    )
    st.markdown("---")
    st.markdown(
        """
        <div class="sidebar-info-box">
            Unggah file Excel transaksi mentah PT XYZ untuk menjalankan pembersihan data otomatis, perhitungan RFM, segmentasi K-Means, dan rekomendasi <i>customer treatment</i>.
        </div>
        """,
        unsafe_allow_html=True,
    )

# ==============================================================================
# AREA UTAMA: UPLOAD DATA TRANSAKSI MENTAH
# ==============================================================================
st.markdown("## Upload Data Transaksi")

uploaded_files = st.file_uploader(
    "Pilih file Excel mentah atau CSV (dapat mengunggah 1 atau beberapa file sekaligus)",
    type=["xlsx", "xlsm", "xls", "csv"],
    accept_multiple_files=True,
)

if not uploaded_files:
    st.markdown(
        """
        <div class="empty-state-box">
            <h3 style="margin-top:0;">Belum Ada File Data Transaksi yang Diunggah</h3>
            <p style="margin-bottom:0;">
                Silakan unggah file Excel laporan penjualan mentah (format <b>.xlsx</b>, <b>.xls</b>, atau <b>.csv</b>) pada kotak di atas.<br>
                Sistem akan otomatis melakukan <b>Data Preprocessing</b>, membangun <b>Model RFM</b>, menghasilkan <b>Cluster Pelanggan</b>, dan menyusun rekomendasi <b>Customer Treatment</b>.
            </p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.stop()

try:
    with st.spinner("Sedang membersihkan data mentah dan membaca transaksi..."):
        file_payload = [(f.name, f.getvalue()) for f in uploaded_files]
        df_clean, tabel_prep, total_sheets = bersihkan_data_mentah_v6(file_payload)
        nama_dataset = ", ".join([f.name for f in uploaded_files])
except Exception as e:
    st.error(f"Gagal memproses file mentah: {e}")
    st.stop()

st.markdown(
    f"<div style='background-color:#ECFDF5; border:1px solid #6EE7B7; border-radius:8px; padding:10px 14px; color:#000000; margin-top:8px;'>"
    f"<b>Berhasil diproses:</b> {total_sheets} sheet menjadi <b>{len(df_clean):,}</b> transaksi valid dari <b>{df_clean['Shipper_Clean'].nunique()}</b> shipper unik."
    f"</div>".replace(",", "."),
    unsafe_allow_html=True,
)

# Pengaturan Tanggal Acuan RFM yang fleksibel & bisa diedit pengguna
col_tgl1, col_tgl2 = st.columns([1, 2])
with col_tgl1:
    default_tgl_acuan = df_clean["Tgl_Clean"].max().date()
    tgl_acuan_input = st.date_input(
        "Tanggal Acuan Perhitungan RFM (dapat diedit):",
        value=default_tgl_acuan,
        format="DD/MM/YYYY",
        help="Ubah tanggal acuan ini untuk menghitung ulang nilai Recency (selisih hari dari transaksi terakhir ke tanggal acuan) dan pembaruan K-Means secara otomatis.",
    )

df_rfm, meta = hitung_rfm_dan_clustering_v6(df_clean, tgl_acuan_input, total_sheets)

with col_tgl2:
    st.markdown(
        f"<div style='padding-top:30px; color:#000000; font-size:0.93rem;'>"
        f"<b>Dataset:</b> {nama_dataset}<br>"
        f"<b>Tanggal acuan RFM aktif:</b> {meta['tgl_acuan']} &nbsp;|&nbsp; <b>Silhouette Score:</b> {meta['silhouette']:.4f}"
        f"</div>",
        unsafe_allow_html=True,
    )

with st.expander("Lihat Rekapitulasi Data Preprocessing (Data Mentah -> Siap RFM)", expanded=False):
    render_tabel_putih(tabel_prep)

st.markdown("---")

# ==============================================================================
# HALAMAN 1: RINGKASAN
# ==============================================================================
if menu == "Ringkasan":
    st.markdown("## Ringkasan Analisis")

    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Total pelanggan</div>
                <div class="kpi-value">{meta['total_shipper']:,}</div>
            </div>
            """.replace(",", "."),
            unsafe_allow_html=True,
        )
    with c2:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Total transaksi valid</div>
                <div class="kpi-value">{meta['total_transaksi_valid']:,}</div>
            </div>
            """.replace(",", "."),
            unsafe_allow_html=True,
        )
    with c3:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Total shipping cost</div>
                <div class="kpi-value">{format_rupiah_singkat(meta['total_monetary'])}</div>
            </div>
            """,
            unsafe_allow_html=True,
        )
    with c4:
        st.markdown(
            f"""
            <div class="kpi-card">
                <div class="kpi-label">Jumlah segmen</div>
                <div class="kpi-value">{meta['jumlah_segmen']}</div>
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

    color_map = {
        "Cluster 1": "#2563EB",
        "Cluster 2": "#F97316",
        "Cluster 3": "#10B981",
    }

    col_left, col_right = st.columns(2)

    with col_left:
        st.markdown("### Distribusi pelanggan")
        fig_pie = px.pie(
            ringkasan_cluster,
            names="Cluster",
            values="Jumlah_Pelanggan",
            color="Cluster",
            color_discrete_map=color_map,
            hole=0.45,
        )
        fig_pie.update_traces(
            textposition="inside",
            textinfo="percent+label",
            textfont=dict(color="#000000", size=13),
        )
        fig_pie.update_layout(
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            font=dict(color="#000000", size=13),
            legend=dict(font=dict(color="#000000")),
            margin=dict(t=20, b=20, l=20, r=20),
        )
        st.plotly_chart(fig_pie, use_container_width=True)

    with col_right:
        st.markdown("### Jumlah pelanggan per cluster")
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
            textfont=dict(color="#000000", size=13),
        )
        fig_bar.update_layout(
            paper_bgcolor="#FFFFFF",
            plot_bgcolor="#FFFFFF",
            font=dict(color="#000000", size=13),
            showlegend=False,
            xaxis=dict(
                title=dict(text="Cluster", font=dict(color="#000000")),
                tickfont=dict(color="#000000"),
                gridcolor="#E2E8F0",
            ),
            yaxis=dict(
                title=dict(text="Jumlah Pelanggan", font=dict(color="#000000")),
                tickfont=dict(color="#000000"),
                gridcolor="#E2E8F0",
            ),
            margin=dict(t=30, b=20, l=20, r=20),
        )
        st.plotly_chart(fig_bar, use_container_width=True)

    st.markdown("### Kontribusi pendapatan (Shipping Cost) per cluster")
    ringkasan_cluster["Pendapatan_Miliar"] = ringkasan_cluster["Total_Pendapatan"] / 1e9
    fig_rev = px.bar(
        ringkasan_cluster,
        x="Cluster",
        y="Pendapatan_Miliar",
        color="Cluster",
        color_discrete_map=color_map,
        text=ringkasan_cluster["Pendapatan_Miliar"].apply(lambda v: f"Rp {v:.2f} M"),
    )
    fig_rev.update_traces(textposition="outside", textfont=dict(color="#000000", size=13))
    fig_rev.update_layout(
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(color="#000000", size=13),
        showlegend=False,
        xaxis=dict(
            title=dict(text="Cluster", font=dict(color="#000000")),
            tickfont=dict(color="#000000"),
        ),
        yaxis=dict(
            title=dict(text="Total Pendapatan (Miliar Rp)", font=dict(color="#000000")),
            tickfont=dict(color="#000000"),
            gridcolor="#E2E8F0",
        ),
        margin=dict(t=30, b=20, l=20, r=20),
    )
    st.plotly_chart(fig_rev, use_container_width=True)

# ==============================================================================
# HALAMAN 2: SEGMENTASI PELANGGAN
# ==============================================================================
elif menu == "Segmentasi Pelanggan":
    st.markdown("## Segmentasi Pelanggan (Model RFM & K-Means)")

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
    profil_cluster[["Rata_Rata_Recency_Hari", "Rata_Rata_Frequency"]] = profil_cluster[
        ["Rata_Rata_Recency_Hari", "Rata_Rata_Frequency"]
    ].round(2)
    profil_cluster[["Rata_Rata_Monetary_Rp", "Total_Monetary_Rp"]] = profil_cluster[
        ["Rata_Rata_Monetary_Rp", "Total_Monetary_Rp"]
    ].round(0)

    st.markdown("### Profil Karakteristik Setiap Cluster")
    render_tabel_putih(profil_cluster)

    st.markdown("### Daftar Hasil Segmentasi Seluruh Pelanggan (Shipper)")
    col_f1, col_f2 = st.columns([1, 2])
    with col_f1:
        pilih_cluster = st.selectbox(
            "Filter berdasarkan Cluster:",
            ["Semua Cluster"] + sorted(df_rfm["Cluster"].unique().tolist()),
        )
    with col_f2:
        cari_nama = st.text_input("Cari nama Shipper:", placeholder="Ketik nama pelanggan...")

    df_tampil = df_rfm.copy()
    if pilih_cluster != "Semua Cluster":
        df_tampil = df_tampil[df_tampil["Cluster"] == pilih_cluster]
    if cari_nama.strip():
        df_tampil = df_tampil[df_tampil["Shipper_Clean"].str.contains(cari_nama.strip().upper(), na=False)]

    df_tampil_fmt = df_tampil.copy()
    df_tampil_fmt["Tgl_Terakhir"] = df_tampil_fmt["Tgl_Terakhir"].dt.strftime("%d-%m-%Y")
    df_tampil_fmt[["R_norm", "F_norm", "M_norm"]] = df_tampil_fmt[["R_norm", "F_norm", "M_norm"]].round(4)

    kolom_tabel = [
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
    render_tabel_putih(df_tampil_fmt[kolom_tabel])

    buffer_excel = io.BytesIO()
    df_export = df_rfm.copy()
    df_export["Tgl_Terakhir"] = df_export["Tgl_Terakhir"].dt.strftime("%d-%m-%Y")
    with pd.ExcelWriter(buffer_excel, engine="openpyxl") as writer:
        tabel_prep.to_excel(writer, sheet_name="1_Data_Preprocessing", index=False)
        profil_cluster.to_excel(writer, sheet_name="2_Profil_Cluster", index=False)
        df_export[kolom_tabel].to_excel(writer, sheet_name="3_Hasil_Segmentasi_RFM", index=False)

    st.download_button(
        label="Download Hasil Lengkap Preprocessing & Segmentasi (.xlsx)",
        data=buffer_excel.getvalue(),
        file_name=f"Hasil_Segmentasi_RFM_{meta['tgl_acuan']}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

# ==============================================================================
# HALAMAN 3: CUSTOMER TREATMENT
# ==============================================================================
elif menu == "Customer Treatment":
    st.markdown("## Rekomendasi Strategi Customer Treatment PT XYZ")
    st.markdown(
        "Rekomendasi berikut disusun berdasarkan pola transaksi (Recency, Frequency, Monetary) serta kondisi operasional pengiriman kontainer 20' dan 40' di PT XYZ."
    )

    stat_c = df_rfm.groupby("Cluster").agg(
        jml=("Shipper_Clean", "count"),
        omzet=("Monetary", "sum"),
    )
    total_omzet = df_rfm["Monetary"].sum()

    def info_segmen(kode):
        if kode in stat_c.index:
            jml = int(stat_c.loc[kode, "jml"])
            pct = (stat_c.loc[kode, "omzet"] / total_omzet * 100) if total_omzet > 0 else 0
            daftar_top = ", ".join(df_rfm[df_rfm["Cluster"] == kode]["Shipper_Clean"].head(5).tolist())
            return jml, pct, daftar_top
        return 0, 0.0, "-"

    j1, p1, top1 = info_segmen("Cluster 1")
    j2, p2, top2 = info_segmen("Cluster 2")
    j3, p3, top3 = info_segmen("Cluster 3")

    st.markdown(
        f"""
        <div class="treatment-card" style="border-left-color: #2563EB;">
            <h4>Cluster 1 — Pelanggan Utama ({j1} Shipper • {p1:.2f}% Pendapatan)</h4>
            <p><b>Contoh Akun:</b> {top1}</p>
            <p><b>Fokus Utama:</b> Menjaga kepuasan penuh agar tidak berpindah ke kompetitor.</p>
            <ul>
                <li>Menyiapkan petugas khusus (<i>Key Account Manager</i>) yang siaga membantu kendala pengiriman kapan saja.</li>
                <li>Memprioritaskan ketersediaan armada truk serta stok kontainer ukuran 20 <i>feet</i> maupun 40 <i>feet</i>, terutama saat jadwal padat (Mei, Juli, dan Desember).</li>
                <li>Menjaga ketepatan waktu kedatangan truk di pabrik (sebelum pukul 07.00 WIB) serta mempercepat pengurusan dokumen kepabeanan (SPPB/E-COO).</li>
                <li>Menawarkan kontrak tarif tahunan dan kemudahan pencatatan tagihan bulanan yang rapi.</li>
            </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        f"""
        <div class="treatment-card" style="border-left-color: #F97316;">
            <h4>Cluster 2 — Pelanggan Aktif Reguler ({j2} Shipper • {p2:.2f}% Pendapatan)</h4>
            <p><b>Contoh Akun Teratas:</b> {top2}</p>
            <p><b>Fokus Utama:</b> Meningkatkan frekuensi pengiriman dan memperluas penggunaan jenis layanan.</p>
            <ul>
                <li>Memberikan potongan harga bertahap bagi pelanggan yang rutin menambah jumlah pengiriman setiap tiga bulan.</li>
                <li>Menawarkan paket layanan terpadu (<i>bundling</i>) antara jasa angkutan truk dengan pengurusan dokumen ekspor-impor bagi pelanggan yang baru memakai jasa truk saja.</li>
                <li>Mengajak pelanggan yang baru memakai layanan impor untuk turut menggunakan layanan ekspor atau rute kontainer balikan.</li>
                <li>Melakukan komunikasi rutin setiap 30 hari sekali menjelang bulan-bulan sibuk.</li>
            </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.markdown(
        f"""
        <div class="treatment-card" style="border-left-color: #10B981;">
            <h4>Cluster 3 — Pelanggan Pasif / Berisiko ({j3} Shipper • {p3:.2f}% Pendapatan)</h4>
            <p><b>Contoh Akun Historis Tinggi:</b> {top3}</p>
            <p><b>Fokus Utama:</b> Mengajak pelanggan lama kembali bertransaksi dengan cara yang hemat biaya.</p>
            <ul>
                <li>Mengirimkan penawaran harga promo melalui WhatsApp atau email resmi dengan memanfaatkan rute balik truk yang sedang kosong di koridor Surabaya–Sidoarjo–Gresik–Mojokerto–Pasuruan.</li>
                <li>Menghubungi 10 hingga 15 mantan pelanggan dengan nilai transaksi historis tertinggi untuk menanyakan kendala harga, jadwal armada, atau kebutuhan musiman.</li>
                <li>Membatasi kunjungan lapangan tim sales hanya kepada pelanggan yang merespons penawaran promo atau meminta penawaran harga.</li>
            </ul>
        </div>
        """,
        unsafe_allow_html=True,
    )
