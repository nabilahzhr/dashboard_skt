"""
Dashboard Monitoring Kualitas Produksi Rokok SKT - PT. XYZ
Six Sigma (DMAI): Define - Measure - Analyze - Improve

Prinsip visualisasi mengikuti Cole Nussbaumer Knaflic, "Storytelling with Data":
  1. Pilih visual yang tepat (bar horizontal terurut, garis untuk tren; tanpa pie/donut, tanpa sumbu ganda).
  2. Buang clutter (tanpa gridline, tanpa bingkai, tanpa legenda: label langsung pada data).
  3. Fokuskan perhatian (abu-abu sebagai dasar, satu warna aksen royal blue; merah hanya untuk peringatan).
  4. Judul berupa pesan/kesimpulan, subjudul menjelaskan apa yang ditampilkan.
"""
import io
import re
import hashlib
from datetime import date
from statistics import NormalDist

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

# ============================================================
# KONFIGURASI & PALET WARNA (royal blue + abu-abu)
# ============================================================
st.set_page_config(page_title="Dashboard Kualitas SKT", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

NAVY = "#0B1F4D"        # sidebar & header
ROYAL = "#1F4FC1"       # satu-satunya warna aksen
ROYAL_LIGHT = "#E6ECFA"
INK = "#1F2937"         # teks utama
GRAY_DARK = "#4B5563"   # data utama non-sorotan
GRAY = "#9CA3AF"        # data pendukung
GRAY_LIGHT = "#D1D5DB"  # garis bantu
BG = "#F5F7FB"
RED = "#C0392B"         # hanya untuk titik di luar batas kendali / peringatan

st.markdown(f"""
<style>
  .stApp {{ background-color: {BG}; color: {INK}; }}
  [data-testid="stSidebar"] {{ background-color: {NAVY}; }}
  [data-testid="stSidebar"] * {{ color: #F3F6FD !important; }}
  [data-testid="stSidebar"] [data-baseweb="select"] * {{ color: {INK} !important; }}
  [data-testid="stSidebar"] [data-testid="stFileUploaderDropzone"] * {{ color: {INK} !important; }}
  [data-testid="stSidebar"] [data-baseweb="input"] * {{ color: {INK} !important; }}
  [data-testid="stSidebar"] [data-testid="stExpander"] details {{ background: rgba(255,255,255,0.06); }}
  [data-testid="stSidebar"] .stDownloadButton button {{ background: {ROYAL}; border: 0; }}
  h1, h2, h3, h4 {{ color: {NAVY}; }}
  div[data-testid="stMetric"] {{ background: #FFFFFF; border: 1px solid #E5E7EB; padding: 14px 16px;
                                 border-radius: 10px; }}
  div[data-testid="stMetricLabel"] p {{ color: {GRAY_DARK}; }}
  div[data-testid="stMetricValue"] {{ color: {NAVY}; }}
  .card {{ background: #FFFFFF; border: 1px solid #E5E7EB; border-radius: 10px; padding: 16px 18px;
           height: 100%; }}
  .card .num {{ color: {ROYAL}; font-weight: 700; font-size: 13px; letter-spacing: 1px; }}
  .card .head {{ color: {NAVY}; font-weight: 700; font-size: 17px; margin: 4px 0 6px 0; }}
  .card .body {{ color: {GRAY_DARK}; font-size: 14px; line-height: 1.5; }}
  .note {{ background: {ROYAL_LIGHT}; border-left: 4px solid {ROYAL}; padding: 10px 14px; border-radius: 6px;
           color: {INK}; font-size: 14px; margin-bottom: 10px; }}
  .sipoc-h {{ background: {NAVY}; color: #FFFFFF; font-weight: 700; padding: 8px 12px; border-radius: 8px 8px 0 0; }}
  .sipoc-b {{ background: #FFFFFF; border: 1px solid #E5E7EB; border-top: 0; padding: 10px 12px;
              border-radius: 0 0 8px 8px; font-size: 14px; color: {INK}; min-height: 290px; }}
</style>
""", unsafe_allow_html=True)

st.markdown(
    f"<div style='background:{NAVY};padding:20px 26px;border-radius:12px;margin-bottom:18px'>"
    f"<div style='color:#AFC3F2;font-size:12px;letter-spacing:2px'>QUALITY CONTROL DASHBOARD · SIX SIGMA DMAI</div>"
    f"<div style='color:#FFFFFF;font-size:26px;font-weight:700'>Monitoring Kualitas Produksi Rokok SKT</div>"
    f"<div style='color:#D6E0F8;font-size:14px'>Pengendalian kualitas Sigaret Kretek Tangan · PT. XYZ</div></div>",
    unsafe_allow_html=True)

# ============================================================
# STRUKTUR DATA
# ============================================================
NORM = NormalDist()
DATE, N = "Tanggal", "Jumlah Diperiksa"
DEFECTS = ["Gembos", "Lem Ambri Tengah", "Lem Ambri Ujung", "Guntingan", "Korep", "Besar Kepala"]
D, P = "Jumlah Cacat", "Proporsi Cacat"
FMEA_COLS = ["No", "Faktor", "Penyebab Kegagalan", "Potensi Kegagalan", "Dampak Kegagalan", "S", "O", "D",
             "Usulan Perbaikan"]
FAKTOR_LIST = ["Manusia (Man)", "Mesin (Machine)", "Metode (Method)", "Material", "Pengukuran (Measurement)",
               "Lingkungan (Environment)"]

# Data bawaan: data pemeriksaan QA PT. XYZ, 30 Maret - 30 Juni 2026 (66 subgrup), sumber Proyek Akhir.
EMBEDDED_CSV = """Tanggal,Jumlah Diperiksa,Gembos,Lem Ambri Tengah,Lem Ambri Ujung,Guntingan,Korep,Besar Kepala
2026-03-30,350,1,11,6,2,3,3
2026-03-31,260,1,7,1,2,1,1
2026-04-01,500,2,8,5,3,1,4
2026-04-02,300,1,11,6,1,0,1
2026-04-03,500,1,12,2,1,2,2
2026-04-06,50,2,2,2,0,0,0
2026-04-07,100,3,1,0,2,0,1
2026-04-08,200,2,0,4,1,1,4
2026-04-09,300,1,8,8,0,1,2
2026-04-10,150,1,2,2,1,0,3
2026-04-13,700,0,14,2,2,3,3
2026-04-14,300,1,8,8,0,1,2
2026-04-15,100,2,1,1,0,0,2
2026-04-16,100,1,4,0,1,0,0
2026-04-17,150,0,5,4,1,0,0
2026-04-20,300,1,8,8,0,1,2
2026-04-21,500,3,16,2,5,1,7
2026-04-22,500,1,12,2,1,2,2
2026-04-23,500,1,13,5,1,1,4
2026-04-24,700,1,6,11,2,5,5
2026-04-27,800,11,15,17,2,3,10
2026-04-28,500,9,8,4,2,1,4
2026-04-29,500,6,8,8,2,4,4
2026-04-30,350,4,3,8,2,1,5
2026-05-04,550,3,11,6,2,8,3
2026-05-05,550,3,13,8,1,4,7
2026-05-06,550,2,14,6,2,4,6
2026-05-07,600,5,13,5,2,6,4
2026-05-08,800,8,13,7,2,9,7
2026-05-09,500,4,11,2,6,3,5
2026-05-11,700,2,19,9,5,2,4
2026-05-12,650,3,21,12,4,2,1
2026-05-13,650,8,12,7,3,7,2
2026-05-14,700,2,17,8,5,6,3
2026-05-15,650,1,19,11,2,1,5
2026-05-18,800,9,24,23,2,2,10
2026-05-19,800,11,12,14,5,2,7
2026-05-20,400,5,3,6,1,2,3
2026-05-21,500,6,3,5,1,4,8
2026-05-22,100,6,8,12,2,5,6
2026-05-25,600,7,3,12,1,2,4
2026-05-26,700,0,14,2,2,3,3
2026-05-27,700,1,10,0,3,0,6
2026-05-28,700,0,4,6,1,4,0
2026-05-29,700,4,5,10,3,0,0
2026-06-02,400,5,15,8,2,2,3
2026-06-03,100,6,6,4,3,0,5
2026-06-04,300,0,2,2,3,3,7
2026-06-05,200,0,10,3,1,1,6
2026-06-08,500,7,8,13,4,4,8
2026-06-09,100,3,11,6,4,0,1
2026-06-10,100,7,11,8,0,0,1
2026-06-11,600,3,1,1,2,2,3
2026-06-12,700,0,22,10,0,3,3
2026-06-15,800,7,19,1,0,2,5
2026-06-16,300,1,23,9,2,0,0
2026-06-17,200,7,7,3,1,5,8
2026-06-18,500,3,12,9,4,4,2
2026-06-19,600,7,18,8,2,5,6
2026-06-22,300,3,22,5,4,2,6
2026-06-23,700,4,6,9,4,2,6
2026-06-24,700,1,6,11,2,5,5
2026-06-25,700,6,13,8,2,5,1
2026-06-26,600,4,13,2,1,1,0
2026-06-29,300,5,6,5,3,0,0
2026-06-30,300,3,9,3,3,4,1"""

EMBEDDED_FMEA = [
    {
        "No": 1,
        "Faktor": "Manusia (Man)",
        "Penyebab Kegagalan": "Ketelitian pekerja berbeda-beda dan pekerja dapat mengalami kelelahan selama proses produksi.",
        "Potensi Kegagalan": "Pelintingan rokok tidak konsisten.",
        "Dampak Kegagalan": "Bentuk rokok tidak seragam dan berpotensi tidak memenuhi standar.",
        "S": 6,
        "O": 6,
        "D": 5,
        "Usulan Perbaikan": "Memberikan pengarahan tentang standar pelintingan, mengatur waktu istirahat, dan melakukan pengawasan berkala."
    },
    {
        "No": 2,
        "Faktor": "Mesin (Machine)",
        "Penyebab Kegagalan": "Alat pemotong kurang tajam atau kondisi peralatan kurang baik.",
        "Potensi Kegagalan": "Pemotongan ujung rokok tidak seragam.",
        "Dampak Kegagalan": "Ujung rokok tidak sesuai standar sehingga produk berpotensi menjadi cacat.",
        "S": 6,
        "O": 5,
        "D": 5,
        "Usulan Perbaikan": "Memeriksa kondisi alat sebelum digunakan dan melakukan perawatan serta penggantian alat pemotong bila diperlukan."
    },
    {
        "No": 3,
        "Faktor": "Metode (Method)",
        "Penyebab Kegagalan": "Prosedur pelintingan dan pemberian lem belum diterapkan secara konsisten.",
        "Potensi Kegagalan": "Pemberian lem pada ambri tidak merata.",
        "Dampak Kegagalan": "Ambri tidak merekat dengan baik sehingga menimbulkan kecacatan lem ambri tengah atau lem ambri ujung.",
        "S": 7,
        "O": 8,
        "D": 6,
        "Usulan Perbaikan": "Menetapkan cara pemberian lem yang seragam, memberikan arahan kepada pekerja, dan memeriksa hasil perekatan secara berkala."
    },
    {
        "No": 4,
        "Faktor": "Material",
        "Penyebab Kegagalan": "Kadar air tembakau, kualitas kertas ambri, atau daya rekat lem tidak sesuai standar.",
        "Potensi Kegagalan": "Bahan baku atau lem tidak sesuai standar.",
        "Dampak Kegagalan": "Hasil pelintingan atau perekatan ambri berpotensi tidak memenuhi standar kualitas.",
        "S": 7,
        "O": 6,
        "D": 6,
        "Usulan Perbaikan": "Memeriksa kondisi bahan baku sebelum digunakan dan memastikan kualitas lem serta kertas ambri sesuai standar."
    },
    {
        "No": 5,
        "Faktor": "Pengukuran (Measurement)",
        "Penyebab Kegagalan": "Pemeriksaan kurang teliti dan standar kecacatan belum dipahami secara seragam.",
        "Potensi Kegagalan": "Produk cacat tidak terdeteksi saat pemeriksaan.",
        "Dampak Kegagalan": "Produk yang tidak sesuai standar dapat lolos ke proses berikutnya.",
        "S": 7,
        "O": 5,
        "D": 7,
        "Usulan Perbaikan": "Menyeragamkan kriteria kecacatan, menggunakan panduan pemeriksaan, dan melakukan pemeriksaan ulang secara berkala."
    },
    {
        "No": 6,
        "Faktor": "Lingkungan (Environment)",
        "Penyebab Kegagalan": "Suhu dan kelembapan berubah-ubah serta pencahayaan ruang produksi kurang memadai.",
        "Potensi Kegagalan": "Kondisi lingkungan kerja kurang sesuai.",
        "Dampak Kegagalan": "Kondisi bahan atau hasil produksi berpotensi menjadi tidak konsisten dan cacat lebih sulit terlihat saat pemeriksaan.",
        "S": 5,
        "O": 4,
        "D": 5,
        "Usulan Perbaikan": "Memantau kondisi suhu dan kelembapan serta memastikan pencahayaan area kerja memadai."
    }
]

SIPOC_KEYS = ["Supplier", "Input", "Process", "Output", "Customer"]
SIPOC = {
    "Supplier": ["Pemasok bahan baku dan bahan pendukung produksi"],
    "Input": ["Bahan baku: tembakau, cengkeh, dan bahan tambahan sesuai formulasi perusahaan",
              "Bahan produksi: kertas rokok",
              "Bahan pengemasan: ambri, plastik pembungkus, lem, etiket, pita cukai, label, kertas bale, "
              "segel bale, karton box"],
    "Process": ["Persiapan produksi", "Pencampuran tembakau, cengkeh, dan bahan tambahan",
                "Pembentukan & pemotongan batang (giling-gunting)", "Pengeringan batang (oven batangan)",
                "Pemeriksaan kualitas (QA)", "Pembungkusan bagian dalam (inner wrap)", "Pengemasan (pack)",
                "Pemasangan pita cukai (bandrol)"],
    "Output": ["Produk rokok SKT yang memenuhi standar kualitas dan siap didistribusikan"],
    "Customer": ["Gudang produk jadi", "Konsumen"],
}

# Nilai pada naskah Proyek Akhir (untuk verifikasi bila memakai data bawaan)
NASKAH = {"p̄ peta kendali pertama": 0.0605, "Subgrup di luar batas": 12, "p̄ peta kendali kedua": 0.0575,
          "Statistik uji Z (runs test)": -0.248, "p-value runs test": 0.804, "Indeks kapabilitas": 0.525,
          "DPMO": 10078.406, "Level sigma": 3.823}


class WorkbookError(Exception):
    """Pesan kesalahan yang aman ditampilkan kepada pengguna."""


# ============================================================
# FORMAT ANGKA (gaya Indonesia)
# ============================================================
def fmt_int(x):
    return "—" if x is None or pd.isna(x) else f"{x:,.0f}".replace(",", ".")


def fmt_dec(x, n=3):
    if x is None or pd.isna(x):
        return "—"
    return f"{x:,.{n}f}".replace(",", "§").replace(".", ",").replace("§", ".")


def fmt_pct(x, n=1):
    return "—" if x is None or pd.isna(x) else fmt_dec(100 * x, n) + "%"


# ============================================================
# PEMBACAAN DATA
# ============================================================
def norm(text):
    t = re.sub(r"\(.*?\)", "", str(text).replace("\xa0", " "))
    return re.sub(r"\s+", " ", t).strip().lower().rstrip(".")


DATA_ALIASES = {"tanggal": DATE, "day": DATE, "jumlah diperiksa": N, "total sampel": N,
                **{norm(c): c for c in DEFECTS}}
FMEA_ALIASES = {"no": "No", "faktor": "Faktor", "penyebab kegagalan": "Penyebab Kegagalan",
                "potensi kegagalan": "Potensi Kegagalan", "dampak kegagalan": "Dampak Kegagalan",
                "s": "S", "o": "O", "d": "D", "usulan perbaikan": "Usulan Perbaikan"}


def table_from_sheet(raw, aliases, must_have, sheet):
    for i in range(min(len(raw), 20)):
        cells = {norm(v) for v in raw.iloc[i].tolist() if pd.notna(v)}
        if all(m in cells for m in must_have):
            names = [aliases.get(norm(v)) if pd.notna(v) else None for v in raw.iloc[i].tolist()]
            keep, seen = [], set()
            for j, name in enumerate(names):
                if name and name not in seen:
                    keep.append(j)
                    seen.add(name)
            df = raw.iloc[i + 1:, keep].copy()
            df.columns = [names[j] for j in keep]
            return df.reset_index(drop=True)
    raise WorkbookError(f"Sheet '{sheet}': baris judul kolom tidak ditemukan. Pastikan memakai template "
                        f"dashboard (kolom {', '.join(must_have)}).")


def to_date(v):
    if isinstance(v, (pd.Timestamp, date)):
        return pd.Timestamp(v)
    if v is None or (isinstance(v, float) and np.isnan(v)) or str(v).strip() == "":
        return pd.NaT
    txt = str(v).strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}( .*)?", txt):  # format ISO (yyyy-mm-dd)
        return pd.to_datetime(txt[:10], format="%Y-%m-%d", errors="coerce")
    return pd.to_datetime(txt, dayfirst=True, errors="coerce")  # format Indonesia (dd/mm/yyyy)


def prepare_data(df, strict=True):
    """Bersihkan data harian, hitung d dan p. Mengembalikan (data, daftar peringatan)."""
    missing = [c for c in [DATE, N, *DEFECTS] if c not in df.columns]
    if missing:
        raise WorkbookError(f"Kolom berikut tidak ditemukan: {', '.join(missing)}.")
    df = df[[DATE, N, *DEFECTS]].copy()
    df[DATE] = df[DATE].map(to_date)
    for c in [N, *DEFECTS]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    blank = df[DATE].isna() & df[[N, *DEFECTS]].isna().all(axis=1)
    df = df[~blank]
    warns = []
    bad_date = df[DATE].isna()
    if bad_date.any() and strict:
        warns.append(f"{int(bad_date.sum())} baris tanpa tanggal yang valid diabaikan.")
    df = df[~bad_date]
    bad_n = df[N].isna() | (df[N] <= 0)
    if bad_n.any():
        warns.append("Baris dengan Jumlah Diperiksa kosong/nol diabaikan: "
                     + ", ".join(df.loc[bad_n, DATE].dt.strftime("%d/%m/%Y")) + ".")
    df = df[~bad_n]
    df[DEFECTS] = df[DEFECTS].fillna(0)
    neg = (df[[N, *DEFECTS]] < 0).any(axis=1)
    if neg.any():
        raise WorkbookError("Terdapat nilai negatif pada tanggal: "
                            + ", ".join(df.loc[neg, DATE].dt.strftime("%d/%m/%Y")) + ".")
    df = df.sort_values(DATE).reset_index(drop=True)
    df[D] = df[DEFECTS].sum(axis=1)
    over = df[D] > df[N]
    if over.any():
        raise WorkbookError("Jumlah cacat melebihi jumlah diperiksa pada tanggal: "
                            + ", ".join(df.loc[over, DATE].dt.strftime("%d/%m/%Y")) + ".")
    dup = df[DATE].duplicated(keep=False)
    if dup.any():
        warns.append("Ada tanggal ganda (tetap dihitung sebagai subgrup terpisah): "
                     + ", ".join(sorted(set(df.loc[dup, DATE].dt.strftime("%d/%m/%Y")))) + ".")
    if df.empty:
        raise WorkbookError("Tidak ada baris data yang valid pada sheet Data Harian.")
    df.insert(0, "Subgrup", np.arange(1, len(df) + 1))
    df[P] = df[D] / df[N]
    return df, warns


def prepare_fmea(df):
    for c in FMEA_COLS:
        if c not in df.columns:
            df[c] = np.nan if c in ("No", "S", "O", "D") else ""
    df = df[FMEA_COLS].copy()
    for c in ["No", "S", "O", "D"]:
        df[c] = pd.to_numeric(df[c], errors="coerce")
    df = df[df["Faktor"].notna() & (df["Faktor"].astype(str).str.strip() != "")]
    df = df[df[["S", "O", "D"]].notna().all(axis=1)].copy()
    if df.empty:
        return None
    df["RPN"] = df["S"] * df["O"] * df["D"]
    for c in ["Faktor", "Penyebab Kegagalan", "Potensi Kegagalan", "Dampak Kegagalan", "Usulan Perbaikan"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    return df.reset_index(drop=True)


def embedded():
    data = pd.read_csv(io.StringIO(EMBEDDED_CSV))
    data, _ = prepare_data(data)
    return data, prepare_fmea(pd.DataFrame(EMBEDDED_FMEA)), []


@st.cache_data(show_spinner=False)
def read_upload(raw_bytes):
    try:
        xls = pd.ExcelFile(io.BytesIO(raw_bytes), engine="openpyxl")
    except Exception as exc:
        raise WorkbookError("File tidak dapat dibuka sebagai workbook Excel (.xlsx). "
                            f"Detail: {type(exc).__name__}: {exc}")
    by_norm = {norm(s): s for s in xls.sheet_names}
    notes = []
    if "data harian" in by_norm:
        sheet = by_norm["data harian"]
    elif "peta kendali 1" in by_norm:  # format workbook olah data lama
        sheet = by_norm["peta kendali 1"]
        notes.append("Workbook format lama terdeteksi; data dibaca dari sheet 'Peta Kendali 1'.")
    else:
        raise WorkbookError("Sheet 'Data Harian' tidak ditemukan. Sheet yang ada: "
                            + ", ".join(repr(s) for s in xls.sheet_names) + ".")
    raw = pd.read_excel(xls, sheet_name=sheet, header=None)
    legacy = "data harian" not in by_norm
    data, warns = prepare_data(table_from_sheet(raw, DATA_ALIASES, ["day" if legacy else "tanggal", "gembos"], sheet),
                               strict=not legacy)
    fmea = None
    if "fmea" in by_norm:
        rawf = pd.read_excel(xls, sheet_name=by_norm["fmea"], header=None)
        try:
            fmea = prepare_fmea(table_from_sheet(rawf, FMEA_ALIASES, ["faktor", "s", "o", "d"], "FMEA"))
        except WorkbookError as exc:
            notes.append(str(exc))
    sipoc = None
    if "sipoc" in by_norm:
        raws = pd.read_excel(xls, sheet_name=by_norm["sipoc"], header=None)
        for i in range(min(len(raws), 10)):
            heads = [norm(v) if pd.notna(v) else "" for v in raws.iloc[i].tolist()]
            if all(norm(k) in heads for k in SIPOC_KEYS):
                sipoc = {}
                for k in SIPOC_KEYS:
                    col = raws.iloc[i + 1:, heads.index(norm(k))]
                    sipoc[k] = [str(v).strip() for v in col if pd.notna(v) and str(v).strip()]
                if not any(sipoc.values()):
                    sipoc = None
                break
    return data, fmea, sipoc, notes + warns


# ============================================================
# PERHITUNGAN STATISTIK
# ============================================================
def with_limits(df):
    """Batas kendali peta P dengan ukuran sampel bervariasi (Persamaan 2.2-2.5)."""
    out = df.copy()
    pbar = out[D].sum() / out[N].sum()
    se = np.sqrt(pbar * (1 - pbar) / out[N])
    out["GT"] = pbar
    out["BKA"] = pbar + 3 * se
    out["BKB"] = (pbar - 3 * se).clip(lower=0)
    out["Status"] = np.where(out[P] > out["BKA"], "Di atas BKA",
                             np.where(out[P] < out["BKB"], "Di bawah BKB", "Terkendali"))
    return out, pbar


def auto_exclude(df, above_only=False, max_iter=25):
    """Keluarkan titik di luar batas secara berulang sampai seluruh titik terkendali."""
    kept, excluded = df.copy(), []
    for _ in range(max_iter):
        lim, _ = with_limits(kept)
        bad = lim["Status"].eq("Di atas BKA") if above_only else lim["Status"].ne("Terkendali")
        if not bad.any() or bad.sum() >= len(kept) - 1:
            break
        excluded += lim.loc[bad, "Subgrup"].tolist()
        kept = kept[~kept["Subgrup"].isin(excluded)]
    return sorted(excluded)


def run_test(df):
    """Runs test terhadap median (Persamaan 2.6-2.8); klasifikasi p > median = 'atas', selainnya 'bawah'."""
    p = df.sort_values("Subgrup")[P].astype(float)
    if len(p) < 3:
        return None
    med = float(p.median())
    above = (p > med).to_numpy()
    n1, n2 = int(above.sum()), int((~above).sum())
    if n1 == 0 or n2 == 0:
        return None
    v = 1 + int((above[1:] != above[:-1]).sum())
    n = n1 + n2
    mu = 2 * n1 * n2 / n + 1
    sd = np.sqrt(2 * n1 * n2 * (2 * n1 * n2 - n) / (n ** 2 * (n - 1)))
    z = (v - mu) / sd
    return {"median": med, "n1": n1, "n2": n2, "V": v, "mu": mu, "sigma": float(sd), "z": float(z),
            "p": float(2 * (1 - NORM.cdf(abs(z)))), "above": above}


def capability(df):
    """Indeks kapabilitas atribut = Φ⁻¹(1 − p̄) / 3 (Persamaan 2.9)."""
    if df.empty:
        return None
    pbar = df[D].sum() / df[N].sum()
    if not 0 < pbar < 1:
        return None
    z = NORM.inv_cdf(1 - pbar)
    return {"pbar": pbar, "z": z, "index": z / 3}


def six_sigma(df, n_ctq=len(DEFECTS)):
    """DPU, DPO, DPMO, dan level sigma = Φ⁻¹(1 − DPO) + 1,5 (Persamaan 2.10-2.13)."""
    if df.empty or not df[N].sum():
        return None
    dpu = df[D].sum() / df[N].sum()
    dpo = dpu / n_ctq
    sigma = NORM.inv_cdf(1 - dpo) + 1.5 if 0 < dpo < 1 else np.nan
    return {"dpu": dpu, "dpo": dpo, "dpmo": dpo * 1e6, "sigma": sigma}


def sigma_category(s):
    if s is None or pd.isna(s):
        return "—"
    if s < 2:
        return "Sangat tidak kompetitif"
    if s < 4:
        return "Rata-rata industri Indonesia"
    if s < 6:
        return "Rata-rata industri USA"
    return "Industri kelas dunia"


def pareto_table(df):
    tot = df[DEFECTS].sum().sort_values(ascending=False)
    out = pd.DataFrame({"Jenis Cacat": tot.index, "Frekuensi": tot.values.astype(int)})
    grand = out["Frekuensi"].sum()
    out["Persentase"] = out["Frekuensi"] / grand if grand else 0.0
    out["Kumulatif"] = out["Persentase"].cumsum()
    # 'vital few': kategori yang dibutuhkan hingga kumulatif mencapai 50%
    out["Prioritas"] = (out["Kumulatif"] - out["Persentase"]) < 0.5
    return out


def join_id(items):
    items = list(items)
    if len(items) <= 1:
        return "".join(items)
    return ", ".join(items[:-1]) + " dan " + items[-1]


# ============================================================
# TEMPLATE EXCEL
# ============================================================
def build_template(data=None, fmea=None, sipoc=None, blank_rows=300):
    navy = PatternFill("solid", fgColor=NAVY[1:])
    white_b = Font(bold=True, color="FFFFFF")
    thin = Side(style="thin", color="D1D5DB")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    wrap = Alignment(wrap_text=True, vertical="top")
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Petunjuk"
    lines = [
        ("TEMPLATE DATA DASHBOARD KUALITAS ROKOK SKT", True),
        ("", False),
        ("Cara mengisi:", True),
        ("1. Sheet 'Data Harian': satu baris = satu hari pemeriksaan (satu subgrup).", False),
        ("2. Isi Tanggal, Jumlah Diperiksa (n), dan jumlah rokok cacat untuk tiap jenis cacat.", False),
        ("3. Setiap rokok yang ditolak dicatat pada SATU jenis cacat utama saja, sehingga "
         "Jumlah Cacat = jumlah rokok cacat.", False),
        ("4. Kolom berwarna abu-abu (Jumlah Cacat, Proporsi Cacat, RPN) terisi otomatis. Jangan diubah.", False),
        ("5. Sheet 'FMEA': isi faktor penyebab, mode kegagalan, nilai S, O, D (skala 1-10), dan usulan perbaikan.", False),
        ("6. Sheet 'SIPOC': tulis satu butir per baris di bawah kolom Supplier, Input, Process, Output, dan "
         "Customer. Urutan baris pada kolom Process = urutan tahapan proses.", False),
        ("7. Jangan mengubah nama sheet atau judul kolom. Baris kosong boleh dibiarkan.", False),
        ("8. Simpan sebagai .xlsx, lalu unggah melalui sidebar dashboard (Sumber data > Unggah data perusahaan).", False),
        ("", False),
        ("Pedoman skala S, O, D mengikuti Tabel 2.3-2.5 pada naskah Proyek Akhir (AIAG, 2008).", False),
    ]
    for i, (t, b) in enumerate(lines, 1):
        ws.cell(i, 1, t).font = Font(bold=b, size=13 if i == 1 else 11, color=NAVY[1:] if b else "1F2937")
    ws.column_dimensions["A"].width = 110

    ws = wb.create_sheet("Data Harian")
    heads = ["Tanggal", "Jumlah Diperiksa (n)", *DEFECTS, "Jumlah Cacat (otomatis)", "Proporsi Cacat (otomatis)"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.fill, c.font, c.alignment, c.border = navy, white_b, center, box
    ws.row_dimensions[1].height = 34
    widths = [13, 14, 10, 12, 12, 11, 9, 11, 14, 14]
    for j, wd in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + j)].width = wd
    n_data = 0 if data is None else len(data)
    for i in range(2, n_data + blank_rows + 2):
        if data is not None and i - 2 < n_data:
            r = data.iloc[i - 2]
            ws.cell(i, 1, r[DATE].to_pydatetime())
            ws.cell(i, 2, int(r[N]))
            for j, c in enumerate(DEFECTS, 3):
                ws.cell(i, j, int(r[c]))
        ws.cell(i, 9, f'=IF(B{i}="","",SUM(C{i}:H{i}))')
        ws.cell(i, 10, f'=IF(OR(B{i}="",B{i}=0),"",I{i}/B{i})')
        ws.cell(i, 1).number_format = "dd/mm/yyyy"
        ws.cell(i, 10).number_format = "0.00%"
        for j in range(1, 11):
            ws.cell(i, j).border = box
        ws.cell(i, 9).fill = ws.cell(i, 10).fill = PatternFill("solid", fgColor="F3F4F6")
    last = n_data + blank_rows + 1
    dv_num = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                            error="Isi bilangan bulat ≥ 0", errorTitle="Input tidak valid", showErrorMessage=True)
    dv_date = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True,
                             error="Isi tanggal yang valid (dd/mm/yyyy)", showErrorMessage=True)
    ws.add_data_validation(dv_num)
    ws.add_data_validation(dv_date)
    dv_num.add(f"B2:H{last}")
    dv_date.add(f"A2:A{last}")
    ws.freeze_panes = "B2"

    ws = wb.create_sheet("FMEA")
    heads = ["No", "Faktor", "Penyebab Kegagalan", "Potensi Kegagalan", "Dampak Kegagalan", "S", "O", "D",
             "RPN (otomatis)", "Usulan Perbaikan"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.fill, c.font, c.alignment, c.border = navy, white_b, center, box
    for col, wd in zip("ABCDEFGHIJ", [5, 22, 38, 30, 38, 5, 5, 5, 10, 42]):
        ws.column_dimensions[col].width = wd
    rows = [] if fmea is None else fmea.to_dict("records")
    for i in range(2, max(len(rows), 0) + 12):
        if i - 2 < len(rows):
            r = rows[i - 2]
            vals = [r["No"], r["Faktor"], r["Penyebab Kegagalan"], r["Potensi Kegagalan"], r["Dampak Kegagalan"],
                    r["S"], r["O"], r["D"]]
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, int(v) if j in (1, 6, 7, 8) else v)
            ws.cell(i, 10, r["Usulan Perbaikan"])
        ws.cell(i, 9, f'=IF(COUNT(F{i}:H{i})=3,F{i}*G{i}*H{i},"")')
        ws.cell(i, 9).fill = PatternFill("solid", fgColor="F3F4F6")
        for j in range(1, 11):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = wrap
    dv_sod = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True,
                            error="Nilai S, O, D harus 1-10", showErrorMessage=True)
    dv_fak = DataValidation(type="list", formula1='"' + ",".join(FAKTOR_LIST) + '"', allow_blank=True)
    ws.add_data_validation(dv_sod)
    ws.add_data_validation(dv_fak)
    dv_sod.add("F2:H200")
    dv_fak.add("B2:B200")
    ws.freeze_panes = "C2"

    ws = wb.create_sheet("SIPOC", 1)
    for j, h in enumerate(SIPOC_KEYS, 1):
        c = ws.cell(1, j, h)
        c.fill, c.font, c.alignment, c.border = navy, white_b, center, box
        ws.column_dimensions[chr(64 + j)].width = 34
    items = sipoc or {}
    n_rows = max([len(v) for v in items.values()] + [0]) + 10
    for i in range(2, n_rows + 2):
        for j, h in enumerate(SIPOC_KEYS, 1):
            vals = items.get(h, [])
            c = ws.cell(i, j, vals[i - 2] if i - 2 < len(vals) else None)
            c.border, c.alignment = box, wrap
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@st.cache_data(show_spinner=False)
def template_blank():
    return build_template(None, None)


@st.cache_data(show_spinner=False)
def template_example():
    data, fm_, _ = embedded()
    return build_template(data, fm_, SIPOC)


# ============================================================
# GAYA GRAFIK (Storytelling with Data)
# ============================================================
def style(fig, title, subtitle=None, height=380, right=110):
    head = f"<b>{title}</b>"
    if subtitle:
        head += f"<br><span style='font-size:13px;color:{GRAY_DARK}'>{subtitle}</span>"
    fig.update_layout(
        title=dict(text=head, x=0, xanchor="left", y=0.97, yanchor="top", font=dict(size=17, color=INK)),
        height=height, plot_bgcolor="white", paper_bgcolor="white", showlegend=False,
        font=dict(color=GRAY_DARK, size=13), margin=dict(l=10, r=right, t=86, b=40),
        hoverlabel=dict(bgcolor="white", font=dict(color=INK)))
    fig.update_xaxes(showgrid=False, zeroline=False, showline=True, linecolor=GRAY_LIGHT, ticks="outside",
                     tickcolor=GRAY_LIGHT, title_font=dict(color=GRAY_DARK))
    fig.update_yaxes(showgrid=False, zeroline=False, showline=False, title_font=dict(color=GRAY_DARK))
    return fig


def show(fig):
    st.plotly_chart(fig, width="stretch", config={"displaylogo": False})


def end_label(fig, x, y, text, color):
    fig.add_annotation(x=x, y=y, text=text, showarrow=False, xanchor="left", xshift=8,
                       font=dict(color=color, size=12))


def fig_pchart(lim, pbar, title, subtitle, excluded=()):
    x = lim["Subgrup"]
    fig = go.Figure()
    for col in ("BKA", "BKB"):
        fig.add_trace(go.Scatter(x=x, y=lim[col], mode="lines", hoverinfo="skip",
                                 line=dict(color=GRAY_LIGHT, width=1.5, shape="hvh")))
    fig.add_trace(go.Scatter(x=x, y=lim["GT"], mode="lines", hoverinfo="skip",
                             line=dict(color=ROYAL, width=2, dash="dash")))
    fig.add_trace(go.Scatter(
        x=x, y=lim[P], mode="lines+markers", line=dict(color=GRAY_DARK, width=1.5),
        marker=dict(size=5, color=GRAY_DARK),
        customdata=list(zip(lim[DATE].dt.strftime("%d %b %Y"), lim[N].astype(int), lim[D].astype(int),
                            lim["BKA"].astype(float), lim["BKB"].astype(float))),
        hovertemplate="Subgrup %{x} · %{customdata[0]}<br>p = %{y:.4f} (%{customdata[2]}/%{customdata[1]})"
                      "<br>BKA %{customdata[3]:.4f} · BKB %{customdata[4]:.4f}<extra></extra>"))
    ooc = lim[lim["Status"] != "Terkendali"]
    if not ooc.empty:
        fig.add_trace(go.Scatter(x=ooc["Subgrup"], y=ooc[P], mode="markers+text", text=ooc["Subgrup"].astype(str),
                                 textposition="top center", textfont=dict(color=RED, size=11), hoverinfo="skip",
                                 marker=dict(color=RED, size=9)))
    last = lim.iloc[-1]
    end_label(fig, last["Subgrup"], last["BKA"], "BKA", GRAY)
    end_label(fig, last["Subgrup"], last["BKB"], "BKB", GRAY)
    end_label(fig, last["Subgrup"], pbar, f"p̄ = {fmt_dec(pbar, 4)}", ROYAL)
    if len(excluded):
        fig.add_annotation(x=0, y=-0.16, xref="paper", yref="paper", showarrow=False, xanchor="left",
                           text=f"Subgrup dikeluarkan: {', '.join(map(str, excluded))}",
                           font=dict(size=11, color=GRAY))
    style(fig, title, subtitle, height=420)
    fig.update_xaxes(title="Subgrup (hari pemeriksaan)")
    fig.update_yaxes(title="Proporsi cacat", tickformat=".0%", rangemode="tozero")
    return fig


def fig_hbar(labels, values, highlight, title, subtitle, text, xtitle=None, height=None):
    colors = [ROYAL if h else GRAY_LIGHT for h in highlight]
    fig = go.Figure(go.Bar(y=labels, x=values, orientation="h", marker_color=colors, text=text,
                           textposition="outside", cliponaxis=False, hoverinfo="skip",
                           textfont=dict(color=[ROYAL if h else GRAY_DARK for h in highlight])))
    style(fig, title, subtitle, height=height or 90 + 46 * len(labels), right=170)
    fig.update_yaxes(autorange="reversed", ticks="", tickfont=dict(color=INK))
    fig.update_xaxes(showticklabels=False, showline=False, ticks="", title=xtitle)
    return fig


def card(num, head, body):
    st.markdown(f"<div class='card'><div class='num'>{num}</div><div class='head'>{head}</div>"
                f"<div class='body'>{body}</div></div>", unsafe_allow_html=True)


def note(text):
    st.markdown(f"<div class='note'>{text}</div>", unsafe_allow_html=True)


# ============================================================
# SIDEBAR: SUMBER DATA, FILTER, NAVIGASI
# ============================================================
st.sidebar.markdown("## QUALITY CONTROL")
st.sidebar.caption("Monitoring produksi rokok SKT")
source = st.sidebar.radio("Sumber data", ["Data bawaan (Proyek Akhir)", "Unggah data perusahaan"])
notes, using_embedded = [], True
data_all, fmea, _ = embedded()
sipoc, fmea_source, sipoc_source = SIPOC, "bawaan", "bawaan"
if source == "Unggah data perusahaan":
    up = st.sidebar.file_uploader("Workbook sesuai template (.xlsx)", type=["xlsx"])
    if up is None:
        st.sidebar.info("Belum ada file. Dashboard sementara menampilkan data bawaan.")
    else:
        try:
            data_up, fmea_up, sipoc_up, notes = read_upload(up.getvalue())
            data_all, using_embedded = data_up, False
            if fmea_up is not None:
                fmea, fmea_source = fmea_up, "unggahan"
            else:
                notes = notes + ["Sheet FMEA kosong/tidak ditemukan; halaman Improve memakai FMEA bawaan."]
            if sipoc_up is not None:
                sipoc, sipoc_source = sipoc_up, "unggahan"
            else:
                notes = notes + ["Sheet SIPOC kosong/tidak ditemukan; halaman Define memakai SIPOC bawaan."]
        except WorkbookError as exc:
            st.error(f"File '{up.name}' belum bisa dibaca: {exc}")
            st.info("Unduh template di sidebar, salin data ke template tersebut, lalu unggah ulang.")
        except Exception as exc:
            st.error(f"Kesalahan tak terduga saat membaca '{up.name}': {type(exc).__name__}: {exc}")

st.sidebar.download_button("⬇ Unduh template kosong", template_blank(),
                           file_name="Template_Data_SKT.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           width="stretch")

min_d, max_d = data_all[DATE].min().date(), data_all[DATE].max().date()
st.sidebar.markdown("---")
rng = st.sidebar.date_input("Periode", value=(min_d, max_d), min_value=min_d, max_value=max_d)
start, end = (rng if isinstance(rng, (tuple, list)) and len(rng) == 2 else (min_d, max_d))
data = data_all[(data_all[DATE].dt.date >= start) & (data_all[DATE].dt.date <= end)].copy()
full_period = (start, end) == (min_d, max_d)
if len(data) < 3:
    st.warning("Periode terpilih berisi kurang dari 3 subgrup. Perlebar filter periode di sidebar.")
    st.stop()

st.sidebar.markdown("---")
page = st.sidebar.radio("NAVIGASI", ["Define", "Measure", "Analyze", "Improve", "Data & Template"])
st.sidebar.markdown("---")
st.sidebar.caption(f"Data: {'bawaan Proyek Akhir' if using_embedded else 'unggahan perusahaan'}")
st.sidebar.caption(f"Periode tersedia: {min_d:%d %b %Y} – {max_d:%d %b %Y}")
for msg in notes:
    st.sidebar.warning(msg)

# ============================================================
# PENGATURAN PENGELUARAN SUBGRUP (disimpan agar tetap berlaku saat pindah halaman)
# ============================================================
OPT_YES = "Ya, keluarkan subgrup di luar batas"
OPT_NO = "Tidak, gunakan seluruh subgrup"
RULE_BOTH = "Di atas BKA dan di bawah BKB (sesuai naskah)"
RULE_UP = "Hanya di atas BKA"
ss_ = st.session_state
ss_.setdefault("cfg_keluarkan", OPT_YES)
ss_.setdefault("cfg_rule", RULE_BOTH)
ss_.setdefault("cfg_sigma", "Seluruh data (sesuai naskah)")
data_key = hashlib.md5(f"{data[DATE].tolist()}{data[D].tolist()}".encode()).hexdigest()


def exclusion_state():
    above_only = ss_["cfg_rule"] == RULE_UP
    auto = auto_exclude(data, above_only)
    key = f"cfg_excl_{data_key}_{ss_['cfg_rule']}"
    if key not in ss_:
        ss_[key] = auto
    chosen = sorted(ss_[key]) if ss_["cfg_keluarkan"] == OPT_YES else []
    return auto, key, chosen


auto, excl_key, excluded = exclusion_state()


def second_chart(excl):
    kept_ = data[~data["Subgrup"].isin(excl)]
    if len(kept_) < 2:
        return kept_, None, None, pd.DataFrame()
    lim, pbar = with_limits(kept_)
    return kept_, lim, pbar, lim[lim["Status"] != "Terkendali"]


lim1, pbar1 = with_limits(data)
ooc1 = lim1[lim1["Status"] != "Terkendali"]
kept, lim2, pbar2, ooc2 = second_chart(excluded)
rt = run_test(data)
par = pareto_table(data)
tot_n, tot_d = int(data[N].sum()), int(data[D].sum())
pr_all = tot_d / tot_n
fm = fmea.sort_values("RPN", ascending=False).reset_index(drop=True) if fmea is not None else None


def lower_first(t):
    t = str(t).strip().rstrip(".")
    return t[:1].lower() + t[1:] if t else t


def conclusion(stage, points):
    li = "".join(f"<li style='margin-bottom:6px'>{p_}</li>" for p_ in points)
    st.markdown(
        f"<div style='background:#FFFFFF;border:1px solid #E5E7EB;border-left:5px solid {ROYAL};border-radius:10px;"
        f"padding:14px 20px;margin-top:18px'><div style='color:{ROYAL};font-weight:700;font-size:13px;"
        f"letter-spacing:1px'>KESIMPULAN TAHAP {stage.upper()}</div><ul style='margin:8px 0 0 0;padding-left:20px;"
        f"color:{INK};font-size:15px;line-height:1.55'>{li}</ul></div>", unsafe_allow_html=True)


# ============================================================
# DEFINE
# ============================================================
if page == "Define":
    st.subheader("Define · Diagram SIPOC proses produksi rokok SKT")
    note("SIPOC memetakan proses produksi SKT dari pemasok hingga pelanggan sebagai ruang lingkup perbaikan kualitas."
         + (" SIPOC diambil dari file unggahan." if sipoc_source == "unggahan" else ""))
    cols = st.columns([1, 1.5, 1.6, 1.1, 0.9])
    for col, k_ in zip(cols, SIPOC_KEYS):
        with col:
            li = "".join(f"<li style='margin-bottom:4px'>{t}</li>" for t in sipoc.get(k_, []))
            tag = "ol" if k_ == "Process" else "ul"
            st.markdown(f"<div class='sipoc-h'>{k_}</div><div class='sipoc-b'><{tag} style='padding-left:18px;"
                        f"margin:0'>{li}</{tag}></div>", unsafe_allow_html=True)
    proc = sipoc.get("Process", [])
    conclusion("Define", [
        f"Ruang lingkup perbaikan adalah proses produksi rokok SKT yang terdiri atas <b>{len(proc)} tahapan</b>"
        + (f", mulai dari {lower_first(proc[0])} hingga {lower_first(proc[-1])}" if proc else "") + ".",
        f"Output proses adalah {join_id([lower_first(x) for x in sipoc.get('Output', ['produk rokok SKT'])])}, "
        f"yang diterima oleh {join_id([lower_first(x) for x in sipoc.get('Customer', ['pelanggan'])])}.",
        f"Kualitas produk dipantau melalui <b>{len(DEFECTS)} karakteristik cacat (CTQ)</b>: "
        f"{join_id([d_.lower() for d_ in DEFECTS])}.",
    ])

# ============================================================
# MEASURE
# ============================================================
elif page == "Measure":
    st.subheader("Measure · Kinerja awal proses")
    k = st.columns(4)
    k[0].metric("Subgrup (hari)", fmt_int(len(data)))
    k[1].metric("Unit diperiksa", fmt_int(tot_n))
    k[2].metric("Produk cacat", fmt_int(tot_d))
    k[3].metric("Proporsi cacat", fmt_pct(pr_all, 2))
    st.markdown("#### Data pemeriksaan harian")
    tbl = data[["Subgrup", DATE, N, *DEFECTS, D, P]].copy()
    tbl[DATE] = tbl[DATE].dt.date
    st.dataframe(tbl, width="stretch", hide_index=True, height=380,
                 column_config={P: st.column_config.NumberColumn(format="%.4f")})
    top = par.iloc[0]
    conclusion("Measure", [
        f"Selama {start:%d %b %Y} – {end:%d %b %Y} terdapat <b>{len(data)} subgrup</b> pemeriksaan dengan total "
        f"<b>{fmt_int(tot_n)} unit</b> diperiksa dan <b>{fmt_int(tot_d)} produk cacat</b>, sehingga proporsi cacat "
        f"sebesar <b>{fmt_pct(pr_all, 2)}</b>.",
        f"Ukuran sampel harian bervariasi antara {fmt_int(data[N].min())} dan {fmt_int(data[N].max())} unit, sehingga "
        "batas kendali peta P dihitung untuk setiap subgrup.",
        f"Jenis cacat yang paling sering muncul adalah {top['Jenis Cacat'].lower()} "
        f"({fmt_int(top['Frekuensi'])} produk, {fmt_pct(top['Persentase'])} dari seluruh cacat).",
    ])

# ============================================================
# ANALYZE
# ============================================================
elif page == "Analyze":
    st.subheader("Analyze · Kestabilan, kapabilitas, dan penyebab cacat")
    tabs = st.tabs(["Peta Kendali P", "Uji Keacakan", "Kapabilitas Proses", "Level Sigma", "Diagram Pareto",
                    "Diagram Sebab-Akibat"])

    with tabs[0]:
        n_up = int((ooc1["Status"] == "Di atas BKA").sum())
        n_lo = int((ooc1["Status"] == "Di bawah BKB").sum())
        show(fig_pchart(lim1, pbar1,
                        f"Peta P pertama: {len(ooc1)} subgrup di luar batas kendali" if len(ooc1)
                        else "Peta P pertama: seluruh subgrup terkendali",
                        f"{len(data)} subgrup · {n_up} di atas BKA, {n_lo} di bawah BKB"))
        if len(ooc1):
            t = ooc1[["Subgrup", DATE, N, D, P, "BKA", "BKB", "Status"]].copy()
            t[DATE] = t[DATE].dt.date
            st.dataframe(t, width="stretch", hide_index=True,
                         column_config={c: st.column_config.NumberColumn(format="%.4f") for c in (P, "BKA", "BKB")})

        st.markdown("#### Pengaturan peta P kedua")
        c1, c2 = st.columns([1, 1])
        with c1:
            ss_["cfg_keluarkan"] = st.radio("Keluarkan subgrup yang berada di luar batas kendali?", [OPT_YES, OPT_NO],
                                            index=[OPT_YES, OPT_NO].index(ss_["cfg_keluarkan"]))
        if ss_["cfg_keluarkan"] == OPT_YES:
            with c2:
                ss_["cfg_rule"] = st.radio("Subgrup yang diusulkan untuk dikeluarkan", [RULE_BOTH, RULE_UP],
                                           index=[RULE_BOTH, RULE_UP].index(ss_["cfg_rule"]))
            auto, excl_key, _ = exclusion_state()
            chosen = st.multiselect("Subgrup yang dikeluarkan (usulan otomatis, dapat ditambah atau dihapus)",
                                    data["Subgrup"].tolist(), default=sorted(ss_[excl_key]))
            ss_[excl_key] = sorted(chosen)
            if st.button("Kembalikan ke usulan otomatis"):
                ss_[excl_key] = auto
                st.rerun()
        auto, excl_key, excluded = exclusion_state()
        kept, lim2, pbar2, ooc2 = second_chart(excluded)

        if not excluded:
            note("Tidak ada subgrup yang dikeluarkan, sehingga peta P kedua sama dengan peta P pertama dan analisis "
                 "berikutnya memakai seluruh subgrup.")
        elif lim2 is not None:
            show(fig_pchart(lim2, pbar2,
                            "Peta P kedua: seluruh subgrup terkendali" if ooc2.empty
                            else f"Peta P kedua: masih {len(ooc2)} subgrup di luar batas",
                            f"{len(kept)} subgrup · p̄ berubah dari {fmt_dec(pbar1, 4)} menjadi {fmt_dec(pbar2, 4)}"
                            if excluded else f"{len(kept)} subgrup · tidak ada subgrup yang dikeluarkan",
                            excluded=excluded))
        note("Usulan otomatis mengeluarkan titik di luar batas secara berulang hingga seluruh titik terkendali. "
             "Keputusan akhir ada pada pengguna; pengeluaran subgrup sebaiknya didukung bukti penyebab khusus.")

    cap = capability(kept) if len(kept) else None
    ss = six_sigma(data if ss_["cfg_sigma"].startswith("Seluruh") else kept)

    with tabs[1]:
        if rt is None:
            st.warning("Uji keacakan memerlukan data di atas dan di bawah median.")
        else:
            acak = rt["p"] > 0.05
            x = data.sort_values("Subgrup")["Subgrup"]
            y = data.sort_values("Subgrup")[P]
            fig = go.Figure()
            fig.add_hline(y=rt["median"], line=dict(color=GRAY, width=1.5, dash="dash"))
            fig.add_trace(go.Scatter(x=x, y=y, mode="lines", line=dict(color=GRAY_LIGHT, width=1), hoverinfo="skip"))
            fig.add_trace(go.Scatter(x=x, y=y, mode="markers", hovertemplate="Subgrup %{x}: %{y:.4f}<extra></extra>",
                                     marker=dict(size=7, color=[ROYAL if a else GRAY for a in rt["above"]])))
            end_label(fig, x.iloc[-1], rt["median"], f"median {fmt_dec(rt['median'], 3)}", GRAY_DARK)
            style(fig, ("Data tersusun acak" if acak else "Data tidak acak")
                  + f": {rt['V']} run, sesuai harapan {fmt_dec(rt['mu'], 0)} run",
                  f"<span style='color:{ROYAL}'><b>biru</b></span> = di atas median, abu-abu = di bawah/sama dengan "
                  f"median · p-value {fmt_dec(rt['p'], 3)}", height=380)
            fig.update_yaxes(tickformat=".0%", title="Proporsi cacat")
            fig.update_xaxes(title="Subgrup")
            show(fig)
            m = st.columns(6)
            for col, (lab, val) in zip(m, [("n₁ (atas)", str(rt["n1"])), ("n₂ (bawah)", str(rt["n2"])),
                                           ("Run (V)", str(rt["V"])), ("μV", fmt_dec(rt["mu"], 2)),
                                           ("Z", fmt_dec(rt["z"], 3)), ("p-value", fmt_dec(rt["p"], 3))]):
                col.metric(lab, val)
            note(f"H₀ (data acak) {'tidak ditolak' if acak else 'ditolak'} pada α = 0,05. Uji dilakukan pada "
                 f"{len(data)} subgrup peta P pertama.")

    with tabs[2]:
        if cap is None:
            st.warning("Kapabilitas tidak dapat dihitung.")
        else:
            idx = cap["index"]
            xmax = max(1.6, idx * 1.25)
            fig = go.Figure(go.Bar(x=[idx], y=["Indeks"], orientation="h", width=0.45, hoverinfo="skip",
                                   marker_color=ROYAL, text=[fmt_dec(idx, 3)],
                                   textposition="outside", textfont=dict(color=ROYAL, size=16)))
            for xv, lab in [(1.0, "1,00 batas minimum"), (1.33, "1,33 standar industri")]:
                fig.add_vline(x=xv, line=dict(color=GRAY, dash="dot"))
                fig.add_annotation(x=xv, y=1, yref="paper", text=lab, showarrow=False, yanchor="bottom",
                                   font=dict(color=GRAY_DARK, size=12))
            style(fig, ("Proses belum kapabel" if idx < 1 else "Proses cukup kapabel" if idx < 1.33
                        else "Proses kapabel") + f": indeks {fmt_dec(idx, 3)}",
                  f"Indeks kapabilitas atribut = Φ⁻¹(1 − p̄) / 3 dari "
                  + (f"peta P kedua ({len(kept)} subgrup)" if excluded else f"seluruh subgrup ({len(kept)} subgrup)"),
                  height=240, right=40)
            fig.update_xaxes(range=[0, xmax], showline=False, showticklabels=False, ticks="")
            fig.update_yaxes(showticklabels=False)
            show(fig)
            m = st.columns(3)
            m[0].metric("p̄ peta P kedua", fmt_dec(cap["pbar"], 4))
            m[1].metric("Φ⁻¹(1 − p̄)", fmt_dec(cap["z"], 3))
            m[2].metric("Indeks kapabilitas", fmt_dec(idx, 3))

    with tabs[3]:
        opts = ["Seluruh data (sesuai naskah)", "Data peta P kedua"]
        ss_["cfg_sigma"] = st.radio("Basis perhitungan level sigma", opts, index=opts.index(ss_["cfg_sigma"])
                                    if ss_["cfg_sigma"] in opts else 0, horizontal=True)
        ss = six_sigma(data if ss_["cfg_sigma"].startswith("Seluruh") else kept)
        if ss is None:
            st.warning("Level sigma tidak dapat dihitung.")
        else:
            s = ss["sigma"]
            fig = go.Figure()
            bands = [(1, 2, "Sangat tidak<br>kompetitif"), (2, 4, "Rata-rata industri<br>Indonesia"),
                     (4, 6, "Rata-rata industri<br>USA"), (6, 6.6, "Kelas<br>dunia")]
            shades = ["#F3F4F6", "#E5E7EB", "#F3F4F6", "#E5E7EB"]
            for (a, b, lab), sh in zip(bands, shades):
                fig.add_shape(type="rect", x0=a, x1=b, y0=0, y1=1, fillcolor=sh, line_width=0, layer="below")
                fig.add_annotation(x=(a + b) / 2, y=0.18, text=lab, showarrow=False, font=dict(color=GRAY_DARK, size=12))
            fig.add_trace(go.Scatter(x=[s], y=[0.62], mode="markers+text", marker=dict(size=18, color=ROYAL,
                                     symbol="diamond"), text=[f"{fmt_dec(s, 2)}σ"], textposition="top center",
                                     textfont=dict(color=ROYAL, size=16), hoverinfo="skip"))
            style(fig, f"Level sigma {fmt_dec(s, 2)}: setara {lower_first(sigma_category(s))}",
                  f"DPMO {fmt_dec(ss['dpmo'], 0)} · basis: {ss_['cfg_sigma'].lower()} · kategori Gaspersz (2002)",
                  height=260, right=30)
            fig.update_xaxes(range=[1, 6.6], tickvals=[1, 2, 3, 4, 5, 6], ticktext=[f"{i}σ" for i in range(1, 7)])
            fig.update_yaxes(range=[0, 1], showticklabels=False)
            show(fig)
            m = st.columns(4)
            m[0].metric("DPU", fmt_dec(ss["dpu"], 4))
            m[1].metric("DPO", fmt_dec(ss["dpo"], 5))
            m[2].metric("DPMO", fmt_dec(ss["dpmo"], 2))
            m[3].metric("Level sigma", fmt_dec(s, 3))
            st.caption(f"DPO = DPU ÷ {len(DEFECTS)} karakteristik cacat (opportunity); "
                       "level sigma = Φ⁻¹(1 − DPO) + 1,5.")

    with tabs[4]:
        vital = par[par["Prioritas"]]
        fig = go.Figure()
        fig.add_trace(go.Bar(x=par["Jenis Cacat"], y=par["Frekuensi"], hoverinfo="skip",
                             marker_color=[ROYAL if h else GRAY_LIGHT for h in par["Prioritas"]],
                             text=[fmt_int(f) for f in par["Frekuensi"]], textposition="outside", cliponaxis=False,
                             textfont=dict(color=[ROYAL if h else GRAY_DARK for h in par["Prioritas"]])))
        fig.add_trace(go.Scatter(x=par["Jenis Cacat"], y=par["Kumulatif"], yaxis="y2", mode="lines+markers+text",
                                 line=dict(color=GRAY_DARK, width=2), marker=dict(size=7, color=GRAY_DARK),
                                 text=[fmt_pct(c) for c in par["Kumulatif"]], textposition="top left",
                                 textfont=dict(color=GRAY_DARK, size=12), hoverinfo="skip", cliponaxis=False))
        style(fig, f"{join_id(vital['Jenis Cacat'])} menyumbang {fmt_pct(vital['Persentase'].sum())} cacat",
              "Batang = frekuensi cacat per jenis (diurutkan); garis = persentase kumulatif · "
              f"biru = prioritas perbaikan · total {fmt_int(par['Frekuensi'].sum())} cacat", height=460, right=60)
        fig.update_layout(yaxis=dict(title="Frekuensi", rangemode="tozero", showgrid=False),
                          yaxis2=dict(title="Persentase kumulatif", overlaying="y", side="right", range=[0, 1.08],
                                      tickformat=".0%", tickvals=[0, .2, .4, .6, .8, 1], showgrid=False,
                                      showline=False, zeroline=False, title_font=dict(color=GRAY_DARK)))
        fig.update_xaxes(tickfont=dict(color=INK))
        show(fig)
        tb = par[["Jenis Cacat", "Frekuensi"]].copy()
        tb["Persentase (%)"] = (par["Persentase"] * 100).round(2)
        tb["Kumulatif (%)"] = (par["Kumulatif"] * 100).round(2)
        st.dataframe(tb, width="stretch", hide_index=True)

    with tabs[5]:
        if fm is None:
            st.info("Isi sheet FMEA pada template untuk menampilkan diagram sebab-akibat.")
        else:
            by_f = fmea.drop_duplicates("Faktor").set_index("Faktor")
            top_factor = fm.iloc[0]["Faktor"]
            fig = go.Figure()
            fig.add_shape(type="line", x0=0, x1=0.86, y0=0, y1=0, line=dict(color=GRAY_DARK, width=3))
            fig.add_annotation(x=0.87, y=0, text="<b>Produk cacat<br>rokok SKT</b>", showarrow=False, xanchor="left",
                               font=dict(color="white", size=13), bgcolor=NAVY, borderpad=8)
            spots = [(0.12, 1), (0.42, 1), (0.72, 1), (0.12, -1), (0.42, -1), (0.72, -1)]
            for (xb, sgn), (fac, row) in zip(spots, by_f.iterrows()):
                hl = fac == top_factor
                col = ROYAL if hl else GRAY
                fig.add_shape(type="line", x0=xb, y0=sgn, x1=xb + 0.13, y1=0, line=dict(color=col, width=2))
                fig.add_annotation(x=xb, y=sgn * 1.08, text=f"<b>{fac}</b>", showarrow=False,
                                   yanchor="bottom" if sgn > 0 else "top", font=dict(color=col if hl else INK, size=13))
                words, line_, out = str(row["Penyebab Kegagalan"]).split(), "", []
                for wd in words:
                    if len(line_) + len(wd) > 34:
                        out.append(line_)
                        line_ = wd
                    else:
                        line_ = (line_ + " " + wd).strip()
                out.append(line_)
                fig.add_annotation(x=xb + 0.065, y=sgn * 0.55, text="<br>".join(out), showarrow=False,
                                   xanchor="left", align="left", font=dict(color=GRAY_DARK if not hl else ROYAL, size=11))
            style(fig, f"Penyebab dengan risiko tertinggi berasal dari faktor {top_factor}",
                  "Diagram sebab-akibat 5M+1E dari hasil wawancara; biru = faktor dengan RPN tertinggi", height=560,
                  right=20)
            fig.update_xaxes(range=[0, 1.05], visible=False)
            fig.update_yaxes(range=[-1.45, 1.45], visible=False)
            show(fig)

    # ---------- kesimpulan Analyze ----------
    pts = []
    if len(ooc1) == 0:
        pts.append(f"Seluruh {len(data)} subgrup berada dalam batas kendali peta P, sehingga proses terkendali secara "
                   "statistik.")
    else:
        t_ = (f"Peta P pertama menunjukkan <b>{len(ooc1)} dari {len(data)} subgrup</b> di luar batas kendali "
              f"({n_up} di atas BKA, {n_lo} di bawah BKB), sehingga proses belum terkendali secara statistik. ")
        if excluded:
            t_ += (f"Setelah {len(excluded)} subgrup dikeluarkan, peta P kedua "
                   + ("seluruhnya terkendali" if lim2 is not None and ooc2.empty
                      else f"masih memiliki {len(ooc2)} subgrup di luar batas")
                   + f" dengan p̄ = {fmt_dec(pbar2, 4)}.")
        else:
            t_ += "Subgrup di luar batas tidak dikeluarkan (sesuai pengaturan pengguna)."
        pts.append(t_)
    if rt:
        pts.append(f"Uji keacakan menghasilkan p-value {fmt_dec(rt['p'], 3)}, sehingga data "
                   + ("<b>tersusun acak</b>." if rt["p"] > 0.05 else "<b>tidak tersusun acak</b>."))
    if cap:
        pts.append(f"Indeks kapabilitas proses sebesar <b>{fmt_dec(cap['index'], 3)}</b> "
                   + ("(&lt; 1), sehingga proses <b>belum kapabel</b>." if cap["index"] < 1 else
                      "(1–1,33), proses cukup kapabel." if cap["index"] < 1.33 else "(≥ 1,33), proses kapabel."))
    if ss:
        pts.append(f"Nilai DPMO sebesar {fmt_dec(ss['dpmo'], 0)} dengan level sigma <b>{fmt_dec(ss['sigma'], 2)}</b>, "
                   f"setara {lower_first(sigma_category(ss['sigma']))}.")
    vital = par[par["Prioritas"]]
    pts.append(f"Diagram Pareto menunjukkan {join_id([v.lower() for v in vital['Jenis Cacat']])} menyumbang "
               f"<b>{fmt_pct(vital['Persentase'].sum(), 2)}</b> dari seluruh cacat, sehingga menjadi prioritas perbaikan.")
    if fm is not None:
        pts.append(f"Berdasarkan diagram sebab-akibat, faktor {fm.iloc[0]['Faktor']} memiliki risiko tertinggi: "
                   f"{lower_first(fm.iloc[0]['Penyebab Kegagalan'])}.")
    conclusion("Analyze", pts)

# ============================================================
# IMPROVE
# ============================================================
elif page == "Improve":
    st.subheader("Improve · Prioritas perbaikan berdasarkan FMEA")
    if fm is None:
        st.info("Isi sheet FMEA pada template untuk menampilkan halaman ini.")
    else:
        if fmea_source == "bawaan" and not using_embedded:
            note("FMEA yang ditampilkan adalah FMEA bawaan Proyek Akhir karena sheet FMEA pada file unggahan kosong.")
        show(fig_hbar(fm["Potensi Kegagalan"].str.rstrip("."), fm["RPN"], [True] * len(fm),
                      f"Prioritas utama: {lower_first(fm.iloc[0]['Potensi Kegagalan'])} "
                      f"(RPN {fmt_int(fm.iloc[0]['RPN'])})",
                      "Risk Priority Number = Severity × Occurrence × Detection, diurutkan dari yang tertinggi",
                      text=[f"{fmt_int(r)}  (S{int(s)} × O{int(o)} × D{int(d)})"
                            for r, s, o, d in zip(fm["RPN"], fm["S"], fm["O"], fm["D"])]))
        st.markdown("#### Usulan perbaikan")
        for i, r in fm.iterrows():
            with st.expander(f"{i + 1}. {r['Faktor']} · RPN {fmt_int(r['RPN'])}", expanded=i < 3):
                st.markdown(f"**Penyebab:** {r['Penyebab Kegagalan']}  \n**Mode kegagalan:** {r['Potensi Kegagalan']}"
                            f"  \n**Dampak:** {r['Dampak Kegagalan']}  \n**Usulan perbaikan:** {r['Usulan Perbaikan']}")
        top3 = fm.head(3)
        pts = [f"Prioritas perbaikan utama adalah <b>{lower_first(top3.iloc[0]['Potensi Kegagalan'])}</b> "
               f"(faktor {top3.iloc[0]['Faktor']}, RPN {fmt_int(top3.iloc[0]['RPN'])})."]
        if len(top3) > 1:
            pts.append("Prioritas berikutnya: " + join_id(
                [f"{lower_first(r['Potensi Kegagalan'])} (RPN {fmt_int(r['RPN'])})" for _, r in top3.iloc[1:].iterrows()])
                + ".")
        pts.append(f"Usulan perbaikan utama: {lower_first(top3.iloc[0]['Usulan Perbaikan'])}.")
        conclusion("Improve", pts)

# ============================================================
# DATA & TEMPLATE
# ============================================================
elif page == "Data & Template":
    st.subheader("Data & Template")
    note("Perusahaan dapat memperbarui dashboard tanpa mengubah kode: unduh template, isi data harian, SIPOC, dan "
         "FMEA, lalu unggah melalui sidebar (<b>Sumber data → Unggah data perusahaan</b>).")
    a, b = st.columns(2)
    with a:
        card("LANGKAH 1", "Unduh template", "Template berisi sheet Petunjuk, SIPOC, Data Harian, dan FMEA. Kolom "
             "jumlah cacat, proporsi, dan RPN terhitung otomatis di Excel.")
        st.download_button("⬇ Template kosong", template_blank(), "Template_Data_SKT.xlsx",
                           width="stretch")
        st.download_button("⬇ Template berisi data Proyek Akhir (contoh)", template_example(),
                           "Template_Data_SKT_contoh.xlsx", width="stretch")
    with b:
        card("LANGKAH 2", "Isi dan unggah", "Satu baris = satu hari pemeriksaan. Setiap rokok cacat dicatat pada "
             "satu jenis cacat utama. SIPOC diisi satu butir per baris. Nilai S, O, D memakai skala 1–10. "
             "Simpan sebagai .xlsx lalu unggah.")
    st.write("")
    st.markdown(f"**Sumber data aktif:** {'data bawaan Proyek Akhir' if using_embedded else 'unggahan perusahaan'}"
                f" · {len(data_all)} subgrup · SIPOC {sipoc_source} · FMEA {fmea_source}")
    if notes:
        for msg in notes:
            st.warning(msg)
    cap = capability(kept) if len(kept) else None
    ss = six_sigma(data if ss_["cfg_sigma"].startswith("Seluruh") else kept)
    if (using_embedded and full_period and excluded == sorted(auto) and ss_["cfg_rule"] == RULE_BOTH
            and ss_["cfg_keluarkan"] == OPT_YES and ss_["cfg_sigma"].startswith("Seluruh")):
        st.markdown("#### Verifikasi terhadap naskah Proyek Akhir")
        mine = {"p̄ peta kendali pertama": pbar1, "Subgrup di luar batas": len(ooc1), "p̄ peta kendali kedua": pbar2,
                "Statistik uji Z (runs test)": rt["z"] if rt else None, "p-value runs test": rt["p"] if rt else None,
                "Indeks kapabilitas": cap["index"] if cap else None, "DPMO": ss["dpmo"], "Level sigma": ss["sigma"]}
        rows = []
        for k_, ref in NASKAH.items():
            v = mine[k_]
            nd = 0 if k_ == "Subgrup di luar batas" else 3 if k_ == "DPMO" else 4
            ok = v is not None and abs(v - ref) <= (0.5 if k_ == "DPMO" else 0.0006 if isinstance(ref, float) else 0)
            rows.append({"Indikator": k_, "Dashboard": fmt_dec(v, nd), "Naskah": fmt_dec(ref, nd),
                         "Status": "Sesuai" if ok else "Berbeda"})
        st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)
        st.caption("Selisih pada runs test terjadi karena workbook olah data menyimpan proporsi dengan galat pembulatan "
                   "(mis. subgrup 33 = 39/650 tercatat 0,0600000000000001 sehingga dihitung 'di atas' median 0,06). "
                   "Dashboard memakai jumlah bulat sehingga n₁ = 32, n₂ = 34, V = 33. Kesimpulan tetap sama: data acak.")
    with st.expander("Lihat data aktif"):
        t = data_all.copy()
        t[DATE] = t[DATE].dt.date
        st.dataframe(t, width="stretch", hide_index=True)
