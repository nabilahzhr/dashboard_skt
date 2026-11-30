"""
Dashboard Monitoring Kualitas Produksi Rokok SKT - PT. XYZ
Six Sigma (DMAI): Define - Measure - Analyze - Improve
Tema visual: Warm Stone, Midnight Navy, Champagne Gold (latar batu hangat terang, navy untuk sidebar/aksen, emas sebagai sorotan).

Prinsip visualisasi mengikuti Cole Nussbaumer Knaflic, "Storytelling with Data":
  1. Pilih visual yang tepat (bar horizontal terurut, garis untuk tren; tanpa pie/donut, tanpa sumbu ganda).
  2. Buang clutter (tanpa gridline, tanpa bingkai, tanpa legenda: label langsung pada data).
  3. Fokuskan perhatian (netral gelap sebagai dasar, satu warna aksen champagne gold; tanpa merah/hijau).
  4. Judul berupa pesan/kesimpulan, subjudul menjelaskan apa yang ditampilkan.
"""
import io
import os
import html as _html
import re
import json
import tempfile
from pathlib import Path
from datetime import date
from statistics import NormalDist

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

# ============================================================
# KONFIGURASI & PALET WARNA (Warm Stone · Midnight Navy · Champagne Gold)
# ============================================================
st.set_page_config(page_title="Dashboard kualitas SKT", page_icon="📊", layout="wide",
                   initial_sidebar_state="expanded")

BG = "#E8E3D9"          # latar aplikasi: warm stone (terang)
NAVY = "#142036"        # midnight navy: sidebar, header, kartu kesimpulan (bukan latar utama)
CARD = "#FBF9F4"        # putih hangat: kartu, panel grafik, tabel
CARD_2 = "#F3EFE6"      # permukaan sekunder (header tabel, pita level sigma)
LINE = "#D2CABB"        # border tipis (batu hangat)
GOLD = "#C6A46A"        # champagne gold: aksen (border, ikon, indikator aktif, isi batang sorotan)
GOLD_LIGHT = "#E3CFA3"  # gold terang: teks tebal di atas navy
BURGUNDY = "#6B1F2E"     # burgundy: cabang utama & label kategori diagram fishbone
GOLD_DEEP = "#7A5F2E"   # gold tua: hanya untuk teks/garis tipis di atas latar terang (kontras terbaca)
INK = "#343A40"         # charcoal: teks utama
GRAY_DARK = "#4B525A"   # teks sekunder
GRAY = "#5E6670"        # label pendukung
GRAY_LIGHT = "#9FA8B8"  # batang non-sorotan, garis batas, sumbu
H_STD, H_COMPACT = 440, 300   # tinggi grafik seragam: standar & ringkas
DISPLAY_FONT = "Playfair Display, Georgia, Times New Roman, serif"
BODY_FONT = "Inter, Segoe UI, Helvetica Neue, Arial, sans-serif"

CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&family=Playfair+Display:wght@500;600;700&display=swap');

:root { --radius: 12px; --shadow: 0 1px 2px rgba(27,41,64,.05), 0 14px 30px -20px rgba(27,41,64,.38); }
html, body, .stApp, .stMarkdown, .stMarkdown p, .stMarkdown li, label, button, input, textarea,
[data-testid="stMetric"], [data-testid="stCaptionContainer"], [data-baseweb="tab"] { font-family: %BODY%; }
.stApp, [data-testid="stAppViewContainer"], [data-testid="stMain"], section.main { background: %BG% !important; color: %INK%; }
.stApp p, .stApp li, .stApp label { color: %INK%; }
[data-testid="stHeader"] { background: transparent; }
footer { visibility: hidden; }
.block-container { padding-top: 2rem; padding-bottom: 3rem; max-width: 1400px; }
hr { border-color: %LINE% !important; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: %GRAY% !important; }
::selection { background: rgba(198,164,106,.38); color: %INK%; }
*:focus-visible { outline: 2px solid %GOLD% !important; outline-offset: 2px; }
* { scrollbar-width: thin; scrollbar-color: #C4BBA8 transparent; }

/* ---------- tipografi ---------- */
h1, h2, h3 { font-family: %DISPLAY%; color: %INK%; letter-spacing: .2px; }
.stApp h4 { font-family: %BODY%; color: %GOLD_DEEP%; font-size: .78rem; font-weight: 700; letter-spacing: 1.8px;
            margin-top: 1.6rem; margin-bottom: .6rem; }

/* ---------- KPI ---------- */
div[data-testid="stMetric"] { background: %CARD%; border: 1px solid %LINE%; padding: 10px 14px; border-radius: var(--radius);
                              min-height: 0; box-shadow: inset 0 3px 0 %GOLD%, var(--shadow); }
[data-testid="stMetricLabel"], [data-testid="stMetricLabel"] * { color: %GRAY_DARK% !important; font-size: .68rem;
                              font-weight: 600; letter-spacing: 1.1px; }
[data-testid="stMetricValue"], [data-testid="stMetricValue"] * { color: %NAVY% !important; font-family: %BODY%; font-weight: 600;
                              font-size: 1.45rem; line-height: 1.25; font-variant-numeric: tabular-nums; }

/* ---------- bingkai grafik, tabel, panel ---------- */
div[data-testid="stPlotlyChart"] { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius);
                                   padding: 4px 18px 6px 18px; overflow: hidden; margin-bottom: 8px; box-shadow: var(--shadow); }
div[data-testid="stDataFrame"] { background: %CARD%; border: 1px solid %LINE%; border-radius: 4px; overflow: hidden;
                                 box-shadow: none; }
.tbl-wrap { background: %CARD%; border: 1px solid %LINE%; border-radius: 4px; overflow: auto; margin: 2px 0 8px 0; }
.tbl { width: 100%; border-collapse: collapse; font-family: %BODY%; font-size: 13.5px; color: %INK%; line-height: 1.4; }
.tbl thead th { position: sticky; top: 0; z-index: 1; background: %NAVY%; color: %CARD%; font-weight: 600; font-size: 12.5px;
                text-align: left; padding: 10px 14px; white-space: nowrap; border-bottom: 1px solid %NAVY%; }
.tbl td { padding: 8px 14px; border-bottom: 1px solid %LINE%; vertical-align: top; }
.tbl tbody tr:last-child td { border-bottom: 0; }
.tbl tbody tr:hover td { background: %CARD_2%; }
.tbl th.n, .tbl td.n { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
[data-testid="stExpander"] details { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius); box-shadow: var(--shadow); }
[data-testid="stExpander"] summary, [data-testid="stExpander"] summary p { color: %INK%; font-weight: 500; }
[class*="st-key-panel-"] { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius);
    padding: 18px 20px 20px 20px; box-shadow: var(--shadow); margin-bottom: 8px; }
[class*="st-key-panel-"] div[data-testid="stDataFrame"] { background: transparent; }
.panel-h { border-bottom: 1px solid %LINE%; padding-bottom: 12px; margin-bottom: 14px; }
.panel-h .t { font-family: %DISPLAY%; font-weight: 600; font-size: 18px; color: %INK%; line-height: 1.3; }
.panel-h .s { color: %GRAY_DARK%; font-size: 13px; margin-top: 3px; }

/* ---------- header halaman ---------- */
.hero { background: linear-gradient(120deg, %NAVY% 0%, #1E2E4B 100%); border: 1px solid rgba(198,164,106,.45);
        border-radius: 14px; padding: 26px 32px 28px 32px; margin-bottom: 22px; position: relative; overflow: hidden;
        box-shadow: var(--shadow); }
.hero::after { content: ""; position: absolute; left: 0; right: 0; bottom: 0; height: 3px;
               background: linear-gradient(90deg, %GOLD% 0%, rgba(198,164,106,0) 75%); }
.hero .eyebrow { color: %GOLD%; font-size: 11.5px; letter-spacing: 3px; font-weight: 600; }
.hero .title { font-family: %DISPLAY%; color: %CARD%; font-size: 31px; font-weight: 600; margin: 8px 0 4px 0; line-height: 1.2; }
.hero .sub { color: rgba(251,249,244,.78); font-size: 14px; letter-spacing: .3px; }
.page-h { display: flex; align-items: baseline; gap: 14px; flex-wrap: wrap; margin: 4px 0 6px 0; }
.page-h .stage { color: %NAVY%; background: %GOLD%; font-weight: 700; font-size: 11px; letter-spacing: 1.6px;
    padding: 4px 10px; border-radius: 999px; }
.page-h .name { font-family: %DISPLAY%; font-weight: 600; font-size: 1.6rem; color: %INK%; line-height: 1.25; }
.page-rule { height: 1px; background: linear-gradient(90deg, %GOLD% 0%, rgba(198,164,106,0) 100%); margin: 10px 0 18px 0; }

/* ---------- kartu kustom ---------- */
.card { background: %CARD%; border: 1px solid %LINE%; border-radius: var(--radius); padding: 18px 20px; height: 100%;
        box-shadow: var(--shadow); }
.card .num { color: %GOLD_DEEP%; font-weight: 700; font-size: 11.5px; letter-spacing: 2px; }
.card .head { color: %INK%; font-family: %DISPLAY%; font-weight: 600; font-size: 19px; margin: 6px 0 8px 0; }
.card .body { color: %GRAY_DARK%; font-size: 14px; line-height: 1.6; }
.note { background: rgba(198,164,106,.14); border: 1px solid rgba(198,164,106,.45); border-left: 3px solid %GOLD%;
        padding: 11px 16px; border-radius: 10px; color: %INK%; font-size: 14px; line-height: 1.55; margin-bottom: 12px; }
.sipoc-h { background: %NAVY%; color: %GOLD%; font-weight: 600; font-size: 12px; letter-spacing: 2px;
           padding: 11px 14px; border: 1px solid %NAVY%; border-bottom: 3px solid %GOLD%; border-radius: var(--radius) var(--radius) 0 0; }
.sipoc-b { background: %CARD%; border: 1px solid %LINE%; border-top: 0; padding: 12px 14px; border-radius: 0 0 var(--radius) var(--radius);
           font-size: 14px; color: %INK%; min-height: 400px; line-height: 1.5; overflow-wrap: break-word; box-shadow: var(--shadow); }
.concl { background: linear-gradient(120deg, %NAVY% 0%, #1E2E4B 100%); border: 1px solid rgba(198,164,106,.45);
         border-left: 4px solid %GOLD%; border-radius: var(--radius); padding: 18px 24px; margin-top: 20px; box-shadow: var(--shadow); }
.concl .ttl { color: %GOLD%; font-weight: 700; font-size: 12px; letter-spacing: 2px; }
.concl ul { margin: 10px 0 0 0; padding-left: 20px; font-size: 15px; line-height: 1.65; }
.concl li { margin-bottom: 6px; color: %CARD%; }
.concl b { color: %GOLD_LIGHT%; font-weight: 600; }

/* ---------- sidebar (midnight navy) ---------- */
[data-testid="stSidebar"] { background: linear-gradient(180deg, %NAVY% 0%, #0F192B 100%) !important; border-right: 1px solid rgba(198,164,106,.4); }
[data-testid="stSidebarContent"] { background: transparent; }
.stApp [data-testid="stSidebar"] :is(p, label, li, small, h1, h2, h3) { color: %CARD%; }
.stApp [data-testid="stSidebar"] [data-testid="stCaptionContainer"],
.stApp [data-testid="stSidebar"] [data-testid="stCaptionContainer"] p { color: rgba(251,249,244,.72) !important; }
[data-testid="stSidebar"] hr { border-color: rgba(198,164,106,.28) !important; margin: .9rem 0; }
[data-testid="stSidebar"] .brand { border: 1px solid rgba(198,164,106,.45); border-left: 3px solid %GOLD%; border-radius: 10px;
    background: rgba(251,249,244,.05); padding: 12px 14px; margin-bottom: 10px; }
[data-testid="stSidebar"] .brand .b1 { font-family: %DISPLAY%; color: %GOLD%; font-weight: 600; letter-spacing: 3px; font-size: 1rem; }
[data-testid="stSidebar"] .brand .b2 { color: rgba(251,249,244,.75); font-size: 12.5px; margin-top: 2px; }
[data-testid="stSidebar"] [data-testid="stRadio"] label { padding: 5px 10px; border-radius: 8px; }
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover { background: rgba(198,164,106,.12); }
[data-testid="stSidebar"] [data-testid="stRadio"] label:has(input:checked) { background: rgba(198,164,106,.20); box-shadow: inset 3px 0 0 %GOLD%; }
.stApp [data-testid="stSidebar"] :is([data-baseweb="select"] > div, [data-baseweb="input"] > div, [data-testid="stFileUploaderDropzone"]) {
    background: rgba(251,249,244,.07) !important; border: 1px solid rgba(198,164,106,.4) !important; }
.stApp [data-testid="stSidebar"] [data-baseweb="select"] *, .stApp [data-testid="stSidebar"] [data-baseweb="input"] *,
.stApp [data-testid="stSidebar"] [data-testid="stFileUploader"] * { color: %CARD% !important; }
.stApp [data-testid="stSidebar"] input { -webkit-text-fill-color: %CARD%; }
.stApp [data-testid="stSidebar"] [data-baseweb="input"] svg, .stApp [data-testid="stSidebar"] [data-baseweb="select"] svg { fill: %GOLD% !important; }
.stApp [data-testid="stSidebar"] [data-testid="stFileUploader"] button { background: transparent; border: 1px solid %GOLD%; color: %GOLD% !important; }
[data-testid="stSidebarCollapseButton"] *, [data-testid="stSidebarHeader"] button * { color: %CARD% !important; }

/* ---------- input, tab, tombol, peringatan ---------- */
[data-baseweb="select"] > div, [data-baseweb="input"] > div, [data-baseweb="textarea"], [data-baseweb="textarea"] > div,
[data-testid="stFileUploaderDropzone"] {
    background: %CARD% !important; border-color: %LINE% !important; color: %INK% !important; }
[data-baseweb="popover"] > div, [data-baseweb="menu"], ul[role="listbox"] { background: %CARD% !important; border: 1px solid %LINE%;
    box-shadow: var(--shadow); }
[data-baseweb="menu"] li, ul[role="listbox"] li { color: %INK% !important; }
[data-baseweb="menu"] li:hover, ul[role="listbox"] li:hover { background: rgba(198,164,106,.18) !important; }
[data-baseweb="tag"] { background: rgba(198,164,106,.22) !important; border: 1px solid rgba(198,164,106,.7); }
[data-baseweb="tag"], [data-baseweb="tag"] * { color: %NAVY% !important; }
button[data-baseweb="tab"] { color: %GRAY_DARK%; font-weight: 500; }
button[data-baseweb="tab"] p { color: inherit; }
button[data-baseweb="tab"]:hover { color: %NAVY%; background: rgba(198,164,106,.12); }
button[data-baseweb="tab"][aria-selected="true"] { color: %NAVY%; font-weight: 600; }
[data-baseweb="tab-highlight"] { background-color: %GOLD% !important; height: 3px !important; }
[data-baseweb="tab-border"] { background-color: %LINE% !important; }
[data-baseweb="tab-list"] { gap: 4px; }
.stButton > button, .stDownloadButton > button { background: %NAVY%; border: 1px solid %GOLD%; color: %CARD%;
    border-radius: 10px; font-weight: 500; letter-spacing: .3px; box-shadow: var(--shadow); }
.stButton > button:hover, .stDownloadButton > button:hover { background: %GOLD%; border-color: %GOLD%; color: %NAVY%; }
.stButton > button p, .stDownloadButton > button p { color: inherit !important; }
.stApp [data-testid="stSidebar"] :is(.stButton, .stDownloadButton) > button { background: transparent; color: %GOLD%; box-shadow: none; width: 100%; }
.stApp [data-testid="stSidebar"] :is(.stButton, .stDownloadButton) > button:hover { background: %GOLD%; color: %NAVY%; }
[data-testid="stAlert"] { background: %CARD% !important; border: 1px solid %LINE%; border-left: 3px solid %GOLD%;
    border-radius: 10px; box-shadow: var(--shadow); }
[data-testid="stAlert"] > div { background: transparent !important; }
[data-testid="stAlert"] * { color: %INK% !important; }
[data-testid="stAlert"] svg { color: %GOLD_DEEP% !important; fill: %GOLD_DEEP% !important; }
.stApp [data-testid="stSidebar"] [data-testid="stAlert"] { background: rgba(251,249,244,.07) !important; border-color: rgba(198,164,106,.5); box-shadow: none; }
.stApp [data-testid="stSidebar"] [data-testid="stAlert"] * { color: %CARD% !important; }
.stApp [data-testid="stSidebar"] [data-testid="stAlert"] svg { color: %GOLD% !important; fill: %GOLD% !important; }

/* ---------- template interaktif ---------- */
[data-testid="stForm"] { border: 0 !important; padding: 0 !important; background: transparent; }
.tpl-h { background: %NAVY%; color: %GOLD%; font-weight: 600; font-size: 12px; letter-spacing: 2px;
         padding: 10px 14px; border-radius: 10px; border-bottom: 3px solid %GOLD%; margin-bottom: 8px;
         min-height: 92px; display: flex; flex-direction: column; justify-content: center; }
.tpl-h .tpl-h-sub { color: rgba(251, 249, 244, 0.85); font-weight: 400; font-size: 11px; letter-spacing: 0.2px;
                    line-height: 1.35; margin-top: 4px; }
[class*="st-key-panel-"] div[data-testid="stMetric"] { box-shadow: inset 0 3px 0 %GOLD%; min-height: 0; padding: 10px 14px; }

/* ---------- kartu statistik besar (uji keacakan) ---------- */
[class*="st-key-kpi-big"] div[data-testid="stMetric"] { min-height: 0; padding: 10px 16px; }
[class*="st-key-kpi-big"] [data-testid="stMetricValue"], [class*="st-key-kpi-big"] [data-testid="stMetricValue"] * {
    font-size: 1.7rem; line-height: 1.2; overflow: visible !important; text-overflow: clip !important;
    white-space: normal !important; overflow-wrap: anywhere; }
[class*="st-key-kpi-big"] [data-testid="stMetricLabel"], [class*="st-key-kpi-big"] [data-testid="stMetricLabel"] * {
    font-size: .72rem; overflow: visible !important; text-overflow: clip !important; white-space: normal !important; }

/* ---------- responsif ---------- */
@media (max-width: 768px) {
  .block-container { padding-left: 1rem; padding-right: 1rem; }
  .hero { padding: 20px 20px 22px 20px; }
  .hero .title { font-size: 23px; }
  [data-testid="stMetricValue"], [data-testid="stMetricValue"] * { font-size: 1.25rem; }
  [class*="st-key-kpi-big"] [data-testid="stMetricValue"], [class*="st-key-kpi-big"] [data-testid="stMetricValue"] * { font-size: 1.45rem; }
  .sipoc-b { min-height: auto; }
  .concl { padding: 16px 18px; }
}
</style>
"""
for _k, _v in {"BG": BG, "NAVY": NAVY, "CARD_2": CARD_2, "CARD": CARD, "LINE": LINE, "GOLD_LIGHT": GOLD_LIGHT,
               "GOLD": GOLD, "GOLD_DEEP": GOLD_DEEP, "INK": INK, "GRAY_DARK": GRAY_DARK, "GRAY": GRAY, "DISPLAY": DISPLAY_FONT,
               "BODY": BODY_FONT}.items():
    CSS = CSS.replace(f"%{_k}%", _v)
st.markdown(CSS, unsafe_allow_html=True)

st.markdown(
    "<div class='hero'><div class='eyebrow'>DASHBOARD PENGENDALIAN KUALITAS · SIX SIGMA DMAI</div>"
    "<div class='title'>Dashboard Monitoring Pengendalian Kualitas Produksi Rokok SKT</div>"
    "<div class='sub'>Analisis Six Sigma Pada Proses Produksi Sigaret Kretek Tangan – PT. XYZ</div></div>",
    unsafe_allow_html=True)

# ============================================================
# STRUKTUR DATA
# ============================================================
NORM = NormalDist()
DATE, N = "Tanggal", "Jumlah diperiksa"
DEFECTS = ["Gembos", "Lem ambri tengah", "Lem ambri ujung", "Guntingan", "Korep", "Besar kepala"]
D, P = "Jumlah cacat", "Proporsi cacat"
FMEA_COLS = ["No", "Potensi kegagalan", "Penyebab kegagalan", "Dampak kegagalan", "S", "O", "D",
             "Usulan perbaikan"]

# Data contoh: data pemeriksaan QA PT. XYZ, 30 Maret - 30 Juni 2026 (66 subgrup).
# Nilai disalin sesuai data asli agar klasifikasi atas/bawah median pada uji keacakan identik.
EMBEDDED_CSV = """Tanggal,Jumlah diperiksa,Gembos,Lem ambri tengah,Lem ambri ujung,Guntingan,Korep,Besar kepala
2026-03-30,350,1.0000000000000009,10.999999999999991,5.999999999999985,2.0,2.9999999999999996,2.9999999999999996
2026-03-31,260,1.0,6.999999999999999,1.0,2.0,1.0,1.0
2026-04-01,500,2.0,8.0,5.0,3.0,1.0,4.0
2026-04-02,300,0.9999999999999989,11.00000000000001,6.0,0.9999999999999989,0.0,0.9999999999999989
2026-04-03,500,1.0,12.0,2.0,1.0,2.0,2.0
2026-04-06,50,2.0,2.0,2.0,0.0,0.0,0.0
2026-04-07,100,3.0,1.0,0.0,2.0,0.0,1.0
2026-04-08,200,2.0,0.0,4.0,1.0,1.0,4.0
2026-04-09,300,0.9999999999999989,8.000000000000012,8.000000000000012,0.0,0.9999999999999989,2.000000000000001
2026-04-10,150,1.0000000000000004,1.999999999999995,1.999999999999995,1.0000000000000004,0.0,3.0
2026-04-13,700,0.0,14.0,2.0,2.0,3.0,3.0
2026-04-14,300,0.9999999999999989,8.000000000000012,8.000000000000012,0.0,0.9999999999999989,2.000000000000001
2026-04-15,100,2.0,1.0,1.0,0.0,0.0,2.0
2026-04-16,100,1.0,4.0,0.0,1.0,0.0,0.0
2026-04-17,150,0.0,4.999999999999995,4.000000000000006,1.0000000000000004,0.0,0.0
2026-04-20,300,0.9999999999999989,8.000000000000012,8.000000000000012,0.0,0.9999999999999989,2.000000000000001
2026-04-21,500,3.0,16.0,2.0,5.0,1.0,6.999999999999999
2026-04-22,500,1.0,12.0,2.0,1.0,2.0,2.0
2026-04-23,500,1.0,13.000000000000002,5.0,1.0,1.0,4.0
2026-04-24,700,1.0,6.0,11.0,2.0,5.0,5.0
2026-04-27,800,11.0,15.0,17.0,2.0,3.0,10.0
2026-04-28,500,9.000000000000002,8.0,4.0,2.0,1.0,4.0
2026-04-29,500,6.0,8.0,8.0,2.0,4.0,4.0
2026-04-30,350,3.99999999999999,2.9999999999999996,8.000000000000014,1.9999999999999984,1.0000000000000009,5.000000000000004
2026-05-04,550,3.0000000000000027,11.0,5.999999999999995,2.0000000000000018,7.999999999999974,3.0000000000000027
2026-05-05,550,3.0000000000000027,12.99999999999998,7.999999999999974,1.0000000000000009,3.9999999999999982,6.999999999999985
2026-05-06,550,2.0000000000000018,14.000000000000023,5.999999999999995,2.0000000000000018,3.9999999999999982,5.999999999999995
2026-05-07,600,4.999999999999998,13.000000000000021,4.999999999999998,1.9999999999999978,6.0,4.000000000000002
2026-05-08,800,8.0,13.0,7.000000000000001,2.0,9.0,7.000000000000001
2026-05-09,500,4.0,11.000000000000002,2.0,6.0,3.0,5.0
2026-05-11,700,2.0000000000000018,18.99999999999997,9.00000000000003,4.999999999999998,2.0000000000000018,3.999999999999997
2026-05-12,650,3.000000000000003,20.999999999999996,12.000000000000027,3.9999999999999973,2.0000000000000018,1.0000000000000009
2026-05-13,650,7.999999999999995,12.000000000000027,7.00000000000002,3.000000000000003,7.00000000000002,2.0000000000000018
2026-05-14,700,2.0000000000000018,17.000000000000007,7.99999999999998,4.999999999999998,5.999999999999999,3.000000000000003
2026-05-15,650,1.0000000000000009,18.99999999999998,10.999999999999986,2.0000000000000018,1.0000000000000009,4.999999999999998
2026-05-18,800,9.0,24.0,23.0,2.0,2.0,10.0
2026-05-19,800,11.0,12.0,14.000000000000002,5.0,2.0,7.000000000000001
2026-05-20,400,5.0,3.0,6.0,1.0,2.0,3.0
2026-05-21,500,6.0,3.0,5.0,1.0,4.0,8.0
2026-05-22,100,6.0,8.0,12.0,2.0,5.0,6.0
2026-05-25,600,7.0,3.0,12.0,1.0,2.0,4.0
2026-05-26,700,0.0,14.0,2.0,2.0,3.0,3.0
2026-05-27,700,1.0,10.0,0.0,3.0,0.0,6.0
2026-05-28,700,0.0,4.0,6.0,1.0,4.0,0.0
2026-05-29,700,4.0,5.0,10.0,3.0,0.0,0.0
2026-06-02,400,5.0,15.0,8.0,2.0,2.0,3.0
2026-06-03,100,6.0,6.0,4.0,3.0,0.0,5.0
2026-06-04,300,0.0,2.0,2.0,3.0,3.0,7.0
2026-06-05,200,0.0,10.0,3.0,1.0,1.0,6.0
2026-06-08,500,7.000000000000001,8.0,13.000000000000002,4.0,4.0,8.0
2026-06-09,100,3.0,11.0,6.0,4.0,0.0,1.0
2026-06-10,100,7.000000000000001,11.0,8.0,0.0,0.0,1.0
2026-06-11,600,3.0,1.0,1.0,2.0,2.0,3.0
2026-06-12,700,0.0,22.0,10.0,0.0,3.0,3.0
2026-06-15,800,7.000000000000001,19.0,1.0,0.0,2.0,5.0
2026-06-16,300,1.0,23.0,9.0,2.0,0.0,0.0
2026-06-17,200,7.000000000000001,7.000000000000001,3.0,1.0,5.0,8.0
2026-06-18,500,3.0,12.0,9.0,4.0,4.0,2.0
2026-06-19,600,7.0,18.0,8.0,2.0,5.0,6.0
2026-06-22,300,3.0,22.0,5.0,4.0,2.0,6.0
2026-06-23,700,4.0,6.0,8.999999999999998,4.0,2.0,6.0
2026-06-24,700,1.0,6.0,11.0,2.0,5.0,5.0
2026-06-25,700,6.0,13.0,8.0,2.0,5.0,1.0
2026-06-26,600,4.0,13.000000000000002,2.0,1.0,1.0,0.0
2026-06-29,300,5.0,6.0,5.0,3.0,0.0,0.0
2026-06-30,300,3.0,9.0,3.0,3.0,4.0,1.0"""

EMBEDDED_FMEA = [
    {
        "No": 1,
        "Potensi kegagalan": "Pelintingan rokok tidak konsisten.",
        "Penyebab kegagalan": "Ketelitian pekerja berbeda-beda dan pekerja dapat mengalami kelelahan selama proses produksi.",
        "Dampak kegagalan": "Bentuk rokok tidak seragam dan berpotensi tidak memenuhi standar.",
        "S": 6,
        "O": 6,
        "D": 5,
        "Usulan perbaikan": "Memberikan pengarahan tentang standar pelintingan, mengatur waktu istirahat, dan melakukan pengawasan berkala."
    },
    {
        "No": 2,
        "Potensi kegagalan": "Pemotongan ujung rokok tidak seragam.",
        "Penyebab kegagalan": "Alat pemotong kurang tajam atau kondisi peralatan kurang baik.",
        "Dampak kegagalan": "Ujung rokok tidak sesuai standar sehingga produk berpotensi menjadi cacat.",
        "S": 6,
        "O": 5,
        "D": 5,
        "Usulan perbaikan": "Memeriksa kondisi alat sebelum digunakan dan melakukan perawatan serta penggantian alat pemotong bila diperlukan."
    },
    {
        "No": 3,
        "Potensi kegagalan": "Pemberian lem pada ambri tidak merata.",
        "Penyebab kegagalan": "Prosedur pelintingan dan pemberian lem belum diterapkan secara konsisten.",
        "Dampak kegagalan": "Ambri tidak merekat dengan baik sehingga menimbulkan kecacatan lem ambri tengah atau lem ambri ujung.",
        "S": 7,
        "O": 8,
        "D": 6,
        "Usulan perbaikan": "Menetapkan cara pemberian lem yang seragam, memberikan arahan kepada pekerja, dan memeriksa hasil perekatan secara berkala."
    },
    {
        "No": 4,
        "Potensi kegagalan": "Bahan baku atau lem tidak sesuai standar.",
        "Penyebab kegagalan": "Kadar air tembakau, kualitas kertas ambri, atau daya rekat lem tidak sesuai standar.",
        "Dampak kegagalan": "Hasil pelintingan atau perekatan ambri berpotensi tidak memenuhi standar kualitas.",
        "S": 7,
        "O": 6,
        "D": 6,
        "Usulan perbaikan": "Memeriksa kondisi bahan baku sebelum digunakan dan memastikan kualitas lem serta kertas ambri sesuai standar."
    },
    {
        "No": 5,
        "Potensi kegagalan": "Produk cacat tidak terdeteksi saat pemeriksaan.",
        "Penyebab kegagalan": "Pemeriksaan kurang teliti dan standar kecacatan belum dipahami secara seragam.",
        "Dampak kegagalan": "Produk yang tidak sesuai standar dapat lolos ke proses berikutnya.",
        "S": 7,
        "O": 5,
        "D": 7,
        "Usulan perbaikan": "Menyeragamkan kriteria kecacatan, menggunakan panduan pemeriksaan, dan melakukan pemeriksaan ulang secara berkala."
    },
    {
        "No": 6,
        "Potensi kegagalan": "Kondisi lingkungan kerja kurang sesuai.",
        "Penyebab kegagalan": "Suhu dan kelembapan berubah-ubah serta pencahayaan ruang produksi kurang memadai.",
        "Dampak kegagalan": "Kondisi bahan atau hasil produksi berpotensi menjadi tidak konsisten dan cacat lebih sulit terlihat saat pemeriksaan.",
        "S": 5,
        "O": 4,
        "D": 5,
        "Usulan perbaikan": "Memantau kondisi suhu dan kelembapan serta memastikan pencahayaan area kerja memadai."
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

# Nilai hasil perhitungan referensi pada data contoh (untuk verifikasi bila memakai data contoh)
NASKAH = {"p̄ peta kendali pertama": 0.060470434498529894, "Subgrup di luar batas": 12,
          "p̄ peta kendali kedua": 0.05746815901196449,
          "Statistik uji Z (runs test)": 0.8698816026155034, "p-value runs test": 0.3843651103916248,
          "Indeks kapabilitas": 0.5254628029532831, "DPMO": 60470.434498529896,
          "Level sigma": 3.0508365086606135}


class WorkbookError(Exception):
    """Pesan kesalahan yang aman ditampilkan kepada pengguna."""


# ============================================================
# FORMAT ANGKA (gaya Indonesia)
# ============================================================
ID_BULAN = ["Jan", "Feb", "Mar", "Apr", "Mei", "Jun", "Jul", "Agu", "Sep", "Okt", "Nov", "Des"]


def fmt_date(d):
    d = pd.Timestamp(d)
    return f"{d.day:02d} {ID_BULAN[d.month - 1]} {d.year}"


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
    t = re.sub(r"\(.*?\)", "", str(text).replace(" ", " "))
    return re.sub(r"\s+", " ", t).strip().lower().rstrip(".")


DATA_ALIASES = {"tanggal": DATE, "day": DATE, "jumlah diperiksa": N, "total sampel": N,
                **{norm(c): c for c in DEFECTS}}
FMEA_ALIASES = {"no": "No", "potensi kegagalan": "Potensi kegagalan",
                "mode kegagalan": "Potensi kegagalan",
                "penyebab kegagalan": "Penyebab kegagalan",
                "dampak kegagalan": "Dampak kegagalan",
                "s": "S", "severity": "S",
                "o": "O", "occurrence": "O",
                "d": "D", "detection": "D",
                "usulan perbaikan": "Usulan perbaikan"}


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
        warns.append("Baris dengan Jumlah diperiksa kosong/nol diabaikan: "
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
    for c in ["Potensi kegagalan", "Penyebab kegagalan", "Dampak kegagalan", "Usulan perbaikan"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    has_text = (df[["Potensi kegagalan", "Penyebab kegagalan", "Dampak kegagalan", "Usulan perbaikan"]] != "").any(axis=1)
    df = df[has_text & df[["S", "O", "D"]].notna().all(axis=1)].copy()
    df = df[(df["S"].between(1, 10)) & (df["O"].between(1, 10)) & (df["D"].between(1, 10))].copy()
    if df.empty:
        return None
    df["RPN"] = df["S"] * df["O"] * df["D"]
    df = df.reset_index(drop=True)
    df["No"] = np.arange(1, len(df) + 1)
    return df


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
            fmea = prepare_fmea(table_from_sheet(rawf, FMEA_ALIASES, ["potensi kegagalan", "s", "o", "d"], "FMEA"))
        except WorkbookError:
            try:
                fmea = prepare_fmea(table_from_sheet(rawf, FMEA_ALIASES, ["penyebab kegagalan", "s", "o", "d"], "FMEA"))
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
    """Batas kendali peta P dengan ukuran sampel bervariasi."""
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
    """Runs test terhadap median; klasifikasi p > median = 'atas', selainnya 'bawah'."""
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
    """Indeks kapabilitas atribut = Φ⁻¹(1 − p̄) / 3."""
    if df.empty:
        return None
    pbar = df[D].sum() / df[N].sum()
    if not 0 < pbar < 1:
        return None
    z = NORM.inv_cdf(1 - pbar)
    return {"pbar": pbar, "z": z, "index": z / 3}


def six_sigma(df, n_ctq=1):
    """DPU, DPO, DPMO, dan level sigma = Φ⁻¹(1 − DPO) + 1,5."""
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
    out = pd.DataFrame({"Jenis cacat": tot.index, "Frekuensi": np.rint(tot.values).astype(int)})
    grand = out["Frekuensi"].sum()
    out["Persentase"] = out["Frekuensi"] / grand if grand else 0.0
    out["Kumulatif"] = out["Persentase"].cumsum()
    out["Prioritas"] = (out["Kumulatif"] - out["Persentase"]) < 0.8
    return out


def terbilang_id(n):
    kata = ["nol", "satu", "dua", "tiga", "empat", "lima", "enam", "tujuh", "delapan", "sembilan",
            "sepuluh", "sebelas", "dua belas", "tiga belas", "empat belas", "lima belas",
            "enam belas", "tujuh belas", "delapan belas", "sembilan belas", "dua puluh"]
    n = int(n)
    return kata[n] if 0 <= n <= 20 else fmt_int(n)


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
        ("Template Data Dashboard Kualitas Produksi Rokok SKT", True),
        ("", False),
        ("Petunjuk Pengisian:", True),
        ("1. Sheet 'Data Harian': satu baris mewakili satu hari pemeriksaan (satu subgrup).", False),
        ("2. Isi Tanggal, Jumlah diperiksa (n), dan jumlah produk cacat untuk masing-masing jenis cacat.", False),
        ("3. Setiap produk yang ditolak dicatat pada satu jenis cacat utama sehingga "
         "Jumlah cacat = jumlah produk cacat.", False),
        ("4. Kolom berwarna abu-abu (Jumlah cacat, Proporsi cacat, dan RPN) terisi secara otomatis. Jangan diubah.", False),
        ("5. Sheet 'FMEA': isi Potensi Kegagalan, Penyebab Kegagalan, Dampak Kegagalan, nilai S, O, D (skala 1–10), "
         "dan Usulan Perbaikan.", False),
        ("6. Sheet 'SIPOC': tulis satu butir per baris pada kolom Supplier, Input, Process, Output, dan "
         "Customer. Urutan baris pada kolom Process menunjukkan urutan tahapan proses.", False),
        ("7. Jangan mengubah nama sheet atau judul kolom. Baris kosong dapat dibiarkan.", False),
        ("8. Simpan file dalam format Excel (.xlsx), lalu unggah melalui menu Sumber Data pada sidebar dashboard.", False),
        ("", False),
        ("Pedoman penilaian skala Severity (S), Occurrence (O), dan Detection (D) menggunakan skala 1–10 (AIAG, 2008).", False),
    ]
    for i, (t, b) in enumerate(lines, 1):
        ws.cell(i, 1, t).font = Font(bold=b, size=13 if i == 1 else 11, color=NAVY[1:] if b else "1F2937")
    ws.column_dimensions["A"].width = 115

    ws = wb.create_sheet("Data Harian")
    heads = ["Tanggal", "Jumlah diperiksa (n)", *DEFECTS, "Jumlah cacat (otomatis)", "Proporsi cacat (otomatis)"]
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
            ws.cell(i, 2, int(round(r[N])))
            for j, c in enumerate(DEFECTS, 3):
                ws.cell(i, j, int(round(r[c])))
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
    heads = ["No", "Potensi Kegagalan", "Penyebab Kegagalan", "Dampak Kegagalan", "S", "O", "D",
             "RPN (otomatis)", "Usulan Perbaikan"]
    for j, h in enumerate(heads, 1):
        c = ws.cell(1, j, h)
        c.fill, c.font, c.alignment, c.border = navy, white_b, center, box
    ws.row_dimensions[1].height = 34
    for col, wd in zip("ABCDEFGHI", [6, 32, 40, 40, 6, 6, 6, 14, 44]):
        ws.column_dimensions[col].width = wd
    rows = [] if fmea is None else fmea.to_dict("records")
    for i in range(2, max(len(rows), 0) + 12):
        if i - 2 < len(rows):
            r = rows[i - 2]
            vals = [i - 1, r["Potensi kegagalan"], r["Penyebab kegagalan"], r["Dampak kegagalan"],
                    int(r["S"]), int(r["O"]), int(r["D"])]
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, v)
            ws.cell(i, 9, r["Usulan perbaikan"])
        ws.cell(i, 8, f'=IF(COUNT(E{i}:G{i})=3,E{i}*F{i}*G{i},"")')
        ws.cell(i, 8).fill = PatternFill("solid", fgColor="F3F4F6")
        for j in range(1, 10):
            ws.cell(i, j).border = box
            ws.cell(i, j).alignment = wrap
    dv_sod = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True,
                            error="Nilai S, O, D harus 1–10", showErrorMessage=True)
    ws.add_data_validation(dv_sod)
    dv_sod.add("E2:G200")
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
    n_lines = 0
    if subtitle:
        lines_sub = [
            ln
            for sub_p in str(subtitle).split("<br>")
            for ln in ([sub_p] if "<" in sub_p else wrap_lines(sub_p, 108))
        ]
        n_lines = len(lines_sub)
        head += (
            f'<br><span style="font-family:Inter, Arial, sans-serif;font-size:13px;font-weight:400;'
            f'color:{GRAY_DARK}">{"<br>".join(lines_sub)}</span>'
        )
    top_margin = max(104, 72 + 22 * n_lines)
    fig.update_layout(
        title=dict(text=head, x=0, xanchor="left", y=0.97, yanchor="top", pad=dict(t=14, l=4),
                   font=dict(size=18, color=INK, family=DISPLAY_FONT)),
        height=height + max(0, top_margin - 104), plot_bgcolor=CARD, paper_bgcolor=CARD, showlegend=False,
        font=dict(color=GRAY_DARK, size=13, family=BODY_FONT), margin=dict(l=10, r=right, t=top_margin, b=58),
        hoverlabel=dict(bgcolor=NAVY, bordercolor=GOLD, font=dict(color=CARD, family=BODY_FONT)),
        modebar=dict(bgcolor="rgba(0,0,0,0)", color=GRAY, activecolor=GOLD_DEEP))
    fig.update_xaxes(showgrid=False, zeroline=False, showline=True, linecolor=GRAY_LIGHT, ticks="outside",
                     tickcolor=GRAY_LIGHT, title_font=dict(color=GRAY_DARK), automargin=True)
    fig.update_yaxes(showgrid=False, zeroline=False, showline=False, title_font=dict(color=GRAY_DARK))
    return fig


def show(fig, key=None):
    st.plotly_chart(fig, width="stretch", config={"displaylogo": False}, key=key)


def end_label(fig, x, y, text, color):
    fig.add_annotation(x=x, y=y, text=text, showarrow=False, xanchor="left", xshift=8,
                       font=dict(color=color, size=12))


def fig_pchart(lim, pbar, title, subtitle, excluded=(), show_labels=True):
    x = lim["Subgrup"]
    fig = go.Figure()
    for col in ("BKA", "BKB"):
        fig.add_trace(go.Scatter(x=x, y=lim[col], mode="lines", hoverinfo="skip",
                                 line=dict(color=GRAY_LIGHT, width=1.5, shape="hvh")))
    fig.add_trace(go.Scatter(x=x, y=lim["GT"], mode="lines", hoverinfo="skip",
                             line=dict(color=GOLD_DEEP, width=2, dash="dash")))
    fig.add_trace(go.Scatter(
        x=x, y=lim[P].astype(float), mode="lines+markers", line=dict(color=GRAY_DARK, width=1.5), connectgaps=False,
        marker=dict(size=5, color=GRAY_DARK, symbol="circle"),
        customdata=list(zip(lim[DATE].map(fmt_date), lim[N].round().astype(int), lim[D].round().astype(int),
                            lim["BKA"].astype(float), lim["BKB"].astype(float))),
        hovertemplate="Subgrup %{x} · %{customdata[0]}<br>p = %{y:.4f} (%{customdata[2]}/%{customdata[1]})"
                      "<br>BKA %{customdata[3]:.4f} · BKB %{customdata[4]:.4f}<extra></extra>"))
    ooc = lim[lim["Status"] != "Terkendali"]
    if not ooc.empty:
        fig.add_trace(go.Scatter(
            x=ooc["Subgrup"], y=ooc[P], mode="markers+text" if show_labels else "markers",
            text=ooc["Subgrup"].astype(str) if show_labels else None,
            textposition="top center", textfont=dict(color=NAVY, size=11),
            customdata=list(zip(ooc["Status"], ooc["BKA"].astype(float), ooc["BKB"].astype(float))),
            hovertemplate="Subgrup %{x} · %{customdata[0]}<br>p = %{y:.4f}<br>BKA %{customdata[1]:.4f} · "
                          "BKB %{customdata[2]:.4f}<extra></extra>",
            marker=dict(color=GOLD, size=12, symbol="circle", line=dict(color=NAVY, width=2))))
    last = lim.iloc[-1]
    end_label(fig, last["Subgrup"], last["BKA"], "BKA", GRAY)
    end_label(fig, last["Subgrup"], last["BKB"], "BKB", GRAY)
    end_label(fig, last["Subgrup"], pbar, f"p̄ = {fmt_dec(pbar, 4)}", GOLD_DEEP)

    style(fig, title, subtitle, height=H_STD)
    fig.update_xaxes(title="SUBGRUP (HARI PEMERIKSAAN)")
    fig.update_yaxes(title="PROPORSI CACAT", tickformat=".0%", rangemode="tozero")
    return fig


def fig_hbar(labels, values, highlight, title, subtitle, text, xtitle=None, height=None):
    colors = [GOLD if h else GRAY_LIGHT for h in highlight]
    fig = go.Figure(go.Bar(y=labels, x=values, orientation="h", marker_color=colors, text=text,
                           textposition="outside", cliponaxis=False, hoverinfo="skip",
                           textfont=dict(color=[GOLD_DEEP if h else GRAY_DARK for h in highlight])))
    style(fig, title, subtitle, height=height or 90 + 46 * len(labels), right=170)
    fig.update_yaxes(autorange="reversed", ticks="", tickfont=dict(color=INK))
    fig.update_xaxes(showticklabels=False, showline=False, ticks="", title=xtitle)
    return fig


_panel_n = [0]


def panel(title, subtitle=None):
    """Kartu berbingkai dengan judul untuk tabel/visual non-Plotly (gaya seragam dengan grafik)."""
    _panel_n[0] += 1
    box = st.container(key=f"panel-{_panel_n[0]}")
    sub = f"<div class='s'>{subtitle}</div>" if subtitle else ""
    box.markdown(f"<div class='panel-h'><div class='t'>{title}</div>{sub}</div>", unsafe_allow_html=True)
    return box


def page_header(stage, title):
    st.markdown(f"<div class='page-h'><span class='stage'>{stage}</span><span class='name'>{title}</span></div>"
                "<div class='page-rule'></div>", unsafe_allow_html=True)


def card(num, head, body):
    st.markdown(f"<div class='card'><div class='num'>{num}</div><div class='head'>{head}</div>"
                f"<div class='body'>{body}</div></div>", unsafe_allow_html=True)


def note(text):
    st.markdown(f"<div class='note'>{text}</div>", unsafe_allow_html=True)


_NUM_TXT = re.compile(r"^[−-]?[\d.]+(,\d+)?%?$")


def table(df, decimals=None, height=None, default_dec=4):
    """Tabel baca-saja: header tegas, garis pemisah tipis, angka rata kanan dengan format Indonesia."""
    decimals = decimals or {}
    cols = list(df.columns)
    kinds, cells = {}, {}
    for c in cols:
        ser = df[c]
        if pd.api.types.is_numeric_dtype(ser) and not pd.api.types.is_bool_dtype(ser):
            is_int = pd.api.types.is_integer_dtype(ser) or (c not in decimals and bool((ser.dropna() % 1 == 0).all()))
            nd = decimals.get(c, 0 if is_int else default_dec)
            cells[c] = [fmt_dec(v, nd) if nd else fmt_int(v) for v in ser]
            kinds[c] = "n"
        else:
            vals = []
            for v in ser:
                if isinstance(v, (date, pd.Timestamp)):
                    vals.append(fmt_date(v))
                else:
                    vals.append("—" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v))
            cells[c] = [_html.escape(v) for v in vals]
            non_empty = [v for v in vals if v != "—"]
            kinds[c] = "n" if non_empty and all(_NUM_TXT.match(v) for v in non_empty) else ""
    head = "".join(f"<th class='{kinds[c]}'>{_html.escape(str(c))}</th>" for c in cols)
    body = "".join("<tr>" + "".join(f"<td class='{kinds[c]}'>{cells[c][i]}</td>" for c in cols) + "</tr>"
                   for i in range(len(df)))
    style_ = f" style='max-height:{height}px'" if height else ""
    st.markdown(f"<div class='tbl-wrap'{style_}><table class='tbl'><thead><tr>{head}</tr></thead>"
                f"<tbody>{body}</tbody></table></div>", unsafe_allow_html=True)


# ============================================================
# TEMPLATE INTERAKTIF: SIPOC · FMEA · FISHBONE (tambah, ubah, hapus, ekspor ke Excel)
# ============================================================
SS = st.session_state
FISH_CATS = ["Man", "Machine", "Method", "Material", "Measurement", "Environment"]
FISH_ID = {"Man": "Manusia", "Machine": "Mesin", "Method": "Metode", "Material": "Material",
           "Measurement": "Pengukuran", "Environment": "Lingkungan"}
TXT_COLS = ["Potensi kegagalan", "Penyebab kegagalan", "Dampak kegagalan", "Usulan perbaikan"]
SOD = ["S", "O", "D"]
FMEA_EDIT = ["Potensi kegagalan", "Penyebab kegagalan", "Dampak kegagalan", "S", "O", "D", "Usulan perbaikan"]
FISH_COLS = ["Kategori", "Penyebab"]
DEFAULT_EFFECT = "Proses Produksi Rokok Sigaret Kretek Tangan (SKT) Belum Kapabel di PT. XYZ."
FISH_LAYOUT = [("Measurement", 1), ("Machine", 1), ("Man", 1), ("Material", -1), ("Environment", -1), ("Method", -1)]
FISH_DEFAULT = {
    "Measurement": ["Pemeriksaan produk kurang teliti.",
                    "Standar kualitas belum dipahami secara seragam.",
                    "Produk cacat tidak teridentifikasi saat pemeriksaan."],
    "Machine": ["Alat pemotong kurang tajam.",
                "Kondisi peralatan kurang baik.",
                "Peralatan tidak sesuai dengan kebutuhan produksi."],
    "Man": ["Pekerja kurang teliti saat melinting rokok.",
            "Keterampilan pekerja berbeda-beda.",
            "Pekerja mengalami kelelahan saat produksi."],
    "Material": ["Kadar air tembakau tidak sesuai.",
                 "Kualitas kertas ambri kurang baik.",
                 "Daya rekat lem kurang optimal."],
    "Environment": ["Suhu ruang produksi tidak sesuai.",
                    "Kelembapan ruangan berubah-ubah.",
                    "Pencahayaan area kerja kurang memadai."],
    "Method": ["Teknik pelintingan tidak konsisten.",
               "Pemotongan ujung rokok tidak seragam.",
               "Pemberian lem pada ambri tidak merata."],
}
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def esc(text):
    """Escape karakter HTML agar teks pengguna aman dipakai pada label Plotly."""
    return str(text).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def wrap_lines(text, width):
    out, line_ = [], ""
    for wd in str(text).split():
        if line_ and len(line_) + 1 + len(wd) > width:
            out.append(line_)
            line_ = wd
        else:
            line_ = (line_ + " " + wd).strip()
    if line_:
        out.append(line_)
    return out or [""]


# ---------- bentuk & pembersihan data template ----------
def fmea_types(df):
    d = df.copy()
    for c in FMEA_EDIT:
        if c not in d.columns:
            d[c] = None
    d = d[FMEA_EDIT].copy()
    for c in SOD:
        d[c] = pd.to_numeric(d[c], errors="coerce").round().astype("Int64")
    for c in TXT_COLS:
        d[c] = d[c].astype(object)
    return d.reset_index(drop=True)


def df_fmea(rows):
    return fmea_types(pd.DataFrame(list(rows), columns=FMEA_EDIT))


def fmea_clean(df):
    """Bersihkan tabel FMEA dan hitung RPN = S × O × D (hanya untuk baris dengan S, O, D valid 1-10)."""
    d = fmea_types(df)
    for c in TXT_COLS:
        d[c] = d[c].fillna("").astype(str).str.strip()
    has = (d[TXT_COLS] != "").any(axis=1) | d[SOD].notna().any(axis=1)
    d = d[has].reset_index(drop=True)
    x = d[SOD].astype("float")
    ok = x.notna().all(axis=1) & (x >= 1).all(axis=1) & (x <= 10).all(axis=1)
    d["RPN"] = (x["S"] * x["O"] * x["D"]).where(ok)
    d["Lengkap"] = ok
    d.insert(0, "No", np.arange(1, len(d) + 1))
    return d


def fish_empty():
    return pd.DataFrame({c: [] for c in FISH_COLS}, dtype="object")


def fish_default():
    rows = [(c, t) for c in FISH_CATS for t in FISH_DEFAULT.get(c, [])]
    return pd.DataFrame({"Kategori": [r[0] for r in rows], "Penyebab": [r[1] for r in rows]}, dtype="object")


def fish_clean(df):
    d = df.copy()
    d["Kategori"] = d["Kategori"].where(d["Kategori"].isin(FISH_CATS))
    d["Penyebab"] = d["Penyebab"].fillna("").astype(str).str.strip()
    d = d[d["Kategori"].notna() & (d["Penyebab"] != "")].copy()
    d["_o"] = d["Kategori"].map({c: i for i, c in enumerate(FISH_CATS)})
    return d.sort_values("_o", kind="stable").drop(columns="_o").reset_index(drop=True)


def sipoc_frame(k, items):
    return pd.DataFrame({k: list(items)}, dtype="object")


def sipoc_lists():
    out = {}
    for k in SIPOC_KEYS:
        df = SS.get(f"cur_sipoc_{k}", SS.get(f"base_sipoc_{k}"))
        out[k] = [] if df is None else [str(v).strip() for v in df[k] if pd.notna(v) and str(v).strip()]
    return out


# ---------- status sesi: tabel dasar, hasil edit terakhir, versi editor ----------
def _tpl_set(name, df):
    SS[f"base_{name}"] = df.reset_index(drop=True)
    SS[f"cur_{name}"] = SS[f"base_{name}"]
    SS[f"ver_{name}"] = SS.get(f"ver_{name}", 0) + 1


def _tpl_append(name, row):
    cur = SS.get(f"cur_{name}", SS[f"base_{name}"])
    add = pd.DataFrame([row], columns=list(cur.columns)).astype(object)
    new = pd.concat([cur.astype(object), add], ignore_index=True)
    _tpl_set(name, fmea_types(new) if name == "fmea" else new)


def tpl_base(name):
    key = f"ed_{name}_{SS.get(f'ver_{name}', 0)}"
    if key not in SS and f"cur_{name}" in SS:
        SS[f"base_{name}"] = SS[f"cur_{name}"]
    return SS[f"base_{name}"], key


def _store_path():
    for base in (Path(__file__).resolve().parent, Path(tempfile.gettempdir())):
        try:
            p = base / "template_interaktif_tersimpan.json"
            if p.exists() or os.access(base, os.W_OK):
                return p
        except Exception:
            continue
    return None


def _records(df, cols):
    out = []
    for r in df[cols].astype(object).where(df[cols].notna(), None).to_dict("records"):
        out.append({k: (int(v) if k in SOD and v is not None else v) for k, v in r.items()})
    return out


def tpl_state():
    fmea_df = SS.get("cur_fmea", SS.get("base_fmea"))
    fish_df = SS.get("cur_fish", SS.get("base_fish"))
    return {"sipoc": sipoc_lists(), "fmea": _records(fmea_df, FMEA_EDIT),
            "fish": _records(fish_df, FISH_COLS), "effect": SS.get("tpl_effect_saved", DEFAULT_EFFECT)}


def _write_saved():
    try:
        p = _store_path()
        if p is None:
            return False
        p.write_text(json.dumps(SS.get("saved", {}), ensure_ascii=False, indent=1), encoding="utf-8")
        return True
    except Exception:
        return False


def _snap(kind):
    s_ = tpl_state()
    part = ({"sipoc": s_["sipoc"]} if kind == "sipoc" else {"fmea": s_["fmea"]} if kind == "fmea"
            else {"fish": s_["fish"], "effect": s_["effect"]})
    return json.dumps(part, ensure_ascii=False, sort_keys=True, default=str)


def cb_commit(kind):
    if kind == "fish":
        SS["tpl_effect_saved"] = str(SS.get("fish_effect", SS.get("tpl_effect_saved", DEFAULT_EFFECT))).strip()             or DEFAULT_EFFECT
    s_ = tpl_state()
    sv = SS.setdefault("saved", {})
    if kind == "sipoc":
        sv["sipoc"] = s_["sipoc"]
    elif kind == "fmea":
        sv["fmea"] = s_["fmea"]
    else:
        sv["fish"], sv["effect"] = s_["fish"], s_["effect"]
    SS[f"snap_{kind}"] = _snap(kind)
    SS["tpl_flash"] = ("Data berhasil disimpan." if _write_saved() else
                       "Data disimpan untuk sesi ini. Penyimpanan ke berkas tidak tersedia di lingkungan ini; "
                       "gunakan ekspor ke Excel sebagai cadangan.")


def tpl_source_state():
    fm_src = SS.get("src_fmea")
    rows = [] if fm_src is None else _records(fmea_types(fm_src), FMEA_EDIT)
    return {"sipoc": SS.get("src_sipoc", SIPOC), "fmea": rows,
            "fish": _records(fish_default(), FISH_COLS), "effect": DEFAULT_EFFECT}


def cb_unsave(kind):
    sv = SS.setdefault("saved", {})
    keys = ("fish", "effect") if kind == "fish" else (kind,)
    for k in keys:
        sv.pop(k, None)
    _write_saved()
    src = tpl_source_state()
    tpl_apply({k: src[k] for k in keys})
    SS[f"snap_{kind}"] = _snap(kind)
    SS["tpl_flash"] = "Data tersimpan dihapus. Dashboard kembali menggunakan data aktif."


def tpl_load():
    try:
        p = _store_path()
        if p is not None and p.exists():
            return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        pass
    return None


def tpl_apply(state):
    if "sipoc" in state:
        sp = state["sipoc"] or {}
        for k in SIPOC_KEYS:
            _tpl_set(f"sipoc_{k}", sipoc_frame(k, [str(v) for v in sp.get(k, [])]))
    if "fmea" in state:
        _tpl_set("fmea", df_fmea([{c: r.get(c) for c in FMEA_EDIT} for r in state["fmea"] or []]))
    if "fish" in state:
        fi = state["fish"] or []
        _tpl_set("fish", pd.DataFrame({"Kategori": [r.get("Kategori") for r in fi],
                                       "Penyebab": [r.get("Penyebab") for r in fi]}, dtype="object")
                 if fi else fish_empty())
    if "effect" in state:
        SS["tpl_effect_saved"] = state["effect"] or DEFAULT_EFFECT
        SS["fish_effect"] = SS["tpl_effect_saved"]


def parse_template_xlsx(raw_bytes):
    xls = pd.ExcelFile(io.BytesIO(raw_bytes), engine="openpyxl")
    by = {norm(x): x for x in xls.sheet_names}
    state, msgs = {}, []
    if "sipoc" in by:
        raws = pd.read_excel(xls, sheet_name=by["sipoc"], header=None)
        for i in range(min(len(raws), 10)):
            heads = [norm(v) if pd.notna(v) else "" for v in raws.iloc[i].tolist()]
            if all(norm(k) in heads for k in SIPOC_KEYS):
                state["sipoc"] = {k: [str(v).strip() for v in raws.iloc[i + 1:, heads.index(norm(k))]
                                      if pd.notna(v) and str(v).strip()] for k in SIPOC_KEYS}
                break
    if "fmea" in by:
        rawf = pd.read_excel(xls, sheet_name=by["fmea"], header=None)
        try:
            f = table_from_sheet(rawf, FMEA_ALIASES, ["potensi kegagalan", "s", "o", "d"], "FMEA")
            f = fmea_types(f)
            state["fmea"] = _records(f[f[FMEA_EDIT].notna().any(axis=1)], FMEA_EDIT)
        except WorkbookError:
            try:
                f = table_from_sheet(rawf, FMEA_ALIASES, ["penyebab kegagalan", "s", "o", "d"], "FMEA")
                f = fmea_types(f)
                state["fmea"] = _records(f[f[FMEA_EDIT].notna().any(axis=1)], FMEA_EDIT)
            except WorkbookError as exc:
                msgs.append(str(exc))
    if "fishbone" in by:
        rawb = pd.read_excel(xls, sheet_name=by["fishbone"], header=None)
        if rawb.shape[1] > 1 and pd.notna(rawb.iloc[0, 1]):
            state["effect"] = str(rawb.iloc[0, 1]).strip()
        try:
            b = table_from_sheet(rawb, {"kategori": "Kategori", "penyebab": "Penyebab"}, ["kategori", "penyebab"], "Fishbone")
            inv = {v.lower(): k for k, v in FISH_ID.items()}
            b["Kategori"] = b["Kategori"].map(lambda v: v if v in FISH_CATS else inv.get(str(v).strip().lower()))
            b = fish_clean(b[["Kategori", "Penyebab"]])
            state["fish"] = _records(b, FISH_COLS)
        except WorkbookError as exc:
            msgs.append(str(exc))
    return state, msgs


def tpl_init():
    if "base_fmea" in SS:
        return
    SS["saved"] = tpl_load() or {}
    state = tpl_source_state()
    state.update({k: v for k, v in SS["saved"].items() if k in ("sipoc", "fmea", "fish", "effect")})
    tpl_apply(state)
    for k in ("sipoc", "fmea", "fish"):
        SS[f"snap_{k}"] = _snap(k)


def cb_add_sipoc():
    cat, txt = SS.get("tpl_sipoc_cat"), str(SS.get("tpl_sipoc_txt", "")).strip()
    if cat not in SIPOC_KEYS or not txt:
        SS["tpl_flash"] = "Isi butir terlebih dahulu sebelum menambahkan."
        return
    cur = SS.get(f"cur_sipoc_{cat}", SS[f"base_sipoc_{cat}"])
    new = pd.concat([cur.astype(object), pd.DataFrame({cat: [txt]}, dtype="object")], ignore_index=True)
    _tpl_set(f"sipoc_{cat}", new)
    SS["tpl_flash"] = f"Butir ditambahkan ke {cat}."


def cb_add_fmea():
    g = lambda k: str(SS.get(k, "")).strip()
    if not (g("tpl_f_potensi") or g("tpl_f_penyebab")):
        SS["tpl_flash"] = "Isi Potensi Kegagalan atau Penyebab Kegagalan terlebih dahulu."
        return
    _tpl_append("fmea", {
        "Potensi kegagalan": g("tpl_f_potensi"),
        "Penyebab kegagalan": g("tpl_f_penyebab"),
        "Dampak kegagalan": g("tpl_f_dampak"),
        "S": int(SS.get("tpl_f_s", 5)),
        "O": int(SS.get("tpl_f_o", 5)),
        "D": int(SS.get("tpl_f_d", 5)),
        "Usulan perbaikan": g("tpl_f_usulan")
    })
    for k in ("tpl_f_potensi", "tpl_f_penyebab", "tpl_f_dampak", "tpl_f_usulan"):
        SS[k] = ""
    for k in ("tpl_f_s", "tpl_f_o", "tpl_f_d"):
        SS[k] = 5
    SS["tpl_flash"] = "Mode kegagalan berhasil ditambahkan ke tabel FMEA."


def cb_add_fish():
    cat, txt = SS.get("tpl_fish_cat"), str(SS.get("tpl_fish_txt", "")).strip()
    if cat not in FISH_CATS or not txt:
        SS["tpl_flash"] = "Isi penyebab terlebih dahulu sebelum menambahkan."
        return
    _tpl_append("fish", {"Kategori": cat, "Penyebab": txt})
    SS["tpl_flash"] = f"Penyebab ditambahkan ke kategori {cat}."


def cb_clear(kind):
    if kind == "sipoc":
        for k in SIPOC_KEYS:
            _tpl_set(f"sipoc_{k}", sipoc_frame(k, []))
    elif kind == "fmea":
        _tpl_set("fmea", df_fmea([]))
    else:
        _tpl_set("fish", fish_empty())
    SS["tpl_flash"] = "Data pada tabel berhasil dikosongkan."


def cb_sample(kind):
    if kind == "sipoc":
        for k in SIPOC_KEYS:
            _tpl_set(f"sipoc_{k}", sipoc_frame(k, SIPOC.get(k, [])))
    elif kind == "fmea":
        _tpl_set("fmea", df_fmea(EMBEDDED_FMEA))
    else:
        _tpl_set("fish", fish_default())
        SS["fish_effect"] = SS["tpl_effect_saved"] = DEFAULT_EFFECT
    SS["tpl_flash"] = "Contoh data berhasil dimuat."


def cb_import():
    up = SS.get("tpl_upload")
    if up is None:
        SS["tpl_flash"] = "Pilih berkas Excel terlebih dahulu."
        return
    try:
        state, msgs = parse_template_xlsx(up.getvalue())
    except Exception as exc:
        SS["tpl_flash"] = f"Berkas tidak dapat dibaca: {type(exc).__name__}"
        return
    if not state:
        SS["tpl_flash"] = "Tidak ditemukan sheet SIPOC, FMEA, atau Fishbone pada berkas tersebut."
        return
    tpl_apply(state)
    SS["tpl_flash"] = "Data berhasil dimuat dari Excel: " + ", ".join(
        n for n, k in (("SIPOC", "sipoc"), ("FMEA", "fmea"), ("Fishbone", "fish")) if k in state) + "."


def cb_delete(name):
    idx = list(SS.get(f"tpl_del_{name}", []))
    if not idx:
        SS["tpl_flash"] = "Pilih baris yang akan dihapus."
        return
    cur = SS.get(f"cur_{name}", SS[f"base_{name}"]).reset_index(drop=True)
    new = cur.drop(index=[i for i in idx if i in cur.index]).reset_index(drop=True)
    _tpl_set(name, fmea_types(new) if name == "fmea" else new)
    SS[f"tpl_del_{name}"] = []
    SS["tpl_flash"] = f"{len(idx)} baris dihapus."


def cb_delete_sipoc():
    cat = SS.get("tpl_del_sipoc_cat")
    idx = list(SS.get("tpl_del_sipoc_idx", []))
    if cat not in SIPOC_KEYS or not idx:
        SS["tpl_flash"] = "Pilih butir yang akan dihapus."
        return
    cur = SS.get(f"cur_sipoc_{cat}", SS[f"base_sipoc_{cat}"]).reset_index(drop=True)
    _tpl_set(f"sipoc_{cat}", cur.drop(index=[i for i in idx if i in cur.index]).reset_index(drop=True))
    SS["tpl_del_sipoc_idx"] = []
    SS["tpl_flash"] = f"{len(idx)} butir dihapus dari {cat}."


def delete_ui(name, label_fn, n_rows):
    c = st.columns([4, 1], vertical_alignment="bottom")
    c[0].multiselect("Hapus baris", list(range(n_rows)), key=f"tpl_del_{name}", format_func=label_fn,
                     placeholder="Pilih baris yang akan dihapus")
    c[1].button("Hapus terpilih", on_click=cb_delete, args=(name,), key=f"tpl_delbtn_{name}", width="stretch")


# ---------- ekspor ke Excel ----------
def _xl_head(ws, heads, row=1):
    thin = Side(style="thin", color="D2CABB")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    for j, h in enumerate(heads, 1):
        c = ws.cell(row, j, h)
        c.fill = PatternFill("solid", fgColor=NAVY[1:])
        c.font = Font(bold=True, color=GOLD[1:])
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = box
    ws.row_dimensions[row].height = 30
    return box


def xl_add_sipoc(wb, items):
    ws = wb.create_sheet("SIPOC")
    box = _xl_head(ws, SIPOC_KEYS)
    wrap = Alignment(wrap_text=True, vertical="top")
    n = max([len(items.get(k, [])) for k in SIPOC_KEYS] + [0])
    for i in range(n + 10):
        for j, k in enumerate(SIPOC_KEYS, 1):
            col = items.get(k, [])
            c = ws.cell(i + 2, j, col[i] if i < len(col) else None)
            c.border, c.alignment, c.font = box, wrap, Font(color=INK[1:])
    for j in range(1, 6):
        ws.column_dimensions[chr(64 + j)].width = 34
    ws.freeze_panes = "A2"


def xl_add_fmea(wb, df):
    ws = wb.create_sheet("FMEA")
    heads = ["No", "Potensi Kegagalan", "Penyebab Kegagalan", "Dampak Kegagalan", "S", "O", "D",
             "RPN (otomatis)", "Usulan Perbaikan"]
    box = _xl_head(ws, heads)
    wrap = Alignment(wrap_text=True, vertical="top")
    rows = [] if df is None else df.to_dict("records")
    for i in range(2, len(rows) + 12):
        if i - 2 < len(rows):
            r = rows[i - 2]
            vals = [i - 1, r["Potensi kegagalan"], r["Penyebab kegagalan"], r["Dampak kegagalan"]]
            vals += [None if pd.isna(r[c]) else int(r[c]) for c in SOD]
            for j, v in enumerate(vals, 1):
                ws.cell(i, j, v)
            ws.cell(i, 9, r["Usulan perbaikan"])
        ws.cell(i, 8, f'=IF(COUNT(E{i}:G{i})=3,E{i}*F{i}*G{i},"")')
        ws.cell(i, 8).fill = PatternFill("solid", fgColor=CARD_2[1:])
        for j in range(1, 10):
            ws.cell(i, j).border, ws.cell(i, j).alignment = box, wrap
            ws.cell(i, j).font = Font(color=INK[1:], bold=(j == 8))
    dv_sod = DataValidation(type="whole", operator="between", formula1="1", formula2="10", allow_blank=True,
                            error="Nilai S, O, D harus 1–10", showErrorMessage=True)
    ws.add_data_validation(dv_sod)
    dv_sod.add("E2:G200")
    for col, wd in zip("ABCDEFGHI", [6, 32, 40, 40, 6, 6, 6, 14, 44]):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = "C2"


def xl_add_fish(wb, df, effect):
    ws = wb.create_sheet("Fishbone")
    ws.cell(1, 1, "Masalah / efek").font = Font(bold=True, color=NAVY[1:])
    ws.cell(1, 2, effect).font = Font(bold=True, color=INK[1:])
    box = _xl_head(ws, ["Kategori", "Penyebab", "Keterangan kategori"], row=3)
    wrap = Alignment(wrap_text=True, vertical="top")
    rows = [] if df is None else df.to_dict("records")
    for i in range(4, len(rows) + 14):
        r = rows[i - 4] if i - 4 < len(rows) else {}
        vals = [r.get("Kategori"), r.get("Penyebab"), FISH_ID.get(r.get("Kategori"))]
        for j, v in enumerate(vals, 1):
            c = ws.cell(i, j, v)
            c.border, c.alignment, c.font = box, wrap, Font(color=INK[1:])
    dv = DataValidation(type="list", formula1='"' + ",".join(FISH_CATS) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add("A4:A300")
    for col, wd in zip("ABC", [16, 70, 22]):
        ws.column_dimensions[col].width = wd
    ws.freeze_panes = "A4"


def _wb_bytes(wb):
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _new_wb():
    wb = Workbook()
    wb.remove(wb.active)
    return wb


def export_sipoc_xlsx(items):
    wb = _new_wb()
    xl_add_sipoc(wb, items)
    return _wb_bytes(wb)


def export_fmea_xlsx(df):
    wb = _new_wb()
    xl_add_fmea(wb, df)
    return _wb_bytes(wb)


def export_fish_xlsx(df, effect):
    wb = _new_wb()
    xl_add_fish(wb, df, effect)
    return _wb_bytes(wb)


def export_all_xlsx(data, fmea_df, items, fish_df, effect):
    ok = fmea_df[fmea_df["Lengkap"]].copy() if fmea_df is not None and len(fmea_df) else None
    if ok is not None and ok.empty:
        ok = None
    if ok is not None:
        ok = ok.reset_index(drop=True)
        ok["No"] = np.arange(1, len(ok) + 1)
        for c in SOD:
            ok[c] = ok[c].astype(int)
        ok = ok[FMEA_COLS]
    wb = load_workbook(io.BytesIO(build_template(data, ok, items)))
    xl_add_fish(wb, fish_df, effect)
    return _wb_bytes(wb)


# ---------- diagram fishbone ----------
def fish_groups(fish_df):
    return {c: [str(t).strip() for t in fish_df.loc[fish_df["Kategori"] == c, "Penyebab"] if str(t).strip()]
            for c in FISH_CATS}


FISH_HEAD = "Produk Cacat pada Proses Produksi Rokok Sigaret Kretek Tangan (SKT) di PT XYZ"
FISH_SUB = ("Identifikasi faktor-faktor penyebab yang menyebabkan produk cacat "
            "pada proses produksi rokok SKT berdasarkan enam aspek")


def fig_fishbone_tpl(fish_df, effect):
    groups = fish_groups(fish_df)
    n_max = max([len(v) for v in groups.values()] + [3])
    L, DX, XT = 20.0, 6.0, (21.0, 45.0, 69.0)
    X_HEAD = 77.0
    fig = go.Figure()
    fig.add_shape(type="line", x0=1, x1=X_HEAD, y0=0, y1=0, line=dict(color=NAVY, width=4))
    fig.add_annotation(x=X_HEAD + 0.4, y=0, ax=X_HEAD - 4, ay=0, xref="x", yref="y", axref="x", ayref="y", text="",
                       showarrow=True, arrowhead=2, arrowsize=1.6, arrowwidth=4, arrowcolor=NAVY)
    head = "<br>".join(esc(x) for x in wrap_lines(FISH_HEAD, 16))
    fig.add_annotation(x=X_HEAD + 0.8, y=0, text=f"<b>{head}</b>", showarrow=False, xanchor="left", align="left",
                       font=dict(color=CARD, size=13), bgcolor=NAVY, bordercolor=GOLD, borderwidth=2, borderpad=9)
    for i, (cat, sgn) in enumerate(FISH_LAYOUT):
        xt = XT[i % 3]
        xs = xt + DX
        causes = groups[cat]
        has = bool(causes)
        c_br = BURGUNDY if has else GRAY_LIGHT
        fig.add_shape(type="line", x0=xt, y0=sgn, x1=xs, y1=0, line=dict(color=c_br, width=3))
        fig.add_annotation(x=xt, y=sgn, text=f"<b>{esc(cat)}</b>", showarrow=False, yshift=18 * sgn,
                           font=dict(color=CARD if has else INK, size=14), bgcolor=BURGUNDY if has else CARD_2,
                           bordercolor=GOLD if has else GRAY_LIGHT, borderwidth=1.5, borderpad=6)
        items = causes if has else ["(belum ada penyebab)"]
        n = len(items)
        for k, cz in enumerate(items):
            kk = n - 1 - k if sgn > 0 else k
            f = 0.5 if n == 1 else 0.26 + 0.48 * kk / (n - 1)
            y = sgn * f
            xb = xs - DX * f
            fig.add_shape(type="line", x0=xb - L, y0=y, x1=xb, y1=y,
                          line=dict(color=GOLD_DEEP if has else GRAY_LIGHT, width=2))
            fig.add_annotation(x=xb - L + 0.6, y=y, text="<br>".join(esc(w) for w in wrap_lines(cz, 20)),
                               showarrow=False, xanchor="left", yanchor="bottom",
                               yshift=6, align="left",
                               font=dict(color=INK if has else GRAY, size=11))
    sub = "<br>".join(wrap_lines(FISH_SUB, 92))
    style(fig, "DIAGRAM SEBAB AKIBAT (<i>FISHBONE</i>)", sub,
          height=int(min(1560, 2 * (110 * n_max + 40) + 250)), right=20)
    fig.update_layout(margin=dict(l=10, r=30, t=170, b=40),
                      title=dict(pad=dict(t=14, l=4)))
    fig.update_xaxes(range=[0, 100], visible=False)
    fig.update_yaxes(range=[-1.32, 1.32], visible=False)
    return fig


@st.cache_data(show_spinner=False)
def fishbone_png(rows_json, effect, dpi=200):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    rows = json.loads(rows_json)
    effect = (effect or "").strip() or "—"
    groups = {c: [] for c in FISH_CATS}
    for r in rows:
        if r.get("Kategori") in groups and str(r.get("Penyebab", "")).strip():
            groups[r["Kategori"]].append(str(r["Penyebab"]).strip())
    n_max = max([len(v) for v in groups.values()] + [3])
    Hh = n_max * 1.25 + 0.5
    L, DX, XT, X_HEAD = 20.0, 6.0, (21.0, 45.0, 69.0), 77.0
    W_IN = 18.0
    fig_h = 2 * Hh + 3.8
    fig = plt.figure(figsize=(W_IN, fig_h), facecolor=CARD)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_xlim(0, 100)
    ax.set_ylim(-Hh - 1.2, Hh + 2.6)
    ax.axis("off")
    fig.canvas.draw()
    rend = fig.canvas.get_renderer()
    t1 = ax.text(1, Hh + 2.35, "DIAGRAM SEBAB AKIBAT (", fontsize=18, fontweight="bold", color=INK, ha="left", va="top")
    x = ax.transData.inverted().transform((t1.get_window_extent(rend).x1, 0))[0]
    t2 = ax.text(x, Hh + 2.35, "FISHBONE", fontsize=18, fontweight="bold", fontstyle="italic", color=INK,
                 ha="left", va="top")
    x = ax.transData.inverted().transform((t2.get_window_extent(rend).x1, 0))[0]
    ax.text(x, Hh + 2.35, ")", fontsize=18, fontweight="bold", color=INK, ha="left", va="top")
    ax.text(1, Hh + 1.55, "\n".join(wrap_lines(FISH_SUB, 120)), fontsize=11.5, color=GRAY_DARK, ha="left",
            va="top", linespacing=1.35)
    ax.plot([1, X_HEAD], [0, 0], color=NAVY, lw=5, solid_capstyle="butt", zorder=2)
    ax.annotate("", xy=(X_HEAD + 0.6, 0), xytext=(X_HEAD - 4, 0),
                arrowprops=dict(arrowstyle="-|>", color=NAVY, lw=5, mutation_scale=32), zorder=2)
    ax.text(X_HEAD + 1.0, 0, "\n".join(wrap_lines(FISH_HEAD, 16)), fontsize=13, fontweight="bold", color=CARD,
            ha="left", va="center", linespacing=1.3,
            bbox=dict(boxstyle="round,pad=0.6", fc=NAVY, ec=GOLD, lw=2), zorder=3)
    for i, (cat, sgn) in enumerate(FISH_LAYOUT):
        xt = XT[i % 3]
        xs = xt + DX
        causes = groups[cat]
        has = bool(causes)
        ax.plot([xt, xs], [sgn * Hh, 0], color=BURGUNDY if has else GRAY_LIGHT, lw=3.2, zorder=2)
        ax.text(xt, sgn * (Hh + 0.55), cat, fontsize=14, fontweight="bold", color=CARD if has else INK,
                ha="center", va="center", zorder=3,
                bbox=dict(boxstyle="round,pad=0.4", fc=BURGUNDY if has else CARD_2,
                          ec=GOLD if has else GRAY_LIGHT, lw=1.6))
        items = causes if has else ["(belum ada penyebab)"]
        n = len(items)
        for k, cz in enumerate(items):
            kk = n - 1 - k if sgn > 0 else k
            f = 0.5 if n == 1 else 0.26 + 0.48 * kk / (n - 1)
            y = sgn * Hh * f
            xb = xs - DX * f
            ax.plot([xb - L, xb], [y, y], color=GOLD_DEEP if has else GRAY_LIGHT, lw=2.2, zorder=2)
            ax.text(xb - L + 0.6, y + 0.12, "\n".join(wrap_lines(cz, 22)), fontsize=11, linespacing=1.25,
                    color=INK if has else GRAY, ha="left", va="bottom", zorder=3)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=dpi, facecolor=CARD)
    plt.close(fig)
    return buf.getvalue()


def fmea_view(df):
    """Tabel FMEA untuk editor: kolom RPN = S × O × D diurutkan dari RPN tertinggi hingga terendah."""
    d = fmea_types(df)
    x = d[SOD].astype("float")
    ok = x.notna().all(axis=1) & (x >= 1).all(axis=1) & (x <= 10).all(axis=1)
    d["RPN"] = (x["S"] * x["O"] * x["D"]).where(ok).round().astype("Int64")
    d = d.sort_values("RPN", ascending=False, na_position="last", kind="stable").reset_index(drop=True)
    return d


def save_status(kind):
    label = {"sipoc": "SIPOC", "fmea": "FMEA", "fish": "Fishbone"}.get(kind, kind.upper())
    if _snap(kind) != SS.get(f"snap_{kind}"):
        st.warning(f"Status Penyimpanan: Ada perubahan data {label} yang belum disimpan. "
                   f"Tekan tombol Simpan {label} untuk menerapkan pembaruan ke dashboard.")
    elif kind in SS.get("saved", {}):
        st.caption(f"Status Penyimpanan: Data {label} tersimpan dan aktif digunakan pada dashboard.")
    else:
        st.caption(f"Status Penyimpanan: Menggunakan data {label} aktif (belum disimpan secara lokal).")


def action_bar(kind, label, xlsx_bytes, xlsx_name):
    if kind == "fish":
        r1 = st.columns(3)
        r1[0].button(f"Simpan {label}", on_click=cb_commit, args=(kind,), key=f"tpl_sv_{kind}", width="stretch")
        r1[1].download_button(f"⬇ Ekspor {label} ke Excel", xlsx_bytes, xlsx_name, mime=XLSX_MIME, width="stretch",
                              key=f"tpl_dl_{kind}")
        r1[2].button("Contoh Fishbone", on_click=cb_sample, args=(kind,), key=f"tpl_sm_{kind}", width="stretch")
        r2 = st.columns(2)
        r2[0].button(f"Kosongkan {label}", on_click=cb_clear, args=(kind,), key=f"tpl_cl_{kind}", width="stretch")
        r2[1].button("Hapus Data Tersimpan", on_click=cb_unsave, args=(kind,), key=f"tpl_us_{kind}", width="stretch",
                     disabled=(kind not in SS.get("saved", {})))
    elif kind in ("fmea", "sipoc"):
        r1 = st.columns(3)
        r1[0].button(f"Simpan {label}", on_click=cb_commit, args=(kind,), key=f"tpl_sv_{kind}", width="stretch")
        r1[1].download_button(f"⬇ Ekspor {label}", xlsx_bytes, xlsx_name, mime=XLSX_MIME, width="stretch",
                              key=f"tpl_dl_{kind}")
        r1[2].button(f"Muat Contoh {label}", on_click=cb_sample, args=(kind,), key=f"tpl_sm_{kind}", width="stretch")
        r2 = st.columns(2)
        r2[0].button(f"Kosongkan {label}", on_click=cb_clear, args=(kind,), key=f"tpl_cl_{kind}", width="stretch")
        r2[1].button("Hapus Data Tersimpan", on_click=cb_unsave, args=(kind,), key=f"tpl_us_{kind}", width="stretch",
                     disabled=(kind not in SS.get("saved", {})))
    else:
        b = st.columns(5)
        b[0].button(f"Simpan {label}", on_click=cb_commit, args=(kind,), key=f"tpl_sv_{kind}", width="stretch")
        b[1].download_button(f"⬇ Ekspor {label} ke Excel", xlsx_bytes, xlsx_name, mime=XLSX_MIME, width="stretch",
                             key=f"tpl_dl_{kind}")
        b[2].button("Muat Contoh Data", on_click=cb_sample, args=(kind,), key=f"tpl_sm_{kind}", width="stretch")
        b[3].button(f"Kosongkan {label}", on_click=cb_clear, args=(kind,), key=f"tpl_cl_{kind}", width="stretch")
        b[4].button("Hapus Data Tersimpan", on_click=cb_unsave, args=(kind,), key=f"tpl_us_{kind}", width="stretch",
                    disabled=(kind not in SS.get("saved", {})))


SIPOC_DESC = {
    "Supplier": "Pihak yang menyediakan bahan atau kebutuhan produksi.",
    "Input": "Bahan dan kebutuhan yang digunakan dalam proses produksi.",
    "Process": "Tahapan kegiatan dalam proses produksi.",
    "Output": "Hasil yang diperoleh dari proses produksi.",
    "Customer": "Pihak yang menerima atau menggunakan hasil produksi.",
}


def ui_sipoc():
    with panel("TAMBAH DATA SIPOC", "Pilih kategori, isi data baru, lalu tekan tombol Tambah."):
        with st.form("tpl_sipoc_form", clear_on_submit=True):
            fc = st.columns([1.2, 3, 0.8], vertical_alignment="bottom")
            fc[0].selectbox("Kategori", SIPOC_KEYS, key="tpl_sipoc_cat")
            fc[1].text_input("Isi Data", key="tpl_sipoc_txt",
                             placeholder="Contoh: Pemasok bahan baku dan bahan pendukung produksi")
            fc[2].form_submit_button("Tambah", on_click=cb_add_sipoc, width="stretch")
    with panel("EDIT DATA SIPOC", "Klik isi tabel untuk mengubah data. Gunakan baris kosong paling bawah untuk "
                                  "menambahkan data baru. Urutkan tahapan pada bagian Process sesuai alur proses produksi."):
        ecols = st.columns([1.05, 1.45, 1.55, 1.25, 1.05])
        for ecol, sk in zip(ecols, SIPOC_KEYS):
            with ecol:
                st.markdown(
                    f"<div class='tpl-h'><div>{sk}</div>"
                    f"<div class='tpl-h-sub'>{SIPOC_DESC[sk]}</div></div>",
                    unsafe_allow_html=True,
                )
                sb, skey = tpl_base(f"sipoc_{sk}")
                sc = st.data_editor(sb, key=skey, num_rows="dynamic", hide_index=True, width="stretch",
                                    height=320, column_config={sk: st.column_config.TextColumn("Data", width="large")})
                SS[f"cur_sipoc_{sk}"] = sc.reset_index(drop=True)
        s_items = sipoc_lists()
        dc = st.columns([1.2, 3, 0.8], vertical_alignment="bottom")
        dcat = dc[0].selectbox("Pilih Kategori", SIPOC_KEYS, key="tpl_del_sipoc_cat")
        cur_k = SS.get(f"cur_sipoc_{dcat}", SS[f"base_sipoc_{dcat}"]).reset_index(drop=True)
        dc[1].multiselect("Pilih Data yang Akan Dihapus", list(range(len(cur_k))), key="tpl_del_sipoc_idx",
                          format_func=lambda i: f"{i + 1}. {str(cur_k[dcat].iloc[i])[:70]}",
                          placeholder="Pilih data yang ingin dihapus")
        dc[2].button("Hapus", on_click=cb_delete_sipoc, key="tpl_delbtn_sipoc", width="stretch")
        st.caption("JUMLAH DATA SIPOC · " + " | ".join(f"{k}: {len(s_items.get(k, []))}" for k in SIPOC_KEYS))
    save_status("sipoc")
    action_bar("sipoc", "SIPOC", export_sipoc_xlsx(s_items), "Template_SIPOC.xlsx")


def ui_fmea(show_rank=True, active_source_label=""):
    with panel("TAMBAH MODE KEGAGALAN", "Skala Severity (S), Occurrence (O), dan Detection (D) menggunakan nilai 1–10. RPN dihitung otomatis (S × O × D)."):
        st.text_input("Potensi Kegagalan", key="tpl_f_potensi",
                      placeholder="Contoh: Pemberian lem pada ambri tidak merata")
        r2 = st.columns(2)
        r2[0].text_area("Penyebab Kegagalan", key="tpl_f_penyebab", height=95,
                        placeholder="Uraikan akar penyebab terjadinya mode kegagalan")
        r2[1].text_area("Dampak Kegagalan", key="tpl_f_dampak", height=95,
                        placeholder="Uraikan dampak kegagalan terhadap produk atau proses berikutnya")
        r3 = st.columns([1, 1, 1, 1.3], vertical_alignment="bottom")
        f_s = r3[0].number_input("Severity (S)", min_value=1, max_value=10, value=5, step=1, key="tpl_f_s")
        f_o = r3[1].number_input("Occurrence (O)", min_value=1, max_value=10, value=5, step=1, key="tpl_f_o")
        f_d = r3[2].number_input("Detection (D)", min_value=1, max_value=10, value=5, step=1, key="tpl_f_d")
        r3[3].metric("Risk Priority Number (RPN)", fmt_int(int(f_s) * int(f_o) * int(f_d)))
        st.text_area("Usulan Perbaikan", key="tpl_f_usulan", height=95,
                     placeholder="Uraikan tindakan perbaikan atau pencegahan yang sesuai dengan mode kegagalan")
        st.button("Tambah ke Tabel FMEA", on_click=cb_add_fmea, key="tpl_f_add")

    with panel("TABEL FMEA", "Diurutkan otomatis berdasarkan nilai RPN tertinggi hingga terendah · Klik sel untuk mengubah nilai · RPN terhitung otomatis (S × O × D)"):
        fb, fkey = tpl_base("fmea")
        sorted_view = fmea_view(fb)
        ed = st.data_editor(
            sorted_view,
            key=fkey,
            num_rows="dynamic",
            hide_index=True,
            width="stretch",
            height=380,
            column_order=["Potensi kegagalan", "Dampak kegagalan", "Penyebab kegagalan", "S", "O", "D", "RPN", "Usulan perbaikan"],
            disabled=["RPN"],
            column_config={
                "Potensi kegagalan": st.column_config.TextColumn("Potensi Kegagalan", width="large"),
                "Dampak kegagalan": st.column_config.TextColumn("Dampak Kegagalan", width="large"),
                "Penyebab kegagalan": st.column_config.TextColumn("Penyebab Kegagalan", width="large"),
                "S": st.column_config.NumberColumn("Severity (S)", min_value=1, max_value=10, step=1, format="%d", width="small"),
                "O": st.column_config.NumberColumn("Occurrence (O)", min_value=1, max_value=10, step=1, format="%d", width="small"),
                "D": st.column_config.NumberColumn("Detection (D)", min_value=1, max_value=10, step=1, format="%d", width="small"),
                "RPN": st.column_config.NumberColumn("RPN", format="%d", width="small", help="S × O × D, dihitung otomatis"),
                "Usulan perbaikan": st.column_config.TextColumn("Usulan Perbaikan", width="large")
            }
        )
        new = fmea_types(ed)
        new_sorted = fmea_view(new)
        SS["cur_fmea"] = new_sorted[FMEA_EDIT].reset_index(drop=True)
        calc = new_sorted["RPN"].fillna(-1).astype(int).to_numpy()
        shown = pd.to_numeric(ed["RPN"], errors="coerce").fillna(-1).astype(int).to_numpy()
        if len(calc) != len(shown) or (calc != shown).any():
            _tpl_set("fmea", SS["cur_fmea"])
            st.rerun()
        _fcur = SS["cur_fmea"]
        delete_ui("fmea", lambda i: f"{i + 1}. " + str(_fcur["Potensi kegagalan"].iloc[i] or _fcur["Penyebab kegagalan"].iloc[i]
                                                         or "(baris kosong)")[:70], len(_fcur))

    fm_t = fmea_clean(SS["cur_fmea"])
    fm_rank = fm_t[fm_t["Lengkap"]].sort_values("RPN", ascending=False, kind="stable").reset_index(drop=True)
    sumber_ket = f" · Sumber Data: {active_source_label}" if active_source_label else ""
    st.caption(f"Ringkasan Data FMEA: {len(fm_t)} baris total · {len(fm_rank)} data lengkap dengan nilai RPN terhitung{sumber_ket}.")
    save_status("fmea")

    if show_rank:
        if fm_rank.empty:
            note("Lengkapi nilai Severity (S), Occurrence (O), dan Detection (D) berskala 1–10 pada minimal satu mode kegagalan untuk menampilkan peringkat prioritas risiko.")
        else:
            labs = [f"{i + 1}. " + esc((r_["Potensi kegagalan"] or r_["Penyebab kegagalan"] or "Mode kegagalan").rstrip("."))
                    for i, r_ in fm_rank.iterrows()]
            top_row = fm_rank.iloc[0]
            top_mode = (top_row["Potensi kegagalan"] or top_row["Penyebab kegagalan"] or "Mode kegagalan utama").rstrip(".")
            show(fig_hbar(labs, fm_rank["RPN"].astype(int).tolist(), [i == 0 for i in range(len(labs))],
                          "PERINGKAT PRIORITAS RISIKO BERDASARKAN RPN",
                          f"Visualisasi nilai Risk Priority Number (RPN) untuk menentukan prioritas penanganan setiap mode kegagalan "
                          f"(prioritas tertinggi: {lower_first(top_mode)} dengan RPN {fmt_int(top_row['RPN'])}).",
                          text=[f"{fmt_int(r_['RPN'])}  (S{int(r_['S'])} × O{int(r_['O'])} × D{int(r_['D'])})"
                                for _, r_ in fm_rank.iterrows()]))
    action_bar("fmea", "FMEA", export_fmea_xlsx(fm_rank if not fm_rank.empty else fm_t), "Template_FMEA.xlsx")


def ui_fish():
    if "fish_effect" not in SS:
        SS["fish_effect"] = SS.get("tpl_effect_saved", DEFAULT_EFFECT)
    with panel("Tambah Penyebab", "Tentukan judul masalah (kepala ikan), pilih kategori, lalu tulis penyebabnya. "
                                  "Satu kategori dapat memiliki banyak penyebab"):
        fish_effect = st.text_input("Judul masalah atau akibat (kepala diagram)", key="fish_effect")
        SS["tpl_effect_saved"] = fish_effect
        with st.form("tpl_fish_form", clear_on_submit=True):
            gc = st.columns([1.1, 3, 0.8], vertical_alignment="bottom")
            gc[0].selectbox("Kategori", FISH_CATS, key="tpl_fish_cat")
            gc[1].text_input("Penyebab", key="tpl_fish_txt", placeholder="Contoh: Alat pemotong kurang tajam")
            gc[2].form_submit_button("Tambah", on_click=cb_add_fish)
    with panel("Tabel Penyebab", "Ubah sel langsung · baris kosong paling bawah untuk menambah · gunakan kontrol "
                                 "Hapus untuk menghapus baris · diagram di bawah diperbarui otomatis"):
        bb, bkey = tpl_base("fish")
        bc = st.data_editor(
            bb, key=bkey, num_rows="dynamic", hide_index=True, width="stretch", height=300,
            column_config={
                "Kategori": st.column_config.SelectboxColumn("Kategori", options=FISH_CATS, width="small"),
                "Penyebab": st.column_config.TextColumn("Penyebab", width="large")})
        SS["cur_fish"] = bc.reset_index(drop=True)
        _bcur = SS["cur_fish"]
        delete_ui("fish", lambda i: f"{i + 1}. [{_bcur['Kategori'].iloc[i] or '-'}] "
                                    f"{str(_bcur['Penyebab'].iloc[i] or '(kosong)')[:60]}", len(_bcur))
    fish_t = fish_clean(SS["cur_fish"])
    save_status("fish")
    show(fig_fishbone_tpl(fish_t, fish_effect), key="fishbone_editor")
    try:
        png = fishbone_png(json.dumps(_records(fish_t, FISH_COLS), ensure_ascii=False), fish_effect)
    except Exception as exc:
        png = None
        st.warning(f"Gambar PNG belum dapat dibuat ({type(exc).__name__}). Pastikan paket matplotlib terpasang.")
    if png:
        st.download_button("⬇ Download Fishbone (PNG)", png, "Diagram_Fishbone.png", mime="image/png",
                           key="tpl_dl_fish_png")
    action_bar("fish", "Fishbone", export_fish_xlsx(fish_t, fish_effect), "Template_Fishbone.xlsx")


# ============================================================
# SIDEBAR: SUMBER DATA, FILTER, NAVIGASI
# ============================================================
st.sidebar.markdown("<div class='brand'><div class='b1'>Pengendalian Kualitas</div>"
                    "<div class='b2'>Produksi Rokok SKT – PT. XYZ</div></div>", unsafe_allow_html=True)
source = st.sidebar.radio("Sumber Data", ["Data Contoh", "Unggah Data Perusahaan"])
notes, using_embedded = [], True
uploaded_filename = None
data_all, fmea, _ = embedded()
sipoc, fmea_source, sipoc_source = SIPOC, "Data Contoh", "Data Contoh"
if source == "Unggah Data Perusahaan":
    up = st.sidebar.file_uploader("Workbook sesuai template (.xlsx)", type=["xlsx"])
    if up is None:
        st.sidebar.info("Belum ada file yang diunggah. Dashboard sementara menampilkan data contoh.")
    else:
        try:
            data_up, fmea_up, sipoc_up, notes = read_upload(up.getvalue())
            data_all, using_embedded = data_up, False
            uploaded_filename = up.name
            if fmea_up is not None:
                fmea, fmea_source = fmea_up, "Data Hasil Unggahan"
            else:
                notes = notes + ["Sheet FMEA kosong atau tidak ditemukan pada file unggahan; menggunakan data contoh FMEA."]
            if sipoc_up is not None:
                sipoc, sipoc_source = sipoc_up, "Data Hasil Unggahan"
            else:
                notes = notes + ["Sheet SIPOC kosong atau tidak ditemukan pada file unggahan; menggunakan data contoh SIPOC."]
        except WorkbookError as exc:
            st.error(f"File '{up.name}' belum dapat dibaca: {exc}")
            st.info("Unduh template pada halaman Data dan Template, isi sesuai petunjuk, lalu unggah kembali.")
        except Exception as exc:
            st.error(f"Kesalahan saat membaca '{up.name}': {type(exc).__name__}: {exc}")

st.sidebar.download_button("⬇ Unduh Template Kosong", template_blank(),
                           file_name="Template_Data_SKT.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           width="stretch")

# Sinkronisasi otomatis editor FMEA & SIPOC saat sumber unggahan berubah
upload_sig = f"{using_embedded}|{uploaded_filename}|{len(data_all)}|{fmea_source}|{sipoc_source}"
if SS.get("_last_upload_sig") != upload_sig:
    SS["_last_upload_sig"] = upload_sig
    SS["src_sipoc"], SS["src_fmea"] = sipoc, fmea
    if "base_fmea" in SS:
        sv_existing = SS.get("saved", {})
        if not using_embedded:
            # Ketika pengguna mengunggah template baru, perbarui editor agar mengikuti data terbaru
            if "fmea" not in sv_existing or fmea_source == "Data Hasil Unggahan":
                _tpl_set("fmea", df_fmea([] if fmea is None else _records(fmea_types(fmea), FMEA_EDIT)))
                SS["snap_fmea"] = _snap("fmea")
            if "sipoc" not in sv_existing or sipoc_source == "Data Hasil Unggahan":
                for k in SIPOC_KEYS:
                    _tpl_set(f"sipoc_{k}", sipoc_frame(k, [str(v) for v in sipoc.get(k, [])]))
                SS["snap_sipoc"] = _snap("sipoc")
        else:
            if "fmea" not in sv_existing:
                _tpl_set("fmea", df_fmea([] if fmea is None else _records(fmea_types(fmea), FMEA_EDIT)))
                SS["snap_fmea"] = _snap("fmea")
            if "sipoc" not in sv_existing:
                for k in SIPOC_KEYS:
                    _tpl_set(f"sipoc_{k}", sipoc_frame(k, [str(v) for v in sipoc.get(k, [])]))
                SS["snap_sipoc"] = _snap("sipoc")

SS["src_sipoc"], SS["src_fmea"] = sipoc, fmea
tpl_init()
_sv = SS.get("saved", {})
if any((_sv.get("sipoc") or {}).values()):
    sipoc, sipoc_source = _sv["sipoc"], "Data Tersimpan"
if _sv.get("fmea"):
    _f = fmea_clean(df_fmea(_sv["fmea"]))
    _f = _f[_f["Lengkap"]].copy()
    if not _f.empty:
        _f["No"] = np.arange(1, len(_f) + 1)
        for _c in SOD:
            _f[_c] = _f[_c].astype(int)
        fmea, fmea_source = prepare_fmea(_f[FMEA_COLS]), "Data Tersimpan"
elif "cur_fmea" in SS:
    _f_live = fmea_clean(SS["cur_fmea"])
    _f_live = _f_live[_f_live["Lengkap"]].copy()
    if not _f_live.empty:
        _f_live["No"] = np.arange(1, len(_f_live) + 1)
        for _c in SOD:
            _f_live[_c] = _f_live[_c].astype(int)
        fmea = prepare_fmea(_f_live[FMEA_COLS])
    else:
        fmea = None

if SS.get("tpl_flash"):
    st.toast(SS.pop("tpl_flash"))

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
page = st.sidebar.radio("Navigasi", ["Define", "Measure", "Analyze", "Improve", "Data dan Template"])
for msg in notes:
    st.sidebar.warning(msg)

# ============================================================
# PENGATURAN PENGELUARAN SUBGRUP
# ============================================================
OOC_SHOW = "Tampilkan Nomor Subgrup"
OOC_HIDE = "Sembunyikan Nomor Subgrup"
ss_ = st.session_state
ss_.setdefault("cfg_ooc", OOC_SHOW)
if ss_["cfg_ooc"] not in (OOC_SHOW, OOC_HIDE):
    ss_["cfg_ooc"] = OOC_SHOW

auto = auto_exclude(data)
excluded = sorted(auto)


def second_chart(excl):
    kept_ = data[~data["Subgrup"].isin(excl)]
    if len(kept_) < 2:
        return kept_, None, None, pd.DataFrame()
    lim, pbar = with_limits(kept_)
    return kept_, lim, pbar, lim[lim["Status"] != "Terkendali"]


lim1, pbar1 = with_limits(data)
ooc1 = lim1[lim1["Status"] != "Terkendali"]
kept, lim2, pbar2, ooc2 = second_chart(excluded)
rt = run_test(kept)
par = pareto_table(data)
tot_n, tot_d = int(round(data[N].sum())), int(round(data[D].sum()))
pr_all = tot_d / tot_n
fm = fmea.sort_values("RPN", ascending=False, kind="stable").reset_index(drop=True) if fmea is not None else None


def lower_first(t):
    t = str(t).strip().rstrip(".")
    return t[:1].lower() + t[1:] if t else t


def conclusion(stage, points):
    li = "".join(f"<li>{p_}</li>" for p_ in points)
    st.markdown(f"<div class='concl'><div class='ttl'>Kesimpulan Tahap {stage}</div><ul>{li}</ul></div>",
                unsafe_allow_html=True)


# ============================================================
# DEFINE
# ============================================================
if page == "Define":
    page_header("Define", "Diagram SIPOC Proses Produksi Rokok SKT")
    proc = sipoc.get("Process", [])
    n_sup, n_inp, n_out, n_cus = (len(sipoc.get(k_, [])) for k_ in ("Supplier", "Input", "Output", "Customer"))
    sumber_sipoc_txt = ("file unggahan perusahaan" if sipoc_source == "Data Hasil Unggahan" else
                        "data tersimpan pada dashboard" if sipoc_source == "Data Tersimpan" else "data contoh")
    note(f"Diagram SIPOC berikut memetakan {n_sup} pemasok, {n_inp} kelompok input, {len(proc)} tahapan proses, "
         f"{n_out} output, dan {n_cus} pelanggan ({sumber_sipoc_txt}) untuk memantau {len(DEFECTS)} karakteristik "
         f"cacat pada {len(data)} subgrup pemeriksaan.")
    cols = st.columns([1.05, 1.45, 1.55, 1.25, 1.05])
    for col, k_ in zip(cols, SIPOC_KEYS):
        with col:
            li = "".join(f"<li style='margin-bottom:4px'>{t}</li>" for t in sipoc.get(k_, []))
            tag = "ol" if k_ == "Process" else "ul"
            st.markdown(f"<div class='sipoc-h'>{k_}</div><div class='sipoc-b'><{tag} style='padding-left:18px;"
                        f"margin:0'>{li}</{tag}></div>", unsafe_allow_html=True)
    conclusion("Define", [
        f"Ruang lingkup perbaikan adalah proses produksi rokok SKT yang terdiri atas <b>{len(proc)} tahapan</b>"
        + (f", mulai dari {lower_first(proc[0])} hingga {lower_first(proc[-1])}" if proc else "") + ".",
        f"Output proses adalah {join_id([lower_first(x) for x in sipoc.get('Output', ['produk rokok SKT'])])}, "
        f"yang diterima oleh {join_id([lower_first(x) for x in sipoc.get('Customer', ['pelanggan'])])}.",
        f"Kualitas produk dipantau melalui <b>{len(DEFECTS)} karakteristik cacat (CTQ)</b>: "
        f"{join_id([d_.lower() for d_ in DEFECTS])}.",
    ])
    st.markdown("#### Isi dan Ubah SIPOC")
    ui_sipoc()

# ============================================================
# MEASURE
# ============================================================
elif page == "Measure":
    page_header("Measure", "KONDISI PROSES PRODUKSI SKT – PT. XYZ")
    k = st.columns(4)
    k[0].metric("JUMLAH SUBGRUP (HARI)", fmt_int(len(data)))
    k[1].metric("UNIT DIPERIKSA", fmt_int(tot_n))
    k[2].metric("PRODUK CACAT", fmt_int(tot_d))
    k[3].metric("PROPORSI CACAT", fmt_pct(pr_all, 2))
    tbl = data[["Subgrup", DATE, N, *DEFECTS, D, P]].copy()
    tbl[DATE] = tbl[DATE].dt.date
    tbl[[N, *DEFECTS, D]] = tbl[[N, *DEFECTS, D]].round().astype(int)
    top = par.iloc[0]
    with panel("DATA HASIL PEMERIKSAAN PRODUKSI HARIAN",
               f"Rekapitulasi {len(data)} subgrup pemeriksaan ({fmt_date(start)} – {fmt_date(end)}) dengan total "
               f"{fmt_int(tot_n)} unit diperiksa dan {fmt_int(tot_d)} produk cacat (proporsi rata-rata {fmt_pct(pr_all, 2)})."):
        table(tbl, decimals={P: 4}, height=380)
    note(f"Ukuran sampel harian bervariasi antara {fmt_int(data[N].min())} hingga {fmt_int(data[N].max())} unit "
         f"(rata-rata {fmt_dec(data[N].mean(), 0)} unit per hari), dengan jenis cacat tertinggi pada "
         f"{top['Jenis cacat'].lower()} sebanyak {fmt_int(top['Frekuensi'])} unit ({fmt_pct(top['Persentase'])}).")
    conclusion("Measure", [
        f"Selama {fmt_date(start)} – {fmt_date(end)} terdapat <b>{len(data)} subgrup</b> pemeriksaan dengan total "
        f"<b>{fmt_int(tot_n)} unit</b> diperiksa dan <b>{fmt_int(tot_d)} produk cacat</b>, sehingga proporsi cacat "
        f"sebesar <b>{fmt_pct(pr_all, 2)}</b>.",
        f"Ukuran sampel harian bervariasi antara {fmt_int(data[N].min())} dan {fmt_int(data[N].max())} unit, sehingga "
        "batas kendali peta P dihitung untuk setiap subgrup.",
        f"Jenis cacat yang paling sering muncul adalah {top['Jenis cacat'].lower()} "
        f"({fmt_int(top['Frekuensi'])} produk, {fmt_pct(top['Persentase'])} dari seluruh cacat).",
    ])

# ============================================================
# ANALYZE
# ============================================================
elif page == "Analyze":
    page_header("Analyze", "HASIL ANALISIS PENGENDALIAN KUALITAS")
    tabs = st.tabs(["PETA KENDALI P", "UJI KEACAKAN", "KAPABILITAS PROSES", "LEVEL SIGMA", "DIAGRAM PARETO",
                    "DIAGRAM SEBAB-AKIBAT"])

    with tabs[0]:
        ooc_opts = [OOC_SHOW, OOC_HIDE]
        ss_["cfg_ooc"] = st.radio("PENGATURAN LABEL SUBGRUP DI LUAR BATAS KENDALI", ooc_opts, horizontal=True,
                                  index=ooc_opts.index(ss_["cfg_ooc"]) if ss_["cfg_ooc"] in ooc_opts else 0)
        st.caption("Pengaturan ini hanya memengaruhi tampilan nomor subgrup pada titik di luar batas kendali "
                   "(out of control). Titik tersebut tetap ditampilkan dengan warna pembeda. Batas Kendali Atas (BKA), "
                   "Batas Kendali Bawah (BKB), garis tengah, dan hasil perhitungan tidak berubah.")
        show_labels = ss_["cfg_ooc"] == OOC_SHOW
        n_up = int((ooc1["Status"] == "Di atas BKA").sum())
        n_lo = int((ooc1["Status"] == "Di bawah BKB").sum())
        show(fig_pchart(lim1, pbar1,
                        "PETA KENDALI P PERTAMA",
                        f"Proporsi cacat pada {len(data)} subgrup pengamatan (p̄ = {fmt_dec(pbar1, 4)}), "
                        f"terdapat {len(ooc1)} subgrup di luar batas kendali ({n_up} di atas BKA dan {n_lo} di bawah BKB).",
                        show_labels=show_labels))
        if len(ooc1):
            t = ooc1[["Subgrup", DATE, N, D, P, "BKA", "BKB", "Status"]].copy()
            t[DATE] = t[DATE].dt.date
            t[[N, D]] = t[[N, D]].round().astype(int)
            t.columns = ["NOMOR SUBGRUP", "TANGGAL PENGAMATAN", "UNIT DIPERIKSA", "JUMLAH CACAT", "PROPORSI CACAT",
                         "BKA", "BKB", "STATUS KENDALI"]
            with panel("DAFTAR SUBGRUP DI LUAR BATAS KENDALI PETA P PERTAMA",
                       f"Rincian {len(t)} subgrup pada peta P pertama yang melewati batas kendali ({n_up} di atas BKA, {n_lo} di bawah BKB)."):
                table(t, decimals={"PROPORSI CACAT": 4, "BKA": 4, "BKB": 4})
        else:
            note(f"Seluruh {len(data)} subgrup berada di antara BKB dan BKA pada peta P pertama sehingga tidak terdapat titik di luar batas kendali.")

        if not excluded:
            note(f"Seluruh {len(data)} subgrup telah berada dalam batas kendali sehingga tidak diperlukan pengeluaran subgrup dan peta P kedua tidak terbentuk.")
        elif lim2 is not None:
            show(fig_pchart(lim2, pbar2,
                            "PETA KENDALI P KEDUA",
                            f"Proporsi cacat pada {len(kept)} subgrup tersisa (p̄ = {fmt_dec(pbar2, 4)}) setelah "
                            f"pengeluaran {len(excluded)} subgrup yang berada di luar batas kendali pada peta P pertama.",
                            excluded=excluded, show_labels=show_labels))
            note(f"Sebanyak {len(excluded)} subgrup (subgrup {', '.join(map(str, excluded))}) dikeluarkan dari analisis "
                 f"karena berada di luar batas kendali akibat penyebab khusus (special cause variation). "
                 f"Setelah perhitungan ulang pada {len(kept)} subgrup tersisa, "
                 + ("seluruh titik telah berada dalam batas kendali." if ooc2.empty
                    else f"masih terdapat {len(ooc2)} subgrup di luar batas kendali."))

    cap = capability(kept) if len(kept) else None
    ss = six_sigma(data)
    rt = run_test(kept)

    with tabs[1]:
        if rt is None:
            st.warning("Uji keacakan memerlukan data di atas dan di bawah median.")
        else:
            alpha_rt = 0.05
            acak = rt["p"] > alpha_rt
            x = kept.sort_values("Subgrup")["Subgrup"]
            y = kept.sort_values("Subgrup")[P]
            kpi_rt = [("N₁ (ATAS)", str(rt["n1"])), ("N₂ (BAWAH)", str(rt["n2"])), ("RUN (V)", str(rt["V"])),
                      ("μV", fmt_dec(rt["mu"], 2)), ("Z", fmt_dec(rt["z"], 3)), ("P-VALUE", fmt_dec(rt["p"], 3))]
            for r0 in (0, 3):
                with st.container(key=f"kpi-big-{r0}"):
                    for col, (lab, val) in zip(st.columns(3), kpi_rt[r0:r0 + 3]):
                        col.metric(lab, val)
            fig = go.Figure()
            fig.add_hline(y=rt["median"], line=dict(color=GRAY, width=1.5, dash="dash"))
            fig.add_trace(go.Scatter(x=x, y=y, mode="lines", line=dict(color=GRAY_LIGHT, width=1), hoverinfo="skip"))
            fig.add_trace(go.Scatter(x=x, y=y, mode="markers", hovertemplate="Subgrup %{x}: %{y:.4f}<extra></extra>",
                                     marker=dict(size=8, symbol="circle", color=[GOLD if a else NAVY for a in rt["above"]], line=dict(color=NAVY, width=1))))
            fig.add_annotation(x=x.iloc[-1], y=rt["median"], text=f"MEDIAN {fmt_dec(rt['median'], 3)}",
                               showarrow=False, xanchor="left", xshift=8, yshift=10,
                               font=dict(color=GRAY_DARK, size=12))
            style(fig, "HASIL UJI KEACAKAN (RUNS TEST)",
                  f"Sebaran {len(kept)} subgrup terhadap garis median ({fmt_dec(rt['median'], 4)}) dengan {rt['V']} run teramati "
                  f"(harapan {fmt_dec(rt['mu'], 2)} run).<br>"
                  "<span style='color:#7A5F2E;font-weight:600'>● Emas</span>: proporsi cacat di atas median · "
                  "<span style='color:#142036;font-weight:600'>● Navy</span>: proporsi cacat di bawah atau sama dengan median.",
                  height=H_STD, right=140)
            fig.update_yaxes(tickformat=".0%", title="PROPORSI CACAT")
            fig.update_xaxes(title="SUBGRUP")
            show(fig)
            banding_txt = "lebih besar" if acak else "lebih kecil"
            keputusan_txt = "H₀ tidak ditolak" if acak else "H₀ ditolak"
            acak_txt = "secara acak" if acak else "tidak secara acak"
            note(f"Berdasarkan hasil Runs Test, diperoleh p-value sebesar {fmt_dec(rt['p'], 3)} yang {banding_txt} "
                 f"dari taraf signifikansi {fmt_dec(alpha_rt, 2)}. Dengan demikian, {keputusan_txt}, sehingga data proporsi cacat "
                 f"pada {len(kept)} subgrup tersusun {acak_txt}.")

    with tabs[2]:
        if cap is None:
            st.warning("Kapabilitas tidak dapat dihitung.")
        else:
            idx = cap["index"]
            m = st.columns(3)
            m[0].metric("PROPORSI CACAT RATA-RATA (p̄)", fmt_dec(cap["pbar"], 4))
            m[1].metric("Zp̄", fmt_dec(cap["z"], 3))
            m[2].metric("INDEKS KAPABILITAS PROSES", fmt_dec(idx, 3))
            xmax = max(1.6, idx * 1.25)
            fig = go.Figure(go.Bar(x=[idx], y=["Indeks"], orientation="h", width=0.45, hoverinfo="skip",
                                   marker_color=GOLD, text=[fmt_dec(idx, 3)],
                                   textposition="outside", textfont=dict(color=GOLD_DEEP, size=16)))
            for xv, lab in [(1.0, "BATAS MINIMUM (1,00)"), (1.33, "STANDAR INDUSTRI (1,33)")]:
                fig.add_vline(x=xv, line=dict(color=GRAY, dash="dot"))
                fig.add_annotation(x=xv, y=1, yref="paper", text=lab, showarrow=False, yanchor="bottom",
                                   font=dict(color=GRAY_DARK, size=12))
            style(fig, "HASIL ANALISIS KAPABILITAS PROSES",
                  f"Perbandingan indeks kapabilitas proses ({fmt_dec(idx, 3)}) berdasarkan p̄ = {fmt_dec(cap['pbar'], 4)} "
                  f"terhadap batas minimum 1,00 dan standar industri 1,33.",
                  height=H_COMPACT, right=40)
            fig.update_xaxes(range=[0, xmax], showline=False, showticklabels=False, ticks="")
            fig.update_yaxes(showticklabels=False)
            show(fig)
            status_cap = ("belum kapabel (< 1,00)" if idx < 1 else
                          "cukup kapabel (1,00 – 1,32)" if idx < 1.33 else "sudah kapabel (≥ 1,33)")
            note(f"Nilai indeks kapabilitas proses sebesar {fmt_dec(idx, 3)} menunjukkan bahwa proses produksi {status_cap} "
                 "dalam memenuhi batas spesifikasi kualitas perusahaan.")

    with tabs[3]:
        ss = six_sigma(data)
        if ss is None:
            st.warning("Level sigma tidak dapat dihitung.")
        else:
            s = ss["sigma"]
            m = st.columns(4)
            m[0].metric("DPU", fmt_dec(ss["dpu"], 4))
            m[1].metric("DPO", fmt_dec(ss["dpo"], 5))
            m[2].metric("DPMO", fmt_dec(ss["dpmo"], 2))
            m[3].metric("LEVEL SIGMA", fmt_dec(s, 3))
            fig = go.Figure()
            bands = [(1, 2, "Sangat tidak<br>kompetitif"), (2, 4, "Rata-rata industri<br>Indonesia"),
                     (4, 6, "Rata-rata industri<br>USA"), (6, 6.6, "Kelas<br>dunia")]
            shades = [CARD_2, "#E9E3D5", CARD_2, "#E9E3D5"]
            for (a, b, lab), sh in zip(bands, shades):
                fig.add_shape(type="rect", x0=a, x1=b, y0=0, y1=1, fillcolor=sh, line_width=0, layer="below")
                fig.add_annotation(x=(a + b) / 2, y=0.18, text=lab, showarrow=False, font=dict(color=GRAY_DARK, size=12))
            fig.add_trace(go.Scatter(x=[s], y=[0.62], mode="markers+text", marker=dict(size=18, color=NAVY,
                                     symbol="circle", line=dict(color=GOLD, width=2)), text=[f"{fmt_dec(s, 2)}σ"],
                                     textposition="top center", textfont=dict(color=NAVY, size=16), hoverinfo="skip"))
            style(fig, "HASIL ANALISIS LEVEL SIGMA",
                  "Analisis tingkat kualitas proses berdasarkan jumlah produk cacat, unit yang diperiksa, "
                  "nilai DPMO, dan level sigma.",
                  height=H_COMPACT, right=30)
            fig.update_xaxes(range=[1, 6.6], tickvals=[1, 2, 3, 4, 5, 6], ticktext=[f"{i}σ" for i in range(1, 7)])
            fig.update_yaxes(range=[0, 1], showticklabels=False)
            show(fig)
            note(f"Berdasarkan {fmt_int(tot_d)} produk cacat dari {fmt_int(tot_n)} unit yang diperiksa, diperoleh nilai "
                 f"DPU sebesar {fmt_dec(ss['dpu'], 4)}, DPO sebesar {fmt_dec(ss['dpo'], 5)}, dan DPMO sebesar "
                 f"{fmt_dec(ss['dpmo'], 2)}. Hasil tersebut menempatkan kinerja proses pada level sigma {fmt_dec(s, 3)}σ "
                 f"yang termasuk dalam kategori {lower_first(sigma_category(s))}.")

    with tabs[4]:
        vital = par[par["Prioritas"]]
        fig = go.Figure()
        fig.add_trace(go.Bar(x=par["Jenis cacat"], y=par["Frekuensi"], hoverinfo="skip",
                             marker_color=GRAY_LIGHT,
                             text=[fmt_int(f) for f in par["Frekuensi"]], textposition="outside", cliponaxis=False,
                             textfont=dict(color=GRAY_DARK)))
        fig.add_trace(go.Scatter(x=par["Jenis cacat"], y=par["Kumulatif"], yaxis="y2", mode="lines+markers",
                                 line=dict(color=NAVY, width=2), marker=dict(size=7, color=NAVY, symbol="circle"),
                                 hoverinfo="skip", cliponaxis=False))
        for _x, _c in zip(par["Jenis cacat"], par["Kumulatif"]):
            fig.add_annotation(x=_x, y=_c, yref="y2", text=fmt_pct(_c), showarrow=False, yshift=-17, bgcolor=CARD,
                               borderpad=2, font=dict(color=GRAY_DARK, size=12))
        fig.add_trace(go.Scatter(x=par["Jenis cacat"], y=[0.8] * len(par), yaxis="y2", mode="lines+text",
                                 line=dict(color=GRAY, width=1.5, dash="dash"), hoverinfo="skip",
                                 text=[""] * (len(par) - 1) + ["Batas 80%"], textposition="top left",
                                 textfont=dict(color=GRAY_DARK, size=12)))
        style(fig, "DIAGRAM PARETO",
              "Distribusi frekuensi dan persentase kumulatif setiap jenis cacat untuk mengidentifikasi "
              "karakteristik cacat yang menjadi prioritas perbaikan.", height=H_STD, right=60)
        fig.update_layout(yaxis=dict(title="Frekuensi", rangemode="tozero", showgrid=False),
                          yaxis2=dict(title="Persentase kumulatif", overlaying="y", side="right", range=[0, 1.08],
                                      tickformat=".0%", tickvals=[0, .2, .4, .6, .8, 1], showgrid=False,
                                      showline=False, zeroline=False, title_font=dict(color=GRAY_DARK)))
        fig.update_xaxes(tickfont=dict(color=INK))
        show(fig)
        tb = par[["Jenis cacat", "Frekuensi"]].copy()
        tb["Persentase (%)"] = (par["Persentase"] * 100).round(2)
        tb["Kumulatif (%)"] = (par["Kumulatif"] * 100).round(2)
        with panel("TABEL HASIL ANALISIS PARETO",
                   "Jumlah dan persentase setiap jenis cacat beserta persentase kumulatifnya."):
            table(tb, decimals={"Persentase (%)": 2, "Kumulatif (%)": 2})
        tot_par = int(par["Frekuensi"].sum())
        if tot_par == 0 or vital.empty:
            note("Tidak ditemukan produk cacat pada periode pengamatan terpilih.")
        else:
            jml_vital = terbilang_id(len(vital))
            pct_vital = fmt_pct(vital["Persentase"].sum(), 2)
            note(f"Berdasarkan prinsip Pareto 80:20, {jml_vital} jenis cacat utama menjadi prioritas perbaikan "
                 f"karena secara kumulatif menyumbang {pct_vital} dari total produk cacat.")

    with tabs[5]:
        _fish_src = fish_clean(pd.DataFrame(_sv["fish"], columns=FISH_COLS, dtype="object"))             if "fish" in _sv else fish_default()
        show(fig_fishbone_tpl(_fish_src, _sv.get("effect") or DEFAULT_EFFECT), key="fishbone_analyze")
        _fg = fish_groups(_fish_src)
        _aktif_kat = [(FISH_ID[k_], v_) for k_, v_ in _fg.items() if v_]
        if not _aktif_kat:
            note("Belum terdapat faktor penyebab yang teridentifikasi pada diagram sebab-akibat.")
        else:
            note(f"Diagram sebab-akibat mengidentifikasi faktor penyebab cacat berdasarkan "
                 f"{terbilang_id(len(_aktif_kat))} kategori penyebab.")

        st.markdown("#### Isi dan Ubah Diagram Fishbone")
        ui_fish()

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
            t_ += "Peta P kedua dibuat dengan mengeluarkan subgrup di luar batas secara berulang."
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
    pts.append(f"Diagram Pareto menunjukkan {join_id([v.lower() for v in vital['Jenis cacat']])} menyumbang "
               f"<b>{fmt_pct(vital['Persentase'].sum(), 2)}</b> dari seluruh cacat, sehingga menjadi prioritas perbaikan.")
    _fish_c = fish_clean(pd.DataFrame(_sv["fish"], columns=FISH_COLS, dtype="object"))         if "fish" in _sv else fish_default()
    _fg_c = fish_groups(_fish_c)
    _aktif_c = [f"{FISH_ID[k_]} ({len(v_)} penyebab)" for k_, v_ in _fg_c.items() if v_]
    if _aktif_c:
        pts.append(f"Diagram sebab-akibat memetakan {len(_fish_c)} faktor penyebab pada {len(_aktif_c)} kategori aktif, "
                   f"meliputi {join_id(_aktif_c)}.")
    conclusion("Analyze", pts)

# ============================================================
# IMPROVE
# ============================================================
elif page == "Improve":
    page_header("Improve", "ANALISIS FMEA (FAILURE MODE AND EFFECTS ANALYSIS)")
    active_fmea_src_label = (
        f"{fmea_source} ({uploaded_filename})" if fmea_source == "Data Hasil Unggahan" and uploaded_filename
        else fmea_source
    )
    if fm is None or fm.empty:
        st.info("Belum terdapat data FMEA yang lengkap (nilai S, O, dan D berskala 1–10). "
                "Tambahkan mode kegagalan melalui formulir di bawah atau unggah file Excel melalui menu Sumber Data.")
    else:
        if fmea_source == "Data Contoh" and not using_embedded:
            note("Data FMEA menampilkan data contoh karena sheet FMEA pada file unggahan belum terisi.")
        top_mode_row = fm.iloc[0]
        top_mode_name = (top_mode_row["Potensi kegagalan"] or top_mode_row["Penyebab kegagalan"] or "Mode kegagalan utama").rstrip(".")
        top_rpn_val = int(round(top_mode_row["RPN"]))
        top_usulan = (top_mode_row["Usulan perbaikan"] or "Melakukan tindakan pengendalian dan evaluasi berkala").rstrip(".")

        show(fig_hbar(
            fm["Potensi kegagalan"].str.rstrip("."),
            fm["RPN"],
            [i == 0 for i in range(len(fm))],
            "PERINGKAT PRIORITAS RISIKO BERDASARKAN RPN",
            "Visualisasi nilai Risk Priority Number (RPN) untuk menentukan prioritas penanganan setiap mode kegagalan.",
            text=[f"{fmt_int(r)}  (S{int(s)} × O{int(o)} × D{int(d)})"
                  for r, s, o, d in zip(fm["RPN"], fm["S"], fm["O"], fm["D"])]
        ))
        note(f"Sumber data FMEA aktif: <b>{active_fmea_src_label}</b> ({len(fm)} mode kegagalan terurut dari RPN tertinggi ke terendah). "
             f"Mode kegagalan dengan nilai RPN tertinggi adalah <b>{lower_first(top_mode_name)}</b> "
             f"dengan RPN sebesar <b>{fmt_int(top_rpn_val)}</b> (S = {int(top_mode_row['S'])}, O = {int(top_mode_row['O'])}, D = {int(top_mode_row['D'])}), "
             f"sehingga menjadi prioritas perbaikan utama.")

        st.markdown("#### Rincian Mode Kegagalan dan Usulan Perbaikan")
        for i, r in fm.iterrows():
            mode_lbl = (r["Potensi kegagalan"] or r["Penyebab kegagalan"] or f"Mode Kegagalan {i + 1}").rstrip(".")
            with st.expander(f"{i + 1}. {mode_lbl} · RPN {fmt_int(r['RPN'])}", expanded=i < 3):
                st.markdown(
                    f"**Potensi Kegagalan:** {r['Potensi kegagalan'] or '—'}  \n"
                    f"**Penyebab Kegagalan:** {r['Penyebab kegagalan'] or '—'}  \n"
                    f"**Dampak Kegagalan:** {r['Dampak kegagalan'] or '—'}  \n"
                    f"**Skor Risiko:** Severity (S) = {int(r['S'])}, Occurrence (O) = {int(r['O'])}, "
                    f"Detection (D) = {int(r['D'])}, **RPN = {fmt_int(r['RPN'])}**  \n"
                    f"**Usulan Perbaikan:** {r['Usulan perbaikan'] or '—'}"
                )

        pts = [
            f"Berdasarkan analisis FMEA pada <b>{len(fm)} mode kegagalan</b> ({active_fmea_src_label}), "
            f"prioritas risiko tertinggi adalah <b>{lower_first(top_mode_name)}</b> dengan nilai "
            f"<b>RPN = {fmt_int(top_rpn_val)}</b> (S = {int(top_mode_row['S'])}, O = {int(top_mode_row['O'])}, D = {int(top_mode_row['D'])})."
        ]
        if len(fm) > 1:
            berikutnya = [
                f"{lower_first((r['Potensi kegagalan'] or r['Penyebab kegagalan']).rstrip('.'))} (RPN {fmt_int(r['RPN'])})"
                for _, r in fm.iloc[1:3].iterrows()
            ]
            pts.append("Prioritas penanganan berikutnya adalah " + join_id(berikutnya) + ".")
        pts.append(f"Usulan perbaikan yang menjadi prioritas utama untuk ditindaklanjuti adalah {lower_first(top_usulan)}.")
        conclusion("Improve", pts)

    st.markdown("#### Kelola Data FMEA")
    ui_fmea(show_rank=False, active_source_label=active_fmea_src_label)

# ============================================================
# DATA & TEMPLATE
# ============================================================
elif page == "Data dan Template":
    page_header("Data", "DATA DAN TEMPLATE")
    note("Unduh template, isi data pemeriksaan produksi, SIPOC, dan FMEA, kemudian unggah file untuk memperbarui analisis pada dashboard.")

    a, b = st.columns(2)
    with a:
        card(
            "Langkah 1 – Unduh Template",
            "Unduh Template",
            "Template berisi lembar petunjuk, SIPOC, data pemeriksaan harian, dan FMEA. Beberapa kolom perhitungan akan terisi secara otomatis."
        )
        st.download_button(
            "⬇ Unduh Template Kosong",
            template_blank(),
            file_name="Template_Data_SKT.xlsx",
            mime=XLSX_MIME,
            width="stretch"
        )
        st.download_button(
            "⬇ Unduh Template Contoh Data",
            template_example(),
            file_name="Template_Data_SKT_Contoh.xlsx",
            mime=XLSX_MIME,
            width="stretch"
        )
    with b:
        card(
            "Langkah 2 – Isi dan Unggah Data",
            "Isi dan Unggah Data",
            "Isi data pemeriksaan harian, SIPOC, dan FMEA sesuai petunjuk pada template. Setelah selesai, simpan dalam format Excel (.xlsx), lalu unggah melalui menu Sumber Data."
        )

    st.write("")
    jenis_sumber_aktif = (
        "Data Contoh" if using_embedded
        else f"Data Hasil Unggahan ({uploaded_filename})" if uploaded_filename
        else "Data Hasil Unggahan"
    )
    status_sipoc_aktif = (
        f"Tersedia ({sum(len(v) for v in sipoc.values())} butir · {sipoc_source})"
        if sipoc and any(sipoc.values()) else "Tidak Tersedia"
    )
    status_fmea_aktif = (
        f"Tersedia ({len(fmea)} mode kegagalan · {fmea_source})"
        if fmea is not None and not fmea.empty else "Tidak Tersedia"
    )

    with panel("SUMBER DATA YANG DIGUNAKAN",
               "Ringkasan sumber data aktif yang terhubung ke seluruh tahapan analisis dan FMEA pada dashboard."):
        info_sumber_df = pd.DataFrame([
            {"Parameter": "Jenis Sumber Data", "Keterangan": jenis_sumber_aktif},
            {"Parameter": "Jumlah Subgrup Pemeriksaan", "Keterangan": f"{fmt_int(len(data_all))} subgrup ({fmt_date(min_d)} – {fmt_date(max_d)})"},
            {"Parameter": "Status Ketersediaan Data SIPOC", "Keterangan": status_sipoc_aktif},
            {"Parameter": "Status Ketersediaan Data FMEA", "Keterangan": status_fmea_aktif},
        ])
        table(info_sumber_df)

    if notes:
        for msg in notes:
            st.warning(msg)

    cap = capability(kept) if len(kept) else None
    ss = six_sigma(data)
    if using_embedded and full_period:
        mine = {
            "p̄ peta kendali pertama": pbar1,
            "Subgrup di luar batas": len(ooc1),
            "p̄ peta kendali kedua": pbar2,
            "Statistik uji Z (runs test)": rt["z"] if rt else None,
            "p-value runs test": rt["p"] if rt else None,
            "Indeks kapabilitas": cap["index"] if cap else None,
            "DPMO": ss["dpmo"],
            "Level sigma": ss["sigma"],
        }
        rows = []
        for k_, ref in NASKAH.items():
            v = mine[k_]
            nd = 0 if k_ == "Subgrup di luar batas" else 3 if k_ == "DPMO" else 4
            ok = v is not None and abs(v - ref) <= (0.5 if k_ == "DPMO" else 0.0006 if isinstance(ref, float) else 0)
            rows.append({
                "Indikator": k_,
                "Hasil Dashboard": fmt_dec(v, nd),
                "Data Referensi": fmt_dec(ref, nd),
                "Status": "Sesuai" if ok else "Tidak Sesuai"
            })
        n_sesuai = sum(1 for r_ in rows if r_["Status"] == "Sesuai")
        n_tidak_sesuai = len(rows) - n_sesuai
        _pv = panel(
            "VERIFIKASI HASIL PERHITUNGAN",
            f"Membandingkan hasil perhitungan dashboard dengan data referensi untuk memastikan kesesuaian hasil analisis "
            f"({n_sesuai} indikator sesuai, {n_tidak_sesuai} indikator tidak sesuai dari total {len(rows)} indikator)."
        )
        with _pv:
            table(pd.DataFrame(rows))
        note(f"Hasil verifikasi otomatis pada {len(data_all)} subgrup pemeriksaan ({fmt_date(min_d)} – {fmt_date(max_d)}): "
             f"<b>{n_sesuai} indikator sesuai</b> dan <b>{n_tidak_sesuai} indikator tidak sesuai</b> terhadap data referensi.")
    else:
        _ringkas_rows = [
            {"Indikator": "Periode pengamatan aktif", "Nilai": f"{fmt_date(start)} – {fmt_date(end)} ({len(data)} subgrup)"},
            {"Indikator": "Total unit diperiksa / produk cacat", "Nilai": f"{fmt_int(tot_n)} unit / {fmt_int(tot_d)} cacat ({fmt_pct(pr_all, 2)})"},
            {"Indikator": "p̄ peta kendali P pertama", "Nilai": f"{fmt_dec(pbar1, 4)} ({len(ooc1)} subgrup di luar batas)"},
            {"Indikator": "p̄ peta kendali P kedua", "Nilai": fmt_dec(pbar2, 4) if pbar2 is not None else "—"},
            {"Indikator": "p-value uji keacakan (Runs Test)", "Nilai": fmt_dec(rt["p"], 3) if rt else "—"},
            {"Indikator": "Indeks kapabilitas proses", "Nilai": fmt_dec(cap["index"], 3) if cap else "—"},
            {"Indikator": "DPMO / Level sigma", "Nilai": f"{fmt_dec(ss['dpmo'], 2)} / {fmt_dec(ss['sigma'], 2)}σ" if ss else "—"},
        ]
        _pv_akt = panel(
            "VERIFIKASI HASIL PERHITUNGAN",
            f"Membandingkan hasil perhitungan dashboard dengan data referensi untuk memastikan kesesuaian hasil analisis. "
            f"Menampilkan ringkasan otomatis {len(_ringkas_rows)} indikator aktif pada {len(data)} subgrup terpilih ({jenis_sumber_aktif})."
        )
        with _pv_akt:
            table(pd.DataFrame(_ringkas_rows))

    with st.expander("Lihat Data Aktif"):
        t = data_all.copy()
        t[DATE] = t[DATE].dt.date
        t[[N, *DEFECTS]] = t[[N, *DEFECTS]].round().astype(int)
        table(t, height=420)
