import time
import warnings
import zipfile
import base64
import csv
import hashlib
import hmac
import io
import json
import os
import re
import secrets as pysecrets
import tempfile
import time
import warnings
from copy import copy as shallow_copy
from datetime import datetime, timedelta, timezone
from html import escape as html_escape

import pandas as pd
import requests
import streamlit as st
from urllib.parse import urlparse
import streamlit.components.v1 as components

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import (
    Font,
    PatternFill,
    Border,
    Side,
    Alignment,
)
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ============================================================
# STREAMLIT CONFIG
# ============================================================

st.set_page_config(
    page_title="Laporan Analisa Stock Opname",
    page_icon="📦",
    layout="wide",
)


# Ukuran font dibuat lebih kecil supaya halaman lebih ringkas:
# - judul section (## KPI, ## Rekapitulasi Kategori, dst)
# - angka & label KPI (st.metric)
# Isi tabel (st.dataframe) digambar di kanvas oleh Streamlit,
# jadi ukuran hurufnya tidak bisa diubah lewat CSS.
st.markdown(
    """
    <style>
    /* ========================================================
       STOCK OPNAME PRO - MOBILE FIRST UI
       ======================================================== */
    /* komponen 0px penyimpan sesi login: jangan ikut menambah jarak */
    div[data-testid="stElementContainer"]:has(iframe[height="0"]),
    div[data-testid="stElementContainer"]:has(iframe[title*="aksa_auth_storage"]),
    .element-container:has(iframe[height="0"]),
    .element-container:has(iframe[title*="aksa_auth_storage"]) {
        position: absolute !important;
        width: 0 !important;
        height: 0 !important;
        overflow: hidden !important;
        opacity: 0 !important;
        pointer-events: none !important;
    }

    :root {
        --so-navy: #1F497D;
        --so-blue: #2F75B5;
        --so-soft: #F4F7FB;
        --so-border: #DCE5F0;
    }

    section.main h1 {
        font-size: 1.55rem !important;
        font-weight: 800 !important;
        letter-spacing: -0.02em;
        margin-bottom: 0.25rem !important;
    }
    section.main h2,
    [data-testid="stMain"] h2 {
        font-size: 1.08rem !important;
        font-weight: 750 !important;
        padding: 0.55rem 0 0.3rem 0 !important;
    }
    [data-testid="stMetric"] {
        background: linear-gradient(180deg, #FFFFFF 0%, #F7FAFE 100%);
        border: 1px solid var(--so-border);
        border-radius: 16px;
        padding: 0.75rem 0.9rem;
        box-shadow: 0 3px 12px rgba(31,73,125,0.07);
        min-height: 92px;
    }
    [data-testid="stMetricValue"],
    [data-testid="stMetricValue"] * {
        font-size: 1.28rem !important;
        line-height: 1.25 !important;
        font-weight: 800 !important;
    }
    [data-testid="stMetricLabel"],
    [data-testid="stMetricLabel"] * {
        font-size: 0.74rem !important;
        font-weight: 650 !important;
    }
    [data-testid="stFileUploader"] {
        border: 1px dashed #AFC4DA;
        border-radius: 16px;
        padding: 0.35rem;
        background: #F8FBFF;
    }
    div.stButton > button,
    div.stDownloadButton > button {
        min-height: 46px;
        border-radius: 12px;
        font-weight: 700;
    }
    [data-testid="stDataFrame"] {
        border-radius: 12px;
        overflow: hidden;
        border: 1px solid var(--so-border);
    }
    .so-hero {
        background: linear-gradient(135deg, #1F497D 0%, #2F75B5 100%);
        color: white;
        border-radius: 20px;
        padding: 1.05rem 1.1rem;
        margin-bottom: 1rem;
        box-shadow: 0 8px 24px rgba(31,73,125,0.20);
        position: sticky !important;
        top: 0 !important;
        z-index: 9999 !important;
    }
    /* Kotak login kecil & terpusat */
    .st-key-login_box {
        background: #FFFFFF;
        border: 1px solid var(--so-border);
        border-radius: 18px;
        padding: 1.4rem 1.35rem 1.1rem 1.35rem;
        box-shadow: 0 10px 28px rgba(31,73,125,0.14);
    }
    .st-key-login_box [data-testid="stForm"] {
        border: none;
        padding: 0;
    }
    .so-hero-title {
        font-size: 1.35rem;
        font-weight: 800;
        margin: 0;
    }
    .so-hero-sub {
        opacity: .88;
        font-size: .82rem;
        margin-top: .2rem;
    }
    @media (max-width: 768px) {
        section.main h1 { font-size: 1.3rem !important; }
        section.main h2 { font-size: 1rem !important; }
        [data-testid="stMetric"] { min-height: 82px; padding: .65rem .75rem; }
        [data-testid="stMetricValue"], [data-testid="stMetricValue"] * { font-size: 1.05rem !important; }
        [data-testid="stMetricLabel"], [data-testid="stMetricLabel"] * { font-size: .68rem !important; }
        .block-container { padding-left: .7rem !important; padding-right: .7rem !important; }
    }

    /* ========================================================
       HALAMAN LOGIN - kartu putih minimalis (ala referensi)
       ======================================================== */
    .login-brand-row {
        display: flex;
        align-items: center;
        gap: .55rem;
        font-size: 1.3rem;
        font-weight: 800;
        color: #12141A;
        margin: .25rem 0 2.2rem 0.05rem;
    }
    .login-eyebrow {
        color: #8A94A6;
        font-size: .95rem;
        margin: 0 0 .15rem 0;
    }
    .login-title {
        font-size: 1.9rem;
        font-weight: 800;
        color: #12141A;
        margin: 0 0 1.5rem 0;
        letter-spacing: -0.01em;
    }
    .st-key-login_box input[type="text"],
    .st-key-login_box input[type="password"] {
        border-radius: 10px !important;
        border: 1px solid #E3E8EF !important;
        padding: 0.7rem 0.9rem !important;
        background: #FFFFFF !important;
    }
    .st-key-login_box [data-testid="stTextInput"] {
        margin-bottom: .5rem;
    }
    .st-key-login_box div.stButton > button[kind="primary"],
    .st-key-login_box div.stFormSubmitButton > button[kind="primary"] {
        background: #3B82F6 !important;
        border-radius: 10px !important;
        min-height: 48px !important;
        font-weight: 700 !important;
        font-size: 1rem !important;
        border: none !important;
        margin-top: .3rem;
    }
    .st-key-login_box div.stButton > button[kind="primary"]:hover,
    .st-key-login_box div.stFormSubmitButton > button[kind="primary"]:hover {
        background: #2563EB !important;
    }
    .st-key-login_box .link-btn button {
        background: transparent !important;
        border: none !important;
        color: #3B82F6 !important;
        text-decoration: underline;
        font-weight: 600 !important;
        font-size: .88rem !important;
        padding: 0 !important;
        min-height: unset !important;
        box-shadow: none !important;
    }
    .st-key-login_box .link-btn-right button {
        float: right;
    }
    .login-footer-text {
        text-align: center;
        color: #6B7280;
        font-size: .9rem;
        margin-top: 1.1rem;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


def _render_app_header():
    """Header biru 'Stock Opname Pro' -- dipakai di halaman
    utama setelah login, maupun di atas kartu halaman login."""

    st.markdown(
        """
        <div class="so-hero">
          <div class="so-hero-title">📦 Stock Opname Pro</div>
          <div class="so-hero-sub">Analisa • Rekap • Deduct • Laporan</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


# ============================================================
# CONSTANTS
# ============================================================

NAVY = "1F497D"
YELLOW = "FFFF00"
WHITE = "FFFFFF"
BLACK = "000000"
RED = "FF0000"

# Format label kolon otomatis (mis. "Shopbag" -> tampil
# "Shopbag                    :"). Titik dua selalu rata ke
# sisi kanan sel, tidak perlu diketik manual di teks.
COLON_LABEL_FORMAT = '@* ":"'
LIGHT_BLUE = "D9EAF7"
LIGHT_GREEN = "E2F0D9"
LIGHT_GRAY = "F2F2F2"

THIN_GRAY = Side(
    style="thin",
    color="B7B7B7",
)

DOUBLE_BLACK = Side(
    style="double",
    color=BLACK,
)

SHOPBAG_KEYWORDS = [
    "Shopping Bag",
    "Laundry",
    "Paper Bag",
    "Bag",
    "LB",
    "PBB",
    "SB",
]

CATEGORIES = [
    "KLOP",
    "SHOPBAG",
    "TERTUKAR",
    "MINUS",
    "PLUS",
]

# Format khusus brand GAUDI (semua jenis laporan: SO Mandiri
# dan SO IC): ada tambahan kategori UNIFORM (item yang
# Golongan / Artikel-nya memuat kata "UNF", mis.
# 2F20-UNF2-001), tepat setelah KLOP.
#
# UNIFORM TIDAK ikut perhitungan deduct. Deduct hanya dihitung
# dari SHOPBAG + MINUS + PLUS (lihat bagian NOTE di Excel,
# Berita Acara, dan email Final), jadi memindahkan item UNF ke
# kategori sendiri otomatis mengeluarkannya dari deduct.
CATEGORIES_GAUDI = [
    "KLOP",
    "UNIFORM",
    "SHOPBAG",
    "TERTUKAR",
    "MINUS",
    "PLUS",
]

# "UNF" sebagai kata/kode, bukan potongan di tengah kata lain
# (mis. tidak ikut tertangkap di "SUNFLOWER"): tidak boleh
# didahului huruf.
UNIFORM_PATTERN = re.compile(r"(?<![A-Za-z])UNF", re.IGNORECASE)

# ============================================================
# MASTER LOKASI
# ============================================================
# Sumber: MASTER_LOKASI.xlsx (Hardware) dan MASTER_LOKASI_GAUDI.xlsx
# (Gaudi), kolom Location Kode -> Initial.
# Dipakai untuk otomatis menampilkan kode Initial di
# belakang Lokasi / Loc, mis. "HWR0019 ( HGS )".
# Kalau ada lokasi baru / berubah, tinggal update dict ini.
LOCATION_INITIALS = {
    "HWR0001": "HSM",
    "HWR0002": "HPI",
    "HWR0003": "HSS",
    "HWR0004": "HKC",
    "HWR0005": "HMB",
    "HWR0006": "HPB",
    "HWR0007": "HCC",
    "HWR0008": "HBB",
    "HWR0009": "HBG",
    "HWR0010": "HCP",
    "HWR0011": "HPM",
    "HWR0012": "HJB",
    "HWR0013": "HCS",
    "HWR0014": "HPS",
    "HWR0015": "HSQ",
    "HWR0016": "HAY",
    "HWR0017": "HMD",
    "HWR0018": "HTS",
    "HWR0019": "HGS",
    "HWR0020": "HDS",
    "HWR0021": "HOM",
    "HWR0022": "HSC",
    "HWR0023": "HPV",
    "HWR0024": "HOS",
    "HWR0025": "HWR0025",
    "HWR0026": "HWRZ001",
    "HWR0027": "HMO",
    "HWR0028": "HMS",
    "HWR0029": "HPK",
    "HWR0030": "HLJ",
    "HWR0031": "HRJ",
    "HWR0032": "HTM",
    "HWR0033": "HJS",
    "HWR0034": "HMC",
    "HWR0035": "HKT",
    "HWR0036": "HKR",
    "HWR0037": "HSP",
    "HWR0038": "HTH",
    "HWR0039": "HIP",
    "HWR0040": "HNP",
    "HWR0041": "HBJ",
    "HWR0042": "HSK",
    "HWR0043": "HPW",
    "HWR0044": "HRX",
    "HWR0045": "HRS",
    "HWR0046": "HJC",
    "HWR0047": "HPO",
    "HWR0048": "HQC",
    "HWR0049": "HBM",
    "HWR0050": "HAP",
    "HWR0051": "HHH",
    "HWR0052": "HSB",
    "HWR0053": "HMT",
    "HWR0054": "HSO",
    "HWR0055": "HAM",
    "HWR0056": "HPN",
    "HWR0057": "HSR",
    "HWR0058": "HJT",
    "HWR0059": "HTR",
    "HWR0060": "HKD",
    "HWR0061": "HCM",
    "HWR0062": "HBP",
    "HWR0063": "HMBP",
    "HWR0064": "HTB",
    "HWR0065": "HCT",
    "HWR0066": "HPL",
    "HWR0067": "HMF",
    "HWR0068": "HMM",
    "HWR0069": "HGI",
    "HWRA001": "ADG",
    "HWRA002": "AML",
    "HWRA003": "ASM",
    "HWRA004": "WAR",
    "HWRA005": "ABH",
    "HWRA027": "ATB",
    "HWRB001": "HWRB001",
    "HWRB005": "HWRB005",
    "HWRB006": "HWBPB",
    "HWRB008": "HWBBB",
    "HWRB014": "HWBPS",
    "HWRB015": "HWBSQ",
    "HWRB023": "HWBPV",
    "HWRB024": "HWRB",
    "HWRB025": "HWRB HOM",
    "HWRB026": "HWRB026",
    "HWRB027": "HWRB027",
    "HWRB028": "ZBB",
    "HWRB029": "HWRB029",
    "HWRB030": "HWRB030",
    "HWRB031": "HWRB031",
    "HWRB032": "HWRB032",
    "HWRB033": "HWRB033",
    "HWRB034": "HWRB034",
    "HWRB035": "HARDWARE BAZAR SIDOARJO",
    "HWRB036": "HWRB036",
    "HWRB037": "HWRB037",
    "HWRB038": "HWRB038",
    "HWRB039": "HWRB039",
    "HWRB040": "HWRB040",
    "HWRB041": "HWRB041",
    "HWRB042": "HWRB042",
    "HWRB043": "HWRB043",
    "HWRB044": "BAZAR HMS",
    "HWRB045": "HWRB045",
    "HWRB046": "HWRB046",
    "HWRB047": "HWRB047",
    "HWRB048": "HWRB048",
    "HWRB049": "HJF",
    "HWRB050": "HPF",
    "HWRB051": "HLKC",
    "HWRB052": "HLCT",
    "HWRB053": "HLSY",
    "HWRC001": "LMP",
    "HWRC002": "BJM",
    "HWRC003": "BJQ",
    "HWRC004": "LPA",
    "HWRC005": "CVO",
    "HWRC006": "LMK",
    "HWRC007": "HWRC007",
    "HWRC008": "HWRC008",
    "HWRC009": "BDM",
    "HWRC010": "HBL",
    "HWRC011": "HGU",
    "HWRC012": "HWRC012",
    "HWRC013": "HWRC013",
    "HWRC020": "HWBJQ",
    "HWRN001": "HWRN001",
    "HWRN002": "HWRN02",
    "HWRN003": "HWRO03",
    "HWRN004": "HWRN004",
    "HWRN005": "HWRN005",
    "HWRN006": "HWRN006",
    "HWRN007": "HWRN007",
    "HWRN008": "HWRN008",
    "HWRN009": "HWRN009",
    "HWRN010": "HWRN010",
    "HWRN011": "HWRN011",
    "HWRN012": "HWRN012",
    "HWRN013": "HWRN013",
    "HWRN014": "HWRWHJATIM",
    "QC3": "QC3",
    "RJ3": "RJ3",
    "WH03": "WH03",
    # --- GAUDI (MASTER_LOKASI_GAUDI.xlsx) ---
    "B03": "BKG",
    "B05": "B05",
    "B06": "BGI",
    "B09": "B09",
    "B11": "BPR",
    "B13": "B13",
    "B15": "BRI",
    "B16": "B16",
    "B17": "B17",
    "B18": "B18",
    "B22": "BTH",
    "B23": "B23",
    "B24": "B24",
    "B26": "BAM",
    "B27": "B27",
    "B30": "BSS",
    "B32": "B32",
    "B33": "B33",
    "B35": "B35",
    "B36": "B36",
    "B37": "B37",
    "B38": "B38",
    "B39": "B39",
    "B40": "B40",
    "B41": "B41",
    "B42": "B42",
    "B43": "B43",
    "B44": "B44",
    "G01": "GDP",
    "G02": "GTA",
    "G03": "GKG",
    "G04": "GSP",
    "G05": "GPI",
    "G06": "GGI",
    "G07": "GTS",
    "G08": "GIB",
    "G09": "GLK",
    "G10": "GMM",
    "G11": "GPR",
    "G12": "GGC",
    "G13": "GPS",
    "G14": "GEP",
    "G15": "GRI",
    "G16": "GTM",
    "G17": "GPM",
    "G18": "GMC",
    "G19": "GGS",
    "G20": "GEX",
    "G21": "GFX",
    "G22": "GTH",
    "G24": "GMT",
    "G25": "GBW",
    "G26": "GAM",
    "G27": "GBG",
    "G28": "GEB",
    "G29": "GOS",
    "G30": "GSS",
    "G31": "GCM",
    "G32": "GCP",
    "G33": "GCS",
    "G34": "GIP",
    "G35": "GBK",
    "G36": "GDS",
    "G37": "GMG",
    "G38": "GOM",
    "G39": "GBX",
    "G40": "GSB",
    "G41": "G41",
    "G42": "G42",
    "G43": "GMA",
    "G44": "GBB",
    "G45": "GCL",
    "G46": "GNP",
    "G47": "GPL",
    "G48": "GMJ",
    "G49": "GGM",
    "G50": "GHJ",
    "G51": "GPB",
    "G52": "GTC",
    "G53": "GTB",
    "G54": "GSL",
    "G55": "GSM",
    "G56": "GDM",
    "G57": "GAP",
    "G58": "GAT",
    "G59": "GMS",
    "G60": "GLS",
    "G61": "GBS",
    "G62": "GPA",
    "G63": "GPY",
    "G64": "GBJ",
    "G65": "G65",
    "G66": "GCB",
    "GC08": "GC08",
    "GC09": "GC09",
    "GC10": "GC10",
    "GC11": "GC11",
    "GC12": "GC12",
    "GC13": "GC13",
    "GC14": "GC14",
    "GC15": "GC15",
    "GC16": "GC16",
    "GC17": "GC17",
    "GC18": "GC18",
    "GC20": "GC20",
    "GC21": "GC21",
    "GC22": "GC22",
    "GC23": "GC23",
    "GC24": "GC24",
    "GC25": "GC25",
    "GC27": "GC27",
    "GC28": "GC28",
    "GC29": "GC29",
    "GC30": "GC30",
    "GC31": "GC31",
    "GC32": "GC32",
    "GC41": "GBO",
    "GT01": "GT01",
    "H01": "HKG",
    "H02": "H02",
    "H03": "H03",
    "H29": "HOS",
    "HB11": "HB11",
    "HB12": "HB12",
    "HB24": "HMT",
    "HC01": "HC01",
    "HC02": "HC02",
    "HC03": "HRPC",
    "HC04": "HRMP",
    "HC05": "HC05",
    "HC06": "HC06",
    "HC07": "HC07",
    "HC08": "HRCS",
    "HC09": "HC09",
    "HC10": "HC10",
    "HC11": "HC11",
    "HC12": "HC12",
    "HC13": "HC13",
    "HC15": "HC15",
    "HN01": "HN01",
    "HN02": "HN02",
    "HN03": "HN03",
    "HN04": "HN04",
    "HN29": "HN29",
    "HN80": "HN80",
    "HO01": "HO MARKETING",
    "HO02": "HPO",
    "M07": "M07",
    "M08": "M08",
    "M09": "M09",
    "MP01": "TOPED",
    "MP02": "BLK",
    "MP03": "LINE",
    "MP04": "SPE",
    "MP05": "ZLR",
    "MP06": "BLI",
    "MP07": "SBL",
    "MP08": "ALL",
    "N01": "N01",
    "N02": "N02",
    "N03": "N03",
    "N04": "BMJ",
    "N05": "N05",
    "N06": "N06",
    "N07": "N07",
    "N08": "N08",
    "N09": "BBS",
    "N10": "BMF",
    "N11": "N11",
    "N12": "N12",
    "N13": "N13",
    "N14": "N14",
    "N15": "N15",
    "N16": "N16",
    "N17": "N17",
    "N18": "N18",
    "N19": "N19",
    "N20": "N20",
    "N21": "N21",
    "N22": "N22",
    "N23": "N23",
    "N34": "N34",
    "N37": "N37",
    "N38": "N38",
    "N39": "N41",
    "N45": "N45",
    "N46": "N46",
    "N47": "N47",
    "N48": "N48",
    "N67": "N67",
    "N80": "HO GAUDI BOD",
    "N90": "N90",
    "N99": "N99",
    "RJ1": "RJ1",
    "WH01": "WH01",
}


# ============================================================
# LOGO HEADER (BERITA ACARA)
# ============================================================
# Logo HARDWARE untuk letterhead Berita Acara, disimpan
# sebagai base64 supaya file .py ini tetap satu file
# (tidak butuh file gambar terpisah saat deploy).
HARDWARE_LOGO_B64 = "iVBORw0KGgoAAAANSUhEUgAAAWYAAABSCAYAAABnun4ZAAAgAElEQVR4Xu2dCbQcRRWGGwENSkRDiIJRAiogi0oAUaMiKosLCsiegDuGBAQ1iBsCCkFkERDUGBEVCAaBBMK+Ci6guBD2PWxqNCQQjILK4vmaVJ+2cu+t6pnpmek39Z3jkZ43edOvp+qvW3er5Z599tlns0QikUj0BctBEuZEIpHoH5IwJxKJRJ+RhDmRSCT6jCTMiUQi0WckYU4kEok+IwlzIpFI9BlJmBN9CRmcyy23XF/eW6cZpL81EUfLwnzPPfdku+yyS3Fdhl938MEHZzvuuGPxWivst99+2a9+9atlJii///Wvf332k5/8pHitHfh93Ov999//f5/F68cff3y2xRZbFK+1w3/+85/8c/785z8v8zeF4F5WWGGF7EUvelH2/Oc/P1tjjTWyMWPGZOuuu262ySabZOuss07x3qr85S9/ye+L+2uFYcOGZSuttFK2yiqrZK961auy173uddkb3/jG/Dvi9Vb4zne+k/3oRz9a5jnxHFZdddXsvPPOy59Fu1x//fXZPvvsI37ON77xjewDH/hA8Vqr3HzzzdlHPvKR4roMn/OpT30qmzRpUvGaxBe+8IXs8ssvX2Z8Tp48OfvkJz9ZvNYJfvzjH2cnnHDCMs8klhe+8IX5mHjpS1+avfzlL8/WW2+97A1veEM+Hl784hcX76vKhz/84ey+++5r+b6q8Mwzz2Sf+MQncg2y4H1XXnlldskll2S33nprtmDBgnzMr7nmmrluvP/9789e8YpXFO+PpWVhvuWWW7KNNtqouPY5+eSTg4MtxJZbbpn94he/KK7L8EXfeOONxXU7IMhrrbVWcV3moIMOyr75zW8W1+3w73//Oxeuv//978VrnQDB5nnstNNO2Uc/+tF8MlTB+vvbgYUDYRs/fnz25je/uXg9hpkzZ2a77bZbce3zhz/8IRs7dmxx3Srf/va3s8997nPFdZkDDjgg/3m7MBf23Xff4tpnxowZ2e67715c+/z3v//NnyULqM+2226bXXzxxcV1JzjiiCOyr371q8V1p1h99dWz97znPbngtWLsIHYPPvhgcV03jItjjz22uPbBODjkkEOyuXPnFq/5rLzyytnEiRNzQ7XKotSyMN92223ZBhtsUFz7/OAHP8gtgXZ43/vepw46Jvp1111XXLfD2Wefne28887FdZl3v/vd2RVXXFFctwPCjPWAENbFaqutln3pS1/KPvvZzxavhXjggQdyy5v7qwss8q9//evmmCnDM+JZaff0ve99Lx/w7bL33ntn06dPL67LvPe9780uuuii4rpV9tprr+y0004rrsuwqN55553Z2muvXbzmgyWGtYl15oM1dvfdd7e8M5H41re+lRskdbLddttlxxxzTKWdHjuxO+64o7iumy9+8YvZkUceWVyXYQdz9NFH5/+9/vrr5wvrW9/61mzUqFHZv/71r+yuu+7KzjnnnGz27Nn5ezBiZ82alb361a/Or0MkYc6ybP/9989OPPFE90z+jxEjRmT33ntv9pKXvKR4rVW6IcyObbbZJjvzzDPz7WSIbggzsMVlMuI6CIGtwGBGlCT23HPP7Kc//Wlx3SrveMc7sl/+8pfFdZnXvva1uQGCeLYKYspuhh2mBAvVTTfdlD3vec8rXvM59dRTs49//OPFtc/vfve7bLPNNiuu26Ubwgy4vjDgNJeoT7eFGQNn6tSpxec7EOyjjjoq/2/+H5HW+O1vf5sbqLizEOXf/OY3uXiHSMKcZdlb3vKW3Neoce2112Zvf/vbi+tW6aYww5ve9Kbc9xUS524Js0Mb8D64ZbQ4AhY+or388ssXr1Xln//8Z26xSS4CwJePhdaOm4dny2do/vsJEyao1rQDUUacNb773e9GLXaxdEuYHaeffnru7grRD8LMDp6dPH5u7nuPPfbIlixZki1evDg3JvgfPyP+4ebdY489lrtwcL996EMfKqxoi4EX5vnz52evec1r8kmqEVoVY+m2MAPBhwsuuGDpHch0W5iBbeCUKVOW3oEMLgZcDRIIMqLJd9cqWLG4CCxPHq4MXBqtwiTcYYcdimsfdmpWgIl74x41ixsQNUSiU3RbmNktYBiFrP5eCzO7HwLtxLbwwRMcBr6/U045JZ/fLjDJos6u9Yc//GEerJ43b17+PSLiBAvf9a535e/TGHhhvvDCC4ORd/xh559/fnHdKr0QZmDQWFvhXggzA5iMG/xyGn/605/yiaAJ589+9rNs1113La6rgs8vlDmE6+Xzn/98cV0VdgdW8JitLjsbDSY0vnbN4gYWp9tvv70tl0uZbgszbLzxxtkNN9xg7oA0YWYsaWOkHYjTHHfcccU1bohx48blcRzcm8OHD89fdzs7FmFcn9zLueeem2e2EBw89NBD8/cRTOa1mF3SwAsz0dLDDz+8eCASo0ePzgMspAC1Q0iYcZcgoNog4/WFCxfmg4JB/Mc//rH4mQUBIgY0EWKJkDCT6kXGhxR8YlL84x//yH8HrgX8tbGRcyyI3//+99mKK65YvFbmiSeeyP28pBdK+BOnKlg8X/va14prCf520sdaheDxVVddVVyXwddI2qmb4BJWYNqBmPHs+Q47gSXMiD9uKMRJGqdYv4wH3EP4VRGzRYsWFT+3ID3yYx/7WHHtYwkz2SlkgUljtFVY8AjsOQgEfvnLX87vkXt1OGEuPw/mEnpRFmFiAZtvvnnua+bvsBbSgRdma+KUQQRZ1dshJMxsibQgpMSvf/3r3M0yZ86c4jUNxEXLpQ0J8/e///3s05/+dHFtgUsIS5SUK2kS+YSs+TozcxA8hM9i0003zRfBVsDvyOR+5JFHitfKsJ1lW2thBabLEAglINoJLGFGbEj3tBaTMrgKES12DfhaLdgdsVBrIJLsDCQOPPDA/L7rhCAergl/F+VeZ6HHbfH000/nO2zyzi+99NJs6623zt/Hs3jlK1+ZCzJzzgoCDrQwM1BYvWJWdAoerFzUGELCzBdMlLoqiDORYguCDwwUiZAwY5VWSb8DrCYENyR8ZF7gstC2sKTYsR2UQBywOK0BbkERjJWDCkw0dkuhAKoEgm65KWKCoPhdLbFytDp2JCxhfsELXpCngpGPXwUEFZcguz0LxgLfi4RmMUNVo6YVnABTdMaC6SBtc9q0aXmQmEUL44TdIAHbcq49P0OYARcVRWIaAy3MbLtJl4qBYgfSz9qhLmEGkuGtYgjcGEwKScTqEGbH9ttvnyfiW/A9vO1tbyuuy5BDvtVWWxXXPvycXU9VqNDCTYJVG6LVYhayJajM02BnwfPRiAlMO9jNxbq2QtQhzEC+Nlax9fewEONelOi1MDu3J9/pSSedVNyXy5rh73rqqafymBV/K+O+XFjlaj8QZOai5RodaGFme4XVEkMnclrrFGaS2rlHLfULSJ0jUuxTpzCzK8EC4jM0LF/x3/72t3xXo01mXCb4/aqCC8QKPJY544wz8rSoquA60nKtidozeano03CpWTFQYIJgEg9pl7qEGdj9IL4abPvZ/kv0WpiZP2ToMM+w3F3uOT5nXIXsvNlZMQdxu/BzntXIkSPz91FFSCZSTKbUQAszDyi2souHjDC3E2CpU5iBQJZL4ZEgeCG5POoUZsDHSIBEA2sUq1SDgAmBE4lWq/Pwbcf2mCBV0hUUxEIgyCqQYatL2pVLr5JgwdEqzyTICiBPtl3qFGZEi10AgV0Jyq5ZsPgcn14LczkYXQ5UulgFuzAnwi7jx8URmFvksxMYj8kmGlhh5iFjif31r38tHkaI2ER4jbqFma0sW0UNxFEqVKhbmPm9PGstuwJrDz+u1uwF/2F561iG/gv826oNjVzqUgytiD/fMd+19kz9yL4E/SQoboqlUwGwOoUZrB44/H6sUWknYQX/uuFjBueewjIm+M5igTuNe2ahL7sn6IFC4JfiH+Y2BgoLMkZIaOc9sMLMwyHiXgUyE8hQaJW6hZmAG9aI1iSJCSFloNQtzMCzs/42y1fMALcWxFYyZrBkrr766uLagkUFQdDS+iRCaW6har1HH300758RymQog2sGsWiXuoU5tCiSYkc1rk8/CDPgQ6b+AV8xxhrzysL1SuHZ8f1YxpNjYIWZLIvPfOYzxYOIgdWOqLHV18CibmEG+jLQe0Fiww03zH/mb5+7IcyhbnFWUyK2tgRNSEOSqJLOB3wPbEkfeuih4jULJhT3wDY7llBhCZkW1gRl0QhVh/nQe4KgEpkk7VC3MIe67ZFqRgaHT69dGQ4MINwUrrkZux/ylYml8B1QDMTYIkbAAkQGBn1iWKxjq0gHVpgJ5lTNsmBQsm12KS9V6YYwk8GgdcNjMjGp+DvKdEOYWRAYuFJRApQrpHxoe8mCRi9eiaolyXyHWF9E0GMp56PGYFnktGVFQJmsGqTRfeUrXymuY+Ez3/nOdxbXrVC3MJOtYGWjkJJGa1CffhFmoJCF8UprgSeffDJ/DXcaWU+4ScmocTAWCPxpaYASAynMTHS+5FBOpQSlllbvA4tuCDPNxLlHCQQBy8/vC9sNYcbXhpWqbc1DbiKrGATRJsgWu5OhIOeDH/xgcR1DFXcOFhXuD4JBEiyel112WXEtwf3FFA75kM7ViqCXqVuYQ2mq5ARLPVL6SZgdaAiuNhZu3F2kX5JxQ3YMlbx0zpMyoUIMpDDHNK/RCDXPtuiGMFM6TR9YCQIWCDPltGW6Icz87UwstnUS+OG0TnJgNbRnIjAprJ7GZaqkSTqqlGbT/8I6GMDaHQCpj8QKqgSmHa0EKn3qFmbXc0JDc2v1ozCXYUEmrZPAHu4k32VYhYEU5phUKa0xCoUQWv/eEL0WZnpKM6l6Icy4DXAf4EaQCAkfDY+s1qtY0+wWYqCpOSlLVaCCD8GNIRS/CHWss4SdcUkQUmtqxFYaK07rixJD3cJMAEwrKAItMIoxRf8NiW5lZXSLgRRmgmz4sSTINWTQaKlMuAEoA/bFLYZuCLO15eeesZj98uJuWMwh91FImHGBYBGTrSBBiSylsiFYbMngCJVi+2AB8b3HHJiAz5vtrQTpVAibFacgYETmggSfz+7CKj+meEYT9hjqFuaQxawFc5mXWtZJEualNPVoKZz2OOG1lRdrii5VlnWmVdCF6IYwWyXQiAEWay+Cf+0KM1h5vaRXMeFD4PfF/8u2syoxpdmMLzJItJ4OZM2Q2WNtc/FL/vznPy+uy2A1nnXWWfn/a1Yzwm5Z7CHqFuZQxonWZS4JcwRNFWYi+wiENqiJhuPLxKrUqpOsen6LbggzlogmUFSiYSn6otAEixkQC0RDInYnQ0N2KUc2htChqRAaX6HCEhYwcso1XzwVY7hhrJxehJ30xFapW5hDeemUK1OV65OEOYKmCjOWiHXGmEuLovhEKxOOiapL1C3M/H5X9imhdZhrijCTbWL5ka0iFQeiKKVixRBTWRe6x1CbU+YVC6jWV9ideELeLD08JAgc8nuqFMSUqVuYXV9jDRZPyvB9kjBH0FRhZotHcEaCPES22i972ctydwbRYQmsMt4X25PWUbcwM2HYRmv5uQQ8pROhmyLMJO2z8Li8UR/6hHDkj0Vsf2OJmIyH8unJPuxU6I+BG0IjtHA4/zF+WClABnwOrrrYE8l96hZmy1XDHOT3Sy0xkzBH0FRhthri0PvW/YziE6ujmLaqW9QtzKHTlP0+so6mCDOBO3y0WnwgpmtX7MEIEuRh4z7QekeDVVgScxKO61QmUc64CLUUYAEOZR5p1CnMpAISxKVroARuHO2Q3STMETRRmBkMTC4t8FOO7DP48ONpZcD+KQYx1C3M1sAF7bTvpggzWMJFEyS+N62iDlHA4taaKRHYoykSfRAkEFSEWWqwAxQXEFjk+C+JkMWN+wJrWutIV3ZFhXKdQ75sizqFGfcLbhgNq++5Nb5TVsZSmijMof62DAjXzwF3AFtBBqEE2Q+09qtCncJsbW0BweFvkfJbmyTMPB8plcphNTTC0sbilvLTgWoz+olYGQ1WaXYosBgKGhM4ZHwQAJSgKKV8motrpiOh9UWJoS5hJuWR/iBaaT3w/TIPJJIwR9BEYaZUVTvKh0AJKU7l6jHOUNN6MGA18X4Gaix1CTNNX8hf1jIBQGv5CU0S5lBrU604AUId36guxJ2FAGhYOyV2W1bZtiXqQBqc1afXT9PkkADNp854xm1SpfGSow5hZjeBb9kKmrMj4Z61Zv9JmCMICTPbTe3wz1joMKX5DFs5iNPy/5HiRKl2ud+C1QUrJpDjExJmAo58ZiwPP/xwnrOKWISwMhaaJMyhLbxV2h06SADhxKLGJaK5sCwXgVVRSM9p0vmkoJbDaocppQOG8oEJsFGiX5WQMOMKiu1g5w4m5YAGbffpoMk/zf41LGFup1VCP1Jb5R/NVJgk2gB3WFstLFat/LmqMFMxhv9Pqxzjs/xjgLDOCLBoj0frgqUREmZaCbpjd8qfyTPiOWJ14L/EUmfbTLPxmDPrWDysdqVNEmawTp6RFliH1eCJ9/NciUFgsWl+6HKAuAzfD2luWm5xzGnblH1r75HGO42hWKS0MYBLRhN6C0uYscRprsQz8ucFz5D4zeOPP567K3ClEGjVim18eK/V29gSZlyQ7B78e7LgvSx0NPfqN2oRZoSEqCrNPEK/2v3cF2iuETLt30sD1SLU0UoqA6XAhIGvnaNnuQckQsJcF1rCvqNpwnzYYYepTYAQDsrOObG4TKgiDysZi5TttHXCBpYimRH03S3DvyVYrPmHQ7shdj8EJrWiJk1kCebSR0SCrCEW8KpYwuxgfmpzsxVw0eCqsdCEuZ17wedvnUHYK2oR5m5QVZhDg007Nt1yp1ipPRK9EGZpJ+DTNGEmMyHkq/V9yVjACB+uEIny6S5WrjMiwFjB5VEm5B/G/SGVGTsI4hHM09DcEoxpxraEdTK6RWiudBrqAdidYgRZaMLcDkmYO0xVYbb62xLIwP8lBfKshuUIMhZYaEA5ui3MpFfh38O/adE0YeboLIK02snZkr+RAzF5Hhr4dwn+Qaj7oFSazWe6f++DmFMKj6tDwzrxRApMO/h+rQNYQwFHiW4KM6LM87QWJUcdwkzcgR1YvzEQFnP5dFsJK+iAFaUFzUCapBrdFmYrQ6FM04QZLH+sdPad1bENyqXSVttNIJDln17NqSHXXHNNcV2G5lEs/FZhidWgidQ3As3SzixUDYnoID5V6KYws1hpR6H5JGGOoEmuDM5XI2ijwSRjskkQbEPUtaAhWRtaibdPt4WZBvIEyayFBZoozFbJvHT2HamIWqtXKFdy0oGOXRBBLAly4cv5w+Tn8n6tsAR3GJatxqJFi/LAtHa6i1ZKD3ghrTamWn8Ui24KM7jGTCGSMEfQJGEONS4PRYMta0aL0kt0W5iBiDN+8BEjRiy9i2VpojBz6jBZPxr+2XdY0ZrrSxJy4g2a2CHCjH/XJCjUXxh3mHViSijtLZT9Q2GMJtwjR47MMySq9HXptjBDzO7OCnS2CpkcVgplrxgIV4aVX0p7Tyal3zy+jBVgsZqu+PRCmKHsP5VoojDjc2WLr6VjlndBS5YsycVU689AwQq7qjLWYb1+kUWosCS08FuFIoAbww82lgktUrh1WJhi6YUwYzjwTK38aEuYcfOwQ6ySx8B7GSNahk8vqU2YaetHbmHsry6/z6XOkb6mpfvEBv9CRxphDWupUY5QgAX/tPVzR0iYKfMmdYfULvcMfAh4UVxBri73rRXMlKE4gUFP1zyJJgoz3yvPkkVVgmCSC/aGTuiWilKsoC9QwUb7V2ArTlaGRExmBK4R2gVIkC/Md2cFcJmLVqtQhJaWpbFYwswugVYELErl5+n+m3HLd0OONZY6uwmelbYoliH4qX0uWK4MitmwfLXvWILnxU6CRUGbb72iNmEmRYtUrXawMilihZltPNaGZlmxgGCxWNDfmAALwirBNlUr9S4TEuZQrqsEA3/KlCnBZ3HSSSdlkydPLq7LNFGYwTpGi7xkFmMELdSDmzadPMMy+Oat3G93ajbjioUf8ZQI5RKz0JJtQaaJBCeya0UxjtDpMBQuaQf0SljCXLXyD/ChE3wN5QuzuJCKKAU5wRJmvgu+k6FCbcJsNSOJxbIkYoU5lPqE1YnVHILmNNoEo3BFi8iXCQlzq70yyDrZdtttVT84WAn8TRVmStEtS9A1NMJNYC2+Url6qKGQC8hRWIIoaj2wQ8HhUAZIyL/s4D1aqTj9Mii6kdJBJULCXHbjVIFdCUVZFvj1tTYHljCn7nJLaYowM4EQZwm2L+S7+tsyH0pNeZ92ZBMHZDKRLT811CXMgLjic8WfKsF2DRGR7rGpwhyq5nTGAW4mLSuCFqEIDRZ2GRpCYQlrVqgzDEKNkUI7RwpZpB7ZwPjEnWL5lx1YxFocBbQCKom6hBlwOVgFTyxiWn+aJMwRNEGYEVsGtdZYnYFvCXIVsJgtkYA6hRmsbniAdUb+r09ThTmUpkZeMosybigtxkD1JmNZ6q3BLoQCDQl6LOB+sApD2JITC+A717BO86g6Pq33x2Q9OOoUZhYIgq3afUr+fkcS5giaIMxYsdbBmJ2ErbJ1jhnULcyh8+ZoUi6dytJUYQarrwWNgzgxHGHWqgQtH651TBTgHiDjRXO3kZtM9gg9YyQYl+TIa2c0dpKY0nxHncKMT545qS2UZF5oLjkrKyO5MpbSBGEO9S/oJKHTKaBuYaazGQEULdCp9RJusjDz92hBHwJUWLM8Vw2rJDeUhkaBCy4uXEQS9LbQrGEIZYt0kip9XeoUZuC5aMFIFlG0RbrPZDFH0ARhtprRdBpOCGGCascaQd3CTPQbC4z/l+D0Cylns8nCbO0S2NojIPx9GviItX8fOlePZ83v1nZkUrZHGb5rv6NhXWC1M2e55xB1C7N1IDL1AOxEpJN2kjBH0ARhtjIp6kDz4TrqFmb6JbBN1H6/llLUZGHmb8XK0rInLPArE38gyCcR6uEdIpTxY51fWAflo9Ms6hZma5dDpSLCLFWqJmGOoN+FmYR2AkNalkIdWBFl6IYwI/yahYh1Rt9pnyYLM24bArzaAaYWNBdCBKziDbIvWHCrQvYLflQt35fiBrJotMb6dUAeO/nsIeoWZgwEd+ixD98Fz83PkoEkzBH0uzCHCgTYMpHfqVVLaRBl1wJJ1gm/0GthJipPdN6nycIMoRQsjZgGP+TdalkCFoiIdvoOkIbH7kaz9LEcMSyq+J/ZAbDQaK4scrrJ7Q7RS2HGFYgwSy0OkjBH0O/CTANsjrfSwDdJRL4qVkoaFVxYQNTsSwy6MOMy0AJliGur2/pp06ZlEydOLK5jiYnkh/pgaGhuIwcLuJQh40AcreIZDavvhmWNlknC3HuGbOUffQyo6JJggJJK18pZX7gCtHxQgk1Y1JrPcpCFmbPg8AXPnz+/eB5lrPzVEKGTszU4FixUiRZqsK8xc+ZMswycMSS5lRwUMxEjqUqofzjtSqmotUjC3HuGpDCHgjYxB2NqhHo7W5N9kIU51NA9VLpsETqbUYN2rdZ3Cdw3qWbaWXwSZECwc+KeNBiDZH1I0GyKnYWUmRCC5kHs3FgIJWJ6wyRh7j1DUpiJhlttFkmj04IPITgzjglHhzcJV20mMcjCHCqfxu1kdXMLYVXpSVBGj/hpwTlHqCBCgvFBYYmUiwuh8weJjWjnTMZg+WJjuikmYe49Q1KYKSqwGpNbuasxWM2ViLRTOIBbw2eQhZl+0JyLp4Hffvz48cV1VcjP1gpFJEhrjM22sHptSIRO5KAakRavGjFVpBZW1gMLEoFHKR3NkYS59wxJYbZOtqafLOk+Y8aMKV6rCgIgFWoA6URExsn48BlkYbZ8/hDjVrDAWsZqjgV3E26nGELd6XwQRa0xEZCKhvhp+KevVAX/tpWvHPr9SZh7z5AT5pC/kZaCNFKRmtbEEhIBrCWpFHxQhXnevHl5frVWIYc7ASuOI55aBdcS37vmHvChP7B13FiZqqX9ocAdLh0tlS7mRJ0QGB4EoLXS/JBFnoS59ww5YcbycodqSmhFFlVABCht1fKZmfBMfJ9BFeZQhRvn3ZH90C5Y3P4RURqhqrwyVXpasMjgu8ZlIEFwjsC0dtBrJ55FyC8e8mEnYe49Q06YQwevzpgxIz8DsF3Gjh2bW94S2qkVgyjMpGdxzJPFUUcdlXdyaxcq26QCGh+riEEidGZgmVBwLZR+RwDUyr+PBX89Y12ifLqLRBLm3jPkhNk6f40oOdFyK40pFgoaKGyQ4IBWtqP+GXuDJsy0b0SUtdQtILWMcmqyFNol1A3OwTafHhlV3FlWpkMZikIs/7FVAAKcMsNpM+1C6TUFNBqWTz8Jc+8ZUsLM8T5McHyaEvwMEdD641aBLALrZAr80FtvvXVxDU0VZjIq6DscC2XuuItoVqPlLTs415EshU7Ad0sMIVRmX/UMPLAW4jK0+aStpQaiy+GkEhyaixuEJvztwiLCYqJh9XVpojBr7sOmMqSEOdSPuJ2yXx8+i9Q4TQQoCfcPn2yqMFO2bFlfgL+dakoqz6jg09w8PhzPZJ15VwWCiwQZtYXZobU/tQhZoEDGDxk5a621VvFaGVwi+Je1g1fHjRunNoKvCj5sPguftgTuPM3V0URhxnDAgBgqDClhJv2JAg8NDqskENUJQiIgBXGaKsyk/tFNTFqEcAfgqliwYEGeCRMTIHPQK4JTVToJ1vCsWbOKa4lW+qTglgkFCwm4YbVLOexA3MHK1mCHwWEGnYIxSGqchNU4v1+FGd+8P6cctFfARVll/Fkw1jHkutUv22dICXPo4FWrj0UrWCJAdzD8zGxPHU0V5jog8HbjjTd2ZNtehub0ViAx5hw+CTJxcIVZbWQnTJiQ+7k1OO3EapzfyoJhQSBx6tSpxXUZngPCjED79KswV63ubBcKovjOesGQEWZWOPryMvY/b/IAAAMaSURBVOkk2F6yzWS72SlCIoCVxTlljiTMzzF8+PDcz9opF0YZXAHlZ+7DgkBGgnXSjASWGG4yxEzD8tsCp2lTdSoR2/mtClQrUrWogctJCpb2qzBb/vk6oHpYW9jqZsgIM/5NrCCtv22oTLYVQttbBni5dWMS5iwbNWpUbhniT60DehHjW+UEbYlQOpsFZfzawa1g+cv57nF1aK4vMiTIlOgk9OQg315rwKSdmJOE+TmSMCtYPSmYAEwER6gMleANea6dhO51DPyFCxcWr5Xxo/+DLsxsRU8++eS8+1mdWKlt2mEBMZBfTFBXApcMGRVl11WZuXPn5o3qNR9oHVkFfBa7SFIDJfgZQVrfJ56E+TmSMCtUEWarcQsDjxaLTIxOY5XXjh49Oi+PdYn8gyrMCCW9I6w0sk5i9aJgYZg0aVJxXYXZs2erPmB6IFu9QELN/Mm9x9XRaawTWLS+LkmYn6ORwswqTM6oRkyKVQjL8mFbyCkqQHocQQyCbRKUxxK8GTZsWPFap7AOlgR8nm7bTk4vp2lr22wrhSkGtqz8/sWLFxevldGa0bO97qQVS+cy3Ep8fxSYWD7fOmCXoi0CoQY+FhQnMe4kQoUl5GvPmTOnuPZh7HbyO3CETuLmSC4/H99q0gWMl3aagO29997Z9OnTi2sfemBj1PhYelAH7bQHbpeWfcykRyEi/jYICMSR2kKebztQeMAg8Cu0uF2q6vAb8/kIHoLD//v3w71gEWiWTrswWanW8u8R+GyKTJjM3BcFMETtyTGV7pPgknX6RAj86/x+0tek389CSgqVD0LOv+M9VeHfsCMgoMcCSHCNSUVWSq/AtUQaHuPEPQf332ROWC0vLRhfCBkLYPn58gwITGmizWczV8gp9r8Xfob7g0VTSl1rF06Mwc3nfy5w36Tv+b1l8HXTiMkf09wrxVncK993qxCb4dQZ6fcTnOf3S4cEoAecii79LZ2GZ4Pfv65YSIiWhNkN8kQc6Xn1F+n7SMTSq7HSkjAnEolEoj6SMCcSiUSfkYQ5kUgk+oxcmPvsnhKJRGLg+R/Xs38kQy0DbwAAAABJRU5ErkJggg=="


def format_location_label(loc_code):
    """
    Tambahkan kode Initial dari MASTER_LOKASI di belakang
    kode lokasi, mis. "HWR0019" -> "HWR0019 ( HGS )".
    Kalau kodenya tidak ada di master, atau Initial-nya
    sama persis dengan kodenya sendiri (tidak menambah
    informasi), kembalikan kode aslinya saja.
    """
    if not loc_code:
        return loc_code

    initial = LOCATION_INITIALS.get(
        str(loc_code).strip()
    )

    if not initial or initial == loc_code:
        return loc_code

    return f"{loc_code} ( {initial} )"


# ============================================================
# MASTER LOKASI - NAMA LENGKAP
# ============================================================
# Sumber: MASTER_LOKASI.xlsx (Hardware) dan MASTER_LOKASI_GAUDI.xlsx
# (Gaudi), kolom "Location Name".
# Dipakai khusus untuk Berita Acara, format "NAMA LOKASI
# ( KODE )", mis. "HOLY WOMAN PLAZA FESTIVAL ( HWRB050 )".
# Kalau ada lokasi baru / nama berubah, tinggal update dict
# ini (samakan dengan LOCATION_INITIALS di atas).
LOCATION_NAMES = {
    "HWR0001": "HARDWARE PLAZA SEMANGGI",
    "HWR0002": "HARDWARE PONDOK INDAH",
    "HWR0003": "HARDWARE SUMMARECON SERPONG",
    "HWR0004": "HARDWARE KOTA KASABLANKA",
    "HWR0005": "HARDWARE METROPOLITAN BEKASI",
    "HWR0006": "HARDWARE PLAZA BINTARO",
    "HWR0007": "HARDWARE CIBINONG CITY",
    "HWR0008": "HARDWARE BOTANI BOGOR",
    "HWR0009": "HARDWARE ISTANA PLAZA BANDUNG",
    "HWR0010": "HARDWARE CIPUTRA PEKANBARU",
    "HWR0011": "HARDWARE PALEMBANG SQUARE",
    "HWR0012": "HARDWARE WTC BATANGHARI JAMBI",
    "HWR0013": "HARDWARE CIPUTRA SEMARANG",
    "HWR0014": "HARDWARE PARAGON SEMARANG",
    "HWR0015": "HARDWARE SOLO SQUARE",
    "HWR0016": "HARDWARE AMBARRUKMO YOGYAKARTA",
    "HWR0017": "HARDWARE SUNCITY MADIUN",
    "HWR0018": "HARDWARE TUNJUNGAN SURABAYA",
    "HWR0019": "HARDWARE GALAXY SURABAYA",
    "HWR0020": "HARDWARE DELTA SURABAYA",
    "HWR0021": "HARDWARE MOG MALANG",
    "HWR0022": "HARDWARE SUNCITY SIDOARJO",
    "HWR0023": "HARDWARE PEJATEN VILLAGE",
    "HWR0024": "HARDWARE ONLINE SHOP",
    "HWR0025": "HARDWARE ONLINE",
    "HWR0026": "HARDWARE ZALORA",
    "HWR0027": "HARDWARE YOGYA MALIOBORO",
    "HWR0028": "HARDWARE RATU INDAH MAKASAR",
    "HWR0029": "HARDWARE PANAKUKANG MAKASAR",
    "HWR0030": "HARDWARE LIPPO JEMBER",
    "HWR0031": "HARDWARE HARTONO YOGYA",
    "HWR0032": "HARDWARE TOWNSQUARE MALANG",
    "HWR0033": "HARDWARE JAVA SEMARANG",
    "HWR0034": "HARDWARE MARGO CITY",
    "HWR0035": "HARDWARE KEDIRI TOWNSQUARE",
    "HWR0036": "HARDWARE LIPPO KARAWACI",
    "HWR0037": "HARDWARE SUN PLAZA MEDAN",
    "HWR0038": "HARDWARE MALL THAMRIN MEDAN",
    "HWR0039": "HARDWARE PALEMBANG ICON",
    "HWR0040": "HARDWARE NIPAH MAKASSAR",
    "HWR0041": "HARDWARE BG JUNCTION",
    "HWR0042": "HARDWARE SKAMALL PEKANBARU",
    "HWR0043": "HARDWARE PURWOKERTO",
    "HWR0044": "HARDWARE ROXY JEMBER",
    "HWR0045": "HARDWARE ROYAL SURABAYA",
    "HWR0046": "HARDWARE JOGJA CITY MALL",
    "HWR0047": "HARDWARE PAKUWON SURABAYA",
    "HWR0048": "HARDWARE QUEEN CITY MALL",
    "HWR0049": "HARDWARE BATAM MEISTERSTADT",
    "HWR0050": "HARDWARE ATRIUM PLAZA",
    "HWR0051": "HARDWARE M BLOK",
    "HWR0052": "HARDWARE PAKUWON SOLO BARU",
    "HWR0053": "HARDWARE MANADO TOWNSQUARE",
    "HWR0054": "HARDWARE SOLO PARAGON",
    "HWR0055": "HARDWARE ARTOS MAGELANG",
    "HWR0056": "HARDWARE PANAKKUKANG NEW",
    "HWR0057": "HARDWARE SUNRISE MOJOKERTO",
    "HWR0058": "HARDWARE JAMBI TOWNSQUARE",
    "HWR0059": "HARDWARE TRANS MAKASSAR",
    "HWR0060": "HARDWARE KENDARI",
    "HWR0061": "HARDWARE CIBINONG CITY MALL",
    "HWR0062": "HARDWARE BLOK M PLAZA",
    "HWR0063": "HARDWARE PAKUWON BEKASI",
    "HWR0064": "HARDWARE AEON TANJUNG BARAT",
    "HWR0065": "HARDWARE KUNINGAN CITY",
    "HWR0066": "HARDWARE PALU GRAND MALL",
    "HWR0067": "HARDWARE MEDAN FAIR",
    "HWR0068": "HARDWARE MEGA MALL MANADO",
    "HWR0069": "HARDWARE GRESIK ICON",
    "HWRA001": "ARL DAGO BANDUNG",
    "HWRA002": "ARL MALANG",
    "HWRA003": "ARL SEMARANG",
    "HWRA004": "HARDWARE WEB ARL",
    "HWRA005": "ARLBYHARDWARE",
    "HWRA027": "ARL TAMAN SARI BANDUNG",
    "HWRB001": "HARDWARE BAZAAR PLAZA SEMANGGI",
    "HWRB005": "HARDWARE BAZAAR METROPOLITAN MALL",
    "HWRB006": "HARDWARE BAZAR HPB",
    "HWRB008": "HARDWARE BAZAR HBB",
    "HWRB014": "HARDWARE BAZAR HPS",
    "HWRB015": "HARDWARE BAZAR HSQ",
    "HWRB023": "HARDWARE BAZAR HPV",
    "HWRB024": "BAZAR LMK 2",
    "HWRB025": "BAZAR HARDWARE MALANG",
    "HWRB026": "BAZAR HARDWARE PEKANBARU",
    "HWRB027": "BAZAR SOLO",
    "HWRB028": "BAZAR BOTANI BOGOR",
    "HWRB029": "BAZAR DELTA SURABAYA",
    "HWRB030": "BAZAR PEJATEN VILLAGE",
    "HWRB031": "HARDWARE BAZAR SERPONG",
    "HWRB032": "BAZAR MATOZ",
    "HWRB033": "BAZAR MALL KARTINI LAMPUNG",
    "HWRB034": "BAZAR CIPUTRA SEMARANG",
    "HWRB035": "HARDWARE BAZAR SIDOARJO",
    "HWRB036": "BAZAR ATB",
    "HWRB037": "BAZAR MAG",
    "HWRB038": "BAZAR MALIOBORO",
    "HWRB039": "BAZAR PARAGON",
    "HWRB040": "BAZAR HPM PALEMBANG",
    "HWRB041": "BAZAR HKC KOKAS",
    "HWRB042": "BAZAR GRAND INDONESIA",
    "HWRB043": "Bazar TP Surabaya",
    "HWRB044": "BZR MAKASSAR",
    "HWRB045": "BAZAR RATU INDAH MAKASSAR",
    "HWRB046": "BAZAR BIP",
    "HWRB047": "BAZAR PANAKUKKANG",
    "HWRB048": "BAZAR ROYAL SURABAYA",
    "HWRB049": "HARDWARE JAKARTA FAIR",
    "HWRB050": "HOLY WOMAN PLAZA FESTIVAL",
    "HWRB051": "HOLY WOMAN KUNINGAN CITY",
    "HWRB052": "HOLY WOMAN CILANDAK TOWNSQUARE",
    "HWRB053": "HOLYWOMAN SENAYAN PARK",
    "HWRC001": "HARDWARE LAMPUNG CITY MALL",
    "HWRC002": "HARDWARE BANJARBARU",
    "HWRC003": "HARDWARE BANJAR QMALL",
    "HWRC004": "ARL LAMPUNG",
    "HWRC005": "HARDWARE CARVIENO",
    "HWRC006": "HARDWARE LAMPUNG KEDATON",
    "HWRC007": "HARDWARE BZR HO",
    "HWRC008": "HWR BAZAR HO BARANG RIJEK",
    "HWRC009": "HARDWARE BANJARMASIN DUTA MALL",
    "HWRC010": "HARDWARE BLOK M",
    "HWRC011": "HARDWARE GAHARU",
    "HWRC012": "HWR BZR BINTARO 2",
    "HWRC013": "HWR BZR BINTARO REJECT",
    "HWRC020": "HARDWARE BAZAR BJQ",
    "HWRN001": "BAZAR HWR LMP",
    "HWRN002": "HARDWARE GUDANG SAMPLE",
    "HWRN003": "HO MARKETING",
    "HWRN004": "BAZAR ARL LAMPUNG",
    "HWRN005": "BAZAR MALL KARTINI LAMPUNG",
    "HWRN006": "BAZAR BANJARBARU STREET",
    "HWRN007": "BAZAR BANJARBARU QMALL",
    "HWRN008": "BAZAR ARL BANDUNG",
    "HWRN009": "BAZAR QMALL",
    "HWRN010": "BAZAR HWR ALL BRAND EX PIM",
    "HWRN011": "BAZAR HWR LMK KEDATON",
    "HWRN012": "BAZAAR ISTANA PLAZA BANDUNG",
    "HWRN013": "BAZAR ARL BRAGA SEMARANG",
    "HWRN014": "WAREHOUSE AREA JATM",
    "QC3": "Gudang Barang QC HWR",
    "RJ3": "GUDANG REJECT HARDWARE",
    "WH03": "WAREHOUSE KELAPA GADING HWR",
    # --- GAUDI (MASTER_LOKASI_GAUDI.xlsx) ---
    "B03": "BAZAR GAUDI MALL KELAPA GADING",
    "B05": "BAZAAR GAUDI PONDOKINDAH MALL",
    "B06": "BAZAR GAUDI GRAND INDONESIA",
    "B09": "BAZAAR KARAWACI",
    "B11": "BAZAR GAUDI PURI",
    "B13": "BAZAR GAUDI PARAGON SEMARANG",
    "B15": "BAZAR GAUDI RATU INDAH MAKASAR",
    "B16": "GAUDI BAZAR TRANS MAKASSAR",
    "B17": "GAUDI BAZAR PANAKUKANG",
    "B18": "GAUDI BAZAR MARGO",
    "B22": "BAZAR GAUDI THAMRIN PLAZA MEDAN",
    "B23": "GAUDI BAZAR DUTA MALL BANJARMASIN",
    "B24": "GAUDI BAZAR MANADO TOWNSQUARE",
    "B26": "BAZAR GAUDI AMBARUKMO YOGYAKARTA",
    "B27": "BAZAR GAUDI BALI GALERIA",
    "B30": "BAZAR GAUDI SUMARECON SERPONG",
    "B32": "GAUDI BAZAR CENTER POINT MEDAN",
    "B33": "BAZAR GAUDI GCS",
    "B35": "BAZAAR GAUDI BOEMI KEDATON LAMPUNG",
    "B36": "BAZAAR GAUDI DELTA SBY",
    "B37": "BAZAAR GAUDI BOTANI BOGOR",
    "B38": "Bazar Gaudi Olympic Malang",
    "B39": "BAZAAR GAUDI BINTARO XCHANGE",
    "B40": "BAZAAR GAUDI SUMMARECON BEKASI",
    "B41": "BAZAAR GAUDI METROPOLITAN MALL",
    "B42": "BAZAAR GAUDI PASARAYA BLOK M",
    "B43": "BAZAAR GAUDI MALIOBORO",
    "B44": "GAUDI BAZAAR WAROENG SOLO",
    "G01": "GAUDI PLAZA SEMANGGI",
    "G02": "GAUDI TAMAN ANGGREK",
    "G03": "GAUDI MALL KELAPA GADING",
    "G04": "GAUDI SUN PLAZA MEDAN",
    "G05": "GAUDI PONDOK INDAH",
    "G06": "GAUDI GRAND INDONESIA",
    "G07": "GAUDI TUNJUNGAN PLAZA",
    "G08": "GAUDI ISTANA PLAZA BANDUNG",
    "G09": "GAUDI LIPPOKARAWACI",
    "G10": "GAUDI METROPOLITAN MALL",
    "G11": "GAUDI PURI MALL INDAH",
    "G12": "GAUDI GANDARIA CITY",
    "G13": "GAUDI PARAGON SEMARANG",
    "G14": "GAUDI EMPORIUM PLUIT",
    "G15": "GAUDI RATU INDAH MAKASAR",
    "G16": "GAUDI TRANS STUDIO MAKASAR",
    "G17": "GAUDI PANAKUKANG MAKASAR",
    "G18": "GAUDI MARGONDA CITY DEPOK",
    "G19": "GAUDI GALAXY SURABAYA",
    "G20": "GAUDI EX PLAZA",
    "G21": "GAUDI FX PLAZA",
    "G22": "GAUDI THAMRIN PLAZA MEDAN",
    "G24": "GAUDI MANADO TOWNSQUARE",
    "G25": "GAUDI BEACHWALK BALI",
    "G26": "GAUDI AMBARUKMO YOGYAKARTA",
    "G27": "GAUDI BALI GALLERIA",
    "G28": "GAUDI EWALK SUPERBLOCK",
    "G29": "GAUDI ONLINE STORE",
    "G30": "GAUDI SUMARECON SERPONG",
    "G31": "GAUDI CIBINONG CITY MALL",
    "G32": "GAUDI CENTER POINT MEDAN",
    "G33": "GAUDI CIPUTRA WORLD SEMARANG",
    "G34": "GAUDI PALEMBANG ICON",
    "G35": "GAUDI BOEMI KEDATON LAMPUNG",
    "G36": "GAUDI DELTA PLAZA SURABAYA",
    "G37": "GAUDI MALANG TOWN SQUARE",
    "G38": "GAUDI OLYMPIC GARDEN MALANG",
    "G39": "GAUDI BINTARO XCHANGE",
    "G40": "GAUDI SUMARECON BEKASI",
    "G41": "GUDANG ONLINE STORE",
    "G42": "Big Mall Samarinda",
    "G43": "GAUDI MALIOBORO YOGYAKARTA",
    "G44": "GAUDI BOTANI BOGOR",
    "G45": "GAUDI MALL CIPUTRA",
    "G46": "GAUDI NIPAH MAKASAR",
    "G47": "GAUDI PALEMBANG SQUARE",
    "G48": "GAUDI MALL JAYAPURA",
    "G49": "GAUDI GRAGE MALL CIREBON",
    "G50": "GAUDI HARTONO MALL YOGYAKARTA",
    "G51": "GAUDI MALL CIPUTRA PEKAN BARU",
    "G52": "GAUDI TRANSMART CIBUBUR",
    "G53": "GAUDI TRANSPARK BINTARO",
    "G54": "GAUDI SOLO SQUARE",
    "G55": "GAUDI MALL PLAZA SEMANGGI",
    "G56": "GAUDI DELI PARK MEDAN",
    "G57": "GAUDI AMBARUKMO PLAZA YOGYAKARTA",
    "G58": "GAUDI POP UP AEON MALL TANJUNG BARAT",
    "G59": "GAUDI MALL SKA PEKANBARU",
    "G60": "GAUDI LOCAL STRUNK",
    "G61": "GAUDI BY THE SEA",
    "G62": "GAUDI PARAGON SOLO",
    "G63": "GAUDI PAKUWON YOGYAKARTA",
    "G64": "GAUDI BG JUNCTION SURABAYA",
    "G65": "GAUDI CONSIGNMENT HVPM",
    "G66": "GAUDI CANGGU BALI",
    "GC08": "GAUDI CONSIGNMENT HVMS",
    "GC09": "BAZAR CONSIGNMENT GAUDI GOLDEN TRULY",
    "GC10": "GAUDI KONSINYASI HWR PIM",
    "GC11": "GDI BZR BINTARO",
    "GC12": "GDI BZR BINTARO 2",
    "GC13": "GDI BZR BINTARO REJECT",
    "GC14": "GDI CONSIGNMENT HAVA BINTARO",
    "GC15": "GAUDI CONSIGNMENT FASHION VALET",
    "GC16": "GDI CONSIGNMENT HVCM",
    "GC17": "GDI CONSIGNMENT HVAG",
    "GC18": "GDI CONSIGNMENT HVCJ",
    "GC20": "CONSIGNMENT GDI POP UP HAVA AMBARUKMO YOGYAKARTA",
    "GC21": "GAUDI CONSIGNMENT BAZAAR HAVA MARGO CITY",
    "GC22": "GAUDI CONSIGNMENT HVCP",
    "GC23": "GAUDI CONSIGNMENT HVDB",
    "GC24": "GAUDI CONSIGNMENT HVGC",
    "GC25": "GAUDI CONSIGNMENT HVMB",
    "GC27": "GAUDI CONSIGNMENT HVSS",
    "GC28": "GAUDI CONSIGNMENT HVMA",
    "GC29": "GAUDI CONSIGNMENT HVTH",
    "GC30": "GDI CONSIGNMENT HVAB002",
    "GC31": "GAUDI CONSIGMENT HAVA BAZAAR BOTANI BOGOR",
    "GC32": "GAUDI CONSIGMENT HAVA BAZAAR JAVA MALL SEMARANG",
    "GC41": "GAUDI BOBOBO",
    "GT01": "GAUDI POS TRAINING",
    "H01": "HEIRESS KELAPA GADING",
    "H02": "HEIRESS Center Poin Medan",
    "H03": "HEIREES Pondok Indah Mall",
    "H29": "HEIRESS ONLINE STORE",
    "HB11": "HEIRESS BAZAAR PURI INDAH MALL",
    "HB12": "BAZAR HEIRESS BALAI KARTINI",
    "HB24": "BAZAR HEIRESS MANADO TOWNSQUARE",
    "HC01": "HEIRESS CONSIGMENT PLAZA INDONESIA",
    "HC02": "HEIRESS CONSIGMENT GRAND INDONESIA",
    "HC03": "HEIRESS Parkson Center point Medan",
    "HC04": "HEIRESS Consignment Parkson Saint Moritz Puri",
    "HC05": "HEIRESS Consignment Centro Manado Town Sqr",
    "HC06": "HEIRESS Consignment Centro Hartono Mall",
    "HC07": "Heiress Centro Galaxy Surabaya",
    "HC08": "Heiress Centro Sumarecon Serpong",
    "HC09": "Heiress Centro Ambarukmo Yogja",
    "HC10": "HEIREES KONSINYASI HWR PIM",
    "HC11": "HRS BZR BINTARO",
    "HC12": "HRS BZR BINTARO 2",
    "HC13": "HRS BZR BINTARO REJECT",
    "HC15": "HEIRESS CONSIGNMENT FASHION VALET",
    "HN01": "HEIRESS BAZAR PLAZA INDONESIA",
    "HN02": "HEIRESS BOOTH IFW",
    "HN03": "Heiress Bazaar Balai Kartini",
    "HN04": "HEIRESS BAZAAR PANTAI INDAH KAPUK",
    "HN29": "HEIRESS ONLINE STORE",
    "HN80": "HO HEIRESS BOD",
    "HO01": "HO MARKETING",
    "HO02": "HEIRESS PENJUALAN HO",
    "M07": "BZR GAUDI HO",
    "M08": "BZR GAUDI HO BARANG RIJEK",
    "M09": "BZR GAUDI HO 2",
    "MP01": "MARKETPLACE TOKOPEDIA",
    "MP02": "MARKETPLACE BUKALAPAK",
    "MP03": "MARKETPALCE LINESHOPING",
    "MP04": "MARKETPLACE SHOPEE",
    "MP05": "MARKETPLACE ZALORA",
    "MP06": "MARKETPLACE BLIBLI",
    "MP07": "MARKETPLACE SORABEL",
    "MP08": "MARKETPLACE ALL",
    "N01": "BAZAR GAUDI SENAYAN CITY",
    "N02": "GAUDI PENJUALAN HO",
    "N03": "GAUDI BAZAR BAPINDO",
    "N04": "GAUDI BAZAR JAMSOSTEK",
    "N05": "BAZAR GAUDI MALL CIKARANG",
    "N06": "BAZAR CLEO GI",
    "N07": "GAUDI BAZAR CARREFOUR LEBAK BULUS",
    "N08": "GAUDI BAZAR KRAMAT JATI",
    "N09": "BAZAR BFI SERPONG",
    "N10": "GAUDI BAZAR MEDAN FAIR",
    "N11": "GAUDI Bazar Botani Bogor",
    "N12": "BAZAR FESTIFRANCE UI",
    "N13": "BAZAR GAUDI PLAZA INDONESIA",
    "N14": "BAZAR GAUDI MENARA MANDIRI",
    "N15": "BAZAR PURI MALL",
    "N16": "BAZAR GAUDI BAYWALK PLUIT",
    "N17": "GAUDI BAZAAR CITOS",
    "N18": "BAZAAR GAUDI MADANIA",
    "N19": "BAZAAR JOGJA CITY MALL",
    "N20": "CONSIGNMENT GDI BZR HVA BOTANI BOGOR",
    "N21": "BAZAAR PUNDI FAIR PANAKUKANG MAKASSAR",
    "N22": "BAZAAR BNB GAUDI BINTARO",
    "N23": "POP UP SAPTO",
    "N34": "Bazaar Palembang Square",
    "N37": "GAUDI BAZAAR HO",
    "N38": "BAZAAR KA JANET",
    "N39": "Gaudi Bazar Reject",
    "N45": "BAZAAR GAUDI MALL MAROS MAKASSAR",
    "N46": "GAUDI POP UP KARTINI LAMPUNG",
    "N47": "GDI CONSIGNMENT HVRI 2",
    "N48": "GDI CONSIGNMENT HVNP 2",
    "N67": "GDI CONSIGNMENT HVBB",
    "N80": "HO GAUDI BOD",
    "N90": "WAREHOUSE AREA MEDAN",
    "N99": "WAREHOUSE MAKASAR",
    "RJ1": "GUDANG REJECT GAUDI",
    "WH01": "WAREHOUSE KELAPA GADING",
}


# Kode lokasi brand GAUDI (dari MASTER_LOKASI_GAUDI.xlsx).
# Dipakai untuk mengenali brand Gaudi dari kolom Loc, supaya
# format laporan khusus Gaudi (kategori UNIFORM) otomatis aktif.
# Kalau ada lokasi Gaudi baru, tambahkan di sini dan di dict
# LOCATION_INITIALS / LOCATION_NAMES.
GAUDI_LOCATION_CODES = frozenset({
    "B03", "B05", "B06", "B09", "B11", "B13", "B15", "B16", "B17",
    "B18", "B22", "B23", "B24", "B26", "B27", "B30", "B32", "B33",
    "B35", "B36", "B37", "B38", "B39", "B40", "B41", "B42", "B43",
    "B44", "G01", "G02", "G03", "G04", "G05", "G06", "G07", "G08",
    "G09", "G10", "G11", "G12", "G13", "G14", "G15", "G16", "G17",
    "G18", "G19", "G20", "G21", "G22", "G24", "G25", "G26", "G27",
    "G28", "G29", "G30", "G31", "G32", "G33", "G34", "G35", "G36",
    "G37", "G38", "G39", "G40", "G41", "G42", "G43", "G44", "G45",
    "G46", "G47", "G48", "G49", "G50", "G51", "G52", "G53", "G54",
    "G55", "G56", "G57", "G58", "G59", "G60", "G61", "G62", "G63",
    "G64", "G65", "G66", "GC08", "GC09", "GC10", "GC11", "GC12",
    "GC13", "GC14", "GC15", "GC16", "GC17", "GC18", "GC20",
    "GC21", "GC22", "GC23", "GC24", "GC25", "GC27", "GC28",
    "GC29", "GC30", "GC31", "GC32", "GC41", "GT01", "H01", "H02",
    "H03", "H29", "HB11", "HB12", "HB24", "HC01", "HC02", "HC03",
    "HC04", "HC05", "HC06", "HC07", "HC08", "HC09", "HC10",
    "HC11", "HC12", "HC13", "HC15", "HN01", "HN02", "HN03",
    "HN04", "HN29", "HN80", "HO01", "HO02", "M07", "M08", "M09",
    "MP01", "MP02", "MP03", "MP04", "MP05", "MP06", "MP07",
    "MP08", "N01", "N02", "N03", "N04", "N05", "N06", "N07",
    "N08", "N09", "N10", "N11", "N12", "N13", "N14", "N15", "N16",
    "N17", "N18", "N19", "N20", "N21", "N22", "N23", "N34", "N37",
    "N38", "N39", "N45", "N46", "N47", "N48", "N67", "N80", "N90",
    "N99", "RJ1", "WH01",
})


def format_location_full(loc_code):
    """
    Format lokasi untuk Berita Acara: "NAMA LOKASI ( KODE )".
    Kalau nama lengkapnya belum ada di LOCATION_NAMES,
    fallback ke format_location_label (kode + initial).
    """
    if not loc_code:
        return loc_code

    code = str(loc_code).strip()
    name = LOCATION_NAMES.get(code)

    if name:
        return f"{name} ( {code} )"

    return format_location_label(loc_code)

REQUIRED_COLUMNS = [
    "OpnameNo",
    "Date",
    "Loc",
    "Golongan",
    "Artikel",
    "Barcode",
    "Qty POS",
    "Qty Fisik",
    "Price",
]

# Kolom yang tidak wajib ada di file input.
# Jika tidak ditemukan, akan otomatis diisi 0.
OPTIONAL_COLUMNS = [
    "HM",
]

# Alias nama kolom mentah -> nama kolom standar.
# Dipakai kalau nama kolom standar (mis. "HM") tidak
# ditemukan persis, tapi ada kolom lain yang maknanya sama.
COLUMN_ALIASES = {
    "HM": ["Cost"],
}

DETAIL_COLUMNS = [
    "Barcode",
    "Golongan",
    "Artikel",
    "SKU",
    "Price",
    "Qty Fisik",
    "Qty POS",
    "Selisih",
    "Total",
    "HM",
    "Total HM",
    "Remark",
    "Lokasi Scan",
]


# Master Category SKU (kode 3 huruf -> Category Name)
SKU_CATEGORY_NAMES = {
    "HIHEEL": "Hi heel", "FLAT": "Flat", "BOOT": "Boot", "BROOCH": "Brooch",
    "HEADBANDS": "Headbands", "JACKET": "Jacket", "SHIRT": "Shirt", "UWB": "Bra",
    "PANTS": "Pants", "UWP": "Underpants", "HANDBAG": "HandBag", "TRAVELBAG": "Travel Bag",
    "BASEBALLHAT": "Baseball Hat", "COWBOY": "Cowboy", "TOPHAT": "Top Hat", "VEST": "Vest",
    "A/C": "ACCESSORIES", "ABG": "ACCESSORIES BAG", "ABT": "ACCESSORIES BELT",
    "AHB": "ACESSORIES HAIR BAND", "AJH": "ACCESSORIES HAT", "AJW": "ACCESSORIES JEWELRY",
    "ASO": "ACCESSORIES SHOES", "ASW": "ACCESSORIES SHAWL", "B/L": "BLOUSE",
    "BJN": "BOTTOMS JEANS", "BPT": "BOTTOMS PANTS", "BSK": "BOTTOMS SKIRT",
    "C/J": "JEANS", "C/L": "PANTS", "D/P": "WALLET", "DCS": "DRESS CASUAL",
    "DFR": "DRESS FORMAL", "DSF": "DRESS SEMI FORMAL", "E/L": "BELT", "F/L": "SHOES",
    "H/T": "HAT", "HWA": "HARDWARE ACCESSORIES", "HWB": "HAREWARE BLOUSE, T SHIRT",
    "HWC": "HARDWARE CELANA, ROK", "HWD": "HARDWARE DRESS", "HWJ": "HARDWARE JACKET",
    "J/K": "JACKET", "JPT": "JUMP PANT", "JSK": "JUMP SKIRT", "LWR": "SLEEP WEAR",
    "R/K": "SKIRT", "S/N": "DRESS", "T/S": "BAG", "TBS": "TOPS BLOUSE",
    "TBT": "TOPS BASIC TEE", "TCG": "TOPS CARDIGAN", "TCM": "TOPS CAMISOLE",
    "TJC": "TOPS JACKET", "TPS": "TOPS POLO SHIRT", "TSH": "TOPS SHIRT",
    "TTT": "TOPS TUBE TOP", "TVS": "TOPS VEST", "W/T": "WATCH", "LABEL": "LABEL",
    "HANGTAG": "HANGTAG", "LOCKPIN": "LOCKPIN", "BUTTON": "BUTTON", "LACE": "LACE",
    "ZIPPER": "ZIPPER", "RIBBON": "RIBBON", "STUDS": "STUDS", "WOVEN": "WOVEN",
    "JERSEY": "JERSEY", "DENIM": "DENIM", "FURING": "FURING", "METER": "METER",
    "KG": "KG", "NN": "Not identified", "ASA1": "ACCESSORIES SONNY ANGEL 1",
    "ASA2": "ACCESSORIES SONNY ANGEL 2", "ASA3": "ACCESSORIES SONNY ANGEL 3",
    "DISPLAY ONLY": "DISPLAY ONLY", "ASA": "ACCESSORIES SONNY ANGEL",
    "AGL": "ACCESSORIES GLASSES", "MAIN LABEL": "MAIN LABEL", "SIZE LABEL": "SIZE LABEL",
    "TRIMMINGS": "TRIMMINGS", "UNF": "UNF", "BARCODE": "BARCODE", "KANCING": "Kancing",
    "CARE LABEL": "Care Label", "PRO": "PRO", "BBP": "BOTTOM BASIC PANTS",
    "GC100": "GIFT CARD 100000", "GC200": "GIFT CARD 200000",
    "SHOPPING BAG": "Shopping Bag", "PLAT": "PLAT", "RIVET": "RIVET",
    "WASHING LABEL": "WASHING LABEL", "ZIPER": "ZIPER", "HANGTAG HWR": "HANGTAG HWR",
    "LABEL HWR": "LABEL HWR", "PLAT HWR": "PLAT HWR", "RIVET HWR": "RIVET HWR",
    "SIZE LABEL HWR": "SIZE LABEL HWR", "WASHING LABEL HWR": "WASHING LABEL HWR",
    "ZIPPER HWR": "ZIPPER HWR", "KANCING HWR": "KANCING HWR", "GIFT": "GIFT",
    "TPI": "Top Print Tees", "TPT": "Top Print Tees", "TTH": "Top Tees Hardware",
    "SHOES": "shoes", "ATBS": "ARL TOPS BLOUSE", "TSS": "sweatshirt",
    "OUTER": "Outer", "PASHMINA": "Pashmina", "BLAZER": "BLAZER",
    "PSM": "Pashmina", "SDR": "SET DRESS", "STB": "SET TOP BOTTOM",
    "BMG": "Box MGxHW", "LABEL PRINTING HOLY WOMAN": "LABEL PRINTING HOLY WOMAN",
    "SLW": "Sleep Wear HW",
}


def resolve_category_name(raw_cat):
    """Ubah kode kategori di Master SKU (mis. TBS4 / HWA7) menjadi Category Name."""
    code = str(raw_cat or "").strip()
    if not code or code.lower() == "nan":
        return ""
    up = code.upper()
    if up in SKU_CATEGORY_NAMES:
        return SKU_CATEGORY_NAMES[up]
    # Coba buang angka di belakang (mis. HWA7 -> HWA, TSS4 -> TSS, TBT1 -> TBT)
    prefix = re.sub(r"\d+$", "", up)
    if prefix in SKU_CATEGORY_NAMES:
        return SKU_CATEGORY_NAMES[prefix]
    return code

def load_prev_so_remarks(file_bytes, filename):
    """
    Membaca file Excel (.xlsx / .xls / XML-Spreadsheet / HTML-xls) atau CSV
    laporan analisa SO sebelumnya, mengambil tanggal SO sebelumnya untuk nama
    header (mis. 'SO Mandiri 2 Nov 2026'), dan mengembalikan
    (header_label, {BARCODE_UPPER: remark_text}).
    """
    from html.parser import HTMLParser
    import xml.etree.ElementTree as ET

    ext = os.path.splitext(filename)[1].lower()
    raw_date = ""
    remark_map = {}

    def _parse_rows_grid(rows):
        nonlocal raw_date
        for r in rows[:8]:
            if len(r) >= 2 and r[0] and "tanggal" in str(r[0]).lower():
                for cell_v in r[1:]:
                    val_s = str(cell_v).strip() if cell_v is not None else ""
                    if val_s and val_s.lower() != "nan":
                        raw_date = val_s
                        break
                if raw_date:
                    break

        bc_idx = None
        rem_idx = None
        for r in rows:
            cells = [str(c).strip() if pd.notna(c) and c is not None else "" for c in r]
            lower_cells = [c.lower() for c in cells]

            if "barcode" in lower_cells and "remark" in lower_cells:
                bc_idx = lower_cells.index("barcode")
                rem_idx = lower_cells.index("remark")
                continue

            if bc_idx is not None and rem_idx is not None:
                if not cells or cells[0].upper() in ("SUBTOTAL", "") or cells[0].upper().startswith("KATEGORI:"):
                    bc_idx = None
                    rem_idx = None
                    continue

                b_val = cells[bc_idx].lstrip("'").strip() if bc_idx < len(cells) else ""
                r_val = cells[rem_idx].strip() if rem_idx < len(cells) else ""
                if b_val and b_val.lower() != "barcode":
                    remark_map[b_val.upper()] = r_val

    if ext == ".csv":
        df_prev = read_csv_auto(file_bytes)
        df_prev = map_standard_columns(df_prev)
        if "Date" in df_prev.columns and len(df_prev):
            raw_date = str(df_prev["Date"].dropna().iloc[0]).strip()
        if "Barcode" in df_prev.columns and "Remark" in df_prev.columns:
            for b, r in zip(df_prev["Barcode"], df_prev["Remark"]):
                b_key = str(b).strip().lstrip("'").strip().upper()
                r_val = "" if pd.isna(r) else str(r).strip()
                if b_key and b_key != "NAN" and r_val:
                    remark_map[b_key] = r_val
        tgl_short = format_tanggal_short(raw_date).lstrip("0") or "Sebelumnya"
        return f"SO Mandiri {tgl_short}", remark_map

    parsed_ok = False

    # 1. Coba buka sebagai .xlsx modern (openpyxl)
    try:
        wb = load_workbook(io.BytesIO(file_bytes), read_only=True, data_only=True)
        try:
            target_ws = next(
                (s for s in wb.worksheets if s.title.strip().upper() == "UPDATE"),
                wb.worksheets[0] if wb.worksheets else None,
            )
            if target_ws is not None:
                rows = [list(r) for r in target_ws.iter_rows(values_only=True)]
                _parse_rows_grid(rows)
                parsed_ok = True
        finally:
            wb.close()
    except Exception:
        parsed_ok = False

    # 2. Cadangan: coba buka sebagai .xls biner (xlrd)
    if not parsed_ok:
        try:
            xls = pd.ExcelFile(io.BytesIO(file_bytes), engine="xlrd")
            target_sheet = next(
                (s for s in xls.sheet_names if s.strip().upper() == "UPDATE"),
                xls.sheet_names[0] if xls.sheet_names else None,
            )
            if target_sheet is not None:
                raw_df = pd.read_excel(xls, sheet_name=target_sheet, header=None, dtype=str)
                _parse_rows_grid(raw_df.values.tolist())
                parsed_ok = True
        except Exception:
            parsed_ok = False

    # 3. Cadangan: XML Spreadsheet 2003 (.xls ekspor XML)
    if not parsed_ok:
        try:
            root = ET.fromstring(file_bytes)
            ns = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
            worksheets = root.findall(".//ss:Worksheet", ns) or root.findall(".//{*}Worksheet")
            if worksheets:
                target_ws = next(
                    (
                        ws for ws in worksheets
                        if (ws.attrib.get("{urn:schemas-microsoft-com:office:spreadsheet}Name") or ws.attrib.get("Name") or "").strip().upper() == "UPDATE"
                    ),
                    worksheets[0],
                )
                grid = []
                for row_el in target_ws.findall(".//{*}Row"):
                    row_vals = []
                    for cell_el in row_el.findall("{*}Cell"):
                        idx_attr = cell_el.attrib.get("{urn:schemas-microsoft-com:office:spreadsheet}Index") or cell_el.attrib.get("Index")
                        if idx_attr and idx_attr.isdigit():
                            target_idx = int(idx_attr) - 1
                            while len(row_vals) < target_idx:
                                row_vals.append("")
                        data_el = cell_el.find("{*}Data")
                        row_vals.append(data_el.text if data_el is not None and data_el.text is not None else "")
                    grid.append(row_vals)
                _parse_rows_grid(grid)
                if remark_map:
                    parsed_ok = True
        except Exception:
            pass

    # 4. Cadangan: HTML Table (.xls ekspor HTML) pakai html.parser bawaan
    if not parsed_ok:
        try:
            class _TableParser(HTMLParser):
                def __init__(self):
                    super().__init__()
                    self.in_cell = False
                    self.rows = []
                    self.cur_row = []
                    self.cur_text = []

                def handle_starttag(self, tag, attrs):
                    if tag in ("td", "th"):
                        self.in_cell = True
                        self.cur_text = []
                    elif tag == "tr":
                        self.cur_row = []

                def handle_endtag(self, tag):
                    if tag in ("td", "th") and self.in_cell:
                        self.in_cell = False
                        self.cur_row.append("".join(self.cur_text).strip())
                    elif tag == "tr" and self.cur_row:
                        self.rows.append(self.cur_row)

                def handle_data(self, data):
                    if self.in_cell:
                        self.cur_text.append(data)

            text_body = file_bytes.decode("utf-8-sig", errors="ignore")
            parser = _TableParser()
            parser.feed(text_body)
            if parser.rows:
                _parse_rows_grid(parser.rows)
                if remark_map:
                    parsed_ok = True
        except Exception:
            pass

    # 5. Cadangan terakhir: teks Tab/Titik-koma/Koma
    if not parsed_ok:
        try:
            text_body = file_bytes.decode("utf-8-sig", errors="ignore")
            lines = text_body.splitlines()
            if lines:
                sep = "\t" if "\t" in lines[0] else (";" if ";" in lines[0] else ",")
                grid = [line.split(sep) for line in lines]
                _parse_rows_grid(grid)
                if remark_map:
                    parsed_ok = True
        except Exception:
            pass

    if not parsed_ok and not remark_map:
        st.error(
            f"⚠️ File '{filename}' tidak dapat dibaca. Pastikan file memiliki kolom 'Barcode' dan 'Remark' pada sheet 'UPDATE' atau sheet pertama."
        )
        return "SO Mandiri Sebelumnya", {}

    tgl_short = format_tanggal_short(raw_date).lstrip("0") or "Sebelumnya"
    return f"SO Mandiri {tgl_short}", remark_map

def load_sku_master_zip(zip_bytes):
    """
    Membaca file .zip Master Data (.txt / .csv / .xlsx / .xls),
    membersihkan tanda petik pada Barcode ('226054 -> 226054),
    dan mengembalikan:
      - sku_map: {BARCODE_UPPER: SKU}
      - meta_map: {BARCODE_UPPER: {"sku": ..., "artikel": ..., "desc": ..., "cat": ..., "hj": float}}
    """
    sku_map = {}
    meta_map = {}

    def _extract_from_df(raw_df):
        if raw_df is None or raw_df.empty:
            return
        cols_norm = {c: re.sub(r"[^a-z0-9]", "", str(c).lower()) for c in raw_df.columns}
        barcode_col = next(
            (c for c, n in cols_norm.items() if n in ("barcode", "kode", "kodebarang", "nobarcode")),
            None,
        )
        sku_col = next(
            (c for c, n in cols_norm.items() if n in ("sku", "skucode", "kodesku", "skuname")),
            None,
        )
        art_col = next((c for c, n in cols_norm.items() if n in ("artikel", "article")), None)
        desc_col = next((c for c, n in cols_norm.items() if n in ("description", "desc", "deskripsi")), None)
        cat_col = next((c for c, n in cols_norm.items() if n in ("kategory", "category", "golongan")), None)
        hj_col = next((c for c, n in cols_norm.items() if n in ("hj", "price", "hargajual")), None)

        if not barcode_col or not sku_col:
            return

        use_cols = list(dict.fromkeys([c for c in (barcode_col, sku_col, art_col, desc_col, cat_col, hj_col) if c]))
        sub = raw_df[use_cols].dropna(subset=[barcode_col])

        for row in sub.itertuples(index=False):
            row_dict = dict(zip(use_cols, row))
            b_val = str(row_dict[barcode_col]).strip().lstrip("'").strip()
            s_raw = row_dict.get(sku_col)
            s_val = "" if pd.isna(s_raw) else str(s_raw).strip().lstrip("'").strip()
            if not b_val or b_val.lower() == "nan":
                continue

            b_key = b_val.upper()
            if s_val and s_val.lower() != "nan":
                sku_map[b_key] = s_val

            art_val = "" if not art_col or pd.isna(row_dict.get(art_col)) else str(row_dict[art_col]).strip()
            desc_val = "" if not desc_col or pd.isna(row_dict.get(desc_col)) else str(row_dict[desc_col]).strip()
            cat_val = "" if not cat_col or pd.isna(row_dict.get(cat_col)) else str(row_dict[cat_col]).strip()
            hj_val = parse_number(row_dict.get(hj_col)) if hj_col else 0.0

            if "." in s_val and s_val.lower() != "nan":
                art_val = s_val.split(".", 1)[0].strip()

            existing = meta_map.get(b_key)
            if (
                existing is None
                or (existing.get("desc", "").upper() in ("", "BLANK") and desc_val.upper() not in ("", "BLANK"))
                or (existing.get("hj", 0) == 0 and hj_val > 0)
            ):
                meta_map[b_key] = {
                    "sku": s_val if s_val.lower() != "nan" else (existing.get("sku", "") if existing else ""),
                    "artikel": art_val or (existing.get("artikel", "") if existing else ""),
                    "desc": desc_val if desc_val.upper() != "BLANK" else (existing.get("desc", "") if existing else desc_val),
                    "cat": resolve_category_name(cat_val) or (existing.get("cat", "") if existing else ""),
                    "hj": hj_val if hj_val > 0 else (existing.get("hj", 0.0) if existing else 0.0),
                }

    with zipfile.ZipFile(io.BytesIO(zip_bytes), "r") as zf:
        for member in zf.namelist():
            if member.endswith("/") or "__MACOSX" in member or os.path.basename(member).startswith("~$"):
                continue
            ext = os.path.splitext(member)[1].lower()
            if ext not in (".txt", ".csv", ".xlsx", ".xls"):
                continue

            member_bytes = zf.read(member)
            try:
                if ext in (".txt", ".csv"):
                    first_line = member_bytes[:8192].decode("utf-8-sig", errors="ignore").splitlines()[0]
                    candidates = ["\t", "`", ";", "|", ","]
                    sep = max(candidates, key=lambda s: first_line.count(s))

                    for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
                        try:
                            for chunk in pd.read_csv(
                                io.BytesIO(member_bytes),
                                sep=sep,
                                dtype=str,
                                encoding=enc,
                                chunksize=50_000,
                                on_bad_lines="skip",
                            ):
                                _extract_from_df(chunk)
                            if sku_map:
                                break
                        except Exception:
                            continue
                else:
                    eng = "xlrd" if ext == ".xls" else "openpyxl"
                    xls = pd.ExcelFile(io.BytesIO(member_bytes), engine=eng)
                    for sh in xls.sheet_names:
                        df_m = pd.read_excel(xls, sheet_name=sh, dtype=str)
                        _extract_from_df(df_m)
            except Exception:
                continue

    return sku_map, meta_map




# ============================================================
# HEADER / COLUMN HELPERS
# ============================================================

def normalize_header(value):
    """Membersihkan nama header."""
    if pd.isna(value):
        return ""

    value = str(value).strip()
    value = re.sub(r"\s+", " ", value)

    return value


def canonical(value):
    """
    Menyamakan format nama kolom.

    Contoh:
        Qty POS
        QtyPOS
        qty_pos
        Qty-POS

    menjadi:
        qtypos
    """
    value = normalize_header(value).lower()

    return re.sub(
        r"[^a-z0-9]",
        "",
        value,
    )


def find_header_row(raw_df):
    """
    Deteksi otomatis baris header.
    Mencari hingga 50 baris pertama.
    """
    # Kolom opsional (mis. HM) dan alias-nya (mis. Cost)
    # tetap ikut dihitung skornya supaya baris header lebih
    # akurat terdeteksi kalau kolomnya ada, tapi tidak
    # menaikkan syarat minimal.
    alias_columns = [
        alias
        for aliases in COLUMN_ALIASES.values()
        for alias in aliases
    ]

    expected = {
        canonical(col)
        for col in REQUIRED_COLUMNS
        + OPTIONAL_COLUMNS
        + alias_columns
    }

    max_rows = min(
        len(raw_df),
        50,
    )

    best_row = None
    best_score = 0

    for row_idx in range(max_rows):
        values = [
            canonical(value)
            for value in raw_df.iloc[
                row_idx
            ].tolist()
        ]

        score = len(
            set(values) & expected
        )

        if score > best_score:
            best_score = score
            best_row = row_idx

    # Minimal kolom wajib yang harus ditemukan
    # (dikurangi toleransi 2 kolom hilang)
    minimum_required = max(
        1,
        len(REQUIRED_COLUMNS) - 2,
    )

    if best_score < minimum_required:
        return None

    return best_row


def map_standard_columns(df):
    """
    Mapping nama kolom mentah ke nama standar.
    Kalau nama kolom standar tidak ditemukan persis,
    coba cocokkan dengan alias-nya (lihat COLUMN_ALIASES).
    """
    df = df.copy()

    rename_map = {}

    for standard in REQUIRED_COLUMNS + OPTIONAL_COLUMNS:
        target = canonical(standard)

        match_col = None

        # 1. Cocokkan nama kolom standar persis
        for col in df.columns:
            if canonical(col) == target:
                match_col = col
                break

        # 2. Kalau tidak ketemu, coba alias-nya
        if match_col is None:
            for alias in COLUMN_ALIASES.get(
                standard,
                [],
            ):
                alias_target = canonical(alias)

                for col in df.columns:
                    if canonical(col) == alias_target:
                        match_col = col
                        break

                if match_col is not None:
                    break

        if match_col is not None:
            rename_map[match_col] = standard

    return df.rename(
        columns=rename_map
    )


# ============================================================
# FILE READING
# ============================================================

def read_csv_auto(file_bytes):
    """
    Membaca CSV dengan beberapa kemungkinan encoding
    dan mendeteksi header otomatis.
    """
    encodings = [
        "utf-8-sig",
        "utf-8",
        "cp1252",
        "latin1",
    ]

    last_error = None

    for encoding in encodings:
        try:
            raw = pd.read_csv(
                io.BytesIO(file_bytes),
                header=None,
                encoding=encoding,
            )

            header_row = find_header_row(raw)

            if header_row is None:
                continue

            headers = [
                normalize_header(value)
                for value in raw.iloc[
                    header_row
                ].tolist()
            ]

            df = raw.iloc[
                header_row + 1:
            ].copy()

            df.columns = headers

            return df

        except Exception as exc:
            last_error = exc

    raise ValueError(
        f"CSV tidak dapat dibaca. Error: {last_error}"
    )


def load_excel_file(
    file_bytes,
    extension,
):
    """
    Membuka Excel berdasarkan extension.
    """
    if extension == ".xls":
        engine = "xlrd"
    else:
        engine = "openpyxl"

    return pd.ExcelFile(
        io.BytesIO(file_bytes),
        engine=engine,
    )


def load_excel_sheet(
    excel,
    sheet_name,
):
    """
    Membaca sheet Excel tanpa mengasumsikan
    header berada pada baris pertama.
    """
    raw = pd.read_excel(
        excel,
        sheet_name=sheet_name,
        header=None,
    )

    header_row = find_header_row(raw)

    if header_row is None:
        raise ValueError(
            f"Header tidak ditemukan pada sheet "
            f"'{sheet_name}'."
        )

    headers = [
        normalize_header(value)
        for value in raw.iloc[
            header_row
        ].tolist()
    ]

    df = raw.iloc[
        header_row + 1:
    ].copy()

    df.columns = headers

    # Buang kolom kosong / unnamed
    valid_columns = []

    for col in df.columns:
        text = str(col).strip()

        if (
            text != ""
            and not text.lower().startswith(
                "unnamed"
            )
        ):
            valid_columns.append(col)

    df = df[
        valid_columns
    ]

    return df


# ============================================================
# NUMBER PARSING
# ============================================================

def parse_number(value):
    """
    Konversi angka secara fleksibel.

    Contoh:
        1.234
        1,234
        1.234,56
        1,234.56
        Rp 10.000
        (10.000)
    """
    if pd.isna(value):
        return 0.0

    if isinstance(
        value,
        (int, float),
    ):
        return float(value)

    text = str(value).strip()

    if text == "":
        return 0.0

    text = (
        text
        .replace("Rp", "")
        .replace("rp", "")
        .replace(" ", "")
    )

    negative = (
        text.startswith("(")
        and text.endswith(")")
    )

    if negative:
        text = text[1:-1]

    # 1.234,56 atau 1,234.56
    if (
        "." in text
        and "," in text
    ):
        if text.rfind(",") > text.rfind("."):
            # Indonesia:
            # 1.234,56
            text = (
                text
                .replace(".", "")
                .replace(",", ".")
            )
        else:
            # International:
            # 1,234.56
            text = text.replace(
                ",",
                "",
            )

    # Hanya koma
    elif "," in text:
        parts = text.split(",")

        if (
            len(parts) > 1
            and len(parts[-1]) == 3
        ):
            # 1,234
            text = text.replace(
                ",",
                "",
            )
        else:
            # 1,25
            text = text.replace(
                ",",
                ".",
            )

    # Hanya titik
    elif "." in text:
        parts = text.split(".")

        if (
            len(parts) > 1
            and len(parts[-1]) == 3
        ):
            # 1.234
            text = text.replace(
                ".",
                "",
            )

    try:
        number = float(text)
    except Exception:
        number = 0.0

    if negative:
        number = -number

    return number


def clean_numeric(series):
    return series.map(
        parse_number
    ).fillna(0)


# ============================================================
# DATA CLEANING
# ============================================================

def prepare_data(df):
    """
    Cleaning data dan kalkulasi kolom turunan.
    """
    df = df.copy()

    # Hapus baris yang seluruhnya kosong
    df = df.dropna(
        how="all"
    ).reset_index(drop=True)

    # Standardisasi kolom
    df = map_standard_columns(
        df
    )

    missing = [
        col
        for col in REQUIRED_COLUMNS
        if col not in df.columns
    ]

    if missing:
        raise ValueError(
            "Kolom wajib tidak ditemukan: "
            + ", ".join(missing)
        )

    # Text columns
    text_columns = [
        "OpnameNo",
        "Date",
        "Loc",
        "Golongan",
        "Artikel",
        "Barcode",
    ]

    for col in text_columns:
        df[col] = (
            df[col]
            .fillna("")
            .astype(str)
            .str.strip()
        )

    # Baris tanpa Barcode bukan baris data SO yang valid
    # (mis. baris subtotal ikutan dari file sumber) --
    # diabaikan sepenuhnya, tidak dihitung ke mana pun.
    df = df[
        df["Barcode"] != ""
    ].reset_index(drop=True)

    # HM opsional: kalau tidak ada di file, isi 0
    if "HM" not in df.columns:
        df["HM"] = 0.0

    # Numeric columns
    for col in [
        "Qty POS",
        "Qty Fisik",
        "Price",
        "HM",
    ]:
        df[col] = clean_numeric(
            df[col]
        )

        # Remark optional
    if "Remark" not in df.columns:
        df["Remark"] = ""

    df["Remark"] = (
        df["Remark"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # SKU optional (diisi dari file mentah atau Master ZIP)
    if "SKU" not in df.columns:
        df["SKU"] = ""

    df["SKU"] = (
        df["SKU"]
        .fillna("")
        .astype(str)
        .str.strip()
    )

    # Lokasi Scan optional (diisi dari hasil Konsolidasi Excel)
    if "Lokasi Scan" not in df.columns:
        df["Lokasi Scan"] = ""

    # ========================================================
    # CALCULATIONS
    # ========================================================

    df["Selisih"] = (
        df["Qty Fisik"]
        - df["Qty POS"]
    )

    df["Total"] = (
        df["Selisih"]
        * df["Price"]
    )

    df["Total HM"] = (
        df["Selisih"]
        * df["HM"]
    )

    # Rounding
    df["Qty POS"] = df[
        "Qty POS"
    ].round(6)

    df["Qty Fisik"] = df[
        "Qty Fisik"
    ].round(6)

    df["Selisih"] = df[
        "Selisih"
    ].round(6)

    df["Price"] = df[
        "Price"
    ].round(2)

    df["HM"] = df[
        "HM"
    ].round(2)

    df["Total"] = df[
        "Total"
    ].round(2)

    df["Total HM"] = df[
        "Total HM"
    ].round(2)

    return df


# ============================================================
# BUSINESS LOGIC
# ============================================================

def is_shopbag(row):
    """
    SHOPBAG:
    Golongan atau Artikel mengandung salah satu keyword.
    """
    golongan = str(
        row["Golongan"]
    ).lower()

    artikel = str(
        row["Artikel"]
    ).lower()

    for keyword in SHOPBAG_KEYWORDS:
        keyword = keyword.lower()

        if (
            keyword in golongan
            or keyword in artikel
        ):
            return True

    return False


def is_gaudi_df(df):
    """True kalau data ini milik brand Gaudi (dilihat dari Loc)."""

    if "Loc" not in df.columns or len(df) == 0:
        return False

    locs = df["Loc"].astype(str).str.strip()

    return bool(locs.isin(GAUDI_LOCATION_CODES).mean() >= 0.5)


def is_uniform(row):
    """
    UNIFORM (khusus Gaudi): Golongan atau Artikel (SKU)
    memuat kata "UNF", mis. Artikel "2F20-UNF2-001" atau
    Golongan "UNF".
    """
    return bool(
        UNIFORM_PATTERN.search(str(row["Golongan"]))
        or UNIFORM_PATTERN.search(str(row["Artikel"]))
    )


def get_categories(df):
    """
    Daftar kategori yang dipakai untuk data ini. Brand Gaudi
    (dikenali dari Loc) memakai CATEGORIES_GAUDI (ada UNIFORM)
    di semua jenis laporan; brand lain memakai CATEGORIES.
    """
    if is_gaudi_df(df):
        return CATEGORIES_GAUDI

    return CATEGORIES


def barcode_number(barcode):
    """Angka di dalam barcode (mis. H00000038287 -> 38287)."""

    digits = re.sub(r"\D", "", str(barcode))

    return int(digits) if digits else None


# Batas target untuk pencarian "satu baris ditutup beberapa baris"
# (supaya pencarian tetap cepat pada data yang tidak biasa).
MAX_COVER_TARGET = 500


def min_distance_cover(target, items):
    """
    Dari items = [(index, bobot, jarak), ...] pilih sebagian yang
    jumlah bobotnya PERSIS sama dengan target, dengan total jarak
    barcode paling kecil.

    Return: list index yang dipilih, atau None kalau tidak ada
    kombinasi yang pas.
    """

    n = len(items)

    inf = float("inf")

    table = [
        [inf] * (target + 1)
        for _ in range(n + 1)
    ]

    table[0][0] = 0

    for i in range(1, n + 1):
        _, weight, dist = items[i - 1]

        for j in range(target + 1):
            best = table[i - 1][j]

            if j >= weight:
                taken = table[i - 1][j - weight] + dist

                if taken < best:
                    best = taken

            table[i][j] = best

    if table[n][target] == inf:
        return None

    chosen = []

    j = target

    for i in range(n, 0, -1):
        if table[i][j] != table[i - 1][j]:
            idx, weight, _ = items[i - 1]

            chosen.append(idx)

            j -= weight

    return chosen


def _is_whole_number(value):
    return abs(value - round(value)) < 1e-9


def cover_rows_with_several(group, used):
    """
    Langkah 2 TERTUKAR SEBAGIAN: satu baris selisih besar
    (mis. -3) ditutup oleh beberapa baris berlawanan yang
    jumlahnya PERSIS sama (mis. tiga baris +1). Baris tetap utuh,
    tidak dipecah. Berlaku dua arah (minus ditutup plus, atau
    plus ditutup minus).

    Urutan: baris dengan selisih terbesar dulu; kalau sama besar,
    yang total jarak barcode-nya paling dekat.

    `used` diisi index baris yang terpakai. Return: index baris
    yang masuk TERTUKAR.
    """

    far = 10 ** 12

    paired = []

    while True:
        best = None

        for b_idx, b_row in group.iterrows():
            if b_idx in used:
                continue

            b_sel = b_row["Selisih"]

            if not _is_whole_number(b_sel):
                continue

            magnitude = int(round(abs(b_sel)))

            if magnitude < 2 or magnitude > MAX_COVER_TARGET:
                continue

            b_num = barcode_number(b_row["Barcode"])

            items = []

            available = 0

            for o_idx, o_row in group.iterrows():
                if o_idx in used or o_idx == b_idx:
                    continue

                o_sel = o_row["Selisih"]

                # harus berlawanan tanda dan bilangan bulat
                if o_sel * b_sel >= 0:
                    continue

                if not _is_whole_number(o_sel):
                    continue

                weight = int(round(abs(o_sel)))

                if weight >= magnitude:
                    continue

                o_num = barcode_number(o_row["Barcode"])

                dist = (
                    abs(b_num - o_num)
                    if b_num is not None and o_num is not None
                    else far
                )

                items.append((o_idx, weight, dist))

                available += weight

            if available < magnitude:
                continue

            items.sort(key=lambda it: (it[2], str(it[0])))

            chosen = min_distance_cover(magnitude, items)

            if chosen is None:
                continue

            dist_by_idx = {it[0]: it[2] for it in items}

            cost = sum(dist_by_idx[c] for c in chosen)

            key = (-magnitude, cost, str(b_idx))

            if best is None or key < best[0]:
                best = (key, b_idx, chosen)

        if best is None:
            break

        _, b_idx, chosen = best

        used.add(b_idx)

        used.update(chosen)

        paired.append(b_idx)

        paired.extend(chosen)

    return paired


def find_exchanged_pairs(df):
    """
    TERTUKAR SEBAGIAN.

    Dalam satu Artikel yang total selisihnya TIDAK 0, kadang ada
    baris minus dan baris plus yang saling menutup -- barcode-nya
    tertukar, sisanya baru selisih sungguhan. Fungsi ini
    memasangkan baris-baris itu, dalam dua langkah:

      1. Pasangan sama besar: baris minus dan plus yang nilainya
         persis berlawanan (-1 dengan +1, -2 dengan +2, dst.).
         Kalau ada beberapa kandidat, dipilih barcode yang
         nomornya paling dekat (mis. ...38287 dengan ...38286).

      2. Satu baris ditutup beberapa baris: baris selisih besar
         (mis. -3) ditutup beberapa baris berlawanan yang
         jumlahnya persis sama (mis. tiga baris +1); berlaku dua
         arah. Lihat cover_rows_with_several.

    Aturan umum:
      - hanya Artikel yang SAMA PERSIS dan baris yang belum
        punya kategori (bukan SHOPBAG / UNIFORM / TERTUKAR),
      - baris selalu utuh, tidak dipecah,
      - sisa baris yang tidak berpasangan tetap MINUS / PLUS.

    Return: daftar index baris yang masuk TERTUKAR.
    """

    candidates = df[
        (df["Kategori"] == "")
        & (df["Selisih"] != 0)
    ]

    has_minus = set(
        candidates.loc[
            candidates["Selisih"] < 0,
            "Artikel",
        ]
    )

    has_plus = set(
        candidates.loc[
            candidates["Selisih"] > 0,
            "Artikel",
        ]
    )

    both_signs = has_minus & has_plus

    if not both_signs:
        return []

    far = float("inf")

    paired_index = []

    for artikel, group in candidates[
        candidates["Artikel"].isin(both_signs)
    ].groupby("Artikel"):

        minus_rows = group[group["Selisih"] < 0]
        plus_rows = group[group["Selisih"] > 0]

        used = set()

        # ---- Langkah 1: pasangan sama besar ----

        options = []

        for m_idx, m_row in minus_rows.iterrows():
            m_num = barcode_number(m_row["Barcode"])

            for p_idx, p_row in plus_rows.iterrows():
                if abs(m_row["Selisih"] + p_row["Selisih"]) > 1e-6:
                    continue

                p_num = barcode_number(p_row["Barcode"])

                distance = (
                    abs(m_num - p_num)
                    if m_num is not None and p_num is not None
                    else far
                )

                options.append(
                    (distance, m_idx, p_idx)
                )

        options.sort(
            key=lambda o: (o[0], str(o[1]), str(o[2]))
        )

        for _, m_idx, p_idx in options:
            if m_idx in used or p_idx in used:
                continue

            used.add(m_idx)
            used.add(p_idx)

            paired_index.extend([m_idx, p_idx])

        # ---- Langkah 2: satu baris ditutup beberapa baris ----

        paired_index.extend(
            cover_rows_with_several(group, used)
        )

    return paired_index


def categorize(df, uniform=False):
    """
    Prioritas:

    0. UNIFORM  (hanya kalau uniform=True, format Gaudi;
       tidak ikut deduct)
    1. SHOPBAG
    2. TERTUKAR (total selisih satu Artikel = 0, atau
       baris minus/plus yang saling menutup dalam satu
       Artikel: pasangan sama besar, atau satu baris ditutup
       beberapa baris; lihat find_exchanged_pairs)
    3. MINUS
    4. PLUS
    5. KLOP
    """
    df = df.copy()

    df["Kategori"] = ""

    # ========================================================
    # 0. UNIFORM (khusus Gaudi) -- sebelum SHOPBAG karena
    #    keyword SHOPBAG ("SB", "LB", "Bag", ...) cukup longgar
    #    dan bisa ikut menangkap kode SKU uniform.
    # ========================================================

    if uniform and len(df):
        uniform_mask = df.apply(
            is_uniform,
            axis=1,
        )

        df.loc[
            uniform_mask,
            "Kategori",
        ] = "UNIFORM"

    # ========================================================
    # 1. SHOPBAG
    # ========================================================

    shopbag_mask = df.apply(
        is_shopbag,
        axis=1,
    )

    df.loc[
        shopbag_mask,
        "Kategori",
    ] = "SHOPBAG"

    # ========================================================
    # 2. TERTUKAR
    # ========================================================

    remaining = (
        df["Kategori"] == ""
    )

    # TERTUKAR: total Selisih per Artikel harus 0
    # (saling menutupi), bukan sekadar ada baris minus
    # dan plus dalam satu Artikel.
    article_totals = (
        df.loc[remaining]
        .groupby("Artikel")[
            "Selisih"
        ]
        .sum()
    )

    exchanged_articles = (
        article_totals[
            article_totals.abs()
            < 1e-6
        ].index
    )

    tertukar_mask = (
        (df["Kategori"] == "")
        & df["Artikel"].isin(
            exchanged_articles
        )
        & (df["Selisih"] != 0)
    )

    df.loc[
        tertukar_mask,
        "Kategori",
    ] = "TERTUKAR"

    # Tertukar sebagian: baris minus/plus yang saling menutup
    # dalam satu Artikel yang total selisihnya tidak 0 (pasangan
    # sama besar, atau satu baris ditutup beberapa baris).
    # Sisa baris yang tidak berpasangan tetap MINUS / PLUS.
    paired_index = find_exchanged_pairs(df)

    if paired_index:
        df.loc[
            paired_index,
            "Kategori",
        ] = "TERTUKAR"

    # ========================================================
    # 3. MINUS
    # ========================================================

    minus_mask = (
        (df["Kategori"] == "")
        & (df["Selisih"] < 0)
    )

    df.loc[
        minus_mask,
        "Kategori",
    ] = "MINUS"

    # ========================================================
    # 4. PLUS
    # ========================================================

    plus_mask = (
        (df["Kategori"] == "")
        & (df["Selisih"] > 0)
    )

    df.loc[
        plus_mask,
        "Kategori",
    ] = "PLUS"

    # ========================================================
    # 5. KLOP
    # ========================================================

    klop_mask = (
        (df["Kategori"] == "")
        & (df["Selisih"] == 0)
    )

    df.loc[
        klop_mask,
        "Kategori",
    ] = "KLOP"

    # ========================================================
    # REMARK
    # ========================================================
    # Default: nama kategori (Klop/Tertukar/Minus/Plus).
    # Khusus SHOPBAG, ikuti tanda Selisih (Minus/Plus/Klop)
    # karena SHOPBAG sendiri bisa berisi selisih apa saja.

    def get_remark(row):
        category = row["Kategori"]
        selisih = row["Selisih"]

        if category in ("SHOPBAG", "UNIFORM"):
            if selisih < 0:
                return "Minus"

            if selisih > 0:
                return "Plus"

            return "Klop"

        return category.capitalize()

    df["Remark"] = df.apply(
        get_remark,
        axis=1,
    )

    return df


# ============================================================
# SUMMARY
# ============================================================

def create_summary(df, categories=None):
    rows = []

    for category in (categories or CATEGORIES):
        part = df[
            df["Kategori"]
            == category
        ]

        rows.append(
            {
                "Kategori": category,
                "Qty Fisik": part[
                    "Qty Fisik"
                ].sum(),
                "Qty POS": part[
                    "Qty POS"
                ].sum(),
                "Selisih": part[
                    "Selisih"
                ].sum(),
                "Nilai Selisih (Rp)": part[
                    "Total"
                ].sum(),
                "HM": part[
                    "HM"
                ].sum(),
                "Total HM": part[
                    "Total HM"
                ].sum(),
            }
        )

    # Grand Total
    rows.append(
        {
            "Kategori": "GRAND TOTAL",
            "Qty Fisik": df[
                "Qty Fisik"
            ].sum(),
            "Qty POS": df[
                "Qty POS"
            ].sum(),
            "Selisih": df[
                "Selisih"
            ].sum(),
            "Nilai Selisih (Rp)": df[
                "Total"
            ].sum(),
            "HM": df[
                "HM"
            ].sum(),
            "Total HM": df[
                "Total HM"
            ].sum(),
        }
    )

    return pd.DataFrame(
        rows
    )


def get_metadata(df):
    def first_value(column):
        values = (
            df[column]
            .dropna()
            .astype(str)
            .str.strip()
        )

        values = values[
            values != ""
        ]

        if len(values):
            return values.iloc[0]

        return ""

    return {
        "Loc": first_value("Loc"),
        "Date": first_value("Date"),
        "OpnameNo": first_value(
            "OpnameNo"
        ),
    }


# ============================================================
# EXCEL STYLE FUNCTIONS
# ============================================================

def apply_number_format(
    cell,
    money=False,
    value=None,
):
    """
    Format angka konsisten dengan section
    NOTE / PERHITUNGAN DEDUCT:

    - money=True  -> pakai prefix "Rp"
                      (mis. -Rp26.404 / Rp0 / Rp500.000)
    - money=False -> angka polos
                      (mis. -12 / 0 / 17)

    Nilai negatif otomatis ditampilkan warna merah -- ini
    ditulis lewat kode warna di number_format ([Red] pada
    bagian negatif), bukan lewat font statis. Jadi warnanya
    "hidup": kalau selnya berisi rumus dan Qty Fisik/Qty POS
    diedit manual di Excel sampai hasilnya berubah tanda,
    Excel otomatis mewarnai ulang (merah/hitam) tanpa perlu
    dibuka & disimpan ulang lewat Python.

    Parameter `value` sudah tidak dipakai untuk menentukan
    warna (Excel yang menentukan sendiri dari hasil rumus),
    tapi tetap diterima supaya pemanggil lama tidak perlu
    diubah.
    """

    if money:
        cell.number_format = (
            '"Rp"#,##0;[Red]-"Rp"#,##0;"Rp"0'
        )
    else:
        cell.number_format = "#,##0;[Red]-#,##0;0"


def apply_border(
    cell,
    left=None,
    right=None,
    top=None,
    bottom=None,
):
    """
    Mempertahankan border lain ketika
    mengubah satu sisi border.
    """
    old = cell.border

    cell.border = Border(
        left=left or old.left,
        right=right or old.right,
        top=top or old.top,
        bottom=bottom or old.bottom,
    )


def style_summary_header(
    ws,
    row,
    start_col,
    include_hm=True,
):
    headers = [
        "Kategori",
        "Qty Fisik",
        "Qty POS",
        "Selisih",
        "Nilai Selisih (Rp)",
    ]

    if include_hm:
        headers += [
            "HM",
            "Total HM",
        ]

    for offset, header in enumerate(
        headers
    ):
        cell = ws.cell(
            row=row,
            column=start_col + offset,
            value=header,
        )

        is_hm = header in [
            "HM",
            "Total HM",
        ]

        cell.fill = PatternFill(
            "solid",
            fgColor=(
                YELLOW
                if is_hm
                else NAVY
            ),
        )

        cell.font = Font(
            bold=True,
            color=(
                BLACK
                if is_hm
                else WHITE
            ),
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        cell.border = Border(
            left=THIN_GRAY,
            right=THIN_GRAY,
            top=THIN_GRAY,
            bottom=THIN_GRAY,
        )


def style_detail_header(
    ws,
    row,
    columns=None,
):
    if columns is None:
        columns = DETAIL_COLUMNS

    for col_idx, header in enumerate(
        columns,
        start=1,
    ):
        cell = ws.cell(
            row=row,
            column=col_idx,
            value=header,
        )

        is_hm = header in [
            "HM",
            "Total HM",
        ] or str(header).startswith("SO Mandiri")

        cell.fill = PatternFill(
            "solid",
            fgColor=(
                YELLOW
                if is_hm
                else NAVY
            ),
        )

        cell.font = Font(
            bold=True,
            color=(
                BLACK
                if is_hm
                else WHITE
            ),
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        cell.border = Border(
            left=THIN_GRAY,
            right=THIN_GRAY,
            top=THIN_GRAY,
            bottom=THIN_GRAY,
        )


def compute_category_layout(
    df,
    start_row=9,
    categories=None,
):
    """
    Hitung posisi baris (data_start_row, data_end_row,
    subtotal_row) untuk tiap kategori di tabel detail,
    SEBELUM tabel detailnya ditulis. Dipakai supaya tabel
    summary di atas bisa merujuk (via rumus) ke baris
    SUBTOTAL / data di tabel detail, sesuai urutan
    penulisan yang dipakai di create_final_excel.
    """

    layout = {}

    row_cursor = start_row

    for category in (categories or CATEGORIES):

        part_len = len(
            df[
                df["Kategori"]
                == category
            ]
        )

        title_row = row_cursor
        header_row = row_cursor + 1
        data_start_row = (
            header_row + 1
        )
        subtotal_row = (
            data_start_row
            + part_len
        )

        layout[category] = {
            "title_row": title_row,
            "header_row": header_row,
            "data_start_row": data_start_row,
            "data_end_row": (
                subtotal_row - 1
            ),
            "subtotal_row": subtotal_row,
            "part_len": part_len,
        }

        row_cursor = (
            subtotal_row + 2
        )

    return layout


# ============================================================
# CREATE FINAL EXCEL
# ============================================================

def create_final_excel(
    df,
    metadata,
    summary,
    penalty_percent,
    compensation,
    compensation_note="",
    include_hm=True,
    report_stage=None,
    categories=None,
    scan_rows=None,
    prev_so_col=None,
):
    """
    Membuat workbook FINAL.

    scan_rows (opsional) = data REKAP SHEET hasil Konsolidasi Excel;
    kalau diisi, workbook mendapat sheet tambahan "SCAN".

    report_stage menentukan judul laporan & nama sheet:
      "Sementara" -> LAPORAN ANALISA SEMENTARA / ANALISA SEMENTARA
      "Final"     -> LAPORAN ANALISA FINAL / FINAL
      "Mandiri"   -> LAPORAN ANALISA SO MANDIRI / ANALISA SO MANDIRI
    Kalau None: Final bila include_hm, selain itu Mandiri.

    include_hm=True   -> SO Final (Tim Audit): lengkap
                          dengan kolom HM/Total HM dan
                          section NOTE/PERHITUNGAN DEDUCT.
    include_hm=False  -> SO Mandiri (Toko): kolom HM dan
                          Total HM serta section
                          NOTE/PERHITUNGAN DEDUCT dihilangkan
                          sepenuhnya (bukan cuma disembunyikan).
    """

    categories = categories or CATEGORIES

    # Daftar kolom detail yang benar-benar dipakai di
    # workbook ini (dipakai untuk semua indeks kolom di
    # bawah supaya SO Mandiri otomatis "menggeser" kolom
    # setelah HM/Total HM dihilangkan).
    detail_columns = (
        DETAIL_COLUMNS
        if include_hm
        else [
            col
            for col in DETAIL_COLUMNS
            if col
            not in (
                "HM",
                "Total HM",
            )
        ]
    )

    if prev_so_col and prev_so_col in df.columns:
        rem_pos = detail_columns.index("Remark") + 1
        extra_compare_cols = [prev_so_col]
        if report_stage == "Mandiri":
            extra_compare_cols.append("Feedback")

        detail_columns = (
            detail_columns[:rem_pos]
            + extra_compare_cols
            + detail_columns[rem_pos:]
        )

    if report_stage is None:
        report_stage = "Final" if include_hm else "Mandiri"

    # Format khusus Gaudi untuk laporan SEMENTARA: kolom Total HM
    # disembunyikan (datanya tetap ada karena dipakai rumus NOTE /
    # deduct).
    #
    # Urutan kolom detail (Barcode, Golongan, Artikel, Price, ...)
    # diatur di DETAIL_COLUMNS dan berlaku untuk semua laporan.
    # Semua rumus memakai nama kolom (col_letter), jadi urutan
    # kolom boleh berubah tanpa mengubah perhitungan deduct.
    gaudi_sementara = (
        report_stage == "Sementara"
        and is_gaudi_df(df)
    )

    stage_titles = {
        "Sementara": (
            "LAPORAN ANALISA SEMENTARA",
            "ANALISA SEMENTARA",
        ),
        "Final": (
            "LAPORAN ANALISA FINAL",
            "FINAL",
        ),
        "Mandiri": (
            "LAPORAN ANALISA SO MANDIRI",
            "ANALISA SO MANDIRI",
        ),
    }

    report_title, sheet_title = stage_titles.get(
        report_stage,
        stage_titles["Final"],
    )

    wb = Workbook()

    ws = wb.active
    ws.title = sheet_title

    ws.sheet_view.showGridLines = False

    # Grouping baris (untuk fitur hide/unhide KATEGORI: KLOP)
    # ditampilkan dengan tombol +/- di BAWAH baris yang
    # dikelompokkan (persis di atas baris SUBTOTAL-nya).
    ws.sheet_properties.outlinePr.summaryBelow = (
        True
    )

    # Posisi baris tiap kategori di tabel detail (dihitung
    # di awal, sebelum ditulis), dipakai supaya tabel
    # summary di atas bisa merujuk via rumus.
    category_layout = compute_category_layout(
        df,
        categories=categories,
    )

    # Huruf kolom Excel untuk setiap nama kolom di
    # DETAIL_COLUMNS, dipakai untuk menulis rumus.
    col_letter = {
        name: get_column_letter(idx)
        for idx, name in enumerate(
            detail_columns,
            start=1,
        )
    }

    # ========================================================
    # HEADER METADATA A-C
    # ========================================================

    ws.merge_cells("A1:C1")

    ws["A1"] = report_title

    ws["A1"].font = Font(
        bold=True,
        size=15,
        color=NAVY,
    )

    ws["A1"].alignment = Alignment(
        vertical="center"
    )

    raw_upload_date = metadata.get("UploadDate") or metadata.get("Date", "")
    so_date_plus_one = metadata.get("Date", "")


    metadata_fields = [
        (
            "Lokasi / Loc",
            format_location_label(
                metadata["Loc"]
            ),
        ),
        (
            "Tanggal Upload",
            format_tanggal_short(raw_upload_date),
        ),
        (
            "Tanggal SO",
            format_tanggal_short(so_date_plus_one),
        ),
        ("No. Opname", metadata["OpnameNo"]),
    ]

    for offset, (label, value) in enumerate(metadata_fields):
        row = 2 + offset

        label_cell = ws.cell(
            row=row,
            column=1,
            value=label,
        )

        # Custom format supaya titik dua (:) di setiap
        # baris sejajar, walau panjang teks labelnya beda.
        label_cell.number_format = (
            '@* ":"'
        )

        label_cell.font = Font(
            bold=True,
        )

        label_cell.alignment = Alignment(
            vertical="center"
        )

        label_cell.fill = PatternFill(
            "solid",
            fgColor=LIGHT_GRAY,
        )

        # Kolom C ikut diberi warna sebelum di-merge
        # dengan kolom B (nilai)
        ws.cell(
            row=row,
            column=3,
        ).fill = PatternFill(
            "solid",
            fgColor=LIGHT_GRAY,
        )

        # Value dipisah ke kolom B:C (merge biar muat)
        ws.merge_cells(
            start_row=row,
            start_column=2,
            end_row=row,
            end_column=3,
        )

        value_cell = ws.cell(
            row=row,
            column=2,
            value=value,
        )

        value_cell.font = Font(
            bold=True,
        )

        value_cell.alignment = Alignment(
            vertical="center"
        )

        value_cell.fill = PatternFill(
            "solid",
            fgColor=LIGHT_GRAY,
        )

    # ========================================================
    # SUMMARY TABLE D-J
    # ========================================================

    summary_start_col = 5
    summary_header_row = 1

    style_summary_header(
        ws,
        summary_header_row,
        summary_start_col,
        include_hm,
    )

    # Field summary (nama kolom di DataFrame `summary`) dan
    # field detail (nama kolom di DETAIL_COLUMNS) untuk
    # offset 1..6, urutannya harus sama persis.
    summary_record_fields = [
        "Qty Fisik",
        "Qty POS",
        "Selisih",
        "Nilai Selisih (Rp)",
    ]

    summary_detail_fields = [
        "Qty Fisik",
        "Qty POS",
        "Selisih",
        "Total",
    ]

    if include_hm:
        summary_record_fields += [
            "HM",
            "Total HM",
        ]

        summary_detail_fields += [
            "HM",
            "Total HM",
        ]

    summary_row_start = 2
    summary_row_end = (
        summary_row_start
        + len(categories)
        - 1
    )

    for excel_row, (
        _,
        record,
    ) in enumerate(
        summary.iterrows(),
        start=2,
    ):
        category_name = record[
            "Kategori"
        ]

        is_grand_total = (
            category_name
            == "GRAND TOTAL"
        )

        # Kolom Kategori (label)
        label_cell = ws.cell(
            row=excel_row,
            column=summary_start_col,
            value=category_name,
        )

        label_cell.border = Border(
            left=THIN_GRAY,
            right=THIN_GRAY,
            top=THIN_GRAY,
            bottom=THIN_GRAY,
        )

        label_cell.font = Font(
            bold=True
        )

        if is_grand_total:
            label_cell.fill = PatternFill(
                "solid",
                fgColor=LIGHT_GRAY,
            )

        for idx in range(
            len(
                summary_record_fields
            )
        ):
            offset = idx + 1

            record_field = (
                summary_record_fields[
                    idx
                ]
            )

            detail_field = (
                summary_detail_fields[
                    idx
                ]
            )

            raw_value = record[
                record_field
            ]

            if is_grand_total:
                # GRAND TOTAL = jumlah baris kategori
                # di atasnya (dalam tabel summary
                # sendiri).
                summary_letter = (
                    get_column_letter(
                        summary_start_col
                        + offset
                    )
                )

                formula = (
                    f"=SUM({summary_letter}"
                    f"{summary_row_start}:"
                    f"{summary_letter}"
                    f"{summary_row_end})"
                )

            else:
                layout = category_layout[
                    category_name
                ]

                letter = col_letter[
                    detail_field
                ]

                if detail_field == "HM":
                    # Subtotal HM sengaja tidak
                    # ditulis di tabel detail
                    # (rate per unit, bukan nilai
                    # yang dijumlahkan), jadi
                    # dihitung langsung dari
                    # rentang baris datanya.
                    if (
                        layout[
                            "part_len"
                        ]
                        > 0
                    ):
                        formula = (
                            f"=SUM({letter}"
                            f"{layout['data_start_row']}:"
                            f"{letter}"
                            f"{layout['data_end_row']})"
                        )
                    else:
                        formula = (
                            raw_value
                        )
                else:
                    # Field lain sudah punya sel
                    # SUBTOTAL di tabel detail,
                    # tinggal dirujuk.
                    formula = (
                        f"={letter}"
                        f"{layout['subtotal_row']}"
                    )

            cell = ws.cell(
                row=excel_row,
                column=summary_start_col
                + offset,
                value=formula,
            )

            cell.border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=THIN_GRAY,
            )

            apply_number_format(
                cell,
                money=offset
                in [4, 5, 6],
                # Rumus tidak bisa dibaca tandanya
                # langsung, jadi pakai nilai asli
                # hasil hitung Python.
                value=raw_value,
            )

            if is_grand_total:
                is_negative = (
                    isinstance(
                        raw_value,
                        (int, float),
                    )
                    and raw_value < 0
                )

                cell.font = Font(
                    bold=True,
                    color=(
                        RED
                        if is_negative
                        else None
                    ),
                )

                cell.fill = PatternFill(
                    "solid",
                    fgColor=LIGHT_GRAY,
                )

                apply_border(
                    cell,
                    bottom=DOUBLE_BLACK,
                )

        if is_grand_total:
            apply_border(
                label_cell,
                bottom=DOUBLE_BLACK,
            )

    # ========================================================
    # DETAIL TABLE
    # ========================================================

    current_row = 9

    for category in categories:

        part = df[
            df["Kategori"]
            == category
        ].copy()

        # ----------------------------------------------------
        # CATEGORY TITLE
        # ----------------------------------------------------

        ws.merge_cells(
            start_row=current_row,
            start_column=1,
            end_row=current_row,
            end_column=len(
                detail_columns
            ),
        )

        title_cell = ws.cell(
            row=current_row,
            column=1,
            value=(
                f"KATEGORI: {category}"
            ),
        )

        title_cell.font = Font(
            bold=True,
            size=12,
            color=NAVY,
        )

        title_cell.fill = PatternFill(
            "solid",
            fgColor=LIGHT_BLUE,
        )

        title_cell.alignment = Alignment(
            vertical="center"
        )

        current_row += 1

        # ----------------------------------------------------
        # DETAIL HEADER
        # ----------------------------------------------------

        style_detail_header(
            ws,
            current_row,
            detail_columns,
        )

        current_row += 1

        # ----------------------------------------------------
        # DETAIL DATA
        # ----------------------------------------------------

        data_start_row = current_row

        for _, source in part.iterrows():

            for col_idx, column in enumerate(
                detail_columns,
                start=1,
            ):
                value = source.get(
                    column,
                    "",
                )

                # Jangan tulis NaN
                if pd.isna(value):
                    value = ""

                # Kolom hasil kalkulasi ditulis sebagai
                # rumus Excel (bukan angka statis) supaya
                # bisa diaudit langsung dari file.
                formula = None

                if column == "Selisih":
                    formula = (
                        f"={col_letter['Qty Fisik']}"
                        f"{current_row}-"
                        f"{col_letter['Qty POS']}"
                        f"{current_row}"
                    )

                elif column == "Total":
                    formula = (
                        f"={col_letter['Selisih']}"
                        f"{current_row}*"
                        f"{col_letter['Price']}"
                        f"{current_row}"
                    )

                elif column == "Total HM":
                    formula = (
                        f"={col_letter['Selisih']}"
                        f"{current_row}*"
                        f"{col_letter['HM']}"
                        f"{current_row}"
                    )

                elif (
                    column == "Remark"
                    and category != "TERTUKAR"
                ):
                    # Ikuti tanda Selisih secara live: kalau
                    # Qty Fisik/Qty POS diedit manual di Excel,
                    # status Remark otomatis ikut berubah.
                    # Khusus TERTUKAR dibiarkan teks statis
                    # karena statusnya bukan ditentukan dari
                    # tanda Selisih baris itu sendiri.
                    selisih_ref = (
                        f"{col_letter['Selisih']}"
                        f"{current_row}"
                    )
                    formula = (
                        f'=IF({selisih_ref}<0,"Minus",'
                        f'IF({selisih_ref}>0,"Plus","Klop"))'
                    )

                cell = ws.cell(
                    row=current_row,
                    column=col_idx,
                    value=(
                        formula
                        if formula
                        is not None
                        else value
                    ),
                )

                cell.border = Border(
                    left=THIN_GRAY,
                    right=THIN_GRAY,
                    top=THIN_GRAY,
                    bottom=THIN_GRAY,
                )

                cell.alignment = Alignment(
                    vertical="center",
                    wrap_text=False,
                )

                if column in [
                    "Price",
                    "Qty Fisik",
                    "Qty POS",
                    "Selisih",
                    "Total",
                    "HM",
                    "Total HM",
                ]:
                    apply_number_format(
                        cell,
                        money=column in [
                            "Price",
                            "Total",
                            "HM",
                            "Total HM",
                        ],
                        # Sel Selisih/Total/Total HM
                        # berisi rumus (string), jadi warna
                        # merah ditentukan dari nilai asli
                        # yang sudah dihitung Python.
                        value=value,
                    )

            current_row += 1

        # ----------------------------------------------------
        # HIDE BARIS DATA KHUSUS KATEGORI KLOP
        # (bisa ditampilkan lagi dengan klik tombol +
        # atau unhide manual di Excel)
        # ----------------------------------------------------

        if (
            category == "KLOP"
            and len(part) > 0
        ):
            for hidden_row in range(
                data_start_row,
                current_row,
            ):
                ws.row_dimensions[
                    hidden_row
                ].outlineLevel = 1

                ws.row_dimensions[
                    hidden_row
                ].hidden = True

        # ----------------------------------------------------
        # SUBTOTAL
        # ----------------------------------------------------

        subtotal_row = current_row

        ws.cell(
            row=subtotal_row,
            column=1,
            value="SUBTOTAL",
        )

        subtotal_fields = [
            "Qty Fisik",
            "Qty POS",
            "Selisih",
            "Total",
        ]

        if include_hm:
            subtotal_fields.append(
                "Total HM"
            )

        subtotal_map = {
            detail_columns.index(
                field
            )
            + 1: field
            for field in subtotal_fields
        }

        # Style semua cell subtotal
        for col_idx in range(
            1,
            len(detail_columns) + 1,
        ):
            cell = ws.cell(
                row=subtotal_row,
                column=col_idx,
            )

            cell.fill = PatternFill(
                "solid",
                fgColor=LIGHT_GRAY,
            )

            cell.font = Font(
                bold=True
            )

            cell.border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=DOUBLE_BLACK,
            )

        # Isi subtotal
        has_data_rows = (
            len(part) > 0
        )

        sum_start = data_start_row
        sum_end = current_row - 1

        for col_idx, source_col in subtotal_map.items():

            numeric_value = part[
                source_col
            ].sum()

            letter = col_letter[
                source_col
            ]

            if has_data_rows:
                formula = (
                    f"=SUM({letter}"
                    f"{sum_start}:"
                    f"{letter}"
                    f"{sum_end})"
                )
            else:
                # Tidak ada baris data,
                # tulis 0 langsung
                formula = 0

            cell = ws.cell(
                row=subtotal_row,
                column=col_idx,
                value=formula,
            )

            apply_number_format(
                cell,
                money=source_col in [
                    "Total",
                    "Total HM",
                ],
                # Rumus SUM tidak bisa dibaca
                # tandanya langsung, jadi pakai
                # nilai asli hasil hitung Python.
                value=numeric_value,
            )

        current_row += 2

    # ========================================================
    # NOTE / DEDUCT
    # ========================================================

    # SO Mandiri (include_hm=False): section ini dihilangkan
    # sepenuhnya, bukan cuma disembunyikan.
    if include_hm:
        def apply_rupiah_format(cell):
            """
            Format khusus untuk section NOTE/PERHITUNGAN DEDUCT:
            -Rp26.404 / Rp0 / Rp500.000, merah otomatis untuk
            nilai negatif (kode warna di number_format, jadi
            tetap ikut berubah walau sel berisi rumus dan
            hasilnya diedit ulang di Excel).
            """
            cell.number_format = (
                '"Rp"#,##0;[Red]-"Rp"#,##0;"Rp"0'
            )

        note_start = current_row + 1

        ws.merge_cells(
            start_row=note_start,
            start_column=1,
            end_row=note_start,
            end_column=3,
        )

        ws.cell(
            row=note_start,
            column=1,
            value=(
                "NOTE / PERHITUNGAN DEDUCT"
            ),
        )

        ws.cell(
            row=note_start,
            column=1,
        ).font = Font(
            bold=True,
            size=12,
            color=NAVY,
        )

        note_row = note_start + 1

        # --------------------------------------------------------
        # NOTE HEADER
        # --------------------------------------------------------

        note_headers = [
            "Keterangan",
            "Qty Selisih",
            "Total HM",
        ]

        for col_idx, header in enumerate(
            note_headers,
            start=1,
        ):
            is_hm_header = header == "Total HM"

            cell = ws.cell(
                row=note_row,
                column=col_idx,
                value=header,
            )

            cell.fill = PatternFill(
                "solid",
                fgColor=(
                    YELLOW
                    if is_hm_header
                    else NAVY
                ),
            )

            cell.font = Font(
                bold=True,
                color=(
                    BLACK
                    if is_hm_header
                    else WHITE
                ),
            )

            cell.alignment = Alignment(
                horizontal="center",
                vertical="center",
            )

            cell.border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=THIN_GRAY,
            )

        note_row += 1

        # --------------------------------------------------------
        # CATEGORY VALUES
        # --------------------------------------------------------

        def category_values(category):
            part = df[
                df["Kategori"]
                == category
            ]

            return (
                part["Selisih"].sum(),
                part["Total HM"].sum(),
            )

        shopbag_qty, shopbag_hm = (
            category_values(
                "SHOPBAG"
            )
        )

        minus_qty, minus_hm = (
            category_values(
                "MINUS"
            )
        )

        plus_qty, plus_hm = (
            category_values(
                "PLUS"
            )
        )

        # Label ": nama kategori" -> baris SUBTOTAL kategori
        # terkait di tabel detail (dipakai untuk rumus).
        note_items = [
            (
                "Shopbag",
                "SHOPBAG",
                shopbag_qty,
                shopbag_hm,
            ),
            (
                "Minus",
                "MINUS",
                minus_qty,
                minus_hm,
            ),
            (
                "Plus",
                "PLUS",
                plus_qty,
                plus_hm,
            ),
        ]

        # Simpan nomor baris tiap item note (dipakai untuk
        # rumus "Total Selisih" di bawah).
        note_item_rows = {}

        for (
            label,
            category,
            qty,
            hm,
        ) in note_items:

            note_item_rows[
                category
            ] = note_row

            label_cell = ws.cell(
                row=note_row,
                column=1,
                value=label,
            )

            label_cell.number_format = (
                COLON_LABEL_FORMAT
            )

            label_cell.border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=THIN_GRAY,
            )

            layout = category_layout[
                category
            ]

            qty_formula = (
                f"={col_letter['Selisih']}"
                f"{layout['subtotal_row']}"
            )

            hm_formula = (
                f"={col_letter['Total HM']}"
                f"{layout['subtotal_row']}"
            )

            qty_cell = ws.cell(
                row=note_row,
                column=2,
                value=qty_formula,
            )

            hm_cell = ws.cell(
                row=note_row,
                column=3,
                value=hm_formula,
            )

            for cell in (
                qty_cell,
                hm_cell,
            ):
                cell.border = Border(
                    left=THIN_GRAY,
                    right=THIN_GRAY,
                    top=THIN_GRAY,
                    bottom=THIN_GRAY,
                )

            qty_cell.number_format = (
                "#,##0;[Red]-#,##0;0"
            )

            apply_rupiah_format(
                hm_cell
            )

            note_row += 1

        # --------------------------------------------------------
        # TOTAL SELISIH
        # --------------------------------------------------------

        total_qty = (
            shopbag_qty
            + minus_qty
            + plus_qty
        )

        total_hm = (
            shopbag_hm
            + minus_hm
            + plus_hm
        )

        total_row = note_row

        shopbag_row = note_item_rows[
            "SHOPBAG"
        ]

        plus_row = note_item_rows[
            "PLUS"
        ]

        ws.cell(
            row=total_row,
            column=1,
            value="Total Selisih",
        )

        total_qty_cell = ws.cell(
            row=total_row,
            column=2,
            value=(
                f"=SUM(B{shopbag_row}:"
                f"B{plus_row})"
            ),
        )

        total_hm_cell = ws.cell(
            row=total_row,
            column=3,
            value=(
                f"=SUM(C{shopbag_row}:"
                f"C{plus_row})"
            ),
        )

        for col_idx in range(1, 4):
            cell = ws.cell(
                row=total_row,
                column=col_idx,
            )

            cell.font = Font(
                bold=True
            )

            cell.border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=DOUBLE_BLACK,
                bottom=DOUBLE_BLACK,
            )

        total_qty_cell.number_format = (
            "#,##0;[Red]-#,##0;0"
        )

        apply_rupiah_format(
            total_hm_cell
        )

        note_row += 1

        # Baris kosong (spasi)
        note_row += 1

        # --------------------------------------------------------
        # TOTAL HM + DENDA
        # --------------------------------------------------------

        denda_value = (
            total_hm
            * penalty_percent
        )

        total_hm_denda = (
            total_hm
            + denda_value
        )

        denda_row = note_row

        ws.cell(
            row=denda_row,
            column=1,
            value="Total HM + Denda",
        ).number_format = COLON_LABEL_FORMAT

        # Persentase denda: input langsung dari user,
        # bukan hasil kalkulasi -> tetap angka biasa.
        denda_percent_cell = ws.cell(
            row=denda_row,
            column=2,
            value=penalty_percent,
        )

        denda_percent_cell.number_format = (
            "0%"
        )

        denda_value_cell = ws.cell(
            row=denda_row,
            column=3,
            value=(
                f"=C{total_row}*"
                f"(1+B{denda_row})"
            ),
        )

        apply_rupiah_format(
            denda_value_cell
        )

        for col_idx in range(1, 4):
            ws.cell(
                row=denda_row,
                column=col_idx,
            ).border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=THIN_GRAY,
            )

        note_row += 1

        # --------------------------------------------------------
        # KOMPENSASI
        # --------------------------------------------------------

        kompensasi_row = note_row

        ws.cell(
            row=kompensasi_row,
            column=1,
            value="Kompensasi",
        ).number_format = COLON_LABEL_FORMAT

        # Nilai kompensasi: input langsung dari user,
        # bukan hasil kalkulasi -> tetap angka biasa.
        kompensasi_cell = ws.cell(
            row=kompensasi_row,
            column=3,
            value=compensation,
        )

        apply_rupiah_format(
            kompensasi_cell
        )

        for col_idx in range(1, 4):
            ws.cell(
                row=kompensasi_row,
                column=col_idx,
            ).border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=THIN_GRAY,
                bottom=THIN_GRAY,
            )

        note_row += 1

        # Baris kosong (spasi)
        note_row += 1

        # --------------------------------------------------------
        # TOTAL DEDUCT
        # --------------------------------------------------------

        # Kompensasi mengurangi besarnya potongan (Total HM +
        # Denda, yang biasanya minus). Kalau hasilnya masih
        # minus, tampilkan apa adanya; kalau sudah tertutup
        # (>= 0), tampilkan 0 (tidak pernah jadi "untung").
        total_deduct = min(
            0,
            total_hm_denda
            + compensation,
        )

        deduct_row = note_row

        deduct_label_cell = ws.cell(
            row=deduct_row,
            column=1,
            value="Total Deduct",
        )
        deduct_label_cell.font = Font(
            bold=True
        )
        deduct_label_cell.number_format = (
            COLON_LABEL_FORMAT
        )

        for col_idx in range(1, 4):
            ws.cell(
                row=deduct_row,
                column=col_idx,
            ).border = Border(
                left=THIN_GRAY,
                right=THIN_GRAY,
                top=DOUBLE_BLACK,
                bottom=DOUBLE_BLACK,
            )

        # Deduct wajib kuning
        deduct_cell = ws.cell(
            row=deduct_row,
            column=3,
            value=(
                f"=MIN(0,C{denda_row}"
                f"+C{kompensasi_row})"
            ),
        )

        deduct_cell.fill = PatternFill(
            "solid",
            fgColor=YELLOW,
        )

        deduct_cell.font = Font(
            bold=True,
        )

        apply_rupiah_format(
            deduct_cell
        )

        note_row += 1

        # --------------------------------------------------------
        # CATATAN KOMPENSASI (teks miring di bawah tabel)
        # --------------------------------------------------------

        if compensation_note:

            catatan_row = note_row + 1

            ws.merge_cells(
                start_row=catatan_row,
                start_column=1,
                end_row=catatan_row,
                end_column=3,
            )

            catatan_cell = ws.cell(
                row=catatan_row,
                column=1,
                value=(
                    f"Catatan Kompensasi: "
                    f"{compensation_note}"
                ),
            )

            catatan_cell.font = Font(
                italic=True,
            )

            catatan_cell.alignment = Alignment(
                vertical="center",
                wrap_text=True,
            )

            note_row = catatan_row

    # ========================================================
    # GLOBAL EXCEL FORMATTING
    # ========================================================

    ws.freeze_panes = "A11"

    # --------------------------------------------------------
    # Auto-fit lebar kolom (dihitung dari isi tiap kolom)
    # --------------------------------------------------------

    def estimate_formatted_length(
        raw_value,
        money=False,
    ):
        """
        Perkiraan panjang teks angka setelah diformat
        (dipakai untuk kolom yang isinya rumus, karena
        openpyxl tidak bisa membaca hasil rumus).
        """
        try:
            number = float(raw_value)
        except (TypeError, ValueError):
            return len(
                str(raw_value)
            )

        text = f"{abs(number):,.0f}"

        if money:
            text = "Rp" + text

        if number < 0:
            text = "-" + text

        return len(text)

    MIN_COLUMN_WIDTH = 10
    MAX_COLUMN_WIDTH = 40
    COLUMN_PADDING = 2

    # Sel yang jadi "anchor" dari merge lebih dari 1 kolom
    # dilewati dari perhitungan (teksnya tidak perlu muat
    # dalam satu kolom saja, mis. judul & catatan panjang).
    wide_merge_anchors = set()

    for merged_range in ws.merged_cells.ranges:
        if (
            merged_range.max_col
            > merged_range.min_col
        ):
            wide_merge_anchors.add(
                (
                    merged_range.min_row,
                    merged_range.min_col,
                )
            )

    max_lengths = {}

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is None:
                continue

            if (
                cell.row,
                cell.column,
            ) in wide_merge_anchors:
                continue

            text = str(cell.value)

            # Sel berisi rumus: panjang teks rumusnya
            # tidak merepresentasikan tampilan akhir,
            # jadi dilewati (diestimasi terpisah di bawah).
            if text.startswith("="):
                continue

            col = cell.column_letter

            max_lengths[col] = max(
                max_lengths.get(
                    col, 0
                ),
                len(text),
            )

    # Kolom hasil rumus di tabel detail (Selisih, Total,
    # Total HM, Remark) diestimasi dari nilai asli di
    # dataframe.
    formula_columns = {
        col_letter["Selisih"]: (
            df["Selisih"],
            False,
        ),
        col_letter["Total"]: (
            df["Total"],
            True,
        ),
        col_letter["Remark"]: (
            df["Remark"],
            False,
        ),
    }

    if include_hm:
        formula_columns[
            col_letter["Total HM"]
        ] = (
            df["Total HM"],
            True,
        )

    for col, (
        series,
        money,
    ) in formula_columns.items():

        if len(series) == 0:
            continue

        estimated = max(
            estimate_formatted_length(
                v,
                money=money,
            )
            for v in series
        )

        max_lengths[col] = max(
            max_lengths.get(
                col, 0
            ),
            estimated,
        )

    for col, length in max_lengths.items():
        width = min(
            max(
                length
                + COLUMN_PADDING,
                MIN_COLUMN_WIDTH,
            ),
            MAX_COLUMN_WIDTH,
        )

        ws.column_dimensions[
            col
        ].width = width

    # --------------------------------------------------------
    # Row height
    # --------------------------------------------------------

    ws.row_dimensions[1].height = 26

    # --------------------------------------------------------
    # Sembunyikan kolom HM (harga satuan mentah). Kolomnya
    # tetap ada (dipakai rumus Total HM), cuma disembunyikan
    # dari tampilan supaya rapi.
    # --------------------------------------------------------

    if include_hm and "HM" in col_letter:
        ws.column_dimensions[
            col_letter["HM"]
        ].hidden = True
        # Sembunyikan kolom SKU di Excel (bisa di-unhide manual jika dibutuhkan).
    # Aman karena tabel summary di atas memakai baris 1-8 dengan lebar kolomnya
    # sendiri, dan kolom D tidak terpotong berlebihan karena header "SKU" tetap ada.
    if "SKU" in col_letter:
        ws.column_dimensions[
            col_letter["SKU"]
        ].hidden = True

    if "Lokasi Scan" in col_letter:
        ws.column_dimensions[
            col_letter["Lokasi Scan"]
        ].hidden = True

    # Gaudi + Sementara: Total HM (di tabel summary dan tabel
    # detail) juga disembunyikan. Kolom NOTE / deduct (di kolom
    # A-C) tidak terpengaruh.
    if gaudi_sementara and "Total HM" in col_letter:
        ws.column_dimensions[
            col_letter["Total HM"]
        ].hidden = True

    # --------------------------------------------------------
    # General alignment
    # --------------------------------------------------------

    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None:
                # Jangan mengubah alignment note yang sudah wrap
                if cell.alignment.wrap_text is None:
                    cell.alignment = Alignment(
                        vertical="center"
                    )

    # ========================================================
    # SHEET SCAN (data REKAP SHEET dari Konsolidasi Excel)
    # ========================================================

    if scan_rows:
        consol_write_scan_sheet(wb, scan_rows)

    # ========================================================
    # OUTPUT BYTES
    # ========================================================

    output = io.BytesIO()

    wb.save(output)

    output.seek(0)

    return output.getvalue()


# ============================================================
# CREATE BERITA ACARA (DOCX)
# ============================================================

BA_NAVY = RGBColor(0x1F, 0x49, 0x7D)
BA_YELLOW = "FFFF00"
BA_HEADER_BLUE = "1F497D"
BA_RED = RGBColor(0xFF, 0x00, 0x00)
BA_BLACK = RGBColor(0x00, 0x00, 0x00)


def rupiah_text(value):
    """Format angka jadi teks Rupiah gaya Indonesia,
    mis. -506000 -> '-Rp506.000', 0 -> 'Rp0'."""

    value = float(value or 0)
    sign = "-" if value < 0 else ""
    text = f"{abs(value):,.0f}".replace(",", ".")

    return f"{sign}Rp{text}"


def qty_text(value):
    value = float(value or 0)
    sign = "-" if value < 0 else ""
    text = f"{abs(value):,.0f}".replace(",", ".")

    return f"{sign}{text}"


# ============================================================
# EMAIL ANALISA SO
# ============================================================

INDONESIAN_MONTHS = [
    "Januari",
    "Februari",
    "Maret",
    "April",
    "Mei",
    "Juni",
    "Juli",
    "Agustus",
    "September",
    "Oktober",
    "November",
    "Desember",
]

DEFAULT_EMAIL_CLOSING = (
    "Tolong kroscek dan report kembali segera selisih "
    "plus atau minusnya serta mengirimkan bukti cek "
    "fisik dengan video via WA IC."
)


def format_tanggal_id(value):
    """
    Ubah tanggal apa pun dari file (2026-09-19, 19/09/2026,
    19-Sep-2026, dst) jadi "19 September 2026".
    Kalau sudah berupa nama bulan Indonesia atau tidak bisa
    dibaca, dikembalikan apa adanya.
    """

    text = str(value or "").strip()

    if not text:
        return ""

    lowered = text.lower()

    if any(
        month.lower() in lowered
        for month in INDONESIAN_MONTHS
    ):
        return text

    # Format tahun-dulu (2026-09-02, 2026/09/02) SELALU
    # tahun-bulan-hari. Kalau dipaksa dayfirst, pandas bisa
    # membalik bulan & hari (2026-09-02 -> 9 Februari).
    year_first = bool(
        re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", text)
    )

    with warnings.catch_warnings():

        warnings.simplefilter("ignore")

        parsed = pd.to_datetime(
            text,
            dayfirst=not year_first,
            errors="coerce",
        )

        if pd.isna(parsed):
            parsed = pd.to_datetime(
                text,
                errors="coerce",
            )

    if pd.isna(parsed):
        return text

    return (
        f"{parsed.day} "
        f"{INDONESIAN_MONTHS[parsed.month - 1]} "
        f"{parsed.year}"
    )

def add_one_day_date(value):
    """Majukan tanggal 1 hari (+1 hari), mis. '2026-12-09' -> '2026-12-10'."""
    text = str(value or "").strip()
    if not text:
        return ""

    year_first = bool(re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", text))
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        parsed = pd.to_datetime(text, dayfirst=not year_first, errors="coerce")
        if pd.isna(parsed):
            parsed = pd.to_datetime(text, errors="coerce")

    if pd.isna(parsed):
        return text

    return (parsed + timedelta(days=1)).strftime("%Y-%m-%d")

def format_tanggal_short(value):
    """
    Ubah tanggal apa pun dari file (2026-09-08, 08/09/2026,
    8-Sep-2026, dst) jadi format singkat "08 Sep 2026"
    (2 digit hari, 3 huruf awal nama bulan, 4 digit tahun).
    Kalau tidak bisa dibaca, dikembalikan apa adanya.
    """

    text = str(value or "").strip()

    if not text:
        return ""

    year_first = bool(
        re.match(r"^\d{4}[-/.]\d{1,2}[-/.]\d{1,2}", text)
    )

    with warnings.catch_warnings():

        warnings.simplefilter("ignore")

        parsed = pd.to_datetime(
            text,
            dayfirst=not year_first,
            errors="coerce",
        )

        if pd.isna(parsed):
            parsed = pd.to_datetime(
                text,
                errors="coerce",
            )

    if pd.isna(parsed):
        return text

    month_short = INDONESIAN_MONTHS[
        parsed.month - 1
    ][:3]

    return (
        f"{parsed.day:02d} "
        f"{month_short} "
        f"{parsed.year}"
    )


def create_analisa_email(
    summary,
    metadata,
    so_stage,
    tanggal_so_text="",
    closing_text=DEFAULT_EMAIL_CLOSING,
    sender_name="",
    penalty_percent=0.0,
    compensation=0.0,
    compensation_note="",
):
    """
    Bangun subject + body HTML email "Analisa SO".

    so_stage:
      "Mandiri"   -> tabel rekap 5 kolom + kalimat penutup.
      "Sementara" -> tabel rekap 5 kolom (tanpa kalimat penutup).
      "Final"     -> tabel rekap + kolom Total HM, lalu blok
                     NOTE / PERHITUNGAN DEDUCT (sama dengan
                     Berita Acara) dan Catatan Kompensasi
                     (tanpa kalimat penutup).

    Semua style ditulis inline supaya formatnya tetap utuh
    saat di-paste ke Gmail / Outlook.
    Return: (subject, html_body)
    """

    esc = html_escape

    with_deduct = so_stage == "Final"

    loc_code = str(metadata.get("Loc") or "").strip()
    initial = LOCATION_INITIALS.get(loc_code, loc_code) or "-"

    tanggal = format_tanggal_id(
        tanggal_so_text or metadata.get("Date")
    ) or "-"

    if so_stage == "Final":
        subject = f"FINAL ANALISA SO IC {initial} {tanggal}"
        intro = (
            f"Berikut terlampir Final Analisa SO IC "
            f"{initial} {tanggal} :"
        )

    elif so_stage == "Sementara":
        subject = (
            f"ANALISA SEMENTARA SO IC {initial} {tanggal}"
        )
        intro = (
            f"Berikut terlampir Analisa Sementara SO IC "
            f"{initial} {tanggal} :"
        )

    else:
        subject = f"ANALISA SO MANDIRI {initial} {tanggal}"
        intro = (
            f"Berikut terlampir Analisa SO Mandiri "
            f"{initial} {tanggal} :"
        )

    subject = subject.upper()

    # ---------------- style dasar ----------------

    border = "1px solid #808080"
    RED_HEX = "#FF0000"
    YELLOW_HEX = "#FFFF00"

    font = (
        "font-family:Arial,Helvetica,sans-serif;"
        "font-size:13px;color:#000000;"
    )

    def th(text, yellow=False, align="center", width=None):

        bg = YELLOW_HEX if yellow else f"#{NAVY}"
        fg = "#000000" if yellow else "#FFFFFF"

        style = (
            f"background-color:{bg};color:{fg};"
            f"font-weight:bold;text-align:{align};"
            f"border:{border};padding:4px 8px;"
        )

        if width:
            style += f"width:{width}px;"

        return f'<th style="{style}">{esc(text)}</th>'

    def td(
        text,
        align="right",
        bold=False,
        red=False,
        bg=None,
        heavy_top=False,
        width=None,
        raw=False,
    ):

        style = (
            f"border:{border};padding:3px 8px;"
            f"text-align:{align};"
        )

        if bg:
            style += f"background-color:{bg};"

        if heavy_top:
            style += "border-top:2px solid #000000;"

        if bold:
            style += "font-weight:bold;"

        if red:
            style += f"color:{RED_HEX};"

        if width:
            style += f"width:{width}px;"

        content = text if raw else esc(text)

        return f'<td style="{style}">{content}</td>'

    def colon_label(text, colon=True, bold=False):
        """Label dengan titik dua rata kanan di dalam sel."""

        weight = "font-weight:bold;" if bold else ""

        if not colon:
            return (
                f'<span style="{font}{weight}">'
                f"{esc(text)}</span>"
            )

        return (
            f'<table style="width:100%;'
            f'border-collapse:collapse;{font}">'
            "<tr>"
            f'<td style="padding:0;text-align:left;'
            f'white-space:nowrap;{font}{weight}">'
            f"{esc(text)}</td>"
            f'<td style="padding:0;text-align:right;'
            f'width:10px;{font}{weight}">:</td>'
            "</tr></table>"
        )

    # ---------------- tabel rekap ----------------

    headers = [
        th("Kategori"),
        th("Qty Fisik"),
        th("Qty POS"),
        th("Selisih"),
        th("Nilai Selisih (Rp)"),
    ]

    if with_deduct:
        headers.append(th("Total HM", yellow=True))

    rows_html = ""

    for _, row in summary.iterrows():

        is_total = row["Kategori"] == "GRAND TOTAL"

        opts = {
            "bold": is_total,
            "bg": "#F2F2F2" if is_total else None,
            "heavy_top": is_total,
        }

        selisih = float(row["Selisih"] or 0)
        nilai = float(row["Nilai Selisih (Rp)"] or 0)

        # Merah hanya untuk nilai negatif (minus).
        cells = [
            td(
                row["Kategori"],
                align="left",
                **{**opts, "bold": True},
            ),
            td(qty_text(row["Qty Fisik"]), **opts),
            td(qty_text(row["Qty POS"]), **opts),
            td(
                qty_text(selisih),
                red=selisih < 0,
                **opts,
            ),
            td(
                rupiah_text(nilai),
                red=nilai < 0,
                **opts,
            ),
        ]

        if with_deduct:

            total_hm_row = float(row["Total HM"] or 0)

            cells.append(
                td(
                    rupiah_text(total_hm_row),
                    red=total_hm_row < 0,
                    **opts,
                )
            )

        rows_html += "<tr>" + "".join(cells) + "</tr>"

    table_html = (
        f'<table style="border-collapse:collapse;{font}">'
        f'<thead><tr>{"".join(headers)}</tr></thead>'
        f"<tbody>{rows_html}</tbody>"
        "</table>"
    )

    # ---------------- body ----------------

    gap = 'style="margin:0 0 14px 0;"'

    body = (
        f'<div style="{font}">'
        f"<p {gap}>Dear {esc(initial)},</p>"
        f"<p {gap}>{esc(intro)}</p>"
        f"<div {gap}>{table_html}</div>"
    )

    # ---------------- NOTE / PERHITUNGAN DEDUCT (Final) ------

    if with_deduct:

        def pick(category):

            match = summary[summary["Kategori"] == category]

            if len(match):
                item = match.iloc[0]
                return (
                    float(item["Selisih"] or 0),
                    float(item["Total HM"] or 0),
                )

            return 0.0, 0.0

        shop_q, shop_hm = pick("SHOPBAG")
        minus_q, minus_hm = pick("MINUS")
        plus_q, plus_hm = pick("PLUS")

        total_q = shop_q + minus_q + plus_q
        total_hm = shop_hm + minus_hm + plus_hm

        total_hm_denda = total_hm * (
            1 + penalty_percent / 100
        )
        total_deduct = min(
            0, total_hm_denda + compensation
        )

        # Lebar kolom disamakan di semua tabel deduct
        # supaya sejajar rapi.
        W1, W2, W3 = 160, 85, 100

        table_style = (
            f"border-collapse:collapse;{font}"
        )

        note_rows = ""

        for label, qty, hm in [
            ("Shopbag", shop_q, shop_hm),
            ("Minus", minus_q, minus_hm),
            ("Plus", plus_q, plus_hm),
        ]:
            note_rows += (
                "<tr>"
                + td(
                    colon_label(label),
                    align="left",
                    raw=True,
                    width=W1,
                )
                + td(
                    qty_text(qty),
                    red=qty < 0,
                    width=W2,
                )
                + td(
                    rupiah_text(hm),
                    red=hm < 0,
                    width=W3,
                )
                + "</tr>"
            )

        note_rows += (
            "<tr>"
            + td(
                "Total Selisih",
                align="left",
                bold=True,
                heavy_top=True,
                width=W1,
            )
            + td(
                qty_text(total_q),
                bold=True,
                red=total_q < 0,
                heavy_top=True,
                width=W2,
            )
            + td(
                rupiah_text(total_hm),
                bold=True,
                red=total_hm < 0,
                heavy_top=True,
                width=W3,
            )
            + "</tr>"
        )

        body += (
            '<p style="margin:0 0 6px 0;font-weight:bold;'
            f'font-size:14px;color:#{NAVY};">'
            "NOTE / PERHITUNGAN DEDUCT</p>"
            f'<table style="{table_style}">'
            "<thead><tr>"
            + th("Keterangan", align="left", width=W1)
            + th("Qty Selisih", width=W2)
            + th("Total HM", yellow=True, width=W3)
            + "</tr></thead>"
            f"<tbody>{note_rows}</tbody></table>"
        )

        body += (
            f'<table style="{table_style}margin-top:14px;">'
            "<tbody>"
            "<tr>"
            + td(
                colon_label("Total HM + Denda"),
                align="left",
                raw=True,
                width=W1,
            )
            + td(f"{penalty_percent:.0f}%", width=W2)
            + td(
                rupiah_text(total_hm_denda),
                red=total_hm_denda < 0,
                width=W3,
            )
            + "</tr><tr>"
            + td(
                colon_label("Kompensasi", colon=False),
                align="left",
                raw=True,
                width=W1,
            )
            + td("", width=W2)
            + td(rupiah_text(compensation), width=W3)
            + "</tr></tbody></table>"
        )

        body += (
            f'<table style="{table_style}margin-top:14px;">'
            "<tbody><tr>"
            + td(
                colon_label("Total Deduct", bold=True),
                align="left",
                raw=True,
                width=W1,
                heavy_top=True,
            )
            + td("", width=W2, heavy_top=True)
            + td(
                rupiah_text(total_deduct),
                bold=True,
                red=total_deduct < 0,
                bg=YELLOW_HEX,
                width=W3,
                heavy_top=True,
            )
            + "</tr></tbody></table>"
        )

        if compensation_note and compensation_note.strip():
            note_html = esc(
                compensation_note.strip()
            ).replace("\n", "<br>")

            body += (
                '<p style="margin:14px 0 0 0;">'
                f"<i>Catatan Kompensasi: {note_html}</i></p>"
            )

        body += '<div style="height:14px;"></div>'

    # ---------------- kalimat penutup (hanya Mandiri) --------

    closing_html = esc(
        (closing_text or "").strip()
    ).replace("\n", "<br>")

    if closing_html and so_stage == "Mandiri":
        body += (
            f"<p {gap}><i>{closing_html}</i></p>"
        )

    body += (
        f'<p style="margin:0;">Thanks,<br>'
        f"{esc(sender_name)}</p>"
        "</div>"
    )

    return subject, body


def render_email_preview(email_html, height=560):
    """
    Tampilkan preview email + tombol "Copy isi email".
    Hasil copy berupa rich text (tabel lengkap dengan warna),
    tinggal Ctrl+V di kolom compose Gmail / Outlook.
    """

    page = """
    <div style="font-family:Arial,sans-serif;">
      <button id="copyBtn" style="
        background:#1A73E8;color:#fff;border:none;
        padding:8px 16px;border-radius:6px;cursor:pointer;
        font-size:14px;">📋 Copy isi email</button>
      <span id="msg" style="margin-left:10px;font-size:13px;
        color:#188038;"></span>
      <div id="emailBody" style="background:#fff;color:#000;
        border:1px solid #ddd;border-radius:6px;padding:16px;
        margin-top:12px;">__EMAIL_HTML__</div>
    </div>
    <script>
    const msg = document.getElementById('msg');
    const el = document.getElementById('emailBody');

    function done(ok) {
      msg.style.color = ok ? '#188038' : '#D93025';
      msg.textContent = ok
        ? '✔ Tersalin — paste (Ctrl+V) di email'
        : 'Gagal otomatis, blok isi email lalu Ctrl+C';
    }

    function fallbackCopy() {
      const range = document.createRange();
      range.selectNodeContents(el);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) {}
      sel.removeAllRanges();
      done(ok);
    }

    document.getElementById('copyBtn')
      .addEventListener('click', async () => {
        try {
          if (navigator.clipboard && window.ClipboardItem) {
            await navigator.clipboard.write([
              new ClipboardItem({
                'text/html': new Blob([el.innerHTML],
                  {type: 'text/html'}),
                'text/plain': new Blob([el.innerText],
                  {type: 'text/plain'})
              })
            ]);
            done(true);
            return;
          }
        } catch (e) {}
        fallbackCopy();
      });
    </script>
    """.replace("__EMAIL_HTML__", email_html)

    components.html(
        page,
        height=height,
        scrolling=True,
    )


def _set_cell_shading(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def _set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")

    for tag, value in (
        ("top", top),
        ("bottom", bottom),
        ("start", left),
        ("end", right),
    ):
        node = OxmlElement(f"w:{tag}")
        node.set(qn("w:w"), str(value))
        node.set(qn("w:type"), "dxa")
        mar.append(node)

    tcPr.append(mar)


def _set_cell_border(cell, **kwargs):
    """kwargs: top/bottom/left/right, tiap-tiap dict berisi
    val ('single'/'double'/'none'), sz, color."""

    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))

    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)

    for edge in ("top", "left", "bottom", "right"):
        edge_data = kwargs.get(edge)

        if not edge_data:
            continue

        tag = f"w:{edge}"
        element = tcBorders.find(qn(tag))

        if element is None:
            element = OxmlElement(tag)
            tcBorders.append(element)

        element.set(qn("w:val"), edge_data.get("val", "single"))
        element.set(qn("w:sz"), str(edge_data.get("sz", 4)))
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), edge_data.get("color", "000000"))


def _set_row_double_border(table, row_idx, top=True, bottom=True, sz=6):
    for cell in table.rows[row_idx].cells:
        kwargs = {}

        if top:
            kwargs["top"] = {
                "val": "double",
                "sz": sz,
                "color": "000000",
            }

        if bottom:
            kwargs["bottom"] = {
                "val": "double",
                "sz": sz,
                "color": "000000",
            }

        _set_cell_border(cell, **kwargs)


def _apply_thin_gray_borders(table, color="B7B7B7", sz=4):
    """Kasih border tipis abu-abu (mirip THIN_GRAY di Excel)
    ke semua sel tabel, supaya tampilan tabel di Word sama
    persis seperti tabel di Excel. Dipanggil sebelum override
    border ganda (_set_row_double_border) supaya border
    ganda tetap menang di baris/kolom yang relevan."""

    edge = {
        "val": "single",
        "sz": sz,
        "color": color,
    }

    for row in table.rows:
        for cell in row.cells:
            _set_cell_border(
                cell,
                top=edge,
                bottom=edge,
                left=edge,
                right=edge,
            )


def _remove_table_borders(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")

    for edge in (
        "top",
        "left",
        "bottom",
        "right",
        "insideH",
        "insideV",
    ):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "none")
        node.set(qn("w:sz"), "0")
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), "auto")
        borders.append(node)

    tblPr.append(borders)


def _write_cell(
    cell,
    text,
    bold=False,
    italic=False,
    size=10,
    color=None,
    align=WD_ALIGN_PARAGRAPH.LEFT,
    valign=WD_ALIGN_VERTICAL.CENTER,
    shading=None,
):
    cell.text = ""
    cell.vertical_alignment = valign

    paragraph = cell.paragraphs[0]
    paragraph.alignment = align

    run = paragraph.add_run(str(text))
    run.bold = bold
    run.italic = italic
    run.font.size = Pt(size)

    if color is not None:
        run.font.color.rgb = color

    if shading:
        _set_cell_shading(cell, shading)

    _set_cell_margins(cell)

    return run


def _add_paragraph_border(paragraph, sz=18, color="000000"):
    """Kasih border bawah pada paragraph (dipakai untuk garis
    di bawah letterhead)."""

    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")

    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), str(sz))
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), color)

    pBdr.append(bottom)
    pPr.append(pBdr)


def _add_box_border(paragraph, sz=12, color="000000"):
    """Kasih border sekeliling paragraph (dipakai untuk kotak
    judul BERITA ACARA)."""

    p = paragraph._p
    pPr = p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")

    for side in ("top", "left", "bottom", "right"):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:val"), "single")
        node.set(qn("w:sz"), str(sz))
        node.set(qn("w:space"), "4")
        node.set(qn("w:color"), color)
        pBdr.append(node)

    pPr.append(pBdr)


def _set_table_fixed_layout(table):
    tbl = table._tbl
    tblPr = tbl.tblPr
    layout = OxmlElement("w:tblLayout")
    layout.set(qn("w:type"), "fixed")
    tblPr.append(layout)


def _autofit_table_columns(
    table,
    column_texts,
    min_cm=1.4,
    max_cm=6.5,
    char_width_cm=0.2,
    padding_cm=0.45,
):
    """
    Hitung lebar tiap kolom dari panjang teks terpanjang di
    kolom itu (header + isi), mirip fitur "AutoFit Contents"
    di Word. python-docx tidak bisa mengukur lebar teks
    sungguhan (itu dihitung Word saat dibuka), jadi ini
    estimasi berbasis jumlah karakter, lalu lebarnya DIKUNCI
    (tblLayout fixed) supaya tampil konsisten di Word,
    LibreOffice, maupun Google Docs.

    column_texts: list berisi satu list-of-str per kolom,
    semua teks yang muncul di kolom tsb (termasuk header).
    """

    widths_cm = []

    for texts in column_texts:
        max_len = max(
            (len(str(t)) for t in texts),
            default=0,
        )

        width_cm = min(
            max(
                max_len * char_width_cm
                + padding_cm,
                min_cm,
            ),
            max_cm,
        )

        widths_cm.append(width_cm)

    for row in table.rows:
        for idx, cell in enumerate(
            row.cells
        ):
            cell.width = Cm(
                widths_cm[idx]
            )

    for idx, column in enumerate(
        table.columns
    ):
        column.width = Cm(
            widths_cm[idx]
        )

    _set_table_fixed_layout(table)

    return widths_cm


def _add_info_table(doc, rows, label_width_cm=3.0):
    """Tabel tanpa border 2 kolom (label, nilai) supaya tanda
    titik-dua semuanya sejajar rapi, sama seperti dokumen asli.

    value_runs: list of (text, bold) atau (text, bold, highlight).
    highlight=True menandai teks dengan stabilo kuning (mis.
    nama Loc), sama seperti blok kuning di versi Excel."""

    table = doc.add_table(rows=len(rows), cols=2)
    table.autofit = False

    for r, (label, value_runs) in enumerate(rows):
        table.cell(r, 0).width = Cm(label_width_cm)
        table.cell(r, 1).width = Cm(13)

        label_cell = table.cell(r, 0)
        _write_cell(
            label_cell,
            label,
            size=10.5,
            align=WD_ALIGN_PARAGRAPH.LEFT,
        )
        label_cell.paragraphs[0].paragraph_format.space_after = Pt(0)

        value_cell = table.cell(r, 1)
        value_cell.text = ""
        p = value_cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)

        colon_run = p.add_run(": ")
        colon_run.font.size = Pt(10.5)

        for value_run in value_runs:
            text, bold = value_run[0], value_run[1]
            highlight = (
                value_run[2]
                if len(value_run) > 2
                else False
            )

            run = p.add_run(text)
            run.bold = bold
            run.font.size = Pt(10.5)

            if highlight:
                run.font.highlight_color = (
                    WD_COLOR_INDEX.YELLOW
                )

        _set_cell_margins(value_cell, top=15, bottom=15)
        _set_cell_margins(label_cell, top=15, bottom=15)

    _set_table_fixed_layout(table)
    _remove_table_borders(table)

    return table


def create_berita_acara_docx(
    metadata,
    summary,
    is_final,
    penalty_percent,
    compensation,
    compensation_note,
    company_name,
    kepada,
    perihal,
    no_adjustment,
    tanggal_so_text,
    kota,
    tanggal_ba_text,
    dibuat_oleh,
    mengetahui_list,
    menyetujui_list,
):
    """Membuat dokumen Berita Acara (.docx) sesuai format
    standar (letterhead, kotak judul, tabel departemen,
    info SO, tabel kategori, tabel keterangan/deduct untuk
    SO Final, dan blok tanda tangan)."""

    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(2)
    section.right_margin = Cm(2)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)

    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)
    doc.styles["Normal"].paragraph_format.space_before = Pt(0)
    doc.styles["Normal"].paragraph_format.space_after = Pt(0)
    doc.styles["Normal"].paragraph_format.line_spacing = 1.0

    loc_label = format_location_full(
        metadata.get("Loc", "")
    )

    grand = summary[
        summary["Kategori"] == "GRAND TOTAL"
    ].iloc[0]

    total_qty = grand["Selisih"]
    total_harga = grand["Nilai Selisih (Rp)"]

    # --------------------------------------------------------
    # LETTERHEAD
    # --------------------------------------------------------

    head = doc.add_paragraph()
    head.alignment = WD_ALIGN_PARAGRAPH.CENTER

    try:
        logo_stream = io.BytesIO(
            base64.b64decode(HARDWARE_LOGO_B64)
        )
        run = head.add_run()
        run.add_picture(logo_stream, width=Cm(6.5))
    except Exception:
        # Fallback ke teks kalau logo gagal dimuat
        run = head.add_run(company_name.upper())
        run.bold = True
        run.font.size = Pt(30)
        run.font.name = "Arial"

    _add_paragraph_border(head)

    doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # --------------------------------------------------------
    # TITLE BOX
    # --------------------------------------------------------

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_p.paragraph_format.space_before = Pt(6)
    title_p.paragraph_format.space_after = Pt(6)
    title_run = title_p.add_run("BERITA ACARA")
    title_run.bold = True
    title_run.font.size = Pt(16)
    _add_box_border(title_p)

    doc.add_paragraph()

    # --------------------------------------------------------
    # DEPARTMENT TABLE (statis)
    # --------------------------------------------------------

    dept_rows = [
        [
            "Human Resource",
            "Operational",
            "Fin & Accounting",
            "Markom",
            "Merchandiser",
        ],
        [
            "Ware House",
            "IT",
            "Inventory Control",
            "VM",
            "Fashion Design",
        ],
    ]

    dept_table = doc.add_table(rows=2, cols=5)
    dept_table.style = "Table Grid"
    dept_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    for r, row_values in enumerate(dept_rows):
        for c, value in enumerate(row_values):
            _write_cell(
                dept_table.cell(r, c),
                value,
                bold=True,
                size=9.5,
                align=WD_ALIGN_PARAGRAPH.CENTER,
            )

    doc.add_paragraph()

    # --------------------------------------------------------
    # INFO BLOCK: Kepada / Perihal / Loc
    # --------------------------------------------------------

    _add_info_table(
        doc,
        [
            ("Kepada", [(kepada, False)]),
            ("Perihal", [(perihal, False)]),
            ("Loc", [(loc_label, True, True)]),
        ],
    )

    doc.add_paragraph()

    hormat = doc.add_paragraph("Dengan hormat ,")
    hormat.paragraph_format.space_after = Pt(6)

    body = doc.add_paragraph()
    body.paragraph_format.space_after = Pt(6)
    body.add_run(
        "Dengan dibuatnya berita acara ini, kami dari Inv. "
        "Department mengajukan untuk melakukan proses posting "
        "adjustment SO IC "
    ).font.size = Pt(10.5)
    bold_loc = body.add_run(f"{loc_label} ")
    bold_loc.bold = True
    bold_loc.font.size = Pt(10.5)
    body.add_run(
        f"tanggal {tanggal_so_text}."
    ).font.size = Pt(10.5)

    doc.add_paragraph()

    _add_info_table(
        doc,
        [
            ("No ADJUSTMENT", [(no_adjustment, True)]),
            ("Total Qty", [(f"{qty_text(total_qty)} Pcs", False)]),
            ("Total Harga", [(f"Rp. {qty_text(total_harga)}", False)]),
        ],
    )

    doc.add_paragraph()

    # --------------------------------------------------------
    # CATEGORY TABLE
    # --------------------------------------------------------

    cat_headers = [
        "Kategori",
        "Qty Fisik",
        "Qty POS",
        "Selisih",
        "Nilai Selisih (Rp)",
    ]

    if is_final:
        cat_headers.append("Total HM")

    cat_table = doc.add_table(
        rows=1 + len(summary), cols=len(cat_headers)
    )
    cat_table.style = "Table Grid"

    cat_column_texts = [
        [header] for header in cat_headers
    ]

    for c, header in enumerate(cat_headers):
        is_hm_header = header == "Total HM"

        _write_cell(
            cat_table.cell(0, c),
            header,
            bold=True,
            size=9.5,
            color=(
                BA_BLACK
                if is_hm_header
                else RGBColor(0xFF, 0xFF, 0xFF)
            ),
            align=WD_ALIGN_PARAGRAPH.CENTER,
            shading=(
                BA_YELLOW
                if is_hm_header
                else BA_HEADER_BLUE
            ),
        )

    for r, (_, row) in enumerate(summary.iterrows(), start=1):
        is_grand = row["Kategori"] == "GRAND TOTAL"

        values = [
            row["Kategori"],
            qty_text(row["Qty Fisik"]),
            qty_text(row["Qty POS"]),
            qty_text(row["Selisih"]),
            rupiah_text(row["Nilai Selisih (Rp)"]),
        ]

        if is_final:
            values.append(rupiah_text(row["Total HM"]))

        for c, value in enumerate(values):
            is_negative = (
                c >= 3
                and isinstance(value, str)
                and value.startswith("-")
            )

            _write_cell(
                cat_table.cell(r, c),
                value,
                bold=is_grand,
                size=9.5,
                color=BA_RED if is_negative else None,
                align=(
                    WD_ALIGN_PARAGRAPH.LEFT
                    if c == 0
                    else WD_ALIGN_PARAGRAPH.RIGHT
                ),
            )

            cat_column_texts[c].append(str(value))

    _apply_thin_gray_borders(cat_table)
    _set_row_double_border(cat_table, len(summary))

    _autofit_table_columns(
        cat_table, cat_column_texts
    )

    doc.add_paragraph()

    # --------------------------------------------------------
    # KETERANGAN / DEDUCT TABLE (SO Final saja)
    # --------------------------------------------------------

    if is_final:

        def get_row(kategori):
            match = summary[summary["Kategori"] == kategori]
            if len(match):
                return match.iloc[0]
            return {"Selisih": 0, "Total HM": 0}

        shopbag = get_row("SHOPBAG")
        minus = get_row("MINUS")
        plus = get_row("PLUS")

        total_selisih_qty = (
            shopbag["Selisih"] + minus["Selisih"] + plus["Selisih"]
        )
        total_selisih_hm = (
            shopbag["Total HM"] + minus["Total HM"] + plus["Total HM"]
        )

        denda_value = total_selisih_hm * (penalty_percent / 100)
        total_hm_denda = total_selisih_hm + denda_value
        total_deduct = min(0, total_hm_denda + compensation)

        note_rows = [
            ("Shopbag :", shopbag["Selisih"], shopbag["Total HM"], False),
            ("Minus :", minus["Selisih"], minus["Total HM"], False),
            ("Plus :", plus["Selisih"], plus["Total HM"], False),
            (
                "Total Selisih",
                total_selisih_qty,
                total_selisih_hm,
                True,
            ),
        ]

        note_table = doc.add_table(
            rows=1 + len(note_rows), cols=3
        )
        note_table.style = "Table Grid"

        note_headers = ["Keterangan", "Qty Selisih", "Total HM"]
        note_column_texts = [
            [header] for header in note_headers
        ]

        for c, header in enumerate(note_headers):
            is_hm_header = header == "Total HM"

            _write_cell(
                note_table.cell(0, c),
                header,
                bold=True,
                size=9.5,
                color=(
                    BA_BLACK
                    if is_hm_header
                    else RGBColor(0xFF, 0xFF, 0xFF)
                ),
                align=(
                    WD_ALIGN_PARAGRAPH.LEFT
                    if c == 0
                    else WD_ALIGN_PARAGRAPH.CENTER
                ),
                shading=(
                    BA_YELLOW
                    if is_hm_header
                    else BA_HEADER_BLUE
                ),
            )

        for r, (label, qty, hm, is_total) in enumerate(
            note_rows, start=1
        ):
            row_values = [label, qty_text(qty), rupiah_text(hm)]

            for c, value in enumerate(row_values):
                is_negative = c >= 1 and str(value).startswith("-")

                _write_cell(
                    note_table.cell(r, c),
                    value,
                    bold=is_total,
                    size=9.5,
                    color=BA_RED if is_negative else None,
                    align=(
                        WD_ALIGN_PARAGRAPH.LEFT
                        if c == 0
                        else WD_ALIGN_PARAGRAPH.RIGHT
                    ),
                )

                note_column_texts[c].append(str(value))

        _apply_thin_gray_borders(note_table)
        _set_row_double_border(note_table, len(note_rows))

        _autofit_table_columns(
            note_table, note_column_texts
        )

        doc.add_paragraph()

        deduct_table = doc.add_table(rows=2, cols=3)
        deduct_table.style = "Table Grid"

        deduct_row0_texts = [
            "Total HM + Denda :",
            f"{penalty_percent:.0f}%",
            rupiah_text(total_hm_denda),
        ]

        deduct_row1_texts = [
            "Kompensasi :",
            "",
            rupiah_text(compensation),
        ]

        _write_cell(
            deduct_table.cell(0, 0),
            "Total HM + Denda :",
            size=9.5,
        )
        _write_cell(
            deduct_table.cell(0, 1),
            f"{penalty_percent:.0f}%",
            size=9.5,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )
        _write_cell(
            deduct_table.cell(0, 2),
            rupiah_text(total_hm_denda),
            size=9.5,
            color=BA_RED if total_hm_denda < 0 else None,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )

        _write_cell(
            deduct_table.cell(1, 0),
            "Kompensasi :",
            size=9.5,
        )
        _write_cell(
            deduct_table.cell(1, 1),
            "",
            size=9.5,
        )
        _write_cell(
            deduct_table.cell(1, 2),
            rupiah_text(compensation),
            size=9.5,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
        )

        deduct_widths_cm = _autofit_table_columns(
            deduct_table,
            [
                [deduct_row0_texts[c], deduct_row1_texts[c]]
                for c in range(3)
            ],
        )

        _apply_thin_gray_borders(deduct_table)

        doc.add_paragraph()

        deduct_total_table = doc.add_table(rows=1, cols=3)
        deduct_total_table.style = "Table Grid"

        _write_cell(
            deduct_total_table.cell(0, 0),
            "Total Deduct :",
            bold=True,
            size=9.5,
        )
        _write_cell(
            deduct_total_table.cell(0, 1),
            "",
            size=9.5,
        )
        _write_cell(
            deduct_total_table.cell(0, 2),
            rupiah_text(total_deduct),
            bold=True,
            size=9.5,
            color=BA_RED if total_deduct < 0 else None,
            align=WD_ALIGN_PARAGRAPH.RIGHT,
            shading=BA_YELLOW,
        )

        _apply_thin_gray_borders(deduct_total_table)
        _set_row_double_border(deduct_total_table, 0)

        # Kolom disamakan persis lebarnya dengan deduct_table
        # di atas supaya kedua tabel terlihat sejajar rapi.
        deduct_total_table.autofit = False
        _set_table_fixed_layout(deduct_total_table)

        # Kolom 2 (nilai) perlu muat teks Total Deduct juga,
        # jadi dibandingkan dengan lebar hasil autofit-nya.
        deduct_total_widths_cm = list(
            deduct_widths_cm
        )
        deduct_total_widths_cm[2] = max(
            deduct_total_widths_cm[2],
            len(rupiah_text(total_deduct)) * 0.2
            + 0.45,
        )

        for row in deduct_total_table.rows:
            for idx, cell in enumerate(row.cells):
                cell.width = Cm(
                    deduct_total_widths_cm[idx]
                )

        if compensation_note:
            note_p = doc.add_paragraph()
            note_p.paragraph_format.space_before = Pt(6)
            note_run = note_p.add_run(
                f"Catatan Kompensasi: {compensation_note}"
            )
            note_run.italic = True
            note_run.font.size = Pt(9.5)

        doc.add_paragraph()

    # --------------------------------------------------------
    # CLOSING
    # --------------------------------------------------------

    closing = doc.add_paragraph()
    closing.add_run(
        "Demikian berita acara ini saya buat, Atas perhatian & "
        "kerjasamanya saya ucapkan terima kasih."
    ).font.size = Pt(10.5)

    place_date = doc.add_paragraph()
    place_date.add_run(
        f"{kota}, {tanggal_ba_text}"
    ).font.size = Pt(10.5)

    doc.add_paragraph()

    # --------------------------------------------------------
    # SIGNATURE BLOCK
    # --------------------------------------------------------

    mengetahui_list = [n for n in mengetahui_list if n.strip()]
    menyetujui_list = [n for n in menyetujui_list if n.strip()]

    if not mengetahui_list:
        mengetahui_list = [""]
    if not menyetujui_list:
        menyetujui_list = [""]

    total_cols = 1 + len(mengetahui_list) + len(menyetujui_list)

    sig_table = doc.add_table(rows=2, cols=total_cols)
    sig_table.autofit = True

    for row in sig_table.rows:
        for cell in row.cells:
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

    # Header row: labels (merged per group)
    _write_cell(
        sig_table.cell(0, 0),
        "Dibuat oleh,",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size=10,
    )

    meng_start = 1
    meng_end = meng_start + len(mengetahui_list) - 1
    meng_cell = sig_table.cell(0, meng_start)
    for c in range(meng_start + 1, meng_end + 1):
        meng_cell = meng_cell.merge(sig_table.cell(0, c))
    _write_cell(
        meng_cell,
        "Mengetahui,",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size=10,
    )

    meny_start = meng_end + 1
    meny_end = meny_start + len(menyetujui_list) - 1
    meny_cell = sig_table.cell(0, meny_start)
    for c in range(meny_start + 1, meny_end + 1):
        meny_cell = meny_cell.merge(sig_table.cell(0, c))
    _write_cell(
        meny_cell,
        "Menyetujui,",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size=10,
    )

    # Spacer rows for signature space
    for _ in range(2):
        doc.add_paragraph()

    # Name row
    _write_cell(
        sig_table.cell(1, 0),
        f"( {dibuat_oleh} )" if dibuat_oleh else "(   )",
        align=WD_ALIGN_PARAGRAPH.CENTER,
        size=10,
    )

    for i, name in enumerate(mengetahui_list):
        _write_cell(
            sig_table.cell(1, meng_start + i),
            f"( {name} )" if name else "(   )",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size=10,
        )

    for i, name in enumerate(menyetujui_list):
        _write_cell(
            sig_table.cell(1, meny_start + i),
            f"( {name} )" if name else "(   )",
            align=WD_ALIGN_PARAGRAPH.CENTER,
            size=10,
        )

    # Remove table borders for the signature block (it should
    # look like plain text columns, not a visible grid).
    tbl = sig_table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in (
        "top",
        "left",
        "bottom",
        "right",
        "insideH",
        "insideV",
    ):
        node = OxmlElement(f"w:{edge}")
        node.set(qn("w:val"), "none")
        node.set(qn("w:sz"), "0")
        node.set(qn("w:space"), "0")
        node.set(qn("w:color"), "auto")
        borders.append(node)
    tblPr.append(borders)

    output = io.BytesIO()
    doc.save(output)
    output.seek(0)

    return output.getvalue()


# ============================================================
# AUTH / LOGIN
# ============================================================
#
# Alur akses:
#   - Anda (admin) punya username & password sendiri, dibuat
#     otomatis saat pertama kali dijalankan (lihat
#     DEFAULT_ADMIN_USERNAME / DEFAULT_ADMIN_PASSWORD di bawah).
#     GANTI password default ini lewat menu "Ganti Password
#     Admin" begitu aplikasi pertama kali dibuka.
#   - User lain mendaftar sendiri lewat tab "Daftar Akun Baru"
#     -> status akunnya "pending" (menunggu).
#   - Akun baru baru bisa dipakai login setelah Anda setujui
#     lewat panel "Kelola Akses User" (muncul di sidebar saat
#     Anda login sebagai admin).
#
# PENYIMPANAN DATA AKUN
# ---------------------
# Ada dua mode, dipilih otomatis:
#
#   1) DATABASE PERMANEN (disarankan, wajib di Streamlit Cloud)
#      Aktif kalau di Secrets ada SUPABASE_URL dan SUPABASE_KEY.
#      Data akun disimpan di tabel "auth_store" milik Supabase,
#      jadi TIDAK hilang saat app reboot / redeploy / tidur.
#      Buat tabelnya sekali saja di Supabase (SQL Editor):
#
#         create table if not exists public.auth_store (
#           id int primary key,
#           data jsonb not null,
#           updated_at timestamptz default now()
#         );
#         alter table public.auth_store enable row level security;
#
#      Lalu isi Secrets (Streamlit Cloud: App settings > Secrets):
#
#         SUPABASE_URL = "https://xxxx.supabase.co"
#         SUPABASE_KEY = "<service_role / secret key>"
#         ADMIN_INITIAL_PASSWORD = "password-awal-admin-anda"
#
#      ADMIN_INITIAL_PASSWORD hanya dipakai sekali, saat data
#      akun pertama kali dibuat. Setelah itu ganti lewat menu
#      "Ganti Password & Keamanan".
#
#   2) FILE LOKAL (cadangan kalau Secrets belum diisi)
#      Data disimpan di auth_users.json di folder aplikasi.
#      Di hosting dengan disk sementara file ini bisa hilang.
#
# Aplikasi TIDAK PERNAH menimpa data akun dengan data default
# kalau penyimpanan gagal dibaca (jaringan putus, file rusak);
# yang muncul hanya pesan error.
#
# LOGIN OTOMATIS (refresh / "Ingat saya")
# ---------------------------------------
# Setelah login, browser menyimpan token bertanda tangan (HMAC) di
# penyimpanan browser (localStorage / sessionStorage) lewat komponen
# kecil tak terlihat. Saat halaman direfresh, token itu dibaca lagi,
# dicek server, dan user langsung masuk tanpa login ulang.
#   - "Ingat saya" dicentang     : disimpan di localStorage, 30 hari.
#   - "Ingat saya" tidak dicentang: disimpan di sessionStorage; tetap
#                                   login saat refresh, berakhir kalau
#                                   tab ditutup (maks. 12 jam).
# Token otomatis tidak berlaku lagi kalau password diganti atau akun
# dinonaktifkan. Logout menghapus token dari browser.
# (Sengaja tidak memakai cookie: di Streamlit Cloud cookie yang dibaca
# server tidak selalu ikut terkirim.)

AUTH_DB_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "auth_users.json",
)

AUTH_REMOTE_TABLE = "auth_store"
AUTH_REMOTE_ROW_ID = 1
AUTH_CACHE_TTL = 5  # detik, cache baca database supaya tidak lambat

AUTH_REMEMBER_SECONDS = 30 * 24 * 3600
AUTH_SESSION_SECONDS = 12 * 3600

# Dipakai HANYA saat data akun belum ada sama sekali (pertama
# kali dijalankan). Sebaiknya isi ADMIN_INITIAL_PASSWORD di Secrets
# supaya password default ini tidak dipakai.
DEFAULT_ADMIN_USERNAME = "indra"

PBKDF2_ITERATIONS = 200_000

SECURITY_QUESTIONS = [
    "Nama hewan peliharaan pertama Anda?",
    "Kota tempat Anda lahir?",
    "Nama sekolah dasar Anda?",
    "Makanan favorit Anda?",
    "Nama panggilan masa kecil Anda?",
]


def _generate_temp_password():
    """Password sementara acak, mudah dibaca (tanpa 0/O/1/l)."""

    alphabet = "23456789ABCDEFGHJKMNPQRSTUVWXYZ"

    return "".join(
        pysecrets.choice(alphabet) for _ in range(8)
    )


def _hash_password(password, salt_hex=None):
    """Hash password dengan PBKDF2-SHA256 + salt acak."""

    if salt_hex is None:
        salt_hex = os.urandom(16).hex()

    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        bytes.fromhex(salt_hex),
        PBKDF2_ITERATIONS,
    ).hex()

    return salt_hex, digest


def _verify_password(password, salt_hex, expected_hash):

    _, digest = _hash_password(password, salt_hex)

    return hmac.compare_digest(digest, expected_hash)


class AuthStorageError(Exception):
    """Penyimpanan data akun tidak bisa dibaca/ditulis."""


def _secret(name, default=None):
    """Baca dari environment variable, lalu st.secrets."""

    val = os.environ.get(name)

    if val:
        return val

    try:
        val = st.secrets[name]
    except Exception:
        return default

    return str(val) if val else default


def _remote_cfg():
    """(url_tabel, api_key) kalau Supabase dikonfigurasi, else None."""

    base = _secret("SUPABASE_URL")
    key = _secret("SUPABASE_KEY")

    if base and key:
        base = base.strip().strip("\"'")
        key = key.strip().strip("\"'")

        if "://" not in base:
            base = "https://" + base

        # Ambil alamat dasarnya saja (https://xxxx.supabase.co),
        # buang path tambahan seperti /rest/v1 atau /dashboard/...
        parsed = urlparse(base)
        base = f"{parsed.scheme}://{parsed.netloc}"

        return (
            base + "/rest/v1/" + AUTH_REMOTE_TABLE,
            key,
        )

    return None


def _remote_headers(key, extra=None):

    headers = {
        "apikey": key,
        "Content-Type": "application/json",
    }

    # Key model baru (sb_secret_... / sb_publishable_...) bukan JWT,
    # jadi cukup lewat header apikey. Key legacy (JWT: anon /
    # service_role) tetap dikirim juga sebagai Bearer.
    if not key.startswith("sb_"):
        headers["Authorization"] = "Bearer " + key

    if extra:
        headers.update(extra)

    return headers


def _conn_error_text(exc, url):
    """Pesan error koneksi yang membantu diagnosis (tanpa key)."""

    host = urlparse(url).netloc
    raw = str(exc).lower()

    if any(
        t in raw
        for t in (
            "nameresolution",
            "name or service not known",
            "getaddrinfo",
            "failed to resolve",
            "nodename nor servname",
            "temporary failure in name resolution",
        )
    ):
        hint = (
            "Nama host tidak ditemukan. Periksa SUPABASE_URL di "
            "Secrets: salin persis dari Supabase (Settings > "
            "Data API > Project URL), jangan diketik ulang."
        )
    elif "timed out" in raw or "timeout" in raw:
        hint = (
            "Koneksi time out. Server Supabase tidak menjawab; "
            "cek apakah project sedang di-pause atau jaringan "
            "tempat aplikasi berjalan memblokir supabase.co."
        )
    else:
        hint = (
            "Host ditemukan tapi koneksi ditolak/terputus. Cek "
            "firewall/proxy jaringan tempat aplikasi berjalan "
            "dan status project di dashboard Supabase."
        )

    return (
        f"Tidak bisa terhubung ke database di {host} "
        f"({exc.__class__.__name__}). {hint}"
    )


@st.cache_data(ttl=AUTH_CACHE_TTL, show_spinner=False)
def _remote_read_cached(url, key):
    """Return dict data akun, atau None kalau barisnya belum ada."""

    try:
        resp = requests.get(
            url,
            params={
                "id": f"eq.{AUTH_REMOTE_ROW_ID}",
                "select": "data",
            },
            headers=_remote_headers(key),
            timeout=10,
        )
    except requests.RequestException as exc:
        raise AuthStorageError(_conn_error_text(exc, url))

    if resp.status_code != 200:
        raise AuthStorageError(
            f"Database menolak permintaan baca "
            f"(HTTP {resp.status_code}): {resp.text[:200]}"
        )

    rows = resp.json()

    if not rows:
        return None

    return rows[0]["data"]


def _remote_write(url, key, db):

    try:
        resp = requests.post(
            url,
            params={"on_conflict": "id"},
            headers=_remote_headers(
                key,
                {
                    "Prefer": (
                        "resolution=merge-duplicates,"
                        "return=minimal"
                    )
                },
            ),
            data=json.dumps(
                {"id": AUTH_REMOTE_ROW_ID, "data": db},
                ensure_ascii=False,
            ).encode("utf-8"),
            timeout=10,
        )
    except requests.RequestException as exc:
        raise AuthStorageError(_conn_error_text(exc, url))

    if resp.status_code not in (200, 201, 204):
        raise AuthStorageError(
            f"Database menolak permintaan simpan "
            f"(HTTP {resp.status_code}): {resp.text[:200]}"
        )

    _remote_read_cached.clear()


def _valid_auth_db(db):
    return (
        isinstance(db, dict)
        and isinstance(db.get("admin"), dict)
        and isinstance(db.get("users"), dict)
    )


def _local_read():
    """Return dict, None kalau file belum ada. Error kalau rusak."""

    if not os.path.exists(AUTH_DB_PATH):
        return None

    try:
        with open(AUTH_DB_PATH, "r", encoding="utf-8") as fh:
            db = json.load(fh)
    except Exception as exc:
        raise AuthStorageError(
            f"File {os.path.basename(AUTH_DB_PATH)} ada tapi tidak "
            f"bisa dibaca ({exc.__class__.__name__}). File tidak "
            f"ditimpa; periksa atau pulihkan dari backup."
        )

    if not _valid_auth_db(db):
        raise AuthStorageError(
            f"Format {os.path.basename(AUTH_DB_PATH)} tidak valid. "
            f"File tidak ditimpa."
        )

    return db


def _local_write(db):

    tmp = AUTH_DB_PATH + ".tmp"

    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(db, fh, ensure_ascii=False, indent=2)
        os.replace(tmp, AUTH_DB_PATH)
    except OSError as exc:
        raise AuthStorageError(
            f"Tidak bisa menulis file akun ({exc})."
        )


def _read_auth_store():
    """Return dict atau None (belum ada data sama sekali)."""

    cfg = _remote_cfg()

    if cfg:
        db = _remote_read_cached(*cfg)
        if db is not None and not _valid_auth_db(db):
            raise AuthStorageError(
                "Format data akun di database tidak valid."
            )
        return db

    return _local_read()


def _write_auth_store(db):

    cfg = _remote_cfg()

    if cfg:
        _remote_write(cfg[0], cfg[1], db)
    else:
        _local_write(db)


def _new_default_db():
    init_pwd = _secret("ADMIN_INITIAL_PASSWORD")

    if not init_pwd or len(init_pwd.strip()) < 6:
        raise AuthStorageError(
            "ADMIN_INITIAL_PASSWORD belum diatur di Secrets (atau kurang dari 6 karakter). "
            "Tambahkan ADMIN_INITIAL_PASSWORD di Streamlit Secrets terlebih dahulu."
        )

    salt_hex, digest = _hash_password(init_pwd.strip())

    return {
        "admin": {
            "username": DEFAULT_ADMIN_USERNAME,
            "salt": salt_hex,
            "hash": digest,
        },
        "users": {},
        "cookie_secret": os.urandom(32).hex(),
    }



def _load_auth_db():
    """
    Struktur data:
    {
      "admin": {"username": "...", "salt": "...", "hash": "..."},
      "users": {
        "<username>": {
          "display_name": "...",
          "note": "...",
          "salt": "...",
          "hash": "...",
          "status": "pending" | "approved" | "rejected" | "disabled",
          "requested_at": "...",
          "decided_at": "...",
        },
        ...
      },
      "cookie_secret": "..."   # penanda tangan token login
    }
    """

    try:
        db = _read_auth_store()

        if db is None:
            # Belum ada data di penyimpanan utama. Kalau sebelumnya
            # ada file lokal yang valid, pakai itu sebagai data awal
            # (migrasi ke database); kalau tidak, buat akun admin.
            db = None
            if _remote_cfg():
                db = _local_read()
            if db is None:
                db = _new_default_db()
            if not db.get("cookie_secret"):
                db["cookie_secret"] = os.urandom(32).hex()
            _write_auth_store(db)

        elif not db.get("cookie_secret"):
            db["cookie_secret"] = os.urandom(32).hex()
            _write_auth_store(db)

    except AuthStorageError as exc:
        st.error(
            "⚠️ Data akun tidak bisa diakses, jadi tidak ada data "
            "yang diubah.\n\n" + str(exc) + "\n\nCoba muat ulang "
            "halaman beberapa saat lagi."
        )
        st.stop()

    return db


def _save_auth_db(db):

    try:
        _write_auth_store(db)
    except AuthStorageError as exc:
        st.error(
            "⚠️ Perubahan GAGAL disimpan.\n\n" + str(exc)
        )
        st.stop()



# ------------------------------------------------------------
# RIWAYAT AKTIVITAS (login, upload SO, konsolidasi)
# ------------------------------------------------------------
# Disimpan terpisah dari data akun: di Supabase pada tabel
# auth_store yang sama (baris id = 2, tidak perlu membuat tabel
# baru), atau di file auth_history.json kalau Supabase belum
# dikonfigurasi. Hanya admin yang bisa melihatnya.

HISTORY_ROW_ID = 2
HISTORY_MAX_ENTRIES = 1000
HISTORY_PATH = os.path.join(
    os.path.dirname(os.path.abspath(__file__)),
    "auth_history.json",
)


def _now_wib():
    return datetime.now(
        timezone(timedelta(hours=7))
    ).strftime("%Y-%m-%d %H:%M:%S")


def _history_read():
    """Return list riwayat (kosong kalau belum ada)."""

    cfg = _remote_cfg()

    if cfg:
        url, key = cfg

        try:
            resp = requests.get(
                url,
                params={
                    "id": f"eq.{HISTORY_ROW_ID}",
                    "select": "data",
                },
                headers=_remote_headers(key),
                timeout=10,
            )
        except requests.RequestException as exc:
            raise AuthStorageError(_conn_error_text(exc, url))

        if resp.status_code != 200:
            raise AuthStorageError(
                f"Database menolak permintaan baca riwayat "
                f"(HTTP {resp.status_code}): {resp.text[:200]}"
            )

        rows = resp.json()
        data = rows[0]["data"] if rows else {}

    else:
        if not os.path.exists(HISTORY_PATH):
            return []

        try:
            with open(HISTORY_PATH, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except Exception as exc:
            raise AuthStorageError(
                f"File riwayat tidak bisa dibaca "
                f"({exc.__class__.__name__})."
            )

    items = data.get("items") if isinstance(data, dict) else None

    return items if isinstance(items, list) else []


def _history_write(items):

    payload = {"items": items[-HISTORY_MAX_ENTRIES:]}

    cfg = _remote_cfg()

    if cfg:
        url, key = cfg

        try:
            resp = requests.post(
                url,
                params={"on_conflict": "id"},
                headers=_remote_headers(
                    key,
                    {
                        "Prefer": (
                            "resolution=merge-duplicates,"
                            "return=minimal"
                        )
                    },
                ),
                data=json.dumps(
                    {"id": HISTORY_ROW_ID, "data": payload},
                    ensure_ascii=False,
                ).encode("utf-8"),
                timeout=10,
            )
        except requests.RequestException as exc:
            raise AuthStorageError(_conn_error_text(exc, url))

        if resp.status_code not in (200, 201, 204):
            raise AuthStorageError(
                f"Database menolak permintaan simpan riwayat "
                f"(HTTP {resp.status_code}): {resp.text[:200]}"
            )

        return

    tmp = HISTORY_PATH + ".tmp"

    try:
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False)
        os.replace(tmp, HISTORY_PATH)
    except OSError as exc:
        raise AuthStorageError(
            f"Tidak bisa menulis file riwayat ({exc})."
        )


def log_activity(
    event,
    detail="",
    result="",
    username=None,
    display_name=None,
):
    """
    Catat satu aktivitas. Kalau gagal menyimpan, aplikasi tetap
    jalan (riwayat tidak boleh mengganggu pekerjaan user).
    """

    try:
        if username is None:
            username = st.session_state.get("auth_username", "")

        if display_name is None:
            display_name = st.session_state.get(
                "auth_display_name", ""
            )

        items = _history_read()

        items.append(
            {
                "t": _now_wib(),
                "u": username or "",
                "n": display_name or "",
                "e": event,
                "d": str(detail)[:300],
                "r": str(result)[:300],
            }
        )

        _history_write(items)

    except Exception:
        pass


def render_history_page():
    """Halaman 'Riwayat Aktivitas' (khusus admin)."""

    st.subheader("📜 Riwayat Aktivitas")

    st.caption(
        "Login, upload SO, dan konsolidasi Excel beserta ringkasan "
        f"hasilnya. Waktu dalam WIB. Disimpan maksimal "
        f"{HISTORY_MAX_ENTRIES} aktivitas terakhir."
    )

    try:
        items = _history_read()
    except AuthStorageError as exc:
        st.error(str(exc))
        return

    if not items:
        st.info("Belum ada aktivitas tercatat.")
        return

    df = pd.DataFrame(items)

    for col in ("t", "u", "n", "e", "d", "r"):
        if col not in df.columns:
            df[col] = ""

    df = df[["t", "u", "n", "e", "d", "r"]].fillna("")

    df.columns = [
        "Waktu (WIB)",
        "Username",
        "Nama",
        "Aktivitas",
        "Detail",
        "Hasil",
    ]

    df = df.iloc[::-1].reset_index(drop=True)

    f1, f2 = st.columns(2)

    with f1:
        pick_users = st.multiselect(
            "Filter user",
            sorted(df["Username"].unique()),
            key="hist_filter_user",
        )

    with f2:
        pick_events = st.multiselect(
            "Filter aktivitas",
            sorted(df["Aktivitas"].unique()),
            key="hist_filter_event",
        )

    view = df

    if pick_users:
        view = view[view["Username"].isin(pick_users)]

    if pick_events:
        view = view[view["Aktivitas"].isin(pick_events)]

    st.caption(f"{len(view)} dari {len(df)} aktivitas.")

    st.dataframe(
        view,
        use_container_width=True,
        hide_index=True,
    )

    st.download_button(
        "⬇️ Unduh Riwayat (CSV)",
        data=view.to_csv(index=False).encode("utf-8-sig"),
        file_name="riwayat_aktivitas.csv",
        mime="text/csv",
        use_container_width=True,
        key="hist_download_csv",
    )

    with st.expander("🗑️ Hapus semua riwayat"):
        sure = st.checkbox(
            "Saya yakin ingin menghapus seluruh riwayat",
            key="hist_clear_confirm",
        )

        if st.button(
            "Hapus Riwayat",
            disabled=not sure,
            key="hist_clear_btn",
        ):
            try:
                _history_write([])
                st.success("Riwayat dihapus.")
                st.rerun()
            except AuthStorageError as exc:
                st.error(str(exc))


# ------------------------------------------------------------
# Token login (disimpan di browser) -- supaya refresh / "Ingat saya" berfungsi
# ------------------------------------------------------------

def _b64e(raw):
    return base64.urlsafe_b64encode(raw).decode().rstrip("=")


def _b64d(text):
    return base64.urlsafe_b64decode(text + "=" * (-len(text) % 4))


def _pwd_fingerprint(record):
    """Berubah otomatis kalau password diganti -> token lama mati."""

    return hashlib.sha256(
        record["hash"].encode("utf-8")
    ).hexdigest()[:16]


def _token_sig(db, body):

    return hmac.new(
        db["cookie_secret"].encode("utf-8"),
        body.encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()


def _make_auth_token(db, username, role, remember):

    record = (
        db["admin"] if role == "admin" else db["users"][username]
    )

    ttl = (
        AUTH_REMEMBER_SECONDS if remember else AUTH_SESSION_SECONDS
    )

    payload = {
        "u": username,
        "r": role,
        "m": 1 if remember else 0,
        "e": int(time.time()) + ttl,
        "f": _pwd_fingerprint(record),
    }

    body = _b64e(
        json.dumps(payload, separators=(",", ":")).encode("utf-8")
    )

    return body + "." + _token_sig(db, body)


def _verify_auth_token(db, token):
    """Return (username, role, display_name, remember) atau None."""

    try:
        body, sig = token.rsplit(".", 1)

        if not hmac.compare_digest(sig, _token_sig(db, body)):
            return None

        payload = json.loads(_b64d(body))

        if payload["e"] < time.time():
            return None

        username = payload["u"]
        role = payload["r"]

        if role == "admin":
            record = db["admin"]
            if username != record["username"].strip().lower():
                return None
            display_name = "Admin"
        else:
            record = db["users"].get(username)
            if not record or record.get("status") != "approved":
                return None
            display_name = record["display_name"]

        if not hmac.compare_digest(
            payload["f"], _pwd_fingerprint(record)
        ):
            return None

        return username, role, display_name, bool(payload.get("m"))

    except Exception:
        return None


# Komponen dua arah (browser <-> server) berisi JavaScript kecil.
# File index.html-nya ditulis otomatis ke folder temp saat dijalankan,
# jadi tidak ada file tambahan yang harus di-upload.
_AUTH_STORAGE_HTML = """<!DOCTYPE html>
<html><head><meta charset="utf-8"></head><body>
<script>
(function () {
  var KEY = "aksa_auth";
  var lastOp = "";
  var lastSent = null;

  function send(type, data) {
    var msg = { isStreamlitMessage: true, type: type };
    for (var k in data) { msg[k] = data[k]; }
    window.parent.postMessage(msg, "*");
  }

  function readToken() {
    var v = "";
    try { v = window.localStorage.getItem(KEY) || ""; } catch (e) {}
    if (!v) {
      try { v = window.sessionStorage.getItem(KEY) || ""; } catch (e) {}
    }
    return v;
  }

  function applyOp(args) {
    if (!args || !args.op || !args.op_id || args.op_id === lastOp) {
      return;
    }
    lastOp = args.op_id;
    try { window.localStorage.removeItem(KEY); } catch (e) {}
    try { window.sessionStorage.removeItem(KEY); } catch (e) {}
    if (args.op === "set" && args.token) {
      try {
        if (args.remember) {
          window.localStorage.setItem(KEY, args.token);
        } else {
          window.sessionStorage.setItem(KEY, args.token);
        }
      } catch (e) {}
    }
  }

  window.addEventListener("message", function (event) {
    var d = event.data;
    if (!d || d.type !== "streamlit:render") { return; }
    applyOp(d.args);
    var value = { token: readToken(), op_id: lastOp };
    var enc = JSON.stringify(value);
    if (enc !== lastSent) {
      lastSent = enc;
      send("streamlit:setComponentValue", {
        value: value, dataType: "json"
      });
    }
    send("streamlit:setFrameHeight", { height: 0 });
  });

  send("streamlit:componentReady", { apiVersion: 1 });
  send("streamlit:setFrameHeight", { height: 0 });
})();
</script>
</body></html>
"""


def _get_storage_component():

    folder = os.path.join(
        tempfile.gettempdir(), "aksa_auth_storage_component"
    )
    os.makedirs(folder, exist_ok=True)

    path = os.path.join(folder, "index.html")

    try:
        with open(path, "r", encoding="utf-8") as fh:
            same = fh.read() == _AUTH_STORAGE_HTML
    except OSError:
        same = False

    if not same:
        with open(path, "w", encoding="utf-8") as fh:
            fh.write(_AUTH_STORAGE_HTML)

    return components.declare_component(
        "aksa_auth_storage", path=folder
    )


def _auth_storage_sync():
    """
    Pasang komponen penyimpan sesi (harus dipanggil di SETIAP run,
    supaya perintah simpan/hapus token ikut terkirim ke browser).
    Return dict {"token": str, "op_id": str} setelah browser melapor,
    atau None kalau belum melapor / komponen gagal dimuat.
    """

    op = st.session_state.get("auth_storage_op") or {}

    try:
        return _get_storage_component()(
            op=op.get("op", ""),
            token=op.get("token", ""),
            remember=bool(op.get("remember", False)),
            op_id=op.get("id", ""),
            key="aksa_auth_storage",
            default=None,
        )
    except Exception:
        return None


def _queue_storage_op(op, token="", remember=False):
    """Antrikan perintah 'set' / 'clear' token untuk browser."""

    st.session_state.auth_storage_op = {
        "op": op,
        "token": token,
        "remember": bool(remember),
        "id": pysecrets.token_hex(8),
    }


def _try_restore_session(stored):
    """Login otomatis dari token di browser (saat belum login)."""

    if st.session_state.get("auth_logged_out"):
        return

    if not isinstance(stored, dict):
        return

    token = stored.get("token")

    if not token or not isinstance(token, str):
        return

    db = _load_auth_db()

    result = _verify_auth_token(db, token)

    if not result:
        return

    username, role, display_name, remember = result

    st.session_state.auth_username = username
    st.session_state.auth_role = role
    st.session_state.auth_display_name = display_name
    st.session_state.auth_remember = remember


def _reissue_auth_token(db, username, role):
    """Dipakai setelah ganti password, supaya sesi ini tidak putus."""

    remember = bool(st.session_state.get("auth_remember", False))

    _queue_storage_op(
        "set",
        _make_auth_token(db, username, role, remember),
        remember,
    )


def _now_text():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def _submit_registration(
    db,
    username,
    display_name,
    password,
    note,
    security_question=None,
    security_answer=None,
):

    username = username.strip().lower()
    display_name = display_name.strip()

    if not username or not display_name or not password:
        return False, "Nama, username, dan password wajib diisi."

    if len(password) < 6:
        return False, "Password minimal 6 karakter."

    if not re.match(r"^[a-z0-9._-]+$", username):
        return False, (
            "Username hanya boleh huruf kecil, angka, titik, "
            "underscore, atau strip (tanpa spasi)."
        )

    if username == db["admin"]["username"].strip().lower():
        return False, "Username ini sudah dipakai."

    existing = db["users"].get(username)

    if existing:
        if existing["status"] == "pending":
            return False, (
                "Kamu sudah pernah mengajukan akses dengan "
                "username ini. Tunggu persetujuan admin."
            )
        if existing["status"] == "approved":
            return False, (
                "Username ini sudah terdaftar dan aktif. "
                "Silakan login."
            )

    salt_hex, digest = _hash_password(password)

    sec_question = None
    sec_salt = None
    sec_hash = None

    if security_question and security_answer and security_answer.strip():
        sec_question = security_question
        sec_salt, sec_hash = _hash_password(
            security_answer.strip().lower()
        )

    db["users"][username] = {
        "display_name": display_name,
        "note": note.strip(),
        "salt": salt_hex,
        "hash": digest,
        "status": "pending",
        "requested_at": _now_text(),
        "decided_at": None,
        "security_question": sec_question,
        "security_salt": sec_salt,
        "security_hash": sec_hash,
    }

    _save_auth_db(db)

    return True, (
        "Permintaan akses terkirim. Silakan tunggu persetujuan "
        "admin sebelum bisa login."
    )


def _authenticate(db, username, password):
    """Return (ok, role, display_name, error_message)."""

    username = username.strip().lower()

    admin = db["admin"]

    if username == admin["username"].strip().lower():
        if _verify_password(password, admin["salt"], admin["hash"]):
            return True, "admin", "Admin", ""
        return False, None, None, "Password admin salah."

    record = db["users"].get(username)

    if not record:
        return False, None, None, "Username tidak ditemukan."

    status = record["status"]

    if status == "pending":
        return False, None, None, (
            "Akun kamu masih menunggu persetujuan admin."
        )

    if status == "rejected":
        return False, None, None, (
            "Permintaan akses kamu ditolak admin. Hubungi "
            "admin untuk info lebih lanjut."
        )

    if status == "disabled":
        return False, None, None, (
            "Akun kamu dinonaktifkan admin. Hubungi admin "
            "untuk info lebih lanjut."
        )

    if not _verify_password(password, record["salt"], record["hash"]):
        return False, None, None, "Password salah."

    return True, "user", record["display_name"], ""


def _get_account_and_question(db, username):
    """
    Return (kind, record, question) untuk username yang login-
    eligible (admin atau user berstatus approved).
    kind: "admin" | "user" | None
    """

    username = username.strip().lower()

    if username == db["admin"]["username"].strip().lower():
        return "admin", db["admin"], db["admin"].get(
            "security_question"
        )

    record = db["users"].get(username)

    if record and record["status"] == "approved":
        return "user", record, record.get("security_question")

    return None, None, None


def _reset_password_with_answer(
    db, username, answer, new_password
):

    kind, record, question = _get_account_and_question(
        db, username
    )

    if kind is None:
        return False, (
            "Akun tidak ditemukan atau belum aktif. Hubungi "
            "admin."
        )

    if not question:
        return False, (
            "Akun ini belum mengatur pertanyaan keamanan. "
            "Minta admin untuk reset password kamu."
        )

    if len(new_password) < 6:
        return False, "Password baru minimal 6 karakter."

    if not _verify_password(
        answer.strip().lower(),
        record["security_salt"],
        record["security_hash"],
    ):
        return False, "Jawaban keamanan tidak sesuai."

    salt_hex, digest = _hash_password(new_password)
    record["salt"] = salt_hex
    record["hash"] = digest

    _save_auth_db(db)

    return True, (
        "Password berhasil diganti. Silakan login dengan "
        "password baru."
    )


def _set_security_question(
    db, kind, record, question, answer
):

    salt_hex, digest = _hash_password(answer.strip().lower())

    record["security_question"] = question
    record["security_salt"] = salt_hex
    record["security_hash"] = digest

    _save_auth_db(db)


def _do_logout():
    log_activity("Logout")

    for key in (
        "auth_username",
        "auth_role",
        "auth_display_name",
        "auth_remember",
    ):
        st.session_state.pop(key, None)

    # Hapus token di browser; flag ini juga mencegah login otomatis
    # dari token lama selama perintah hapus belum sampai.
    _queue_storage_op("clear")
    st.session_state.auth_logged_out = True


def _goto_view(view):
    st.session_state.login_view = view


def _render_login_view(db):

    st.markdown(
        '<div class="login-eyebrow">Silakan lengkapi data Anda</div>',
        unsafe_allow_html=True,
    )
    st.markdown(
        '<div class="login-title">Selamat Datang Kembali</div>',
        unsafe_allow_html=True,
    )

    username = st.text_input(
        "Username",
        key="login_username",
        placeholder="Username",
        label_visibility="collapsed",
    )
    password = st.text_input(
        "Password",
        key="login_password",
        placeholder="Password",
        type="password",
        label_visibility="collapsed",
    )

    st.checkbox(
        "Ingat saya",
        key="login_remember",
        help=(
            "Dicentang: tetap login sampai 30 hari di "
            "perangkat ini. Tidak dicentang: tetap login "
            "saat halaman direfresh, tapi berakhir kalau "
            "tab ditutup (maks. 12 jam)."
        ),
    )

    forgot_col_l, forgot_col_mid, forgot_col_r = st.columns(
        [1, 1.4, 1]
    )
    with forgot_col_mid:
        if st.button(
            "Lupa password?",
            key="goto_forgot",
            use_container_width=True,
        ):
            _goto_view("forgot")
            st.rerun()

    if st.button(
        "Login",
        key="login_submit_btn",
        type="primary",
        use_container_width=True,
    ):

        ok, role, display_name, err = _authenticate(
            db, username, password
        )

        if ok:
            uname = username.strip().lower()
            remember = bool(
                st.session_state.get("login_remember", False)
            )

            st.session_state.auth_username = uname
            st.session_state.auth_role = role
            st.session_state.auth_display_name = display_name
            st.session_state.auth_remember = remember
            _queue_storage_op(
                "set",
                _make_auth_token(db, uname, role, remember),
                remember,
            )
            st.session_state.pop("auth_logged_out", None)
            log_activity(
                "Login",
                username=uname,
                display_name=display_name,
            )
            st.rerun()
        else:
            log_activity(
                "Login gagal",
                detail=err,
                username=username.strip().lower(),
                display_name="",
            )
            st.error(err)

    st.markdown(
        '<div class="login-footer-text">Belum punya akun?</div>',
        unsafe_allow_html=True,
    )

    register_col_l, register_col_mid, register_col_r = st.columns(
        [1, 1.4, 1]
    )
    with register_col_mid:
        if st.button(
            "Daftar di sini",
            key="goto_register",
            use_container_width=True,
        ):
            _goto_view("register")
            st.rerun()


def _render_register_view(db):

    st.markdown(
        '<div class="login-eyebrow">Ajukan akses ke aplikasi</div>',
        unsafe_allow_html=True,
    )
    st.markdown(
        '<div class="login-title">Daftar Akun Baru</div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Admin perlu menyetujui dulu sebelum kamu bisa login."
    )

    with st.form("register_form"):

        reg_name = st.text_input("Nama Lengkap")
        reg_username = st.text_input(
            "Username",
            help=(
                "Huruf kecil, angka, titik, underscore, "
                "atau strip. Tanpa spasi."
            ),
        )
        reg_password = st.text_input(
            "Password", type="password"
        )
        reg_password2 = st.text_input(
            "Konfirmasi Password", type="password"
        )
        reg_question = st.selectbox(
            "Pertanyaan Keamanan",
            SECURITY_QUESTIONS,
            help=(
                "Dipakai untuk reset password sendiri kalau "
                "lupa, tanpa perlu menunggu admin."
            ),
        )
        reg_answer = st.text_input("Jawaban Keamanan")
        reg_note = st.text_input(
            "Toko / Keterangan (opsional)",
            placeholder="contoh: Toko HPN",
        )
        reg_submitted = st.form_submit_button(
            "Ajukan Akses",
            type="primary",
            use_container_width=True,
        )

    if reg_submitted:

        if reg_password != reg_password2:
            st.error("Konfirmasi password tidak sama.")
        elif not reg_answer.strip():
            st.error("Jawaban keamanan wajib diisi.")
        else:
            ok, msg = _submit_registration(
                db,
                reg_username,
                reg_name,
                reg_password,
                reg_note,
                security_question=reg_question,
                security_answer=reg_answer,
            )

            if ok:
                st.success(msg)
            else:
                st.error(msg)

    st.markdown(
        '<div class="link-btn" style="text-align:center;'
        'margin-top:.6rem;">',
        unsafe_allow_html=True,
    )
    if st.button("← Kembali ke Login", key="goto_login_1"):
        _goto_view("login")
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)


def _render_forgot_view(db):

    st.markdown(
        '<div class="login-eyebrow">Reset password akun kamu</div>',
        unsafe_allow_html=True,
    )
    st.markdown(
        '<div class="login-title">Lupa Password?</div>',
        unsafe_allow_html=True,
    )

    st.caption(
        "Masukkan username untuk melihat pertanyaan "
        "keamanan kamu."
    )

    forgot_username = st.text_input(
        "Username", key="forgot_username_input"
    )

    if st.button(
        "Cek Akun",
        key="forgot_check_btn",
        type="primary",
        use_container_width=True,
    ):

        kind, record, question = _get_account_and_question(
            db, forgot_username
        )

        if kind is None:
            st.error(
                "Akun tidak ditemukan atau belum disetujui "
                "admin."
            )
            st.session_state.pop("forgot_question", None)
        elif not question:
            st.warning(
                "Akun ini belum mengatur pertanyaan "
                "keamanan. Minta admin untuk reset password "
                "kamu."
            )
            st.session_state.pop("forgot_question", None)
        else:
            st.session_state.forgot_question = question
            st.session_state.forgot_username_confirmed = (
                forgot_username.strip().lower()
            )

    if st.session_state.get("forgot_question"):

        st.info(st.session_state.forgot_question)

        with st.form("forgot_reset_form"):

            forgot_answer = st.text_input("Jawaban Kamu")
            forgot_new_pwd = st.text_input(
                "Password Baru", type="password"
            )
            forgot_new_pwd2 = st.text_input(
                "Konfirmasi Password Baru", type="password"
            )
            forgot_submitted = st.form_submit_button(
                "Ganti Password",
                type="primary",
                use_container_width=True,
            )

        if forgot_submitted:

            if forgot_new_pwd != forgot_new_pwd2:
                st.error("Konfirmasi password tidak sama.")
            else:
                ok, msg = _reset_password_with_answer(
                    db,
                    st.session_state[
                        "forgot_username_confirmed"
                    ],
                    forgot_answer,
                    forgot_new_pwd,
                )

                if ok:
                    st.success(msg)
                    st.session_state.pop(
                        "forgot_question", None
                    )
                else:
                    st.error(msg)

    st.markdown(
        '<div class="link-btn" style="text-align:center;'
        'margin-top:.6rem;">',
        unsafe_allow_html=True,
    )
    if st.button("← Kembali ke Login", key="goto_login_2"):
        st.session_state.pop("forgot_question", None)
        _goto_view("login")
        st.rerun()
    st.markdown("</div>", unsafe_allow_html=True)


def _render_login_page():

    col_l, col_c, col_r = st.columns([1, 1.3, 1])

    with col_c:

        _render_app_header()

        try:
            login_box = st.container(key="login_box")
        except TypeError:
            # Streamlit versi lama tanpa parameter key -- tetap
            # jalan, hanya saja tampilan kotaknya polos.
            login_box = st.container()

        with login_box:

            db = _load_auth_db()

            view = st.session_state.get("login_view", "login")

            if view == "register":
                _render_register_view(db)
            elif view == "forgot":
                _render_forgot_view(db)
            else:
                _render_login_view(db)


def _render_admin_panel():
    """Panel kelola akses user, ditaruh di sidebar (khusus admin)."""

    db = _load_auth_db()

    pending = {
        u: r
        for u, r in db["users"].items()
        if r["status"] == "pending"
    }
    approved = {
        u: r
        for u, r in db["users"].items()
        if r["status"] == "approved"
    }
    other = {
        u: r
        for u, r in db["users"].items()
        if r["status"] in ("rejected", "disabled")
    }

    with st.expander(
        f"🔐 Kelola Akses User"
        + (f" ({len(pending)} menunggu)" if pending else ""),
        expanded=bool(pending),
    ):

        if _remote_cfg():
            st.caption(
                "✅ Data akun tersimpan permanen di database."
            )
        else:
            st.warning(
                "Data akun masih disimpan di file lokal "
                "(auth_users.json) dan bisa hilang saat app "
                "reboot/redeploy. Isi SUPABASE_URL dan "
                "SUPABASE_KEY di Secrets agar permanen."
            )

        tab_pending, tab_active, tab_other = st.tabs(
            ["Menunggu", "Aktif", "Nonaktif/Ditolak"]
        )

        with tab_pending:

            if not pending:
                st.caption("Tidak ada permintaan menunggu.")

            for uname, rec in pending.items():

                st.markdown(
                    f"**{rec['display_name']}** "
                    f"(`{uname}`)"
                )

                if rec.get("note"):
                    st.caption(rec["note"])

                st.caption(
                    f"Diajukan: {rec['requested_at']}"
                )

                c1, c2 = st.columns(2)

                with c1:
                    if st.button(
                        "✅ Setujui",
                        key=f"approve_{uname}",
                        use_container_width=True,
                    ):
                        db = _load_auth_db()
                        db["users"][uname]["status"] = "approved"
                        db["users"][uname]["decided_at"] = (
                            _now_text()
                        )
                        _save_auth_db(db)
                        st.rerun()

                with c2:
                    if st.button(
                        "❌ Tolak",
                        key=f"reject_{uname}",
                        use_container_width=True,
                    ):
                        db = _load_auth_db()
                        db["users"][uname]["status"] = "rejected"
                        db["users"][uname]["decided_at"] = (
                            _now_text()
                        )
                        _save_auth_db(db)
                        st.rerun()

                st.markdown("---")

        with tab_active:

            st.caption(
                "Tambah user aktif secara langsung (tanpa "
                "lewat pendaftaran):"
            )

            with st.form("admin_add_user_form"):

                add_name = st.text_input(
                    "Nama Lengkap", key="add_name"
                )
                add_username = st.text_input(
                    "Username", key="add_username"
                )
                add_password = st.text_input(
                    "Password", type="password", key="add_pwd"
                )
                add_note = st.text_input(
                    "Toko / Keterangan (opsional)",
                    key="add_note",
                )
                add_submitted = st.form_submit_button(
                    "Tambah User Aktif"
                )

            if add_submitted:

                db = _load_auth_db()

                ok, msg = _submit_registration(
                    db,
                    add_username,
                    add_name,
                    add_password,
                    add_note,
                )

                if ok:
                    uname_new = add_username.strip().lower()
                    db["users"][uname_new]["status"] = "approved"
                    db["users"][uname_new]["decided_at"] = (
                        _now_text()
                    )
                    _save_auth_db(db)
                    st.success(
                        f"User '{uname_new}' ditambahkan & aktif."
                    )
                    st.rerun()
                else:
                    st.error(msg)

            st.markdown("---")

            if not approved:
                st.caption("Belum ada user aktif.")

            for uname, rec in approved.items():

                st.markdown(
                    f"**{rec['display_name']}** (`{uname}`)"
                )

                if rec.get("note"):
                    st.caption(rec["note"])

                c1, c2 = st.columns(2)

                with c1:
                    if st.button(
                        "🔁 Reset Password",
                        key=f"reset_{uname}",
                        use_container_width=True,
                    ):
                        temp_pwd = _generate_temp_password()
                        salt_hex, digest = _hash_password(
                            temp_pwd
                        )
                        db = _load_auth_db()
                        db["users"][uname]["salt"] = salt_hex
                        db["users"][uname]["hash"] = digest
                        _save_auth_db(db)
                        st.session_state[
                            f"temp_pwd_{uname}"
                        ] = temp_pwd
                        st.rerun()

                with c2:
                    if st.button(
                        "🚫 Nonaktifkan",
                        key=f"disable_{uname}",
                        use_container_width=True,
                    ):
                        db = _load_auth_db()
                        db["users"][uname]["status"] = (
                            "disabled"
                        )
                        db["users"][uname]["decided_at"] = (
                            _now_text()
                        )
                        _save_auth_db(db)
                        st.rerun()

                if st.session_state.get(f"temp_pwd_{uname}"):
                    st.success(
                        "Password baru untuk "
                        f"`{uname}`: "
                        f"**{st.session_state[f'temp_pwd_{uname}']}** "
                        "— sampaikan ke user, minta ganti "
                        "lagi setelah login."
                    )
                    if st.button(
                        "Sudah dicatat, sembunyikan",
                        key=f"hide_temp_{uname}",
                    ):
                        del st.session_state[
                            f"temp_pwd_{uname}"
                        ]
                        st.rerun()

                st.markdown("---")

        with tab_other:

            if not other:
                st.caption(
                    "Tidak ada user yang ditolak/nonaktif."
                )

            for uname, rec in other.items():

                st.markdown(
                    f"**{rec['display_name']}** (`{uname}`) "
                    f"— _{rec['status']}_"
                )

                if st.button(
                    "♻️ Aktifkan Kembali",
                    key=f"reactivate_{uname}",
                ):
                    db = _load_auth_db()
                    db["users"][uname]["status"] = "approved"
                    db["users"][uname]["decided_at"] = (
                        _now_text()
                    )
                    _save_auth_db(db)
                    st.rerun()

                st.markdown("---")

        st.caption(
            "Untuk ganti password/pertanyaan keamanan akun "
            "admin kamu sendiri, buka menu 🔑 Ganti Password "
            "& Keamanan di sidebar."
        )

        st.download_button(
            "⬇️ Unduh Backup Data User (JSON)",
            data=json.dumps(
                db, ensure_ascii=False, indent=2
            ),
            file_name="auth_users_backup.json",
            mime="application/json",
            use_container_width=True,
        )

        backup_file = st.file_uploader(
            "Pulihkan dari backup (JSON)",
            type=["json"],
            key="auth_restore_file",
        )

        if backup_file is not None and st.button(
            "♻️ Pulihkan Data User",
            key="auth_restore_btn",
            use_container_width=True,
            help="Menimpa SEMUA data akun saat ini.",
        ):
            try:
                restored = json.loads(
                    backup_file.getvalue().decode("utf-8")
                )
            except Exception:
                restored = None

            if not _valid_auth_db(restored):
                st.error("File backup tidak valid.")
            else:
                if not restored.get("cookie_secret"):
                    restored["cookie_secret"] = os.urandom(
                        32
                    ).hex()
                _save_auth_db(restored)
                st.success(
                    "Data user dipulihkan. Muat ulang halaman."
                )


def _render_change_password_self():
    """
    Menu "Ganti Password & Keamanan" untuk siapa pun yang
    sedang login (admin maupun user biasa), mengubah data
    akun miliknya sendiri.
    """

    db = _load_auth_db()

    username = st.session_state.auth_username

    if st.session_state.auth_role == "admin":
        kind, record = "admin", db["admin"]
    else:
        kind, record = "user", db["users"][username]

    with st.expander("🔑 Ganti Password & Keamanan"):

        with st.form("self_change_pwd_form"):

            cur_pwd = st.text_input(
                "Password Saat Ini", type="password"
            )
            new_pwd = st.text_input(
                "Password Baru", type="password"
            )
            new_pwd2 = st.text_input(
                "Konfirmasi Password Baru", type="password"
            )
            pwd_submitted = st.form_submit_button(
                "Ganti Password"
            )

        if pwd_submitted:

            db = _load_auth_db()

            record = (
                db["admin"]
                if kind == "admin"
                else db["users"][username]
            )

            if not _verify_password(
                cur_pwd, record["salt"], record["hash"]
            ):
                st.error("Password saat ini salah.")
            elif len(new_pwd) < 6:
                st.error("Password baru minimal 6 karakter.")
            elif new_pwd != new_pwd2:
                st.error("Konfirmasi password tidak sama.")
            else:
                salt_hex, digest = _hash_password(new_pwd)
                record["salt"] = salt_hex
                record["hash"] = digest
                _save_auth_db(db)
                _reissue_auth_token(
                    db,
                    username,
                    "admin" if kind == "admin" else "user",
                )
                st.success("Password berhasil diganti.")

        st.markdown("---")

        current_q = record.get("security_question")

        st.caption(
            "Pertanyaan keamanan (dipakai untuk reset "
            "password sendiri kalau lupa). "
            + (
                f"Saat ini: _{current_q}_"
                if current_q
                else "Belum diatur."
            )
        )

        with st.form("self_security_form"):

            sec_cur_pwd = st.text_input(
                "Password Saat Ini",
                type="password",
                key="sec_cur_pwd",
            )
            sec_question = st.selectbox(
                "Pertanyaan Keamanan",
                SECURITY_QUESTIONS,
                key="sec_question_select",
            )
            sec_answer = st.text_input(
                "Jawaban Keamanan", key="sec_answer_input"
            )
            sec_submitted = st.form_submit_button(
                "Simpan Pertanyaan Keamanan"
            )

        if sec_submitted:

            db = _load_auth_db()

            record = (
                db["admin"]
                if kind == "admin"
                else db["users"][username]
            )

            if not _verify_password(
                sec_cur_pwd, record["salt"], record["hash"]
            ):
                st.error("Password saat ini salah.")
            elif not sec_answer.strip():
                st.error("Jawaban keamanan wajib diisi.")
            else:
                _set_security_question(
                    db, kind, record, sec_question, sec_answer
                )
                st.success(
                    "Pertanyaan keamanan berhasil disimpan."
                )


# ---- KONSOLIDASI EXCEL: MULAI ----
# ============================================================
# KONSOLIDASI EXCEL
# Gabungkan data scan dari banyak file Excel & banyak sheet
# menjadi satu (REKAP SHEET + PIVOT). Logika pembacaan sheet
# mengikuti excel_multi_file_sheet_consolidator.html.
#
# Format sheet yang dikenali:
#   - 1 kolom  : Barcode (QTY otomatis 1)
#   - 2 kolom  : Barcode + QTY, atau Barcode + KOLI/KET (teks
#                di kolom 2 menjadi KET untuk baris-baris di
#                bawahnya)
#   - berpasangan multi-kolom: baris 1 berisi nama lokasi,
#     mis. WALL 1 | QTY | WALL 2 | QTY
#   - sheet TANPA judul (baris 1 langsung barcode) dikenali dari
#     bentuk sel baris 1 yang sama dengan isi kolomnya, sehingga
#     barcode pertama tidak salah dianggap nama lokasi.
#   - daftar barcode menyamping: beberapa kolom berisi barcode semua
#     (tanpa kolom QTY). Setiap sel = 1 barcode, KET = nama sheet
#     (atau judul kolom kalau ada). Dikenali kalau kolom 1 dan 2
#     sama-sama berisi barcode dengan bentuk yang sama.
# ============================================================

CONSOL_SKIP_SHEET = re.compile(
    r"^(TOTAL|REKAP|REKAP SHEET|PIVOT)$", re.IGNORECASE
)
CONSOL_SKIP_ORIGINAL = re.compile(
    r"^(REKAP SHEET|PIVOT)$", re.IGNORECASE
)
CONSOL_SKIP_WORDS_MULTI = re.compile(
    r"^(TOTAL|BARCODE|KODE)$", re.IGNORECASE
)
CONSOL_SKIP_WORDS_SINGLE = re.compile(
    r"^(BARCODE|KODE|ITEM|TOTAL)$", re.IGNORECASE
)
CONSOL_NUMBER = re.compile(
    r"^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$"
)
CONSOL_PREVIEW_ROWS = 500
# Sheet asli disalin lengkap dengan format kalau total sel satu file
# tidak lebih dari batas ini; file yang lebih besar disalin nilainya saja
# (supaya tetap cepat dan hemat memori).
CONSOL_FORMAT_COPY_MAX_CELLS = 400_000
CONSOL_REKAP_HEADER = ["BARCODE", "QTY", "RAK / KET", "SHEET", "FILE"]
CONSOL_EXCEL_NAME = "HASIL_REKAP_GABUNGAN_SO.xlsx"
CONSOL_CSV_NAME = "REKAP_SHEET_GABUNGAN.csv"


def consol_cell_text(value):
    """Isi sel sebagai teks (angka bulat tanpa '.0' / notasi ilmiah)."""

    if value is None:
        return ""

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    if isinstance(value, int):
        return str(value)

    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return ""

        if value == int(value) and abs(value) < 1e15:
            return str(int(value))

        return "%.15g" % value

    if isinstance(value, datetime):
        return value.isoformat(sep=" ")

    if hasattr(value, "isoformat"):
        return value.isoformat()

    return str(value)


def consol_parse_number(text):
    """Angka dari teks (koma dianggap desimal); None kalau bukan angka."""

    cleaned = str(text).replace(",", ".").strip()

    if not CONSOL_NUMBER.match(cleaned):
        return None

    try:
        number = float(cleaned)
    except ValueError:
        return None

    if number != number or number in (float("inf"), float("-inf")):
        return None

    return number


def consol_trim_rows(rows):
    """
    Buang baris kosong di atas/bawah dan kolom kosong di kiri/kanan,
    lalu ratakan lebar semua baris. Hasilnya: daftar baris dengan
    sel pertama = sel terisi pertama di sheet.
    """

    def filled(value):
        return value is not None and value != ""

    first = None
    last = None
    min_col = None
    max_col = None

    for i, row in enumerate(rows):
        cols = [j for j, v in enumerate(row) if filled(v)]

        if not cols:
            continue

        if first is None:
            first = i

        last = i

        min_col = (
            cols[0] if min_col is None else min(min_col, cols[0])
        )

        max_col = (
            cols[-1] if max_col is None else max(max_col, cols[-1])
        )

    if first is None:
        return []

    width = max_col - min_col + 1

    trimmed = []

    for row in rows[first:last + 1]:
        part = list(row[min_col:max_col + 1])

        if len(part) < width:
            part.extend([None] * (width - len(part)))

        trimmed.append(part)

    return trimmed


def consol_shape(text):
    """
    Bentuk teks: angka -> 9, huruf -> a, lainnya tetap.
    Contoh: h00000094351 -> a99999999999
    """

    shape = []

    for char in str(text):
        if char.isdigit():
            shape.append("9")
        elif char.isalpha():
            shape.append("a")
        else:
            shape.append(char)

    return "".join(shape)


def consol_shape_compress(shape):
    """Ringkas pengulangan: a99999999999 -> a9."""

    return re.sub(r"(.)\1+", r"\1", shape)


def consol_shapes_alike(first, second):
    """
    Dua bentuk dianggap sama kalau persis sama, atau (untuk kode
    panjang seperti barcode) pola huruf/angkanya sama dan panjangnya
    selisih paling banyak 3 karakter.
    """

    if first == second:
        return True

    if len(first) < 6 or len(second) < 6:
        return False

    return (
        abs(len(first) - len(second)) <= 3
        and consol_shape_compress(first) == consol_shape_compress(second)
    )


def consol_first_row_is_data(rows, sample_size=200):
    """
    True kalau baris pertama sebenarnya DATA (bukan judul/header).

    Sel di baris pertama dianggap data kalau bentuknya sama dengan
    sebagian besar isi kolomnya di bawah. Contoh: sheet tanpa judul
    yang A1-nya langsung barcode (h00000094351) seperti isi A2, A3,
    dst. Header sungguhan (WALL 1, QTY, ...) bentuknya beda dengan
    barcode di bawahnya.
    """

    if len(rows) < 2:
        return False

    first_row = rows[0]

    for col, value in enumerate(first_row):
        header = consol_cell_text(value).strip()

        if header == "":
            continue

        below = []

        for row in rows[1:sample_size + 1]:
            if col < len(row):
                text = consol_cell_text(row[col]).strip()

                if text != "":
                    below.append(text)

        if not below:
            continue

        shape = consol_shape(header)

        same = sum(
            1
            for text in below
            if consol_shapes_alike(consol_shape(text), shape)
        )

        if same * 2 >= len(below):
            return True

    return False


def consol_detect_barcode_grid(rows, sample_size=500):
    """
    Deteksi sheet yang beberapa kolomnya berisi barcode semua
    (barcode diinput menyamping, tanpa kolom QTY).

    Syarat: kolom 1 dan kolom 2 sama-sama berisi barcode dengan
    bentuk yang sama (mis. h00000094351). Kolom QTY (angka pendek)
    atau KET / KOLI (teks seperti "KOLI 1") bentuknya beda, jadi
    format 2 kolom biasa tidak terpengaruh.

    Return: (daftar_kolom_barcode, ada_header). Daftar kosong kalau
    bukan format ini.
    """

    if len(rows) < 2:
        return [], False

    width = len(rows[0])

    if width < 2:
        return [], False

    has_header = not consol_first_row_is_data(rows)

    body = rows[1:] if has_header else rows

    profiles = []

    for col in range(width):
        counts = {}

        total = 0

        for row in body[:sample_size]:
            if col >= len(row):
                continue

            text = consol_cell_text(row[col]).strip()

            if text == "":
                continue

            shape = consol_shape(text)

            counts[shape] = counts.get(shape, 0) + 1

            total += 1

        if not total:
            profiles.append(None)
            continue

        shape, count = max(counts.items(), key=lambda item: item[1])

        # bentuk barcode: cukup panjang & dominan di kolomnya
        if len(shape) >= 6 and count * 2 >= total:
            profiles.append(shape)
        else:
            profiles.append(None)

    if profiles[0] is None or profiles[1] is None:
        return [], has_header

    reference = profiles[0]

    if not consol_shapes_alike(reference, profiles[1]):
        return [], has_header

    columns = [
        col
        for col, shape in enumerate(profiles)
        if shape is not None and consol_shapes_alike(reference, shape)
    ]

    return columns, has_header


def consol_extract_sheet(
    rows,
    sheet_name,
    file_label,
    default_one=True,
):
    """
    Ubah satu sheet menjadi daftar record
    (BARCODE, COUNT, KET, SHEET, FILE).

    Return: (records, has_data)
    """

    records = []

    if not rows:
        return records, False

    first_row = rows[0]

    width = len(first_row)

    def text(row, col):
        if col < len(row):
            return consol_cell_text(row[col]).strip()

        return ""

    headers = [text(first_row, i) for i in range(width)]

    filled_headers = [h for h in headers if h != ""]

    is_multi_pair = (
        width >= 3
        and len(filled_headers) >= 2
        and not consol_first_row_is_data(rows)
    )

    empty_qty = 1 if default_one else 0

    has_data = False

    grid_columns, grid_has_header = consol_detect_barcode_grid(rows)

    if grid_columns:
        # Daftar barcode menyamping: setiap sel di kolom barcode =
        # 1 barcode. Urutan: kolom kiri ke kanan, tiap kolom dari atas
        # ke bawah. KET = judul kolom (kalau ada), selain itu nama sheet.
        start = 1 if grid_has_header else 0

        for c in grid_columns:
            title = headers[c] if grid_has_header else ""

            ket = (
                title
                if title and not CONSOL_SKIP_WORDS_SINGLE.match(title)
                else sheet_name
            )

            for r in range(start, len(rows)):
                barcode = text(rows[r], c)

                if not barcode or CONSOL_SKIP_WORDS_SINGLE.match(
                    barcode
                ):
                    continue

                has_data = True

                if empty_qty <= 0:
                    continue

                records.append(
                    (barcode, empty_qty, ket, sheet_name, file_label)
                )

        return records, has_data

    if is_multi_pair:
        # Layout berpasangan: WALL 1 | QTY | WALL 2 | QTY ...
        c = 0

        while c < width:
            location = headers[c]

            if not location:
                c += 1
                continue

            has_data = True

            for r in range(1, len(rows)):
                row = rows[r]

                barcode = text(row, c)
                qty_raw = text(row, c + 1)

                if not barcode or CONSOL_SKIP_WORDS_MULTI.match(
                    barcode
                ):
                    continue

                if qty_raw == "":
                    qty = empty_qty
                else:
                    parsed = consol_parse_number(qty_raw)

                    qty = (
                        parsed
                        if parsed is not None and parsed > 0
                        else empty_qty
                    )

                if qty <= 0:
                    continue

                records.append(
                    (barcode, qty, location, sheet_name, file_label)
                )

            c += 2  # lewati kolom QTY pasangannya

    else:
        # Format 1 kolom atau 2 kolom
        active_ket = sheet_name

        for row in rows:
            col0 = text(row, 0)
            col1 = text(row, 1)

            if not col0 or CONSOL_SKIP_WORDS_SINGLE.match(col0):
                continue

            has_data = True

            qty = 1

            if col1 != "":
                parsed = consol_parse_number(col1)

                if (
                    parsed is not None
                    and parsed > 0
                    and not re.search(r"[A-Za-z]", col1)
                ):
                    qty = parsed
                else:
                    # Kolom 2 berisi teks grup / keterangan
                    # (mis. KOLI 1) -> berlaku untuk baris di bawahnya
                    active_ket = col1
                    qty = empty_qty
            else:
                qty = empty_qty

            if qty <= 0:
                continue

            records.append(
                (col0, qty, active_ket, sheet_name, file_label)
            )

    return records, has_data


def consol_read_workbook(file_name, data):
    """
    Baca semua sheet satu file Excel.
    Return: [(nama_sheet, baris)] dengan baris = list nilai sel asli
    (mulai dari A1).
    """

    extension = file_name.lower().rsplit(".", 1)[-1]

    sheets = []

    if extension in ("xlsx", "xlsm"):
        workbook = load_workbook(
            io.BytesIO(data),
            read_only=True,
            data_only=True,
        )

        try:
            for worksheet in workbook.worksheets:
                rows = [
                    list(row)
                    for row in worksheet.iter_rows(values_only=True)
                ]

                sheets.append((worksheet.title, rows))
        finally:
            workbook.close()

        return sheets

    # .xls (format lama) -- butuh library xlrd
    try:
        import xlrd  # noqa: F401
    except ImportError:
        raise RuntimeError(
            "format .xls membutuhkan library xlrd yang belum "
            "terpasang. Simpan ulang file sebagai .xlsx lalu "
            "upload lagi."
        )

    frames = pd.read_excel(
        io.BytesIO(data),
        sheet_name=None,
        header=None,
        dtype=object,
        engine="xlrd",
    )

    for name, frame in frames.items():
        frame = frame.astype(object).where(frame.notna(), None)

        sheets.append((str(name), frame.values.tolist()))

    return sheets


def consol_natural_key(text):
    """Urutan alami: angka diurutkan sebagai angka (2 < 10)."""

    key = []

    for part in re.split(r"(\d+)", str(text)):
        if part == "":
            continue

        if part.isdigit():
            key.append((0, int(part), ""))
        else:
            key.append((1, 0, part.lower()))

    return key


def consol_number(value):
    """Angka bulat ditulis sebagai int, selain itu dibulatkan 6 desimal."""

    value = round(float(value), 6)

    return int(value) if value == int(value) else value


def consol_clean_cell(value):
    """Buang karakter yang tidak boleh ada di sel Excel."""

    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)

    return value


def consol_copy_sheet_formatted(source, target):
    """
    Salin satu sheet asli beserta tampilannya: nilai, format angka,
    font, warna isi, garis, perataan, lebar kolom, tinggi baris,
    sel gabungan, dan freeze panes.
    """

    for row in source.iter_rows():
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue

            new_cell = target.cell(
                row=cell.row,
                column=cell.column,
            )

            value = consol_clean_cell(cell.value)

            new_cell.value = value

            # teks yang kebetulan diawali "=" jangan jadi rumus
            if (
                isinstance(value, str)
                and value.startswith("=")
                and cell.data_type == "s"
            ):
                new_cell.data_type = "s"

            if cell.has_style:
                new_cell.font = shallow_copy(cell.font)
                new_cell.fill = shallow_copy(cell.fill)
                new_cell.border = shallow_copy(cell.border)
                new_cell.alignment = shallow_copy(cell.alignment)
                new_cell.protection = shallow_copy(cell.protection)
                new_cell.number_format = cell.number_format

    for letter, dim in source.column_dimensions.items():
        new_dim = target.column_dimensions[letter]

        new_dim.min = dim.min
        new_dim.max = dim.max
        new_dim.width = dim.width
        new_dim.hidden = dim.hidden

    for index, dim in source.row_dimensions.items():
        new_dim = target.row_dimensions[index]

        new_dim.height = dim.height
        new_dim.hidden = dim.hidden

    for merged in source.merged_cells.ranges:
        target.merge_cells(str(merged))

    if source.freeze_panes:
        target.freeze_panes = source.freeze_panes


def consol_process_files(
    files,
    skip_total=True,
    default_one=True,
    include_original=False,
):
    """
    files: [(nama_file, bytes)].

    Return dict: records, pivot (dict barcode -> total), file_count,
    sheet_count, errors, originals.
    """

    records = []
    pivot = {}
    originals = []
    sources = {}
    errors = []
    sheet_count = 0
    file_count = 0

    for file_idx, (file_name, data) in enumerate(files):
        file_label = re.sub(
            r"\.(xlsx|xls|xlsm)$",
            "",
            file_name,
            flags=re.IGNORECASE,
        )

        try:
            sheets = consol_read_workbook(file_name, data)
        except Exception as exc:
            errors.append(f'Gagal membaca "{file_name}": {exc}')
            continue

        file_count += 1

        if include_original:
            total_cells = sum(
                len(row)
                for _, sheet_rows in sheets
                for row in sheet_rows
            )

            sources[file_idx] = (data, total_cells)

        for raw_name, raw_rows in sheets:
            sheet_clean = str(raw_name).strip()

            if include_original:
                originals.append((file_idx, raw_name, raw_rows))

            if skip_total and CONSOL_SKIP_SHEET.match(sheet_clean):
                continue

            rows = consol_trim_rows(raw_rows)

            if not rows:
                continue

            sheet_records, has_data = consol_extract_sheet(
                rows,
                sheet_clean,
                file_label,
                default_one,
            )

            records.extend(sheet_records)

            for record in sheet_records:
                # Barcode di PIVOT disamakan jadi HURUF BESAR supaya
                # h00000097875 dan H00000097875 dihitung satu baris.
                # (REKAP SHEET tetap menyimpan barcode apa adanya.)
                pivot_key = str(record[0]).strip().upper()

                pivot[pivot_key] = (
                    pivot.get(pivot_key, 0) + record[1]
                )

            if has_data:
                sheet_count += 1

    return {
        "records": records,
        "pivot": pivot,
        "file_count": file_count,
        "sheet_count": sheet_count,
        "errors": errors,
        "originals": originals,
        "sources": sources,
    }


CONSOL_PIVOT_HEADER_FILL = "305496"
CONSOL_PIVOT_GROUP_FILL = "8EAADB"


def consol_write_rekap_pivots(sheet, records, start_col=7):
    """
    Tulis dua tabel bergaya pivot di REKAP SHEET, mulai kolom G:

      1. FILE | Sum of QTY                       (+ Grand Total)
      2. SHEET | RAK / KET | Sum of QTY         (subtotal per SHEET
         + Grand Total)

    Nilainya angka hasil hitung (bukan Pivot Table asli Excel),
    sama seperti sheet PIVOT. Pencocokan nama tidak membedakan
    huruf besar/kecil, seperti Pivot Table Excel.
    """

    def fold(text):
        return str(text).strip().casefold()

    file_totals = {}
    file_names = {}
    group_totals = {}
    group_names = {}
    ket_names = {}

    for _barcode, qty, ket, sheet_name, file_label in records:
        f_key = fold(file_label)
        file_names.setdefault(f_key, str(file_label).strip())
        file_totals[f_key] = file_totals.get(f_key, 0) + qty

        s_key = fold(sheet_name)
        group_names.setdefault(s_key, str(sheet_name).strip())

        k_key = (s_key, fold(ket))
        ket_names.setdefault(k_key, str(ket).strip())

        bucket = group_totals.setdefault(s_key, {})
        bucket[k_key] = bucket.get(k_key, 0) + qty

    if not file_totals:
        return

    white_bold = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor=CONSOL_PIVOT_HEADER_FILL)
    group_fill = PatternFill("solid", fgColor=CONSOL_PIVOT_GROUP_FILL)
    thin = Side(style="thin", color="A6A6A6")
    thin_black = Side(style="thin", color="000000")
    cell_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    total_border = Border(top=thin_black, bottom=thin_black)

    col_g, col_h, col_i = start_col, start_col + 1, start_col + 2

    def put(row, col, value, **style):
        cell = sheet.cell(
            row=row, column=col, value=consol_clean_cell(value)
        )

        if style.get("font"):
            cell.font = style["font"]

        if style.get("fill"):
            cell.fill = style["fill"]

        cell.border = style.get("border", cell_border)

        return cell

    # ---------- Pivot 1: FILE | Sum of QTY ----------

    row = 1

    put(row, col_g, "FILE", font=white_bold, fill=header_fill)
    put(row, col_h, "Sum of QTY", font=white_bold, fill=header_fill)

    for f_key in sorted(
        file_totals, key=lambda k: consol_natural_key(file_names[k])
    ):
        row += 1
        put(row, col_g, file_names[f_key])
        put(row, col_h, consol_number(file_totals[f_key]))

    row += 1

    put(row, col_g, "Grand Total", font=Font(bold=True),
        border=total_border)
    put(
        row,
        col_h,
        consol_number(sum(file_totals.values())),
        font=Font(bold=True),
        border=total_border,
    )

    # ---------- Pivot 2: SHEET | RAK / KET | Sum of QTY ----------

    row += 2

    put(row, col_g, "SHEET", font=white_bold, fill=header_fill)
    put(row, col_h, "RAK / KET", font=white_bold, fill=header_fill)
    put(row, col_i, "Sum of QTY", font=white_bold, fill=header_fill)

    grand = 0

    for s_key in sorted(
        group_totals, key=lambda k: consol_natural_key(group_names[k])
    ):
        bucket = group_totals[s_key]

        first = True

        for k_key in sorted(
            bucket, key=lambda k: consol_natural_key(ket_names[k])
        ):
            row += 1

            put(
                row,
                col_g,
                group_names[s_key] if first else None,
                fill=group_fill,
                font=white_bold,
                border=Border(left=thin, right=thin),
            )

            put(row, col_h, ket_names[k_key])
            put(row, col_i, consol_number(bucket[k_key]))

            first = False

        group_sum = sum(bucket.values())

        grand += group_sum

        row += 1

        for col in (col_g, col_h, col_i):
            put(row, col, None, font=white_bold, fill=group_fill)

        sheet.cell(row=row, column=col_g).value = (
            f"{consol_clean_cell(group_names[s_key])} Total"
        )
        sheet.cell(row=row, column=col_i).value = consol_number(group_sum)

    row += 1

    for col in (col_g, col_h, col_i):
        put(row, col, None, font=Font(bold=True), border=total_border)

    sheet.cell(row=row, column=col_g).value = "Grand Total"
    sheet.cell(row=row, column=col_i).value = consol_number(grand)

    # Lebar kolom
    longest_g = max(
        [len("Grand Total"), len("SHEET")]
        + [len(n) for n in file_names.values()]
        + [len(n) + 6 for n in group_names.values()]
    )

    longest_h = max(
        [len("Sum of QTY"), len("RAK / KET")]
        + [len(n) for n in ket_names.values()]
    )

    sheet.column_dimensions[get_column_letter(col_g)].width = (
        min(max(longest_g + 3, 14), 60)
    )
    sheet.column_dimensions[get_column_letter(col_h)].width = (
        min(max(longest_h + 3, 14), 40)
    )
    sheet.column_dimensions[get_column_letter(col_i)].width = 14

def consol_write_upload_sheet(workbook, pivot_items, title="UPLOAD"):
    """
    Sheet UPLOAD polos: langsung baris data Barcode & QTY
    tanpa header dan tanpa baris Grand Total (siap upload ke POS).
    """
    sheet = workbook.create_sheet(title)

    for barcode, total in pivot_items:
        sheet.append(
            [consol_clean_cell(barcode), consol_number(total)]
        )

    sheet.column_dimensions["A"].width = 24
    sheet.column_dimensions["B"].width = 16

    return sheet

def consol_write_scan_sheet(workbook, records, title="SCAN"):
    sheet = workbook.create_sheet(title)

    sheet.append(CONSOL_REKAP_HEADER)

    for barcode, qty, ket, sheet_name, file_label in records:
        sheet.append(
            [
                consol_clean_cell(barcode),
                consol_number(qty),
                consol_clean_cell(ket),
                consol_clean_cell(sheet_name),
                consol_clean_cell(file_label),
            ]
        )

    for cell in sheet[1]:
        cell.font = Font(bold=True)

    for letter, width in zip("ABCDE", (24, 10, 18, 18, 26)):
        sheet.column_dimensions[letter].width = width

    consol_write_rekap_pivots(sheet, records)

    return sheet

def consol_write_report_sheet(
    workbook,
    pivot_items,
    meta_map,
    report_date="",
    report_loc="",
    title="REPORT",
):
    """
    Membuat sheet REPORT di hasil Konsolidasi Excel:
      - Baris 1-2: Date & Loc
      - Tabel Atas: Rekap per Artikel (Artikel, Category, Description, Price [HJ], Sum of QTY, Total Price) + Grand Total
      - Tabel Bawah: Detail per Barcode (Barcode, Artikel, SKUName, Category, Description, Price [HJ], Sum of QTY, Total Price) + Grand Total
    """
    sheet = workbook.create_sheet(title, 0)  # ditaruh di sheet paling depan

    header_fill = PatternFill("solid", fgColor=NAVY)
    total_fill = PatternFill("solid", fgColor=LIGHT_GRAY)
    white_bold = Font(bold=True, color=WHITE)
    bold_font = Font(bold=True)
    thin = Side(style="thin", color="A6A6A6")
    double_b = Side(style="double", color=BLACK)
    grid_border = Border(left=thin, right=thin, top=thin, bottom=thin)
    total_border = Border(left=thin, right=thin, top=thin, bottom=double_b)

    # Header Date & Loc
    sheet["A1"] = "Date"
    sheet["A1"].font = bold_font
    sheet["B1"] = report_date or datetime.now().strftime("%Y-%m-%d")

    sheet["A2"] = "Loc"
    sheet["A2"].font = bold_font
    sheet["B2"] = report_loc or "-"

    # Bangun data detail per barcode dari pivot_items + meta_map
    detail_rows = []
    for barcode, qty in pivot_items:
        b_key = str(barcode).strip().lstrip("'").strip().upper()
        info = meta_map.get(b_key, {})
        detail_rows.append(
            {
                "Barcode": str(barcode).strip(),
                "Artikel": info.get("artikel", ""),
                "SKUName": info.get("sku", ""),
                "Category": info.get("cat", ""),
                "Description": info.get("desc", ""),
                "Price": float(info.get("hj", 0.0)),
                "Qty": consol_number(qty),
            }
        )

    # Agregasi tabel atas berdasarkan Artikel
    art_summary = {}
    for item in detail_rows:
        art_key = item["Artikel"] or "(Tanpa Artikel)"
        if art_key not in art_summary:
            art_summary[art_key] = {
                "Artikel": art_key,
                "Category": item["Category"],
                "Description": item["Description"],
                "Price": item["Price"],
                "Qty": 0,
            }
        art_summary[art_key]["Qty"] += item["Qty"]
        if art_summary[art_key]["Price"] == 0 and item["Price"] > 0:
            art_summary[art_key]["Price"] = item["Price"]
        if not art_summary[art_key]["Description"] and item["Description"]:
            art_summary[art_key]["Description"] = item["Description"]
        if not art_summary[art_key]["Category"] and item["Category"]:
            art_summary[art_key]["Category"] = item["Category"]

    art_list = sorted(art_summary.values(), key=lambda x: consol_natural_key(x["Artikel"]))

    # ---------------- TABEL ATAS: REKAP PER ARTIKEL ----------------
    top_header_row = 4
    top_headers = ["Artikel", "Category", "Description", "Price", "Sum of QTY", "Total Price"]
    for c_idx, h_text in enumerate(top_headers, start=1):
        c = sheet.cell(row=top_header_row, column=c_idx, value=h_text)
        c.font = white_bold
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = grid_border

    cur_row = top_header_row + 1
    top_start = cur_row
    for item in art_list:
        sheet.cell(row=cur_row, column=1, value=consol_clean_cell(item["Artikel"])).border = grid_border
        sheet.cell(row=cur_row, column=2, value=consol_clean_cell(item["Category"])).border = grid_border
        sheet.cell(row=cur_row, column=3, value=consol_clean_cell(item["Description"])).border = grid_border

        c_price = sheet.cell(row=cur_row, column=4, value=item["Price"])
        c_price.number_format = "#,##0"
        c_price.border = grid_border

        c_qty = sheet.cell(row=cur_row, column=5, value=consol_number(item["Qty"]))
        c_qty.number_format = "#,##0"
        c_qty.border = grid_border

        c_tot = sheet.cell(row=cur_row, column=6, value=f"=D{cur_row}*E{cur_row}")
        c_tot.number_format = "#,##0"
        c_tot.border = grid_border

        cur_row += 1

    top_end = cur_row - 1
    # Grand Total Tabel Atas
    for c_idx in range(1, 7):
        c = sheet.cell(row=cur_row, column=c_idx)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border

    sheet.cell(row=cur_row, column=1, value="Grand Total")
    if top_end >= top_start:
        c_gt_qty = sheet.cell(row=cur_row, column=5, value=f"=SUM(E{top_start}:E{top_end})")
        c_gt_tot = sheet.cell(row=cur_row, column=6, value=f"=SUM(F{top_start}:F{top_end})")
    else:
        c_gt_qty = sheet.cell(row=cur_row, column=5, value=0)
        c_gt_tot = sheet.cell(row=cur_row, column=6, value=0)
    c_gt_qty.number_format = "#,##0"
    c_gt_tot.number_format = "#,##0"

    # ---------------- TABEL BAWAH: DETAIL PER BARCODE ----------------
    cur_row += 3
    sheet.cell(row=cur_row, column=1, value="Detail").font = bold_font

    cur_row += 1
    bot_header_row = cur_row
    bot_headers = ["Barcode", "Artikel", "SKUName", "Category", "Description", "Price", "Sum of QTY", "Total Price"]
    for c_idx, h_text in enumerate(bot_headers, start=1):
        c = sheet.cell(row=bot_header_row, column=c_idx, value=h_text)
        c.font = white_bold
        c.fill = header_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = grid_border

    cur_row += 1
    bot_start = cur_row
    for item in detail_rows:
        sheet.cell(row=cur_row, column=1, value=consol_clean_cell(item["Barcode"])).border = grid_border
        sheet.cell(row=cur_row, column=2, value=consol_clean_cell(item["Artikel"])).border = grid_border
        sheet.cell(row=cur_row, column=3, value=consol_clean_cell(item["SKUName"])).border = grid_border
        sheet.cell(row=cur_row, column=4, value=consol_clean_cell(item["Category"])).border = grid_border
        sheet.cell(row=cur_row, column=5, value=consol_clean_cell(item["Description"])).border = grid_border

        c_price = sheet.cell(row=cur_row, column=6, value=item["Price"])
        c_price.number_format = "#,##0"
        c_price.border = grid_border

        c_qty = sheet.cell(row=cur_row, column=7, value=item["Qty"])
        c_qty.number_format = "#,##0"
        c_qty.border = grid_border

        c_tot = sheet.cell(row=cur_row, column=8, value=f"=F{cur_row}*G{cur_row}")
        c_tot.number_format = "#,##0"
        c_tot.border = grid_border

        cur_row += 1

    bot_end = cur_row - 1
    # Grand Total Tabel Bawah
    for c_idx in range(1, 9):
        c = sheet.cell(row=cur_row, column=c_idx)
        c.font = bold_font
        c.fill = total_fill
        c.border = total_border

    sheet.cell(row=cur_row, column=1, value="Grand Total")
    if bot_end >= bot_start:
        c_b_qty = sheet.cell(row=cur_row, column=7, value=f"=SUM(G{bot_start}:G{bot_end})")
        c_b_tot = sheet.cell(row=cur_row, column=8, value=f"=SUM(H{bot_start}:H{bot_end})")
    else:
        c_b_qty = sheet.cell(row=cur_row, column=7, value=0)
        c_b_tot = sheet.cell(row=cur_row, column=8, value=0)
    c_b_qty.number_format = "#,##0"
    c_b_tot.number_format = "#,##0"

    # Lebar kolom rapi
    col_widths = {
        "A": 20,
        "B": 24,
        "C": 36,
        "D": 24,
        "E": 34,
        "F": 16,
        "G": 14,
        "H": 18,
    }
    for col_let, w in col_widths.items():
        sheet.column_dimensions[col_let].width = w

    return sheet


def consol_build_excel(
    records,
    pivot_items,
    make_pivot=True,
    originals=None,
    total_files=1,
    sources=None,
    meta_map=None,
    report_date="",
    report_loc="",
):
    """Excel hasil: sheet REPORT (opsional), PIVOT, REKAP SHEET, (opsional) sheet asli."""

    workbook = Workbook()
    workbook.remove(workbook.active)

    bold = Font(bold=True)

    used_names = {"PIVOT", "REKAP SHEET", "REPORT", "UPLOAD"}

    if make_pivot:
        consol_write_upload_sheet(workbook, pivot_items, title="UPLOAD")
        
        sheet = workbook.create_sheet("PIVOT")

        sheet.append(["Row Labels", "Sum of QTY"])

        for barcode, total in pivot_items:
            sheet.append(
                [consol_clean_cell(barcode), consol_number(total)]
            )

        sheet.append(
            [
                "Grand Total",
                consol_number(sum(t for _, t in pivot_items)),
            ]
        )

        for cell in sheet[1]:
            cell.font = bold

        sheet.column_dimensions["A"].width = 24
        sheet.column_dimensions["B"].width = 16

    sheet = workbook.create_sheet("REKAP SHEET")

    sheet.append(CONSOL_REKAP_HEADER)

    for barcode, qty, ket, sheet_name, file_label in records:
        sheet.append(
            [
                consol_clean_cell(barcode),
                consol_number(qty),
                consol_clean_cell(ket),
                consol_clean_cell(sheet_name),
                consol_clean_cell(file_label),
            ]
        )

    for cell in sheet[1]:
        cell.font = bold

    for letter, width in zip("ABCDE", (24, 10, 18, 18, 26)):
        sheet.column_dimensions[letter].width = width

    if make_pivot:
        consol_write_rekap_pivots(sheet, records)

    source_books = {}

    def source_book(file_idx):
        """Buku asli (dengan format) untuk file ini, atau None."""

        if file_idx in source_books:
            return source_books[file_idx]

        book = None

        source = (sources or {}).get(file_idx)

        if source and source[1] <= CONSOL_FORMAT_COPY_MAX_CELLS:
            try:
                book = load_workbook(
                    io.BytesIO(source[0]),
                    data_only=True,
                )
            except Exception:
                book = None

        source_books[file_idx] = book

        return book

    for file_idx, sheet_name, rows in originals or []:
        if CONSOL_SKIP_ORIGINAL.match(str(sheet_name).strip()):
            continue

        prefix = f"F{file_idx + 1}_" if total_files > 1 else ""

        base = prefix + str(sheet_name).strip()

        target = base[:31]

        counter = 1

        while target.upper() in used_names:
            suffix = f"_{counter}"

            counter += 1

            target = base[: 31 - len(suffix)] + suffix

        used_names.add(target.upper())

        copied_sheet = workbook.create_sheet(target)

        copied = False

        book = source_book(file_idx)

        if book is not None and sheet_name in book.sheetnames:
            try:
                consol_copy_sheet_formatted(
                    book[sheet_name],
                    copied_sheet,
                )

                copied = True
            except Exception:
                workbook.remove(copied_sheet)

                copied_sheet = workbook.create_sheet(target)

        if not copied:
            # cadangan: salin nilainya saja
            for row in rows:
                copied_sheet.append(
                    [consol_clean_cell(v) for v in row]
                )

    if meta_map:
        consol_write_report_sheet(
            workbook,
            pivot_items,
            meta_map=meta_map,
            report_date=report_date,
            report_loc=report_loc,
        )

    buffer = io.BytesIO()

    workbook.save(buffer)

    return buffer.getvalue()


def consol_build_csv(records):
    """CSV REKAP SHEET (UTF-8 dengan BOM supaya aman dibuka di Excel)."""

    buffer = io.StringIO()

    writer = csv.writer(buffer, lineterminator="\n")

    writer.writerow(CONSOL_REKAP_HEADER)

    for barcode, qty, ket, sheet_name, file_label in records:
        writer.writerow(
            [barcode, consol_number(qty), ket, sheet_name, file_label]
        )

    return buffer.getvalue().encode("utf-8-sig")


def consol_run(
    files,
    skip_total=True,
    default_one=True,
    make_pivot=True,
    include_original=False,
    meta_map=None,
    report_date="",
    report_loc="",
):
    """Proses semua file lalu siapkan statistik, preview, dan file unduhan."""

    processed = consol_process_files(
        files,
        skip_total=skip_total,
        default_one=default_one,
        include_original=include_original,
    )

    records = processed["records"]

    pivot_items = sorted(
        processed["pivot"].items(),
        key=lambda item: consol_natural_key(item[0]),
    )

    total_qty = round(sum(r[1] for r in records), 6)

    result = {
        "file_count": processed["file_count"],
        "sheet_count": processed["sheet_count"],
        "row_count": len(records),
        "qty": total_qty,
        "unique": len(pivot_items),
        "errors": processed["errors"],
        "records": records,
        "pivot_preview": pd.DataFrame(
            [
                (b, consol_number(t))
                for b, t in pivot_items[:CONSOL_PREVIEW_ROWS]
            ],
            columns=["Row Labels (BARCODE)", "Sum of QTY"],
        ),
        "rekap_preview": pd.DataFrame(
            [
                (b, consol_number(q), k, s, f)
                for b, q, k, s, f in records[:CONSOL_PREVIEW_ROWS]
            ],
            columns=["BARCODE", "QTY", "RAK / KET", "SHEET", "FILE"],
        ),
        "excel": None,
        "csv": None,
        "excel_label": (
            "Download Hasil Excel (REPORT + PIVOT + REKAP SHEET)"
            if meta_map
            else (
                "Download Hasil Excel (PIVOT + REKAP SHEET)"
                if make_pivot
                else "Download Hasil Excel (REKAP SHEET)"
            )
        ),
    }

    if records:
        result["excel"] = consol_build_excel(
            records,
            pivot_items,
            make_pivot=make_pivot,
            originals=processed["originals"],
            total_files=len(files),
            sources=processed["sources"],
            meta_map=meta_map,
            report_date=report_date,
            report_loc=report_loc,
        )

        result["csv"] = consol_build_csv(records)

    return result


def consol_format_number(value):
    """Format angka gaya Indonesia: 1.234 atau 1.234,5."""

    value = consol_number(value)

    if isinstance(value, int):
        return f"{value:,}".replace(",", ".")

    text = f"{value:,.2f}".rstrip("0").rstrip(".")

    return text.replace(",", "X").replace(".", ",").replace("X", ".")


def render_consolidator_page():
    """Halaman menu 'Konsolidasi Excel'."""

    st.subheader("🧮 Konsolidasi Excel")

    st.caption(
        "Gabungkan data scan dari banyak file Excel & banyak sheet "
        "sekaligus menjadi satu (REKAP SHEET & PIVOT)."
    )

    reset_count = st.session_state.get("consol_reset_count", 0)

    st.markdown("**1. Upload file Excel** (bisa pilih beberapa file)")

    uploaded_files = st.file_uploader(
        "Pilih file Excel (.xlsx / .xls / .xlsm)",
        type=["xlsx", "xls", "xlsm"],
        accept_multiple_files=True,
        key=f"consol_files_{reset_count}",
        help=(
            "Mendukung upload banyak file sekaligus. Format 1 kolom "
            "(QTY otomatis 1), 2 kolom (Barcode + KOLI/KET atau "
            "Barcode + QTY), serta format berpasangan multi-kolom "
            "(WALL 1 | QTY | WALL 2 | QTY). File .xls lama "
            "sebaiknya disimpan dulu sebagai .xlsx."
        ),
    )

    skip_total = st.checkbox(
        "Abaikan sheet bernama TOTAL / REKAP / PIVOT",
        value=True,
        key="consol_skip_total",
    )

    default_one = st.checkbox(
        "Jadikan QTY = 1 jika kolom QTY kosong / bukan angka",
        value=True,
        key="consol_default_one",
    )

    make_pivot = st.checkbox(
        "Buat ringkasan sheet PIVOT otomatis",
        value=True,
        key="consol_make_pivot",
    )

    include_original = st.checkbox(
        "Sertakan sheet asli dari semua file ke hasil Excel",
        value=False,
        key="consol_include_original",
        help=(
            "Sheet asli disalin lengkap dengan lebar kolom, warna, "
            "format angka, dan sel gabungan. Untuk file yang sangat "
            "besar, hanya nilainya yang disalin. Sheet bernama "
            "PIVOT / REKAP SHEET tidak ikut disalin."
        ),
    )

    c_type, c_loc, c_date = st.columns([1.2, 1, 1])
    with c_type:
        consol_so_mode = st.selectbox(
            "Jenis SO (untuk Nama File)",
            ["SO IC", "SO MANDIRI"],
            key="consol_so_mode",
        )
    with c_loc:
        consol_loc = st.text_input(
            "Kode Lokasi / Initial",
            value="",
            placeholder="Contoh: HWR0059 / HTR",
            key="consol_report_loc",
        ).strip()
    with c_date:
        consol_date = st.text_input(
            "Tanggal SO",
            value=datetime.now().strftime("%Y-%m-%d"),
            key="consol_report_date",
        ).strip()

    make_report = st.checkbox(
        "Buat sheet REPORT otomatis (membutuhkan Master SKU .zip)",
        value=False,
        key="consol_make_report",
        help="Centang jika ingin menambahkan sheet REPORT berisi rekap per Artikel dan detail per Barcode lengkap dengan Category Name dan Price (HJ).",
    )

    _active_meta_map = None
    if make_report:
        consol_zip = st.file_uploader(
            "🗂️ Upload Master SKU (.zip)",
            type=["zip"],
            key="consol_sku_zip",
            help="Upload file .zip Master Data berisi kolom Barcode, SKU, Category, Description, dan HJ.",
        )
        if consol_zip is not None:
            _cz_sig = f"{consol_zip.name}_{consol_zip.size}"
            if st.session_state.get("sku_zip_sig") != _cz_sig:
                with st.spinner("Membaca Master Data SKU dari ZIP..."):
                    _s_map, _m_map = load_sku_master_zip(consol_zip.getvalue())
                    st.session_state["sku_master_map"] = _s_map
                    st.session_state["sku_meta_map"] = _m_map
                    st.session_state["sku_zip_sig"] = _cz_sig

        _active_meta_map = st.session_state.get("sku_meta_map") or {}
        if _active_meta_map:
            st.caption(f"✅ Master SKU aktif ({len(_active_meta_map):,} barcode) — sheet **REPORT** siap dibuat.")
        else:
            st.warning("⚠️ Upload file Master SKU (.zip) di atas agar sheet **REPORT** dapat diisi.")

    st.caption(
        "Setelah mengubah pilihan di atas, klik Proses lagi."
    )

    process_clicked = st.button(
        "Proses & Gabungkan Semua File",
        type="primary",
        disabled=not uploaded_files,
        use_container_width=True,
        key="consol_process",
    )

    if uploaded_files:
        st.caption(f"{len(uploaded_files)} file siap diproses.")

    if st.session_state.get("consol_result") or uploaded_files:
        if st.button(
            "Reset Pilihan",
            use_container_width=True,
            key="consol_reset",
        ):
            st.session_state.pop("consol_result", None)
            st.session_state["consol_reset_count"] = reset_count + 1
            st.rerun()

    if process_clicked and uploaded_files:
        payload = [(f.name, f.getvalue()) for f in uploaded_files]

        with st.spinner(f"Membaca {len(payload)} file..."):
            st.session_state["consol_result"] = consol_run(
                payload,
                skip_total=skip_total,
                default_one=default_one,
                make_pivot=make_pivot,
                include_original=include_original,
                meta_map=_active_meta_map,
                report_date=consol_date,
                report_loc=consol_loc,
            )

        _res = st.session_state["consol_result"]

        _names = ", ".join(name for name, _ in payload)

        log_activity(
            "Konsolidasi Excel",
            detail=f"{len(payload)} file: {_names}",
            result=(
                f"{_res['file_count']} file, "
                f"{_res['sheet_count']} sheet, "
                f"{_res['row_count']} baris, "
                f"QTY {consol_format_number(_res['qty'])}, "
                f"{_res['unique']} barcode unik"
            ),
        )

    result = st.session_state.get("consol_result")

    st.markdown("---")

    st.markdown("**2. Hasil rekap gabungan**")

    if not result:
        st.info(
            "Belum ada data. Pilih satu atau beberapa file Excel "
            "lalu klik Proses."
        )

        return

    for message in result["errors"]:
        st.error(message)

    if not result["row_count"]:
        st.warning(
            "Tidak ada data yang bisa digabungkan dari file yang "
            "dipilih."
        )

        return

    st.success(
        f"Selesai! {result['file_count']} file "
        f"({result['sheet_count']} sheet) berhasil digabungkan "
        f"menjadi {consol_format_number(result['row_count'])} baris."
    )

    col_files, col_rows, col_qty, col_unique = st.columns(4)

    col_files.metric(
        "File Diproses", consol_format_number(result["file_count"])
    )

    col_rows.metric(
        "Total Baris REKAP", consol_format_number(result["row_count"])
    )

    col_qty.metric(
        "Total QTY", consol_format_number(result["qty"])
    )

    col_unique.metric(
        "Barcode Unik (PIVOT)", consol_format_number(result["unique"])
    )

    with st.expander(
        "🔍 Preview Data Hasil Konsolidasi",
        expanded=False,
    ):
        tab_pivot, tab_rekap = st.tabs(
            ["Preview PIVOT", "Preview REKAP SHEET"]
        )

        with tab_pivot:
            st.dataframe(
                result["pivot_preview"],
                use_container_width=True,
                hide_index=True,
            )

            if result["unique"] > CONSOL_PREVIEW_ROWS:
                st.caption(
                    f"Menampilkan {CONSOL_PREVIEW_ROWS} baris pertama dari "
                    f"{consol_format_number(result['unique'])} barcode "
                    "unik. Download Excel untuk data lengkap."
                )

        with tab_rekap:
            st.dataframe(
                result["rekap_preview"],
                use_container_width=True,
                hide_index=True,
            )

            if result["row_count"] > CONSOL_PREVIEW_ROWS:
                st.caption(
                    f"Menampilkan {CONSOL_PREVIEW_ROWS} baris pertama dari "
                    f"{consol_format_number(result['row_count'])} baris. "
                    "Download Excel untuk data lengkap."
                )

    # Susun nama file: UPLOAD SO IC HTR 9 DES 2026.xlsx / UPLOAD SO MANDIRI HTR 9 DES 2026.xlsx
    _loc_raw = consol_loc.upper()
    _loc_init = (LOCATION_INITIALS.get(_loc_raw, _loc_raw) or "ALL").upper()
    _tgl_short = format_tanggal_short(consol_date).lstrip("0").upper() or datetime.now().strftime("%d %b %Y").lstrip("0").upper()
    _consol_filename = re.sub(
        r'[\\/*?:"<>|]+',
        "_",
        f"UPLOAD {consol_so_mode} {_loc_init} {_tgl_short}",
    ).strip() + ".xlsx"

    st.download_button(
        f"⬇️ Download {_consol_filename}",
        data=result["excel"],
        file_name=_consol_filename,
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
        use_container_width=True,
        key="consol_download_excel",
    )

    st.download_button(
        "Download CSV (REKAP SHEET)",
        data=result["csv"],
        file_name=CONSOL_CSV_NAME,
        mime="text/csv",
        use_container_width=True,
        key="consol_download_csv",
    )


# ---- KONSOLIDASI EXCEL: SELESAI ----


# Komponen penyimpan sesi: dipasang di setiap run (tak terlihat).
_auth_stored = _auth_storage_sync()

if "auth_username" not in st.session_state:
    _try_restore_session(_auth_stored)

if "auth_username" not in st.session_state:
    _render_login_page()
    st.stop()


with st.sidebar:

    st.markdown(
        f"👤 **{st.session_state.auth_display_name}** "
        f"(`{st.session_state.auth_username}`"
        + (
            ", admin"
            if st.session_state.auth_role == "admin"
            else ""
        )
        + ")"
    )

    _menu_options = [
        "📊 Analisa Stock Opname",
        "🧮 Konsolidasi Excel",
        "📦 Stock Report Generator",
    ]

    if st.session_state.auth_role == "admin":
        _menu_options.append("📜 Riwayat Aktivitas")

    st.radio(
        "Menu",
        _menu_options,
        key="app_menu",
    )

    show_more_menu = st.checkbox(
        "⚙️ Setting",
        value=False,
        key="show_more_sidebar_menu",
        help=(
            "Tampilkan menu Ganti Password & Keamanan"
            + (
                " dan Kelola Akses User."
                if st.session_state.auth_role == "admin"
                else "."
            )
        ),
    )

    if show_more_menu:
        _render_change_password_self()

    st.markdown("---")

if (
    st.session_state.auth_role == "admin"
    and st.session_state.get("show_more_sidebar_menu")
):
    with st.sidebar:
        _render_admin_panel()
        st.markdown("---")

# ---- STOCK REPORT GENERATOR: MULAI ----

def _load_stock_report_df(file_bytes, filename):
    """Membaca file .zip (.txt/.csv/.xlsx) atau .xlsx/.xls/.csv untuk Stock Summary Report."""
    ext = os.path.splitext(filename)[1].lower()
    use_cols_norm = {
        "storeinitial", "storename", "area", "barcode", "sku", "description",
        "kategory", "category", "artikel", "qtyavailable", "qtyopen",
        "totalhmavailable", "totalhjavailable", "waktutarik",
    }

    def _read_tabular_bytes(raw_b, inner_ext):
        if inner_ext in (".txt", ".csv"):
            first_line = raw_b[:8192].decode("utf-8-sig", errors="ignore").splitlines()[0]
            candidates = ["\t", "`", ";", "|", ","]
            sep = max(candidates, key=lambda s: first_line.count(s))
            for enc in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
                try:
                    return pd.read_csv(
                        io.BytesIO(raw_b),
                        sep=sep,
                        dtype=str,
                        encoding=enc,
                        usecols=lambda c: re.sub(r"[^a-z0-9]", "", str(c).lower()) in use_cols_norm,
                        on_bad_lines="skip",
                    )
                except Exception:
                    continue
            return pd.DataFrame()
        else:
            eng = "xlrd" if inner_ext == ".xls" else "openpyxl"
            return pd.read_excel(io.BytesIO(raw_b), engine=eng, dtype=str)

    raw_df = pd.DataFrame()
    if ext == ".zip":
        with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as zf:
            for member in zf.namelist():
                if member.endswith("/") or "__MACOSX" in member or os.path.basename(member).startswith("~$"):
                    continue
                m_ext = os.path.splitext(member)[1].lower()
                if m_ext in (".txt", ".csv", ".xlsx", ".xls"):
                    raw_df = _read_tabular_bytes(zf.read(member), m_ext)
                    if not raw_df.empty:
                        break
    else:
        raw_df = _read_tabular_bytes(file_bytes, ext)

    if raw_df.empty:
        return raw_df

    col_map = {}
    for c in raw_df.columns:
        n = re.sub(r"[^a-z0-9]", "", str(c).lower())
        if n == "storeinitial":
            col_map[c] = "Store Initial"
        elif n == "storename":
            col_map[c] = "Store Name"
        elif n == "area":
            col_map[c] = "Area"
        elif n == "barcode":
            col_map[c] = "Barcode"
        elif n == "sku":
            col_map[c] = "SKU"
        elif n == "description":
            col_map[c] = "Description"
        elif n in ("kategory", "category"):
            col_map[c] = "Category"
        elif n == "artikel":
            col_map[c] = "Artikel"
        elif n == "qtyavailable":
            col_map[c] = "Qty Available"
        elif n == "qtyopen":
            col_map[c] = "Qty Open"
        elif n == "totalhmavailable":
            col_map[c] = "Total HM Available"
        elif n == "totalhjavailable":
            col_map[c] = "Total HJ Available"
        elif n == "waktutarik":
            col_map[c] = "Waktu Tarik"

    df_s = raw_df.rename(columns=col_map).copy()
    for req in ("Store Initial", "Store Name", "Area", "Barcode", "Category", "Artikel"):
        if req not in df_s.columns:
            df_s[req] = ""
        df_s[req] = df_s[req].fillna("").astype(str).str.strip()

    # Jika Store Initial kosong (mis. file master Gaudi), isi otomatis dari Store Name
    empty_init_mask = df_s["Store Initial"].isin(["", "nan", "None"])
    df_s.loc[empty_init_mask, "Store Initial"] = df_s.loc[empty_init_mask, "Store Name"]

    df_s["Barcode"] = df_s["Barcode"].str.lstrip("'").str.strip()
    df_s["Area"] = df_s["Area"].replace({"": "(blank)", "nan": "(blank)", "None": "(blank)"})

    for num_c in ("Qty Available", "Qty Open", "Total HM Available", "Total HJ Available"):
        if num_c not in df_s.columns:
            df_s[num_c] = 0.0
        else:
            df_s[num_c] = pd.to_numeric(
                df_s[num_c].astype(str).str.replace(",", "", regex=False),
                errors="coerce",
            ).fillna(0.0)

    df_s["Qty Reserve"] = (df_s["Qty Available"] - df_s["Qty Open"]).round(2)
    return df_s

def _build_stock_summary_excel(summary_df, title_text, subtitle_text):
    """Membuat file Excel Stock Summary Report mirip tampilan gambar."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Stock Summary"

    navy_fill = PatternFill("solid", fgColor="1F4E78")
    zebra_fill = PatternFill("solid", fgColor="F2F4F8")
    total_fill = PatternFill("solid", fgColor="E9EDF4")
    title_font = Font(bold=True, size=14, color="1F4E78")
    sub_font = Font(italic=True, size=9, color="595959")
    hdr_font = Font(bold=True, color="FFFFFF")
    bold_font = Font(bold=True)
    red_font = Font(bold=False, color="FF0000")
    red_bold = Font(bold=True, color="FF0000")
    thin = Side(style="thin", color="D9D9D9")
    top_thin = Side(style="thin", color="1F4E78")
    double_b = Side(style="double", color="1F4E78")

    ws["A1"] = title_text
    ws["A1"].font = title_font
    ws["A2"] = subtitle_text
    ws["A2"].font = sub_font

    headers = [
        "Store Initial",
        "Area",
        "Qty Reserve",
        "Qty Open",
        "Qty Available",
        "Total HM Available",
        "Total HJ Available",
    ]
    hdr_row = 4
    for idx, h in enumerate(headers, start=1):
        c = ws.cell(row=hdr_row, column=idx, value=h)
        c.font = hdr_font
        c.fill = navy_fill
        c.alignment = Alignment(
            horizontal="left" if idx <= 2 else "right",
            vertical="center",
        )

    cur = hdr_row + 1
    start_data = cur
    for i, r in enumerate(summary_df.itertuples(index=False)):
        fill_row = zebra_fill if i % 2 == 1 else PatternFill(fill_type=None)
        vals = [
            r[0],
            r[1],
            float(r[2]),
            float(r[3]),
            float(r[4]),
            float(r[5]),
            float(r[6]),
        ]
        for c_i, val in enumerate(vals, start=1):
            cell = ws.cell(row=cur, column=c_i, value=val)
            if fill_row.fill_type:
                cell.fill = fill_row
            cell.border = Border(bottom=thin)
            if c_i == 1:
                cell.font = bold_font
            elif c_i == 3:
                cell.number_format = "#,##0"
                if val > 0:
                    cell.font = red_font
            elif c_i in (4, 5):
                cell.number_format = "#,##0"
                if c_i == 5:
                    cell.font = bold_font
            elif c_i in (6, 7):
                cell.number_format = '"Rp "#,##0'
                if c_i == 7:
                    cell.font = bold_font
        cur += 1

    end_data = cur - 1
    ws.cell(row=cur, column=1, value="Grand Total").font = bold_font
    ws.cell(row=cur, column=2, value="")
    for col_idx, col_let, num_fmt in [
        (3, "C", "#,##0"),
        (4, "D", "#,##0"),
        (5, "E", "#,##0"),
        (6, "F", '"Rp "#,##0'),
        (7, "G", '"Rp "#,##0'),
    ]:
        c = ws.cell(
            row=cur,
            column=col_idx,
            value=f"=SUM({col_let}{start_data}:{col_let}{end_data})" if end_data >= start_data else 0,
        )
        c.font = red_bold if col_idx == 3 and summary_df["Qty Reserve"].sum() > 0 else bold_font
        c.number_format = num_fmt

    for c_i in range(1, 8):
        c = ws.cell(row=cur, column=c_i)
        c.fill = total_fill
        c.border = Border(top=top_thin, bottom=double_b)

    for col_let, w in zip("ABCDEFG", (16, 18, 15, 14, 16, 22, 22)):
        ws.column_dimensions[col_let].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def render_stock_report_page():
    """Halaman menu 'Stock Report Generator'."""
    st.subheader("📦 Stock Report Generator")
    st.caption(
        "Upload file data stok (.zip atau .xlsx / .xls / .csv) untuk membuat Stock Summary Report per Store & Area."
    )

    up_stock = st.file_uploader(
        "Upload File Stock (.zip / .xlsx / .xls / .csv)",
        type=None,
        key="stock_report_uploader",
        help="Mendukung file .zip berisi .txt/.csv/.xlsx maupun file Excel/CSV langsung.",
    )

    if up_stock is not None:
        sig = f"{up_stock.name}_{up_stock.size}"
        if st.session_state.get("stock_rep_sig") != sig:
            with st.spinner("Membaca & memproses data stok..."):
                st.session_state["stock_rep_df"] = _load_stock_report_df(up_stock.getvalue(), up_stock.name)
                st.session_state["stock_rep_sig"] = sig

    df_stock = st.session_state.get("stock_rep_df")
    if df_stock is None or df_stock.empty:
        st.info("Silakan upload file `.zip` atau `.xlsx` data stok di atas untuk menampilkan laporan.")
        return

    col_f1, col_f2, col_f3 = st.columns([2, 1.5, 1.5])
    with col_f1:
        all_barcodes = sorted([b for b in df_stock["Barcode"].unique() if b])
        sel_barcodes = st.multiselect(
            "Filter Barcode (mis. LB003, LB003A)",
            options=all_barcodes,
            default=[],
            key="sr_filter_barcode",
        )
    with col_f2:
        all_cats = sorted([c for c in df_stock["Category"].unique() if c])
        sel_cats = st.multiselect(
            "Filter Category",
            options=all_cats,
            default=[],
            key="sr_filter_cat",
        )
    with col_f3:
        all_areas = sorted([a for a in df_stock["Area"].unique() if a])
        sel_areas = st.multiselect(
            "Filter Area",
            options=all_areas,
            default=[],
            key="sr_filter_area",
        )

    filtered = df_stock.copy()
    active_filters = []
    if sel_barcodes:
        filtered = filtered[filtered["Barcode"].isin(sel_barcodes)]
        active_filters.extend(sel_barcodes)
    if sel_cats:
        filtered = filtered[filtered["Category"].isin(sel_cats)]
        active_filters.extend(sel_cats)
    if sel_areas:
        filtered = filtered[filtered["Area"].isin(sel_areas)]
        active_filters.extend(sel_areas)

    if filtered.empty:
        st.warning("Tidak ada data yang cocok dengan filter yang dipilih.")
        return

    grp = (
        filtered.groupby(["Store Initial", "Area"], as_index=False)[
            ["Qty Reserve", "Qty Open", "Qty Available", "Total HM Available", "Total HJ Available"]
        ]
        .sum()
    )

    grp["_area_sort"] = grp["Area"].apply(lambda x: (0, "") if x == "(blank)" else (1, x.upper()))
    grp = grp.sort_values(["_area_sort", "Store Initial"]).drop(columns=["_area_sort"]).reset_index(drop=True)

    custom_sub = (
        f"SUMMARY {', '.join(sel_cats)}"
        if sel_cats and not sel_barcodes
        else ("SUMMARY FILTERED ITEMS" if active_filters else "ALL ITEMS")
    )
    report_title = f"STOCK SUMMARY REPORT - {custom_sub.upper()}"

    gen_time = ""
    if "Waktu Tarik" in filtered.columns and filtered["Waktu Tarik"].dropna().any():
        gen_time = str(filtered["Waktu Tarik"].dropna().iloc[0]).strip()
    if not gen_time:
        gen_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    filter_label = ", ".join(active_filters) if active_filters else "Semua Data"
    report_subtitle = f"Generated: {gen_time}  |  Active Filters: {filter_label}"

    def _fmt_int(v):
        return f"{float(v):,.0f}".replace(",", ".")

    def _fmt_rp(v):
        return f"Rp {float(v):,.0f}".replace(",", ".")

    rows_html = []
    for idx, r in grp.iterrows():
        bg = "#F2F4F8" if idx % 2 == 1 else "#FFFFFF"
        res_v = float(r["Qty Reserve"])
        res_color = "#FF0000" if res_v > 0 else "#111111"
        rows_html.append(
            f'<tr style="background:{bg};border-bottom:1px solid #E5E7EB;">'
            f'<td style="padding:5px 8px;font-weight:700;color:#111111;">{r["Store Initial"]}</td>'
            f'<td style="padding:5px 8px;color:#374151;">{r["Area"]}</td>'
            f'<td style="padding:5px 8px;text-align:right;color:{res_color};">{_fmt_int(res_v)}</td>'
            f'<td style="padding:5px 8px;text-align:right;color:#111111;">{_fmt_int(r["Qty Open"])}</td>'
            f'<td style="padding:5px 8px;text-align:right;font-weight:700;color:#111111;">{_fmt_int(r["Qty Available"])}</td>'
            f'<td style="padding:5px 8px;text-align:right;color:#111111;">{_fmt_rp(r["Total HM Available"])}</td>'
            f'<td style="padding:5px 8px;text-align:right;font-weight:700;color:#111111;">{_fmt_rp(r["Total HJ Available"])}</td>'
            f"</tr>"
        )

    gt_res = float(grp["Qty Reserve"].sum())
    gt_res_color = "#FF0000" if gt_res > 0 else "#111111"
    gt_row = (
        '<tr style="background:#E9EDF4;border-top:2px solid #1F4E78;border-bottom:3px double #1F4E78;font-weight:700;">'
        '<td style="padding:6px 8px;color:#111111;">Grand Total</td>'
        '<td style="padding:6px 8px;"></td>'
        f'<td style="padding:6px 8px;text-align:right;color:{gt_res_color};">{_fmt_int(gt_res)}</td>'
        f'<td style="padding:6px 8px;text-align:right;color:#111111;">{_fmt_int(grp["Qty Open"].sum())}</td>'
        f'<td style="padding:6px 8px;text-align:right;color:#111111;">{_fmt_int(grp["Qty Available"].sum())}</td>'
        f'<td style="padding:6px 8px;text-align:right;color:#111111;">{_fmt_rp(grp["Total HM Available"].sum())}</td>'
        f'<td style="padding:6px 8px;text-align:right;color:#111111;">{_fmt_rp(grp["Total HJ Available"].sum())}</td>'
        "</tr>"
    )

    html_block = (
        '<div style="background:#FFFFFF;padding:14px;border-radius:8px;border:1px solid #D1D5DB;overflow-x:auto;">'
        f'<div style="font-size:18px;font-weight:800;color:#1F4E78;margin-bottom:2px;">{report_title}</div>'
        f'<div style="font-size:12px;font-style:italic;color:#6B7280;margin-bottom:10px;">{report_subtitle}</div>'
        '<table style="width:100%;border-collapse:collapse;font-size:13px;font-family:Calibri,Arial,sans-serif;">'
        '<thead><tr style="background:#1F4E78;color:#FFFFFF;">'
        '<th style="padding:7px 8px;text-align:left;">Store Initial</th>'
        '<th style="padding:7px 8px;text-align:left;">Area</th>'
        '<th style="padding:7px 8px;text-align:right;">Qty Reserve</th>'
        '<th style="padding:7px 8px;text-align:right;">Qty Open</th>'
        '<th style="padding:7px 8px;text-align:right;">Qty Available</th>'
        '<th style="padding:7px 8px;text-align:right;">Total HM Available</th>'
        '<th style="padding:7px 8px;text-align:right;">Total HJ Available</th>'
        "</tr></thead>"
        f"<tbody>{''.join(rows_html)}{gt_row}</tbody>"
        "</table></div>"
    )
    st.markdown(html_block, unsafe_allow_html=True)

    st.write("")
    excel_out = _build_stock_summary_excel(grp, report_title, report_subtitle)
    st.download_button(
        "⬇️ Download Stock Summary Report (.xlsx)",
        data=excel_out,
        file_name=f"STOCK_SUMMARY_REPORT_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
        use_container_width=True,
        key="sr_download_excel",
    )

# ---- STOCK REPORT GENERATOR: SELESAI ----

# ============================================================
# MENU: KONSOLIDASI EXCEL (halaman terpisah dari Analisa SO)
# ============================================================

if (
    st.session_state.get("app_menu") == "📜 Riwayat Aktivitas"
    and st.session_state.get("auth_role") == "admin"
):
    _render_app_header()

    render_history_page()

    st.stop()


if st.session_state.get("app_menu") == "🧮 Konsolidasi Excel":
    _render_app_header()

    render_consolidator_page()

    st.stop()

if st.session_state.get("app_menu") == "📦 Stock Report Generator":
    _render_app_header()

    render_stock_report_page()

    st.stop()

# ============================================================
# SIDEBAR
# ============================================================

_render_app_header()

st.caption(
    "Unggah file Data mentah Stock Opname (.xlsx / .csv) "
    "untuk melakukan parsing, kategorisasi otomatis, dan export laporan terstruktur."
)

with st.sidebar:

    st.header(
        "⚙️ Upload File"
    )

    uploaded_file = st.file_uploader(
        "Input File",
        type=[
            "xlsx",
            "xls",
            "csv",
        ],
        help=(
            "Mendukung Excel XLSX/XLS dan CSV."
        ),
    )

    _sku_master_map = st.session_state.get("sku_master_map") or {}
    _sku_meta_map = st.session_state.get("sku_meta_map") or {}

    with st.expander(
        "🗂️ Master Data SKU (.zip)"
        + (f" ({len(_sku_master_map):,})" if _sku_master_map else ""),
        expanded=False,
    ):
        sku_zip_file = st.file_uploader(
            "Upload Master SKU (.zip)",
            type=["zip"],
            key="sku_master_zip_uploader",
            help="Upload file .zip Master Data (berisi .txt / .csv / .xlsx dengan kolom Barcode dan SKU).",
        )

        if sku_zip_file is not None:
            _zip_sig = f"{sku_zip_file.name}_{sku_zip_file.size}"
            if st.session_state.get("sku_zip_sig") != _zip_sig:
                with st.spinner("Membaca Master Data SKU dari ZIP..."):
                    _s_map, _m_map = load_sku_master_zip(sku_zip_file.getvalue())
                    st.session_state["sku_master_map"] = _s_map
                    st.session_state["sku_meta_map"] = _m_map
                    st.session_state["sku_zip_sig"] = _zip_sig
                    _sku_master_map = _s_map
                    _sku_meta_map = _m_map

        if _sku_master_map:
            st.caption(f"✅ Master SKU aktif: **{len(_sku_master_map):,}** barcode.")

    _prev_so_label = st.session_state.get("prev_so_label") or ""
    _prev_so_map = st.session_state.get("prev_so_map") or {}

    with st.expander(
        "📂 Compare SO Sebelumnya"
        + (f" ({_prev_so_label})" if _prev_so_label else ""),
        expanded=False,
    ):
        prev_so_file = st.file_uploader(
            "Upload File Analisa SO Sebelumnya (.xlsx / .csv)",
            type=None,
            key="prev_so_uploader",
            help="Upload file Excel laporan analisa SO periode sebelumnya untuk mengambil keterangan Remark sebagai pembanding.",
        )

        if prev_so_file is not None:
            _pso_sig = f"{prev_so_file.name}_{prev_so_file.size}"
            if st.session_state.get("prev_so_sig") != _pso_sig:
                with st.spinner("Membaca Remark SO sebelumnya..."):
                    _lbl, _pmap = load_prev_so_remarks(prev_so_file.getvalue(), prev_so_file.name)
                    st.session_state["prev_so_label"] = _lbl
                    st.session_state["prev_so_map"] = _pmap
                    st.session_state["prev_so_sig"] = _pso_sig
                    _prev_so_label = _lbl
                    _prev_so_map = _pmap

        if _prev_so_map:
            st.caption(f"✅ Data pembanding aktif: **{_prev_so_label}** ({len(_prev_so_map):,} barcode).")
            if st.button("🗑️ Hapus Data Pembanding", key="clear_prev_so", use_container_width=True):
                for _k in ("prev_so_label", "prev_so_map", "prev_so_sig"):
                    st.session_state.pop(_k, None)
                st.rerun()

    st.markdown("---")


    report_type = st.radio(
        "Jenis Laporan",
        [
            "SO IC - Sementara (Tim Audit)",
            "SO IC - Final (Tim Audit)",
            "SO Mandiri (Toko)",
        ],
        index=1,
        help=(
            "SO IC (Sementara / Final): lengkap dengan "
            "kolom HM/Total HM dan perhitungan deduct di "
            "Excel & Berita Acara. SO Mandiri: tanpa kolom "
            "HM/Total HM dan tanpa perhitungan deduct, "
            "untuk SO yang dilakukan store secara mandiri. "
            "Email: Sementara & Mandiri = tabel rekap; "
            "Final = lengkap dengan Total HM & perhitungan "
            "deduct."
        ),
    )

    # is_final = laporan lengkap (HM + deduct) => semua SO IC.
    is_final = report_type.startswith("SO IC")

    if report_type.startswith("SO IC - Sementara"):
        so_stage = "Sementara"
    elif report_type.startswith("SO IC - Final"):
        so_stage = "Final"
    else:
        so_stage = "Mandiri"

    if is_final:

        penalty_percent = st.number_input(
            "Persentase Denda (%)",
            min_value=0.0,
            max_value=100.0,
            value=30.0,
            step=10.0,
            format="%.2f",
        )

        compensation = st.number_input(
            "Nilai Kompensasi (Rp)",
            min_value=0.0,
            value=0.0,
            step=50_000.0,
            format="%.0f",
        )

        compensation_note = st.text_area(
            "Catatan Kompensasi",
            placeholder=(
                "Contoh: Kompensasi sesuai "
                "kebijakan periode berjalan."
            ),
        )

    else:

        penalty_percent = 0.0
        compensation = 0.0
        compensation_note = ""

    # ---- SCAN: MULAI ----
    # Sheet SCAN di Excel hasil Analisa = data REKAP SHEET dari
    # menu Konsolidasi Excel (hasil proses terakhir di sesi ini).
    _scan_source = st.session_state.get("consol_result") or {}

    _scan_records = _scan_source.get("records") or []

    scan_rows = None

    if _scan_records:
        if st.checkbox(
            "Tambahkan sheet SCAN "
            f"({consol_format_number(len(_scan_records))} baris)",
            value=True,
            key="include_scan_sheet",
            help=(
                "Isi sheet SCAN diambil dari REKAP SHEET hasil menu "
                "Konsolidasi Excel yang terakhir diproses "
                f"({_scan_source.get('file_count', 0)} file): "
                "BARCODE, QTY, RAK / KET, SHEET, FILE."
            ),
        ):
            scan_rows = _scan_records
    else:
        st.caption(
            "ℹ️ Sheet SCAN: proses file scan di menu 🧮 Konsolidasi "
            "Excel dulu, lalu kembali ke sini."
        )
    # ---- SCAN: SELESAI ----

    st.markdown("---")

    with st.expander(
        "📝 Data Berita Acara",
        expanded=False,
    ):

        ba_company = st.text_input(
            "Nama Perusahaan (Letterhead)",
            value="",
            placeholder="HARDWARE",
        )

        ba_kepada = st.text_input(
            "Kepada",
            value="",
            placeholder="Asenk",
        )

        ba_perihal = st.text_input(
            "Perihal",
            value=(
                "Posting Adjustment SO IC"
            ),
        )

        ba_no_adjustment = st.text_input(
            "No. ADJUSTMENT",
            value="",
            placeholder="ADJ/09/2026/000000001",
        )

        ba_tanggal_so = st.text_input(
            "Tanggal SO (untuk kalimat BA)",
            value="",
            placeholder="2 September 2026",
        )

        ba_kota = st.text_input(
            "Kota",
            value="Jakarta",
        )

        ba_tanggal_ba = st.text_input(
            "Tanggal Berita Acara",
            value="",
            placeholder="7 September 2026",
        )

        st.caption("Tanda tangan")

        ba_dibuat_oleh = st.text_input(
            "Dibuat oleh",
            value="",
            placeholder="Indra",
        )

        ba_mengetahui = st.text_input(
            "Mengetahui (pisahkan koma)",
            value="",
            placeholder="Asenk, Bpk. Jeffry, Risviana, Bpk. Yudi",
        )

        ba_menyetujui = st.text_input(
            "Menyetujui (pisahkan koma)",
            value="",
            placeholder="Bpk. Andi. S",
        )

    with st.expander(
        "✉️ Data Email Analisa",
        expanded=False,
    ):

        email_sender = st.text_input(
            "Nama pengirim",
            value="",
            placeholder="Indra",
        )

    st.markdown("---")

    if st.button("🚪 Logout", use_container_width=True):
        _do_logout()
        st.rerun()


# ============================================================
# NO FILE
# ============================================================

if uploaded_file is None:

    st.info(
        "Silakan upload file melalui sidebar."
    )

    st.markdown(
        """
### Kolom yang diperlukan

File mentah minimal harus memiliki:

- `OpnameNo`
- `Date`
- `Loc`
- `Golongan`
- `Artikel`
- `Barcode`
- `Qty POS`
- `Qty Fisik`
- `Price`

Kolom berikut **opsional** (kalau tidak ada, otomatis diisi 0):

- `HM`

Header dapat berada di bawah beberapa baris awal karena
aplikasi melakukan deteksi header secara otomatis.
"""
    )

    st.stop()


# ============================================================
# READ INPUT
# ============================================================

file_bytes = uploaded_file.getvalue()
filename = uploaded_file.name.lower()

try:

    if filename.endswith(".csv"):

        df_raw = read_csv_auto(
            file_bytes
        )

        selected_sheet = "CSV"

    else:

        if (
            filename.endswith(".xls")
            and not filename.endswith(
                ".xlsx"
            )
        ):
            extension = ".xls"
        else:
            extension = ".xlsx"

        excel = load_excel_file(
            file_bytes,
            extension,
        )

        sheets = excel.sheet_names

        # Prioritas DATA
        if "DATA" in sheets:
            default_index = sheets.index(
                "DATA"
            )

        elif "Data" in sheets:
            default_index = sheets.index(
                "Data"
            )

        else:
            default_index = 0

        selected_sheet = st.sidebar.selectbox(
            "Sheet Data",
            sheets,
            index=default_index,
        )

        df_raw = load_excel_sheet(
            excel,
            selected_sheet,
        )

except Exception as exc:

    st.error(
        f"Gagal membaca file: {exc}"
    )

    st.stop()


# ============================================================
# PROCESS
# ============================================================

try:

    _std_df_raw = map_standard_columns(
        df_raw
    )

    hm_missing = (
        "HM" not in _std_df_raw.columns
    )

    rows_skipped_no_barcode = 0

    if "Barcode" in _std_df_raw.columns:
        _barcode_check = (
            _std_df_raw["Barcode"]
            .fillna("")
            .astype(str)
            .str.strip()
        )

        rows_skipped_no_barcode = int(
            (_barcode_check == "").sum()
        )

    df = prepare_data(
        df_raw
    )

    # Cocokkan Barcode dengan Master SKU dari file ZIP
    # (cocokkan persis maupun tanpa angka 0 di depan: 000000226054 <-> 226054)
    if _sku_master_map:
        _norm_master = {}
        for _mk, _mv in _sku_master_map.items():
            _norm_master[_mk] = _mv
            _stripped = _mk.lstrip("0")
            if _stripped and _stripped not in _norm_master:
                _norm_master[_stripped] = _mv

        clean_barcode_key = df["Barcode"].str.strip().str.lstrip("'").str.strip().str.upper()
        mapped_sku = clean_barcode_key.map(_norm_master)
        mapped_sku = mapped_sku.fillna(clean_barcode_key.str.lstrip("0").map(_norm_master))
        df["SKU"] = mapped_sku.fillna(df["SKU"])

    # Cocokkan Remark dari SO sebelumnya (jika di-upload)
    prev_so_col_name = None
    if _prev_so_map and _prev_so_label:
        prev_so_col_name = _prev_so_label
        _bc_prev = df["Barcode"].str.strip().str.lstrip("'").str.strip().str.upper()
        df[prev_so_col_name] = _bc_prev.map(_prev_so_map).fillna("-")
        df["Feedback"] = ""

    # Isi Lokasi Scan dari hasil konsolidasi Excel (format: "RAK / KET (QTY)")
    # Mendukung pencocokan persis maupun tanpa nol di depan (000000232407 <-> 232407)
    _consol_records = (st.session_state.get("consol_result") or {}).get("records") or []
    if _consol_records:
        _loc_qty = {}
        for _b, _q, _ket, _sh, _fl in _consol_records:
            _b_key = str(_b).strip().lstrip("'").strip().upper()
            _k_label = str(_ket or _sh or "").strip()
            if not _b_key or not _k_label:
                continue
            _bucket = _loc_qty.setdefault(_b_key, {})
            _bucket[_k_label] = _bucket.get(_k_label, 0) + consol_number(_q)

        _loc_map = {}
        for _bk, _kv in _loc_qty.items():
            _formatted_loc = ", ".join(f"{_k} ({consol_number(_v)})" for _k, _v in _kv.items())
            _loc_map[_bk] = _formatted_loc
            _stripped_bk = _bk.lstrip("0")
            if _stripped_bk and _stripped_bk not in _loc_map:
                _loc_map[_stripped_bk] = _formatted_loc

        _clean_bc = df["Barcode"].str.strip().str.lstrip("'").str.strip().str.upper()
        _mapped_loc = _clean_bc.map(_loc_map)
        _mapped_loc = _mapped_loc.fillna(_clean_bc.str.lstrip("0").map(_loc_map))
        df["Lokasi Scan"] = _mapped_loc.fillna("#N/A")
    else:
        df["Lokasi Scan"] = "#N/A"

    # ========================================================
    # KOREKSI CEPAT LANGSUNG DI WEB (MENYATU DENGAN BARIS TOTAL)
    # ========================================================
    _editor_sig = f"{uploaded_file.name}_{len(file_bytes)}_{selected_sheet}"
    if st.session_state.get("so_editor_sig") != _editor_sig:
        st.session_state["so_editor_sig"] = _editor_sig
        st.session_state["so_edits"] = {}

    _edits = st.session_state.setdefault("so_edits", {})

    # Terapkan perubahan Qty Fisik sebelumnya dari session_state
    if _edits:
        for _idx, _new_fisik in _edits.items():
            if _idx in df.index:
                df.at[_idx, "Qty Fisik"] = _new_fisik

        df["Selisih"] = (df["Qty Fisik"] - df["Qty POS"]).round(6)
        df["Total"] = (df["Selisih"] * df["Price"]).round(2)
        df["Total HM"] = (df["Selisih"] * df["HM"]).round(2)

    with st.expander(
        "✏️ Koreksi Cepat Data (Edit Qty Fisik Langsung)",
        expanded=bool(_edits),
    ):
        st.caption(
            "Ubah angka pada kolom **Qty Fisik** jika ada koreksi hasil kroscek. "
            "Seluruh kategori, KPI, Deduct, Excel, Word, dan Email akan otomatis terhitung ulang."
        )

        f_col1, f_col2, f_col3 = st.columns([2, 2, 1])
        with f_col1:
            search_kw = st.text_input(
                "Cari Barcode / Artikel",
                placeholder="Ketik barcode atau artikel...",
                key="so_editor_search",
            ).strip().lower()
        with f_col2:
            only_diff = st.checkbox(
                "Hanya tampilkan yang ada selisih (disarankan)",
                value=True,
                key="so_editor_only_diff",
            )
        with f_col3:
            st.write("")
            if _edits and st.button("🔄 Reset Edit", use_container_width=True):
                st.session_state["so_edits"] = {}
                st.rerun()

        view_mask = pd.Series(True, index=df.index)
        if only_diff:
            # Tetap tampilkan baris yang sudah terlanjur diedit meski selisihnya jadi 0
            view_mask &= (df["Selisih"] != 0) | (df.index.isin(_edits.keys()))
        if search_kw:
            view_mask &= (
                df["Barcode"].str.lower().str.contains(search_kw, na=False)
                | df["Artikel"].str.lower().str.contains(search_kw, na=False)
            )

        edit_cols = ["Barcode", "Golongan", "Artikel", "Price", "Qty POS", "Qty Fisik", "Selisih"]
        if is_final:
            edit_cols.append("HM")

        # Semua kolom dikunci kecuali "Qty Fisik"
        locked_cols = [c for c in edit_cols if c != "Qty Fisik"]

        # Gabungkan data yang ditampilkan dengan 1 baris TOTAL di paling bawah
        filtered_df = df.loc[view_mask, edit_cols].copy()
        total_row_dict = {
            "Barcode": "TOTAL",
            "Golongan": f"{len(filtered_df):,} baris",
            "Artikel": "",
            "Price": None,
            "Qty POS": float(filtered_df["Qty POS"].sum()),
            "Qty Fisik": float(filtered_df["Qty Fisik"].sum()),
            "Selisih": float(filtered_df["Selisih"].sum()),
        }
        if is_final:
            total_row_dict["HM"] = None

        total_row_df = pd.DataFrame([total_row_dict], index=[-1])
        combined_editor_df = pd.concat([filtered_df, total_row_df])[edit_cols]

        edited_view = st.data_editor(
            combined_editor_df,
            disabled=locked_cols,
            use_container_width=True,
            hide_index=True,
            key=f"so_data_editor_{_editor_sig}_{only_diff}_{search_kw}",
            column_config={
                "Price": st.column_config.NumberColumn("Price", format="%,.0f"),
                "Qty POS": st.column_config.NumberColumn("Qty POS", format="%,.0f"),
                "Qty Fisik": st.column_config.NumberColumn("Qty Fisik", min_value=0, step=1, format="%,.0f"),
                "Selisih": st.column_config.NumberColumn("Selisih", format="%,.0f"),
                "HM": st.column_config.NumberColumn("HM", format="%,.0f"),
            },
        )

        # Deteksi Qty Fisik yang baru saja diubah (abaikan baris __TOTAL_ROW__)
        changed = False
        for idx, row in edited_view.iterrows():
            if idx == -1 or idx not in df.index:
                continue

            old_fisik = float(df.at[idx, "Qty Fisik"])
            new_fisik = float(row["Qty Fisik"] if pd.notna(row["Qty Fisik"]) else old_fisik)

            if abs(new_fisik - old_fisik) > 1e-6:
                _edits[idx] = new_fisik
                changed = True

        if changed:
            st.rerun()

        if _edits:
            st.info(f"✅ Terdapat **{len(_edits)} baris** yang `Qty Fisik`-nya telah dikoreksi.")

    # Format khusus Gaudi (kategori UNIFORM, tidak ikut
    # deduct); brand dikenali dari kode Loc.
    categories = get_categories(
        df,
    )

    df = categorize(
        df,
        uniform=("UNIFORM" in categories),
    )

    summary = create_summary(
        df,
        categories,
    )

    metadata = get_metadata(
        df
    )
    metadata["UploadDate"] = metadata.get("Date", "")
    metadata["Date"] = add_one_day_date(metadata["UploadDate"])

    if hm_missing and is_final:
        st.warning(
            "⚠️ Kolom **HM** tidak ditemukan di file "
            "input. Nilai HM otomatis diisi 0 untuk "
            "seluruh baris."
        )

    if rows_skipped_no_barcode > 0:
        st.info(
            f"ℹ️ {rows_skipped_no_barcode} baris tanpa "
            "**Barcode** diabaikan (tidak ikut dihitung), "
            "kemungkinan baris subtotal ikutan dari file "
            "sumber."
        )

except Exception as exc:

    st.error(
        f"Gagal memproses data: {exc}"
    )

    with st.expander(
        "🔎 Header yang Terdeteksi"
    ):
        st.write(
            list(df_raw.columns)
        )

    st.stop()


# ============================================================
# DEDUCT CALCULATION
# ============================================================

total_hm = df[
    "Total HM"
].sum()

denda_value = (
    total_hm
    * penalty_percent
    / 100
)

total_hm_denda = (
    total_hm
    + denda_value
)

total_deduct = min(
    0,
    total_hm_denda
    + compensation,
)


# ============================================================
# RIWAYAT: UPLOAD SO
# ============================================================

_upload_sig = (
    f"{uploaded_file.name}|{len(file_bytes)}|"
    f"{selected_sheet}|{so_stage}"
)

if st.session_state.get("hist_last_upload") != _upload_sig:

    st.session_state["hist_last_upload"] = _upload_sig

    _g = summary[summary["Kategori"] == "GRAND TOTAL"].iloc[0]

    _hasil = (
        f"{len(df)} baris | Selisih {_g['Selisih']:,.0f} pcs | "
        f"Nilai Rp {_g['Nilai Selisih (Rp)']:,.0f}"
    )

    if is_final:
        _hasil += f" | Total Deduct Rp {total_deduct:,.0f}"

    log_activity(
        "Upload SO",
        detail=(
            f"{uploaded_file.name} (sheet {selected_sheet}) | "
            f"{report_type} | Loc {metadata['Loc'] or '-'} | "
            f"Tgl {metadata['Date'] or '-'} | "
            f"No {metadata['OpnameNo'] or '-'}"
        ),
        result=_hasil,
    )


# ============================================================
# METADATA
# ============================================================

metadata_line = (
    "📌 Metadata Laporan: "
    f"Lokasi {format_location_label(metadata['Loc']) or '-'} | "
    f"Tgl Upload {format_tanggal_short(metadata.get('UploadDate')) or '-'} | "
    f"Tanggal SO {format_tanggal_short(metadata['Date']) or '-'} | "
    f"No. Opname {metadata['OpnameNo'] or '-'}"
)

st.code(metadata_line, language=None)


# ============================================================
# KPI
# ============================================================

st.markdown(
    "## 📊 KPI"
)

grand = summary[
    summary["Kategori"]
    == "GRAND TOTAL"
].iloc[0]

if is_final:
    k1, k2, k3, k4, k5 = st.columns(5)
else:
    k1, k2, k3, k4 = st.columns(4)

with k1:
    st.metric(
        "Total Qty Fisik",
        f"{grand['Qty Fisik']:,.0f}",
    )

with k2:
    st.metric(
        "Total Qty POS",
        f"{grand['Qty POS']:,.0f}",
    )

with k3:
    st.metric(
        "Total Selisih Qty",
        f"{grand['Selisih']:,.0f}",
    )

with k4:
    st.metric(
        "Total Nilai Selisih",
        f"Rp {grand['Nilai Selisih (Rp)']:,.0f}",
    )

if is_final:
    with k5:
        st.metric(
            "Total Deduct",
            f"Rp {total_deduct:,.0f}",
        )


# ============================================================
# EXTRA KPI
# ============================================================

if is_final:

    a1, a2 = st.columns(2)

    with a1:
        st.metric(
            f"Total HM + Denda ({penalty_percent:.0f}%)",
            f"Rp {total_hm_denda:,.0f}",
        )

    with a2:
        st.metric(
            "Kompensasi",
            f"Rp {compensation:,.0f}",
        )


# ============================================================
# SUMMARY
# ============================================================

st.markdown(
    "## 📋 Rekapitulasi Kategori"
)

summary_display = summary.copy()

summary_numeric_cols = [
    "Qty Fisik",
    "Qty POS",
    "Selisih",
    "Nilai Selisih (Rp)",
]

if is_final:
    summary_numeric_cols += [
        "HM",
        "Total HM",
    ]
else:
    summary_display = summary_display.drop(
        columns=[
            "HM",
            "Total HM",
        ]
    )

for col in summary_numeric_cols:

    summary_display[col] = (
        summary_display[col]
        .map(
            lambda value:
            f"{value:,.0f}"
        )
    )

st.dataframe(
    summary_display,
    use_container_width=True,
    hide_index=True,
)


# ============================================================
# CATEGORY TABS
# ============================================================

with st.expander(
    "🔍 Detail Data Per Kategori",
    expanded=False,
):

    tabs = st.tabs(
        [
            (
                f"{category} "
                f"({len(df[df['Kategori'] == category])})"
            )
            for category in categories
        ]
    )

    for tab, category in zip(
        tabs,
        categories,
    ):

        with tab:

            part = df[
                df["Kategori"]
                == category
            ].copy()

            display_columns = [
                "Barcode",
                "Golongan",
                "Artikel",
                "Price",
                "Qty Fisik",
                "Qty POS",
                "Selisih",
                "Total",
                "Remark",
            ]

            column_config = {
                "Price":
                    st.column_config.NumberColumn(
                        "Price",
                        format="%,.0f",
                    ),

                "Qty Fisik":
                    st.column_config.NumberColumn(
                        "Qty Fisik",
                        format="%,.0f",
                    ),

                "Qty POS":
                    st.column_config.NumberColumn(
                        "Qty POS",
                        format="%,.0f",
                    ),

                "Selisih":
                    st.column_config.NumberColumn(
                        "Selisih",
                        format="%,.0f",
                    ),

                "Total":
                    st.column_config.NumberColumn(
                        "Total",
                        format="Rp %,.0f",
                    ),
            }

            if is_final:
                display_columns = (
                    display_columns[:8]
                    + [
                        "HM",
                        "Total HM",
                    ]
                    + display_columns[8:]
                )

                column_config[
                    "HM"
                ] = st.column_config.NumberColumn(
                    "HM",
                    format="%,.0f",
                )

                column_config[
                    "Total HM"
                ] = st.column_config.NumberColumn(
                    "Total HM",
                    format="Rp %,.0f",
                )

            st.dataframe(
                part[
                    display_columns
                ],
                use_container_width=True,
                hide_index=True,
                column_config=column_config,
            )

            if len(part) > 0:

                if is_final:
                    c1, c2, c3 = st.columns(3)
                else:
                    c1, c2 = st.columns(2)

                with c1:
                    st.metric(
                        "Qty Selisih",
                        f"{part['Selisih'].sum():,.0f}",
                    )

                with c2:
                    st.metric(
                        "Nilai Selisih",
                        f"Rp {part['Total'].sum():,.0f}",
                    )

                if is_final:
                    with c3:
                        st.metric(
                            "Total HM",
                            f"Rp {part['Total HM'].sum():,.0f}",
                        )


# ============================================================
# DEDUCT DETAIL
# ============================================================

st.markdown(
    "## 💰 Detail Perhitungan Deduct"
)

if is_final:

    d1, d2, d3, d4 = st.columns(4)

    with d1:
        st.metric(
            "Total HM",
            f"Rp {total_hm:,.0f}",
        )

    with d2:
        st.metric(
            f"Denda {penalty_percent:.0f}%",
            f"Rp {denda_value:,.0f}",
        )

    with d3:
        st.metric(
            "Kompensasi",
            f"Rp {compensation:,.0f}",
        )

    with d4:
        st.metric(
            "Total Deduct",
            f"Rp {total_deduct:,.0f}",
        )

    if compensation_note:
        st.info(
            f"Catatan Kompensasi: "
            f"{compensation_note}"
        )

else:

    st.caption(
        "Perhitungan deduct tidak berlaku untuk "
        "SO Mandiri."
    )


# ============================================================
# DATA PREVIEW
# ============================================================

with st.expander(
    "🔎 Preview Data Setelah Cleaning & Kategorisasi"
):

    preview_columns = [
        "OpnameNo",
        "Date",
        "Loc",
        "Golongan",
        "Artikel",
        "Barcode",
        "Qty POS",
        "Qty Fisik",
        "Price",
        "Selisih",
        "Total",
        "Kategori",
        "Remark",
    ]

    if is_final:
        preview_columns = (
            preview_columns[:9]
            + [
                "HM",
                "Total HM",
            ]
            + preview_columns[9:]
        )

    st.dataframe(
        df[
            preview_columns
        ],
        use_container_width=True,
        hide_index=True,
    )


# ============================================================
# EXPORT (AREA UNDUH LAPORAN)
# ============================================================

st.markdown("---")

st.markdown(
    "## 📦 Area Unduh Laporan"
)

# CSS: warna khusus tombol unduh Excel (hijau) & Word (biru),
# ditarget lewat key masing-masing tombol supaya tidak
# mempengaruhi tombol lain di halaman.
st.markdown(
    """
    <style>
    .st-key-download_excel_btn button {
        background-color: #1E8E3E;
        border-color: #1E8E3E;
        color: #FFFFFF;
    }
    .st-key-download_excel_btn button:hover {
        background-color: #167C33;
        border-color: #167C33;
        color: #FFFFFF;
    }
    .st-key-download_excel_btn button:focus {
        color: #FFFFFF;
    }
    .st-key-download_word_btn button {
        background-color: #1A73E8;
        border-color: #1A73E8;
        color: #FFFFFF;
    }
    .st-key-download_word_btn button:hover {
        background-color: #1558B0;
        border-color: #1558B0;
        color: #FFFFFF;
    }
    .st-key-download_word_btn button:focus {
        color: #FFFFFF;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

safe_loc = re.sub(
    r"[^A-Za-z0-9_-]+",
    "_",
    metadata["Loc"]
    or "ALL",
)

timestamp = datetime.now().strftime(
    "%Y%m%d_%H%M%S"
)

excel_bytes = None
ba_bytes = None

try:

    excel_bytes = create_final_excel(
        df=df,
        metadata=metadata,
        summary=summary,
        penalty_percent=(
            penalty_percent
            / 100
        ),
        compensation=compensation,
        compensation_note=(
            compensation_note
        ),
        include_hm=is_final,
        report_stage=so_stage,
        categories=categories,
        scan_rows=scan_rows,
        prev_so_col=prev_so_col_name,
    )

    _loc_code = str(metadata["Loc"] or "ALL").strip()
    _loc_init = (LOCATION_INITIALS.get(_loc_code, _loc_code) or "ALL").upper()
    _tgl_so_clean = format_tanggal_short(metadata["Date"]) or timestamp

    if so_stage == "Final":
        _raw_excel_name = f"FINAL ANALISA SO IC {_loc_init} {_tgl_so_clean}"
    elif so_stage == "Sementara":
        _raw_excel_name = f"ANALISA SEMENTARA SO IC {_loc_init} {_tgl_so_clean}"
    else:
        _raw_excel_name = f"ANALISA SO MANDIRI {_loc_init} {_tgl_so_clean}"

    output_filename = re.sub(
        r'[\\/*?:"<>|]+',
        "_",
        _raw_excel_name,
    ).strip() + ".xlsx"


except Exception as exc:

    st.error(
        f"Gagal membuat Excel "
        f"{so_stage.upper()}: {exc}"
    )

try:

    ba_bytes = create_berita_acara_docx(
        metadata=metadata,
        summary=summary,
        is_final=is_final,
        penalty_percent=penalty_percent,
        compensation=compensation,
        compensation_note=compensation_note,
        company_name=ba_company or "HARDWARE",
        kepada=ba_kepada,
        perihal=ba_perihal,
        no_adjustment=ba_no_adjustment,
        tanggal_so_text=(
            ba_tanggal_so
            or metadata["Date"]
            or "-"
        ),
        kota=ba_kota or "Jakarta",
        tanggal_ba_text=(
            ba_tanggal_ba
            or datetime.now().strftime("%d %B %Y")
        ),
        dibuat_oleh=ba_dibuat_oleh,
        mengetahui_list=[
            n.strip()
            for n in ba_mengetahui.split(",")
        ],
        menyetujui_list=[
            n.strip()
            for n in ba_menyetujui.split(",")
        ],
    )

    ba_filename = (
        f"BA_{so_stage.upper()}_SO_"
        f"{safe_loc}_{timestamp}.docx"
    )

except Exception as exc:

    st.error(
        f"Gagal membuat Berita Acara: {exc}"
    )

dl_col1, dl_col2 = st.columns(2)

with dl_col1:

    with st.container(border=True):

        st.markdown(
            "#### 📊 Laporan "
            + so_stage.upper()
        )

        st.caption(
            "Format: Microsoft Excel (.xlsx)"
        )

        if excel_bytes is not None:

            st.download_button(
                label="⬇️ Unduh Excel (.xlsx)",
                data=excel_bytes,
                file_name=output_filename,
                mime=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                ),
                use_container_width=True,
                type="primary",
                key="download_excel_btn",
            )

with dl_col2:

    with st.container(border=True):

        st.markdown(
            "#### 📄 Berita Acara"
        )

        st.caption(
            "Format: Microsoft Word (.docx)"
        )

        if ba_bytes is not None:

            st.download_button(
                label="⬇️ Unduh Word (.docx)",
                data=ba_bytes,
                file_name=ba_filename,
                mime=(
                    "application/vnd.openxmlformats-"
                    "officedocument.wordprocessingml.document"
                ),
                use_container_width=True,
                type="primary",
                key="download_word_btn",
            )


# ============================================================
# FORMAT EMAIL ANALISA SO
# ============================================================

st.markdown("---")

st.markdown(
    "## ✉️ Format Email Analisa SO"
)

email_subject, email_html = create_analisa_email(
    summary=summary,
    metadata=metadata,
    so_stage=so_stage,
    tanggal_so_text=ba_tanggal_so,
    sender_name=email_sender,
    penalty_percent=penalty_percent,
    compensation=compensation,
    compensation_note=compensation_note,
)

st.caption(
    "Subject (klik ikon salin di kanan atas kotak):"
)

st.code(
    email_subject,
    language=None,
)

st.caption(
    "Isi email — klik **Copy isi email**, lalu paste "
    "(Ctrl+V) di kolom compose Gmail/Outlook. Tabel, "
    "warna, dan format ikut tersalin."
)

render_email_preview(email_html)
