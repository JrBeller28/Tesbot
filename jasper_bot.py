#!/usr/bin/env python3
# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  JasperBot — GitHub Actions                                             ║
# ║  1 driver → 1 login → 6 tab (Cell 2/3/4/5/6/7)                             ║
# ║  Rebuilt dari notebook jasper_lagi.ipynb (versi Colab yang berhasil)    ║
# ╚══════════════════════════════════════════════════════════════════════════╝

import os, sys, time, glob, shutil, re, json, traceback, socket, ssl
from urllib.parse import urlsplit, urlunsplit
from urllib.request import Request, urlopen
from urllib.error import HTTPError, URLError
from datetime import datetime, timezone, timedelta

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.common.exceptions import TimeoutException, NoSuchElementException, WebDriverException
from selenium.webdriver.support import expected_conditions as EC

import gspread
from google.oauth2.service_account import Credentials
import openpyxl, xlrd

# =============================================================================
# KONFIGURASI
# =============================================================================
# Kredensial wajib disimpan sebagai GitHub Actions Secrets / environment variables.
# Jangan menaruh username/password langsung di source code.
USERNAME = os.environ.get("JASPER_USERNAME", "").strip()
PASSWORD = os.environ.get("JASPER_PASSWORD", "")
BASE_URL = os.environ.get(
    "JASPER_BASE_URL", "http://report.tangki.id/jasperserver"
).rstrip("/")
GSHEET_ID    = "1BTAVmWs-9GZpJcO2Kv2zEtV2jy680wHASboIeArqb9U"
WIB          = timezone(timedelta(hours=7))
TODAY_STR    = datetime.now(WIB).strftime("%Y-%m-%d")
TODAY_LABEL  = datetime.now(WIB).strftime("%Y%m%d")

DOWNLOAD_DIR    = "/tmp/jasper_downloads/"
C5_DOWNLOAD_DIR = "/tmp/erp_downloads/"
FOLDER_OUT      = "/tmp/jasper_exports/"
SEARCH_DIRS     = [DOWNLOAD_DIR, "/tmp", os.path.expanduser("~")]
C5_SEARCH_DIRS  = [C5_DOWNLOAD_DIR, "/tmp"]
EXTENSIONS      = ["*.xls", "*.xlsx", "*.XLS", "*.XLSX"]

ERP_URL  = os.environ.get("ERP_URL", "https://erp.tangki.id/webui/index.zul")
ERP_USER = os.environ.get("ERP_USERNAME", "").strip()
ERP_PASS = os.environ.get("ERP_PASSWORD", "")

for d in [DOWNLOAD_DIR, C5_DOWNLOAD_DIR, FOLDER_OUT]:
    os.makedirs(d, exist_ok=True)

# =============================================================================
# GOOGLE SHEETS AUTH  (service account dari env GSHEET_CREDENTIALS_B64)
# =============================================================================
def init_gc():
    import base64
    b64 = os.environ.get("GSHEET_CREDENTIALS_B64", "")
    if not b64:
        raise RuntimeError("GSHEET_CREDENTIALS_B64 tidak ditemukan di environment!")
    creds = Credentials.from_service_account_info(
        json.loads(base64.b64decode(b64).decode()),
        scopes=["https://www.googleapis.com/auth/spreadsheets",
                "https://www.googleapis.com/auth/drive"])
    return gspread.authorize(creds)

# =============================================================================
# DRIVER
# =============================================================================
def make_driver(download_dir=DOWNLOAD_DIR):
    opts = webdriver.ChromeOptions()
    opts.add_argument("--headless")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--window-size=1920,1080")
    # Tambahkan User-Agent agar tidak dicurigai sebagai bot standar
    opts.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/119.0.0.0 Safari/537.36")
    
    d = webdriver.Chrome(options=opts)
    
    # PERBAIKAN: Perpanjang timeout load halaman untuk cegah error
    d.set_page_load_timeout(180) 
    d.set_script_timeout(120)
    d.implicitly_wait(0)
    return d

# =============================================================================
# HELPER FUNCTIONS 
# =============================================================================
def clean_value(val):
    if val is None: return ''
    if isinstance(val, (int, float)):
        try: return int(val) if val == int(val) else val
        except: return val
