#!/usr/bin/env python3
# ╔══════════════════════════════════════════════════════════════════════════╗
# ║  JasperBot — GitHub Actions                                             ║
# ║  1 driver → 1 login → 6 tab (Cell 2/3/4/5/6/7)                             ║
# ║  Rebuilt dari notebook jasper_lagi.ipynb (versi Colab yang berhasil)    ║
# ╚══════════════════════════════════════════════════════════════════════════╝

import os, sys, time, glob, shutil, re, json, traceback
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
    s = str(val).strip()
    if not s: return ''
    try:
        c = s
        if re.match(r'^-?\d{1,3}(,\d{3})+(\.\d+)?$', c): c = c.replace(',', '')
        elif re.match(r'^-?\d{1,3}(\.\d{3})+(,\d+)?$', c):
            c = c.replace('.', '').replace(',', '.')
        f = float(c)
        return int(f) if f == int(f) else f
    except: return s

def wait_ready(driver, t=30):
    WebDriverWait(driver, t).until(
        lambda d: d.execute_script("return document.readyState") == "complete")
    time.sleep(2)

def do_click(driver, el, x, y):
    driver.execute_script(
        "var el=arguments[0],x=arguments[1],y=arguments[2];"
        "var o={bubbles:true,cancelable:true,clientX:x,clientY:y,screenX:x,screenY:y,view:window};"
        "['mouseover','mouseenter','mousemove','mousedown','mouseup','click'].forEach("
        "    function(ev){el.dispatchEvent(new MouseEvent(ev,o));});",
        el, x, y)

def trigger_events(driver, inp):
    driver.execute_script(
        "var el=arguments[0];"
        "['focus','input','change'].forEach(function(ev){"
        "    el.dispatchEvent(new Event(ev,{bubbles:true}));});"
        "el.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,key:'Tab',keyCode:9}));"
        "el.dispatchEvent(new Event('blur',{bubbles:true}));",
        inp)

def is_loading_visible(driver):
    return driver.execute_script(
        "var els=document.querySelectorAll('*');"
        "for(var i=0;i<els.length;i++){"
        "  var el=els[i]; if(!el.offsetParent) continue;"
        "  if(el.getBoundingClientRect().width<10) continue;"
        "  var t=el.textContent.trim();"
        "  if(t==='Loading...'||(t.startsWith('Loading')&&t.length<30)) return true;"
        "} return false;")

def scan_downloads(search_dirs=None):
    dirs = search_dirs or SEARCH_DIRS
    found = []
    for d in dirs:
        if not os.path.exists(d): continue
        for ext in EXTENSIONS: found += glob.glob(os.path.join(d, ext))
    now = time.time()
    return [f for f in found if now - os.path.getmtime(f) < 300]

def get_latest_download_file(initial_files=None, timeout=90):
    if initial_files is None:
        initial_files = set()
        
    download_dirs = []
    if 'DOWNLOAD_DIR' in globals() and globals()['DOWNLOAD_DIR']:
        download_dirs.append(globals()['DOWNLOAD_DIR'])
    download_dirs.extend([
        os.path.expanduser("~/Downloads"),
        os.getcwd(),
        "/tmp"
    ])
    
    start_time = time.time()
    while time.time() - start_time < timeout:
        for d in download_dirs:
            if os.path.exists(d):
                files = [
                    os.path.join(d, f) for f in os.listdir(d) 
                    if f.endswith('.xlsx') and not f.endswith('.crdownload') and not f.endswith('.tmp')
                ]
                for f in files:
                    if f not in initial_files and (time.time() - os.path.getmtime(f) < 300):
                        return f
        time.sleep(2)
    return None

def trigger_jasper_apply_robust(driver):
    print("  🔵 Memproses Klik Apply ...")
    driver.switch_to.default_content()
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    
    clicked = False
    js_apply_script = """
        var btns = Array.from(document.querySelectorAll('button, input[type="button"], input[type="submit"]'));
        var applyBtn = btns.find(b => {
            var txt = (b.innerText || b.value || '').trim().toLowerCase();
            var id = (b.id || '').toLowerCase();
            var name = (b.getAttribute('name') || '').toLowerCase();
            return (id.includes('apply') || name.includes('apply') || txt.includes('apply')) && !b.disabled;
        });

        if (applyBtn) {
            applyBtn.scrollIntoView({block: 'center'});
            applyBtn.removeAttribute('disabled');
            ['mouseover', 'mousedown', 'mouseup', 'click'].forEach(evt => {
                applyBtn.dispatchEvent(new MouseEvent(evt, { bubbles: true, cancelable: true, view: window }));
            });
            if (window.jQuery) { $(applyBtn).trigger('click'); }
            return true;
        }
        return false;
    """

    try: clicked = driver.execute_script(js_apply_script)
    except: pass
    
    if not clicked:
        for iframe in iframes:
            try:
                driver.switch_to.default_content()
                driver.switch_to.frame(iframe)
                if driver.execute_script(js_apply_script):
                    clicked = True
                    break
            except: continue

    if not clicked:
        driver.switch_to.default_content()
        try:
            if 'click_apply_dialog' in globals():
                click_apply_dialog(driver)
            else:
                btn = driver.find_element(By.XPATH, "//button[contains(translate(text(), 'APPLY', 'apply'), 'apply')]")
                driver.execute_script("arguments[0].click();", btn)
        except Exception as e:
            print(f"  ⚠️ Fallback Apply Error: {e}")

def force_export_xlsx(driver, retries=10, delay=10):
    print("  📤 Membuka Export Dropdown & Download XLSX (Mode Robust) ...")
    initial_files = set()
    download_dirs = [globals().get('DOWNLOAD_DIR', '/tmp'), os.path.expanduser("~/Downloads"), os.getcwd(), "/tmp"]
    for d in download_dirs:
        if d and os.path.exists(d):
            initial_files.update([os.path.join(d, f) for f in os.listdir(d) if f.endswith('.xlsx')])
            
    for attempt in range(1, retries + 1):
        driver.switch_to.default_content()
        iframes = driver.find_elements(By.TAG_NAME, "iframe")
        contexts = [None] + iframes
        
        exported = False
        for ctx in contexts:
            driver.switch_to.default_content()
            if ctx is not None:
                try: driver.switch_to.frame(ctx)
                except: continue
                
            driver.execute_script("""
                var overlays = document.querySelectorAll('.glassPane, .spinner, .loading-overlay, [class*="overlay"]');
                overlays.forEach(function(el) { el.remove(); });
            """)
            time.sleep(1)
            
            # 1. Klik Export Button
            button_clicked = driver.execute_script("""
                var btn = document.querySelector('.jr-mButton-export, [title*="Export"], [title*="export"]') || 
                          Array.from(document.querySelectorAll('button, a, div')).find(e => {
                              var t = (e.title || '').toLowerCase();
                              var c = (e.className || '').toLowerCase();
                              return (t.includes('export') || c.includes('export')) && e.getBoundingClientRect().width > 0;
                          });
                if(btn) {
                    btn.scrollIntoView({block:'center'});
                    ['mouseover','mousedown','mouseup','click'].forEach(evt => btn.dispatchEvent(new MouseEvent(evt, {bubbles:true, cancelable:true, view:window})));
                    if(window.jQuery) $(btn).trigger('click');
                    return true;
                }
                return false;
            """)
            
            if button_clicked:
                time.sleep(3) 
                # 2. Klik XLSX
                option_clicked = driver.execute_script("""
                    var opt = document.querySelector('li[data-format="xlsx"], a[href*="xlsx"]') || 
                              Array.from(document.querySelectorAll('li, a, span, div, button')).find(e => {
                                  var txt = (e.innerText || '').toUpperCase();
                                  return (txt.includes('XLSX') || txt.includes('EXCEL')) && !txt.includes('PAGINATED') && e.getBoundingClientRect().width > 0;
                              });
                    if(opt) {
                        opt.scrollIntoView({block:'center'});
                        ['mouseover','mousedown','mouseup','click'].forEach(evt => opt.dispatchEvent(new MouseEvent(evt, {bubbles:true, cancelable:true, view:window})));
                        if(window.jQuery) $(opt).trigger('click');
                        return true;
                    }
                    return false;
                """)
                if option_clicked:
                    exported = True
                    break 

        if exported:
            print(f"  ✅ Trigger export berhasil pada percobaan ke-{attempt}")
            filepath = get_latest_download_file(initial_files=initial_files, timeout=90)
            if filepath:
                return filepath
            else:
                print("  ⚠️ Ekspor diklik, tetapi file tidak terdeteksi di folder unduhan. Mencoba klik alternatif...")
                driver.switch_to.default_content()
                if 'export_xlsx' in globals():
                    res = export_xlsx(driver)
                    if res: return res
        else:
            driver.switch_to.default_content()
            if 'export_xlsx' in globals():
                res = export_xlsx(driver)
                if res:
                    print(f"  ✅ Trigger export (global fallback) berhasil")
                    return res
                    
        print(f"  ⏳ [Percobaan {attempt}/{retries}] Tombol Export belum siap, menunggu {delay}s...")
        time.sleep(delay)
        
    return None

def _first_visible_enabled(driver, locators, allow_readonly=False):
    """Ambil elemen pertama yang benar-benar terlihat dan dapat digunakan."""
    for by, selector in locators:
        for element in driver.find_elements(by, selector):
            try:
                if not element.is_displayed() or not element.is_enabled():
                    continue
                if not allow_readonly and element.get_attribute("readonly") is not None:
                    continue
                return element
            except WebDriverException:
                continue
    return False


def _jasper_login_error_text(driver):
    selectors = (
        ".error", ".errorMessage", ".loginError",
        "[role='alert']", "#errorMessages", ".alert-danger",
        ".validation-error", ".jr-mError"
    )
    for selector in selectors:
        try:
            for element in driver.find_elements(By.CSS_SELECTOR, selector):
                if element.is_displayed():
                    message = (element.text or "").strip()
                    if message:
                        return message[:300]
        except WebDriverException:
            continue

    # Beberapa skin Jasper menampilkan pesan di body tanpa class khusus.
    try:
        body = (driver.find_element(By.TAG_NAME, "body").text or "").strip()
        lower = body.lower()
        markers = (
            "invalid username", "invalid password", "incorrect password",
            "authentication failed", "login failed", "account is locked",
            "account locked", "username or password"
        )
        for marker in markers:
            pos = lower.find(marker)
            if pos >= 0:
                return body[max(0, pos - 80):pos + 220].replace("\n", " ")
    except WebDriverException:
        pass
    return ""


def _jasper_login_state(driver):
    """Kembalikan status sukses/error; False berarti masih menunggu."""
    error_text = _jasper_login_error_text(driver)
    if error_text:
        return ("error", error_text)

    username_visible = _first_visible_enabled(
        driver, [(By.ID, "j_username"), (By.NAME, "j_username")]
    )
    password_visible = _first_visible_enabled(
        driver,
        [
            (By.ID, "j_password_pseudo"),
            (By.ID, "j_password"),
            (By.NAME, "j_password"),
            (By.CSS_SELECTOR, "input[type='password']")
        ],
        allow_readonly=True
    )

    try:
        current_url = (driver.current_url or "").lower()
        title = (driver.title or "").lower()
    except WebDriverException:
        return False

    chrome_error = any(token in title for token in (
        "privacy error", "site can't be reached", "this site can’t be reached"
    )) or "chrome-error://" in current_url

    if chrome_error:
        return ("error", "Browser menampilkan halaman error/sertifikat, bukan halaman Jasper.")

    # Jangan menganggap sukses jika halaman masih berada di login.html.
    if not username_visible and not password_visible and "/login" not in current_url:
        return ("success", "")
    return False


def _save_jasper_login_diagnostics(driver):
    """Simpan screenshot dan metadata elemen; tidak menyimpan nilai input/password."""
    screenshot_path = "/tmp/jasper_login_error.png"
    try:
        driver.save_screenshot(screenshot_path)
        print(f"  🖼️ Screenshot diagnostik: {screenshot_path}")
    except Exception as screenshot_error:
        print(f"  ⚠️ Gagal menyimpan screenshot: {type(screenshot_error).__name__}")

    try:
        details = driver.execute_script("""
            return {
              url: location.href,
              title: document.title,
              inputs: Array.from(document.querySelectorAll('input')).map(function(el) {
                var r = el.getBoundingClientRect();
                var s = window.getComputedStyle(el);
                return {
                  id: el.id || '', name: el.name || '', type: el.type || '',
                  visible: !!(r.width && r.height && s.display !== 'none' && s.visibility !== 'hidden'),
                  disabled: !!el.disabled, readonly: !!el.readOnly
                };
              }),
              iframeCount: document.querySelectorAll('iframe').length
            };
        """)
        print("  🔎 Diagnostik halaman login (tanpa nilai input): " + json.dumps(details, ensure_ascii=False))
    except Exception as diagnostic_error:
        print(f"  ⚠️ Diagnostik halaman gagal: {type(diagnostic_error).__name__}: {diagnostic_error}")


def do_login(driver):
    if not USERNAME or not PASSWORD:
        raise RuntimeError(
            "Kredensial Jasper belum diatur. Tambahkan JASPER_USERNAME dan "
            "JASPER_PASSWORD pada GitHub Actions Secrets."
        )

    print("  → Mencoba membuka halaman Login ...")
    login_url = f"{BASE_URL}/login.html"
    for attempt in range(1, 4):
        try:
            driver.get(login_url)
            WebDriverWait(driver, 40).until(
                lambda d: d.execute_script("return document.readyState") in ("interactive", "complete")
            )
            break
        except Exception as exc:
            print(
                f"  ⚠️ Gagal membuka halaman (percobaan {attempt}/3): "
                f"{type(exc).__name__}: {exc}"
            )
            if attempt == 3:
                _save_jasper_login_diagnostics(driver)
                raise RuntimeError("Tidak dapat membuka halaman login Jasper.") from exc
            time.sleep(4)

    try:
        wait = WebDriverWait(driver, 40)
        username_field = wait.until(lambda d: _first_visible_enabled(
            d, [(By.ID, "j_username"), (By.NAME, "j_username"),
                (By.CSS_SELECTOR, "input[name*='user' i]")]
        ))

        # Jasper dapat memakai j_password atau j_password_pseudo, tergantung skin.
        password_field = wait.until(lambda d: _first_visible_enabled(
            d,
            [
                (By.ID, "j_password_pseudo"),
                (By.ID, "j_password"),
                (By.NAME, "j_password"),
                (By.CSS_SELECTOR, "input[type='password']")
            ]
        ))

        username_field.click()
        username_field.clear()
        username_field.send_keys(USERNAME)

        password_field.click()
        password_field.clear()
        password_field.send_keys(PASSWORD)

        # Prioritaskan tombol submit standar; Enter hanya sebagai fallback.
        submit_button = None
        submit_candidates = [
            (By.ID, "submitButton"),
            (By.CSS_SELECTOR, "button[type='submit']"),
            (By.CSS_SELECTOR, "input[type='submit']"),
            (By.XPATH, "//button[contains(translate(normalize-space(.),'LOGIN','login'),'login')]")
        ]
        try:
            submit_button = WebDriverWait(driver, 15).until(
                lambda d: _first_visible_enabled(d, submit_candidates)
            )
        except TimeoutException:
            print("  ⚠️ Tombol submit standar tidak ditemukan; menggunakan Enter.")

        if submit_button is not None:
            try:
                submit_button.click()
            except WebDriverException:
                # Fallback hanya untuk tombol submit yang terlihat, bukan bypass autentikasi.
                driver.execute_script("arguments[0].click();", submit_button)
        else:
            password_field.send_keys(Keys.RETURN)

        print("  ⏳ Menunggu server mengonfirmasi hasil login ...")
        try:
            state = WebDriverWait(driver, 45).until(_jasper_login_state)
        except TimeoutException as exc:
            state = False
            error_text = _jasper_login_error_text(driver)
            if error_text:
                raise RuntimeError(f"Login ditolak oleh Jasper: {error_text}") from exc
            raise RuntimeError(
                "Login belum terkonfirmasi dalam 45 detik; halaman masih menampilkan "
                "form login atau belum melakukan redirect. Periksa diagnostik screenshot."
            ) from exc

        if state[0] == "error":
            raise RuntimeError(f"Login ditolak / halaman error: {state[1]}")

        print(f"  ✅ Login Jasper terkonfirmasi. URL tujuan: {driver.current_url}")
        return True

    except Exception as exc:
        print(f"  ❌ ERROR Login Jasper: {type(exc).__name__}: {exc}")
        print(traceback.format_exc())
        _save_jasper_login_diagnostics(driver)
        raise

def click_apply_dialog(driver):
    print("\n  🔵 Klik Apply ...")
    btn = None
    for sel in [(By.ID, "apply"), (By.CSS_SELECTOR, "button#apply"),
                (By.XPATH, "//button[normalize-space()='Apply']"),
                (By.XPATH, "//input[@value='Apply']")]:
        try:
            el = driver.find_element(*sel)
            if el.is_displayed(): btn = el; break
        except: continue
    if not btn: print("  ❌ Apply tidak ditemukan!"); return False
    driver.execute_script("arguments[0].scrollIntoView({block:'nearest'});", btn); time.sleep(0.5)
    br = driver.execute_script(
        "var r=arguments[0].getBoundingClientRect();"
        "return {x:Math.round(r.x+r.width/2),y:Math.round(r.y+r.height/2)};", btn)
    bx, by = br['x'], br['y']
    driver.execute_script("arguments[0].click();", btn); time.sleep(2)
    if is_loading_visible(driver): print("  ✅ Apply S1!"); return True
    do_click(driver, btn, bx, by); time.sleep(2)
    if is_loading_visible(driver): print("  ✅ Apply S2!"); return True
    ActionChains(driver).move_to_element(btn).pause(0.5).click().perform(); time.sleep(2)
    if is_loading_visible(driver): print("  ✅ Apply S3!"); return True
    print("  ⚠️ Loading tidak terdeteksi — lanjut ..."); return True

def wait_loading(driver, timeout=600):
    print(f"\n  ⏳ Tunggu loading muncul (max 60s) ...")
    appeared = False
    for i in range(60):
        time.sleep(1)
        if is_loading_visible(driver):
            print(f"  ✅ Loading muncul [{i+1}s]"); appeared = True; break
        if (i+1) % 10 == 0: print(f"    [{i+1}s] menunggu ...")
    if not appeared: print("  ⚠️ Loading tidak muncul — lanjut ...")
    print("  ⏳ Tunggu loading selesai ...")
    tick = 0
    while True:
        time.sleep(5); tick += 1
        if not is_loading_visible(driver):
            print(f"  ✅ Loading selesai ~{tick*5}s"); break
        if tick % 12 == 0: print(f"    [{tick*5}s] masih loading ...")
        if (tick*5) > timeout: print(f"  ⚠️ Timeout {timeout}s — lanjut ..."); break

def export_xlsx(driver, search_dirs=None):
    print("\n  📤 Export XLSX ...")
    driver.switch_to.default_content(); time.sleep(2)

    def dropdown_open():
        return driver.execute_script(
            "var items=document.querySelectorAll('a,li');"
            "for(var i=0;i<items.length;i++){"
            "  var t=items[i].textContent.trim();"
            "  if(t==='XLSX'||t==='Excel'){"
            "    var b=items[i].getBoundingClientRect();"
            "    if(b.width>20&&b.height>5) return true;}}"
            "return false;")

    ex, ey = 137, 96; export_el = None
    for sel in ["button[title='Export']", "a[title='Export']", "li[title='Export']",
                ".jr-mButton-export"]:
        try:
            el = driver.find_element(By.CSS_SELECTOR, sel)
            if el.is_displayed():
                b = driver.execute_script(
                    "var r=arguments[0].getBoundingClientRect();"
                    "return {x:Math.round(r.x+r.width/2),y:Math.round(r.y+r.height/2)};", el)
                export_el = el; ex, ey = b['x'], b['y']
                print(f"  → Export btn: ({ex},{ey})"); break
        except: continue
    if not export_el:
        export_el = driver.execute_script(f"return document.elementFromPoint({ex},{ey});")

    for mname, fn in [
        ("ActionChains", lambda e: ActionChains(driver).move_to_element(e).pause(0.5).click().perform()),
        ("JS click",     lambda e: driver.execute_script("arguments[0].click();", e)),
    ]:
        try: fn(driver.execute_script(f"return document.elementFromPoint({ex},{ey});") or export_el)
        except Exception as err: print(f"    ⚠️ {mname}: {err}")
        time.sleep(3)
        if dropdown_open(): print(f"  ✅ Dropdown [{mname}]"); break

    if not dropdown_open():
        for hx, hy in [(120, 96), (137, 78), (120, 78), (124, 112)]:
            el = driver.execute_script(f"return document.elementFromPoint({hx},{hy});")
            if not el: continue
            do_click(driver, el, hx, hy); time.sleep(3)
            if dropdown_open(): ex, ey = hx, hy; break

    if not dropdown_open(): print("  ❌ Dropdown tidak bisa dibuka!"); return None

    raw = driver.execute_script(
        "var res=[];"
        "document.querySelectorAll('a,li,span,div,button').forEach(function(el){"
        "  if(!el.offsetParent) return;"
        "  var b=el.getBoundingClientRect();"
        "  if(b.width<20||b.height<5) return;"
        "  var t=el.textContent.trim();"
        "  if(t.length>0&&t.length<60)"
        "    res.push({text:t,x:Math.round(b.x+b.width/2),y:Math.round(b.y+b.height/2)});"
        "}); return res;")
    items = [it for it in raw if 150 < it['y'] < 700 and it['x'] < 350]
    xlsx = None
    for prio in ['XLSX', 'Excel']:
        for it in items:
            if it['text'].strip() == prio: xlsx = it; print(f"  ✅ '{prio}' ({it['x']},{it['y']})"); break
        if xlsx: break
    if not xlsx:
        for it in items:
            if it['text'].lower().startswith('xlsx') and 'paginated' not in it['text'].lower():
                xlsx = it; break
    if not xlsx: print("  ❌ XLSX tidak ditemukan!"); return None

    ix, iy = xlsx['x'], xlsx['y']
    driver.execute_script(
        "var x=arguments[0],y=arguments[1],el=document.elementFromPoint(x,y); if(!el) return;"
        "var o={bubbles:true,cancelable:true,view:window,clientX:x,clientY:y,"
        "       screenX:x,screenY:y,button:0,buttons:0};"
        "el.dispatchEvent(new MouseEvent('mouseover',o));"
        "el.dispatchEvent(new MouseEvent('mouseenter',o));"
        "el.dispatchEvent(new MouseEvent('mousemove',o));", ix, iy); time.sleep(0.8)
    driver.execute_script(
        "var x=arguments[0],y=arguments[1],el=document.elementFromPoint(x,y); if(!el) return;"
        "var o={bubbles:true,cancelable:true,view:window,clientX:x,clientY:y,"
        "       screenX:x,screenY:y,button:0,buttons:1};"
        "el.dispatchEvent(new MouseEvent('mousedown',o));"
        "el.dispatchEvent(new MouseEvent('mouseup',o));"
        "el.dispatchEvent(new MouseEvent('click',o));", ix, iy); time.sleep(2)

    if not dropdown_open(): print("  ✅ XLSX diklik [A]")
    else:
        el = driver.execute_script(f"return document.elementFromPoint({ix},{iy});")
        if el: ActionChains(driver).move_to_element(el).pause(1.0).click().perform()
        time.sleep(2)
        if not dropdown_open(): print("  ✅ XLSX diklik [B]")
        else:
            el = driver.execute_script(f"return document.elementFromPoint({ix},{iy});")
            if el: driver.execute_script("arguments[0].click();", el); time.sleep(2)

    print("  ⏳ Menunggu file download (max 120s) ...")
    sdirs = search_dirs or SEARCH_DIRS
    for i in range(24):
        time.sleep(5); fresh = scan_downloads(sdirs)
        if fresh:
            f = max(fresh, key=os.path.getmtime)
            print(f"  ✅ Download: {f}  ({os.path.getsize(f):,} bytes)"); return f
        if (i+1) % 6 == 0: print(f"    [{(i+1)*5}s] belum ada file ...")
        else: print(f"    [{(i+1)*5}s] menunggu ...")
    print("  ❌ Timeout download!"); return None

def save_to_export(local_file, name_prefix):
    if not local_file or not os.path.exists(local_file): return None
    ext  = os.path.splitext(local_file)[1]
    dest = os.path.join(FOLDER_OUT, f"{name_prefix}_{TODAY_LABEL}{ext}")
    if os.path.exists(dest): os.remove(dest)
    shutil.copy2(local_file, dest); print(f"  ✅ Export backup: {dest}"); return dest

def save_to_gsheet(gc, local_file, tab, label):
    if not local_file or not os.path.exists(local_file): return None
    try:
        wb   = openpyxl.load_workbook(local_file, data_only=True)
        data = [[clean_value(c) for c in row] for row in wb.active.iter_rows(values_only=True)]
        total_rows, total_cols = len(data), len(data[0]) if data else 0
        print(f"  → {total_rows} baris × {total_cols} kolom")
        sh = gc.open_by_key(GSHEET_ID)
        try: wsg = sh.worksheet(tab)
        except gspread.exceptions.WorksheetNotFound:
            wsg = sh.add_worksheet(title=tab, rows=100, cols=26)
            print(f"  → Tab '{tab}' dibuat")
        wsg.resize(rows=total_rows+10, cols=total_cols+5); time.sleep(1)
        wsg.clear(); time.sleep(0.5)
        for start in range(0, total_rows, 500):
            batch = data[start:start+500]
            wsg.update(range_name=f"A{start+1}", values=batch)
            print(f"  → Upload {start+1}–{start+len(batch)}"); time.sleep(1)
        try: info_ws = sh.worksheet("Info")
        except gspread.exceptions.WorksheetNotFound:
            info_ws = sh.add_worksheet(title="Info", rows=20, cols=5)
        info_ws.update(range_name="A1", values=[
            [f"Last Updated ({tab})", datetime.now(WIB).strftime("%Y-%m-%d %H:%M:%S WIB")],
            [f"Total Rows ({tab})",   total_rows],
            [f"Total Cols ({tab})",   total_cols],
            ["Source", f"{label} {TODAY_STR}"],
        ])
        url = f"https://docs.google.com/spreadsheets/d/{GSHEET_ID}"
        print(f"  ✅ GSheet tab '{tab}': {url}")
        try:
            if local_file and os.path.exists(local_file):
                os.remove(local_file)
                print(f"  🗑️  File lokal dihapus: {os.path.basename(local_file)}")
        except Exception as ce:
            print(f"  ⚠️  Gagal hapus lokal: {ce}")
        return url
    except Exception as e:
        print(f"  ❌ GSheet error: {e}\n{traceback.format_exc()}"); return None

def bot_footer(export_path, gsheet_url, tab):
    print(f"\n{'='*60}\n  🎉 SELESAI!")
    if export_path:  print(f"  📁 Backup : {export_path}")
    if gsheet_url:   print(f"  📊 GSheet : {gsheet_url}  (tab: {tab})")
    print(f"{'='*60}")

def open_new_tab(driver):
    driver.execute_script("window.open('about:blank', '_blank');")
    driver.switch_to.window(driver.window_handles[-1])

# =============================================================================
# CELL 2 — Material Transaction Summary → tab "Data"
# =============================================================================
BOT74_REPORT_URL = (
    f"{BASE_URL}/flow.html?_flowId=viewReportFlow"
    "&reportUnit=/iDempiere/Inventory/Stock/MaterialTransactionSummary"
    "&standAlone=true"
)
BOT74_WAREHOUSE_GROUP = "SCM WHS POK"
START_DATE = "2025-07-01"
END_DATE   = datetime.today().strftime("%Y-%m-%d")

def fill_date_v74(driver, label, index, date_value):
    print(f"  📅  {label} → '{date_value}'")
    driver.switch_to.default_content()
    try: 
        driver.execute_script("var dp=document.querySelector('.ui-datepicker');if(dp)dp.style.display='none';")
    except: pass
    time.sleep(0.3)
    
    inp = None
    inps = driver.find_elements(By.CSS_SELECTOR, "input.date.hasDatepicker")
    if index < len(inps): inp = inps[index]
    if not inp:
        try:
            all_inps = driver.find_elements(By.CSS_SELECTOR,
                ".jr-mDialog input[type='text'], [class*='dialog'] input[type='text']")
            if index < len(all_inps): inp = all_inps[index]
        except: pass
    if not inp: 
        print(f"  ❌  Input index {index} tidak ditemukan!"); return False
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp); time.sleep(0.4)
    try:
        ActionChains(driver).move_to_element(inp).click().perform(); time.sleep(0.3)
        inp.send_keys(Keys.CONTROL+"a"); time.sleep(0.1)
        inp.send_keys(Keys.DELETE);      time.sleep(0.1)
        inp.send_keys(date_value);       time.sleep(0.3)
        inp.send_keys(Keys.TAB);         time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): 
            trigger_events(driver, inp); print(f"  ✅  '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S1: {e}")
    try:
        driver.execute_script("""
            var el=arguments[0],v=arguments[1];
            var s=Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value').set;
            if(s) s.call(el,v); 
            el.value=v;
            ['focus','input','change','blur'].forEach(function(e){
                el.dispatchEvent(new Event(e,{bubbles:true}));});
            el.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,key:'Tab',keyCode:9}));
        """, inp, date_value) 
        time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): print(f"  ✅  JS '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S2: {e}")
    print(f"  ❌  {label} GAGAL!"); return False

def select_warehouse_group_v74(driver, item_text):
    print(f"  📦  Warehouse Group: '{item_text}'")
    driver.switch_to.default_content()
    try:
        wg = driver.find_element(By.ID, "WarehouseGroup")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", wg)
        time.sleep(0.8)
        toggle = driver.find_element(By.CSS_SELECTOR, "#WarehouseGroup a.jr-mSingleselect-input")
        tr = driver.execute_script("""
            var r=arguments[0].getBoundingClientRect();
            return {x:Math.round(r.left+r.width/2),y:Math.round(r.top+r.height/2)};
        """, toggle)
        do_click(driver, toggle, tr['x'], tr['y'])
        time.sleep(2.5)
        for attempt in range(3):
            match_el = driver.execute_script("""
                var txt = arguments[0];
                var found = null;
                var selectors = [
                    '.jr-mSingleselect-list li a', '.jr-mSingleselect-list li span',
                    '.jr-mSingleselect-list li', 'ul li a', 'ul li span', 'ul li'
                ];
                for (var s=0; s<selectors.length; s++) {
                    var els = document.querySelectorAll(selectors[s]);
                    for (var i=0; i<els.length; i++) {
                        var el = els[i];
                        if (el.textContent.trim() !== txt) continue;
                        var r = el.getBoundingClientRect();
                        if (r.width > 0 && r.height > 0 && r.top > 0 && r.top < 1080) {
                            found = el; break;
                        }
                    }
                    if (found) break;
                }
                return found;
            """, item_text)
            if not match_el:
                time.sleep(1); continue
            driver.execute_script("""
                var el = arguments[0];
                el.scrollIntoView({block:'center'});
                ['mouseover','mouseenter','mousemove','mousedown','mouseup','click'].forEach(function(evtName) {
                    var evt = new MouseEvent(evtName, { bubbles: true, cancelable: true, view: window });
                    el.dispatchEvent(evt);
                });
            """, match_el)
            time.sleep(1.5)
            val = driver.execute_script("""
                var s = document.querySelector('#WarehouseGroup .jr-mSingleselect-input-selection');
                return s ? s.textContent.trim() : '---';
            """)
            if val and val not in ('---', ''):
                print(f"  ✅  Warehouse Group terpilih: '{val}'")
                return True
            time.sleep(0.5)
        print(f"  ❌  Gagal memilih '{item_text}' setelah 3 percobaan")
        return False
    except Exception as e:
        print(f"  ❌  Error: {e}")
        return False

def validate_dates_v74(driver):
    driver.switch_to.default_content()
    result = driver.execute_script(r"""
        var d={sv:'',ev:''};
        var inps=document.querySelectorAll('input.date.hasDatepicker');
        if(inps.length < 2) {
            inps = document.querySelectorAll('.jr-mDialog input[type="text"], [class*="dialog"] input[type="text"]');
        }
        if(inps[0]) d.sv=inps[0].value.trim();
        if(inps[1]) d.ev=inps[1].value.trim();
        return d;""")
    sv, ev = result['sv'], result['ev']
    so, eo = bool(sv), bool(ev)
    print(f"  🔍  Validasi: Start='{sv}' {'✅' if so else '❌'}  End='{ev}' {'✅' if eo else '❌'}")
    return so, eo

def run_cell2(driver, gc):
    print("\n" + "="*60)
    print("🤖 CELL 2 — BOT v74")
    print("="*60)
    try:
        driver.get(BOT74_REPORT_URL)
        time.sleep(25)
        wait_ready(driver)
        fill_date_v74(driver, "Start Date", 0, START_DATE)
        fill_date_v74(driver, "End Date", 1, END_DATE)
        select_warehouse_group_v74(driver, BOT74_WAREHOUSE_GROUP)
        so, eo = validate_dates_v74(driver)
        if not so or not eo: raise SystemExit("VALIDASI TANGGAL GAGAL")
        click_apply_dialog(driver)
        wait_loading(driver)
        downloaded = export_xlsx(driver)
        if downloaded:
            exp  = save_to_export(downloaded, "MaterialTransactionSummary")
            url  = save_to_gsheet(gc, downloaded, "Data", "MTS")
            try:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                sh = gc.open_by_url(url)
                worksheet = sh.worksheet("Data")
                worksheet.update_acell('E3', f"Terakhir Ditarik: {now_str}")
                print(f"  🕒  Waktu tarikan dicatat di GSheet sel E3 ({now_str}).")
            except Exception as e: print(f"  ⚠️  Gagal update cell waktu di GSheet: {e}")
            bot_footer(exp, url, "Data")
        else: print("\n  ⚠️  Download gagal")
    except SystemExit as se: print(f"\n  🛑  {se}")
    except Exception as e: print(f"\n  ❌  {e}\n{traceback.format_exc()}")

# =============================================================================
# CELL 3 — Monitor Status Inventory Move In Progress Real Time → tab "MM IP"
# =============================================================================
BOT75IM_REPORT_URL = (
    f"{BASE_URL}/flow.html?_flowId=viewReportFlow&_flowId=viewReportFlow"
    "&ParentFolderUri=%2FiDempiere%2FLogistik%2FMonitorTrx%2FInventory_Move"
    "&reportUnit=%2FiDempiere%2FLogistik%2FMonitorTrx%2FInventory_Move%2FMonitor_Status_Inventory_Move_In_Progress__Real_Time_"
    "&standAlone=true"
)
DATE_START = "2025-01-01"
DATE_END   = datetime.today().strftime("%Y-%m-%d")

def fill_date_dialog(driver, label, index, date_value):
    print(f"  📅  {label} → '{date_value}'")
    driver.switch_to.default_content()
    try: driver.execute_script("var dp=document.querySelector('.ui-datepicker');if(dp)dp.style.display='none';")
    except: pass
    time.sleep(0.3)
    inp = None
    inps = driver.find_elements(By.CSS_SELECTOR, "input.date.hasDatepicker")
    if index < len(inps): inp = inps[index]
    if not inp:
        try:
            all_inps = driver.find_elements(By.CSS_SELECTOR,
                ".jr-mDialog input[type='text'], [class*='dialog'] input[type='text']")
            if index < len(all_inps): inp = all_inps[index]
        except: pass
    if not inp: print(f"  ❌  Input index {index} tidak ditemukan!"); return False
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp); time.sleep(0.4)
    try:
        ActionChains(driver).move_to_element(inp).click().perform(); time.sleep(0.3)
        inp.send_keys(Keys.CONTROL+"a"); time.sleep(0.1)
        inp.send_keys(Keys.DELETE);     time.sleep(0.1)
        inp.send_keys(date_value);       time.sleep(0.3)
        inp.send_keys(Keys.TAB);        time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): trigger_events(driver, inp); print(f"  ✅  '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S1: {e}")
    try:
        driver.execute_script("""
            var el=arguments[0],v=arguments[1];
            var s=Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value').set;
            s.call(el,v); el.value=v;
            ['focus','input','change','blur'].forEach(function(e){
                el.dispatchEvent(new Event(e,{bubbles:true}));});
            el.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,key:'Tab',keyCode:9}));
        """, inp, date_value); time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): print(f"  ✅  JS '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S2: {e}")
    print(f"  ❌  {label} GAGAL!"); return False

def select_dropdown_by_label(driver, label_text, target_text):
    print(f"  🔽  {label_text} → '{target_text}'")
    try:
        label = driver.find_element(By.XPATH, f"//*[contains(text(),'{label_text}')]")
        toggle = label.find_element(By.XPATH, "following::a[contains(@class,'jr-mSingleselect-input')][1]")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", toggle)
        time.sleep(0.5); toggle.click(); time.sleep(1)
        option = driver.find_element(By.XPATH, f"//*[text()='{target_text}']")
        option.click(); time.sleep(1)
        print(f"  ✅  Terpilih: {target_text}")
        return True
    except Exception as e:
        print(f"  ❌  {e}"); return False

def run_cell3(driver, gc):
    print("\n" + "="*60)
    print("  🤖  BOT — Inventory Move (Pengepokan) : In Progress")
    print("="*60)
    try:
        driver.get(BOT75IM_REPORT_URL)
        print("  ⏳  25s tunggu load ..."); time.sleep(25)
        wait_ready(driver)
        print("\n  📋  Input Controls ...")
        fill_date_dialog(driver, "Date Start", 0, DATE_START); time.sleep(0.8)
        fill_date_dialog(driver, "Date End", 1, DATE_END); time.sleep(0.8)
        select_dropdown_by_label(driver, "Branch From", "01"); time.sleep(0.8)
        select_dropdown_by_label(driver, "Document Type", "Inventory Move (Pengepokan)"); time.sleep(0.8)
        select_dropdown_by_label(driver, "DocStatus", "In Progress"); time.sleep(0.8)
        
        click_apply_dialog(driver)
        wait_loading(driver)
        time.sleep(3)
        downloaded = export_xlsx(driver)

        if downloaded:
            exp = save_to_export(downloaded, "InventoryMove_InProgress")
            url = save_to_gsheet(gc, downloaded, "IM_IP", "Inventory Move In Progress")
            try:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                sh = gc.open_by_url(url)
                worksheet = sh.worksheet("IM_IP")
                worksheet.update_acell('C3', f"Terakhir Ditarik: {now_str}")
                print(f"  🕒  Waktu tarikan dicatat di GSheet sel C3 ({now_str}).")
            except Exception as e: print(f"  ⚠️  Gagal update cell waktu di GSheet: {e}")
            bot_footer(exp, url, "IM_IP")
        else: print("\n  ⚠️  Download gagal")
    except Exception as e: print(f"\n  ❌  {e}\n{traceback.format_exc()}")

# =============================================================================
# CELL 4 — MTS → tab "MTS2"
# =============================================================================
BOT75IP_REPORT_URL = (
    f"{BASE_URL}/flow.html?_flowId=viewReportFlow&_flowId=viewReportFlow"
    "&ParentFolderUri=%2FiDempiere%2FInventory%2FStock"
    "&reportUnit=%2FiDempiere%2FInventory%2FStock%2FMaterial_Transaction_Summary_With_MR___Shipment_Internal__Raw_Data_"
    "&standAlone=true"
)
START_DATE_MTS2 = datetime.today().strftime("%Y-%m-%d")
END_DATE_MTS2   = datetime.today().strftime("%Y-%m-%d")

def fill_date_mts2(driver, label, index, date_value):
    print(f"  📅  {label} → '{date_value}'")
    driver.switch_to.default_content()
    iframes = driver.find_elements(By.TAG_NAME, "iframe")
    for iframe in iframes:
        try:
            driver.switch_to.frame(iframe)
            if driver.find_elements(By.CSS_SELECTOR, "input.date.hasDatepicker, .jr-mDialog input"): break
        except: driver.switch_to.default_content()
    
    inp = None
    inps = driver.find_elements(By.CSS_SELECTOR, "input.date.hasDatepicker")
    if index < len(inps): inp = inps[index]
    if not inp:
        try:
            all_inps = driver.find_elements(By.CSS_SELECTOR, ".jr-mDialog input[type='text'], [class*='dialog'] input[type='text']")
            if index < len(all_inps): inp = all_inps[index]
        except: pass
    if not inp: print(f"  ❌  Input index {index} tidak ditemukan!"); return False
    
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp); time.sleep(0.3)
    try:
        driver.execute_script("""
            var el = arguments[0]; var val = arguments[1]; el.value = val;
            ['focus', 'input', 'change', 'blur', 'keyup'].forEach(function(evt) {
                el.dispatchEvent(new Event(evt, { bubbles: true }));
            });
            if (window.jQuery) { $(el).trigger('change').trigger('blur'); }
        """, inp, date_value)
        time.sleep(0.3)
        driver.execute_script("""
            var dp = document.querySelector('.ui-datepicker');
            if(dp) dp.style.display='none';
            if(window.jQuery && $.datepicker) { try { $('#ui-datepicker-div').hide(); } catch(e){} }
        """)
        val = inp.get_attribute('value')
        print(f"  ✅  '{val}'")
        return True
    except Exception as e: print(f"  ⚠️  Error isi tanggal: {e}")
    return False

def run_cell4(driver, gc):
    print("\n" + "="*60)
    print("  🤖  CELL 4 — MTS 2 (Material Transaction Summary Raw Data)")
    print("="*60)
    try:
        driver.get(BOT75IP_REPORT_URL)
        print("  ⏳  25s tunggu load ..."); time.sleep(25)
        try: wait_ready(driver)
        except NameError: pass
        print("\n  📋  Input Controls ...")
        
        fill_date_mts2(driver, "Start Date", 0, START_DATE_MTS2)
        fill_date_mts2(driver, "End Date", 1, END_DATE_MTS2)
        time.sleep(2)
        trigger_jasper_apply_robust(driver)
        wait_loading(driver, timeout=900)
        time.sleep(5)
        
        # Panggil fungsi global yang sudah diperbaiki
        downloaded = force_export_xlsx(driver, retries=5, delay=10)
        
        if downloaded:
            exp = save_to_export(downloaded, "MaterialTransactionSummary_MTS2")
            url = save_to_gsheet(gc, downloaded, "MTS2", "Data MTS2")
            try:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                sh = gc.open_by_url(url)
                worksheet = sh.worksheet("MTS2") 
                worksheet.update_acell('C3', f"Terakhir Ditarik: {now_str}")
                print(f"  🕒  Waktu tarikan dicatat di GSheet sel C3 ({now_str}).")
            except Exception as e: print(f"  ⚠️  Gagal update cell waktu di GSheet: {e}")
            bot_footer(exp, url, "MTS2")
        else: print("\n  ⚠️  Download gagal")
    except Exception as e: print(f"\n  ❌  {e}\n{traceback.format_exc()}")
# =============================================================================
# CELL 6 — Outstanding → tab "IM_IP"
# =============================================================================

BOT76IM_REPORT_URL = (
    f"{BASE_URL}/flow.html?_flowId=viewReportFlow&_flowId=viewReportFlow"
    "&ParentFolderUri=%2FiDempiere%2FLogistik%2FMonitorTrx%2FInventory_Move"
    "&reportUnit=%2FiDempiere%2FLogistik%2FMonitorTrx%2FInventory_Move%2FMonitor_Status_Inventory_Move_In_Progress__Real_Time_"
    "&standAlone=true"
)
DATE_START = "2025-01-01"
DATE_END   = datetime.today().strftime("%Y-%m-%d")

def fill_date_dialog(driver, label, index, date_value):
    print(f"  📅  {label} → '{date_value}'")
    driver.switch_to.default_content()
    try: driver.execute_script("var dp=document.querySelector('.ui-datepicker');if(dp)dp.style.display='none';")
    except: pass
    time.sleep(0.3)
    inp = None
    inps = driver.find_elements(By.CSS_SELECTOR, "input.date.hasDatepicker")
    if index < len(inps): inp = inps[index]
    if not inp:
        try:
            all_inps = driver.find_elements(By.CSS_SELECTOR,
                ".jr-mDialog input[type='text'], [class*='dialog'] input[type='text']")
            if index < len(all_inps): inp = all_inps[index]
        except: pass
    if not inp: print(f"  ❌  Input index {index} tidak ditemukan!"); return False
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", inp); time.sleep(0.4)
    try:
        ActionChains(driver).move_to_element(inp).click().perform(); time.sleep(0.3)
        inp.send_keys(Keys.CONTROL+"a"); time.sleep(0.1)
        inp.send_keys(Keys.DELETE);     time.sleep(0.1)
        inp.send_keys(date_value);       time.sleep(0.3)
        inp.send_keys(Keys.TAB);        time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): trigger_events(driver, inp); print(f"  ✅  '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S1: {e}")
    try:
        driver.execute_script("""
            var el=arguments[0],v=arguments[1];
            var s=Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype,'value').set;
            s.call(el,v); el.value=v;
            ['focus','input','change','blur'].forEach(function(e){
                el.dispatchEvent(new Event(e,{bubbles:true}));});
            el.dispatchEvent(new KeyboardEvent('keyup',{bubbles:true,key:'Tab',keyCode:9}));
        """, inp, date_value); time.sleep(0.5)
        val = inp.get_attribute('value')
        if val and val.strip(): print(f"  ✅  JS '{val}'"); return True
    except Exception as e: print(f"  ⚠️  S2: {e}")
    print(f"  ❌  {label} GAGAL!"); return False

def select_dropdown_by_label(driver, label_text, target_text):
    print(f"  🔽  {label_text} → '{target_text}'")
    try:
        label = driver.find_element(By.XPATH, f"//*[contains(text(),'{label_text}')]")
        toggle = label.find_element(By.XPATH, "following::a[contains(@class,'jr-mSingleselect-input')][1]")
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", toggle)
        time.sleep(0.5); toggle.click(); time.sleep(1)
        option = driver.find_element(By.XPATH, f"//*[text()='{target_text}']")
        option.click(); time.sleep(1)
        print(f"  ✅  Terpilih: {target_text}")
        return True
    except Exception as e:
        print(f"  ❌  {e}"); return False

def run_cell6(driver, gc):
    print("\n" + "="*60)
    print("  🤖  BOT — Inventory Move : In Progress")
    print("="*60)
    try:
        driver.get(BOT76IM_REPORT_URL)
        print("  ⏳  25s tunggu load ..."); time.sleep(25)
        wait_ready(driver)
        print("\n  📋  Input Controls ...")
        fill_date_dialog(driver, "Date Start", 0, DATE_START); time.sleep(0.8)
        fill_date_dialog(driver, "Date End", 1, DATE_END); time.sleep(0.8)
        select_dropdown_by_label(driver, "Branch From", "01"); time.sleep(0.8)
        select_dropdown_by_label(driver, "Document Type", "Inventory Move"); time.sleep(0.8)
        select_dropdown_by_label(driver, "DocStatus", "In Progress"); time.sleep(0.8)
        
        click_apply_dialog(driver)
        wait_loading(driver)
        time.sleep(3)
        downloaded = export_xlsx(driver)

        if downloaded:
            exp = save_to_export(downloaded, "InventoryMove_InProgress")
            url = save_to_gsheet(gc, downloaded, "IM", "Inventory Move In Progress")
            try:
                now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                sh = gc.open_by_url(url)
                worksheet = sh.worksheet("IM_IP")
                worksheet.update_acell('C3', f"Terakhir Ditarik: {now_str}")
                print(f"  🕒  Waktu tarikan dicatat di GSheet sel C3 ({now_str}).")
            except Exception as e: print(f"  ⚠️  Gagal update cell waktu di GSheet: {e}")
            bot_footer(exp, url, "IM_IP")
        else: print("\n  ⚠️  Download gagal")
    except Exception as e: print(f"\n  ❌  {e}\n{traceback.format_exc()}")
# =============================================================================
# CELL 7 — Outstanding Detail → tab "OUT1"
# =============================================================================

BOT78IP_REPORT_URL = (
    f"{BASE_URL}/flow.html?_flowId=viewReportFlow&_flowId=viewReportFlow"
    "&ParentFolderUri=%2FiDempiere%2FInventory%2FMonitor_Trx"
    "&reportUnit=%2FiDempiere%2FInventory%2FMonitor_Trx%2FMonitor_Status_Dokumen_Outstanding_1_1"
    "&standAlone=true"
)


def run_cell7(driver, gc):
    print("\n" + "="*60)
    print("  🤖  CELL 7 — Outstanding Detail")
    print("="*60)

    try:
        # ---------------------------------------------------------------------
        # Buka report
        # ---------------------------------------------------------------------
        driver.get(BOT78IP_REPORT_URL)

        print("  ⏳  45s tunggu load ...")
        time.sleep(45)

        wait_ready(driver)

        # ---------------------------------------------------------------------
        # Input Controls
        # ---------------------------------------------------------------------
        print("\n  📋  Input Controls ...")

        # Tanggal Akhir = Hari Ini
        # Sama dengan pola Cell 3
        today_str = datetime.today().strftime("%Y-%m-%d")

        fill_date_dialog(
            driver,
            "Tanggal Akhir",
            0,
            today_str
        )

        time.sleep(1)

        # ---------------------------------------------------------------------
        # Apply
        # ---------------------------------------------------------------------
        click_apply_dialog(driver)

        # ---------------------------------------------------------------------
        # Tunggu report selesai
        # ---------------------------------------------------------------------
        wait_loading(driver)

        time.sleep(3)

        # ---------------------------------------------------------------------
        # Export XLSX
        # ---------------------------------------------------------------------
        downloaded = export_xlsx(driver)

        # ---------------------------------------------------------------------
        # Simpan ke export + Google Sheet
        # ---------------------------------------------------------------------
        if downloaded:

            exp = save_to_export(
                downloaded,
                "MonitorStatusDokumen_Outstanding_Detail"
            )

            url = save_to_gsheet(
                gc,
                downloaded,
                "OUT1",
                "Data OUT Detail"
            )

            try:
                now_str = datetime.now().strftime(
                    "%Y-%m-%d %H:%M:%S"
                )

                sh = gc.open_by_url(url)

                worksheet = sh.worksheet("OUT1")

                worksheet.update_acell(
                    "C3",
                    f"Terakhir Ditarik: {now_str}"
                )

                print(
                    f"  🕒  Waktu tarikan dicatat "
                    f"di GSheet sel C3 "
                    f"({now_str})."
                )

            except Exception as e:

                print(
                    f"  ⚠️  Gagal update waktu "
                    f"di GSheet: {e}"
                )

            bot_footer(
                exp,
                url,
                "OUT1"
            )

        else:

            print(
                "\n  ⚠️  Download gagal"
            )

    except Exception as e:

        print(
            f"\n  ❌  {e}\n"
            f"{traceback.format_exc()}"
        )
# =============================================================================
# CELL 5 — iDempiere ERP → tab "MMR_iDempiere"
# =============================================================================
def convert_xls_to_xlsx(xls_path):
    xlsx_path = xls_path.replace(".xls", ".xlsx")
    if xlsx_path == xls_path: return xls_path
    print(f"   🔄 Konversi {os.path.basename(xls_path)} → .xlsx ...")
    wb_xls  = xlrd.open_workbook(xls_path)
    wb_xlsx = openpyxl.Workbook()
    for sheet_idx in range(wb_xls.nsheets):
        ws_xls  = wb_xls.sheet_by_index(sheet_idx)
        ws_xlsx = wb_xlsx.active if sheet_idx == 0 else wb_xlsx.create_sheet()
        ws_xlsx.title = ws_xls.name
        for row in range(ws_xls.nrows):
            for col in range(ws_xls.ncols):
                ws_xlsx.cell(row=row+1, column=col+1, value=ws_xls.cell_value(row, col))
    wb_xlsx.save(xlsx_path)
    print(f"   ✅ Konversi selesai → {os.path.basename(xlsx_path)}")
    return xlsx_path

def fill_text_field_erp(driver, c5_wait, label_text, text_value):
    print(f"   → Mengisi {label_text}: {text_value}")
    xpath = (f"//span[contains(text(), '{label_text}')]/ancestor::tr[1]//input[not(@type='hidden')]")
    for attempt in range(3):
        try:
            inputs = driver.find_elements(By.XPATH, xpath)
            if not inputs:
                inputs = driver.find_elements(By.XPATH, f"//span[contains(text(), '{label_text}')]/following::input[not(@type='hidden')]")
            if not inputs: print(f"   ⚠️ Gagal: {label_text} tidak ditemukan."); return
            inp = inputs[0]
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", inp); time.sleep(0.5)
            inp.click(); inp.clear(); time.sleep(0.5)
            for char in text_value: inp.send_keys(char); time.sleep(0.15)
            time.sleep(3); inp.send_keys(Keys.ENTER); time.sleep(2); return
        except Exception:
            print(f"   🔄 Retry {label_text} ({attempt+1})..."); time.sleep(2)

def select_date_erp(driver, label_text, index):
    print(f"   → Memilih {label_text} (kotak ke-{index}): Hari Ini")
    xpath = (
        f"//span[contains(text(), '{label_text}')]/ancestor::tr[1]//i[contains(@class, 'z-icon-calendar') "
        f"or contains(@class, 'datebox-icon')] | "
        f"//span[contains(text(), '{label_text}')]/ancestor::tr[1]//a[contains(@class, 'datebox-button')]"
    )
    try:
        icons = driver.find_elements(By.XPATH, xpath)
        if not icons:
            icons = driver.find_elements(By.XPATH, f"//span[contains(text(), '{label_text}')]/following::i[contains(@class, 'z-icon-calendar') or contains(@class, 'datebox-icon')]")
        target_icon = icons[index - 1]
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", target_icon)
        time.sleep(0.5); driver.execute_script("arguments[0].click();", target_icon); time.sleep(1.5)
        today_day_str = str(datetime.now().day)
        xpath_tgl = (
            f"//div[contains(@class, 'calendar') or contains(@class, 'popup')]"
            f"//td[normalize-space(text())='{today_day_str}' and not(contains(@class, 'disd')) and not(contains(@class, 'outside'))]"
        )
        for cell in driver.find_elements(By.XPATH, xpath_tgl):
            if cell.is_displayed(): driver.execute_script("arguments[0].click();", cell); break
        time.sleep(1.5)
    except Exception as e: print(f"   ⚠️ Gagal memilih tanggal {label_text}: {e}")

def _set_zk_date_input(driver, el, val_str):
    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
    time.sleep(0.3)
    try:
        el.click()
        el.clear()
        el.send_keys(val_str)
        el.send_keys(Keys.TAB)
    except Exception:
        driver.execute_script("""
            arguments[0].focus();
            arguments[0].value = arguments[1];
            arguments[0].dispatchEvent(new Event('input', { bubbles: true }));
            arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
            arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));
        """, el, val_str)

def run_cell5(driver, gc):
    print("\n" + "="*60)
    print("  🤖  CELL 5 — iDempiere ERP → tab 'MMR_iDempiere'")
    print("="*60)
    if not ERP_USER or not ERP_PASS:
        raise RuntimeError(
            "Kredensial ERP belum diatur. Tambahkan ERP_USERNAME dan ERP_PASSWORD "
            "pada GitHub Actions Secrets untuk menjalankan Cell 5."
        )

    def _set_zk_date_input(el, val_str):
        driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", el)
        time.sleep(0.3)
        try:
            el.click()
            el.clear()
            el.send_keys(val_str)
            el.send_keys(Keys.TAB)
        except Exception:
            driver.execute_script("""
                arguments[0].focus();
                arguments[0].value = arguments[1];
                arguments[0].dispatchEvent(new Event('input', { bubbles: true }));
                arguments[0].dispatchEvent(new Event('change', { bubbles: true }));
                arguments[0].dispatchEvent(new Event('blur', { bubbles: true }));
            """, el, val_str)

    try:
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": C5_DOWNLOAD_DIR})
        print(f"  ✅  CDP dialihkan → {C5_DOWNLOAD_DIR}")
    except Exception as e: 
        print(f"  ⚠️  CDP Download: {e}")

    # Bypass SSL / Privacy Error via Chrome DevTools Protocol (CDP)
    try:
        driver.execute_cdp_cmd("Security.enable", {})
        driver.execute_cdp_cmd("Security.setIgnoreCertificateErrors", {"ignore": True})
        print("  🔓  CDP SSL bypass diaktifkan")
    except Exception as e:
        print(f"  ⚠️  CDP SSL: {e}")

    c5_wait = WebDriverWait(driver, 30)
    try:
        print(f"  🌐  Membuka halaman iDempiere ({ERP_URL}) ...")
        driver.get(ERP_URL)
        time.sleep(5)

        # Jika Chrome masih menampilkan halaman "Privacy error", klik Advanced -> Proceed
        if "Privacy error" in driver.title or len(driver.find_elements(By.ID, "details-button")) > 0:
            print("  🛡️  Mendeteksi Privacy Error, melakukan bypass manual ...")
            try:
                driver.find_element(By.ID, "details-button").click()
                time.sleep(1)
                driver.find_element(By.ID, "proceed-link").click()
                time.sleep(5)
            except Exception:
                from selenium.webdriver.common.action_chains import ActionChains
                ActionChains(driver).send_keys("thisisunsafe").perform()
                time.sleep(5)

        print(f"  📄  Judul halaman: {driver.title} | URL: {driver.current_url}")

        # Cek apakah sudah login (menu langsung terlihat)
        already_logged_in = len(driver.find_elements(By.XPATH, "//span[normalize-space(text())='Material Receipt Details']")) > 0

        if not already_logged_in:
            print("  🔑  Proses Login ...")
            iframes = driver.find_elements(By.TAG_NAME, "iframe")
            for idx, frame in enumerate(iframes):
                driver.switch_to.frame(frame)
                if len(driver.find_elements(By.XPATH, "//input[@type='password']")) > 0:
                    print(f"  🖼️  Form login ditemukan di iframe ke-{idx}")
                    break
                driver.switch_to.default_content()

            pass_xpath = "//input[@type='password' and not(@disabled)]"
            pass_input = c5_wait.until(EC.visibility_of_element_located((By.XPATH, pass_xpath)))
            
            user_xpath = "(//input[(contains(@class, 'z-textbox') or @type='text' or not(@type)) and not(@type='hidden') and not(@disabled)])[1]"
            user_input = c5_wait.until(EC.visibility_of_element_located((By.XPATH, user_xpath)))
            
            user_input.click()
            user_input.clear()
            user_input.send_keys(ERP_USER)
            
            pass_input.click()
            pass_input.clear()
            pass_input.send_keys(ERP_PASS)
            
            login_btn = driver.find_element(By.XPATH, "//button[contains(., 'OK')] | //div[contains(@class, 'login-btn')]")
            driver.execute_script("arguments[0].click();", login_btn)
            driver.switch_to.default_content()
            print("  ⏳  Menunggu workspace (15s) ...")
            time.sleep(15)
        else:
            print("  ✅  Sesi iDempiere sudah aktif, melewati proses login.")

        print("  📂  Membuka menu Material Receipt Details ...")
        menu_item = c5_wait.until(EC.element_to_be_clickable((By.XPATH, "//span[normalize-space(text())='Material Receipt Details']")))
        driver.execute_script("arguments[0].click();", menu_item)
        time.sleep(8)

        # =====================================================================
        # 1. ISI ORGANIZATION: AMT_PT. Alfa Maju Tama
        # =====================================================================
        print("  🏢  Memilih Organization: AMT_PT. Alfa Maju Tama ...")
        org_target = "AMT_PT. Alfa Maju Tama"
        org_input_xpath = "//*[normalize-space(text())='Organization']/ancestor::tr[1]//input[contains(@class, 'z-combobox-input') or @type='text']"
        org_input = c5_wait.until(EC.element_to_be_clickable((By.XPATH, org_input_xpath)))
        org_input.click()
        org_input.clear()
        org_input.send_keys(org_target)
        time.sleep(1.5)
        
        try:
            org_opt = driver.find_element(By.XPATH, f"//td[contains(@class, 'z-comboitem-text') and contains(., '{org_target}')] | //li[contains(., '{org_target}')]")
            driver.execute_script("arguments[0].click();", org_opt)
        except Exception:
            org_input.send_keys(Keys.ENTER)
            org_input.send_keys(Keys.TAB)
        
        time.sleep(2.5)
        print(f"  ✅  Organization diisi: {org_target}")

        # =====================================================================
        # 2. ISI MOVEMENT DATE: Tanggal 01 bulan ini s/d Hari ini
        # =====================================================================
        today = datetime.now()
        first_day = today.replace(day=1)
        
        date_format = "%d/%m/%Y" 
        str_start_date = first_day.strftime(date_format)
        str_end_date   = today.strftime(date_format)
        
        print(f"  📅  Mengisi Movement Date: {str_start_date} s/d {str_end_date} ...")
        date_inputs_xpath = "//*[normalize-space(text())='Movement Date']/ancestor::tr[1]//input[contains(@class, 'z-datebox-input') or @type='text']"
        
        c5_wait.until(EC.presence_of_all_elements_located((By.XPATH, date_inputs_xpath)))
        visible_start = [el for el in driver.find_elements(By.XPATH, date_inputs_xpath) if el.is_displayed() and el.is_enabled()]
        if len(visible_start) < 2:
            raise Exception(f"Input Movement Date yang terlihat tidak lengkap (ditemukan {len(visible_start)} kolom).")
            
        _set_zk_date_input(visible_start[0], str_start_date)
        time.sleep(1.5)
        
        visible_end = [el for el in driver.find_elements(By.XPATH, date_inputs_xpath) if el.is_displayed() and el.is_enabled()]
        if len(visible_end) < 2:
            raise Exception(f"Input Movement Date (To) yang terlihat tidak ditemukan (ditemukan {len(visible_end)} kolom).")
            
        _set_zk_date_input(visible_end[1], str_end_date)
        time.sleep(1.5)
        print("  ✅  Movement Date berhasil diisi!")

        # =====================================================================
        # 3. KLIK TOMBOL OK DI POJOK KANAN BAWAH
        # =====================================================================
        print("  🚀  Klik tombol OK di bagian bawah ...")
        ok_xpath = "//button[contains(@class, 'z-button') and (normalize-space(.)='OK' or @title='OK')]"
        clicked = False
        for btn in reversed(driver.find_elements(By.XPATH, ok_xpath)):
            if btn.is_displayed() and btn.is_enabled():
                driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", btn)
                time.sleep(0.5)
                driver.execute_script("arguments[0].click();", btn)
                clicked = True
                print("  ✅  OK diklik!")
                break
        if not clicked: 
            raise Exception("Tombol OK di bagian bawah tidak ditemukan.")
            
        print("  ⏳  Generate report (20s) ..."); time.sleep(20)

        # =====================================================================
        # 4. PILIH FORMAT "xls - XLS" DI DROPDOWN (OTOMATIS DOWNLOAD)
        # =====================================================================
        print("  🔄  Memilih format 'xls - XLS' (auto-download) ...")
        format_selected = False

        for sel in driver.find_elements(By.TAG_NAME, "select"):
            if not sel.is_displayed():
                continue
            s_obj = Select(sel)
            for opt in s_obj.options:
                opt_text = opt.text.strip()
                if opt_text.lower().startswith("xls") and "xlsx" not in opt_text.lower():
                    driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", sel)
                    time.sleep(0.5)
                    s_obj.select_by_visible_text(opt_text)
                    print(f"  ✅  Format dipilih: '{opt_text}' (otomatis mendownload...)")
                    format_selected = True
                    break
            if format_selected:
                break

        if not format_selected:
            raise Exception("Dropdown format 'xls - XLS' tidak ditemukan.")

        print("  ⏳  Menunggu proses download selesai (15s) ...")
        time.sleep(15)

    except Exception as e: 
        print(f"\n  ❌  {e}\n{traceback.format_exc()}")
        try:
            driver.save_screenshot(os.path.join(C5_DOWNLOAD_DIR, "error_c5.png"))
        except Exception:
            pass

    # Bagian upload ke Google Sheet
    try:
        # Tunggu jika masih ada file sementara (.crdownload / .tmp) yang sedang diunduh
        for _ in range(10):
            if any(f.endswith((".crdownload", ".tmp")) for f in os.listdir(C5_DOWNLOAD_DIR)):
                time.sleep(2)
            else:
                break

        files = [f for f in os.listdir(C5_DOWNLOAD_DIR) if not f.endswith((".png", ".crdownload", ".tmp"))]
        if files:
            full_paths  = [os.path.join(C5_DOWNLOAD_DIR, f) for f in files]
            latest_file = max(full_paths, key=os.path.getmtime)
            print(f"\n  ✅  File ditemukan: {os.path.basename(latest_file)}")
            if latest_file.lower().endswith(".xls") and not latest_file.lower().endswith(".xlsx"):
                latest_file = convert_xls_to_xlsx(latest_file)
            exp = save_to_export(latest_file, "MaterialReceiptDetails")
            url = save_to_gsheet(gc, latest_file, "MMR_iDempiere", "Monitor MMR (iDempiere)")
            bot_footer(exp, url, "MMR_iDempiere")
        else: 
            print("\n  ⚠️  Tidak ada file di folder download ERP.")
    except Exception as e: 
        print(f"\n  ⚠️  Gagal konversi/upload: {e}")
# =============================================================================
# MAIN — 1 driver, 1 login, 6 tab
# =============================================================================
def run_all_shared(gc, cells):
    driver = make_driver(DOWNLOAD_DIR)
    try:
        try:
            driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": DOWNLOAD_DIR})
            print(f"  ✅  CDP download path: {DOWNLOAD_DIR}")
        except Exception as e: print(f"  ⚠️  CDP: {e}")

        jasper_cells = [c for c in cells if c in (2, 3, 4 , 6 , 7)]
        if jasper_cells:
            print("\n" + "="*60)
            print("  🔑  LOGIN JASPER (1x untuk semua Cell 2/3/4/6/7)")
            print("="*60)
            do_login(driver)

        first_tab = driver.window_handles[0]
        for cell in cells:
            if cell in (2, 3, 4 ,6 ,7):
                try: driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": DOWNLOAD_DIR})
                except: pass
                open_new_tab(driver)
                if   cell == 2: run_cell2(driver, gc)
                elif cell == 3: run_cell3(driver, gc)
                elif cell == 4: run_cell4(driver, gc)
                elif cell == 6: run_cell6(driver, gc)
                elif cell == 7: run_cell7(driver, gc)
                driver.switch_to.window(first_tab)
                print(f"  ↩️   Kembali ke tab utama")
            elif cell == 5:
                open_new_tab(driver)
                run_cell5(driver, gc)
                driver.switch_to.window(first_tab)
                print(f"  ↩️   Kembali ke tab utama")

    finally:
        try: driver.quit()
        except: pass
        print("\n  🔒  Browser ditutup (1x)")

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser()
    parser.add_argument("--cell", type=int, action="append", dest="cells", help="Cell yang dijalankan (bisa diulang: --cell 2 --cell 3)")
    parser.add_argument("--deadline", type=str, default="", help="Target selesai dalam format HH:MM WIB, e.g. 14:30")
    args = parser.parse_args()

    cells = sorted(set(args.cells)) if args.cells else [2, 3, 4, 5 , 6 ,7]
    valid = [c for c in cells if c in (2, 3, 4, 5 ,6 ,7)]
    if not valid: print("❌ Tidak ada cell valid (hanya 2–5)"); sys.exit(1)

    deadline_dt = None
    if args.deadline:
        try:
            h, m = map(int, args.deadline.split(":"))
            now = datetime.now(WIB)
            deadline_dt = now.replace(hour=h, minute=m, second=0, microsecond=0)
            if deadline_dt < now:
                print(f"⚠️ Deadline {args.deadline} sudah lewat, abaikan deadline."); deadline_dt = None
            else:
                print(f"🕐 DEADLINE MODE: target selesai {args.deadline} WIB ({int((deadline_dt - now).total_seconds() / 60)} menit lagi)")
        except ValueError:
            print(f"⚠️ Format deadline salah '{args.deadline}', abaikan."); deadline_dt = None

    print(f"🤖 JasperBot START — {datetime.now(WIB).strftime('%Y-%m-%d %H:%M:%S WIB')}")
    print(f"   Cell    : {valid}")
    print(f"   Mode    : 1 browser → 1 login → {len(valid)} tab")
    gc = init_gc()

    if deadline_dt:
        driver = make_driver(DOWNLOAD_DIR)
        try: driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": DOWNLOAD_DIR})
        except: pass

        jasper_cells = [c for c in valid if c in (2, 3, 4, 6, 7)]
        if jasper_cells: do_login(driver)
        first_tab = driver.window_handles[0]

        for cell in valid:
            if datetime.now(WIB) >= deadline_dt:
                print(f"\n⏰ Deadline tercapai, cell {cell}+ dilewati."); break
            try: driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": DOWNLOAD_DIR})
            except: pass
            open_new_tab(driver)
            if   cell == 2: run_cell2(driver, gc)
            elif cell == 3: run_cell3(driver, gc)
            elif cell == 4: run_cell4(driver, gc)
            elif cell == 5: run_cell5(driver, gc)
            elif cell == 6: run_cell6(driver, gc)
            elif cell == 7: run_cell7(driver, gc)
            driver.switch_to.window(first_tab)
        try: driver.quit()
        except: pass
    else:
        run_all_shared(gc, valid)

    print(f"\n🏁 JasperBot SELESAI — {datetime.now(WIB).strftime('%Y-%m-%d %H:%M:%S WIB')}")
