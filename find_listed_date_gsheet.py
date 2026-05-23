# -*- coding: utf-8 -*-
"""
Tool tìm ngày chào sàn HOSE bằng Chrome AI Search Mode
Đọc dữ liệu từ Google Sheets và ghi kết quả vào cột G (test)

Cấu trúc Sheet:
  A=no | B=ticker | C=company_name | D=exchange | E=listed_year | F=Nguon tim | G=test
"""

import time
import re
import os
import sys
import logging
from datetime import datetime
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.common.exceptions import TimeoutException

import gspread
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow

# ─────────────────────────────────────────────────────────────────
# CẤU HÌNH
# ─────────────────────────────────────────────────────────────────
SPREADSHEET_ID  = "your_spreadsheet_id_here"   # ID của Google Sheets (phần giữa trong URL)
SHEET_NAME      = None   # None = sheet đầu tiên, hoặc đặt tên sheet cụ thể

CREDENTIALS_FILE = "credentials.json"   # File OAuth2 tải từ Google Cloud Console
TOKEN_FILE       = "token.json"          # Lưu token sau lần đăng nhập đầu tiên

# Chỉ số cột trong Google Sheets (1-indexed)
COL_NO       = 1   # A - STT
COL_TICKER   = 2   # B - ticker
COL_NAME     = 3   # C - company_name
COL_EXCHANGE = 4   # D - exchange
COL_DATE     = 5   # E - listed_year
COL_SOURCE   = 6   # F - Nguon tim
COL_RESULT   = 7   # G - test → điền ngày chào sàn

HEADER_ROW     = 1
DATA_START_ROW = 2

WAIT_AI_RESPONSE  = 25
WAIT_BETWEEN_ROWS = 4
CHROME_PROFILE    = None
MAX_ROWS          = None
SKIP_IF_FILLED    = True

# Google Sheets API scopes
SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

LOG_FILE = f"find_listed_date_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

# ─────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────
if sys.stdout.encoding and sys.stdout.encoding.lower() != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8', errors='replace')

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger(__name__)

# ─────────────────────────────────────────────────────────────────
# GOOGLE SHEETS AUTH
# ─────────────────────────────────────────────────────────────────
def get_gsheet_client():
    """Kết nối Google Sheets bằng OAuth2, mở browser để đăng nhập lần đầu."""
    creds = None

    # Load token đã lưu
    if os.path.exists(TOKEN_FILE):
        try:
            creds = Credentials.from_authorized_user_file(TOKEN_FILE, SCOPES)
        except Exception:
            creds = None

    # Nếu chưa có token hoặc hết hạn → mở browser đăng nhập
    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            from google.auth.transport.requests import Request
            creds.refresh(Request())
        else:
            if not os.path.exists(CREDENTIALS_FILE):
                raise FileNotFoundError(
                    f"\nKhong tim thay file '{CREDENTIALS_FILE}'!\n"
                    f"Hay xem huong dan o file HUONG_DAN.txt de tao credentials.json.\n"
                )
            flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_FILE, SCOPES)
            creds = flow.run_local_server(port=0)

        # Lưu token cho lần sau
        with open(TOKEN_FILE, "w") as f:
            f.write(creds.to_json())
        log.info("[AUTH] Da luu token vao token.json")

    client = gspread.authorize(creds)
    log.info("[AUTH] Ket noi Google Sheets thanh cong!")
    return client


def open_sheet(client):
    """Mở spreadsheet và trả về worksheet."""
    ss = client.open_by_key(SPREADSHEET_ID)
    if SHEET_NAME:
        ws = ss.worksheet(SHEET_NAME)
    else:
        ws = ss.get_worksheet(0)
    log.info(f"[SHEET] Da mo: '{ws.title}' | Rows: {ws.row_count}")
    return ws

# ─────────────────────────────────────────────────────────────────
# PHÂN TÍCH NGÀY
# ─────────────────────────────────────────────────────────────────
MONTH_EN = {
    'january':1,'february':2,'march':3,'april':4,'may':5,'june':6,
    'july':7,'august':8,'september':9,'october':10,'november':11,'december':12
}

DATE_PATTERNS = [
    (r'\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\b', 'dmy'),
    (r'\b(\d{4})-(\d{1,2})-(\d{1,2})\b', 'ymd'),
    (r'ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})', 'dmy'),
    (r'\b(\d{1,2})\s+tháng\s+(\d{1,2})[,\s]+năm\s+(\d{4})\b', 'dmy'),
    (r'\b(\d{1,2})\s+tháng\s+(\d{1,2})[,\s]+(\d{4})\b', 'dmy'),
    (r'\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2}),?\s+(\d{4})\b', 'mdy_en'),
    (r'\b(\d{1,2})\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})\b', 'dmy_en'),
]

def parse_date(text: str):
    for pattern, fmt in DATE_PATTERNS:
        for m in re.finditer(pattern, text, re.IGNORECASE):
            try:
                if fmt == 'dmy':
                    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
                elif fmt == 'ymd':
                    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                elif fmt == 'mdy_en':
                    mo = MONTH_EN[m.group(1).lower()]; d, y = int(m.group(2)), int(m.group(3))
                elif fmt == 'dmy_en':
                    d = int(m.group(1)); mo = MONTH_EN[m.group(2).lower()]; y = int(m.group(3))
                else:
                    continue
                if not (1 <= d <= 31 and 1 <= mo <= 12 and 1990 <= y <= 2030):
                    continue
                datetime(y, mo, d)
                return f"{d:02d}/{mo:02d}/{y}"
            except (ValueError, KeyError):
                continue
    return None

LISTING_KEYWORDS = [
    "chào sàn","niêm yết","giao dịch","listed","listing date",
    "lên sàn","chính thức","ipo","hose","ngày giao dịch đầu tiên",
    "first trading","first listed"
]

def score_sentence(s: str) -> int:
    sl = s.lower()
    return sum(1 for kw in LISTING_KEYWORDS if kw in sl)

def find_best_date(full_text: str):
    sentences = re.split(r'[.\n;!?]', full_text)
    ranked = sorted(sentences, key=score_sentence, reverse=True)
    for sent in ranked:
        if score_sentence(sent) == 0:
            break
        d = parse_date(sent)
        if d:
            log.info(f"    [match] '{sent.strip()[:80]}' >> {d}")
            return d
    return parse_date(full_text)

# ─────────────────────────────────────────────────────────────────
# CHROME
# ─────────────────────────────────────────────────────────────────
def start_chrome(profile_path=None) -> webdriver.Chrome:
    opts = Options()
    opts.add_argument("--start-maximized")
    opts.add_argument("--lang=vi-VN,vi")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    if profile_path:
        opts.add_argument(f"--user-data-dir={profile_path}")
    driver = webdriver.Chrome(options=opts)
    driver.execute_script("Object.defineProperty(navigator, 'webdriver', {get: () => undefined})")
    log.info("Chrome da khoi dong.")
    return driver

# ─────────────────────────────────────────────────────────────────
# AI SEARCH
# ─────────────────────────────────────────────────────────────────
AI_SELECTORS = [
    "[data-attrid*='description']",
    "div.IZ6rdc", "div.hgKElc", "div.yDYNvb",
    "span.ILfuVd", "div.LLtSOc",
    "div[class*='kp-blk']", "div.wDYxhc", "div.i8Z77e", "div.V3FYCf",
    "div.VwiC3b", "div.IsZvec",
]

def collect_page_text(driver) -> str:
    collected = []
    for sel in AI_SELECTORS:
        try:
            for el in driver.find_elements(By.CSS_SELECTOR, sel):
                t = el.text.strip()
                if t and len(t) > 10:
                    collected.append(t)
        except Exception:
            pass
    if not collected:
        try:
            collected.append(driver.find_element(By.TAG_NAME, "body").text)
        except Exception:
            pass
    return "\n".join(collected)

def search_ai_mode(driver, company_name: str, ticker: str):
    query = f"listed_year của {company_name} trên sàn HOSE"
    url = "https://www.google.com/search?q=" + re.sub(r"\s+", "+", query) + "&hl=vi&udm=50"
    log.info(f"  >> Query: {query}")
    driver.get(url)
    time.sleep(3)
    try:
        WebDriverWait(driver, WAIT_AI_RESPONSE).until(
            lambda d: "Đang tải" not in d.page_source and "Loading" not in d.page_source
        )
    except TimeoutException:
        pass
    page_text = collect_page_text(driver)
    found_date = find_best_date(page_text)
    source_url = driver.current_url
    try:
        for lnk in driver.find_elements(By.CSS_SELECTOR, "a[jsname='UWckNb'], a[data-ved]"):
            href = lnk.get_attribute("href") or ""
            if href.startswith("http") and "google.com" not in href:
                source_url = href
                break
    except Exception:
        pass
    log.info(f"  << Ngay: {found_date} | Nguon: {(source_url or '')[:70]}")
    return found_date, source_url

# ─────────────────────────────────────────────────────────────────
# XỬ LÝ GOOGLE SHEETS
# ─────────────────────────────────────────────────────────────────
def process_sheet(driver, ws):
    """Đọc từng dòng từ Google Sheet, tìm ngày, ghi kết quả vào cột G."""
    # Lấy toàn bộ dữ liệu 1 lần (giảm API calls)
    all_rows = ws.get_all_values()
    total_data = len(all_rows)
    log.info(f"[SHEET] Tong so dong co du lieu: {total_data}")

    processed = skipped = errors = 0
    # Batch update để ghi nhiều ô 1 lần (tiết kiệm quota)
    batch_updates = []   # list of (row_idx_1based, col, value)

    for i, row in enumerate(all_rows):
        row_idx = i + 1   # 1-indexed

        # Bỏ qua header
        if row_idx < DATA_START_ROW:
            continue

        # Giới hạn số dòng
        if MAX_ROWS is not None and processed >= MAX_ROWS:
            log.info(f"Dat gioi han {MAX_ROWS} dong, dung.")
            break

        # Đọc các cột (đề phòng dòng ngắn)
        def cell(col_1indexed):
            idx = col_1indexed - 1
            return row[idx].strip() if idx < len(row) else ""

        ticker   = cell(COL_TICKER)
        name     = cell(COL_NAME)
        exchange = cell(COL_EXCHANGE)
        existing = cell(COL_RESULT)

        # Bỏ qua dòng trống
        if not ticker and not name:
            continue

        # Bỏ qua nếu đã có kết quả
        if SKIP_IF_FILLED and existing:
            log.info(f"[SKIP] Row {row_idx} {ticker} - da co: {existing}")
            skipped += 1
            continue

        # Chỉ xử lý HOSE
        if exchange.upper() != "HOSE":
            log.info(f"[SKIP] Row {row_idx} {ticker} - san {exchange}")
            skipped += 1
            continue

        log.info(f"\n[ROW {row_idx}] {ticker} -- {name}")

        try:
            found_date, source_url = search_ai_mode(driver, name, ticker)
            result_val = found_date if found_date else "Khong tim thay"

            # Ghi ngay vào sheet
            ws.update_cell(row_idx, COL_RESULT, result_val)
            log.info(f"  [OK] Da ghi vao sheet: {result_val}")

            if found_date:
                processed += 1
            else:
                errors += 1

        except Exception as exc:
            log.error(f"  [ERR] Loi: {exc}")
            try:
                ws.update_cell(row_idx, COL_RESULT, f"LOI: {str(exc)[:60]}")
            except Exception:
                pass
            errors += 1

        # Nghỉ giữa các dòng (tránh rate limit Google API + Google Search)
        time.sleep(WAIT_BETWEEN_ROWS)

    log.info(f"\n{'='*55}")
    log.info(f"Xong! Tim thay: {processed} | Bo qua: {skipped} | Loi/Khong thay: {errors}")
    log.info(f"Ket qua da ghi vao Google Sheets!")
    log.info(f"Link: https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}")

# ─────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────
def main():
    log.info("=" * 55)
    log.info("  TOOL TIM NGAY CHAO SAN HOSE -- Google Sheets")
    log.info("=" * 55)

    # Kết nối Google Sheets
    log.info("[1/3] Ket noi Google Sheets...")
    try:
        client = get_gsheet_client()
        ws = open_sheet(client)
    except FileNotFoundError as e:
        log.error(str(e))
        input("Nhan Enter de thoat...")
        return
    except Exception as e:
        log.error(f"Loi ket noi Google Sheets: {e}")
        input("Nhan Enter de thoat...")
        return

    # Khởi động Chrome
    log.info("[2/3] Khoi dong Chrome...")
    driver = start_chrome(CHROME_PROFILE)

    try:
        driver.get("https://www.google.com/?hl=vi")
        time.sleep(2)
        log.info("[3/3] Bat dau xu ly...\n")
        process_sheet(driver, ws)
    except KeyboardInterrupt:
        log.info("\nDung boi nguoi dung (Ctrl+C).")
    finally:
        input("\n>>> Nhan Enter de dong Chrome va ket thuc <<<")
        driver.quit()
        log.info("Da dong Chrome.")

if __name__ == "__main__":
    main()
