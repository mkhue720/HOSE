# -*- coding: utf-8 -*-
"""
Tool tìm ngày chào sàn HOSE bằng Chrome AI Search Mode
Prompt: "listed_year của <company_name> trên sàn HOSE"
Điền kết quả vào cột G (test) của file Excel

Cấu trúc Excel:
  A=no | B=ticker | C=company_name | D=exchange | E=listed_year | F=Nguồn tìm | G=test
"""

import time
import re
import os
import sys
import shutil
import logging
from datetime import datetime
from openpyxl import load_workbook
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, NoSuchElementException

# ─────────────────────────────────────────────────────────────────
# CẤU HÌNH
# ─────────────────────────────────────────────────────────────────
EXCEL_FILE        = "Book1.xlsx"   # File Excel cần cập nhật
SHEET_NAME        = "Sheet1"       # Tên sheet
HEADER_ROW        = 1              # Dòng tiêu đề (1-indexed)
DATA_START_ROW    = 2              # Dòng dữ liệu đầu tiên

# Chỉ số cột (1-indexed)
COL_NO       = 1   # A - STT
COL_TICKER   = 2   # B - ticker
COL_NAME     = 3   # C - company_name
COL_EXCHANGE = 4   # D - exchange
COL_DATE     = 5   # E - listed_year (đã có)
COL_SOURCE   = 6   # F - Nguồn tìm
COL_RESULT   = 7   # G - test → điền ngày chào sàn AI tìm

WAIT_AI_RESPONSE  = 25    # Giây chờ tối đa AI trả lời
WAIT_BETWEEN_ROWS = 4     # Giây nghỉ giữa các dòng
CHROME_PROFILE    = None  # None = dùng profile tạm. Hoặc set đường dẫn profile Chrome của bạn
MAX_ROWS          = None  # None = xử lý tất cả. Đặt số nguyên để giới hạn

# Bỏ qua dòng đã có dữ liệu ở cột G
SKIP_IF_FILLED = True

LOG_FILE = f"find_listed_date_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"

# ─────────────────────────────────────────────────────────────────
# LOGGING (UTF-8)
# ─────────────────────────────────────────────────────────────────
# Fix Windows console encoding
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
# PHÂN TÍCH NGÀY TỪ TEXT
# ─────────────────────────────────────────────────────────────────
MONTH_EN = {
    'january':1,'february':2,'march':3,'april':4,'may':5,'june':6,
    'july':7,'august':8,'september':9,'october':10,'november':11,'december':12
}
MONTH_VI = {
    'một':1,'hai':2,'ba':3,'bốn':4,'năm':5,'sáu':6,
    'bảy':7,'tám':8,'chín':9,'mười':10,'mười một':11,'mười hai':12
}

DATE_PATTERNS = [
    # dd/mm/yyyy hoặc dd-mm-yyyy
    (r'\b(\d{1,2})[/\-](\d{1,2})[/\-](\d{4})\b', 'dmy'),
    # yyyy-mm-dd
    (r'\b(\d{4})-(\d{1,2})-(\d{1,2})\b', 'ymd'),
    # ngày dd tháng mm năm yyyy (tiếng Việt)
    (r'ngày\s+(\d{1,2})\s+tháng\s+(\d{1,2})\s+năm\s+(\d{4})', 'dmy'),
    # dd tháng mm năm yyyy
    (r'\b(\d{1,2})\s+tháng\s+(\d{1,2})[,\s]+năm\s+(\d{4})\b', 'dmy'),
    # dd tháng mm, yyyy
    (r'\b(\d{1,2})\s+tháng\s+(\d{1,2})[,\s]+(\d{4})\b', 'dmy'),
    # January 15, 2016
    (r'\b(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{1,2}),?\s+(\d{4})\b', 'mdy_en'),
    # 15 January 2016
    (r'\b(\d{1,2})\s+(January|February|March|April|May|June|July|August|September|October|November|December)\s+(\d{4})\b', 'dmy_en'),
]

def parse_date(text: str):
    """Trích xuất ngày đầu tiên hợp lệ từ text → dd/mm/yyyy hoặc None"""
    for pattern, fmt in DATE_PATTERNS:
        for m in re.finditer(pattern, text, re.IGNORECASE):
            try:
                if fmt == 'dmy':
                    d, mo, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
                elif fmt == 'ymd':
                    y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
                elif fmt == 'mdy_en':
                    mo = MONTH_EN[m.group(1).lower()]
                    d, y = int(m.group(2)), int(m.group(3))
                elif fmt == 'dmy_en':
                    d = int(m.group(1))
                    mo = MONTH_EN[m.group(2).lower()]
                    y = int(m.group(3))
                else:
                    continue

                # Validate cơ bản
                if not (1 <= d <= 31 and 1 <= mo <= 12 and 1990 <= y <= 2030):
                    continue
                datetime(y, mo, d)  # Validate ngày thực sự tồn tại
                return f"{d:02d}/{mo:02d}/{y}"
            except (ValueError, KeyError):
                continue
    return None

# ─────────────────────────────────────────────────────────────────
# KEYWORD KEYWORDS ĐỂ XÁC ĐỊNH ĐOẠN TEXT LIÊN QUAN
# ─────────────────────────────────────────────────────────────────
LISTING_KEYWORDS = [
    "chào sàn", "niêm yết", "giao dịch", "listed", "listing date",
    "lên sàn", "chính thức", "ipo", "hose", "hoạt động",
    "ngày giao dịch đầu tiên", "first trading", "first listed"
]

def score_sentence(sentence: str) -> int:
    """Chấm điểm câu: càng nhiều keyword liên quan đến niêm yết thì càng cao"""
    s = sentence.lower()
    return sum(1 for kw in LISTING_KEYWORDS if kw in s)

def find_best_date(full_text: str):
    """
    Chia text thành câu, ưu tiên câu có keyword liên quan đến niêm yết,
    rồi trích xuất ngày.
    """
    sentences = re.split(r'[.\n;!?]', full_text)
    # Sắp xếp theo điểm keyword giảm dần
    ranked = sorted(sentences, key=score_sentence, reverse=True)

    for sent in ranked:
        if score_sentence(sent) == 0:
            break  # Không còn câu liên quan
        d = parse_date(sent)
        if d:
            log.info(f"    [match] '{sent.strip()[:80]}' → {d}")
            return d

    # Fallback: tìm trong toàn bộ text
    return parse_date(full_text)

# ─────────────────────────────────────────────────────────────────
# KHỞI ĐỘNG CHROME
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
    driver.execute_script(
        "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"
    )
    log.info("Chrome da khoi dong thanh cong.")
    return driver

# ─────────────────────────────────────────────────────────────────
# THỰC HIỆN TÌM KIẾM AI
# ─────────────────────────────────────────────────────────────────

# CSS selectors của các block AI/snippet trên Google
AI_SELECTORS = [
    # AI Overview (Google Labs / AI Mode)
    "[data-attrid*='description']",
    "div.IZ6rdc",
    "div.hgKElc",          # Featured snippet body
    "div.yDYNvb",          # Snippet text
    "span.ILfuVd",         # Direct answer
    "div.LLtSOc",          # AI overview block
    "div[class*='kp-blk']",
    "div.wDYxhc",
    "div.i8Z77e",
    "div.V3FYCf",
    # Kết quả thông thường (fallback)
    "div.VwiC3b",          # Search result snippet
    "div.IsZvec",
]

def collect_page_text(driver: webdriver.Chrome) -> str:
    """Thu thập text từ các phần tử AI/snippet trên trang"""
    collected = []
    for sel in AI_SELECTORS:
        try:
            elements = driver.find_elements(By.CSS_SELECTOR, sel)
            for el in elements:
                t = el.text.strip()
                if t and len(t) > 10:
                    collected.append(t)
        except Exception:
            pass

    # Nếu không tìm được gì qua selectors, lấy toàn bộ body
    if not collected:
        try:
            body = driver.find_element(By.TAG_NAME, "body")
            collected.append(body.text)
        except Exception:
            pass

    return "\n".join(collected)


def search_ai_mode(driver: webdriver.Chrome, company_name: str, ticker: str):
    """
    Mở Google AI Search (udm=50) và tìm ngày chào sàn.
    Trả về (date_str hoặc None, source_url hoặc None)
    """
    query = f"listed_year của {company_name} trên sàn HOSE"
    # udm=50 = Google AI Mode (Search Labs AI Overview)
    url = "https://www.google.com/search?q=" + re.sub(r"\s+", "+", query) + "&hl=vi&udm=50"

    log.info(f"  >> Query: {query}")
    driver.get(url)

    # Chờ trang load
    time.sleep(3)

    # Chờ thêm nếu AI đang xử lý (spinner)
    try:
        WebDriverWait(driver, WAIT_AI_RESPONSE).until(
            lambda d: "Đang tải" not in d.page_source and "Loading" not in d.page_source
        )
    except TimeoutException:
        pass

    # Thu thập text
    page_text = collect_page_text(driver)
    found_date = find_best_date(page_text)

    # Lấy URL nguồn đầu tiên
    source_url = driver.current_url
    try:
        links = driver.find_elements(By.CSS_SELECTOR, "a[jsname='UWckNb'], a[data-ved]")
        for lnk in links:
            href = lnk.get_attribute("href") or ""
            if href.startswith("http") and "google.com" not in href:
                source_url = href
                break
    except Exception:
        pass

    log.info(f"  << Ngay: {found_date} | Nguon: {source_url[:70] if source_url else 'N/A'}")
    return found_date, source_url


# ─────────────────────────────────────────────────────────────────
# LƯU EXCEL AN TOÀN (tránh conflict khi Excel đang mở)
# ─────────────────────────────────────────────────────────────────
def save_workbook_safe(wb, filepath: str, retries: int = 3, delay: int = 5):
    """
    Lưu workbook an toàn:
    - Lưu vào file tạm trước
    - Rename đè lên file gốc
    - Retry tối đa `retries` lần nếu bị Permission denied
    """
    tmp_path = filepath + ".tmp_save"
    for attempt in range(1, retries + 1):
        try:
            wb.save(tmp_path)
            if os.path.exists(filepath):
                os.replace(tmp_path, filepath)  # atomic rename
            else:
                os.rename(tmp_path, filepath)
            return True
        except PermissionError as e:
            if attempt < retries:
                log.warning(f"  [SAVE] Lan {attempt}: File bi khoa (Excel dang mo?). Thu lai sau {delay}s...")
                log.warning(f"         >> Hay DONG FILE Book1.xlsx TRONG EXCEL roi nhan OK <<")
                # Popup thông báo không blocking
                try:
                    import ctypes
                    ctypes.windll.user32.MessageBoxW(
                        0,
                        f"Book1.xlsx dang bi khoa!\n\nHay DONG FILE TRONG EXCEL roi nhan OK de tiep tuc.",
                        "Tool Tim Ngay Chao San - Can dong Excel",
                        0x40  # MB_ICONINFORMATION
                    )
                except Exception:
                    time.sleep(delay)
            else:
                log.error(f"  [SAVE] THAT BAI sau {retries} lan thu: {e}")
                log.error(f"  >> Du lieu CHUA duoc luu cho dong nay! Hay dong Excel va chay lai. <<")
                if os.path.exists(tmp_path):
                    os.remove(tmp_path)
                return False
    return False


# ─────────────────────────────────────────────────────────────────
# XỬ LÝ EXCEL
# ─────────────────────────────────────────────────────────────────
def process_excel(driver: webdriver.Chrome):
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME] if SHEET_NAME else wb.active
    log.info(f"File: {EXCEL_FILE}  |  Sheet: {ws.title}  |  Rows: {ws.max_row}")

    # Đặt tiêu đề cột G nếu chưa có
    header_g = ws.cell(row=HEADER_ROW, column=COL_RESULT).value
    if not header_g:
        ws.cell(row=HEADER_ROW, column=COL_RESULT).value = "test"

    processed = skipped = errors = 0

    for row_idx in range(DATA_START_ROW, ws.max_row + 1):
        ticker   = ws.cell(row=row_idx, column=COL_TICKER).value
        name     = ws.cell(row=row_idx, column=COL_NAME).value
        exchange = ws.cell(row=row_idx, column=COL_EXCHANGE).value
        existing = ws.cell(row=row_idx, column=COL_RESULT).value

        # Bỏ qua dòng hoàn toàn rỗng
        if not ticker and not name:
            continue

        # Giới hạn số dòng xử lý
        if MAX_ROWS is not None and processed >= MAX_ROWS:
            log.info(f"Đạt giới hạn {MAX_ROWS} dòng, dừng.")
            break

        # Bỏ qua nếu đã có dữ liệu ở cột G
        if SKIP_IF_FILLED and existing:
            log.info(f"[SKIP] Row {row_idx} {ticker} - da co: {existing}")
            skipped += 1
            continue

        # Chỉ xử lý sàn HOSE
        exch_str = str(exchange).strip().upper() if exchange else ""
        if exch_str != "HOSE":
            log.info(f"[SKIP] Row {row_idx} {ticker} - san {exch_str}")
            skipped += 1
            continue

        log.info(f"\n[ROW {row_idx}] {ticker} — {name}")

        try:
            found_date, source_url = search_ai_mode(driver, str(name).strip(), str(ticker).strip())

            ws.cell(row=row_idx, column=COL_RESULT).value = found_date if found_date else "Khong tim thay"
            saved = save_workbook_safe(wb, EXCEL_FILE)

            if found_date:
                log.info(f"  [OK] Da dien: {found_date}{' (da luu)' if saved else ' (CHUA LUU - loi file)'}")
                processed += 1
            else:
                log.warning(f"  [??] Khong tim thay ngay")
                errors += 1

        except PermissionError as exc:
            log.error(f"  [ERR] Loi quyen truy cap file: {exc}")
            log.error(f"  >> Hay DONG Book1.xlsx trong Excel roi chay lai tool! <<")
            errors += 1
        except Exception as exc:
            log.error(f"  [ERR] Loi: {exc}")
            ws.cell(row=row_idx, column=COL_RESULT).value = f"LOI: {str(exc)[:60]}"
            save_workbook_safe(wb, EXCEL_FILE)
            errors += 1

        time.sleep(WAIT_BETWEEN_ROWS)

    log.info(f"\n{'='*55}")
    log.info(f"Xong! Tim thay: {processed} | Bo qua: {skipped} | Loi/Khong thay: {errors}")
    log.info(f"Ket qua da luu vao: {os.path.abspath(EXCEL_FILE)}")


# ─────────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────────
def main():
    log.info("=" * 55)
    log.info("  TOOL TÌM NGÀY CHÀO SÀN HOSE — Chrome AI Search")
    log.info("=" * 55)

    if not os.path.exists(EXCEL_FILE):
        log.error(f"Không tìm thấy file Excel: {EXCEL_FILE}")
        return

    driver = start_chrome(CHROME_PROFILE)
    try:
        # Mở Google để khởi động phiên
        driver.get("https://www.google.com/?hl=vi")
        time.sleep(2)
        log.info("Chrome san sang. Bat dau xu ly...\n")
        process_excel(driver)
    except KeyboardInterrupt:
        log.info("\nDừng bởi người dùng (Ctrl+C).")
    finally:
        input("\n>>> Nhan Enter de dong Chrome va ket thuc <<<")
        driver.quit()
        log.info("Da dong Chrome.")


if __name__ == "__main__":
    main()
