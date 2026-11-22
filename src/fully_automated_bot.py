import os
import copy
import html
import re
import sys
import time
import glob
import shutil
import struct
import warnings
import datetime
from datetime import datetime as dt, timedelta
import smtplib
import ssl
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email.mime.image import MIMEImage
from email import encoders
import pandas as pd
import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side
from openpyxl.worksheet.views import Selection
from openpyxl.workbook.views import BookView

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# ================= CONFIGURATIONS =================

SRC_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR = os.path.dirname(SRC_DIR)
if SRC_DIR not in sys.path:
    sys.path.insert(0, SRC_DIR)


def _load_env_file(env_path):
    """Load key=value pairs from a local .env file without overwriting OS env vars."""
    if not os.path.exists(env_path):
        return
    with open(env_path, "r", encoding="utf-8") as env_file:
        for raw_line in env_file:
            line = raw_line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            key = key.strip()
            val = val.strip().strip('"').strip("'")
            if key and key not in os.environ:
                os.environ[key] = val


def _require_env_vars(*names):
    """Raise a clear error if any required environment variable is unset or empty."""
    missing = [name for name in names if not globals().get(name)]
    if missing:
        raise ValueError(f"Missing required environment variables: {', '.join(missing)}")


_load_env_file(os.path.join(BASE_DIR, ".env"))
_load_env_file(os.path.join(BASE_DIR, "config", ".env"))

LOGIN_URL = os.environ.get("LOGIN_URL")
DSL_USER = os.environ.get("DSL_USER")
DSL_PASS = os.environ.get("DSL_PASS")

# --- EMAIL CONFIGURATIONS ---
COORDINATOR_EMAIL = os.environ.get("COORDINATOR_EMAIL")
SALES_MANAGER_EMAIL = os.environ.get("SALES_MANAGER_EMAIL")
FINANCE_DIRECTOR_EMAIL = os.environ.get("FINANCE_DIRECTOR_EMAIL")
FINANCE_MANAGER_EMAIL = os.environ.get("FINANCE_MANAGER_EMAIL")
CREDIT_CONTROL_EMAIL = os.environ.get("CREDIT_CONTROL_EMAIL")
EMAIL_METHOD = os.environ.get("EMAIL_METHOD", "smtp")
SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
try:
    SMTP_PORT = int(os.environ.get("SMTP_PORT", "465"))
except ValueError:
    SMTP_PORT = 465
SMTP_USER = os.environ.get("SMTP_USER")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD")

# --- TELEGRAM ALERT CONFIGURATIONS (OPTIONAL) ---
TELEGRAM_BOT_TOKEN = (os.environ.get("TELEGRAM_BOT_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.environ.get("TELEGRAM_CHAT_ID") or "").strip()

warnings.filterwarnings("ignore", category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

DEPARTMENTS = [
    {"name": "DSL - Auto Parts", "tag": "DSL", "value": "Spares"}
]

# Calculate start and end dates (support command line arguments for specific month/year)
today = dt.now()
first_day_this_month = today.replace(day=1)
last_day_prev_month = first_day_this_month - timedelta(days=1)
first_day_prev_month = last_day_prev_month.replace(day=1)

target_month = None
target_year = None
for i, arg in enumerate(sys.argv):
    if arg in ["--month", "-m"] and i + 1 < len(sys.argv):
        try:
            target_month = int(sys.argv[i + 1])
        except ValueError:
            pass
    elif arg in ["--year", "-y"] and i + 1 < len(sys.argv):
        try:
            target_year = int(sys.argv[i + 1])
        except ValueError:
            pass

if target_month is not None:
    year = target_year if target_year is not None else today.year
    first_day_prev_month = dt(year, target_month, 1)
    if target_month == 12:
        first_day_next_month = dt(year + 1, 1, 1)
    else:
        first_day_next_month = dt(year, target_month + 1, 1)
    last_day_prev_month = first_day_next_month - timedelta(days=1)

START_DATE = first_day_prev_month.strftime("%d/%m/%y")
END_DATE = last_day_prev_month.strftime("%d/%m/%y")

# Resolve workspace paths cleanly from src/ parent (project root)
WORK_DIR = os.path.join(BASE_DIR, ".tmp_work")
DOWNLOAD_DIR = os.path.join(WORK_DIR, "Temp_Downloads")
RAW_DATA_DIR = os.path.join(WORK_DIR, "Sales_Raw_Data")
ABS_DOWNLOAD_DIR = os.path.abspath(DOWNLOAD_DIR)
REPORTS_DIR = os.path.join(BASE_DIR, "reports")
_ASSET_LOGO_PATH = os.path.join(BASE_DIR, "assets", "dsl_logo.png")
COMPANY_LOGO_PATH = _ASSET_LOGO_PATH if os.path.exists(_ASSET_LOGO_PATH) else os.path.join(BASE_DIR, "dsl_logo.png")

# ================= HELPER FUNCTIONS =================

def log(msg):
    print(f"[{dt.now().strftime('%H:%M:%S')}] {msg}")

def _set_windows_file_attr(path, attrs):
    """Best-effort Windows file attribute update (0x02 hidden, 0x80 normal)."""
    if os.name == 'nt' and path:
        try:
            import ctypes
            ctypes.windll.kernel32.SetFileAttributesW(path, attrs)
        except Exception:
            pass

def _remove_file_if_exists(path):
    """Clear Windows read-only/hidden attributes and remove file if present."""
    if os.path.exists(path):
        _set_windows_file_attr(path, 0x80)
        os.remove(path)

def _format_percent_num_fmt(rate):
    try:
        pct = round(float(rate) * 100.0, 4)
        return "0%" if pct.is_integer() else "0.0%"
    except (TypeError, ValueError):
        return "0%"

def _is_cash_discount(disc_pct, cash_rates):
    return any(abs(float(disc_pct) - float(r)) < 1e-6 for r in cash_rates)

def _effective_gross_up_rates(brand_label, rules):
    """Merge global cash discount rates with any per-brand allowed invoice discount percentages."""
    base = tuple(rules.get("cash_discount_rates") or ())
    brand_allowed = (rules.get("brand_allowed_inv_discs") or {}).get(
        str(brand_label or "").strip().upper(), ()
    )
    if not brand_allowed:
        return base
    return tuple(dict.fromkeys((*base, *(float(r) for r in brand_allowed))))

def _load_google_report_rules(excel_master=None):
    import convert_to_sap_dtw
    rules = convert_to_sap_dtw.fetch_report_rules(excel_master=excel_master)
    source_desc = rules["source_desc"]
    tiered_groups = set((rules.get("brand_tiers") or {}).keys())
    groups_summary = ", ".join(
        f"{g}[{rules['brand_warehouses'][g]}{'/TIERED' if g in tiered_groups else ''}]"
        for g, _ in rules["brand_groups"]
    )
    log(
        f"Loaded {len(rules['brand_groups'])} active Report Group(s) from {source_desc}: {groups_summary}."
    )
    log(
        f"Loaded {len(rules['excluded_customers'])} active EXCLUDED_CUSTOMERS, "
        f"{len(rules['excluded_reps'])} active EXCLUDED_SPO {rules['excluded_reps']}, "
        f"CashDisc={rules['cash_discount_rates']} (no fallbacks)."
    )
    return rules

def _resolve_brand_discount(brand_label, brand_rates):
    key = str(brand_label or "").strip().upper()
    if key in brand_rates:
        return float(brand_rates[key])
    raise ValueError(
        f"Brand '{brand_label}' is missing 'Discount %' in Google Sheets BRAND_MASTER — "
        "process aborted (fallbacks are disabled)."
    )

def _evaluate_invoice_discount_row(
    brand_label,
    disc_pct,
    clean_total_sale,
    brand_min_threshold,
    invoice_amnt_with_vat,
    rules,
):
    """
    Evaluate tier/flat discount rules and invoice-discount exclusions for one sales row.
    Returns (is_excluded, excl_reason, sort_key, gross_amnt, add_dis_rate, should_gross_up).
    """
    from decimal import Decimal

    key = str(brand_label or "").strip().upper()
    cash_discount_rates = tuple(rules.get("cash_discount_rates") or ())
    brand_tiers = rules.get("brand_tiers") or {}
    tiers = brand_tiers.get(key)

    if disc_pct < 0.0:
        return True, "Negative Discount", "1", invoice_amnt_with_vat, 0.0, False

    if tiers:
        allowed_all = _effective_gross_up_rates(key, rules)
        matched_tier = next(
            (t for t in sorted(tiers, key=lambda x: x["min_sales"], reverse=True)
             if clean_total_sale >= t["min_sales"]),
            None,
        )
        if matched_tier is None:
            if disc_pct > 0.0 and not _is_cash_discount(disc_pct, allowed_all):
                return True, "Already Discounted", "1", invoice_amnt_with_vat, 0.0, False
            return True, "Below Threshold", "2", invoice_amnt_with_vat, 0.0, False

        target_dec = Decimal(str(matched_tier["target_rate"]))
        net_existing = bool(matched_tier.get("net_existing_disc"))
        tier_allowed = tuple(matched_tier.get("allowed_inv_disc_rates") or ()) if net_existing else cash_discount_rates

        if disc_pct > 0.0:
            if not _is_cash_discount(disc_pct, tier_allowed):
                return True, "Already Discounted", "1", invoice_amnt_with_vat, 0.0, False
            if net_existing:
                effective_dec = target_dec - (Decimal(str(disc_pct)) / Decimal("100"))
                if effective_dec <= Decimal("0"):
                    return True, "Already Discounted", "1", invoice_amnt_with_vat, 0.0, False
                gross_amnt = invoice_amnt_with_vat / (100.0 - disc_pct) * 100.0
                return False, "", "", gross_amnt, float(effective_dec), True
            gross_amnt = invoice_amnt_with_vat / (100.0 - disc_pct) * 100.0
            return False, "", "", gross_amnt, float(target_dec), True

        return False, "", "", invoice_amnt_with_vat, float(target_dec), False

    # Flat-rate brand from BRAND_MASTER
    add_dis_rate = _resolve_brand_discount(brand_label, rules["brand_rates"])
    if disc_pct > 0.0 and not _is_cash_discount(disc_pct, cash_discount_rates):
        return True, "Already Discounted", "1", invoice_amnt_with_vat, 0.0, False
    if clean_total_sale < brand_min_threshold:
        return True, "Below Threshold", "2", invoice_amnt_with_vat, 0.0, False

    if disc_pct > 0.0 and _is_cash_discount(disc_pct, cash_discount_rates):
        gross_amnt = invoice_amnt_with_vat / (100.0 - disc_pct) * 100.0
        return False, "", "", gross_amnt, add_dis_rate, True
    return False, "", "", invoice_amnt_with_vat, add_dis_rate, False

def clean_folders():
    for d in [DOWNLOAD_DIR, RAW_DATA_DIR]:
        if os.path.exists(d): 
            try:
                shutil.rmtree(d)
            except Exception as e:
                log(f"Warning: Could not remove directory {d}: {e}")
        os.makedirs(d, exist_ok=True)
    log(" Folders Cleaned.")

def count_completed_files():
    if not os.path.exists(DOWNLOAD_DIR): return 0
    files = glob.glob(os.path.join(DOWNLOAD_DIR, "*.xlsx"))
    return len(files)

def wait_for_apex_loading(driver, wait):
    try:
        try:
            # Optimized: Reduced wait time to detect spinner
            WebDriverWait(driver, 0.5).until(EC.presence_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
        except: pass
        wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
    except: pass

def get_numeric_len(val):
    if isinstance(val, int) and not isinstance(val, bool):
        return len(str(val))
    try:
        val_float = float(val)
        abs_val = abs(val_float)
        if abs_val < 1.0:
            val_str_len = 5 if val_float < 0 else 4
        else:
            int_len = len(str(int(abs_val)))
            val_str_len = int_len + (int_len - 1) // 3 + 3
            if val_float < 0:
                val_str_len += 1
        return val_str_len
    except (ValueError, TypeError):
        return len(str(val))

# All brand groups, sections, multi-brand combinations, thresholds, discounts, warehouses,
# and exclusions are loaded live from Google Sheets (BRAND_MASTER / SETTINGS / SAP_SETTINGS).

def _resolve_brand_threshold(brand_label, brand_thresholds):
    key = str(brand_label or "").strip().upper()
    if key in brand_thresholds:
        return float(brand_thresholds[key])
    raise ValueError(
        f"Brand '{brand_label}' is missing 'Min Sales Threshold' in Google Sheets BRAND_MASTER — "
        "process aborted (fallbacks are disabled)."
    )

def autofit_sheet_columns(sheet, start_row=1):
    # Automatically skip first two rows for detailed sheets containing titles to prevent Column A stretching
    if start_row == 1:
        if sheet.title in ("NON ARCH", "FULL GRN", "ADD DIS"):
            start_row = 3
        elif sheet.max_row >= 3 and str(sheet.cell(row=3, column=1).value or "").strip() == "Cus.code":
            start_row = 3
    cols_data = list(sheet.iter_cols(values_only=True))
    if not cols_data:
        return

    for col_idx, col_cells in enumerate(cols_data, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)

        # Header floor: longest label in rows above start_row
        # Column A: skip header rows so the report title never widens the Cus.code column
        data_cells = col_cells[start_row - 1:]
        if col_idx == 1:
            header_max = 0
            # Also exclude any REPORT title strings that leaked into data range
            data_cells = [x for x in data_cells if not (isinstance(x, str) and "REPORT" in x)]
        else:
            header_cells = [x for x in col_cells[:start_row - 1] if x is not None]
            header_max = max((get_numeric_len(x) for x in header_cells), default=0)

        non_none = [x for x in data_cells if x is not None]

        if not non_none:
            sheet.column_dimensions[col_letter].width = max(header_max + 3, 10)
            continue

        # Separate real values from formula strings
        real_vals    = [x for x in non_none if not (isinstance(x, str) and x.startswith("="))]
        formula_vals = [x for x in non_none if     (isinstance(x, str) and x.startswith("="))]

        # Measure real values
        if real_vals:
            all_numeric = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in real_vals)
            if all_numeric:
                data_max = max(get_numeric_len(min(real_vals)), get_numeric_len(max(real_vals)))
            else:
                data_max = max(10 if isinstance(x, (datetime.datetime, datetime.date)) else get_numeric_len(x) for x in real_vals)
        else:
            data_max = 0

        # For formula cells, derive width from column I (inv amnt with VAT) — best available proxy for monetary cols
        if formula_vals:
            inv_col = cols_data[8] if len(cols_data) > 8 else []  # col 9 = INVOICE AMNT WITH VAT
            inv_data = [x for x in inv_col[start_row - 1:] if isinstance(x, (int, float)) and not isinstance(x, bool)]
            if inv_data:
                formula_proxy = max(get_numeric_len(min(inv_data)), get_numeric_len(max(inv_data)))
            else:
                formula_proxy = 14  # fallback: wide enough for any monetary amount
            data_max = max(data_max, formula_proxy)

        max_len = max(header_max, data_max)
        sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)

# ================= DOWN-LOADER =================

def _extract_apex_session_id(url):
    match = re.search(r"[?&]session=([^&#]+)", url or "")
    if match:
        return match.group(1)
    if url and "f?p=" in url:
        parts = url.split("f?p=", 1)[1].split(":")
        if len(parts) >= 3 and parts[2]:
            return parts[2]
    return None

def _open_apex_report_page(driver, wait, link_locator, apex_page_id, item_id, label):
    """Click the Home report link when available, otherwise navigate directly to the APEX page."""
    try:
        link = WebDriverWait(driver, 5).until(EC.element_to_be_clickable(link_locator))
        driver.execute_script("arguments[0].click();", link)
        wait_for_apex_loading(driver, wait)
        wait.until(EC.presence_of_element_located((By.ID, item_id)))
        return
    except Exception:
        pass

    session_id = _extract_apex_session_id(driver.current_url)
    if not session_id:
        raise RuntimeError(f"Could not find APEX session ID for '{label}' at {driver.current_url}")
    ords_prefix = driver.current_url.split("/ords/", 1)[0] + "/ords/"
    direct_url = f"{ords_prefix}f?p=100:{apex_page_id}:{session_id}"
    log(f" Home link for '{label}' unavailable; opening APEX page {apex_page_id} directly...")
    driver.get(direct_url)
    wait_for_apex_loading(driver, wait)
    wait.until(EC.presence_of_element_located((By.ID, item_id)))

def _set_apex_select_value(driver, item_id, preferred_value, preferred_label=None):
    """Select an option on an Oracle APEX select item, falling back to label match if needed."""
    resolved = driver.execute_script(
        """
        const itemId = arguments[0];
        const prefVal = arguments[1];
        const prefLabel = arguments[2] || "";
        const el = document.getElementById(itemId);
        let options = [];
        let chosenVal = prefVal;
        let chosenLabel = prefLabel;
        let matched = false;
        if (el && el.options) {
            options = Array.from(el.options).map(o => ({
                value: o.value,
                text: (o.textContent || o.innerText || "").trim()
            }));
            const exact = options.find(o => o.value === prefVal);
            const ciVal = options.find(o => o.value.toLowerCase() === String(prefVal).toLowerCase());
            const ciLbl = prefLabel
                ? options.find(o => o.text.toLowerCase() === String(prefLabel).toLowerCase())
                : null;
            const pick = exact || ciVal || ciLbl;
            if (pick) {
                chosenVal = pick.value;
                chosenLabel = pick.text;
                matched = true;
            }
        }
        apex.item(itemId).setValue(chosenVal, null, true);
        return { matched, chosenVal, chosenLabel, options };
        """,
        item_id,
        preferred_value,
        preferred_label or "",
    )
    if resolved and resolved.get("matched"):
        log(f" Selected {item_id} = '{resolved['chosenVal']}' ({resolved['chosenLabel']})")
    else:
        log(f" Warning: '{preferred_value}' not found directly in {item_id}. Available options: {resolved.get('options') if resolved else []}")
    return resolved


def run_downloader(headless=True):
    _require_env_vars("LOGIN_URL", "DSL_USER", "DSL_PASS")
    clean_folders()
    log(f" Download Period: {START_DATE} to {END_DATE}")
    
    chrome_options = Options()
    if headless:
        chrome_options.add_argument("--headless=new")
    chrome_options.add_argument("--start-maximized")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36")

    prefs = {"download.default_directory": ABS_DOWNLOAD_DIR, "download.prompt_for_download": False}
    chrome_options.add_experimental_option("prefs", prefs)

    driver = None
    try:
        log(f" Starting Downloader (Headless={headless})...")
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)
        driver.maximize_window()
        
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": ABS_DOWNLOAD_DIR})
        wait = WebDriverWait(driver, 120)

        log(" Logging in...")
        driver.get(LOGIN_URL)
        
        usr_field = wait.until(EC.visibility_of_element_located((By.ID, "P9999_USERNAME")))
        driver.execute_script("arguments[0].value = arguments[1];", usr_field, DSL_USER)
        
        pwd_field = driver.find_element(By.ID, "P9999_PASSWORD")
        driver.execute_script("arguments[0].value = arguments[1];", pwd_field, DSL_PASS)

        try: 
            btn = driver.find_element(By.CSS_SELECTOR, "button.t-Button--hot")
            driver.execute_script("arguments[0].click();", btn)
        except: 
            driver.execute_script("apex.submit('LOGIN');")
        wait.until(lambda d: _extract_apex_session_id(d.current_url) is not None)
        wait_for_apex_loading(driver, wait)
        log(" Logged in.")

        log(" Navigating to Report...")
        _open_apex_report_page(
            driver,
            wait,
            (By.LINK_TEXT, "Invoice Wise Sales Details"),
            179,
            "P179_DEP",
            "Invoice Wise Sales Details",
        )

        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing: {dept_name}")

            try:
                _set_apex_select_value(driver, "P179_DEP", dept["value"], dept["name"])
                driver.execute_script("apex.item('P179_STDATE').setValue(arguments[0]);", START_DATE)
                driver.execute_script("apex.item('P179_ENDATE').setValue(arguments[0]);", END_DATE)
                
                try: 
                    refresh_btn = driver.find_element(By.ID, "B33631851733075861")
                    driver.execute_script("arguments[0].click();", refresh_btn)
                except: 
                    driver.execute_script("apex.submit('REFRESH');")
                
                wait_for_apex_loading(driver, wait)
                log(" Data Loaded.")

                initial_count = count_completed_files()
                actions_btn = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".a-IRR-button--actions")))
                driver.execute_script("arguments[0].click();", actions_btn)

                dialog_opened = False
                for attempt in range(3):
                    try:
                        dl_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//button[contains(text(),'Download')]")))
                        try: dl_menu.click()
                        except: driver.execute_script("arguments[0].click();", dl_menu)
                        
                        try:
                            WebDriverWait(driver, 5).until(EC.visibility_of_element_located((By.XPATH, "//div[contains(@class,'ui-dialog')]")))
                            dialog_opened = True
                            break
                        except: pass 
                    except: pass 
                    
                    try: driver.execute_script("arguments[0].click();", actions_btn)
                    except: pass
                    time.sleep(0.5)

                if not dialog_opened:
                    log(f" Dialog failed: {dept_name}")
                    continue

                try:
                    excel_selectors = ["//input[@value='XLSX']", "//label[contains(text(),'Excel')]", "//span[contains(text(),'Excel')]"]
                    for sel in excel_selectors:
                        try:
                            driver.execute_script("arguments[0].click();", driver.find_element(By.XPATH, sel))
                            break
                        except: continue
                except: pass
                
                try:
                    final_btn = driver.find_element(By.XPATH, "//div[contains(@class,'ui-dialog')]//button[contains(text(),'Download')]")
                    driver.execute_script("arguments[0].click();", final_btn)
                except:
                    driver.execute_script("arguments[0].click();", driver.find_element(By.CSS_SELECTOR, "button.js-actionButton.a-Button.a-Button--hot"))

                log(" Waiting for file...")
                
                file_found = False
                for _ in range(300):
                    if count_completed_files() > initial_count:
                        time.sleep(1)
                        try:
                            xlsx_files = glob.glob(os.path.join(DOWNLOAD_DIR, "*.xlsx"))
                            if xlsx_files:
                                latest_file = max(xlsx_files, key=os.path.getctime)
                                new_name = f"{dept['tag']}_Sales_Raw.xlsx"
                                dest = os.path.join(RAW_DATA_DIR, new_name)
                                if os.path.exists(dest): os.remove(dest)
                                shutil.move(latest_file, dest)
                                log(f" Downloaded & Moved: {new_name}")
                                file_found = True
                                break
                        except Exception as move_err:
                            log(f" Warning: Retrying move due to lock/access issue: {move_err}")
                    time.sleep(1)
                
                if not file_found: log(f" Timeout: {dept_name}")

            except Exception as e:
                log(f" Error in {dept_name}: {e}")

        # Go to home page to navigate to Credit Notes Report
        log(" Navigating back to Home page...")
        current_url = driver.current_url
        if "f?p=" in current_url:
            base_part, query_part = current_url.split("f?p=", 1)
            query_subparts = query_part.split(":")
            if len(query_subparts) > 1:
                query_subparts[1] = "1"
            new_query = ":".join(query_subparts)
            home_url = base_part + "f?p=" + new_query
            driver.get(home_url)
        else:
            base_url = current_url.split("?")[0]
            session_part = "?" + current_url.split("?")[1] if "?" in current_url else ""
            if base_url.endswith("/"):
                base_url = base_url[:-1]
            parent_url = "/".join(base_url.split("/")[:-1])
            home_url = parent_url + "/home" + session_part
            driver.get(home_url)
        wait_for_apex_loading(driver, wait)
        
        log(" Navigating to Credit Notes Report...")
        _open_apex_report_page(
            driver,
            wait,
            (By.PARTIAL_LINK_TEXT, "Credit Notes Detail Report - Dealer-Wise"),
            432,
            "P432_DEP",
            "Credit Notes Detail Report - Dealer-Wise",
        )
        
        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing Credit Notes for: {dept_name}")

            try:
                _set_apex_select_value(driver, "P432_DEP", dept["value"], dept["name"])
                driver.execute_script("apex.item('P432_STDATE').setValue(arguments[0]);", START_DATE)
                driver.execute_script("apex.item('P432_ENDATE').setValue(arguments[0]);", END_DATE)
                
                try: 
                    refresh_btn = driver.find_element(By.ID, "B110254407790833785")
                    driver.execute_script("arguments[0].click();", refresh_btn)
                except: 
                    try:
                        refresh_btn = driver.find_element(By.XPATH, "//button[contains(., 'Refresh')]")
                        driver.execute_script("arguments[0].click();", refresh_btn)
                    except:
                        driver.execute_script("apex.submit('REFRESH');")
                
                wait_for_apex_loading(driver, wait)
                log(" Credit Notes Data Loaded.")

                initial_count = count_completed_files()
                actions_btn = wait.until(EC.element_to_be_clickable((By.CSS_SELECTOR, ".a-IRR-button--actions")))
                driver.execute_script("arguments[0].click();", actions_btn)

                dialog_opened = False
                for attempt in range(3):
                    try:
                        dl_menu = wait.until(EC.visibility_of_element_located((By.XPATH, "//button[contains(text(),'Download')]")))
                        try: dl_menu.click()
                        except: driver.execute_script("arguments[0].click();", dl_menu)
                        
                        try:
                            WebDriverWait(driver, 5).until(EC.visibility_of_element_located((By.XPATH, "//div[contains(@class,'ui-dialog')]")))
                            dialog_opened = True
                            break
                        except: pass 
                    except: pass 
                    
                    try: driver.execute_script("arguments[0].click();", actions_btn)
                    except: pass
                    time.sleep(0.5)

                if not dialog_opened:
                    log(f" Dialog failed: {dept_name}")
                    continue

                try:
                    excel_selectors = ["//input[@value='XLSX']", "//label[contains(text(),'Excel')]", "//span[contains(text(),'Excel')]"]
                    for sel in excel_selectors:
                        try:
                            driver.execute_script("arguments[0].click();", driver.find_element(By.XPATH, sel))
                            break
                        except: continue
                except: pass
                
                try:
                    final_btn = driver.find_element(By.XPATH, "//div[contains(@class,'ui-dialog')]//button[contains(text(),'Download')]")
                    driver.execute_script("arguments[0].click();", final_btn)
                except:
                    driver.execute_script("arguments[0].click();", driver.find_element(By.CSS_SELECTOR, "button.js-actionButton.a-Button.a-Button--hot"))

                log(" Waiting for file...")
                
                file_found = False
                for _ in range(300):
                    if count_completed_files() > initial_count:
                        time.sleep(1)
                        try:
                            xlsx_files = glob.glob(os.path.join(DOWNLOAD_DIR, "*.xlsx"))
                            if xlsx_files:
                                latest_file = max(xlsx_files, key=os.path.getctime)
                                new_name = f"{dept['tag']}_Credit_Notes_Raw.xlsx"
                                dest = os.path.join(RAW_DATA_DIR, new_name)
                                if os.path.exists(dest): os.remove(dest)
                                shutil.move(latest_file, dest)
                                log(f" Downloaded & Moved: {new_name}")
                                file_found = True
                                break
                        except Exception as move_err:
                            log(f" Warning: Retrying move due to lock/access issue: {move_err}")
                    time.sleep(1)
                
                if not file_found: log(f" Timeout: {dept_name}")

            except Exception as e:
                log(f" Error in {dept_name}: {e}")

    except Exception as e: 
        log(f"Critical Downloader Error: {e}")
    finally:
        if driver: driver.quit()

# ================= LEVEL 1: SALES PROCESSING =================

def run_sales_processing(input_file, output_file, rules=None, brand_groups=None, preloaded_df=None, raw_sheet_name="DSL Sales Details - Spares"):
    rules = rules or _load_google_report_rules()
    active_groups = brand_groups or rules["brand_groups"]
    multi_brand_groups = set(rules["multi_brand_groups"])
    brand_discount_rates = rules["brand_rates"]
    brand_thresholds = rules["brand_thresholds"]
    cash_discount_rates = tuple(rules["cash_discount_rates"])
    excluded_cus_codes = {str(c).strip().upper() for c in rules["excluded_customers"]}
    excluded_reps = {str(r).strip().upper() for r in rules["excluded_reps"]}
    excluded_cus_reasons = {str(k).strip().upper(): str(v).strip() for k, v in rules.get("excluded_customer_reasons", {}).items()}
    excluded_rep_reasons = {str(k).strip().upper(): str(v).strip() for k, v in rules.get("excluded_rep_reasons", {}).items()}
    if preloaded_df is not None:
        df = preloaded_df.copy()
    else:
        log(f"Loading Sales input '{input_file}'...")
        try:
            wb_probe = openpyxl.load_workbook(input_file, read_only=True)
            raw_sheet_name = next(
                (s for s in ("DSL Sales Details - Spares", "Ekway Sales Details") if s in wb_probe.sheetnames),
                wb_probe.sheetnames[0],
            )
            wb_probe.close()
            df = pd.read_excel(input_file, sheet_name=raw_sheet_name)
        except PermissionError:
            log(f"Error: Permission denied when reading '{input_file}'. Close the file in Excel.")
            return False

    # Normalize DSL vs Ekway column headers
    col_renames = {
        "Cus. code": "Cus.code",
        "Rep.": "Rep",
        "Line Amount Without VAT.": "Lineamntwithoutvat",
        "Line VAT. Amnt.": "Line Vat Amnt",
        "Line Amount With VAT": "Lineamntwithvat",
    }
    raw_columns = list(df.columns)
    df = df.rename(columns={k: v for k, v in col_renames.items() if k in df.columns})
    df["Brand"] = df["Brand"].astype(str).str.strip().str.upper()
    kept_brands = [b for _, blist in active_groups for b in blist]

    # Extract only target brand(s) first so the workbook stays fast and lightweight
    df = df[df["Brand"].isin(kept_brands)].copy()
    
    log("Sorting sales data chronologically...")
    df["Docdate_dt"] = pd.to_datetime(df["Docdate"], errors="coerce")
    df = df.sort_values(by="Docdate_dt", ascending=True, kind="mergesort").reset_index(drop=True)
    
    valid_dates = df["Docdate_dt"].dropna()
    if not valid_dates.empty:
        first_date = valid_dates.iloc[0]
        month_year_str = first_date.strftime("%B %Y").upper()
        log(f"Dynamic report period: {month_year_str}")
    else:
        month_year_str = "OCTOBER 2026"
    
    wb = openpyxl.Workbook()
    src_sheet = wb.active
    src_sheet.title = raw_sheet_name
    src_sheet.views.sheetView[0].showGridLines = True

    default_font = Font(name="Aptos Narrow", size=11)
    bold_font = Font(name="Aptos Narrow", size=11, bold=True)
    title_font = Font(name="Aptos Narrow", size=12, bold=True, underline="single")
    
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    brand_fill = PatternFill(start_color="C1F0C8", end_color="C1F0C8", fill_type="solid")
    yellow_fill_column = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # Write extracted target-brand rows into raw_sheet_name
    export_cols = [col_renames.get(c, c) for c in raw_columns]
    src_sheet.append(raw_columns)
    for col_idx in range(1, len(raw_columns) + 1):
        src_sheet._cells[(1, col_idx)].font = bold_font

    src_headers = [str(c).strip() for c in raw_columns]
    brand_col_idx = (src_headers.index("Brand") + 1) if "Brand" in src_headers else 6
    col_wo_vat_idx = next((src_headers.index(c) + 1 for c in ("Line Amount Without VAT.", "Lineamntwithoutvat") if c in src_headers), 23)
    col_vat_idx = next((src_headers.index(c) + 1 for c in ("Line VAT. Amnt.", "Line Vat Amnt") if c in src_headers), 24)
    col_with_vat_idx = next((src_headers.index(c) + 1 for c in ("Line Amount With VAT", "Lineamntwithvat") if c in src_headers), 22)
    col_disc_idx = (src_headers.index("Discount%") + 1) if "Discount%" in src_headers else 18
    money_col_indices = {col_wo_vat_idx, col_vat_idx, col_with_vat_idx}
    if "Price" in src_headers:
        money_col_indices.add(src_headers.index("Price") + 1)
    if "Unit Cost" in src_headers:
        money_col_indices.add(src_headers.index("Unit Cost") + 1)
    date_col_indices = {src_headers.index(c) + 1 for c in ("Docdate", "Due Date") if c in src_headers}

    for row_tuple in df[export_cols].itertuples(index=False, name=None):
        src_sheet.append(list(row_tuple))
        r_idx = src_sheet.max_row
        for c_idx in range(1, len(raw_columns) + 1):
            cell = src_sheet._cells[(r_idx, c_idx)]
            cell.font = default_font
            if c_idx in money_col_indices:
                cell.number_format = "#,##0.00"
            elif c_idx in date_col_indices:
                cell.number_format = "yyyy-mm-dd"

    log("Caching extracted brand rows in memory...")
    src_rows = list(src_sheet.iter_rows())
            
    copy_sheet = wb.create_sheet("COPY")
    cn_sheet = wb.create_sheet("CN")
    
    copy_sheet.views.sheetView[0].showGridLines = True
    cn_sheet.views.sheetView[0].showGridLines = True
            
    def copy_row_fast(src_row_idx, dest_sheet):
        src_row_cells = src_rows[src_row_idx - 1]
        values = [c.value for c in src_row_cells]
        dest_sheet.append(values)
        dest_row_idx = dest_sheet.max_row
        for col_idx, src_cell in enumerate(src_row_cells, start=1):
            dest_cell = dest_sheet._cells[(dest_row_idx, col_idx)]
            dest_cell.number_format = src_cell.number_format
            dest_cell.font = default_font
            if dest_sheet == copy_sheet and col_idx == brand_col_idx:
                dest_cell.fill = yellow_fill_column

    def make_row_bold(sheet, row_idx):
        for col_idx in range(1, sheet.max_column + 1):
            if (row_idx, col_idx) in sheet._cells:
                sheet._cells[(row_idx, col_idx)].font = bold_font

    log("Filtering Credit Notes into 'CN' sheet...")
    doctypes = df["Doctype"].astype(str).str.strip()
    df_cn = df[doctypes == "CN"]
    copy_row_fast(1, cn_sheet)
    make_row_bold(cn_sheet, 1)
    for df_idx in df_cn.index:
        copy_row_fast(df_idx + 2, cn_sheet)
        
    log("Filtering Invoices into 'COPY' sheet blocks...")
    df_in_filtered = df[doctypes == "IN"].copy()
    # Include both IN and CN rows when computing net ("pure") brand sales totals
    df_all_filtered = df[doctypes.isin(["IN", "CN"])].copy()
    
    group_blocks = []
    for block_idx, (prefix, brand_list) in enumerate(active_groups):
        if len(brand_list) > 1:
            df_blk = df_in_filtered[df_in_filtered["Brand"].isin(brand_list)].sort_values(
                by=["Brand", "Docdate_dt"], ascending=[True, True], kind="mergesort"
            )
        else:
            df_blk = df_in_filtered[df_in_filtered["Brand"].isin(brand_list)]
        df_sales_blk = df_all_filtered[df_all_filtered["Brand"].isin(brand_list)]
        group_blocks.append((df_blk, df_sales_blk, prefix))

        if block_idx > 0:
            copy_sheet.append([])
            copy_sheet.cell(row=copy_sheet._current_row, column=brand_col_idx).fill = yellow_fill_column
        copy_row_fast(1, copy_sheet)
        make_row_bold(copy_sheet, copy_sheet.max_row)
        for df_idx in df_blk.index:
            copy_row_fast(df_idx + 2, copy_sheet)
        
    non_arch_rows = []
        
    def process_brand_report(df_group, df_sales_group, brand_name):
        is_multi_brand = brand_name in multi_brand_groups
        summary_sheet_name = f"{brand_name} SALE"
        
        # Summary (net IN + CN pure sales per customer)
        df_sum = df_sales_group.groupby("Cus.code", as_index=False)["Lineamntwithvat"].sum().sort_values(by="Cus.code", ascending=True)
        summary_sheet = wb.create_sheet(summary_sheet_name)
        summary_sheet.views.sheetView[0].showGridLines = True
        
        summary_sheet.cell(row=3, column=1, value="Row Labels").font = bold_font
        summary_sheet.cell(row=3, column=2, value="Sum of Lineamntwithvat").font = bold_font
        format_with_vat = src_sheet.cell(row=2, column=col_with_vat_idx).number_format or "#,##0.00"
        if format_with_vat == "General":
            format_with_vat = "#,##0.00"
        
        current_row = 4
        for _, row in df_sum.iterrows():
            c1 = summary_sheet.cell(row=current_row, column=1, value=row["Cus.code"])
            c2 = summary_sheet.cell(row=current_row, column=2, value=row["Lineamntwithvat"])
            c1.font = default_font
            c2.font = default_font
            c2.number_format = format_with_vat
            current_row += 1
            
        c1 = summary_sheet.cell(row=current_row, column=1, value="Grand Total")
        c2 = summary_sheet.cell(row=current_row, column=2, value=df_sum["Lineamntwithvat"].sum())
        c1.font = bold_font
        c2.font = bold_font
        c2.number_format = format_with_vat
        c1.fill = yellow_fill
        c2.fill = yellow_fill
        autofit_sheet_columns(summary_sheet)
        
        total_sale_lookup = df_sum.set_index("Cus.code")["Lineamntwithvat"].to_dict()

        # Details
        group_cols = ["Cus.code", "Cus.name", "Discount%", "Docnum", "Rep", "Brand"] if is_multi_brand else ["Cus.code", "Cus.name", "Discount%", "Docnum", "Rep"]
        agg_cols = ["Lineamntwithoutvat", "Line Vat Amnt", "Lineamntwithvat"]
        df_details = df_group.groupby(group_cols, as_index=False)[agg_cols].sum()
        
        kept_data = []
        df_clean_rows = df_sales_group[
            (~df_sales_group["Cus.code"].astype(str).str.strip().str.upper().isin(excluded_cus_codes)) &
            (~df_sales_group["Rep"].astype(str).str.strip().str.upper().isin(excluded_reps))
        ]
        clean_total_sale_lookup = df_clean_rows.groupby("Cus.code")["Lineamntwithvat"].sum().to_dict()
        
        for _, row in df_details.iterrows():
            cus_code = row["Cus.code"]
            rep_code = row["Rep"]
            total_sale = total_sale_lookup.get(cus_code, 0.0)
            clean_total_sale = clean_total_sale_lookup.get(cus_code, 0.0)
            
            brand_val = row["Brand"] if is_multi_brand else brand_name
            effective_brand = brand_val
            brand_min_threshold = _resolve_brand_threshold(
                effective_brand, brand_thresholds
            )
            is_excluded = False
            excl_reason = ""
            sort_key = ""
            
            disc_pct = float(row["Discount%"])
            cus_key = str(cus_code).strip().upper()
            rep_key = str(rep_code).strip().upper()
            invoice_amnt_with_vat = row["Lineamntwithvat"]

            # Exclusion priority: 1) Excluded Customer/SPO from Google Sheet (using sheet Reason),
            # 2) Already Discounted / Negative Discount, 3) Below Threshold (or tier evaluation)
            if cus_key in excluded_cus_codes:
                is_excluded = True
                excl_reason = excluded_cus_reasons.get(cus_key, "Excluded Customer")
                sort_key = "3"
                gross_amnt = invoice_amnt_with_vat
                add_dis_rate = 0.0
                should_gross_up = False
            elif rep_key in excluded_reps:
                is_excluded = True
                excl_reason = excluded_rep_reasons.get(rep_key, "Excluded SPO")
                sort_key = "3"
                gross_amnt = invoice_amnt_with_vat
                add_dis_rate = 0.0
                should_gross_up = False
            else:
                (
                    is_excluded,
                    excl_reason,
                    sort_key,
                    gross_amnt,
                    add_dis_rate,
                    should_gross_up,
                ) = _evaluate_invoice_discount_row(
                    brand_label=effective_brand,
                    disc_pct=disc_pct,
                    clean_total_sale=clean_total_sale,
                    brand_min_threshold=brand_min_threshold,
                    invoice_amnt_with_vat=invoice_amnt_with_vat,
                    rules=rules,
                )
            add_value = gross_amnt * add_dis_rate if not is_excluded else 0.0
            
            row_dict = {
                "Cus.code": cus_code,
                "TOTAL SALE": total_sale,
                "Cus.name": row["Cus.name"],
                "Discount%": row["Discount%"],
                "Docnum": row["Docnum"],
                "Rep": rep_code,
                "INVOICE AMNT W/O VAT": row["Lineamntwithoutvat"],
                "VAT AMNT": row["Line Vat Amnt"],
                "INVOICE AMNT WITH VAT": invoice_amnt_with_vat,
                "GROSS AMNT": gross_amnt,
                "ADD DIS": add_dis_rate,
                "ADD VALUE": add_value,
                "Should_Gross_Up": should_gross_up,
                "Brand_Group": brand_name,
                "BRAND": brand_val,
                "Excl_Reason": excl_reason,
                "Sort_Key": sort_key
            }
                
            if is_excluded:
                row_dict["GROSS AMNT"] = invoice_amnt_with_vat
                row_dict["ADD DIS"] = 0.0
                row_dict["ADD VALUE"] = 0.0
                non_arch_rows.append(row_dict)
            else:
                kept_data.append(row_dict)
                
        brand_sheet = wb.create_sheet(brand_name)
        brand_sheet.views.sheetView[0].showGridLines = True
        
        if brand_name == "3BS":
            title_text = f"DANA | SVL | SVL CLUTCH - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        elif brand_name == "MERITOR":
            title_text = f"MERITOR | MERITOR CLUTCH - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        else:
            title_text = f"{brand_name} - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        brand_sheet.cell(row=1, column=1, value=title_text).font = title_font
        
        accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
        accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
 
        headers = ["Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD DIS", "ADD VALUE"]
        if is_multi_brand:
            headers.append("BRAND")
            
        brand_sheet.append([])
        brand_sheet.append(headers)
        
        header_row_cells = brand_sheet[3]
        for col_idx in range(1, len(headers) + 1):
            c = header_row_cells[col_idx - 1]
            c.font = bold_font
            if col_idx == 11: c.fill = accent1_fill
            elif col_idx == 12: c.fill = accent2_fill
            elif col_idx == 13 and is_multi_brand: c.fill = brand_fill
                
        format_without_vat = src_sheet.cell(row=2, column=col_wo_vat_idx).number_format or "#,##0.00"
        if format_without_vat == "General": format_without_vat = "#,##0.00"
        format_vat = src_sheet.cell(row=2, column=col_vat_idx).number_format or "#,##0.00"
        if format_vat == "General": format_vat = "#,##0.00"
        format_disc = src_sheet.cell(row=2, column=col_disc_idx).number_format or "General"
        
        df_kept = pd.DataFrame(kept_data)
        if not df_kept.empty:
            df_kept = df_kept.sort_values(by=["Cus.name", "Discount%"], ascending=[True, True])
            for _, row in df_kept.iterrows():
                vals = [row["Cus.code"], row["TOTAL SALE"], row["Cus.name"], row["Docnum"], row["Discount%"], row["Rep"], row["INVOICE AMNT W/O VAT"], row["VAT AMNT"], row["INVOICE AMNT WITH VAT"], row["GROSS AMNT"], row["ADD DIS"], row["ADD VALUE"]]
                if is_multi_brand:
                    vals.append(row["BRAND"])
                    
                brand_sheet.append(vals)
                current_row = brand_sheet.max_row
                
                for col_idx in range(1, len(vals) + 1):
                    c = brand_sheet._cells[(current_row, col_idx)]
                    c.font = default_font
                    if col_idx == 10 and row.get("Should_Gross_Up"):
                        disc_pct = float(row["Discount%"])
                        c.value = f"=I{current_row}/{100.0 - disc_pct:g}*100"
                    elif col_idx == 12:
                        c.value = f"=J{current_row}*K{current_row}"
                        
                    if col_idx in [2, 7, 8, 9, 10, 12]:
                        c.number_format = format_with_vat if col_idx not in [7, 8] else (format_without_vat if col_idx == 7 else format_vat)
                    elif col_idx == 5:
                        c.number_format = format_disc
                    elif col_idx == 11:
                        c.number_format = _format_percent_num_fmt(row["ADD DIS"])
                        
                    if col_idx == 11: c.fill = accent1_fill
                    elif col_idx == 12: c.fill = accent2_fill
                    elif col_idx == 13 and is_multi_brand: c.fill = brand_fill
            
        num_cols = 13 if is_multi_brand else 12
        grand_total_vals = [None] * num_cols
        grand_total_vals[0] = "Grand Total"
        grand_total_vals[11] = df_kept["ADD VALUE"].sum() if not df_kept.empty else 0.0
        
        brand_sheet.append(grand_total_vals)
        current_row = brand_sheet.max_row
        for col_idx in range(1, num_cols + 1):
            c = brand_sheet._cells[(current_row, col_idx)]
            c.font = bold_font
            c.fill = yellow_fill
            if col_idx == 12:
                c.number_format = format_with_vat
                
        autofit_sheet_columns(brand_sheet)

    for df_block, df_sales_block, prefix in group_blocks:
        process_brand_report(df_block, df_sales_block, prefix)
        
    # NON ARCH
    log("Generating sheet 'NON ARCH'...")
    non_arch_sheet = wb.create_sheet("NON ARCH")
    non_arch_sheet.views.sheetView[0].showGridLines = True
    non_arch_sheet.cell(row=1, column=1, value=f"NON ARCHIVED ADDITIONAL DISCOUNT REPORT ({month_year_str})").font = title_font
    
    accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    headers = ["Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD DIS", "ADD VALUE", "BRAND", "REASON"]
    non_arch_sheet.append([])
    non_arch_sheet.append(headers)
    
    header_row_cells = non_arch_sheet[3]
    for col_idx, header in enumerate(headers, 1):
        c = header_row_cells[col_idx - 1]
        c.font = bold_font
        if col_idx == 11: c.fill = accent1_fill
        elif col_idx == 12: c.fill = accent2_fill
        elif col_idx == 13: c.fill = brand_fill
        
    format_without_vat = src_sheet.cell(row=2, column=col_wo_vat_idx).number_format or "#,##0.00"
    if format_without_vat == "General": format_without_vat = "#,##0.00"
    format_vat = src_sheet.cell(row=2, column=col_vat_idx).number_format or "#,##0.00"
    if format_vat == "General": format_vat = "#,##0.00"
    format_with_vat = src_sheet.cell(row=2, column=col_with_vat_idx).number_format or "#,##0.00"
    if format_with_vat == "General": format_with_vat = "#,##0.00"
    format_disc = src_sheet.cell(row=2, column=col_disc_idx).number_format or "General"
    
    df_non_arch = pd.DataFrame(non_arch_rows)
    if not df_non_arch.empty:
        df_non_arch = df_non_arch.sort_values(by=["Sort_Key", "Brand_Group", "Cus.name", "Discount%"], ascending=[True, True, True, True])
        for _, row in df_non_arch.iterrows():
            vals = [row["Cus.code"], row["TOTAL SALE"], row["Cus.name"], row["Docnum"], row["Discount%"], row["Rep"], row["INVOICE AMNT W/O VAT"], row["VAT AMNT"], row["INVOICE AMNT WITH VAT"], row["GROSS AMNT"], row["ADD DIS"], row["ADD VALUE"], row["BRAND"], row["Excl_Reason"]]
            non_arch_sheet.append(vals)
            current_row = non_arch_sheet.max_row
            for col_idx in range(1, len(vals) + 1):
                c = non_arch_sheet._cells[(current_row, col_idx)]
                c.font = default_font
                if col_idx in [2, 7, 8, 9, 10, 12]:
                    c.number_format = format_with_vat if col_idx not in [7, 8] else (format_without_vat if col_idx == 7 else format_vat)
                elif col_idx == 5:
                    c.number_format = format_disc
                elif col_idx == 11:
                    c.number_format = _format_percent_num_fmt(vals[10])
                if col_idx == 11: c.fill = accent1_fill
                elif col_idx == 12: c.fill = accent2_fill
                elif col_idx == 13 and vals[12]: c.fill = brand_fill
            
    grand_total_vals = [None] * 14
    grand_total_vals[0] = "Grand Total"
    grand_total_vals[11] = df_non_arch["ADD VALUE"].sum() if not df_non_arch.empty else 0.0
    non_arch_sheet.append(grand_total_vals)
    current_row = non_arch_sheet.max_row
    for col_idx in range(1, 15):
        c = non_arch_sheet._cells[(current_row, col_idx)]
        c.font = bold_font
        c.fill = yellow_fill
        if col_idx == 12:
            c.number_format = format_with_vat
    
    autofit_sheet_columns(non_arch_sheet)

    log("Auto-fitting column widths...")
    autofit_sheet_columns(copy_sheet)
    autofit_sheet_columns(cn_sheet)
    autofit_sheet_columns(src_sheet)
    
    log("Hiding temporary processing worksheets...")
    sheets_to_hide = [raw_sheet_name, "Ekway Sales Details", "COPY", "CN", "NON ARCH"] + [f"{p} SALE" for p, _ in active_groups]
    for sheet_name in sheets_to_hide:
        if sheet_name in wb.sheetnames:
            wb[sheet_name].sheet_state = "hidden"
            
    log(f"Saving Sales processed workbook to '{output_file}'...")
    try:
        wb.save(output_file)
    except PermissionError:
        log(f"Error: Permission denied when saving '{output_file}'. Close the file in Excel.")
        return False
    
    return True

# ================= LEVEL 2: CREDIT NOTES PROCESSING =================

def run_credit_notes_processing(input_file, output_file):
    log(f"Loading Credit Notes input '{input_file}'...")
    try:
        df = pd.read_excel(input_file, sheet_name="DSL Sales Return Details - Spar")
    except PermissionError:
        log(f"Error: Permission denied when reading '{input_file}'.")
        return False
    except Exception as e:
        log(f"Error reading credit notes file: {e}")
        return False

    col_mapping = {col.strip().upper(): col for col in df.columns}
    col_cus_ref = col_mapping.get("CUS. REF. NO.")
    col_ref_inv = col_mapping.get("REFERENCE INVOICE")
    col_line_amt = col_mapping.get("LINE AMT. WITH VAT.")
    
    if not col_cus_ref or not col_ref_inv or not col_line_amt:
        log("Error: Key columns missing in Credit Notes Details.")
        return False

    log("Filtering and sorting DSR / ESR rows...")
    df_esr = df[df[col_cus_ref].astype(str).str.strip().str.upper().str.startswith(("DSR", "ESR"))].copy()
    df_esr_sorted = df_esr.sort_values(by=col_cus_ref, ascending=True, kind="mergesort")
    
    try:
        wb = openpyxl.load_workbook(input_file)
    except PermissionError:
        log(f"Error: Permission denied when loading '{input_file}' with openpyxl.")
        return False
    except Exception as e:
        log(f"Error loading credit notes: {e}")
        return False

    ws = wb["DSL Sales Return Details - Spar"]
    ws.views.sheetView[0].showGridLines = True

    ref_cell = ws.cell(row=2, column=1)
    ref_font_name = ref_cell.font.name if ref_cell and ref_cell.font and ref_cell.font.name else "Helvetica"
    ref_font_size = ref_cell.font.size if ref_cell and ref_cell.font and ref_cell.font.size else 10.0
    
    default_font = Font(name=ref_font_name, size=ref_font_size)
    bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True)
    
    esr_excel_rows = [idx + 2 for idx in df_esr_sorted.index]
    
    ws_rows = list(ws.iter_rows())
    saved_rows_data = []
    max_cols = ws.max_column
    for r in esr_excel_rows:
        row_data = []
        src_row_cells = ws_rows[r - 1]
        for c in range(1, max_cols + 1):
            cell = src_row_cells[c - 1]
            row_data.append({"value": cell.value, "number_format": cell.number_format})
        saved_rows_data.append(row_data)
        
    for i, row_data in enumerate(saved_rows_data, start=2):
        row_cells = ws[i]
        for col_idx, cell_info in enumerate(row_data, start=1):
            cell = row_cells[col_idx - 1]
            cell.value = cell_info["value"]
            cell.number_format = cell_info["number_format"]
            cell.font = default_font
            
    extra_rows_start = len(saved_rows_data) + 2
    if ws.max_row >= extra_rows_start:
        ws.delete_rows(extra_rows_start, ws.max_row - extra_rows_start + 1)
        
    table_name = "dsl_sales_return_details_spar"
    if table_name in ws.tables:
        table = ws.tables[table_name]
        new_range = f"A1:N{len(saved_rows_data) + 1}"
        table.ref = new_range
        if table.autoFilter:
            table.autoFilter.ref = new_range
        log(f"Resized Table: '{table_name}' to '{new_range}'")
    else:
        log(f"Warning: Table '{table_name}' not found.")

    log("Generating Pivot summary sheet 'Sheet1'...")
    if "Sheet1" in wb.sheetnames:
        del wb["Sheet1"]
    sheet1 = wb.create_sheet("Sheet1")
    sheet1.views.sheetView[0].showGridLines = True
    
    df_pivot = df_esr_sorted.dropna(subset=[col_ref_inv])
    df_pivot = df_pivot.groupby(col_ref_inv, as_index=False)[col_line_amt].sum().sort_values(by=col_ref_inv, ascending=True)
    
    sheet1.append([])
    sheet1.append([])
    sheet1.append(["Row Labels", "Sum of LINE AMT. WITH VAT."])
    
    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    header_border = Border(top=Side(style='thin', color='D3D3D3'), bottom=Side(style='medium', color='000000'))
    
    header_row_cells = sheet1[3]
    header_row_cells[0].font = bold_font
    header_row_cells[1].font = bold_font
    header_row_cells[0].fill = header_fill
    header_row_cells[1].fill = header_fill
    header_row_cells[0].border = header_border
    header_row_cells[1].border = header_border
    
    comma_format = '#,##0.00'
    
    for _, row in df_pivot.iterrows():
        ref_val = row[col_ref_inv]
        if isinstance(ref_val, float) and ref_val.is_integer():
            ref_val = int(ref_val)
        sum_val = row[col_line_amt]
        
        sheet1.append([ref_val, sum_val])
        current_row = sheet1.max_row
        sheet1._cells[(current_row, 1)].font = default_font
        sheet1._cells[(current_row, 2)].font = default_font
        sheet1._cells[(current_row, 2)].number_format = comma_format
        
    grand_total_val = df_pivot[col_line_amt].sum()
    sheet1.append(["Grand Total", grand_total_val])
    current_row = sheet1.max_row
    sheet1._cells[(current_row, 1)].font = bold_font
    sheet1._cells[(current_row, 2)].font = bold_font
    sheet1._cells[(current_row, 2)].number_format = comma_format
    
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    sheet1._cells[(current_row, 1)].fill = yellow_fill
    sheet1._cells[(current_row, 2)].fill = yellow_fill
    
    grand_total_border = Border()
    sheet1._cells[(current_row, 1)].border = grand_total_border
    sheet1._cells[(current_row, 2)].border = grand_total_border
    
    autofit_sheet_columns(ws, start_row=1)
    autofit_sheet_columns(sheet1, start_row=3)
    
    log("Setting active cell selection to I10...")
    wb.active = ws
    view = ws.views.sheetView[0]
    if view.selection:
        for sel in view.selection:
            sel.activeCell = 'I10'
            sel.sqref = 'I10'
    else:
        view.selection = [Selection(activeCell='I10', sqref='I10')]

    log(f"Saving Credit Notes processed workbook to '{output_file}'...")
    try:
        wb.save(output_file)
    except PermissionError:
        log(f"Error: Permission denied when saving '{output_file}'.")
        return False
    except Exception as e:
        log(f"Error saving credit notes: {e}")
        return False
        
    return True

# ================= LEVEL 2: RETURNS COMBINATION =================

def run_returns_processing(credit_note_file, sales_file, rules=None, brand_groups=None):
    log("Applying Credit Note Returns to Sales...")
    rules = rules or _load_google_report_rules()
    active_groups = brand_groups or rules["brand_groups"]
    multi_brand_groups = set(rules["multi_brand_groups"])
    cash_discount_rates = tuple(rules["cash_discount_rates"])
    if not os.path.exists(credit_note_file):
        log(f"Error: Credit notes processed file '{credit_note_file}' not found.")
        return False
    if not os.path.exists(sales_file):
        log(f"Error: Sales processed file '{sales_file}' not found.")
        return False

    log("Loading Credit Notes return value summary...")
    try:
        df_cn = pd.read_excel(credit_note_file, sheet_name="Sheet1", skiprows=2)
    except Exception as e:
        log(f"Error reading credit notes pivot: {e}")
        return False

    df_cn = df_cn[df_cn[df_cn.columns[0]] != "Grand Total"].copy()
    df_cn.columns = ['ref_inv', 'value']
    df_cn['ref_inv'] = pd.to_numeric(df_cn['ref_inv'], errors='coerce')
    df_cn['value'] = pd.to_numeric(df_cn['value'], errors='coerce').abs()
    df_cn = df_cn.dropna(subset=['ref_inv'])
    
    cn_lookup = df_cn.set_index('ref_inv')['value'].to_dict()
    log(f"Loaded {len(cn_lookup)} credit note invoice return values.")

    log("Loading Sales processed workbook...")
    try:
        wb = openpyxl.load_workbook(sales_file)
    except PermissionError:
        log(f"Permission denied on '{sales_file}'. Close the file in Excel.")
        return False
    except Exception as e:
        log(f"Error loading Sales workbook: {e}")
        return False

    active_brand_sheets = [p for p, _ in active_groups]
    ref_font_name = "Helvetica"
    ref_font_size = 10.0
    for s_name in active_brand_sheets:
        if s_name in wb.sheetnames:
            ws_ref = wb[s_name]
            ref_cell = ws_ref.cell(row=4, column=1)
            if ref_cell and ref_cell.font and ref_cell.font.name:
                ref_font_name = ref_cell.font.name
                ref_font_size = ref_cell.font.size
                break

    default_font = Font(name=ref_font_name, size=ref_font_size)
    bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True)
    red_font = Font(name=ref_font_name, size=ref_font_size, color="FF0000")
    green_bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True, color="008000")
    brand_fill = PatternFill(start_color="C1F0C8", end_color="C1F0C8", fill_type="solid")
    accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    grand_total_border = Border()
    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    header_border = Border(top=Side(style='thin', color='D3D3D3'), bottom=Side(style='medium', color='000000'))

    full_grn_rows = []

    for sheet_name in active_brand_sheets:
        if sheet_name not in wb.sheetnames:
            log(f"Warning: Sheet '{sheet_name}' not found. Skipping.")
            continue

        log(f"Processing sheet '{sheet_name}'...")
        ws = wb[sheet_name]
        ws.views.sheetView[0].showGridLines = True

        headers = {}
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=3, column=col_idx).value
            if val is not None:
                headers[val.strip()] = col_idx

        col_docnum = headers.get("Docnum")
        col_gross = headers.get("GROSS AMNT")
        col_add_dis = headers.get("ADD DIS")
        col_add_value = headers.get("ADD VALUE")
        col_brand = headers.get("BRAND")

        if not col_docnum or not col_gross:
            log(f"Warning: Key columns missing in sheet '{sheet_name}'. Skipping.")
            continue

        ws_rows = list(ws.iter_rows())
        grand_total_row_idx = None
        for r_idx, row in enumerate(ws_rows):
            if row[0].value == "Grand Total":
                grand_total_row_idx = r_idx + 1
                break

        end_data_row = grand_total_row_idx - 1 if grand_total_row_idx else len(ws_rows)
        kept_rows_data = []

        col_discount = headers.get("Discount%")
        col_inv_vat = headers.get("INVOICE AMNT WITH VAT")

        for r in range(4, end_data_row + 1):
            row_cells = ws_rows[r - 1]
            docnum_val = row_cells[col_docnum - 1].value
            gross_val = row_cells[col_gross - 1].value

            docnum_key = None
            if docnum_val is not None:
                try:
                    docnum_key = int(float(docnum_val))
                except (ValueError, TypeError):
                    docnum_key = docnum_val

            cn_val = cn_lookup.get(docnum_key, None)
            row_dict = {}
            for h_name, h_col in headers.items():
                row_dict[h_name] = row_cells[h_col - 1].value

            if "BRAND" not in row_dict:
                row_dict["BRAND"] = sheet_name

            if cn_val is not None:
                cn_val = abs(cn_val)
                
                # Base returns deduction on INVOICE AMNT WITH VAT directly per request
                try:
                    vat_val = float(row_cells[col_inv_vat - 1].value) if col_inv_vat and row_cells[col_inv_vat - 1].value is not None else 0.0
                except (ValueError, TypeError):
                    vat_val = 0.0

                diff = vat_val - cn_val
                if diff > 0:
                    row_brand = row_dict.get("BRAND") or sheet_name
                    disc_val = (
                        float(row_dict.get("Discount%"))
                        if col_discount and row_dict.get("Discount%") is not None
                        else 0.0
                    )
                    effective_gross_rates = _effective_gross_up_rates(row_brand, rules)
                    orig_gross_val = row_dict.get("GROSS AMNT")
                    should_gross = _is_cash_discount(disc_val, effective_gross_rates) or (
                        isinstance(orig_gross_val, str) and orig_gross_val.startswith("=") and disc_val > 0.0
                    )
                    row_dict["GROSS AMNT"] = (
                        diff / (100.0 - disc_val) * 100.0 if should_gross else diff
                    )
                    row_dict["IS_RETURN"] = True
                    kept_rows_data.append(row_dict)
                else:
                    remaining_cn = cn_val - vat_val
                    row_dict["GROSS AMNT"] = remaining_cn
                    row_dict["ORIG_GROSS"] = vat_val
                    row_dict["ORIG_CN_VAL"] = cn_val
                    row_dict["IS_RETURN"] = True
                    full_grn_rows.append(row_dict)
            else:
                row_dict["IS_RETURN"] = False
                kept_rows_data.append(row_dict)

        if ws.max_row >= 4:
            ws.delete_rows(4, ws.max_row - 4 + 1)

        for row_dict in kept_rows_data:
            is_return = row_dict.get("IS_RETURN", False)
            row_font = red_font if is_return else default_font

            vals = [None] * len(headers)
            for h_name, h_col in headers.items():
                vals[h_col - 1] = row_dict[h_name]

            # Reconstruct the formula for GROSS AMNT of non-return rows using the new current_row index
            current_row = ws.max_row + 1
            if not is_return:
                orig_gross_val = row_dict.get("GROSS AMNT")
                if isinstance(orig_gross_val, str) and orig_gross_val.startswith("="):
                    disc_val = float(row_dict.get("Discount%")) if col_discount and row_dict.get("Discount%") is not None else 0.0
                    effective_gross_rates = _effective_gross_up_rates(row_dict.get("BRAND") or sheet_name, rules)
                    if _is_cash_discount(disc_val, effective_gross_rates):
                        divisor_str = f"{100.0 - disc_val:g}"
                        vals[col_gross - 1] = f"=I{current_row}/{divisor_str}*100"
                    else:
                        vals[col_gross - 1] = f"=I{current_row}"

            ws.append(vals)
            current_row = ws.max_row

            for h_name, h_col in headers.items():
                cell = ws._cells[(current_row, h_col)]
                cell.font = row_font

            if is_return and col_gross:
                ws._cells[(current_row, col_gross)].font = green_bold_font

            col_gross_letter = openpyxl.utils.get_column_letter(col_gross)
            col_dis_letter = openpyxl.utils.get_column_letter(col_add_dis)
            c_add_val = ws._cells[(current_row, col_add_value)]
            c_add_val.value = f"={col_gross_letter}{current_row}*{col_dis_letter}{current_row}"
            c_add_val.font = row_font

            ws._cells[(current_row, col_gross)].number_format = '#,##0.00'
            c_add_val.number_format = '#,##0.00'
            if col_add_dis:
                ws._cells[(current_row, col_add_dis)].number_format = _format_percent_num_fmt(row_dict.get("ADD DIS"))
            for c_idx in [2, 7, 8, 9]:
                if c_idx <= len(headers):
                    ws._cells[(current_row, c_idx)].number_format = '#,##0.00'
            
            if col_add_dis:
                ws._cells[(current_row, col_add_dis)].fill = accent1_fill
            if col_add_value:
                ws._cells[(current_row, col_add_value)].fill = accent2_fill
            if col_brand and sheet_name in multi_brand_groups:
                ws._cells[(current_row, col_brand)].fill = brand_fill

        total_cols = len(headers)
        grand_total_vals = [None] * total_cols
        grand_total_vals[0] = "Grand Total"
        
        ws.append(grand_total_vals)
        current_row = ws.max_row
        for c_idx in range(1, total_cols + 1):
            cell = ws._cells[(current_row, c_idx)]
            cell.font = bold_font
            cell.fill = yellow_fill
            cell.border = grand_total_border

        sum_cols = [col_add_value]
        for c_idx in sum_cols:
            if c_idx <= total_cols:
                col_letter = openpyxl.utils.get_column_letter(c_idx)
                cell = ws._cells[(current_row, c_idx)]
                cell.value = f"=SUM({col_letter}4:{col_letter}{current_row-1})"
                cell.number_format = '#,##0.00'

        autofit_sheet_columns(ws, start_row=3)

    # FULL GRN
    log(f"Generating sheet 'FULL GRN' with {len(full_grn_rows)} fully returned rows...")
    if "FULL GRN" in wb.sheetnames:
        del wb["FULL GRN"]
    ws_grn = wb.create_sheet("FULL GRN")
    ws_grn.views.sheetView[0].showGridLines = True

    title_font = Font(name=ref_font_name, size=12, bold=True, underline="single")
    ws_grn.cell(row=1, column=1, value="FULL RETURNED INVOICES REPORT (FULL GRN)").font = title_font

    grn_headers = ["Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD DIS", "ADD VALUE", "BRAND"]
    ws_grn.append([])
    ws_grn.append(grn_headers)
    
    header_row_cells = ws_grn[3]
    for col_idx, header in enumerate(grn_headers, 1):
        cell = header_row_cells[col_idx - 1]
        cell.font = bold_font
        cell.border = header_border
        if header == "ADD DIS":
            cell.fill = accent1_fill
        elif header == "ADD VALUE":
            cell.fill = accent2_fill
        elif header == "BRAND":
            cell.fill = brand_fill
        else:
            cell.fill = header_fill

    for row_dict in full_grn_rows:
        vals = []
        for h_name in grn_headers:
            vals.append(row_dict.get(h_name, None))
        ws_grn.append(vals)
        current_row = ws_grn.max_row
        
        for col_idx in range(1, len(grn_headers) + 1):
            cell = ws_grn._cells[(current_row, col_idx)]
            cell.font = default_font
            h_name = grn_headers[col_idx - 1]
            if h_name == "ADD VALUE":
                cell.value = f"=J{current_row}*K{current_row}"

            if h_name in ["TOTAL SALE", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD VALUE"]:
                cell.number_format = '#,##0.00'
            elif h_name == "Discount%":
                cell.number_format = '0%'
            elif h_name == "ADD DIS":
                cell.number_format = _format_percent_num_fmt(row_dict.get("ADD DIS"))

            if h_name == "ADD DIS":
                cell.fill = accent1_fill
            elif h_name == "ADD VALUE":
                cell.fill = accent2_fill
            elif h_name == "BRAND":
                cell.fill = brand_fill

    total_cols = len(grn_headers)
    grand_total_vals = [None] * total_cols
    grand_total_vals[0] = "Grand Total"
    ws_grn.append(grand_total_vals)
    current_row = ws_grn.max_row
    for c_idx in range(1, total_cols + 1):
        cell = ws_grn._cells[(current_row, c_idx)]
        cell.font = bold_font
        cell.fill = yellow_fill
        cell.border = grand_total_border

    sum_indices = [12]
    for c_idx in sum_indices:
        col_letter = openpyxl.utils.get_column_letter(c_idx)
        cell = ws_grn._cells[(current_row, c_idx)]
        if current_row > 4:
            cell.value = f"=SUM({col_letter}4:{col_letter}{current_row-1})"
        else:
            cell.value = 0.0
        cell.number_format = '#,##0.00'

    autofit_sheet_columns(ws_grn, start_row=3)

    # Final Main Sheet: keep <BRAND> directly for single-brand workbooks (no duplicate ADD DIS);
    # only build combined 'ADD DIS' when multiple brand tabs are merged into one workbook.
    brand_sheets = active_brand_sheets
    if "ADD DIS" in wb.sheetnames:
        del wb["ADD DIS"]

    if len(brand_sheets) == 1 and brand_sheets[0] in wb.sheetnames:
        ws_main = wb[brand_sheets[0]]
        ws_main.sheet_state = "visible"
        ws_main.sheet_properties.tabColor = "FF0000"
        ws_main.views.sheetView[0].selection = [Selection(activeCell="A1", sqref="A1")]
        target_idx = wb.sheetnames.index(ws_main.title)
        sheets_to_hide = (
            ["DSL Sales Details - Spares", "Ekway Sales Details", "COPY", "CN", "NON ARCH", "FULL GRN"]
            + [f"{p} SALE" for p in brand_sheets]
        )
    else:
        log("Creating combined 'ADD DIS' sheet...")
        first_sale_tab = f"{brand_sheets[0]} SALE" if brand_sheets else "GOGO SALE"
        try:
            first_sale_idx = wb.sheetnames.index(first_sale_tab)
            target_idx = first_sale_idx + 1
        except ValueError:
            target_idx = 4

        ws_main = wb.create_sheet("ADD DIS", index=target_idx)
        ws_main.views.sheetView[0].showGridLines = True
        ws_main.sheet_properties.tabColor = "FF0000"

        def adjust_formula(formula, offset):
            if not isinstance(formula, str) or not formula.startswith("="):
                return formula
            def shift_match(match):
                val = int(match.group(0))
                if 1 <= val <= 10000:
                    return str(val + offset)
                return match.group(0)
            return re.sub(r"(?<=[A-Z])\d+", shift_match, formula)

        target_row = 1
        for sheet_name in brand_sheets:
            if sheet_name not in wb.sheetnames:
                continue
            ws_src = wb[sheet_name]
            source_max_row = ws_src.max_row
            source_max_col = ws_src.max_column
            offset = (target_row + 3) - 4

            for r in range(1, source_max_row + 1):
                for c in range(1, source_max_col + 1):
                    src_cell = ws_src.cell(row=r, column=c)
                    tgt_cell = ws_main.cell(row=target_row, column=c)

                    val = src_cell.value
                    if isinstance(val, str) and val.startswith("="):
                        tgt_cell.value = adjust_formula(val, offset)
                    else:
                        tgt_cell.value = val

                    if src_cell.font: tgt_cell.font = copy.copy(src_cell.font)
                    if src_cell.fill: tgt_cell.fill = copy.copy(src_cell.fill)
                    if src_cell.border: tgt_cell.border = copy.copy(src_cell.border)
                    if src_cell.alignment: tgt_cell.alignment = copy.copy(src_cell.alignment)
                    if src_cell.number_format: tgt_cell.number_format = src_cell.number_format

                if r in ws_src.row_dimensions:
                    h = ws_src.row_dimensions[r].height
                    if h is not None:
                        ws_main.row_dimensions[target_row].height = h
                target_row += 1

            if sheet_name != brand_sheets[-1]:
                for _ in range(3):
                    target_row += 1

        autofit_sheet_columns(ws_main, start_row=3)
        ws_main.sheet_state = "visible"
        sheets_to_hide = (
            ["DSL Sales Details - Spares", "Ekway Sales Details", "COPY", "CN", "NON ARCH", "FULL GRN"]
            + [f"{p} SALE" for p in brand_sheets]
            + list(brand_sheets)
        )

    for s in sheets_to_hide:
        if s in wb.sheetnames:
            wb[s].sheet_state = "hidden"

    wb.active = target_idx
    wb.views = [BookView(activeTab=target_idx)]

    user_filename = None
    log(f"Saving updated Sales workbook to '{sales_file}'...")
    try:
        wb.save(sales_file)
        
        # User-friendly copy
        title_val = ws_main.cell(row=1, column=1).value or ""
        match = re.search(r"\(([^)]+)\)", title_val)
        if match:
            month_year = match.group(1).strip()
            brand_label = " - ".join(brand_sheets) if brand_sheets else "DSL"
            os.makedirs(REPORTS_DIR, exist_ok=True)
            user_filename = os.path.join(REPORTS_DIR, f"{brand_label} - BRAND DISCOUNT REPORT - {month_year}.xlsx")
            try:
                _remove_file_if_exists(user_filename)
            except Exception:
                pass
            shutil.copy(sales_file, user_filename)
            log(f"Created user-friendly copy: '{user_filename}'")
            
    except PermissionError:
        log(f"Error: Permission denied when saving '{sales_file}'. Close Excel and run again.")
        return None
    except Exception as e:
        log(f"Error saving Sales workbook: {e}")
        return None

    return user_filename

# ================= WORKSPACE CLEANUP =================

def run_workspace_cleanup():
    log("Cleaning temporary folders and raw files...")
    for d in [DOWNLOAD_DIR, RAW_DATA_DIR, WORK_DIR]:
        if os.path.exists(d):
            try:
                shutil.rmtree(d)
            except Exception as e:
                log(f"Warning: Could not remove directory {d}: {e}")

    for filename in [
        "DSL Sales Details.xlsx",
        "DSL Credit Notes Details.xlsx",
        "Ekway Sales Details.xlsx",
        "Ekway Credit Notes Details.xlsx",
    ]:
        filepath = os.path.join(BASE_DIR, filename)
        if os.path.exists(filepath):
            try:
                _remove_file_if_exists(filepath)
                log(f"Cleaned temporary raw file: {filename}")
            except Exception as e:
                log(f"Warning: Could not remove temporary raw file {filepath}: {e}")

# ================= EMAIL UTILITIES =================

def _normalize_excel_paths(excel_paths):
    """Accept a single Excel report path or an iterable of paths and return a list of strings."""
    if isinstance(excel_paths, (list, tuple, set)):
        return [str(p) for p in excel_paths if p]
    return [str(excel_paths)] if excel_paths else []


def aggregate_brand_deductions(excel_paths, rules=None):
    paths = _normalize_excel_paths(excel_paths)
    if not paths:
        raise FileNotFoundError("No Excel report paths provided for aggregation.")

    rules = rules or _load_google_report_rules()
    brand_order = [p for p, _ in rules["brand_groups"]]
    raw_totals = {}

    for excel_path in paths:
        if not os.path.exists(excel_path):
            raise FileNotFoundError(f"Excel report not found at: {excel_path}")

        print(f"[{sys.argv[0]}] Loading Excel report data from: {excel_path}")
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        wb_formulas = openpyxl.load_workbook(excel_path, data_only=False)
        try:
            for s_name in brand_order:
                if s_name not in wb.sheetnames:
                    continue

                ws = wb[s_name]
                ws_f = wb_formulas[s_name]
                headers = {}
                for col_idx in range(1, ws.max_column + 1):
                    val = ws.cell(row=3, column=col_idx).value
                    if val is not None:
                        headers[str(val).strip()] = col_idx

                col_docnum  = headers.get("Docnum")
                col_disc    = headers.get("Discount%")
                col_inv_vat = headers.get("INVOICE AMNT WITH VAT")
                col_add_dis = headers.get("ADD DIS")
                col_gross   = headers.get("GROSS AMNT")
                col_add_val = headers.get("ADD VALUE")
                col_brand   = headers.get("BRAND")

                if not col_add_val or not col_inv_vat or not col_gross or not col_add_dis:
                    print(f"Warning: Missing required columns in sheet {s_name}.")
                    continue

                brand_sum = 0.0
                for r in range(4, ws.max_row + 1):
                    docnum_val = ws.cell(row=r, column=col_docnum).value if col_docnum else None
                    if docnum_val == "Grand Total" or docnum_val is None:
                        continue

                    inv_amt   = ws.cell(row=r, column=col_inv_vat).value
                    add_dis   = ws.cell(row=r, column=col_add_dis).value
                    gross_val = ws.cell(row=r, column=col_gross).value
                    add_val   = ws.cell(row=r, column=col_add_val).value

                    if inv_amt is None:
                        continue

                    if isinstance(add_val, (int, float)):
                        brand_sum += float(add_val)
                        continue

                    try:
                        inv_amt_val = float(inv_amt)
                    except Exception:
                        continue

                    if add_dis is None:
                        raise ValueError(
                            f"Missing ADD DIS value on sheet '{s_name}' row {r} in '{excel_path}' (no fallback allowed)."
                        )
                    add_dis_val = float(add_dis)
                    if isinstance(gross_val, (int, float)):
                        gross_amt = float(gross_val)
                    else:
                        gross_formula = ws_f.cell(row=r, column=col_gross).value
                        fml_match = (
                            re.match(
                                r"^=\s*[A-Za-z]+\d+\s*/\s*([0-9]+(?:\.[0-9]+)?)\s*\*\s*100(?:\.0+)?\s*$",
                                gross_formula.strip(),
                            )
                            if isinstance(gross_formula, str)
                            else None
                        )
                        if fml_match:
                            gross_amt = inv_amt_val / float(fml_match.group(1)) * 100.0
                        else:
                            row_brand = (ws.cell(row=r, column=col_brand).value if col_brand else s_name) or s_name
                            disc_raw = ws.cell(row=r, column=col_disc).value if col_disc else 0.0
                            disc_pct = float(disc_raw) if isinstance(disc_raw, (int, float)) else 0.0
                            effective_rates = _effective_gross_up_rates(row_brand, rules)
                            if disc_pct > 0.0 and _is_cash_discount(disc_pct, effective_rates):
                                gross_amt = inv_amt_val / (100.0 - disc_pct) * 100.0
                            else:
                                gross_amt = inv_amt_val
                    brand_sum += gross_amt * add_dis_val

                raw_totals[s_name] = raw_totals.get(s_name, 0.0) + brand_sum
                print(f"  -> Brand '{s_name}' aggregated additional discount total: LKR {brand_sum:,.2f}")
        finally:
            wb.close()
            wb_formulas.close()

    return {b: raw_totals[b] for b in brand_order if b in raw_totals}


def _get_logo_width(logo_path, target_height=72, default_width=72):
    """Calculate scaled logo width preserving aspect ratio for target_height."""
    if not os.path.exists(logo_path):
        return default_width
    try:
        from PIL import Image
        with Image.open(logo_path) as img:
            orig_w, orig_h = img.size
            if orig_h > 0:
                return int((target_height / orig_h) * orig_w)
    except Exception:
        try:
            with open(logo_path, "rb") as f:
                header = f.read(24)
            if header[:8] == b"\x89PNG\r\n\x1a\n":
                orig_w, orig_h = struct.unpack(">II", header[16:24])
                if orig_h > 0:
                    return int((target_height / orig_h) * orig_w)
        except Exception:
            pass
    return default_width


def compose_html_body(brand_data, month_year, excel_paths, rules=None):
    """Generate light/dark safe, mobile-friendly HTML email with DSL logo and DSL blue (#055EA7) theme."""
    rules       = rules or _load_google_report_rules()
    paths       = _normalize_excel_paths(excel_paths)
    grand_total = sum(brand_data.values())
    logo_width  = _get_logo_width(COMPANY_LOGO_PATH)
    has_logo    = os.path.exists(COMPANY_LOGO_PATH)
    attachment_note = (
        f"Workbooks attached ({len(paths)} files)." if len(paths) > 1 else "Workbook attached."
    )

    CSS = """
        <style>
            *,*::before,*::after{box-sizing:border-box;margin:0;padding:0;}
            body{font-family:'DM Sans','Segoe UI',sans-serif;background:#f1f5f9;padding:24px 12px;color:#334155;}
            .email-wrapper{max-width:760px;margin:0 auto;background:#f1f5f9;}
            .card{background:#fff;border-radius:8px;overflow:hidden;border:1px solid #e2e8f0;box-shadow:0 1px 4px rgba(0,0,0,.05);}
            .header{background:#fff;padding:24px 28px 18px;border-bottom:1px solid #f1f5f9;}
            .header-eyebrow{font-size:11px;font-weight:700;letter-spacing:1px;text-transform:uppercase;color:#055EA7;margin-bottom:6px;}
            .header h1{font-size:21px;font-weight:700;color:#0f172a;margin-bottom:10px;letter-spacing:-.3px;line-height:1.25;}
            .badge-date{display:inline-block;padding:4px 11px;border-radius:4px;font-size:12px;font-weight:600;color:#334155;background-color:#f8fafc;border:1px solid #e2e8f0;margin-top:2px;}
            .logo-img{display:block;max-width:100%;height:auto;border:1px solid #e2e8f0;margin:0 auto;border-radius:8px;}
            .accent-bar{height:3px;width:100%;background-color:#055EA7;font-size:0;line-height:0;}
            .content{padding:22px 28px;}
            .greeting-box{width:100%;background-color:#f8fafc;border-collapse:separate;border-spacing:0;border:1px solid #e2e8f0;border-left:3px solid #055EA7;border-radius:0 6px 6px 0;margin-bottom:20px;}
            .greeting-td{padding:14px 16px;text-align:left;vertical-align:top;}
            .greeting-text-name{font-size:14px;font-weight:600;color:#0f172a;margin-bottom:4px;}
            .greeting-text-msg{font-size:13px;color:#475569;line-height:1.5;word-wrap:break-word;overflow-wrap:break-word;}
            .section-label{margin-bottom:12px;}
            .section-label-spaced{margin-top:20px;margin-bottom:12px;}
            .section-dot{display:inline-block;width:7px;height:7px;border-radius:50%;background-color:#055EA7;vertical-align:middle;margin-right:8px;}
            .section-title{font-size:12px;font-weight:700;color:#0f172a;text-transform:uppercase;letter-spacing:.5px;vertical-align:middle;}
            .table-wrap{border-radius:6px;overflow:hidden;border:1px solid #e2e8f0;}
            table.summary-table{width:100%;border-collapse:collapse;font-size:13px;}
            table.summary-table thead tr{background-color:#055EA7;}
            table.summary-table th{background-color:#055EA7;padding:11px 12px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:#ffffff;border-bottom:none;text-align:left;}
            table.summary-table tr.row-odd td{background-color:#ffffff;}
            table.summary-table tr.row-even td{background-color:#f8fafc;}
            table.summary-table td{padding:12px 12px;color:#334155;border-bottom:1px solid #f1f5f9;vertical-align:middle;font-size:13px;}
            .sn-cell{color:#94a3b8;white-space:nowrap;font-variant-numeric:tabular-nums;}
            .name-cell{font-weight:600;color:#1e293b;}
            .amount-cell{text-align:right;font-weight:600;color:#0f172a;white-space:nowrap;font-variant-numeric:tabular-nums;}
            .subtotal-row td{background-color:#f8fafc !important;border-top:1px solid #cbd5e1 !important;border-bottom:none !important;padding:11px 12px;font-weight:700;}
            .subtotal-label{color:#334155;text-transform:uppercase;letter-spacing:.5px;font-size:11.5px;}
            .subtotal-amount{text-align:right;color:#055EA7;font-size:13px;white-space:nowrap;font-variant-numeric:tabular-nums;}
            .grand-total-wrap{margin-top:18px;border-radius:6px;overflow:hidden;border:1px solid #bfdbfe;}
            .grand-total-row td{background-color:#eff6ff !important;border-top:2px solid #055EA7 !important;border-bottom:none !important;padding:13px 12px;font-weight:700;}
            .grand-total-label{color:#0f172a;text-transform:uppercase;letter-spacing:.5px;font-size:12.5px;}
            .grand-total-amount{text-align:right;color:#055EA7;font-size:14px;white-space:nowrap;font-variant-numeric:tabular-nums;}
            .bottom-strip{padding:14px 28px;background-color:#fff;text-align:center;font-size:11px;color:#64748b;border-top:1px solid #f1f5f9;line-height:1.5;}
            .bottom-credit{color:#334155;font-weight:700;}
            .bottom-credit span{color:#055EA7;}

            /* Outlook Dark Mode ([data-ogsb] / [data-ogsc]) Overrides */
            [data-ogsb] .email-wrapper, [data-ogsc] .email-wrapper { background-color: #000000 !important; }
            [data-ogsb] .card, [data-ogsc] .card { background-color: #121212 !important; border-color: #262626 !important; }
            [data-ogsb] .header, [data-ogsc] .header { background-color: #121212 !important; border-bottom-color: #262626 !important; }
            [data-ogsc] .header h1 { color: #ffffff !important; }
            [data-ogsc] .header-eyebrow { color: #60a5fa !important; }
            [data-ogsb] .badge-date, [data-ogsc] .badge-date, .badge-date[data-ogsb], .badge-date[data-ogsc] { background-color: #1a1a1a !important; color: #f3f4f6 !important; border-color: #2e2e2e !important; }
            [data-ogsb] .logo-img, .logo-img[data-ogsb] { border-color: #262626 !important; }
            [data-ogsb] .greeting-box, [data-ogsc] .greeting-box, .greeting-box[data-ogsb] { background-color: #161616 !important; border-color: #262626 !important; border-left: 3px solid #055EA7 !important; }
            [data-ogsc] .greeting-text-name { color: #ffffff !important; }
            [data-ogsc] .greeting-text-msg { color: #d1d5db !important; }
            [data-ogsc] .section-title { color: #ffffff !important; }
            [data-ogsb] .table-wrap, [data-ogsc] .table-wrap { border-color: #262626 !important; }
            [data-ogsb] table.summary-table thead tr, [data-ogsb] table.summary-table th, table.summary-table th[data-ogsb] { background-color: #044a85 !important; color: #ffffff !important; border-bottom: none !important; }
            [data-ogsb] table.summary-table tr.row-odd td, [data-ogsc] table.summary-table tr.row-odd td, tr.row-odd td[data-ogsb] { background-color: #121212 !important; border-bottom-color: #242424 !important; }
            [data-ogsb] table.summary-table tr.row-even td, [data-ogsc] table.summary-table tr.row-even td, tr.row-even td[data-ogsb] { background-color: #181818 !important; border-bottom-color: #242424 !important; }
            [data-ogsc] .name-cell, [data-ogsc] .amount-cell { color: #ffffff !important; }
            [data-ogsc] .sn-cell { color: #9ca3af !important; }
            [data-ogsb] .subtotal-row td, [data-ogsc] .subtotal-row td, .subtotal-row td[data-ogsb] { background-color: #161b22 !important; border-top: 1px solid #2e3744 !important; border-bottom: none !important; }
            [data-ogsc] .subtotal-label { color: #d1d5db !important; }
            [data-ogsc] .subtotal-amount { color: #60a5fa !important; }
            [data-ogsb] .grand-total-wrap, [data-ogsc] .grand-total-wrap { border-color: #1e3a5f !important; }
            [data-ogsb] .grand-total-row td, [data-ogsc] .grand-total-row td, .grand-total-row td[data-ogsb] { background-color: #0a1d33 !important; border-top: 2px solid #055EA7 !important; border-bottom: none !important; }
            [data-ogsc] .grand-total-label { color: #ffffff !important; }
            [data-ogsc] .grand-total-amount { color: #60a5fa !important; }
            [data-ogsb] .bottom-strip, [data-ogsc] .bottom-strip { background-color: #121212 !important; color: #9ca3af !important; border-top-color: #262626 !important; }
            [data-ogsc] .bottom-credit { color: #e5e7eb !important; }
            [data-ogsc] .bottom-credit span { color: #60a5fa !important; }

            /* Standard Dark Mode Adjustments */
            @media (prefers-color-scheme: dark) {
                body { background-color: #000000 !important; color: #ffffff !important; }
                .email-wrapper { background-color: #000000 !important; }
                .card { background-color: #121212 !important; border: 1px solid #262626 !important; }
                .header { background-color: #121212 !important; border-bottom: 1px solid #262626 !important; }
                .header h1 { color: #ffffff !important; }
                .header-eyebrow { color: #60a5fa !important; }
                .badge-date { background-color: #1a1a1a !important; color: #f3f4f6 !important; border: 1px solid #2e2e2e !important; }
                .logo-img { border: 1px solid #262626 !important; }
                .greeting-box { background-color: #161616 !important; border: 1px solid #262626 !important; border-left: 3px solid #055EA7 !important; }
                .greeting-text-name { color: #ffffff !important; }
                .greeting-text-msg { color: #d1d5db !important; }
                .section-title { color: #ffffff !important; }
                .table-wrap { border: 1px solid #262626 !important; }
                table.summary-table thead tr, table.summary-table th { background-color: #044a85 !important; color: #ffffff !important; border-bottom: none !important; }
                table.summary-table tr.row-odd td { background-color: #121212 !important; color: #e5e7eb !important; border-bottom: 1px solid #242424 !important; }
                table.summary-table tr.row-even td { background-color: #181818 !important; color: #e5e7eb !important; border-bottom: 1px solid #242424 !important; }
                .name-cell, .amount-cell { color: #ffffff !important; }
                .sn-cell { color: #9ca3af !important; }
                .subtotal-row td { background-color: #161b22 !important; border-top: 1px solid #2e3744 !important; border-bottom: none !important; }
                .subtotal-label { color: #d1d5db !important; }
                .subtotal-amount { color: #60a5fa !important; }
                .grand-total-wrap { border: 1px solid #1e3a5f !important; }
                .grand-total-row td { background-color: #0a1d33 !important; border-top: 2px solid #055EA7 !important; border-bottom: none !important; }
                .grand-total-label { color: #ffffff !important; }
                .grand-total-amount { color: #60a5fa !important; }
                .bottom-strip { background-color: #121212 !important; color: #9ca3af !important; border-top: 1px solid #262626 !important; }
                .bottom-credit { color: #e5e7eb !important; }
                .bottom-credit span { color: #60a5fa !important; }
            }

            /* Mobile Responsive Styles */
            @media only screen and (max-width: 600px) {
                body { padding: 8px 6px !important; }
                .email-wrapper { width: 100% !important; max-width: 100% !important; }
                .card { border-radius: 6px !important; }
                .header { padding: 18px 16px 14px !important; }
                .header h1 { font-size: 17px !important; }
                .logo-img { width: 58px !important; height: auto !important; }
                .content { padding: 16px 14px !important; }
                .greeting-box { margin-bottom: 18px !important; }
                .greeting-td { padding: 12px 14px !important; }
                table.summary-table th, table.summary-table td { padding: 10px 8px !important; font-size: 11.5px !important; }
                .grand-total-row td { padding: 11px 8px !important; }
                .grand-total-label { font-size: 11.5px !important; }
                .grand-total-amount { font-size: 12.5px !important; }
                .bottom-strip { padding: 12px 14px !important; }
            }
        </style>"""

    brand_display_names = {}
    multi_groups = set(rules.get("multi_brand_groups", ()))
    for grp_name, raw_brands in rules.get("brand_groups", ()):
        if grp_name in multi_groups:
            brand_display_names[grp_name] = " | ".join(raw_brands)

    rows_html = ""
    for idx, (brand, val) in enumerate(brand_data.items(), start=1):
        display_brand = brand_display_names.get(brand, brand)
        row_class = "row-even" if idx % 2 == 0 else "row-odd"
        rows_html += f"""
                    <tr class="{row_class}">
                        <td class="sn-cell">{idx:02d}</td>
                        <td class="name-cell">{display_brand}</td>
                        <td class="amount-cell">{val:,.2f}</td>
                    </tr>"""

    logo_td_html = ""
    if has_logo:
        logo_td_html = f"""
                <td style="vertical-align: middle; text-align: right; width: {logo_width + 8}px;">
                    <img src="cid:logo_img" alt="DSL Logo" class="logo-img" width="{logo_width}" style="display:block; max-width:100%; height:auto; margin:0 auto; border-radius:8px;">
                </td>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width,initial-scale=1.0">
    <meta name="color-scheme" content="light dark">
    <meta name="supported-color-schemes" content="light dark">
    <title>DSL BRANDWISE DISCOUNT REPORT &mdash; {month_year}</title>
    <link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">
    {CSS}
</head>
<body style="margin: 0; padding: 0;">
<!--[if mso | IE]>
<table align="center" border="0" cellpadding="0" cellspacing="0" width="760" style="width:760px;">
  <tr>
    <td style="line-height:0px;font-size:0px;mso-line-height-rule:exactly;">
<![endif]-->
<div class="email-wrapper" style="max-width: 760px; margin: 0 auto;">
<div class="card">
    <div class="header">
        <table width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
                <td style="vertical-align: middle; padding-right: 12px;">
                    <div class="header-eyebrow">Auto Parts Division</div>
                    <h1>DSL BRANDWISE DISCOUNT REPORT</h1>
                    <span class="badge-date">
                        &#128197; {month_year}
                    </span>
                </td>{logo_td_html}
            </tr>
        </table>
    </div>
    <div class="accent-bar">&nbsp;</div>
    <div class="content">
        <table class="greeting-box" width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
                <td class="greeting-td">
                    <div class="greeting-text-name">Dear Team,</div>
                    <div class="greeting-text-msg">Please find below the brand-wise summary for <strong>{month_year}</strong>. {attachment_note}</div>
                </td>
            </tr>
        </table>

        <p class="section-label"><span class="section-dot"></span><span class="section-title">BRANDWISE SUMMARY</span></p>

        <div class="table-wrap">
            <table class="summary-table" width="100%" cellpadding="0" cellspacing="0" border="0">
                <thead>
                    <tr>
                        <th width="9%" style="width:9%;">#</th>
                        <th width="51%" style="width:51%;">Brand</th>
                        <th width="40%" style="width:40%; text-align:right;">Discount Value</th>
                    </tr>
                </thead>
                <tbody>{rows_html}
                    <tr class="grand-total-row">
                        <td colspan="2" class="grand-total-label">GRAND TOTAL</td>
                        <td class="grand-total-amount">{grand_total:,.2f}</td>
                    </tr>
                </tbody>
            </table>
        </div>
    </div>
    <div class="bottom-strip">
        <div>This is an automated email. Please do not reply directly to this message.</div>
        <div style="margin-top:4px;"><span class="bottom-credit">Developed by <span>ASHEN</span></span></div>
    </div>
</div>
</div>
<!--[if mso | IE]>
    </td>
  </tr>
</table>
<![endif]-->
</body>
</html>"""
    return html


def _split_unique_emails(*raw_values, exclude=None):
    """Parse comma/semicolon-separated addresses while preserving order and uniqueness."""
    excluded = {addr.lower() for addr in (exclude or ())}
    seen = set()
    addresses = []
    for raw in raw_values:
        if not raw:
            continue
        for addr in re.split(r"[,;]+", raw):
            addr = addr.strip()
            key = addr.lower()
            if addr and key not in seen and key not in excluded:
                seen.add(key)
                addresses.append(addr)
    return addresses


def _get_email_recipients():
    """Return (to_recipients, cc_recipients) lists preserving order and uniqueness."""
    to_recipients = _split_unique_emails(
        SALES_MANAGER_EMAIL, FINANCE_MANAGER_EMAIL, FINANCE_DIRECTOR_EMAIL
    )
    cc_recipients = _split_unique_emails(
        COORDINATOR_EMAIL, CREDIT_CONTROL_EMAIL, exclude=to_recipients
    )
    if not to_recipients and cc_recipients:
        to_recipients, cc_recipients = cc_recipients, []
    return to_recipients, cc_recipients


def send_via_outlook(excel_paths, brand_data, month_year, rules=None):
    _require_env_vars("COORDINATOR_EMAIL", "SALES_MANAGER_EMAIL")
    paths = _normalize_excel_paths(excel_paths)
    to_recipients, cc_recipients = _get_email_recipients()
    import win32com.client
    print(f"[{sys.argv[0]}] Connecting to Outlook Application COM interface...")
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = "; ".join(to_recipients)
    if cc_recipients:
        mail.CC = "; ".join(cc_recipients)
    mail.Subject = f"DSL - BRANDWISE DISCOUNT REPORT - {month_year.upper()}"
    mail.HTMLBody = compose_html_body(brand_data, month_year, paths, rules=rules)
    if os.path.exists(COMPANY_LOGO_PATH):
        logo_att = mail.Attachments.Add(os.path.abspath(COMPANY_LOGO_PATH))
        try:
            logo_att.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", "logo_img"
            )
        except Exception:
            pass
    for excel_path in paths:
        mail.Attachments.Add(os.path.abspath(excel_path))
    print(f"[{sys.argv[0]}] Dispatching email via Outlook desktop client ({len(paths)} attachment(s))...")
    mail.Send()
    print("SUCCESS: Email sent via Outlook client.")


def send_via_smtp(excel_paths, brand_data, month_year, rules=None):
    _require_env_vars("COORDINATOR_EMAIL", "SALES_MANAGER_EMAIL", "SMTP_USER", "SMTP_PASSWORD")
    paths = _normalize_excel_paths(excel_paths)
    to_recipients, cc_recipients = _get_email_recipients()
    all_recipients = to_recipients + cc_recipients
    print(f"[{sys.argv[0]}] Connecting to SMTP Server: {SMTP_SERVER}:{SMTP_PORT}...")
    msg = MIMEMultipart("related")
    msg["Subject"] = f"DSL - BRANDWISE DISCOUNT REPORT - {month_year.upper()}"
    msg["From"]    = SMTP_USER
    msg["To"]      = ", ".join(to_recipients)
    if cc_recipients:
        msg["Cc"]  = ", ".join(cc_recipients)

    msg_alt = MIMEMultipart("alternative")
    msg.attach(msg_alt)
    msg_alt.attach(MIMEText(compose_html_body(brand_data, month_year, paths, rules=rules), "html"))

    if os.path.exists(COMPANY_LOGO_PATH):
        logo_ext = os.path.splitext(COMPANY_LOGO_PATH)[1].lstrip(".").lower()
        logo_subtype = "jpeg" if logo_ext in ("jpg", "jpeg") else (logo_ext or "png")
        with open(COMPANY_LOGO_PATH, "rb") as img_f:
            logo_part = MIMEImage(img_f.read(), _subtype=logo_subtype)
        logo_part.add_header("Content-ID", "<logo_img>")
        logo_part.add_header("Content-Disposition", "inline", filename=os.path.basename(COMPANY_LOGO_PATH))
        msg.attach(logo_part)

    for excel_path in paths:
        part = MIMEBase("application", "octet-stream")
        with open(excel_path, "rb") as f:
            part.set_payload(f.read())
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(excel_path)}"')
        msg.attach(part)

    if SMTP_PORT == 465:
        server = smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT, timeout=60, context=ssl.create_default_context())
    else:
        server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=60)
        server.starttls(context=ssl.create_default_context())
    server.login(SMTP_USER, SMTP_PASSWORD)
    server.sendmail(SMTP_USER, all_recipients, msg.as_bytes())
    server.quit()
    print(f"SUCCESS: Email sent via SMTP ({len(paths)} attachment(s)).")


def send_email_report(excel_paths, rules=None):
    paths = [p for p in _normalize_excel_paths(excel_paths) if os.path.exists(p) and os.path.getsize(p) > 0]
    if not paths:
        raise FileNotFoundError("No valid Excel reports available to email.")

    filename   = os.path.basename(paths[0])
    match      = re.search(r"REPORT - ([^.]+)", filename)
    month_year = match.group(1).strip() if match else "Selected Month"

    try:
        rules = rules or _load_google_report_rules()
        brand_data = aggregate_brand_deductions(paths, rules=rules)

        if EMAIL_METHOD.lower() == "outlook":
            try:
                send_via_outlook(paths, brand_data, month_year, rules=rules)
                dispatch_desc = f"Sent via Outlook ({len(paths)} attachment(s))"
            except Exception as outlook_err:
                print(f"Warning: Outlook dispatch failed ({outlook_err}). Falling back to SMTP...")
                send_via_smtp(paths, brand_data, month_year, rules=rules)
                dispatch_desc = f"Sent via SMTP fallback ({len(paths)} attachment(s))"
        else:
            send_via_smtp(paths, brand_data, month_year, rules=rules)
            dispatch_desc = f"Sent via SMTP ({len(paths)} attachment(s))"

        return month_year, brand_data, dispatch_desc

    except Exception as e:
        print(f"Error executing email pipeline: {e}")
        raise

# ================= TELEGRAM ALERT UTILITIES =================

def _format_duration(seconds):
    total_sec = max(0, int(round(seconds)))
    mins, secs = divmod(total_sec, 60)
    if mins >= 60:
        hrs, mins = divmod(mins, 60)
        return f"{hrs}h {mins}m {secs}s"
    if mins > 0:
        return f"{mins}m {secs}s"
    return f"{seconds:.1f}s"


def _get_github_run_url():
    server = (os.environ.get("GITHUB_SERVER_URL") or "").strip()
    repo = (os.environ.get("GITHUB_REPOSITORY") or "").strip()
    run_id = (os.environ.get("GITHUB_RUN_ID") or "").strip()
    if server and repo and run_id:
        return f"{server}/{repo}/actions/runs/{run_id}"
    return None


def _mark_github_telegram_sent():
    github_env = (os.environ.get("GITHUB_ENV") or "").strip()
    if not github_env:
        return
    try:
        with open(github_env, "a", encoding="utf-8") as env_f:
            env_f.write("TELEGRAM_ALERT_SENT=true\n")
    except Exception:
        pass


def send_telegram_alert(message_html, token=None, chat_id=None):
    """Send an HTML-formatted Telegram Bot alert to one or more comma-separated chat IDs."""
    eff_token = (token if token is not None else TELEGRAM_BOT_TOKEN).strip()
    eff_chat_raw = (chat_id if chat_id is not None else TELEGRAM_CHAT_ID).strip()
    if not eff_token or not eff_chat_raw:
        log("Telegram alert skipped (TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID not configured).")
        return False

    chat_ids = [c.strip() for c in re.split(r"[,;\s]+", eff_chat_raw) if c.strip()]
    if not chat_ids:
        log("Telegram alert skipped (no valid chat ID found in TELEGRAM_CHAT_ID).")
        return False

    url = f"https://api.telegram.org/bot{eff_token}/sendMessage"
    trimmed_msg = message_html if len(message_html) <= 4000 else (message_html[:3980] + "\n... (truncated)")
    any_sent = False

    for cid in chat_ids:
        try:
            resp = requests.post(
                url,
                json={
                    "chat_id": cid,
                    "text": trimmed_msg,
                    "parse_mode": "HTML",
                    "disable_web_page_preview": True,
                },
                timeout=15,
            )
            if resp.status_code == 200 and resp.json().get("ok"):
                any_sent = True
                log(f"Telegram alert sent to chat_id={cid}.")
            else:
                log(f"Warning: Telegram API error for chat_id={cid} (HTTP {resp.status_code}): {resp.text[:300]}")
        except Exception as tg_err:
            log(f"Warning: Failed to send Telegram alert to chat_id={cid}: {tg_err}")

    if any_sent:
        _mark_github_telegram_sent()
    return any_sent


def _build_telegram_success_message(
    month_year,
    brand_data,
    dtw_records_total,
    dtw_wo_vat_total,
    report_count,
    elapsed_sec,
    email_status,
    rules=None,
):
    brand_display_names = {}
    if rules:
        multi_groups = set(rules.get("multi_brand_groups", ()))
        for grp_name, raw_brands in rules.get("brand_groups", ()):
            if grp_name in multi_groups:
                brand_display_names[grp_name] = " | ".join(raw_brands)

    grand_total = sum(brand_data.values())
    run_url = _get_github_run_url()
    env_label = "GitHub Actions" if run_url else "Local Workstation"

    lines = [
        "✅ <b>DSL Brand Discount Report — Completed</b>",
        f"📅 <b>Period:</b> {html.escape(str(month_year))}",
        f"🖥 <b>Source:</b> {env_label}",
        f"⏱ <b>Duration:</b> {html.escape(_format_duration(elapsed_sec))}",
        f"📦 <b>Reports:</b> {report_count} workbooks ({dtw_records_total:,} SAP DTW records)",
        f"📧 <b>Email:</b> {html.escape(str(email_status))}",
        "",
        "<b>Brandwise Summary (LKR)</b>",
    ]
    for brand, val in brand_data.items():
        disp = brand_display_names.get(brand, brand)
        lines.append(f"• {html.escape(str(disp))}: <code>{val:,.2f}</code>")
    lines.append(f"<b>Grand Total:</b> <code>{grand_total:,.2f}</code>")
    lines.append(f"<b>W/O VAT Total:</b> <code>{dtw_wo_vat_total:,.2f}</code>")
    if run_url:
        lines.append(f'🔗 <a href="{html.escape(run_url, quote=True)}">View GitHub Actions Run</a>')
    return "\n".join(lines)


def _build_telegram_error_message(stage, error_msg, elapsed_sec):
    run_url = _get_github_run_url()
    env_label = "GitHub Actions" if run_url else "Local Workstation"
    err_text = str(error_msg).strip()
    if len(err_text) > 1500:
        err_text = err_text[:1500] + "\n... (truncated)"
    lines = [
        "🚨 <b>DSL Brand Discount Report — FAILED</b>",
        f"📍 <b>Stage:</b> {html.escape(str(stage))}",
        f"🖥 <b>Source:</b> {env_label}",
        f"⏱ <b>Elapsed:</b> {html.escape(_format_duration(elapsed_sec))}",
        f"❌ <b>Error:</b>\n<pre>{html.escape(err_text)}</pre>",
    ]
    if run_url:
        lines.append(f'🔗 <a href="{html.escape(run_url, quote=True)}">View GitHub Actions Run</a>')
    return "\n".join(lines)

# ================= MAIN EXECUTION PIPELINE =================

def main():
    cli_args = {a.lower() for a in sys.argv[1:]}
    headless = not bool(cli_args & {"--headful", "--visible", "visible", "headful"})
    download_only = bool(cli_args & {"--download-only", "--download"})
    test_telegram = bool(cli_args & {"--test-telegram"})
    dept_tag = DEPARTMENTS[0]["tag"]

    if test_telegram:
        if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
            raise ValueError("Set TELEGRAM_BOT_TOKEN and TELEGRAM_CHAT_ID in .env or environment to test Telegram alerts.")
        run_url = _get_github_run_url()
        msg = (
            "🔔 <b>DSL Brand Discount Bot — Test Alert</b>\n"
            f"🕒 <b>Time:</b> {dt.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
            f"🖥 <b>Source:</b> {'GitHub Actions' if run_url else 'Local Workstation'}\n"
            "✅ Telegram alerts are configured and working."
        )
        ok = send_telegram_alert(msg)
        if not ok:
            sys.exit(1)
        return

    start_time = time.time()
    current_stage = "Configuration"
    log("=== STARTING FULLY AUTOMATED REPORT PIPELINE ===")

    try:
        required_vars = ["LOGIN_URL", "DSL_USER", "DSL_PASS"]
        if not download_only:
            required_vars.extend(["COORDINATOR_EMAIL", "SALES_MANAGER_EMAIL"])
            if EMAIL_METHOD.lower() == "smtp":
                required_vars.extend(["SMTP_USER", "SMTP_PASSWORD"])
        _require_env_vars(*required_vars)

        # Step 1: Headless Downloader
        current_stage = "MIS Portal Download"
        run_downloader(headless=headless)

        sales_raw_path = os.path.join(RAW_DATA_DIR, f"{dept_tag}_Sales_Raw.xlsx")
        cn_raw_path = os.path.join(RAW_DATA_DIR, f"{dept_tag}_Credit_Notes_Raw.xlsx")

        if download_only:
            saved_dir = os.path.join(BASE_DIR, "Sales_Raw_Data")
            os.makedirs(saved_dir, exist_ok=True)
            saved_names = []
            for raw_path in [sales_raw_path, cn_raw_path]:
                if os.path.exists(raw_path):
                    dest_copy = os.path.join(saved_dir, os.path.basename(raw_path))
                    _remove_file_if_exists(dest_copy)
                    shutil.copy(raw_path, dest_copy)
                    saved_names.append(os.path.basename(raw_path))
                    log(f"Saved downloaded raw file to: '{dest_copy}'")
                else:
                    raise FileNotFoundError(f"Expected raw file not found after download: '{raw_path}'")
            elapsed_ok = time.time() - start_time
            log("=== DOWNLOAD-ONLY RUN COMPLETE ===")
            send_telegram_alert(
                "✅ <b>DSL Brand Discount Bot — Download Only Complete</b>\n"
                f"📅 <b>Period:</b> {html.escape(START_DATE)} to {html.escape(END_DATE)}\n"
                f"⏱ <b>Duration:</b> {html.escape(_format_duration(elapsed_ok))}\n"
                f"📁 <b>Files:</b> {html.escape(', '.join(saved_names))}"
            )
            return

        # Step 2: Prepare raw files inside temporary work folder
        current_stage = "Raw File Verification"
        log("Preparing raw files for processing...")
        os.makedirs(WORK_DIR, exist_ok=True)

        target_sales_path = os.path.join(WORK_DIR, f"{dept_tag} Sales Details.xlsx")
        target_cn_path = os.path.join(WORK_DIR, f"{dept_tag} Credit Notes Details.xlsx")
        _remove_file_if_exists(target_sales_path)
        _remove_file_if_exists(target_cn_path)

        if os.path.exists(sales_raw_path):
            shutil.copy(sales_raw_path, target_sales_path)
            log("Copied Sales Raw file to work directory.")
        else:
            raise FileNotFoundError("Sales Raw file not found after MIS portal download.")

        if os.path.exists(cn_raw_path):
            shutil.copy(cn_raw_path, target_cn_path)
            log("Copied Credit Notes Raw file to work directory.")
        else:
            raise FileNotFoundError("Credit Notes Raw file not found after MIS portal download.")

        # Load live Google Sheets calculation rules once (BRAND_MASTER Discount % + BRAND_TIERS + SETTINGS)
        current_stage = "Google Sheets Master Load"
        report_rules = _load_google_report_rules()

        # Step 3: Credit Notes Processing (Level 2 Part 1 - shared across all brand reports)
        current_stage = "Credit Notes Processing"
        cn_processed_path = os.path.join(WORK_DIR, f"{dept_tag} Credit Notes Details Processed.xlsx")
        success = run_credit_notes_processing(target_cn_path, cn_processed_path)
        if not success or not os.path.exists(cn_processed_path) or os.path.getsize(cn_processed_path) == 0:
            raise RuntimeError("Credit Notes processing failed; processed credit report was not generated.")

        # Step 4: Preload raw Sales DataFrame once and process each brand group into its own workbook
        current_stage = "Raw Sales Load"
        log(f"Loading raw sales data once from '{target_sales_path}'...")
        wb_probe = openpyxl.load_workbook(target_sales_path, read_only=True)
        raw_sheet_name = next(
            (s for s in ("DSL Sales Details - Spares", "Ekway Sales Details") if s in wb_probe.sheetnames),
            wb_probe.sheetnames[0],
        )
        wb_probe.close()
        preloaded_sales_df = pd.read_excel(target_sales_path, sheet_name=raw_sheet_name)

        import convert_to_sap_dtw
        generated_files = []
        dtw_records_total = 0
        dtw_wo_vat_total = 0.0
        for group_tuple in report_rules["brand_groups"]:
            prefix = group_tuple[0]
            single_group = [group_tuple]

            current_stage = f"Sales Processing ({prefix})"
            sales_processed_path = os.path.join(WORK_DIR, f"{prefix} Sales Details Processed.xlsx")
            success = run_sales_processing(
                target_sales_path,
                sales_processed_path,
                rules=report_rules,
                brand_groups=single_group,
                preloaded_df=preloaded_sales_df,
                raw_sheet_name=raw_sheet_name,
            )
            if not success or not os.path.exists(sales_processed_path) or os.path.getsize(sales_processed_path) == 0:
                raise RuntimeError(f"Sales processing failed for brand group '{prefix}'.")

            current_stage = f"Returns Processing ({prefix})"
            user_filename = run_returns_processing(
                cn_processed_path,
                sales_processed_path,
                rules=report_rules,
                brand_groups=single_group,
            )
            if not user_filename or not os.path.exists(user_filename) or os.path.getsize(user_filename) == 0:
                raise RuntimeError(f"Returns application failed for brand group '{prefix}'.")

            current_stage = f"SAP B1 DTW Embedding ({prefix})"
            log(f"Embedding SAP B1 DTW sheets (Sheet, H, D) into '{user_filename}'...")
            dtw_summary = convert_to_sap_dtw.append_sap_dtw_sheets_to_workbook(
                user_filename,
                posting_date=dt.now().date(),
                insert_after=prefix,
            )
            dtw_records_total += int(dtw_summary["total_records"])
            dtw_wo_vat_total += float(dtw_summary["total_wo_rounded"])
            log(
                f"[{prefix}] Embedded {dtw_summary['total_records']} SAP DTW records "
                f"(ADD VALUE={dtw_summary['total_add_value']:,.2f}, "
                f"UnitPrice W/O VAT={dtw_summary['total_wo_rounded']:,.2f})."
            )
            generated_files.append(user_filename)

        # Step 6: Cleanup raw temporary files
        current_stage = "Workspace Cleanup"
        run_workspace_cleanup()
        valid_reports = [p for p in generated_files if p and os.path.exists(p) and os.path.getsize(p) > 0]
        if not valid_reports:
            raise RuntimeError("No final reports were generated or generated files are empty.")

        # Step 7: Send report email
        current_stage = "Email Dispatch"
        log(f"Dispatching report email for {len(valid_reports)} report(s)...")
        month_year, brand_data, email_status = send_email_report(valid_reports, rules=report_rules)

        elapsed_ok = time.time() - start_time
        log("=== PIPELINE COMPLETION SUCCESSFUL ===")

        # Step 8: Send Telegram completion alert (optional; skips cleanly if unconfigured)
        send_telegram_alert(
            _build_telegram_success_message(
                month_year=month_year,
                brand_data=brand_data,
                dtw_records_total=dtw_records_total,
                dtw_wo_vat_total=dtw_wo_vat_total,
                report_count=len(valid_reports),
                elapsed_sec=elapsed_ok,
                email_status=email_status,
                rules=report_rules,
            )
        )

    except Exception as e:
        elapsed_err = time.time() - start_time
        log(f"Critical execution error at [{current_stage}]: {e}")
        send_telegram_alert(_build_telegram_error_message(current_stage, e, elapsed_err))
        sys.exit(1)
    finally:
        end_time = time.time()
        elapsed = end_time - start_time
        log(f"Total Execution Time: {elapsed:.2f} seconds ({elapsed/60:.2f} minutes)")

if __name__ == "__main__":
    main()
