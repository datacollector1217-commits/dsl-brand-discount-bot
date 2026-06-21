import os
import re
import sys
import time
import shutil
import warnings
import datetime
from datetime import datetime as dt, timedelta
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

# For Excel visible automation
import win32com.client

# ================= CONFIGURATIONS =================

LOGIN_URL = "https://oreport.dslreports.lk:8443/ords/r/mis/dsl-mis/login"
DSL_USER = os.environ.get("DSL_USER")
DSL_PASS = os.environ.get("DSL_PASS")

if not DSL_USER or not DSL_PASS:
    if not os.environ.get("GITHUB_ACTIONS"):
        DSL_USER = DSL_USER or "ashenf@douglas.lk"
        DSL_PASS = DSL_PASS or "dsl@123"
    else:
        raise ValueError("DSL credentials not set in environment variables (DSL_USER, DSL_PASS)")

warnings.filterwarnings("ignore", category=UserWarning)
warnings.simplefilter(action='ignore', category=FutureWarning)

DEPARTMENTS = [
    {"name": "Ekway", "tag": "EKWAY", "value": "Ekway"}
]

# Calculate start and end dates (support command line arguments for specific month/year)
import sys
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

# Resolve all paths relative to the script location
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DOWNLOAD_DIR = os.path.join(BASE_DIR, "Temp_Downloads") 
RAW_DATA_DIR = os.path.join(BASE_DIR, "Sales_Raw_Data") 
ABS_DOWNLOAD_DIR = os.path.abspath(DOWNLOAD_DIR)

# ================= HELPER FUNCTIONS =================

def log(msg):
    print(f"[{dt.now().strftime('%H:%M:%S')}] {msg}")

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
    files = glob_files()
    return len(files)

def glob_files():
    return [os.path.join(DOWNLOAD_DIR, f) for f in os.listdir(DOWNLOAD_DIR) if f.endswith(".xlsx")]

def wait_for_apex_loading(driver, wait):
    try:
        try:
            WebDriverWait(driver, 0.5).until(EC.presence_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
        except: pass
        wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
    except: pass

# ================= DOWN-LOADER (VISIBLE MODE) =================

def run_downloader():
    clean_folders()
    
    chrome_options = Options()
    # HEADLESS = FALSE (Visible browser!)
    chrome_options.add_argument("--start-maximized")
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36")

    prefs = {"download.default_directory": ABS_DOWNLOAD_DIR, "download.prompt_for_download": False}
    chrome_options.add_experimental_option("prefs", prefs)

    driver = None
    try:
        log(" Starting Downloader (VISIBLE MODE)...")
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
        log(" Logged in.")

        log(" Navigating to Report...")
        link = wait.until(EC.element_to_be_clickable((By.LINK_TEXT, "Invoice Wise Sales Details")))
        driver.execute_script("arguments[0].click();", link)
        wait_for_apex_loading(driver, wait)
        
        wait.until(EC.presence_of_element_located((By.ID, "P179_DEP")))

        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing: {dept_name}")

            try:
                driver.execute_script(f"apex.item('P179_DEP').setValue('{dept['value']}', null, true);")
                driver.execute_script(f"apex.item('P179_STDATE').setValue('{START_DATE}');")
                driver.execute_script(f"apex.item('P179_ENDATE').setValue('{END_DATE}');")
                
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
                            xlsx_files = glob_files()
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
                            log(f" Warning: Retrying move due to lock: {move_err}")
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
        cn_link = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "Credit Notes Detail Report - Dealer-Wise")))
        driver.execute_script("arguments[0].click();", cn_link)
        wait_for_apex_loading(driver, wait)
        
        wait.until(EC.presence_of_element_located((By.ID, "P432_DEP")))
        
        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing Credit Notes for: {dept_name}")

            try:
                driver.execute_script(f"apex.item('P432_DEP').setValue('{dept['value']}', null, true);")
                driver.execute_script(f"apex.item('P432_STDATE').setValue('{START_DATE}');")
                driver.execute_script(f"apex.item('P432_ENDATE').setValue('{END_DATE}');")
                
                try: 
                    refresh_btn = driver.find_element(By.XPATH, "//button[contains(text(), 'Refresh')]")
                    driver.execute_script("arguments[0].click();", refresh_btn)
                except: 
                    try:
                        refresh_btn = driver.find_element(By.ID, "B110254407790833785")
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
                            xlsx_files = glob_files()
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
                            log(f" Warning: Retrying move due to lock: {move_err}")
                    time.sleep(1)
                
                if not file_found: log(f" Timeout: {dept_name}")

            except Exception as e:
                log(f" Error in {dept_name}: {e}")

    except Exception as e: 
        log(f"Critical Downloader Error: {e}")
    finally:
        if driver: 
            time.sleep(2)
            driver.quit()

# ================= SALES IN-MEMORY CRUNCHER (LEVEL 1) =================

def run_sales_processing(raw_file, output_file):
    log("Running Sales in-memory cruncher...")
    wb = openpyxl.load_workbook(raw_file, data_only=True)
    ws = wb.active
    
    # 1. Date Sorting
    headers = [cell.value for cell in ws[1]]
    data_rows = []
    for r in range(2, ws.max_row+1):
        row_dict = {}
        for col_idx, h in enumerate(headers, 1):
            row_dict[h] = ws.cell(r, col_idx).value
        data_rows.append(row_dict)
        
    date_col = "Docdate"
    def parse_date(d):
        if isinstance(d, dt): return d
        if isinstance(d, datetime.date): return dt.combine(d, datetime.time.min)
        try: return dt.strptime(str(d), "%Y-%m-%d %H:%M:%S")
        except: pass
        try: return dt.strptime(str(d), "%d/%m/%y")
        except: return dt.min
        
    data_rows.sort(key=lambda x: parse_date(x.get(date_col)))
    
    # Extract dynamic month/year from sorted date
    rep_period = "MAY 2026"
    for r in data_rows:
        parsed = parse_date(r.get(date_col))
        if parsed != dt.min:
            rep_period = parsed.strftime("%B %Y").upper()
            break
    log(f"Dynamic report period: {rep_period}")
    
    # Create CN working data
    cn_rows = [r for r in data_rows if r.get("Doctype") == "CN"]
    # Invoices (IN) data
    in_rows = [r for r in data_rows if r.get("Doctype") == "IN"]
    
    # Brand Filtering
    allowed_brands = ["BI TVS", "DANA", "SVL", "SVL CLUTCH", "WABCO"]
    brand_rows = [r for r in in_rows if r.get("Brand") in allowed_brands]
    
    # Group into blocks
    bi_tvs_data = [r for r in brand_rows if r.get("Brand") == "BI TVS"]
    three_bs_data = [r for r in brand_rows if r.get("Brand") in ["DANA", "SVL", "SVL CLUTCH"]]
    three_bs_data.sort(key=lambda x: (x.get("Brand"), parse_date(x.get(date_col))))
    wabco_data = [r for r in brand_rows if r.get("Brand") == "WABCO"]
    
    # Exclusion check & sheet creation
    excluded_custs = ["ELCA10008", "ELCA11384", "ELCA11386", "ELCA11404"]
    non_arch_rows = []
    
    # Helper to calculate Customer Total Brand Sales (after rep E31 and cust exclusions)
    cust_sales_totals = {}
    for r in brand_rows:
        c_code = r.get("Cus.code")
        rep = r.get("Rep")
        brand = r.get("Brand")
        if c_code not in excluded_custs and rep != "E31":
            # Map brand to group
            group = "3BS" if brand in ["DANA", "SVL", "SVL CLUTCH"] else brand
            key = (c_code, group)
            cust_sales_totals[key] = cust_sales_totals.get(key, 0.0) + float(r.get("Lineamntwithvat") or 0.0)
            
    def process_data_list(data_list, brand_group):
        cleaned = []
        for r in data_list:
            c_code = r.get("Cus.code")
            rep = r.get("Rep")
            disc_pct = float(r.get("Discount%") or 0.0)
            val_with_vat = float(r.get("Lineamntwithvat") or 0.0)
            
            # Check exclusions
            is_excl = False
            reason = ""
            
            if c_code in excluded_custs or rep == "E31":
                is_excl = True
                reason = "Excluded Customer/Rep"
            else:
                key = (c_code, brand_group)
                if cust_sales_totals.get(key, 0.0) < 100000.0:
                    is_excl = True
                    reason = "Below Threshold"
                    
            if not is_excl and disc_pct > 0.0 and disc_pct not in [5.0, 7.5]:
                is_excl = True
                reason = "Already Discounted"
                
            if is_excl:
                r_excl = r.copy()
                r_excl["Excl_Reason"] = reason
                r_excl["GROSS AMNT"] = val_with_vat
                r_excl["ADD DIS"] = 0.0
                r_excl["ADD VALUE"] = 0.0
                r_excl["BRAND"] = r.get("Brand")
                non_arch_rows.append(r_excl)
            else:
                cleaned.append(r)
        return cleaned

    bi_tvs_clean = process_data_list(bi_tvs_data, "BI TVS")
    three_bs_clean = process_data_list(three_bs_data, "3BS")
    wabco_clean = process_data_list(wabco_data, "WABCO")
    
    # Sort clean detailed lists by Cus.name and Discount%
    bi_tvs_clean.sort(key=lambda x: (str(x.get("Cus.name")), float(x.get("Discount%") or 0.0)))
    three_bs_clean.sort(key=lambda x: (str(x.get("Cus.name")), float(x.get("Discount%") or 0.0)))
    wabco_clean.sort(key=lambda x: (str(x.get("Cus.name")), float(x.get("Discount%") or 0.0)))
    
    # Build output workbook
    out_wb = openpyxl.Workbook()
    
    # Font & Fills definition
    font_family = "Aptos Narrow"
    navy_fill = PatternFill(start_color="0F2044", end_color="0F2044", fill_type="solid")
    gray_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    blue_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    peach_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
    green_fill = PatternFill(start_color="C1F0C8", end_color="C1F0C8", fill_type="solid")
    
    thin_border = Border(
        left=Side(style='thin', color='D3D3D3'),
        right=Side(style='thin', color='D3D3D3'),
        top=Side(style='thin', color='D3D3D3'),
        bottom=Side(style='thin', color='D3D3D3')
    )
    
    # Helper to format and add sheets
    def create_detail_sheet(name, data_list, is_3bs=False):
        ws_det = out_wb.create_sheet(title=name)
        ws_det.views.sheetView[0].showGridLines = True
        
        # Title
        ws_det["A1"] = f"{name} - ADDITIONAL DISCOUNT REPORT ({rep_period})"
        ws_det["A1"].font = Font(name=font_family, size=12, bold=True, underline="single")
        
        # Headers
        headers = ["Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD DIS", "ADD VALUE"]
        if is_3bs:
            headers.append("BRAND")
            
        for col_idx, h in enumerate(headers, 1):
            cell = ws_det.cell(3, col_idx, h)
            cell.font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
            cell.fill = navy_fill
            cell.alignment = Alignment(horizontal="center" if h in ["Discount%", "Rep", "Docnum"] else "left")
            cell.border = thin_border
            
        # Data
        for r_idx, r in enumerate(data_list, 4):
            c_code = r.get("Cus.code")
            # Lookup customer total brand sales
            key = (c_code, "3BS" if is_3bs else name)
            total_brand_sales = cust_sales_totals.get(key, 0.0)
            
            vals = [
                c_code,
                total_brand_sales,
                r.get("Cus.name"),
                r.get("Docnum"),
                float(r.get("Discount%") or 0.0) / 100.0,
                r.get("Rep"),
                r.get("Linetotal"),
                r.get("Vatamount"),
                r.get("Lineamntwithvat")
            ]
            
            # Formulas
            disc_pct = float(r.get("Discount%") or 0.0)
            if disc_pct in [5.0, 7.5]:
                divisor = (100.0 - disc_pct)
                vals.append(f"=I{r_idx}/{divisor}*100")
            else:
                vals.append(f"=I{r_idx}")
                
            vals.append(0.10) # 10%
            vals.append(f"=J{r_idx}*K{r_idx}")
            
            if is_3bs:
                vals.append(r.get("Brand"))
                
            for col_idx, val in enumerate(vals, 1):
                cell = ws_det.cell(r_idx, col_idx, val)
                cell.font = Font(name=font_family, size=10)
                cell.border = thin_border
                
                # Colors
                if col_idx == 11:
                    cell.fill = blue_fill
                    cell.number_format = '0%'
                elif col_idx == 12:
                    cell.fill = peach_fill
                    cell.number_format = '#,##0.00'
                elif col_idx == 13 and is_3bs:
                    cell.fill = green_fill
                elif col_idx in [2, 7, 8, 9, 10]:
                    cell.number_format = '#,##0.00'
                elif col_idx == 5:
                    cell.number_format = '0%'
                    
        # Grand Total
        t_row = len(data_list) + 4
        ws_det.cell(t_row, 1, "Grand Total").font = Font(name=font_family, size=10, bold=True)
        ws_det.cell(t_row, 12, f"=SUM(L4:L{t_row-1})").font = Font(name=font_family, size=10, bold=True)
        ws_det.cell(t_row, 12).number_format = '#,##0.00'
        
        for c in range(1, len(headers) + 1):
            cell = ws_det.cell(t_row, c)
            cell.fill = yellow_fill
            cell.border = Border(top=Side(style='thin', color='000000'), bottom=Side(style='double', color='000000'))
            
        autofit_sheet_columns(ws_det, start_row=3)

    create_detail_sheet("BI TVS", bi_tvs_clean, is_3bs=False)
    create_detail_sheet("3BS", three_bs_clean, is_3bs=True)
    create_detail_sheet("WABCO", wabco_clean, is_3bs=False)
    
    # Exclusions sheet
    ws_excl = out_wb.create_sheet(title="NON ARCH")
    ws_excl.views.sheetView[0].showGridLines = True
    ws_excl["A1"] = f"NON ARCH - ADDITIONAL DISCOUNT REPORT ({rep_period})"
    ws_excl["A1"].font = Font(name=font_family, size=12, bold=True, underline="single")
    
    excl_headers = ["Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD DIS", "ADD VALUE", "BRAND", "REASON"]
    for col_idx, h in enumerate(excl_headers, 1):
        cell = ws_excl.cell(3, col_idx, h)
        cell.font = Font(name=font_family, size=10, bold=True, color="FFFFFF")
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center" if h in ["Discount%", "Rep", "Docnum"] else "left")
        cell.border = thin_border
        
    # Sort exclusions by Reason, Brand, Name
    def sort_reason_val(r):
        reason = r.get("Excl_Reason", "")
        if "Already Discounted" in reason: return 0
        if "Below Threshold" in reason: return 1
        return 2
        
    non_arch_rows.sort(key=lambda x: (sort_reason_val(x), str(x.get("Brand")), str(x.get("Cus.name"))))
    
    for r_idx, r in enumerate(non_arch_rows, 4):
        vals = [
            r.get("Cus.code"),
            cust_sales_totals.get((r.get("Cus.code"), "3BS" if r.get("Brand") in ["DANA", "SVL", "SVL CLUTCH"] else r.get("Brand")), 0.0),
            r.get("Cus.name"),
            r.get("Docnum"),
            float(r.get("Discount%") or 0.0) / 100.0,
            r.get("Rep"),
            r.get("Linetotal"),
            r.get("Vatamount"),
            r.get("Lineamntwithvat"),
            r.get("Lineamntwithvat"),
            0.0, # ADD DIS 0%
            0.0, # ADD VALUE 0.00
            r.get("Brand"),
            r.get("Excl_Reason")
        ]
        for col_idx, val in enumerate(vals, 1):
            cell = ws_excl.cell(r_idx, col_idx, val)
            cell.font = Font(name=font_family, size=10)
            cell.border = thin_border
            
            # Colors
            if col_idx == 11:
                cell.fill = blue_fill
                cell.number_format = '0%'
            elif col_idx == 12:
                cell.fill = peach_fill
                cell.number_format = '#,##0.00'
            elif col_idx == 13:
                cell.fill = green_fill
            elif col_idx in [2, 7, 8, 9, 10]:
                cell.number_format = '#,##0.00'
            elif col_idx == 5:
                cell.number_format = '0%'
                
    # Excl Grand Total
    t_row = len(non_arch_rows) + 4
    ws_excl.cell(t_row, 1, "Grand Total").font = Font(name=font_family, size=10, bold=True)
    ws_excl.cell(t_row, 12, 0.0).font = Font(name=font_family, size=10, bold=True)
    ws_excl.cell(t_row, 12).number_format = '#,##0.00'
    for c in range(1, len(excl_headers) + 1):
        cell = ws_excl.cell(t_row, c)
        cell.fill = yellow_fill
        cell.border = Border(top=Side(style='thin', color='000000'), bottom=Side(style='double', color='000000'))
        
    autofit_sheet_columns(ws_excl, start_row=3)
    
    # Hidden Raw worksheets (CN and COPY)
    ws_cn = out_wb.create_sheet(title="CN")
    ws_cn.views.sheetView[0].showGridLines = True
    for col_idx, h in enumerate(headers[:10], 1):
        ws_cn.cell(1, col_idx, h)
    for r_idx, r in enumerate(cn_rows, 2):
        for col_idx, h in enumerate(headers[:9], 1):
            ws_cn.cell(r_idx, col_idx, r.get(h))
            
    ws_copy = out_wb.create_sheet(title="COPY")
    ws_copy.views.sheetView[0].showGridLines = True
    # Group brand blocks in COPY
    curr_row = 1
    for b_idx, (block_name, block_data) in enumerate([("BI TVS", bi_tvs_clean), ("3BS", three_bs_clean), ("WABCO", wabco_clean)]):
        if b_idx > 0:
            curr_row += 1 # Empty separator row
        for col_idx, h in enumerate(headers[:10], 1):
            ws_copy.cell(curr_row, col_idx, h)
        curr_row += 1
        for r in block_data:
            for col_idx, h in enumerate(headers[:9], 1):
                ws_copy.cell(curr_row, col_idx, r.get(h))
            curr_row += 1
            
    # Default sheet cleanup
    if "Sheet" in out_wb.sheetnames:
        out_wb.remove(out_wb["Sheet"])
        
    # Hide working sheets
    for sname in ["CN", "COPY", "NON_ARCH"]:
        if sname in out_wb.sheetnames:
            out_wb[sname].sheet_state = "hidden"
            
    out_wb.save(output_file)
    log("Sales In-Memory processing completed.")

# Helper function to autofit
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

def autofit_sheet_columns(sheet, start_row=1):
    if start_row == 1 and sheet.title in ["BI TVS", "3BS", "WABCO", "NON ARCH", "FULL GRN", "ADD DIS"]:
        start_row = 3
    cols_data = list(sheet.iter_cols(values_only=True))
    if not cols_data:
        return

    for col_idx, col_cells in enumerate(cols_data, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)
        data_cells = col_cells[start_row - 1:]
        if col_idx == 1:
            header_max = 0
            data_cells = [x for x in data_cells if not (isinstance(x, str) and "REPORT" in x)]
        else:
            header_cells = [x for x in col_cells[:start_row - 1] if x is not None]
            header_max = max((get_numeric_len(x) for x in header_cells), default=0)

        non_none = [x for x in data_cells if x is not None]

        if not non_none:
            sheet.column_dimensions[col_letter].width = max(header_max + 3, 10)
            continue

        real_vals    = [x for x in non_none if not (isinstance(x, str) and x.startswith("="))]
        formula_vals = [x for x in non_none if     (isinstance(x, str) and x.startswith("="))]

        if real_vals:
            all_numeric = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in real_vals)
            if all_numeric:
                data_max = max(get_numeric_len(min(real_vals)), get_numeric_len(max(real_vals)))
            else:
                data_max = max(10 if isinstance(x, (datetime.datetime, datetime.date)) else get_numeric_len(x) for x in real_vals)
        else:
            data_max = 0

        if formula_vals:
            inv_col = cols_data[8] if len(cols_data) > 8 else []
            inv_data = [x for x in inv_col[start_row - 1:] if isinstance(x, (int, float)) and not isinstance(x, bool)]
            if inv_data:
                formula_proxy = max(get_numeric_len(min(inv_data)), get_numeric_len(max(inv_data)))
            else:
                formula_proxy = 14
            data_max = max(data_max, formula_proxy)

        max_len = max(header_max, data_max)
        sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)

# ================= CREDIT NOTES IN-MEMORY CRUNCHER (LEVEL 2 PART 1) =================

def run_credit_notes_processing(raw_file, output_file):
    log("Running Credit Notes in-memory cruncher...")
    wb = openpyxl.load_workbook(raw_file)
    ws = wb.active
    
    # 1. Discover columns
    headers = [str(cell.value).strip().upper() for cell in ws[1]]
    ref_col = headers.index("REFERENCE INVOICE") + 1
    cus_ref_col = headers.index("CUS. REF. NO.") + 1
    val_col = headers.index("LINE AMT. WITH VAT.") + 1
    
    # 2. Filter rows starting with ESR
    esr_rows = []
    for r in range(2, ws.max_row+1):
        cus_ref = str(ws.cell(r, cus_ref_col).value or "").strip().upper()
        if cus_ref.startswith("ESR"):
            row_data = [ws.cell(r, c).value for c in range(1, ws.max_column+1)]
            esr_rows.append(row_data)
            
    # Sort ESR rows by CUS. REF. NO.
    esr_rows.sort(key=lambda x: str(x[cus_ref_col-1]).strip().upper())
    
    # Re-write DSL Sales Return Details sheet
    out_wb = openpyxl.Workbook()
    ws_ret = out_wb.active
    ws_ret.title = "DSL Sales Return Details - Spar"
    ws_ret.views.sheetView[0].showGridLines = True
    
    # Headers
    orig_headers = [cell.value for cell in ws[1]]
    for col_idx, h in enumerate(orig_headers, 1):
        ws_ret.cell(1, col_idx, h)
        
    for r_idx, row_data in enumerate(esr_rows, 2):
        for col_idx, val in enumerate(row_data, 1):
            ws_ret.cell(r_idx, col_idx, val)
            
    # Resize table
    # Set active sheet and selection to I10
    ws_ret.sheet_view.selection[0].activeCell = "I10"
    
    # Create Sheet1 summary (Reference Invoices mapped to total return values)
    ws_sum = out_wb.create_sheet(title="Sheet1")
    ws_sum.views.sheetView[0].showGridLines = True
    
    ws_sum.cell(3, 1, "Row Labels").font = Font(bold=True)
    ws_sum.cell(3, 2, "Sum of LINE AMT. WITH VAT.").font = Font(bold=True)
    
    # Group ESR rows by reference invoice and sum line amount with VAT
    cn_totals = {}
    for row in esr_rows:
        ref_inv = str(row[ref_col-1]).strip()
        amt = float(row[val_col-1] or 0.0)
        if ref_inv and ref_inv.isdigit():
            cn_totals[int(ref_inv)] = cn_totals.get(int(ref_inv), 0.0) + amt
            
    sorted_invoices = sorted(cn_totals.keys())
    
    for r_idx, inv in enumerate(sorted_invoices, 4):
        ws_sum.cell(r_idx, 1, inv)
        cell_val = ws_sum.cell(r_idx, 2, cn_totals[inv])
        cell_val.number_format = '#,##0.00'
        
    # Grand Total
    t_row = len(sorted_invoices) + 4
    ws_sum.cell(t_row, 1, "Grand Total").font = Font(bold=True)
    ws_sum.cell(t_row, 2, f"=SUM(B4:B{t_row-1})").font = Font(bold=True)
    ws_sum.cell(t_row, 2).number_format = '#,##0.00'
    
    ws_sum.cell(t_row, 1).fill = yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    ws_sum.cell(t_row, 2).fill = yellow_fill
    ws_sum.cell(t_row, 2).border = Border(top=Side(style='thin', color='000000'), bottom=Side(style='double', color='000000'))
    
    autofit_sheet_columns(ws_ret)
    autofit_sheet_columns(ws_sum, start_row=3)
    
    out_wb.save(output_file)
    log("Credit Notes In-Memory processing completed.")

# ================= STEP 3: VISIBLE EXCEL AUTOMATION (RETURNS APPLICATION & CONSOLIDATION) =================

def run_visible_excel_returns():
    log("Initializing VISIBLE EXCEL APPLICATION via COM interface...")
    
    # Dynamic copies path
    sales_path = os.path.abspath(os.path.join(BASE_DIR, "Ekway Sales Details Processed.xlsx"))
    cn_path = os.path.abspath(os.path.join(BASE_DIR, "Ekway Credit Notes Details Processed.xlsx"))
    
    # Resolve month_year dynamically from processed sales workbook
    month_year_str = "MAY 2026"
    try:
        wb_sales_temp = openpyxl.load_workbook(sales_path, data_only=True)
        ws_sales_temp = wb_sales_temp["Ekway Sales Details"]
        for r in range(2, min(50, ws_sales_temp.max_row + 1)):
            date_val = ws_sales_temp.cell(r, 6).value
            if date_val:
                try:
                    from datetime import datetime as dt_lib
                    if isinstance(date_val, dt_lib):
                        month_year_str = date_val.strftime("%B %Y").upper()
                        break
                    else:
                        parsed_dt = pd.to_datetime(date_val, errors='coerce')
                        if not pd.isna(parsed_dt):
                            month_year_str = parsed_dt.strftime("%B %Y").upper()
                            break
                except:
                    pass
        wb_sales_temp.close()
    except Exception as temp_err:
        log(f"Warning: Could not parse month/year dynamically, using default MAY 2026. Error: {temp_err}")

    final_output_path = os.path.abspath(os.path.join(BASE_DIR, f"EKWAY - BRANDWISE DISCOUNT REPORT - {month_year_str}.xlsx"))
    
    # 1. Load returns map from credit notes summary
    wb_cn_py = openpyxl.load_workbook(cn_path, data_only=True)
    ws_cn_py = wb_cn_py["Sheet1"]
    returns_map = {}
    for r in range(4, ws_cn_py.max_row):
        inv = ws_cn_py.cell(r, 1).value
        val = ws_cn_py.cell(r, 2).value
        if inv and val is not None:
            returns_map[int(inv)] = float(val)
    wb_cn_py.close()
    log(f"Loaded {len(returns_map)} Credit Note return values from Sheet1 lookup.")
    # 2. Launch Excel Visibly
    excel = win32com.client.Dispatch("Excel.Application")
    excel.Visible = True
    try:
        excel.WindowState = -4137 # xlMaximized
    except:
        pass
    excel.DisplayAlerts = False
    
    try:
        log("Opening Sales workbook in Excel...")
        wb_sales = excel.Workbooks.Open(sales_path)
        try:
            excel.ActiveWindow.WindowState = -4137 # xlMaximized
        except:
            pass
        
        log("Opening Credit Notes workbook in Excel...")
        wb_cn = excel.Workbooks.Open(cn_path)
        
        # Bring Sales workbook to front
        wb_sales.Activate()
        
        # 3. Create FULL GRN Sheet if not exists
        try:
            ws_grn = wb_sales.Sheets("FULL GRN")
            ws_grn.Cells.ClearContents()
        except:
            # Create before NON ARCH
            ws_non_arch = wb_sales.Sheets("NON ARCH")
            ws_grn = wb_sales.Worksheets.Add(Before=ws_non_arch)
            ws_grn.Name = "FULL GRN"
            
        ws_grn.Activate()
        excel.ActiveWindow.DisplayGridlines = True
        
        # Setup title on row 1
        ws_grn.Cells(1, 1).Value = f"FULL GRN - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        ws_grn.Cells(1, 1).Font.Name = "Aptos Narrow"
        ws_grn.Cells(1, 1).Font.Size = 12
        ws_grn.Cells(1, 1).Font.Bold = True
        ws_grn.Cells(1, 1).Font.Underline = True
        
        # Re-copy headers from BI TVS sheet row 3 to FULL GRN sheet row 3
        ws_bi_tvs = wb_sales.Sheets("BI TVS")
        ws_bi_tvs.Rows(3).Copy(Destination=ws_grn.Rows(3))
        ws_grn.Cells(3, 13).Value = "BRAND" # Extra Brand column
        
        # Style FULL GRN headers in light gray
        for col in range(1, 14):
            ws_grn.Cells(3, col).Interior.Color = 0xF2F2F2 # Light Gray
            ws_grn.Cells(3, col).Font.Color = 0x000000
            ws_grn.Cells(3, col).Font.Bold = True
            
        next_grn_row = 4
        
        # 4. Iterate sheets row-by-row visibly
        brand_sheets = ["BI TVS", "3BS", "WABCO"]
        for sname in brand_sheets:
            log(f"Visibly scanning sheet: {sname}...")
            ws = wb_sales.Sheets(sname)
            ws.Activate()
            
            # Find grand total row by scanning down
            max_row = 4
            while True:
                val = ws.Cells(max_row, 1).Value
                if val == "Grand Total" or val is None:
                    break
                max_row += 1
                
            r = 4
            while r < max_row:
                docnum_val = ws.Cells(r, 4).Value
                if docnum_val is not None:
                    docnum = int(docnum_val)
                    if docnum in returns_map:
                        cn_val = returns_map[docnum]
                        
                        # Calculate original invoice gross amount
                        # Standard is Column I (INVOICE AMNT WITH VAT)
                        inv_val = float(ws.Cells(r, 9).Value or 0.0)
                        disc_val = float(ws.Cells(r, 5).Value or 0.0)
                        
                        if disc_val > 0.0 and disc_val != 0.10: # Cash Discount
                            gross_val = inv_val / (1.0 - disc_val)
                        else:
                            gross_val = inv_val
                            
                        # Select row visibly to highlight activity
                        ws.Rows(r).Select()
                        time.sleep(0.1) # Split second pause for visual presentation!
                        
                        if cn_val >= gross_val:
                            # FULL RETURN: Copy to FULL GRN, and delete from sheet
                            log(f" Full Return Matched: Invoice {docnum} (CN Amount: {cn_val:.2f} >= Gross: {gross_val:.2f})")
                            
                            # Copy row values to FULL GRN
                            ws.Rows(r).Copy()
                            ws_grn.Activate()
                            ws_grn.Rows(next_grn_row).Select()
                            ws_grn.Paste()
                            
                            # Recalculate remaining deducted value in FULL GRN GROSS AMNT cell
                            # Stored as absolute difference
                            diff = cn_val - gross_val
                            ws_grn.Cells(next_grn_row, 10).Value = diff
                            ws_grn.Cells(next_grn_row, 12).Formula = f"=J{next_grn_row}*K{next_grn_row}" # Rebuild ADD VALUE formula
                            ws_grn.Cells(next_grn_row, 13).Value = sname # Brand tag
                            
                            # Color brand cell light green
                            ws_grn.Cells(next_grn_row, 13).Interior.Color = 0xC8F0C1
                            
                            next_grn_row += 1
                            
                            # Delete row in source sheet
                            ws.Activate()
                            ws.Rows(r).Delete()
                            
                            max_row -= 1
                            r -= 1 # Step back index since row was deleted
                            
                        else:
                            # PARTIAL RETURN: Red text color, green gross amount with VLOOKUP formula
                            log(f" Partial Return Matched: Invoice {docnum} (CN Amount: {cn_val:.2f})")
                            
                            # Write VLOOKUP formula to Column 10 (GROSS AMNT) referencing CN file Sheet1
                            ws.Cells(r, 10).Formula = f"=I{r}-VLOOKUP(D{r}, '[Ekway Credit Notes Details Processed.xlsx]Sheet1'!$A:$B, 2, FALSE)"
                            
                            # Red font color for whole row
                            ws.Rows(r).Font.Color = 0x0000FF # BGR Red
                            
                            # Green font color for GROSS AMNT cell
                            ws.Cells(r, 10).Font.Color = 0x008000 # BGR Dark Green
                            ws.Cells(r, 10).Font.Bold = True
                            
                            # Recalculate ADD VALUE formula
                            ws.Cells(r, 12).Formula = f"=J{r}*K{r}"
                            
                        time.sleep(0.1) # Split second pause for visual verification!
                r += 1
                
            # Rebuild Grand Total SUM formula
            ws.Cells(max_row, 12).Formula = f"=SUM(L4:L{max_row-1})"
            ws.Cells(max_row, 12).Font.Bold = True
            
        # Rebuild Grand Total SUM formula for FULL GRN sheet
        ws_grn.Activate()
        ws_grn.Cells(next_grn_row, 1).Value = "Grand Total"
        ws_grn.Cells(next_grn_row, 1).Font.Bold = True
        if next_grn_row > 4:
            ws_grn.Cells(next_grn_row, 12).Formula = f"=SUM(L4:L{next_grn_row-1})"
        else:
            ws_grn.Cells(next_grn_row, 12).Value = 0.0
        ws_grn.Cells(next_grn_row, 12).Font.Bold = True
        
        # Style FULL GRN Grand Total yellow with borders
        for col in range(1, 14):
            ws_grn.Cells(next_grn_row, col).Interior.Color = 0x00FFFF # Yellow
            # Top thin border, bottom double accounting border
            ws_grn.Cells(next_grn_row, col).Borders(3).Weight = 2 # xlEdgeTop thin
            ws_grn.Cells(next_grn_row, col).Borders(4).LineStyle = 9 # xlDouble accounting bottom
            
        # 5. Build ADD DIS Sheet visibly by copying sheets
        log("Creating and building ADD DIS combined sheet...")
        try:
            ws_add_dis = wb_sales.Sheets("ADD DIS")
            ws_add_dis.Cells.ClearContents()
        except:
            ws_add_dis = wb_sales.Worksheets.Add(Before=wb_sales.Sheets(1))
            ws_add_dis.Name = "ADD DIS"
            
        ws_add_dis.Activate()
        excel.ActiveWindow.DisplayGridlines = True
        ws_add_dis.Tab.Color = 0x0000FF # BGR Red
        
        # Write Title
        ws_add_dis.Cells(1, 1).Value = f"ADD DIS - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        ws_add_dis.Cells(1, 1).Font.Name = "Aptos Narrow"
        ws_add_dis.Cells(1, 1).Font.Size = 12
        ws_add_dis.Cells(1, 1).Font.Bold = True
        ws_add_dis.Cells(1, 1).Font.Underline = True
        
        current_dis_row = 3
        for sname in brand_sheets:
            ws_src = wb_sales.Sheets(sname)
            
            # Find grand total row in source sheet
            src_total_row = 4
            while True:
                val = ws_src.Cells(src_total_row, 1).Value
                if val == "Grand Total" or val is None:
                    break
                src_total_row += 1
                
            # Copy source range (Headers at row 3 to Grand Total)
            # Row index goes from 3 to src_total_row
            ws_src.Activate()
            ws_src.Range(f"A3:M{src_total_row}").Copy()
            
            ws_add_dis.Activate()
            ws_add_dis.Cells(current_dis_row, 1).Select()
            ws_add_dis.Paste()
            
            # Update the ADD VALUE grand total formula inside the ADD DIS sheet block
            ws_add_dis.Cells(current_dis_row + src_total_row - 3, 12).Formula = f"=SUM(L{current_dis_row+1}:L{current_dis_row+src_total_row-4})"
            
            current_dis_row += (src_total_row - 2) + 1 # Advance row plus empty row separator
            time.sleep(0.2)
            
        # Final formatting & selection adjustments
        log("Hiding working sheets...")
        for sname in ["CN", "COPY", "BI TVS SALE", "3BS SALE", "WABCO SALE", "NON ARCH"]:
            try:
                wb_sales.Sheets(sname).Visible = False
            except: pass
            
        # Auto-fit columns visibly in Excel app
        log("Auto-fitting columns in Excel...")
        for ws_sheet in wb_sales.Worksheets:
            if ws_sheet.Visible:
                ws_sheet.Activate()
                ws_sheet.Cells.EntireColumn.AutoFit()
                
        ws_add_dis.Activate()
        ws_add_dis.Range("A1").Select()
        
        # Save as final report
        log(f"Saving final workbook as: '{final_output_path}'")
        wb_sales.SaveAs(Filename=final_output_path)
        
        log("Visible Excel automation steps completed successfully!")
        
    except Exception as ex:
        log(f"Error during visible Excel execution: {ex}")
    finally:
        log("Closing workbooks and quitting Excel...")
        try:
            wb_cn.Close(SaveChanges=False)
        except: pass
        try:
            wb_sales.Close(SaveChanges=True)
        except: pass
        excel.Quit()
        return final_output_path

# ================= WORKSPACE CLEANUP =================

def run_workspace_cleanup():
    log("Cleaning temporary folders and raw files...")
    for d in [DOWNLOAD_DIR, RAW_DATA_DIR]:
        if os.path.exists(d):
            try:
                shutil.rmtree(d)
            except Exception as e:
                log(f"Warning: Could not remove directory {d}: {e}")
                
    # Remove base copy files in root
    for filename in ["Ekway Sales Details.xlsx", "Ekway Credit Notes Details.xlsx", "Ekway Sales Details Processed.xlsx", "Ekway Credit Notes Details Processed.xlsx"]:
        filepath = os.path.join(BASE_DIR, filename)
        if os.path.exists(filepath):
            if os.name == 'nt':
                try:
                    import ctypes
                    ctypes.windll.kernel32.SetFileAttributesW(filepath, 0x80)
                except: pass
            try:
                os.remove(filepath)
                log(f"Cleaned temporary file: {filename}")
            except Exception as e:
                log(f"Warning: Could not remove temporary file {filepath}: {e}")

# ================= MAIN EXECUTION =================

def main():
    start_time = time.time()
    log("=== STARTING FULL AUTOMATION PIPELINE (HEADMODE / VISIBLE EXCEL) ===")
    
    try:
        # Step 1: Open Browser Web Downloader (Headless = False / Visible browser)
        run_downloader()
        
        # Step 2: Copy raw files to script folder
        log("Preparing raw files for processing...")
        sales_raw_path = os.path.join(RAW_DATA_DIR, "EKWAY_Sales_Raw.xlsx")
        cn_raw_path = os.path.join(RAW_DATA_DIR, "EKWAY_Credit_Notes_Raw.xlsx")
        
        target_sales_path = os.path.join(BASE_DIR, "Ekway Sales Details.xlsx")
        target_cn_path = os.path.join(BASE_DIR, "Ekway Credit Notes Details.xlsx")

        if os.path.exists(target_sales_path):
            if os.name == 'nt':
                try:
                    import ctypes
                    ctypes.windll.kernel32.SetFileAttributesW(target_sales_path, 0x80)
                except: pass
            os.remove(target_sales_path)
            
        if os.path.exists(target_cn_path):
            if os.name == 'nt':
                try:
                    import ctypes
                    ctypes.windll.kernel32.SetFileAttributesW(target_cn_path, 0x80)
                except: pass
            os.remove(target_cn_path)

        if os.path.exists(sales_raw_path):
            shutil.copy(sales_raw_path, target_sales_path)
            log("Copied Sales Raw file to root.")
        else:
            log("Error: Sales Raw file not found! Pipeline aborted.")
            return

        if os.path.exists(cn_raw_path):
            shutil.copy(cn_raw_path, target_cn_path)
            log("Copied Credit Notes Raw file to root.")
        else:
            log("Error: Credit Notes Raw file not found! Pipeline aborted.")
            return

        # Step 3: Sales Processing (Level 1 in-memory for speed)
        sales_processed_path = os.path.join(BASE_DIR, "Ekway Sales Details Processed.xlsx")
        run_sales_processing(target_sales_path, sales_processed_path)
        if not os.path.exists(sales_processed_path) or os.path.getsize(sales_processed_path) == 0:
            log("Error: Sales report was not generated. Pipeline aborted.")
            return

        # Step 4: Credit Notes Processing (Level 2 Part 1 in-memory for speed)
        cn_processed_path = os.path.join(BASE_DIR, "Ekway Credit Notes Details Processed.xlsx")
        run_credit_notes_processing(target_cn_path, cn_processed_path)
        if not os.path.exists(cn_processed_path) or os.path.getsize(cn_processed_path) == 0:
            log("Error: Credit report was not generated. Pipeline aborted.")
            return

        # Step 5: Returns application & Consolidation VISIBLY in Excel App
        if not os.path.exists(sales_processed_path) or os.path.getsize(sales_processed_path) == 0:
            log("Error: Sales report must be generated before making the final report! Pipeline aborted.")
            return
        if not os.path.exists(cn_processed_path) or os.path.getsize(cn_processed_path) == 0:
            log("Error: Credit report must be generated before making the final report! Pipeline aborted.")
            return

        user_filename = run_visible_excel_returns()
        if not user_filename or not os.path.exists(user_filename) or os.path.getsize(user_filename) == 0:
            log("Error: Visible Excel returns failed! Final report was not generated. Pipeline aborted.")
            return

        # Step 6: Workspace cleanup
        run_workspace_cleanup()
        
        # Step 7: Send report email
        try:
            if user_filename and os.path.exists(user_filename) and os.path.getsize(user_filename) > 0:
                log(f"Dispatching report email for: {user_filename}...")
                sys.path.append(os.path.join(BASE_DIR, "Email Combination"))
                from send_report_email import send_email_report
                send_email_report(user_filename)
            else:
                log("Error: Final report was not generated or is empty. Email will not be sent.")
        except Exception as email_err:
            log(f"Warning: Email pipeline failed: {email_err}")
            
        log("=== PIPELINE COMPLETION SUCCESSFUL (HEADMODE) ===")
        
    except Exception as e:
        log(f"Critical execution error: {e}")
    finally:
        end_time = time.time()
        elapsed = end_time - start_time
        log(f"Total Execution Time: {elapsed:.2f} seconds ({elapsed/60:.2f} minutes)")

if __name__ == "__main__":
    main()
