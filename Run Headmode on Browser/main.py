import os
import webbrowser
import time
import glob
import shutil
import subprocess
import sys
from datetime import datetime, timedelta
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
import warnings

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

# --- DEPARTMENTS ---
DEPARTMENTS = [
    {"name": "Ekway", "tag": "EKWAY", "value": "Ekway"}
]

# --- DATES ---
# Always download the previous month's data dynamically (support command line parameters)
import sys
today = datetime.now()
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
    first_day_prev_month = datetime(year, target_month, 1)
    if target_month == 12:
        first_day_next_month = datetime(year + 1, 1, 1)
    else:
        first_day_next_month = datetime(year, target_month + 1, 1)
    last_day_prev_month = first_day_next_month - timedelta(days=1)

START_DATE = first_day_prev_month.strftime("%d/%m/%y")
END_DATE = last_day_prev_month.strftime("%d/%m/%y")

# --- PATHS ---
BASE_DIR = os.getcwd()
DOWNLOAD_DIR = os.path.join(BASE_DIR, "Temp_Downloads") 
RAW_DATA_DIR = os.path.join(BASE_DIR, "Sales_Raw_Data") 
ABS_DOWNLOAD_DIR = os.path.abspath(DOWNLOAD_DIR)

# ================= HELPER FUNCTIONS =================

def log(msg):
    print(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")

def clean_folders():
    for d in [DOWNLOAD_DIR, RAW_DATA_DIR]:
        if os.path.exists(d): shutil.rmtree(d)
        os.makedirs(d)
    log(" Folders Cleaned.")

def count_completed_files():
    if not os.path.exists(DOWNLOAD_DIR): return 0
    files = glob.glob(os.path.join(DOWNLOAD_DIR, "*.xlsx"))
    return len(files)

def wait_for_apex_loading(driver, wait):
    try:
        try:
            #  Optimized: Reduced wait time to detect spinner
            WebDriverWait(driver, 0.5).until(EC.presence_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
        except: pass
        wait.until(EC.invisibility_of_element_located((By.CSS_SELECTOR, ".a-IRR-loading")))
    except: pass

# ================= STEP 1: DOWNLOADER =================

def run_downloader():
    clean_folders()
    
    chrome_options = Options()
    # chrome_options.add_argument("--headless=new") # Uncomment for headless
    chrome_options.add_argument("--start-maximized") # Visible mode for debugging/user visibility
    chrome_options.add_argument("--no-sandbox")
    chrome_options.add_argument("--disable-dev-shm-usage")
    chrome_options.add_argument("--disable-gpu")
    chrome_options.add_argument("user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36")

    prefs = {"download.default_directory": ABS_DOWNLOAD_DIR, "download.prompt_for_download": False}
    chrome_options.add_experimental_option("prefs", prefs)

    driver = None
    try:
        log(" Starting Downloader...")
        service = Service(ChromeDriverManager().install())
        driver = webdriver.Chrome(service=service, options=chrome_options)
        driver.maximize_window()
        
        driver.execute_cdp_cmd("Page.setDownloadBehavior", {"behavior": "allow", "downloadPath": ABS_DOWNLOAD_DIR})
        wait = WebDriverWait(driver, 120)

        log(" Logging in...")
        driver.get(LOGIN_URL)
        
        #  FAST LOGIN: Use JavaScript to set values instantly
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
        
        # Wait for the Department dropdown to be present instead of sleep
        wait.until(EC.presence_of_element_located((By.ID, "P179_DEP")))

        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing: {dept_name}")

            try:
                # Set values using APEX API (Instant)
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

                # Download logic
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
                        time.sleep(1)  # Let Chrome finish writing and release the file lock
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
        cn_link = wait.until(EC.element_to_be_clickable((By.PARTIAL_LINK_TEXT, "Credit Notes Detail Report - Dealer-Wise")))
        driver.execute_script("arguments[0].click();", cn_link)
        wait_for_apex_loading(driver, wait)
        
        # Wait for the Department dropdown to be present
        wait.until(EC.presence_of_element_located((By.ID, "P432_DEP")))
        
        for dept in DEPARTMENTS:
            dept_name = dept["name"]
            log(f" Processing Credit Notes for: {dept_name}")

            try:
                # Set values using APEX API (Instant)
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

                # Download logic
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
                        time.sleep(1)  # Let Chrome finish writing and release the file lock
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

if __name__ == "__main__":
    start_time = time.time()
    try:
        run_downloader()
        
        # Copy raw files from Sales_Raw_Data to root folder with the expected names
        log("Preparing raw files for processing...")
        
        # Remove hidden and read-only attributes and delete existing target files
        for filename in ["Ekway Sales Details.xlsx", "Ekway Credit Notes Details.xlsx"]:
            if os.path.exists(filename):
                if os.name == 'nt':
                    try:
                        import ctypes
                        # 0x80 corresponds to FILE_ATTRIBUTE_NORMAL
                        ctypes.windll.kernel32.SetFileAttributesW(filename, 0x80)
                    except:
                        pass
                try:
                    os.remove(filename)
                except Exception as e:
                    log(f"Warning: Could not remove {filename}: {e}")
                    
        if os.path.exists(os.path.join(RAW_DATA_DIR, "EKWAY_Sales_Raw.xlsx")):
            shutil.copy(os.path.join(RAW_DATA_DIR, "EKWAY_Sales_Raw.xlsx"), "Ekway Sales Details.xlsx")
            log("Copied EKWAY_Sales_Raw.xlsx to Ekway Sales Details.xlsx")
        else:
            log("Warning: EKWAY_Sales_Raw.xlsx not found in Sales_Raw_Data!")
            
        if os.path.exists(os.path.join(RAW_DATA_DIR, "EKWAY_Credit_Notes_Raw.xlsx")):
            shutil.copy(os.path.join(RAW_DATA_DIR, "EKWAY_Credit_Notes_Raw.xlsx"), "Ekway Credit Notes Details.xlsx")
            log("Copied EKWAY_Credit_Notes_Raw.xlsx to Ekway Credit Notes Details.xlsx")
        else:
            log("Warning: EKWAY_Credit_Notes_Raw.xlsx not found in Sales_Raw_Data!")
            
        # Run process_sales.py
        log("Running Sales Discount Report processing (Level 1)...")
        subprocess.run([sys.executable, "Excel Process/process_sales.py"], check=True)
        
        # Run process_credit_notes.py
        log("Running Credit Notes processing (Level 2)...")
        subprocess.run([sys.executable, "Excel Process/process_credit_notes.py"], check=True)
        
        # Run process_returns.py
        log("Running Returns application (Level 2)...")
        subprocess.run([sys.executable, "Excel Process/process_returns.py"], check=True)
        
        # Clean up temporary raw files copied to root directory
        log("Cleaning up temporary raw files from root...")
        for filename in ["Ekway Sales Details.xlsx", "Ekway Credit Notes Details.xlsx"]:
            if os.path.exists(filename):
                if os.name == 'nt':
                    try:
                        import ctypes
                        ctypes.windll.kernel32.SetFileAttributesW(filename, 0x80)
                    except:
                        pass
                try:
                    os.remove(filename)
                except Exception as e:
                    log(f"Warning: Could not remove temporary raw file {filename}: {e}")
        
        log("Success: Entire report generation pipeline completed successfully!")
    except Exception as e:
        log(f"Error in execution pipeline: {e}")
    finally:
        end_time = time.time()
        elapsed_time = end_time - start_time
        log(f" Total Execution Time: {elapsed_time:.2f} seconds ({elapsed_time/60:.2f} minutes)")