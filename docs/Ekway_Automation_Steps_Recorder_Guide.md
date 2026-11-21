# Ekway Brandwise Discount Report Automation: Steps Recorder & Process Guide

This document presents a step-by-step walkthrough of the **Ekway Brandwise Discount Report Automation** pipeline, formatted as a "Steps Recorder" layout. It includes structural flowcharts, code snippets, and embedded screenshots capturing the live process in action.

---

## 📌 Context and Responsibilities
*   **Prepared by**: Auto Parts Department Coordinator
*   **Delivered to**: Credit Department
*   **Baseline Period**: MAY 2026

---

## 🔄 End-to-End Execution Flowchart

```mermaid
flowchart TD
    Start([Start Pipeline]) --> P1["Phase 1: Raw Data Acquisition<br/>(Downloads Sales & CN reports into .tmp_work via Selenium)"]
    P1 --> P2["Phase 2: Sales Processing & Grouping<br/>(Sorts chronologically, fetches Discount % from Google Sheets, applies exclusions)"]
    P2 --> P3["Phase 3: Credit Note Deductions<br/>(Matches CN ESR returns, flags partial return rows in Red)"]
    P3 --> P4["Phase 4: Consolidation & SAP B1 DTW Export<br/>(Builds ADD DIS in reports/, embeds visible Sheet, H, D tabs from Google Sheets)"]
    P4 --> P5["Phase 5: Validation & Email Notification<br/>(Verifies report integrity and sends email via SMTP/Outlook)"]
    P5 --> End([End Pipeline])
```

---

## 📸 Step-by-Step Steps Recorder Walkthrough

### Step 1: Triggering the Pipeline Execution
*   **User Action**: The Auto Parts Department Coordinator double-clicks the `run_all.bat` launcher in the root directory.
*   **System Action**: Cleans temporary working files (`.tmp_work`, stale processed files) and launches [src/fully_automated_bot.py](../src/fully_automated_bot.py).

**Screenshot**:
*(Screenshot reference: `terminal_run_screenshot.png` — `Execution logs showing successful pipeline run`)*

**Launcher Code Snippet (`run_all.bat`)**:
```batch
echo [1/1] Running End-to-End Pipeline (Download and Process)...
python "src\fully_automated_bot.py" %*
pause
```

---

### Step 2: Browser Setup and Portal Login
*   **User Action**: None (Automated).
*   **System Action**: Starts Selenium WebDriver with custom download directories and logs into the DSL MIS Portal.

**Key Code Snippet**:
```python
chrome_options = Options()
chrome_options.add_argument("--start-maximized")
prefs = {"download.default_directory": ABS_DOWNLOAD_DIR, "download.prompt_for_download": False}
chrome_options.add_experimental_option("prefs", prefs)

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
driver.get("https://oreport.dslreports.lk:8443/ords/r/mis/dsl-mis/login")
```

**Screenshot**:
*(Screenshot reference: `dsl_portal_login.png` — `DSL MIS Login Page Screenshot`)*

---

### Step 3: Navigating and Downloading Sales Details Raw Report
*   **User Action**: None (Automated).
*   **System Action**: Navigates to the "Invoice Wise Sales Details" report page. Selects department `Ekway`, sets the start/end dates to the previous month dynamically, and downloads `EKWAY_Sales_Raw.xlsx`.

**Screenshots**:

*(Screenshot reference: `dsl_portal_menu.png` — `DSL MIS Portal Main Menu page`)*

*(Screenshot reference: `dsl_portal_sales.png` — `DSL MIS Portal Invoice Wise Sales parameters and data table`)*


**APEX Selection Code Snippet**:
```python
# Set values using APEX API instantly
driver.execute_script(f"apex.item('P179_DEP').setValue('Ekway', null, true);")
driver.execute_script(f"apex.item('P179_STDATE').setValue('{START_DATE}');")
driver.execute_script(f"apex.item('P179_ENDATE').setValue('{END_DATE}');")
```

---

### Step 4: Navigating and Downloading Credit Notes Raw Report
*   **User Action**: None (Automated).
*   **System Action**: Redirects back to the APEX home page, navigates to "Credit Notes Detail Report - Dealer-Wise", sets parameters for `Ekway` and date range, and downloads `EKWAY_Credit_Notes_Raw.xlsx`.

**Screenshot**:
*(Screenshot reference: `dsl_portal_credit_notes.png` — `DSL MIS Portal Credit Notes Details parameter table`)*

---

### Step 5: Chronological Sorting, Brand Filtering & Pure Sales (`IN + CN`)
*   **User Action**: None (Automated).
*   **System Action**: Loads raw sales data into memory, sorts rows by `Docdate` oldest-to-newest, extracts `Doctype == "CN"` into `CN`, and keeps strictly `Doctype == "IN"` invoices for detail rows on `BI TVS`, `3BS`, and `WABCO` (no `CN` document numbers appear in the final report). Meanwhile, both `IN` and `CN` rows are summed per customer and brand group (`IN + CN` pure sales) to populate `TOTAL SALE` and evaluate the 100,000 threshold.

**Key Code Snippet**:
```python
# Date Sorting
data_rows.sort(key=lambda x: parse_date(x.get("Docdate")))

# Separation and Brand Filtering (IN-only for detail Docnums; IN + CN for pure brand sales totals)
allowed_brands = ["BI TVS", "DANA", "SVL", "SVL CLUTCH", "WABCO"]
brand_rows = [r for r in in_rows if r.get("Brand") in allowed_brands]
brand_sales_rows = [r for r in data_rows if r.get("Doctype") in ("IN", "CN") and r.get("Brand") in allowed_brands]
```

---

### Step 6: Checking Exclusions and Populating Exclusions Log (`NON ARCH` Sheet)
*   **User Action**: None (Automated).
*   **System Action**: Filters out excluded accounts. Accounts whose net (`IN + CN`) pure brand sales total is negative or under LKR 100,000, excluded customer codes (`ELCA10008`, `ELCA11384`, `ELCA11386`, `ELCA11404`), rep code `E31`, or invoices carrying an already-applied discount (`> 0%` other than `5%` or `7.5%`) are logged in `NON ARCH` (`CN`-only negative dealers with no `IN` rows do not appear in the final sheets).

**Key Exclusions Code Snippet**:
```python
if c_code in excluded_custs or rep == "E31":
    reason = "Excluded Customer/Rep"
elif cust_sales_totals.get((c_code, brand_group), 0.0) < 100000.0:
    reason = "Below Threshold"
elif disc_pct > 0.0 and disc_pct not in [5.0, 7.5]:
    reason = "Already Discounted"
```

---

### Step 7: Filtering credit note ESR returns
*   **User Action**: None (Automated).
*   **System Action**: Reads `EKWAY_Credit_Notes_Raw.xlsx`, filters rows where the customer reference starts with `"ESR"`, groups them by reference invoice, and generates a pivot lookup sheet `Sheet1` mapping invoice integers to their total return values.

---

### Step 8: Visible Excel Return Matching & VLOOKUP Deduction
*   **User Action**: Watch the Excel screen updates (live presentation).
*   **System Action**: Launches Microsoft Excel visibly. Maximizes the window view, activates the brand worksheets, selects matched invoices row-by-row, and writes the `VLOOKUP` formula into the `GROSS AMNT` cell to deduct return credits. It formats matched rows in red and gross balances in green bold.

**Screenshot**:
*(Screenshot reference: `bi_tvs_screenshot.png` — `Excel BI TVS Sheet highlighting matched return rows in red`)*

**Live Excel VLOOKUP & Window Maximize Code Snippets**:
```python
# Maximize Excel view
excel = win32com.client.Dispatch("Excel.Application")
excel.Visible = True
excel.WindowState = -4137 # xlMaximized

# Write VLOOKUP formula directly to Column J (GROSS AMNT)
ws.Cells(r, 10).Formula = f"=I{r}-VLOOKUP(D{r}, '[Ekway Credit Notes Details Processed.xlsx]Sheet1'!$A:$B, 2, FALSE)"
ws.Rows(r).Font.Color = 0x0000FF # Color whole row Red
ws.Cells(r, 10).Font.Color = 0x008000 # Color GROSS AMNT cell Green
ws.Cells(r, 10).Font.Bold = True
```

---

### Step 9: Isolating Fully Returned Invoices (`FULL GRN` Sheet)
*   **User Action**: Watch the sheet updates.
*   **System Action**: If an invoice's return credit equals or exceeds its gross amount, the system cuts the row from the brand sheet and appends it to the `FULL GRN` sheet.

**Screenshot**:
*(Screenshot reference: `full_grn_screenshot.png` — `Excel FULL GRN Sheet isolating 12 fully returned invoices`)*

---

### Step 10: Building Consolidated Sheet (`ADD DIS` Sheet)
*   **User Action**: Watch the sheets stack.
*   **System Action**: Creates the primary `ADD DIS` worksheet, copies the formatted brand blocks (BI TVS, 3BS, WABCO) sequentially, adjusts the Excel block sum formulas, and sets it as the active sheet with a red tab.

**Screenshot**:
*(Screenshot reference: `excel_real_screenshot.png` — `Excel ADD DIS worksheet showing real figures`)*

---

### Step 11: Auto-fitting Columns, Hiding Technical Sheets, Embedding SAP DTW (`Sheet`, `H`, `D`) & Final Save
*   **User Action**: The script finishes cleanly, and the coordinator opens the workbook from `reports/`.
*   **System Action**: Auto-fits column widths, hides the `11` supporting worksheets (`Ekway Sales Details`, `COPY`, `CN`, `BI TVS SALE`, `BI TVS`, `3BS SALE`, `3BS`, `WABCO SALE`, `WABCO`, `NON ARCH`, `FULL GRN`), saves **`reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`**, cleans `.tmp_work/`, and calls [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py) (via `ekway-bot@ekway-brand-dis-bot-514917.iam.gserviceaccount.com` on Google Sheet `1c0X36lEbGf8_0FLM3c37cKX-wgrRTeUasUwoYu9ED0w`) to insert visible **`Sheet`**, **`H`**, and **`D`** tabs directly after **`ADD DIS`** in the same workbook.

*   **Final Output File**:
    📁 `reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx` *(with visible sheets: `ADD DIS`, `Sheet`, `H`, `D`)*

---

### Step 12: Validation Guardrails & Email Notification
*   **User Action**: None (Automated).
*   **System Action**: Verifies that the processed Sales report and Credit Notes report are successfully generated and non-empty. If the final copy is generated and valid, the email notification is sent to `SALES_MANAGER_EMAIL`, `FINANCE_MANAGER_EMAIL`, and `FINANCE_DIRECTOR_EMAIL` (with `COORDINATOR_EMAIL` and `CREDIT_CONTROL_EMAIL` in `Cc`) via SMTP or Outlook. If any stage failed or the report is empty, the email is bypassed to prevent sending empty/invalid reports.

---

## 📈 Quality & Accuracy Controls
1.  **Exact Matching**: Checked against manual calculations cell-by-cell using `verify_equal.py`.
2.  **Visual Protection**: Cell scanning adjusts column widths dynamically based on formatted text lengths, preventing `###` clipping errors.
3.  **Audit Logs**: Timestamped progress logs are printed to console/terminal output via `log()`.
4.  **No Circular References**: Sum calculations are updated to write `0.0` if no rows are returned, completely resolving Excel circular reference warnings.

---

**Project By Ashen**

