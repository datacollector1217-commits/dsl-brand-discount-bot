# Ekway Brandwise Discount Report Automation: Steps Recorder & Process Guide

This document presents a step-by-step walkthrough of the **Ekway Brandwise Discount Report Automation** pipeline, formatted as a "Steps Recorder" layout. It includes structural flowcharts, code snippets, and embedded screenshots capturing the live process in action.

---

## 📌 Context and Responsibilities
*   **Prepared by**: Auto Parts Department Coordinator
*   **Delivered to**: Finance Department / Finance Director
*   **Baseline Period**: MAY 2026

---

## 🔄 End-to-End Execution Flowchart

```mermaid
flowchart TD
    Start([Start Pipeline]) --> P1["Phase 1: Raw Data Acquisition<br/>(Downloads Sales & CN reports via Selenium)"]
    P1 --> P2["Phase 2: Sales Processing & Grouping<br/>(Sorts chronologically, filters brands, applies exclusions)"]
    P2 --> P3["Phase 3: Credit Note Deductions<br/>(Matches CN via Excel VLOOKUP, flags return rows in Red)"]
    P3 --> P4["Phase 4: Consolidation & Export<br/>(Builds active ADD DIS sheet, AutoFits, hides tech sheets)"]
    P4 --> P5["Phase 5: Validation & Email Notification<br/>(Verifies report integrity and sends email via SMTP/Outlook)"]
    P5 --> End([End Pipeline])
```

---

## 📸 Step-by-Step Steps Recorder Walkthrough

### Step 1: Triggering the Pipeline Execution
*   **User Action**: The Auto Parts Department Coordinator double-clicks the `run_all.bat` (headless background schedule) or `run_headmode.bat` (visible presentation run) launcher in the root directory.
*   **System Action**: Cleans up previous month's processed reports, reads base paths, and launches the python automation process.

**Screenshot**:
![Execution logs showing successful pipeline run](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/terminal_run_screenshot.png)

**Launcher Code Snippet (`run_headmode.bat`)**:
```batch
echo [1/1] Running Visible Pipeline (Chrome + Desktop Excel)...
python "headmode_bot.py"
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
![DSL MIS Login Page Screenshot](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/dsl_portal_login.png)

---

### Step 3: Navigating and Downloading Sales Details Raw Report
*   **User Action**: None (Automated).
*   **System Action**: Navigates to the "Invoice Wise Sales Details" report page. Selects department `Ekway`, sets the start/end dates to the previous month dynamically, and downloads `EKWAY_Sales_Raw.xlsx`.

**Screenshots**:

![DSL MIS Portal Main Menu page](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/dsl_portal_menu.png)

![DSL MIS Portal Invoice Wise Sales parameters and data table](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/dsl_portal_sales.png)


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
![DSL MIS Portal Credit Notes Details parameter table](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/dsl_portal_credit_notes.png)

---

### Step 5: Chronological Sorting, Brand Filtering & Block Layout
*   **User Action**: None (Automated).
*   **System Action**: Loads the raw sales data into memory, sorts the rows by `Docdate` from oldest to newest, extracts Credit Notes to sheet `CN`, and groups sales invoices into 3 distinct brand sheets (`BI TVS`, `3BS`, `WABCO`).

**Key Code Snippet**:
```python
# Date Sorting
data_rows.sort(key=lambda x: parse_date(x.get("Docdate")))

# Separation and Brand Filtering
allowed_brands = ["BI TVS", "DANA", "SVL", "SVL CLUTCH", "WABCO"]
brand_rows = [r for r in data_rows if r.get("Doctype") == "IN" and r.get("Brand") in allowed_brands]
```

---

### Step 6: Checking Exclusions and Populating Exclusions Log (`NON ARCH` Sheet)
*   **User Action**: None (Automated).
*   **System Action**: Filters out excluded accounts. Accounts with total brand sales under LKR 100,000, excluded customer codes (`ELCA10008`, `ELCA11384`, `ELCA11386`, `ELCA11404`), rep code `E31`, or invoices carrying an existing 10% discount are logged in `NON ARCH`.

**Key Exclusions Code Snippet**:
```python
if c_code in excluded_custs or rep == "E31":
    reason = "Excluded Customer/Rep"
elif cust_sales_totals.get((c_code, brand_group), 0.0) < 100000.0:
    reason = "Below Threshold"
elif disc_pct == 10.0:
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
![Excel BI TVS Sheet highlighting matched return rows in red](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/bi_tvs_screenshot.png)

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
![Excel FULL GRN Sheet isolating 12 fully returned invoices](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/full_grn_screenshot.png)

---

### Step 10: Building Consolidated Sheet (`ADD DIS` Sheet)
*   **User Action**: Watch the sheets stack.
*   **System Action**: Creates the primary `ADD DIS` worksheet, copies the formatted brand blocks (BI TVS, 3BS, WABCO) sequentially, adjusts the Excel block sum formulas, and sets it as the active sheet with a red tab.

**Screenshot**:
![Excel ADD DIS worksheet showing real figures](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/excel_real_screenshot.png)

---

### Step 11: Auto-fitting Columns, Hiding technical sheets & Final Save
*   **User Action**: The script closes, and the coordinator has the report.
*   **System Action**: Traverses each worksheet, runs standard `AutoFit` commands on columns, hides working sheets (`CN`, `COPY`, `NON ARCH`), saves the file, and exits the Excel application process.

*   **Final Output File**:
    📁 `EKWAY - BRANDWISE DISCOUNT REPORT - MAY 2026.xlsx`

---

### Step 12: Validation Guardrails & Email Notification
*   **User Action**: None (Automated).
*   **System Action**: Verifies that the processed Sales report and Credit Notes report are successfully generated and non-empty. If the final copy is generated and valid, the email notification is sent to the coordinator and sales manager via SMTP or Outlook. If any stage failed or the report is empty, the email is bypassed to prevent sending empty/invalid reports.

---

## 📈 Quality & Accuracy Controls
1.  **Exact Matching**: Checked against manual calculations cell-by-cell using `verify_equal.py`.
2.  **Visual Protection**: Cell scanning adjusts column widths dynamically based on formatted text lengths, preventing `###` clipping errors.
3.  **Audit Logs**: Active logging is recorded to `execution_log.txt` with timestamps.
4.  **No Circular References**: Sum calculations are updated to write `0.0` if no rows are returned, completely resolving Excel circular reference warnings.

---

**Project By Ashen**

