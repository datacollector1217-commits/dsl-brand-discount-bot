# DSL Brand Discount Report Automation: Steps Recorder & Process Guide

This document presents a step-by-step walkthrough of the **DSL Brand Discount Report Automation** pipeline (`DSL - Auto Parts`), formatted as a "Steps Recorder" layout. It includes flowcharts, live code snippets, and walkthrough references covering portal extraction, per-brand workbook generation, strict no-fallback Google Sheets master lookups, and SAP Business One DTW output.

---

## 📌 Context and Responsibilities
*   **Prepared by**: Auto Parts Department Coordinator
*   **Delivered to**: Credit Department
*   **Department**: `DSL - Auto Parts` (`value="Spares"`, tag `"DSL"`)
*   **Master Sheet**: `DSL SAP B1 MASTER DATA` (`19YCzbhqUQ1mUV0nXEq4H6sYHPFaUYDWs0ZpRJgw2PEc`)
*   **Active Brand Groups (Live from `BRAND_MASTER`)**: `GABRIEL`, `GOGO`, `KLN FILTERS` *(excludes `KLN`)*, `LEYPARTS` *(tiered `BRAND_TIERS`: `25,000 -> 10%`, `200,000 -> 15%` net of `5%/10%`)*, `LUK`, `LUMAX`, `MERITOR` (`MERITOR` + `MERITOR CLUTCH`), `RDH`

---

## 🔄 End-to-End Execution Flowchart

```mermaid
flowchart TD
    Start([Start Pipeline]) --> P1["Phase 1: Raw Data Acquisition<br/>(Downloads DSL Sales & CN into .tmp_work via Selenium)"]
    P1 --> P2["Phase 2: Credit Note Filtering<br/>(Filters DSR & ESR returns, builds shared Sheet1 lookup)"]
    P2 --> P3["Phase 3: Single-Pass Raw Load & Live Master Validation<br/>(Reads Google Sheets, enforces strict no-fallback guardrails)"]
    P3 --> P4["Phase 4: Per-Brand Sales, Exclusions & Return Deductions<br/>(Builds lightweight workbooks for each active BRAND_MASTER group)"]
    P4 --> P5["Phase 5: SAP B1 DTW Export<br/>(Embeds visible Sheet, 218-col H & 171-col D with per-brand Warehouse S03/S04)"]
    P5 --> P6["Phase 6: Cleanup & Email Notification<br/>(Cleans .tmp_work and dispatches finalized report)"]
    P6 --> End([End Pipeline])
```

---

## 📸 Step-by-Step Steps Recorder Walkthrough

### Step 1: Triggering the Pipeline Execution
*   **User Action**: The Auto Parts Department Coordinator double-clicks `run_all.bat` (or runs `python src/fully_automated_bot.py --month 10 --year 2026`).
*   **System Action**: Cleans temporary working files (`.tmp_work`) and launches [src/fully_automated_bot.py](../src/fully_automated_bot.py).

**Screenshot**:
*(Screenshot reference: `terminal_run_screenshot.png` — `Execution logs showing successful pipeline run`)*

**Launcher Code Snippet (`run_all.bat`)**:
```batch
echo [1/1] Running End-to-End Pipeline (Download and Process)...
python "src\fully_automated_bot.py" %*
pause
```

---

### Step 2: Browser Setup and DSL MIS Portal Login
*   **User Action**: None (Automated, headless by default; pass `--headful` to watch visibly).
*   **System Action**: Starts Selenium Chrome WebDriver with custom download directory `.tmp_work\Temp_Downloads` and logs into the DSL MIS Portal.

**Key Code Snippet**:
```python
chrome_options = Options()
if headless:
    chrome_options.add_argument("--headless=new")
chrome_options.add_argument("--start-maximized")
prefs = {"download.default_directory": ABS_DOWNLOAD_DIR, "download.prompt_for_download": False}
chrome_options.add_experimental_option("prefs", prefs)

driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=chrome_options)
driver.get("https://oreport.dslreports.lk:8443/ords/r/mis/dsl-mis/login")
```

**Screenshot**:
*(Screenshot reference: `dsl_portal_login.png` — `DSL MIS Login Page Screenshot`)*

---

### Step 3: Navigating and Downloading DSL Sales Details Raw Report
*   **User Action**: None (Automated).
*   **System Action**: Navigates to **"Invoice Wise Sales Details"**, selects **`DSL - Auto Parts`** (`value="Spares"`), sets start/end dates dynamically to the previous month (or `--month`/`--year`), and saves `DSL_Sales_Raw.xlsx` (`DSL Sales Details - Spares`).

**Screenshots**:

*(Screenshot reference: `dsl_portal_menu.png` — `DSL MIS Portal Main Menu page`)*

*(Screenshot reference: `dsl_portal_sales.png` — `DSL MIS Portal Invoice Wise Sales parameters and data table`)*

**APEX Selection Code Snippet**:
```python
DEPARTMENTS = [{"name": "DSL - Auto Parts", "tag": "DSL", "value": "Spares"}]
_set_apex_select_value(driver, "P179_DEP", "Spares", "DSL - Auto Parts")
driver.execute_script(f"apex.item('P179_STDATE').setValue('{START_DATE}');")
driver.execute_script(f"apex.item('P179_ENDATE').setValue('{END_DATE}');")
```

---

### Step 4: Navigating and Downloading DSL Credit Notes Raw Report
*   **User Action**: None (Automated).
*   **System Action**: Returns to the APEX home page, opens **"Credit Notes Detail Report - Dealer-Wise"**, selects **`DSL - Auto Parts`** (`value="Spares"`) with the same date range, and saves `DSL_Credit_Notes_Raw.xlsx`.

**Screenshot**:
*(Screenshot reference: `dsl_portal_credit_notes.png` — `DSL MIS Portal Credit Notes Details parameter table`)*

---

### Step 5: Filtering Credit Notes (`DSR` / `ESR`) Once for All Brands
*   **User Action**: None (Automated).
*   **System Action**: Reads `DSL_Credit_Notes_Raw.xlsx` (`DSL Sales Return Details - Spar`), retains rows where `CUS. REF. NO.` starts with **`"DSR"`** or **`"ESR"`**, resizes table `dsl_sales_return_details_spar`, and builds a shared pivot summary (`Sheet1`) mapping each `REFERENCE INVOICE` to its summed return value.

---

### Step 6: Loading Live Google Sheets Master Data & Strict No-Fallback Check
*   **User Action**: None (Automated).
*   **System Action**: Fetches `SPO_CODES`, `BRAND_MASTER` (including `Discount %`, `Min Sales Threshold`, and per-brand `Warehouse Code` `S03`/`S04`), `EXCLUDED_CUSTOMERS`, `EXCLUDED_SPO`, `SETTINGS` (`CASH_DISCOUNT_RATES = NONE`), and `SAP_SETTINGS` from Google Sheet `19YCzbhqUQ1mUV0nXEq4H6sYHPFaUYDWs0ZpRJgw2PEc`.
*   **Hard Abort Rule**: Immediately raises `ValueError` and stops the run if `WAREHOUSE_CODE` or `COSTING_CODE_5` is set in `SAP_SETTINGS`, if any target brand lacks `Warehouse Code`, `Discount %`, or `Min Sales Threshold` in `BRAND_MASTER`, or if `EXCLUDED_CUSTOMERS`/`EXCLUDED_SPO` tabs are missing.

---

### Step 7: Single-Pass Raw Load & Per-Brand Lightweight Extraction
*   **User Action**: None (Automated).
*   **System Action**: Loads `DSL Sales Details - Spares` into memory **once**, normalizes DSL column headers (`Cus. code`→`Cus.code`, `Rep.`→`Rep`, `Line Amount Without VAT.`→`Lineamntwithoutvat`, `Line VAT. Amnt.`→`Line Vat Amnt`, `Line Amount With VAT`→`Lineamntwithvat`), and extracts each configured brand group into its own fresh workbook (~130 KB–460 KB):
    *   `GABRIEL` (`75,000` / `5%` / `S03`)
    *   `GOGO` (`75,000` / `10%` / `S03`)
    *   `KLN FILTERS` (`10,000` / `5%` / `S04` — strictly `KLN FILTERS` only, excluding raw brand `KLN`)
    *   `LUK` (`LUK CLUTCH D/C`, `100,000` / `10%` / `S03`)
    *   `LUMAX` (`50,000` / `5%` / `S03`)
    *   `MERITOR` (`MERITOR` + `MERITOR CLUTCH` combined, `100,000` / `5%` / `S03`, 13th green `BRAND` column)
    *   `RDH` (`50,000` / `5%` / `S03`)
    *   `LEYPARTS` (`TIERED` via `BRAND_TIERS`: `25,000+` -> `10%`, `200,000+` -> `15%`, net of allowed `5%`/`10%` invoice discounts / `S03`)

**Key Code Snippet (100% Live from Google Sheets `BRAND_MASTER`)**:
```python
report_rules = _load_google_report_rules()  # Loads brand_groups, brand_warehouses, multi_brand_groups live
for group_tuple in report_rules["brand_groups"]:
    prefix = group_tuple[0]
    ...
```

---

### Step 8: Enforcing Exclusion Priority & Populating `NON ARCH`
*   **User Action**: None (Automated).
*   **System Action**: Evaluates every `Doctype == "IN"` invoice in strict priority order using live reasons from Google Sheets and net (`IN + CN`) pure brand sales for the threshold check:

**Key Exclusions Code Snippet**:
```python
if c_code in excluded_custs:
    reason = excluded_cust_reasons.get(c_code, "Excluded Customer")
elif rep in excluded_reps:
    reason = excluded_rep_reasons.get(rep, "Excluded SPO")
elif disc_pct > 0.0 and disc_pct not in cash_discount_rates:
    reason = "Already Discounted"
elif disc_pct < 0.0:
    reason = "Negative Discount"
elif clean_total_sale < brand_min_threshold:
    reason = "Below Threshold"
```
*(Because `EXCLUDED_SPO` is checked before `Discount% < 0`, excluded rep `A103` is always labeled `Excluded SPO` rather than `Negative Discount`. Because `CASH_DISCOUNT_RATES` is `NONE`, already-discounted invoices such as `5%` are excluded as `Already Discounted`.)*

---

### Step 9: Applying Return Deductions (`Sheet1`) & Isolating `FULL GRN`
*   **User Action**: None (Automated in pure Python via `openpyxl`, no Excel COM required).
*   **System Action**:
    *   Matches `Docnum` against `Sheet1` from Step 5.
    *   **Partial Returns (`GROSS AMNT - CN_Value > 0`)**: Keeps row on brand sheet, updates `GROSS AMNT` to remaining balance, formats row text **Red** (`#FF0000`), formats `GROSS AMNT` **Green** (`#008000`), and recalculates `ADD VALUE` (`=J{row}*K{row}`).
    *   **Full / Over-Returns (`GROSS AMNT - CN_Value <= 0`)**: Removes row from brand sheet and appends it to hidden `FULL GRN` with remaining return credit recorded.

**Screenshots (Illustrative Output Layout)**:
*(Screenshot reference: `bi_tvs_screenshot.png` — `Brand detail sheet highlighting matched partial return rows in red`)*

*(Screenshot reference: `full_grn_screenshot.png` — `FULL GRN sheet isolating fully returned invoices`)*

---

### Step 10: Finalizing Main `<BRAND>` Sheet, Hiding Supporting Tabs & Saving Per-Brand Workbooks
*   **User Action**: None (Automated).
*   **System Action**: Keeps each brand's own detail sheet (`<BRAND>`, e.g. `GOGO`, `KLN FILTERS`, `MERITOR`) as the single visible main report tab (Red tab `#FF0000`, active sheet focused on `A1`, no duplicate `ADD DIS` tab), auto-fits column widths, hides all **6** supporting tabs (`DSL Sales Details - Spares`, `COPY`, `CN`, `<BRAND> SALE`, `NON ARCH`, `FULL GRN`), and saves each report to `reports\<Brand Name> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`.

**Screenshot (Illustrative Main Report Layout)**:
*(Screenshot reference: `excel_real_screenshot.png` — `Main discount worksheet showing formatted figures`)*

---

### Step 11: Embedding SAP B1 DTW Upload Tabs (`Sheet`, `H`, `D`)
*   **User Action**: Open the finished brand workbooks in `reports/`.
*   **System Action**: Calls [src/convert_to_sap_dtw.py](../src/convert_to_sap_dtw.py) (`append_sap_dtw_sheets_to_workbook(..., insert_after=prefix)`) on each brand report to insert:
    *   **`Sheet`** (Visible): Working lookup table (`freeze_panes = "A2"`).
    *   **`H`** (Visible): 218-column `ORIN` header template (`Series = 113`, `NumAtCard = <Docnum> <pct>%  ADD BRAND WISE <MONTH>`, `SalesPersonCode` from `SPO_CODES`).
    *   **`D`** (Visible): 171-column `RIN1` lines template (`UnitPrice = ADD VALUE / 1.18`, `TaxCode = VAT18`, `COGSCostingCode3 = D03`, `COGSCostingCode4` mapped `DSCA`→`DSA`/`DSCE`→`DSE`/`DSCT`→`DST`, and both `WarehouseCode` and `COGSCostingCode5` set strictly from each brand's `BRAND_MASTER` Column I: `S04` for `KLN FILTERS`, `S03` for `GABRIEL`/`GOGO`/`LEYPARTS`/`LUK`/`LUMAX`/`MERITOR`/`RDH`).

*   **Final Output Files (`reports/`)**:
    *   📁 `reports\GABRIEL - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\GOGO - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\KLN FILTERS - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\LEYPARTS - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\LUK - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\LUMAX - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\MERITOR - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *   📁 `reports\RDH - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`
    *(Each workbook shows exactly 4 visible tabs: `<BRAND>`, `Sheet`, `H`, `D` — zero duplicate `ADD DIS` sheet.)*

---

### Step 12: Workspace Cleanup & Email Notification
*   **User Action**: None (Automated).
*   **System Action**: Removes `.tmp_work/` after all brand workbooks pass validation, then dispatches the email notification via SMTP or Outlook to configured recipients (`To` / `Cc`). If any stage fails or aborts on a missing master field, email dispatch is bypassed.

---

## ⏱️ Observed Execution Timing (Off-Peak MIS Portal)
*Measured on GitHub Actions (`ubuntu-latest`, 8 active brand groups including tiered `LEYPARTS`) during **off-peak MIS portal hours** (non-peak usage). Running during peak office hours may increase MIS portal query/download time; the monthly Apps Script trigger ([scripts/dsl_monthly_trigger.gs](../scripts/dsl_monthly_trigger.gs)) fires at **exact 7:45 AM IST** on the 1st of every month so finalized emails arrive around **~7:49 AM IST**.*

| Pipeline Phase | Duration | Breakdown |
| :--- | ---: | :--- |
| **MIS Portal Download** | **1m 48s (108s)** | Chrome/login/nav `22s` + Sales (`DSL_Sales_Raw.xlsx`) `73s` (`30s` refresh + `43s` export) + Credit Notes (`DSL_Credit_Notes_Raw.xlsx`) `13s` (`4s` refresh + `9s` export) |
| **Google Sheets & Credit Notes Processing** | **21s** | Live Google Sheets rules `1s` + `DSR`/`ESR` filtering & `Sheet1` pivot `20s` |
| **8 Brand Reports & SAP B1 DTW Embedding** | **56s** | Single-pass raw load + per-brand processing, returns & `Sheet`/`H`/`D` tabs |
| **Cleanup & Email Dispatch** | **15s** | `.tmp_work/` cleanup + HTML summary aggregation + SMTP send (`8` attachments) |
| **Total Script Runtime** | **3m 20s (200s)** | **~3m 50s total GitHub Actions job** (including runner setup, `pip install` & artifact upload) |

---

## 📈 Quality & Accuracy Controls
1.  **Zero-Fallback Guardrails**: Aborts immediately on missing `BRAND_MASTER` warehouse/discount/threshold values or disallowed global fallback entries in `SAP_SETTINGS`.
2.  **Live Master Audit**: Run `python src/convert_to_sap_dtw.py --test-sheets` anytime to verify Google Sheets connectivity and schema integrity.
3.  **Visual Protection**: Formatted text-length autofit eliminates `###` clipping across all worksheets.
4.  **No Circular References**: Empty `FULL GRN` tables write `0.0` instead of invalid `=SUM(L4:L3)` formulas.

---

**Project By Ashen**
