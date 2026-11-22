# DSL Brand Discount Report Automation: Complete Process Guide

This comprehensive guide documents the end-to-end automation pipeline for the **DSL Brand Discount Report** (`DSL - Auto Parts`). This system is prepared by the **Auto Parts Department Coordinator** and delivered to the **Credit Department** with ready-to-upload **SAP Business One DTW** templates embedded in every brand workbook.

---

## 📌 Executive Summary & Business Flow

The monthly discount calculation process fetches raw **DSL - Auto Parts** sales and credit notes data from the DSL MIS Portal, filters and processes each configured brand group into its own lightweight workbook, enforces live Google Sheets master rules and exclusions, deducts customer sales returns (`DSR` / `ESR` Credit Notes), formats presentation-ready `ADD DIS` sheets, and embeds **SAP Business One DTW** (`Sheet`, `H`, `D`) upload sheets.

Previously, this process was performed manually across multiple brands, requiring 30–60+ minutes of filtering, pivot lookups, return matching, and DTW formatting. Now, it runs end-to-end via a single execution with strict validation guardrails and zero silent fallbacks.

### 🔄 Workflow Overview Diagram

```mermaid
graph TD
    A[Auto Parts Coordinator] -->|Double-Click| B(run_all.bat)
    B --> C[Selenium Web Downloader]
    C -->|Login & Select DSL - Auto Parts| D{DSL MIS Portal}
    D -->|Download Sales & CN| E[Temp Raw Files in .tmp_work]
    E --> F[Credit Notes Processor Level 2.1]
    F -->|Filter DSR & ESR, Sum by Ref Inv| G[Shared Return Lookup Table]
    E --> H[Preload DSL Sales Once in Memory]
    H -->|Live Google Sheets Master Data| I[Per-Brand Sales Processor Level 1]
    I & G --> J[Per-Brand Returns Engine Level 2.2]
    J -->|Apply Deductions, FULL GRN & Build ADD DIS| K["reports/<BRAND> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx"]
    K --> L[SAP B1 DTW Converter]
    L -->|Live SPO_CODES, BRAND_MASTER & Per-Brand Warehouse| M[Embed Visible Sheet, H, D]
    M -->|Email via SMTP / Outlook| N[Credit Department]
```

---

## 🛠️ System Prerequisites & Setup

To run the automation pipeline on any Windows workstation, ensure the following are set up:

### 1. Software Requirements
*   **Python 3.11+** (Ensure it is added to the system `PATH` during installation).
*   **Google Chrome** browser.

### 2. Python Library Dependencies
Install the required libraries from [requirements.txt](../requirements.txt):
```bash
pip install -r requirements.txt
```
*(Includes `pandas`, `openpyxl`, `matplotlib`, `selenium`, `webdriver-manager`, `google-auth`, and `requests`.)*

### 3. Google Sheets Master Data Access (`DSL SAP B1 MASTER DATA`)
*   **Master Spreadsheet:** `DSL SAP B1 MASTER DATA` (`19YCzbhqUQ1mUV0nXEq4H6sYHPFaUYDWs0ZpRJgw2PEc`, owned by `reportsautoparts@gmail.com`), containing 6 live configuration tabs:
    *   **`SPO_CODES`**: 166 active DSL Sales Employees (`A01`–`A133`, `B11`–`B43`, `BS1`–`BS9`, `EV1`–`EVW`, `T01`–`T51`, `S0G`, `S0T`, `S0B`, `S01`, `SBS`, `SOI` mapped to SAP `SlpCode` `601`–`836`).
    *   **`BRAND_MASTER`**: 161 active DSL brands defining `ItemCode` (`DSAS20xxx` / `DSES20xxx` / `DSTS20xxx`), `Brand Costing Code` (`B001`–`B338`), Column B (`Report Aliases` — optional report name / multi-brand grouping key such as `LUK` or `MERITOR`), Column G (`Discount %` — flat percentage or `TIERED`), Column H (`Min Sales Threshold`), and Column I (per-brand destination **`Warehouse Code`**: `S03` or `S04`). Any active brand with `Discount %` and `Min Sales Threshold` populated automatically runs with **zero Python edits**.
    *   **`BRAND_TIERS`**: Optional master sheet defining tiered net-sales brackets (`Min Net Sales`, `Target Discount %`) and per-brand invoice-discount netting (`Net Existing Disc = Y/N`, `Allowed Invoice Disc %`) for brands configured with `Discount % = TIERED` in `BRAND_MASTER` (currently `LEYPARTS`: `25,000+` -> `10%`, `200,000+` -> `15%`, net of `5%`/`10%` invoice discounts).
    *   **`EXCLUDED_CUSTOMERS`**: 18 active `DSCA...` customer codes (including retail/wholesale 221 & 273 VAT/non-VAT accounts such as `DSCA14151`–`DSCA14154`, `DSCA14189`–`DSCA14190`, `DSCA12644`, etc.) with `Active = Y/N` and a live **`Reason`** column.
    *   **`EXCLUDED_SPO`**: Excluded Sales Employees (currently `A103` — *Danushaka Saman Kumara -A103*) with `Active = Y/N` and a live **`Reason`** column (`Excluded SPO`).
    *   **`SETTINGS`**: Global calculation controls (`CASH_DISCOUNT_RATES = NONE` so no global 5%/7.5% cash discount gross-up is applied on flat DSL brands).
    *   **`SAP_SETTINGS`**: Global SAP B1 DTW parameters (`VAT_PERCENT = 18%`, `DOC_TYPE = dDocument_Items`, `COMMENTS = CREDIT NOTE - ADDITIONAL DISCOUNTS`, `SAP_SERIES = 113`, `TAX_CODE = VAT18`, `COSTING_CODE_3 = D03`, `NUM_AT_CARD_TAG = ADD BRAND WISE`). **`WAREHOUSE_CODE` and `COSTING_CODE_5` rows are intentionally absent** under the strict no-fallback policy.
*   **Service Account Authentication:** Shared with **`dsl-bot@dsl-brand-discounts-automation.iam.gserviceaccount.com`**.
    *   **Local runs:** Uses `config/service_account.json`.
    *   **GitHub Actions:** Uses the `GOOGLE_SERVICE_ACCOUNT_JSON` repository secret.

### 4. Configured Active DSL Brand Groups (Live from Google Sheets `BRAND_MASTER`)
Each active brand group below (automatically discovered from `BRAND_MASTER` rows with `Discount %` and `Min Sales Threshold` populated) is generated as its own standalone workbook in `reports/`. Note that **`KLN FILTERS`** is used exclusively (raw brand `KLN` is a separate brand and is excluded):

| Output Report Brand | Raw Brand(s) Included | SAP `ItemCode` | Costing Code (`CogsOcrCo`) | Min Net Sales (LKR) | Discount % | Destination Warehouse & `CogsOcrCo5` |
| :--- | :--- | :--- | :--- | ---: | ---: | :--- |
| **`GABRIEL`** | `GABRIEL` | `DSAS20461` | `B100` | `75,000` | `5%` | `S03` |
| **`GOGO`** | `GOGO` | `DSAS20546` | `B103` | `75,000` | `10%` | `S03` |
| **`KLN FILTERS`** | `KLN FILTERS` *(only; excludes `KLN`)* | `DSAS20456` | `B107` | `10,000` | `5%` | `S04` |
| **`LEYPARTS`** *(tiered)* | `LEYPARTS` | `DSAS20697` | `B146` | `25,000` / `200,000` | `TIERED` (`10%` / `15%` net `5%, 10`) | `S03` |
| **`LUK`** | `LUK CLUTCH D/C` (alias `LUK`) | `DSAS20686` | `B147` | `100,000` | `10%` | `S03` |
| **`LUMAX`** | `LUMAX` | `DSAS20635` | `B148` | `50,000` | `5%` | `S03` |
| **`MERITOR`** *(combined)* | `MERITOR` + `MERITOR CLUTCH` | `DSAS20624` / `DSAS20913` | `B150` / `B245` | `100,000` *(combined)* | `5%` | `S03` |
| **`RDH`** | `RDH` | `DSAS20629` | `B152` | `50,000` | `5%` | `S03` |

### 5. File Directory Structure
The system files are organized as follows:
```text
C:\Users\USER\Desktop\BRAND DISCOUNT BOT - DSL\
├── run_all.bat                   # Double-clickable runner for automated bot
├── requirements.txt              # Python dependencies list
├── convert_to_sap_dtw.py         # Root CLI shim for SAP B1 DTW converter
├── src/                          # Automation source code
│   ├── __init__.py
│   ├── fully_automated_bot.py    # Unified pipeline orchestrator (per-brand extraction)
│   └── convert_to_sap_dtw.py     # Google Sheets & SAP B1 DTW sheet builder (no-fallback)
├── assets/
│   └── dsl_logo.png              # Inline DSL email branding logo
├── config/
│   └── service_account.json      # Google Sheets service account credentials
├── docs/                         # Guides, presentations, and walkthrough docs
├── reports/                      # Final per-brand monthly workbooks (ADD DIS, Sheet, H, D)
├── Sales_Raw_Data/               # Optional saved raw files (--download-only)
├── archive/
│   └── sap_b1_master_data.xlsx   # Offline DSL master data backup
├── Study Material/               # Detailed process documentation & reference files
└── GitHub/                       # Production repository copy
    ├── requirements.txt
    ├── .gitignore
    ├── .env.example
    ├── src/
    │   ├── __init__.py
    │   ├── fully_automated_bot.py
    │   └── convert_to_sap_dtw.py
    ├── assets/
    │   └── dsl_logo.png
    ├── docs/
    ├── Study Material/
    └── .github/workflows/pipeline.yml
```

---

## ⚙️ The End-to-End Automation Pipeline

When `run_all.bat` is executed, [src/fully_automated_bot.py](../src/fully_automated_bot.py) orchestrates all stages sequentially:

### Stage 1: Web Data Extraction (Selenium Downloader)
1. Launches a headless Chrome browser instance (pass `--headful` to observe Chrome visibly).
2. Logs into the DSL MIS Portal (`https://oreport.dslreports.lk:8443/ords/r/mis/dsl-mis/login`).
3. Dynamically calculates the **previous month's date range** (e.g., running in November selects `01/10/26` to `31/10/26`; optional `--month` / `--year` CLI overrides are supported).
4. Navigates to the **Invoice Wise Sales Details** report, selects department **`DSL - Auto Parts`** (`value="Spares"`, tag `"DSL"`), filters by date, and downloads the raw sales spreadsheet as `DSL_Sales_Raw.xlsx`.
5. Navigates to the **Credit Notes Detail Report - Dealer-Wise**, applies the same department and date filters, and downloads the raw credit notes spreadsheet as `DSL_Credit_Notes_Raw.xlsx`.
6. Places downloads inside `.tmp_work/Temp_Downloads` and `.tmp_work/Sales_Raw_Data` (or copies them to `Sales_Raw_Data/` and exits if `--download-only` is passed).

### Stage 2: Credit Notes Filtering (Level 2 Part 1 — Shared Across All Brands)
1. Loads `DSL_Credit_Notes_Raw.xlsx` (sheet `DSL Sales Return Details - Spar`).
2. Filters for return references where `CUS. REF. NO.` starts with **`"DSR"`** (DSL Sales Return) or **`"ESR"`** (case-insensitive).
3. Sorts the retained return rows ascending, updates the native Excel Table object `dsl_sales_return_details_spar`, groups returns by `REFERENCE INVOICE`, and builds the shared lookup sheet (`Sheet1`) mapping each invoice number to its summed `LINE AMT. WITH VAT.`.

### Stage 3: Single-Pass Raw Load & Per-Brand Sales Processing (Level 1)
1. Loads live master data once from Google Sheets (`BRAND_MASTER`, `BRAND_TIERS`, `EXCLUDED_CUSTOMERS`, `EXCLUDED_SPO`, `SETTINGS`, `SAP_SETTINGS`) and immediately enforces the **strict no-fallback checks**.
2. Reads the full raw sheet **`DSL Sales Details - Spares`** into memory **once** and normalizes DSL column headers (`Cus. code`→`Cus.code`, `Rep.`→`Rep`, `Line Amount Without VAT.`→`Lineamntwithoutvat`, `Line VAT. Amnt.`→`Line Vat Amnt`, `Line Amount With VAT`→`Lineamntwithvat`).
3. Loops over each active brand group loaded live from Google Sheets `BRAND_MASTER` (`GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, `RDH`) and creates a **fresh, lightweight workbook** containing only that brand group's raw rows (~130 KB–460 KB instead of duplicating ~80,000 raw rows into every file):
   *   Sorts the brand group's rows **chronologically by `Docdate`** (oldest to newest).
   *   Separates Credit Notes (`Doctype == "CN"`) into the hidden `CN` sheet and keeps strictly Sales Invoices (`Doctype == "IN"`) for detail sheets (`COPY`, `<BRAND>`, `ADD DIS`, `NON ARCH`) — **no `CN` document numbers appear in the final discount table**.
   *   Combines `MERITOR` + `MERITOR CLUTCH` into a single **`MERITOR`** group (`MULTI_BRAND_GROUPS`) so combined net sales count together toward the `100,000` threshold, adding a 13th `BRAND` column (Column M, light green fill `#C1F0C8`) to distinguish each invoice's exact sub-brand.
   *   Calculates each customer's **net ("pure") brand sales** (`IN + CN` sum of `Lineamntwithvat`) into `<BRAND> SALE` and writes it to Column B (`TOTAL SALE`).
   *   Applies the strict **5-tier exclusion order** (using live Google Sheets reasons) and routes excluded `IN` rows to `NON ARCH`.
   *   Writes dynamic `GROSS AMNT` and `ADD VALUE` (`=J{row}*K{row}`) formulas using each brand's exact `Discount %` from `BRAND_MASTER` Column G — or `BRAND_TIERS` brackets + invoice-discount netting (`=I{row}/(100-disc)*100`, `target - disc%`) for `TIERED` brands such as `LEYPARTS`.

### Stage 4: Returns & GRN Application (Level 2 Part 2)
1. Matches invoice numbers (`Docnum`) on each brand detail sheet against the shared return lookup table (`Sheet1`).
2. **Partial Returns** (`GROSS AMNT - CN_Value > 0`):
   *   The row remains on the brand sheet with `GROSS AMNT` reduced to `GROSS AMNT - CN_Value`.
   *   The entire row text is colored **Red** (`#FF0000`) and the updated `GROSS AMNT` cell is colored **Green** (`#008000`).
   *   The `ADD VALUE` formula `=J{row}*K{row}` recalculates automatically.
3. **Full / Over-Returns** (`GROSS AMNT - CN_Value <= 0`):
   *   The row is removed from the brand sheet and appended to the hidden **`FULL GRN`** sheet with the remaining return credit recorded in `GROSS AMNT`.
4. Rebuilds the **Grand Total** rows (yellow fill `#FFFF00`) with safe empty-state handling (`0.0` if 0 rows) to prevent circular references.

### Stage 5: Final Visibility & Per-Brand Save
1. Keeps the brand's own detail sheet (**`<BRAND>`**, e.g. `GOGO`, `KLN FILTERS`, `MERITOR`) as the single visible main report sheet — sets its tab color to **Red** (`#FF0000`) and focuses cell `A1` (**no duplicate `ADD DIS` sheet is created** in single-brand workbooks).
2. Hides all **6** supporting worksheets (`DSL Sales Details - Spares`, `COPY`, `CN`, `<BRAND> SALE`, `NON ARCH`, `FULL GRN`).
3. Applies fast formatted-width column autofit across all worksheets.
4. Saves each brand group workbook to **`reports\<Brand Name> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`** (e.g., `reports\GOGO - BRAND DISCOUNT REPORT - OCTOBER 2026.xlsx`).

### Stage 6: SAP B1 DTW Upload Tabs (`Sheet`, `H`, `D`) & Cleanup
1. Calls [src/convert_to_sap_dtw.py](../src/convert_to_sap_dtw.py) (`append_sap_dtw_sheets_to_workbook(..., insert_after=prefix)`) for every generated brand workbook.
2. Validates `SPO_CODES`, `BRAND_MASTER` (including per-brand `Warehouse Code`), and `SAP_SETTINGS` (aborting immediately if any fallback is configured or any required field is blank).
3. Embeds visible **`Sheet`** (headers Row 1, data Row 2+, `freeze_panes = "A2"`), **`H`** (218-column `ORIN` header template, `Series = 113`), and **`D`** (171-column `RIN1` lines template, per-brand `WarehouseCode` & `COGSCostingCode5`, `TaxCode = VAT18`, `COGSCostingCode3 = D03`, `COGSCostingCode4` mapped `DSCA`→`DSA` / `DSCE`→`DSE` / `DSCT`→`DST`, `UnitPrice = ADD VALUE / 1.18`) directly after **`<BRAND>`**.
4. Cleans `.tmp_work/` after all brand workbooks succeed.

### Stage 7: Email Dispatch & Artifact Upload
1. Aggregates brand totals across all generated brand workbooks, embeds [assets/dsl_logo.png](../assets/dsl_logo.png), and dispatches the completed reports via SMTP or Outlook.
2. In GitHub Actions, uploads generated reports from `reports/` as the `dsl-discount-reports` workflow artifact.

---

## 📐 Detailed Business Logic, Formula Math & Strict No-Fallback Policy

### 1. Additional Discount Calculation
The additional discount value is written as a live Excel formula in Column L using each brand's mandatory `Discount %` from Google Sheets `BRAND_MASTER` Column G:
$$\text{ADD VALUE} = \text{GROSS AMNT} \times \text{ADD DIS}$$
*   **Excel representation**: `=J{row}*K{row}`

### 2. Gross Amount (No Cash Discount Gross-Up for DSL)
In Google Sheets `SETTINGS`, `CASH_DISCOUNT_RATES` is set to **`NONE`** for DSL:
*   Eligible rows carry `Discount% = 0`, so `GROSS AMNT` equals `INVOICE AMNT WITH VAT` (`=I{row}`) prior to any Credit Note return deduction.
*   Invoices carrying any non-zero discount (such as `5%` already given on the invoice) are **not** grossed up and are **excluded** into `NON ARCH`.

### 3. SAP B1 Unit Price (Excluding 18% VAT)
In the SAP B1 DTW `RIN1` (`D`) lines sheet, `UnitPrice` strips `18%` VAT from `ADD VALUE`:
$$\text{UnitPrice (W/O VAT)} = \frac{\text{ADD VALUE}}{1.18}$$

### 4. Exclusion Priority Rules (Moved to `NON ARCH`)
Every `Doctype = "IN"` invoice row is evaluated in **strict priority order**. The first matching rule sets `ADD DIS = 0%`, `ADD VALUE = 0.0`, records the exact reason in Column N (`REASON`), and routes the row to `NON ARCH`:
1.  **Excluded Customers (`EXCLUDED_CUSTOMERS`)**: Customer code matches an active `DSCA...` entry in Google Sheets `EXCLUDED_CUSTOMERS` → uses that row's live **`Reason`** column from Google Sheets.
2.  **Excluded SPO / Sales Rep (`EXCLUDED_SPO`)**: Rep code matches an active entry in Google Sheets `EXCLUDED_SPO` (e.g., `A103`) → uses that row's live **`Reason`** column from Google Sheets (`Excluded SPO`), taking precedence over negative or non-zero invoice discounts.
3.  **Already Discounted (`Discount% > 0`)**: Any invoice with a positive discount already applied in raw data → **`Already Discounted`**.
4.  **Negative Discount (`Discount% < 0`)**: Any invoice with a negative discount percentage → **`Negative Discount`**.
5.  **Below Threshold (Pure `IN + CN` Sales)**: Customer's clean monthly net (`IN + CN`) brand sales total is less than the brand's `Min Sales Threshold` in `BRAND_MASTER` Column H (`10,000` for `KLN FILTERS`, `50,000` for `LUMAX`/`RDH`, `75,000` for `GOGO`/`GABRIEL`, `100,000` for `LUK`/`MERITOR`) → **`Below Threshold`**. (`CN`-only customers with no `IN` rows appear only in `<BRAND> SALE`.)

### 5. Strict No-Fallback Guardrails (Hard Abort)
The pipeline enforces a **zero-fallback** architecture and **immediately aborts with `ValueError`** if any of the following occur:
*   `WAREHOUSE_CODE` or `COSTING_CODE_5` is configured in Google Sheets `SAP_SETTINGS` (global warehouse/costing fallbacks are strictly forbidden).
*   Any target brand is missing its per-brand `Warehouse Code` (Col I), `Discount %` (Col G), or `Min Sales Threshold` (Col H) in `BRAND_MASTER`.
*   `EXCLUDED_CUSTOMERS` or `EXCLUDED_SPO` tabs are missing from the Google Sheet.
*   Any active rep code on an eligible invoice cannot be resolved in `SPO_CODES`.

---

## 📋 Per-Brand Workbook Structure & Sheet Visibility

Each finalized per-brand workbook (`reports\<Brand Name> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`) contains **4 visible sheets** (`<BRAND>`, `Sheet`, `H`, `D`) and **6 hidden supporting sheets** (no duplicate `ADD DIS` tab):

| Sheet Name | Visibility | Purpose | Styling / Structure Rules |
| :--- | :--- | :--- | :--- |
| **`<BRAND>`** ⭐ | **Visible** | Main brand additional discount schedule (`GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, or `RDH`; `IN` invoices only, `IN + CN` pure net total in `TOTAL SALE`). Active sheet on opening. | Red tab color (`#FF0000`). Row 1 underlined title. Column K (blue fill), Column L (peach fill). Partial returns in Red text with Green `GROSS AMNT`. `MERITOR` includes green Column M (`BRAND`). |
| **`Sheet`** | **Visible** | Working SAP B1 mapping table joining invoice lines with `SPO_CODES`, `BRAND_MASTER`, destination `Warehouse`, `NumAtCard`, and W/O VAT values. | Header on Row 1 (`#1F4E3D`), data from Row 2 (`freeze_panes = "A2"`). |
| **`H`** | **Visible** | SAP B1 DTW Credit Memo Header (`ORIN`) import template (**218 columns**, 2 header rows + data rows, matching `REEF_006.xlsx`). | `Series = 113`, `DocType = dDocument_Items`, `CardCode`, `DocDate`/`DocDueDate`/`TaxDate`, `NumAtCard`, `SalesPersonCode`, DSL trailing UDF columns. |
| **`D`** | **Visible** | SAP B1 DTW Credit Memo Lines (`RIN1`) import template (**171 columns**, 2 header rows + data rows). | `ItemCode`, `UnitPrice` (`ADD VALUE / 1.18`), `TaxCode = VAT18`, `WarehouseCode` & `COGSCostingCode5` (`S03`/`S04` per brand), `COGSCostingCode` (brand), `COGSCostingCode2` (rep), `COGSCostingCode3 = D03`, `COGSCostingCode4` (`DSCA`→`DSA`, `DSCE`→`DSE`, `DSCT`→`DST`). |
| **`FULL GRN`** | *Hidden* | All fully returned invoices for that brand group. | Headers in light gray (`#F2F2F2`), Brand column green (`#C1F0C8`). |
| **`NON ARCH`** | *Hidden* | Audit sheet of all excluded `IN` invoices for that brand group. | Column N (`REASON`) displays exact Google Sheet or rule reason. |
| `DSL Sales Details - Spares` | *Hidden* | Brand-filtered raw sales subset extracted from the full raw file. | Lightweight extraction (~130 KB–460 KB total workbook size). |
| `CN` / `COPY` | *Hidden* | Split Credit Notes (`CN`) and Sales (`IN`) blocks for that brand group. | Sorted chronologically by `Docdate`. |
| `<BRAND> SALE` | *Hidden* | Net (`IN + CN`) pure sales pivot lookup per customer for that brand group. | `Row Labels` (`Cus.code`) and `Sum of Lineamntwithvat`. |

---

## ⚡ Execution Instructions

### A. One-Click Automated Run (Headless Mode)
1. Navigate to `C:\Users\USER\Desktop\BRAND DISCOUNT BOT - DSL`.
2. Double-click `run_all.bat` (or run `python src/fully_automated_bot.py` in a terminal).
3. Optional CLI switches:
   *   `python src/fully_automated_bot.py --month 10 --year 2026` — target a specific month/year.
   *   `python src/fully_automated_bot.py --headful` — run Chrome visibly for debugging.
   *   `python src/fully_automated_bot.py --download-only` — save raw files to `Sales_Raw_Data/` only.
4. Open the generated per-brand workbooks in `reports\` (`GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, `RDH`).

### B. Cloud Automation (Google Apps Script + GitHub Actions)
1. **GitHub Actions Workflow**: [.github/workflows/pipeline.yml](../.github/workflows/pipeline.yml) installs dependencies, runs `src/fully_automated_bot.py` using Repository Secrets (`DSL_USER`, `DSL_PASS`, `GOOGLE_SERVICE_ACCOUNT_JSON`, `SAP_MASTER_SHEET_ID`, SMTP/email secrets), and uploads reports as the `dsl-discount-reports` artifact.
2. **Google Apps Script Scheduler**: Triggers `workflow_dispatch` at **exact 7:45 AM IST** on the 1st of every month via [scripts/dsl_monthly_trigger.gs](../scripts/dsl_monthly_trigger.gs) (off-peak MIS portal window) so finalized email notifications arrive by **~7:49 AM IST** (before 8:00 AM peak hours).

### C. Observed Runtime Benchmark (Off-Peak MIS Portal)

> **Note:** Measured on GitHub Actions (`ubuntu-latest`, 8 active brand groups including tiered `LEYPARTS`) during **off-peak MIS portal hours** (non-peak server load). Running during business peak hours may increase MIS portal query/export duration.

| Stage | Duration | Details |
| :--- | ---: | :--- |
| **MIS Portal Download (Total)** | **1m 48s (108s)** | **~54% of script runtime (off-peak MIS load)** |
| ├─ ChromeDriver setup, login & navigation | 22s | Setup `10s`, login `6s`, report navigation `5s`, shutdown `1s` |
| ├─ Sales report (`DSL_Sales_Raw.xlsx`) | 1m 13s (73s) | Query refresh `30s` + XLSX export/download `43s` |
| └─ Credit Notes (`DSL_Credit_Notes_Raw.xlsx`) | 13s | Query refresh `4s` + XLSX export/download `9s` |
| **Processing, SAP DTW & Email (Total)** | **1m 32s (92s)** | **~46% of script runtime** |
| ├─ Google Sheets live master load | 1s | `SPO_CODES`, `BRAND_MASTER`, `BRAND_TIERS`, exclusions, settings |
| ├─ Credit Notes (`DSR`/`ESR`) processing | 20s | Filter, sort, table resize & shared `Sheet1` pivot |
| ├─ Raw sales load + 8 brands + SAP DTW | 56s | Single-pass load + 8 workbooks (`<BRAND>`, `Sheet`, `H`, `D`) |
| └─ Email aggregation & SMTP send | 15s | Combined HTML summary + 8 workbook attachments |
| **Total Script Runtime** | **3m 20s (200s)** | **~3m 50s total GitHub Actions job** (incl. runner setup & artifact upload) |

### D. Standalone SAP B1 DTW Verification & Refresh
*   **Verify Google Sheets Connection & No-Fallback Guardrails**:
    ```bash
    python src/convert_to_sap_dtw.py --test-sheets
    ```
*   **Refresh `Sheet`, `H`, `D` on Existing Reports in `reports/`**:
    ```bash
    python src/convert_to_sap_dtw.py --no-prompt
    ```

---

## 🔒 Verification & Controls

1. **Zero-Fallback Master Enforcement**: Aborts cleanly with an explicit `ValueError` if any fallback warehouse/costing setting is present in `SAP_SETTINGS` or any brand is missing its `Warehouse Code`, `Discount %`, or `Min Sales Threshold` in `BRAND_MASTER`.
2. **Exact SAP B1 Schema Parity**: 218-column `ORIN` (`H`) and 171-column `RIN1` (`D`) headers are verified 100% against the official DSL SAP B1 DTW reference template (`REEF_006.xlsx`).
3. **Dynamic Column Widths & Formula Integrity**: Formatted text-length scanning prevents `###` clipping across all columns, while live Excel formulas (`=I{row}`, `=J{row}*K{row}`, `=SUM(...)`) preserve transparent auditability.
4. **Circular Reference Prevention**: Empty `FULL GRN` or detail tables safely write `0.0` instead of invalid `=SUM(L4:L3)` formulas.
5. **Non-Destructive Raw Handling**: Raw files are never marked hidden on Windows (`attrib`) and temporary work artifacts are isolated in `.tmp_work/`.
