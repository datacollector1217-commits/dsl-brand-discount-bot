# Ekway Brandwise Discount Report Automation: Complete Process Guide

This comprehensive guide documents the end-to-end automation pipeline for the **Ekway Brandwise Discount Report**. This system is prepared by the **Auto Parts Department Coordinator** and delivered to the **Credit Department**.

---

## 📌 Executive Summary & Business Flow

The monthly discount calculation process involves fetching raw sales data, applying brand filtering, removing exclusions, deducting customer sales returns (Credit Notes), and formatting a final presentation-ready Excel report. 

Previously, this process was performed manually, requiring 30–45 minutes of tedious filtering, macro execution, and visual styling. Now, it runs via a single double-click in **under 60 seconds** with zero human error.

### 🔄 Workflow Overview Diagram

```mermaid
graph TD
    A[Auto Parts Coordinator] -->|Double-Click| B(run_all.bat)
    B --> C[Selenium Web Downloader]
    C -->|Login & Fetch Raw Data| D{DSL MIS Portal}
    D -->|Download Sales & CN| E[Temp Raw Files in .tmp_work]
    E --> F[Sales Processor Level 1]
    F -->|Google Sheets Discount % & Brands| G[Intermediate Sheets]
    E --> H[Credit Notes Processor Level 2.1]
    H -->|Filter ESR & Sum Returns| I[Return Lookup Table]
    G & I --> J[Returns Engine Level 2.2]
    J -->|Apply Deductions & Highlights| K[Worksheets Rebuilt]
    K --> L[Consolidator & Formatter]
    L -->|Build ADD DIS & Save to reports/| M[SAP B1 DTW Converter]
    M -->|Live Google Sheets SPO & BRAND_MASTER| N[Embed Visible Sheet, H, D]
    N -->|Email via SMTP / Outlook| O[Credit Department]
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

### 3. Google Sheets Master Data Access
*   **Master Spreadsheet:** `EKWAY SAP B1 MASTER DATA` (`1c0X36lEbGf8_0FLM3c37cKX-wgrRTeUasUwoYu9ED0w`, owned by `reportsautoparts@gmail.com`), containing tabs `SPO_CODES`, `BRAND_MASTER` (Column G `Discount %` for the 5 eligible report brands), `EXCLUDED_CUSTOMERS` (`ELCA...` codes with `Active = Y/N`), `EXCLUDED_SPO` (`E31` rep code with `Active = Y/N`), `SETTINGS` (`DEFAULT_DISCOUNT_PCT`, `MIN_SALES_THRESHOLD`, `CASH_DISCOUNT_RATES`), and `SAP_SETTINGS` (`VAT_PERCENT`, `DOC_TYPE`, `COMMENTS`, `SAP_SERIES`, `WAREHOUSE_CODE`, `TAX_CODE`, `COSTING_CODE_3`, `COSTING_CODE_5`, `NUM_AT_CARD_TAG`).
*   **Service Account Authentication:** Shared with **`ekway-bot@ekway-brand-dis-bot-514917.iam.gserviceaccount.com`**.
    *   **Local runs:** Uses `config/service_account.json`.
    *   **GitHub Actions:** Uses the `GOOGLE_SERVICE_ACCOUNT_JSON` repository secret.

### 4. File Directory Structure
The system files are organized as follows:
```text
C:\Users\USER\Desktop\BRAND DISCOUNT BOT\
├── run_all.bat                   # Double-clickable runner for automated bot
├── requirements.txt              # Python dependencies list
├── src/                          # Automation source code
│   ├── __init__.py
│   ├── fully_automated_bot.py    # Unified pipeline orchestrator
│   └── convert_to_sap_dtw.py     # Google Sheets & SAP B1 DTW sheet builder
├── assets/
│   └── ekway_logo.png            # Inline email branding logo
├── config/
│   └── service_account.json      # Google Sheets service account credentials
├── docs/                         # Guides, presentations, and walkthrough video
├── reports/                      # Final monthly Excel workbooks (ADD DIS, Sheet, H, D)
├── archive/                      # Offline master data backup
├── Study Material/               # Historical process reference templates
└── GitHub/                       # Production repository copy
    ├── requirements.txt
    ├── .gitignore
    ├── src/
    │   ├── __init__.py
    │   ├── fully_automated_bot.py
    │   └── convert_to_sap_dtw.py
    ├── assets/
    │   └── ekway_logo.png
    └── .github/workflows/pipeline.yml
```

---

## ⚙️ The 5-Stage Automation Pipeline

When `run_all.bat` is executed, [src/fully_automated_bot.py](../src/fully_automated_bot.py) orchestrates the sequential stages:

### Stage 1: Web Data Extraction (Selenium Downloader)
1. Launches a hidden, headless Chrome browser instance.
2. Logs into the DSL MIS Portal (`oreport.dslreports.lk:8443`).
3. Dynamically calculates the **previous month's date range** (e.g., if run in June, it automatically selects `01/05/26` to `31/05/26`; optional `--month` / `--year` CLI overrides are supported).
4. Navigates to the **Invoice Wise Sales Details** report, selects the **Ekway** department, filters by date, and downloads the raw sales spreadsheet as `EKWAY_Sales_Raw.xlsx`.
5. Navigates to the **Credit Notes Detail Report - Dealer-Wise**, applies the same filters, and downloads the raw credit notes spreadsheet as `EKWAY_Credit_Notes_Raw.xlsx`.
6. Places the downloads and intermediate copies inside a scratch work directory (`.tmp_work/Temp_Downloads`, `.tmp_work/Sales_Raw_Data`) that is cleaned automatically after the report is built.

### Stage 2: Sales Processing (Level 1)
1. Loads the raw sales details and sorts all records **chronologically by `Docdate`** (oldest to newest).
2. Separates Credit Notes (`Doctype == "CN"`) into a hidden working sheet named `CN`.
3. Strictly retains only Sales Invoices (`Doctype == "IN"`) for line-item detail sheets (`COPY`, `BI TVS`, `3BS`, `WABCO`, and `NON ARCH`) — **no `CN` document numbers are added to the final report**.
4. Filters for the 5 target brands (**`BI TVS`**, **`DANA`**, **`SVL`**, **`SVL CLUTCH`**, and **`WABCO`**) and groups data into **3 brand blocks** separated by blank rows:
   *   **Block 1**: `BI TVS`
   *   **Block 2**: `3BS` (Consolidating `DANA`, `SVL`, and `SVL CLUTCH` grouped alphabetically)
   *   **Block 3**: `WABCO`
5. Calculates each customer's **net ("pure") brand sales** (`IN + CN` sum of `Lineamntwithvat`) into `<BRAND> SALE` summary sheets (`BI TVS SALE`, `3BS SALE`, `WABCO SALE`) and looks up this net total customer-wise into Column B (`TOTAL SALE`).
6. Applies exclusion rules using the net (`IN + CN`) brand total for the `100,000` threshold check (so negative-value and `< 100,000` dealers never appear in the final brand sheets; any `IN` rows for excluded dealers move to the hidden **`NON ARCH`** sheet, while `CN`-only dealers appear only in `<BRAND> SALE`).
7. Calculates gross amounts and sets up the additional discount columns using per-brand `Discount %` fetched live from Google Sheets `BRAND_MASTER` (defaulting any unset brand to `10%`) on the **`BI TVS`**, **`3BS`**, and **`WABCO`** detail sheets.

### Stage 3: Credit Notes Filtering (Level 2 Part 1)
1. Loads the raw credit notes details and filters for return references starting with **`"ESR"`** (DSL Sales Return Details).
2. Deletes all non-ESR rows, sorts the remainder in ascending order, and dynamically resizes the native Excel Table object `dsl_sales_return_details_spar` to match.
3. Groups the return entries by `REFERENCE INVOICE` and sums their total return value.
4. Generates a pivot-like reference lookup sheet (`Sheet1`) mapping unique invoice numbers to their accumulated return totals.

### Stage 4: Returns & GRN Application (Level 2 Part 2)
1. Matches the invoice numbers (`Docnum`) in the brand sheets against the return lookup table (`Sheet1`).
2. **Partial Returns** (Remaining balance `INVOICE AMNT WITH VAT - CN_Value > 0`):
   *   The row remains on the brand sheet.
   *   `GROSS AMNT` is reduced to `INVOICE AMNT WITH VAT - CN_Value`.
   *   The entire row text is colored **Red** (`#FF0000`).
   *   The updated `GROSS AMNT` cell text is colored **Green** (`#008000`) to highlight the remaining balance.
   *   The `ADD VALUE` cell formula `=J{row}*K{row}` is recalculated automatically.
3. **Full Returns** (`INVOICE AMNT WITH VAT - CN_Value <= 0`):
   *   The row is deleted from the brand sheet.
   *   The row is appended to the **`FULL GRN`** sheet.
   *   The remaining return credit (`CN_Value - INVOICE AMNT WITH VAT`) is recorded in `GROSS AMNT`.
4. Rebuilds and appends the **Grand Total** rows at the bottom of each brand sheet and the `FULL GRN` sheet with a solid yellow background (`#FFFF00`).

### Stage 5: Final Consolidation & Formatting
1. Creates the **`ADD DIS`** sheet combining the records from `BI TVS`, `3BS`, and `WABCO`, preserving the 3-block layout and spacing (with `IN` invoices only and `IN + CN` pure sales in `TOTAL SALE`).
2. Hides all supporting worksheets (`Ekway Sales Details`, `CN`, `COPY`, `BI TVS SALE`, `BI TVS`, `3BS SALE`, `3BS`, `WABCO SALE`, `WABCO`, `NON ARCH`, and `FULL GRN`).
3. Sets the tab color of the main sheet **`ADD DIS`** to Red (`#FF0000`) and centers focus on cell `A1` of this sheet.
4. Applies dynamic column autofit across all worksheets.
5. Saves the output report under **`reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`**.

### Stage 6: Workspace Cleanup & SAP B1 DTW Upload Tabs (`Sheet`, `H`, `D`)
1. Cleans `.tmp_work/` (`Temp_Downloads`, `Sales_Raw_Data`, raw copies, and intermediate processed workbooks).
2. Calls [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py) (`append_sap_dtw_sheets_to_workbook(..., insert_after="ADD DIS")`) to fetch live `SPO_CODES` (`Rep -> SlpCode`) and `BRAND_MASTER` (`Brand -> ItemCode, Brand Costing Code, Discount %`) from Google Sheets via **`ekway-bot@ekway-brand-dis-bot-514917.iam.gserviceaccount.com`**.
3. Embeds visible **`Sheet`** (headers on Row 1, data from Row 2, `freeze_panes = "A2"`), **`H`** (`ORIN` headers, `NumAtCard = <Docnum> <pct>%  ADD BRAND WISE <MONTH>`), and **`D`** (`RIN1` lines, `UnitPrice = ADD VALUE / 1.18`) directly after **`ADD DIS`** inside the **same** monthly workbook.

### Stage 7: Email Dispatch & Artifact Upload
1. Aggregates brand totals (`BI TVS`, `3BS`, `WABCO`), embeds [assets/ekway_logo.png](../assets/ekway_logo.png), and sends the completed workbook (`ADD DIS`, `Sheet`, `H`, `D` visible) via SMTP or Outlook.
2. In GitHub Actions, uploads `reports/EKWAY - BRANDWISE DISCOUNT REPORT - *.xlsx` as the `ekway-discount-reports` workflow artifact.

---

## 📐 Detailed Business Logic & Formula Math

### 1. Additional Discount Calculation
The additional discount value is generated as a live Excel formula in Column L (using the brand's `Discount %` from Google Sheets `BRAND_MASTER`, defaulting to `10%` if unset):
$$\text{ADD VALUE} = \text{GROSS AMNT} \times \text{ADD DIS}$$
*   **Excel representation**: `=J{row}*K{row}`

### 2. Cash Discount Gross-Up Formula
For transactions carrying customer cash discounts (e.g., $7.5\%$ or $5\%$), the gross amount must be recovered prior to applying the additional discount:
$$\text{GROSS AMNT} = \frac{\text{INVOICE AMNT WITH VAT}}{100 - \text{Discount}\%} \times 100$$
*   **Excel representation**: `=I{row}/(100 - E{row})*100` (e.g. `=I4/92.5*100` for a $7.5\%$ discount).
*   For non-discounted rows (Normal), the formula resolves to: `=I{row}`.

### 3. Exclusions Rules (Moved to `NON ARCH`)
Rows are excluded from the main discount sheets and moved to the `NON ARCH` worksheet if they meet any of the following criteria:
*   **Customer Exclusions**: Customer Code is `ELCA10008`, `ELCA11384`, `ELCA11386`, or `ELCA11404`.
*   **Rep Exclusions**: Representative code is `E31`.
*   **Already Discounted**: Invoices carrying a discount `> 0%` other than `5%` or `7.5%` (e.g., `10%` already given in the raw source file). Their `ADD VALUE` is hardcoded to `0.0` at `0%` rate.
*   **Below Threshold (Pure `IN + CN` Sales)**: Customers whose monthly net (`IN + CN`) consolidated brand sales total is less than **LKR 100,000** (including negative-net-sale dealers). Customers with only `CN` rows and no `IN` rows do not appear in `BI TVS`, `3BS`, `WABCO`, `ADD DIS`, or `NON ARCH`.

---

## 📋 Worksheet Structures & Configurations

In the finalized workbook (`run_all.bat` / `src/fully_automated_bot.py`), the output Excel file contains **4 visible sheets** (`ADD DIS`, `Sheet`, `H`, `D`) and **11 hidden supporting sheets**.

### Final Sheets Summary

| Sheet Name | Visibility | Purpose | Styling / Structure Rules |
| :--- | :--- | :--- | :--- |
| **`ADD DIS`** ⭐ | **Visible** | Combined summary of all brands (`IN` invoices only, `IN + CN` pure total in `TOTAL SALE`). Active sheet on opening. | Red tab color (`#FF0000`). Column K (blue fill), Column L (peach fill). |
| **`Sheet`** | **Visible** | Working SAP mapping table joining invoice lines with `SPO_CODES`, `BRAND_MASTER`, `NumAtCard`, and W/O VAT values. | Header on Row 1 (`#1F4E3D`), data from Row 2 (`freeze_panes = "A2"`). |
| **`H`** | **Visible** | SAP B1 DTW Credit Memo Header (`ORIN`) import template (2 header rows + data rows). | Includes `CardCode`, `DocDate`/`DocDueDate`/`TaxDate`, `NumAtCard`, `SalesPersonCode`, `Series = 5`. |
| **`D`** | **Visible** | SAP B1 DTW Credit Memo Lines (`RIN1`) import template (2 header rows + data rows). | `ItemCode`, `UnitPrice` (`ADD VALUE / 1.18`), `TaxCode = VAT18`, `WarehouseCode = F01`, costing codes. |
| **`BI TVS`** | *Hidden* | BI TVS brand sales details (`IN` invoices only). | Row 1 title underlined. Returns in red text. |
| **`3BS`** | *Hidden* | Consolidates DANA, SVL, & SVL CLUTCH (`IN` invoices only). | Column M (`BRAND`) has light green fill (`#C1F0C8`). |
| **`WABCO`** | *Hidden* | WABCO brand sales details (`IN` invoices only). | Column K (blue fill), Column L (peach fill). |
| **`FULL GRN`** | *Hidden* | List of all fully returned invoices. | Headers in light gray (`#F2F2F2`), Brand column green. |
| **`NON ARCH`** | *Hidden* | Audit sheet for all excluded `IN` invoices. | Column N shows the exact exclusion reason. |
| `CN` / `COPY` | *Hidden* | Split Credit Notes (`CN`) and Sales (`IN`) raw blocks. | Sorted chronologically by date. |
| `*_SALE` | *Hidden* | Net (`IN + CN`) pure sales pivot lookup per brand & customer. | Customer code and net `Sum of Lineamntwithvat` rows. |

---

## ⚡ Execution Instructions

### A. One-Click Automated Run (Headless Mode)
1. Navigate to the project folder `C:\Users\USER\Desktop\BRAND DISCOUNT BOT`.
2. Double-click the **`run_all.bat`** script.
3. A command prompt window will open, display progress logs, and close once the pipeline finishes.
4. Open the newly created workbook **`reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`** directly from the `reports` folder.

### B. Cloud Automation (Google Apps Script + GitHub Actions)
For a fully hands-free, serverless execution every month, the pipeline is deployed to GitHub Actions and triggered automatically at exactly **7:58 AM** on the 1st of every month using Google Apps Script:
1. **GitHub Actions Workflow**: The configuration at [.github/workflows/pipeline.yml](../.github/workflows/pipeline.yml) spins up a virtual machine, installs python dependencies, runs the headless bot `src/fully_automated_bot.py` using Repository Secrets, and uploads the generated Excel sheet from `reports/` as an Action Run Artifact.
2. **Google Apps Script Scheduler**: A self-scheduling script runs on Google Apps Script at exactly **7:58:00 AM** on the 1st day of each month. It triggers the GitHub Actions API via HTTP POST, then calculates and schedules the next exact run for the 1st day of the next month.
3. **Email Delivery**: The email report lands in the Sales Manager's, Finance Manager's, and Finance Director's `To:` inboxes (with the Sales Coordinator and Finance Division Credit Control Assistant in `Cc:`) at exactly **8:00 AM** (accounting for the 1m 45s GitHub setup and run time).

### C. Local Workstation Fallbacks & Google Sheets Auth
If you need to run the bot locally on your workstation:
*   Double-click **`run_all.bat`** (headless runner; pass `--headful` via `python src/fully_automated_bot.py --headful` to watch Chrome visibly).
*   **Credentials Setup**: The local runner searches for environment variables (`DSL_USER`, `DSL_PASS`, `SMTP_USER`, `SMTP_PASSWORD`, `COORDINATOR_EMAIL`, `SALES_MANAGER_EMAIL`, `FINANCE_DIRECTOR_EMAIL`, `FINANCE_MANAGER_EMAIL`, `CREDIT_CONTROL_EMAIL`). If unset, `src/fully_automated_bot.py` falls back to configured local defaults, while `GitHub/src/fully_automated_bot.py` strictly reads `.env` or GitHub Repository Secrets.
*   **Google Sheets Master Data**: Reads **`EKWAY SAP B1 MASTER DATA`** (`1c0X36lEbGf8_0FLM3c37cKX-wgrRTeUasUwoYu9ED0w`, owned by `reportsautoparts@gmail.com`) using **`ekway-bot@ekway-brand-dis-bot-514917.iam.gserviceaccount.com`** via `config/service_account.json` (or `GOOGLE_SERVICE_ACCOUNT_JSON` / `SAP_MASTER_SHEET_ID` env vars). To refresh SAP DTW sheets (`Sheet`, `H`, `D`) alone on an existing report in `reports/`, run `python src/convert_to_sap_dtw.py --no-prompt`.


---

## 🔒 Verification & Controls

To guarantee that the automated pipeline is 100% accurate:
1. **Dynamic Column Widths**: Cell scanning measures the exact formatted text width to prevent truncated values or `###` display errors in Excel.
2. **Formula Integrity**: Excel formulas are constructed and written dynamically rather than copy-pasting flat values.
3. **Accuracy Auditing**: The output spreadsheets are verified against manual reference sheets using the `verify_equal.py` utility. This script performs cell-by-cell data type, font, fill, border, and value comparisons, ensuring the automation results are **100% identical** to manual reports.
4. **Strict Execution Guardrails**: The pipeline verifies that the processed Sales report and Credit Notes report are successfully generated and non-empty before starting return calculations. It also validates the existence and integrity of the final report copy before dispatching the email notification, preventing blank/corrupted/outdated notifications if any stage fails.
5. **Dynamic Formula Handling**: Grand total formulas handle empty states (e.g. no fully returned rows in a month) safely to prevent circular reference warnings (like `=SUM(L4:L3)`) in the `FULL GRN` sheet.
