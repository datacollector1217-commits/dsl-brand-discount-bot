![DSL Logo](../assets/dsl_logo.png)

# DSL Brandwise Discount Automation — IT & QA Process Guide

> End-to-end technical process, exact business formulas, SAP Business One DTW field mappings, security controls, and QA verification checklist for **DSL - Auto Parts** monthly brandwise discount automation.

---

## Part 1 — End-to-End Architecture, Trigger Controls & Delivery Flow

### Flowchart 1 — Automated Monthly Pipeline

```mermaid
flowchart TD
    A["1. Monthly Trigger (1st of Month, 7:50 AM IST · LockService & Month Guard)"] --> B["2. GitHub Actions Runner (pipeline.yml · Concurrency Lock)"]
    B --> C["3. MIS Portal Fetch (Headless Chrome · Previous Month Sales & CN)"]
    B --> D["4. Google Sheets API v4 (DSL SAP B1 MASTER DATA · Read-Only Scope)"]
    C --> E["5. Excel Processing Engine (DSR Returns, Exclusions & Brand Discounts)"]
    D --> E
    E --> F["6. SAP B1 DTW Generator (Embed Sheet, H, D · Decimal ROUND_HALF_UP)"]
    F --> G["7. SMTP Email Dispatch (EMAIL_TO & EMAIL_CC · Arrives ~7:54 AM IST)"]
    G --> H["8. GitHub Artifact (dsl-discount-reports) & Telegram Status Alert"]
```

### Architecture & Control Matrix

| Stage | Technical Operation & Reliability Control | Input / Output Artifact |
| :--- | :--- | :--- |
| **1. Scheduled Trigger** | Google Apps Script runs on the 1st at **7:50 AM IST** with `LockService` and `LAST_DISPATCHED_MONTH` anti-duplicate guard | `scripts/dsl_monthly_trigger.gs` → `workflow_dispatch` |
| **2. MIS Portal Export** | Headless Chrome logs into Oracle APEX MIS via env credentials, selects previous month range, and downloads raw Excel exports | `.tmp_work/Sales_Raw_Data/` (`DSL_Sales_Raw.xlsx`, `DSL_Credit_Notes_Raw.xlsx`) |
| **3. Live Google Master** | Service Account (`spreadsheets.readonly` scope) reads `SPO_CODES`, `BRAND_MASTER`, `BRAND_TIERS`, `EXCLUDED_CUSTOMERS`, `EXCLUDED_SPO`, `SETTINGS`, and `SAP_SETTINGS` | Google Sheet configured via `SAP_MASTER_SHEET_ID` |
| **4. Excel Engine** | Single-pass raw load + shared `DSR` return lookup + priority exclusion/threshold engine builds one workbook per active brand | `reports/<BRAND> - BRAND DISCOUNT REPORT - <MON> <YEAR>.xlsx` |
| **5. SAP B1 DTW** | Maps `Rep -> SlpCode`, `ItemCode`, `WarehouseCode`, customer cost center, and Ex-VAT `UnitPrice` (`ROUND_HALF_UP`) | Visible tabs `Sheet`, `H` (ORIN Header), and `D` (RIN1 Lines) |
| **6. Dispatch & Audit** | Sends forward-safe light-mode HTML summary + all Excel workbooks via TLS SMTP, uploads workflow zip, and pings Telegram | `EMAIL_TO` / `EMAIL_CC` + `dsl-discount-reports` + Telegram |

### Simplified Email Distribution (`EMAIL_TO` & `EMAIL_CC`)

| Field | GitHub Secret | Configured Organisational Roles (Comma- or Newline-Separated) |
| :--- | :--- | :--- |
| **TO** | `EMAIL_TO` | Director - Finance, Senior Manager - Credit Evaluation, Senior Sales Manager - Auto Parts Department, Director - Auto Parts Department |
| **CC** | `EMAIL_CC` | Credit Control Assistant - Finance, Sales Coordinator - Auto Parts Department |

---

## Part 2 — Step-by-Step Excel Processing Pipeline

### Flowchart 2 — Excel Transformation, Return Matching & Formatting

```mermaid
flowchart TD
    CN["Raw Credit Notes (DSL_Credit_Notes_Raw.xlsx)"] --> CN1["Step 1: Filter CUS. REF. NO. starting with DSR & Sum by REFERENCE INVOICE"]
    SL["Raw Sales (DSL_Sales_Raw.xlsx)"] --> SL1["Step 2 & 3: Normalize Headers, Split 8 Brands & Apply Exclusions"]
    CN1 --> RM["Step 4: Match DSR Returns Against Invoices (Docnum)"]
    SL1 --> RM

    RM --> RD{"Return Check"}
    RD -->|"diff <= 0 (Full Return)"| FG["Move to FULL GRN Sheet (Excluded)"]
    RD -->|"diff > 0 (Partial Return)"| PR["Highlight Red & Deduct Return Value"]
    RD -->|"No Match"| NR["Keep 100% Invoice Value"]

    PR --> TH{"Clean Total >= Min Threshold?"}
    NR --> TH

    TH -->|"Below Threshold"| NA["Move to NON ARCH Sheet (REASON Noted)"]
    TH -->|"Qualified (>= Threshold)"| DC["Step 5: Apply Flat % (BRAND_MASTER) or Tiered % (BRAND_TIERS)"]
    DC --> OUT["Step 6: Format Final <BRAND> Report Sheet (Red Tab)"]
```

### Step-by-Step Walkthrough
1. **Shared `DSR` Credit Notes Lookup (`Sheet1`):** Reads `DSL_Credit_Notes_Raw.xlsx` (`DSL Sales Return Details - Spar`), keeps rows where `CUS. REF. NO.` starts with `DSR`, sorts ascending, and sums `LINE AMT. WITH VAT.` per `REFERENCE INVOICE`.
2. **Single-Pass Sales Load & Brand Split:** Reads `DSL_Sales_Raw.xlsx` once, normalizes column headers (`Cus.code`, `Rep`, `Lineamntwithoutvat`, `Line Vat Amnt`, `Lineamntwithvat`), and splits into 8 active workbooks: `GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, `RDH`.
3. **Apply Live Exclusions (`NON ARCH`):** Removes rows matching `EXCLUDED_CUSTOMERS` or `EXCLUDED_SPO`, negative invoice discounts, and disallowed pre-discounted rows into the hidden `NON ARCH` sheet with explicit `REASON`.
4. **Match & Deduct `DSR` Returns:** Compares `INVOICE AMNT WITH VAT` against `|DSR Return|`: full returns (`diff <= 0`) move to `FULL GRN`; partial returns (`diff > 0`) are deducted and highlighted in **red**.
5. **Customer Threshold & Rate Engine:** Compares customer clean net sales against `Min Sales Threshold`, then computes either flat `BRAND_MASTER` `%` or tiered `BRAND_TIERS` brackets/netting (e.g., `LEYPARTS`).
6. **Format Presentation Tab:** Builds the red-tabbed `<BRAND>` summary grouped by customer with Excel `SUBTOTAL` formulas, borders, and auto-fitted columns.

---

## Part 3 — Business Logic, Formulas & Worked QA Examples

### 3.1 Deterministic Row Exclusion Priority

| Priority | Condition Evaluated | `NON ARCH` `REASON` | QA Expected Behavior |
| :--- | :--- | :--- | :--- |
| **1** | `Cus.code` in active `EXCLUDED_CUSTOMERS` | Sheet `Reason` value | `GROSS AMNT = Invoice`, `ADD DIS = 0%`, `ADD VALUE = 0`; moved to `NON ARCH` |
| **2** | `Rep` in active `EXCLUDED_SPO` (e.g., `A103`) | Sheet `Reason` value | `ADD DIS = 0%`, `ADD VALUE = 0`; moved to `NON ARCH` |
| **3** | Invoice `Discount% < 0` | `Negative Discount` | Excluded immediately before customer threshold total |
| **4** | `Discount% > 0` not in allowed gross-up / tier net list | `Already Discounted` | Excluded from clean customer total; moved to `NON ARCH` |
| **5** | Customer Clean Total `< Min Sales Threshold` (or below Tier 1) | `Below Threshold` | All customer rows for that brand moved to `NON ARCH` |

### 3.2 Exact Calculation Formulas

| Rule / Scenario | Exact Formula | Notes |
| :--- | :--- | :--- |
| **Clean Customer Total** | `SUM(Lineamntwithvat)` per `Cus.code` | Excludes Priority 3 & 4 rows before threshold evaluation |
| **Partial DSR Return** | `diff = INVOICE AMNT WITH VAT - \|DSR Return\|` (or `diff / (100 - Disc%) * 100` when grossed up) | If `diff > 0`: row font turns **red**; if `diff <= 0`: moved to `FULL GRN` |
| **Cash-Discount Gross-Up** | `GROSS AMNT = Invoice_With_VAT / (100 - Inv_Disc%) * 100` | Runs only when invoice `Discount%` is in allowed gross-up / tier net list |
| **Flat Brand Rate** | `ADD DIS = BRAND_MASTER[Discount %]`; `ADD VALUE = GROSS AMNT * ADD DIS` | Global cash discount gross-up is `NONE` (`SETTINGS`) |
| **Tiered Brand (`LEYPARTS`)** | Highest tier with `Clean Total >= Min Net Sales`; if net existing: `ADD DIS = Target% - Inv_Disc%` | `LEYPARTS`: `>= 25,000 -> 10%`, `>= 200,000 -> 15%` (net of `5%` / `10%`) |
| **SAP Ex-VAT `UnitPrice`** | `ROUND_HALF_UP(ADD VALUE / 1.18, 2)` | `VAT_DIVISOR = 1.18` from live `SAP_SETTINGS` |

### 3.3 Worked QA Verification Examples

* **QA Case A — Flat Brand + Partial DSR Return (e.g., `GABRIEL` 5%):**
  * Input: Customer `DSCA12345`, `Docnum 100501`, `INVOICE AMNT WITH VAT = 100,000.00`, `Discount% = 0%`, Clean Total `120,000.00 >= 25,000` (Qualified).
  * Matched `DSR` Return: `20,000.00` → Partial Return `diff = 100,000.00 - 20,000.00 = 80,000.00` (`GROSS AMNT`, highlighted red).
  * Payout: `ADD DIS = 5%`, `ADD VALUE = 80,000.00 * 5% = 4,000.00`.
  * SAP DTW: `CostingCode4 = DSA12345`, `UnitPrice = ROUND_HALF_UP(4,000.00 / 1.18, 2) = 3,389.83`.
* **QA Case B — Tiered `LEYPARTS` + 5% Existing Invoice Discount:**
  * Input: Customer `DSCA14010`, `Docnum 200882`, `INVOICE AMNT WITH VAT = 285,000.00`, `Discount% = 5%`, Clean Total `285,000.00 >= 200,000` (Tier 2: Target `15%`, net `5%`/`10%`).
  * Gross-Up: `GROSS AMNT = 285,000.00 / (100 - 5) * 100 = 300,000.00`.
  * Effective Net Rate & Value: `ADD DIS = 15% - 5% = 10%`, `ADD VALUE = 300,000.00 * 10% = 30,000.00`.
  * SAP DTW: `CostingCode4 = DSA14010`, `UnitPrice = ROUND_HALF_UP(30,000.00 / 1.18, 2) = 25,423.73`.

---

## Part 4 — SAP Business One DTW Field Mapping & Workbook Structure

### Flowchart 3 — SAP B1 DTW Conversion (`Sheet`, `H`, `D`)

```mermaid
flowchart LR
    B["<BRAND> Net Discount Rows"] --> L["Live Google Master Lookup (SPO_CODES, BRAND_MASTER, SAP_SETTINGS)"]
    L --> T1["Cost Center: DSCA/DSCE/DSCT -> DS+suffix"]
    L --> T2["Remove 18% VAT: ROUND_HALF_UP(ADD VALUE / 1.18, 2)"]
    T1 --> O["3 Visible DTW Tabs: Sheet (Check), H (ORIN Header), D (RIN1 Lines)"]
    T2 --> O
```

### SAP B1 DTW Schema (`H` = `ORIN` Header & `D` = `RIN1` Lines)

| Tab | Column / Field | Mapped Value / Source |
| :--- | :--- | :--- |
| **`H` (ORIN)** | `DocNum` | Sequential integer (`1..N`) matching `D.ParentKey` |
| **`H` (ORIN)** | `DocType` / `Series` | `dDocument_Items` / `113` (from `SAP_SETTINGS`) |
| **`H` (ORIN)** | `DocDate` / `DocDueDate` / `TaxDate` | Last calendar day of the report month |
| **`H` (ORIN)** | `CardCode` / `U_DSL_ORDR_01` / `U_DSL_ORIN_01` | `Cus.code` / `Cus.code` / Source `Docnum` |
| **`H` (ORIN)** | `NumAtCard` | `"<Docnum> <Rate%> <MON> <YEAR>"` (e.g., `100501 5% NOV 2026`) |
| **`H` (ORIN)** | `Comments` / `JournalMemo` / `SalesPersonCode` | `CREDIT NOTE - ADDITIONAL DISCOUNTS` / `SPO_CODES.SlpCode` |
| **`D` (RIN1)** | `ParentKey` / `LineNum` | Header `DocNum` / `0` |
| **`D` (RIN1)** | `ItemCode` / `Quantity` / `DiscountPercent` | `BRAND_MASTER` ItemCode / `1` / `0` |
| **`D` (RIN1)** | `WarehouseCode` / `TaxCode` / `UnitPrice` | Per-brand `S03`/`S04` / `VAT18` / `ROUND_HALF_UP(ADD VALUE / 1.18, 2)` |
| **`D` (RIN1)** | `COGSCostingCode` / `2` / `3` / `4` / `5` | Brand Code / `Rep` / `D03` / `DSCA.. -> DS+suffix` / `WarehouseCode` |

### Final Excel Workbook Tabs Cheat Sheet

| Tab Name | Visibility | Purpose |
| :--- | :--- | :--- |
| **`<BRAND>`** (Red Tab) | **Visible** | Customer-wise & invoice-wise discount summary with `SUBTOTAL` formulas |
| **`Sheet`** | **Visible** | Intermediate DTW audit table showing `SlpCode`, `ItemCode`, Cost Centers & Ex-VAT values |
| **`H`** / **`D`** | **Visible** | Ready-to-import SAP B1 DTW **ORIN** Header (`H`) and **RIN1** Lines (`D`) |
| `DSL Sales Details - Spares`, `COPY`, `CN`, `<BRAND> SALE` | Hidden | Raw sales slice, normalized working copy, matched `DSR` CN rows, and customer pivot |
| `NON ARCH` / `FULL GRN` | Hidden | Excluded records with explicit `REASON` (`NON ARCH`) and 100% returned invoices (`FULL GRN`) |

---

## Part 5 — Security Controls, Fail-Fast Guardrails & IT QA Checklist

### 5.1 Security & Secrets (11 GitHub Repository Secrets — Zero Hardcoded Values)
* **MIS Portal:** `LOGIN_URL`, `DSL_USER`, `DSL_PASS`
* **Google Sheets API (`spreadsheets.readonly`):** `SAP_MASTER_SHEET_ID`, `GOOGLE_SERVICE_ACCOUNT_JSON`
* **Email Delivery (TLS SMTP):** `EMAIL_TO`, `EMAIL_CC`, `SMTP_USER`, `SMTP_PASSWORD`
* **Alerting:** `TELEGRAM_BOT_TOKEN`, `TELEGRAM_CHAT_ID`

> [!IMPORTANT]
> **Fail-Fast Validation Guardrail:** The pipeline aborts immediately with `ValueError` before sending any email if any required secret/`SAP_MASTER_SHEET_ID` is unset, if forbidden global fallback keys (`WAREHOUSE_CODE`, `COSTING_CODE_5`, `DEFAULT_DISCOUNT_PCT`, `MIN_SALES_THRESHOLD`) appear in `SAP_SETTINGS`, if any active brand is missing `Warehouse Code`/`Discount %`/`Min Sales Threshold`, or if any `Rep` is unmapped in `SPO_CODES`. On failure, a Telegram alert is sent automatically.

### 5.2 Safe Non-Destructive IT QA Verification Commands

```bash
# 1. Verify Google Sheets API connection, active tabs, and strict no-fallback guardrails:
python src/convert_to_sap_dtw.py --test-sheets

# 2. Test MIS Portal Chrome login & download without processing or sending emails:
python src/fully_automated_bot.py --download-only --month 11 --year 2026

# 3. Verify Telegram bot notification connectivity:
python src/fully_automated_bot.py --test-telegram
```

### 5.3 IT QA Verification Sign-Off Checklist

| # | QA Control Area | Verification Criteria | Status |
| :--- | :--- | :--- | :--- |
| **1** | Secrets & Least Privilege | All 11 GitHub Secrets configured; zero hardcoded IDs/emails/URLs in repo; Service Account uses read-only scope | [ ] Pass / [ ] Issue |
| **2** | Fail-Fast Config Check | `python src/convert_to_sap_dtw.py --test-sheets` succeeds and prints expected active SPO codes, brands, exclusions & settings | [ ] Pass / [ ] Issue |
| **3** | Return & Exclusion Math | Spot-check 1 `FULL GRN`, 1 red partial return row, and 1 `NON ARCH` row against MIS raw files | [ ] Pass / [ ] Issue |
| **4** | Flat vs Tiered Rates | Verify flat brand payout and tiered `LEYPARTS` brackets match Part 3 worked examples to 2 decimals | [ ] Pass / [ ] Issue |
| **5** | SAP B1 DTW Schema | Verify `H` (`ORIN`) & `D` (`RIN1`) tabs: `UnitPrice = ADD VALUE / 1.18`, `Series=113`, and `COGSCostingCode4` | [ ] Pass / [ ] Issue |
| **6** | Email & Forward Check | Verify `EMAIL_TO` / `EMAIL_CC` recipients receive light-mode table layout that preserves alignment when forwarded | [ ] Pass / [ ] Issue |
