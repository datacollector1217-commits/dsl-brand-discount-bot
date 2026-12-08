![DSL Logo](../assets/dsl_logo.png)

# DSL Brandwise Discount Automation — Simple Workflow & Excel Process Guide

> End-to-end monthly automation for **DSL - Auto Parts** that downloads MIS sales & credit notes, computes net brand discounts with live Google Sheets rules, embeds **SAP Business One DTW** upload sheets, and emails all final workbooks automatically.

---

## Part 1 — Simple End-to-End Workflow

### Workflow Flowchart

```mermaid
flowchart TD
    A["1. Monthly Trigger (1st of Month, 7:50 AM IST via Google Apps Script)"] --> B["2. GitHub Actions Runner (pipeline.yml)"]
    B --> C["3. MIS Portal Download (Previous Month Sales & Credit Notes)"]
    B --> D["4. Live Google Sheets Master Data (DSL SAP B1 MASTER DATA)"]
    C --> E["5. Per-Brand Excel & Return Processing"]
    D --> E
    E --> F["6. Embed SAP B1 DTW Tabs (Sheet, H, D)"]
    F --> G["7. Email Delivery (EMAIL_TO & EMAIL_CC, arrives ~7:54 AM IST)"]
    G --> H["8. Telegram Status Notification"]
```

### Quick 6-Step Overview

| Step | What Happens | Source / Output |
| :--- | :--- | :--- |
| **1. Scheduled Trigger** | Google Apps Script fires on the 1st of every month at **7:50 AM IST** (off-peak window) | `scripts/dsl_monthly_trigger.gs` → GitHub Actions `pipeline.yml` |
| **2. Download MIS Data** | Headless Chrome logs into MIS portal and downloads previous month raw files | `.tmp_work/` (`DSL_Sales_Raw.xlsx`, `DSL_Credit_Notes_Raw.xlsx`) |
| **3. Load Live Master Rules** | Reads active brands, discounts, thresholds, exclusions, and SAP settings live | Google Sheet `DSL SAP B1 MASTER DATA` (`SAP_MASTER_SHEET_ID`) |
| **4. Process Excel & Returns** | Filters `DSR` returns, applies exclusions, calculates flat or tiered discounts | Per-brand workbooks in `reports/` (`<BRAND> - BRAND DISCOUNT REPORT - <MONTH> <YEAR>.xlsx`) |
| **5. Generate SAP DTW Sheets** | Maps `Rep -> SlpCode`, customer cost center, warehouse, and VAT removal (`/ 1.18`) | Visible tabs `Sheet`, `H` (ORIN Header), and `D` (RIN1 Lines) |
| **6. Dispatch Report & Alert** | Sends light-mode HTML summary + all Excel workbooks via SMTP, then pings Telegram | Email to `EMAIL_TO` / `EMAIL_CC` + Telegram alert |

### Email Distribution (`EMAIL_TO` & `EMAIL_CC`)

| Field | GitHub Secret | Included Roles |
| :--- | :--- | :--- |
| **TO** | `EMAIL_TO` | Director - Finance, Senior Manager - Credit Evaluation, Senior Sales Manager - Auto Parts Department, Director - Auto Parts Department |
| **CC** | `EMAIL_CC` | Credit Control Assistant - Finance, Sales Coordinator - Auto Parts Department |

---

## Part 2 — Step-by-Step Excel Process (Simple Guide)

### Excel Processing Flowchart

```mermaid
flowchart TD
    CN["Raw Credit Notes (DSL_Credit_Notes_Raw.xlsx)"] --> CN1["Filter CUS. REF. NO. starting with DSR"]
    CN1 --> CN2["Sum Returns by REFERENCE INVOICE (Shared Sheet1 Lookup)"]

    SL["Raw Sales (DSL_Sales_Raw.xlsx)"] --> SL1["Normalize Columns & Split by Active Brand Group"]
    SL1 --> EX["Apply EXCLUDED_CUSTOMERS & EXCLUDED_SPO"]
    CN2 --> RM["Match DSR Returns Against Sales Invoices"]
    EX --> RM

    RM --> RD{"Return Check"}
    RD -->|"Full Invoice Return"| FG["Move to FULL GRN Sheet (Excluded)"]
    RD -->|"Partial Return"| PR["Highlight Row Red & Deduct Return Value"]
    RD -->|"No Return"| NR["Keep Full Invoice Value"]

    PR --> TH{"Customer Net Sales >= Min Threshold?"}
    NR --> TH

    TH -->|"Below Threshold"| NA["Move to NON ARCH Sheet (Excluded with REASON)"]
    TH -->|"Qualified (>= Threshold)"| DC{"Discount Type?"}

    DC -->|"Flat % (BRAND_MASTER)"| FL["Apply Flat Brand Discount %"]
    DC -->|"Tiered % (BRAND_TIERS)"| TR["Apply Tiered % (e.g., LEYPARTS 10% / 15% Net)"]

    FL --> OUT["Format Final <BRAND> Sheet (Red Tab)"]
    TR --> OUT
```

### Step-by-Step Excel Walkthrough

#### Step 1 — Prepare Shared `DSR` Credit Notes Lookup
* Reads `DSL_Credit_Notes_Raw.xlsx` (`DSL Sales Return Details - Spar`).
* Keeps only rows where `CUS. REF. NO.` starts with **`DSR`** and sorts them ascending.
* Sums return amounts per `REFERENCE INVOICE` into a shared lookup table (`Sheet1`) reused across all brands.

#### Step 2 — Normalize Raw Sales & Split Per Brand Workbook
* Reads `DSL_Sales_Raw.xlsx` (`DSL Sales Details - Spares`) once into memory and standardizes column names (`Cus.code`, `Rep`, `Lineamntwithoutvat`, `Line Vat Amnt`, `Lineamntwithvat`).
* Creates one clean workbook per active group in `BRAND_MASTER`: `GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, and `RDH`.

#### Step 3 — Remove Excluded Customers & Excluded Sales Reps
* Checks every row against live `EXCLUDED_CUSTOMERS` and `EXCLUDED_SPO` tabs.
* Excluded transactions are moved out of the main payout calculation into the hidden `NON ARCH` sheet with their exact `REASON`.

#### Step 4 — Match & Deduct `DSR` Sales Returns
* Matches each invoice number (`Docnum`) against the `DSR` return lookup:
  * **Full Return:** Entire invoice returned → moved to hidden `FULL GRN` sheet (no discount paid).
  * **Partial Return:** Return value subtracted from net sales and row highlighted in **red** for audit visibility.
  * **No Return:** Full sales value retained.

#### Step 5 — Check Customer Minimum Threshold & Calculate Discount
* Sums each customer's net eligible sales per brand (`Cus.code` subtotal) and compares against `Min Sales Threshold` in `BRAND_MASTER`:
  * **Below Threshold:** Moved to hidden `NON ARCH` sheet (`Below Threshold` reason).
  * **Qualified (`>= Threshold`):**
    * **Flat Discount (`BRAND_MASTER`):** Multiplies eligible sales by the brand's flat `Discount %`.
    * **Tiered Discount (`BRAND_TIERS`):** Applies bracketed rates (for example, `LEYPARTS`: `>= 25,000 -> 10%` and `>= 200,000 -> 15%`, net of `5%`/`10%` invoice discounts).

#### Step 6 — Format the Main `<BRAND>` Report Sheet
* Builds the red-tabbed `<BRAND>` summary grouped by customer with `SUBTOTAL` formulas, clean currency formatting, borders, and auto-fitted columns.

---

## Part 3 — SAP Business One DTW Process

### SAP DTW Flowchart

```mermaid
flowchart LR
    B["<BRAND> Discount Rows"] --> L["Lookup Live Google Master Data"]
    L --> L1["SPO_CODES (Rep -> SlpCode)"]
    L --> L2["BRAND_MASTER (ItemCode, Brand Costing Code, Warehouse S03/S04)"]
    L --> L3["SAP_SETTINGS (VAT 18%, Series 113, Tax VAT18, CC3 D03)"]

    L1 --> T["Transform Values"]
    L2 --> T
    L3 --> T

    T --> T1["Cost Center: DSCAxxxxx -> DSAxxxxx"]
    T --> T2["Remove 18% VAT: Gross Discount / 1.18"]

    T1 --> S["Embed 3 Visible DTW Tabs in Same Workbook"]
    T2 --> S
    S --> O1["Sheet (Working Check Table)"]
    S --> O2["H (SAP ORIN Credit Memo Header)"]
    S --> O3["D (SAP RIN1 Credit Memo Lines)"]
```

> [!IMPORTANT]
> **Strict No-Fallback Guardrail:** Every brand **must** explicitly define its `Warehouse Code` (`S03` or `S04`), `Discount %`, and `Min Sales Threshold` in `BRAND_MASTER`, and every `Rep` must exist in `SPO_CODES`. Global fallback keys (`WAREHOUSE_CODE`, `COSTING_CODE_5`, `DEFAULT_DISCOUNT_PCT`, `MIN_SALES_THRESHOLD`) are forbidden — if any required mapping is missing, the pipeline aborts cleanly before generating bad SAP upload rows.

---

## Part 4 — Final Excel Workbook Tabs Cheat Sheet

| Tab Name | Visibility | Purpose |
| :--- | :--- | :--- |
| **`<BRAND>`** (Red Tab) | **Visible** | Presentation-ready customer & invoice discount summary for Finance and Sales review |
| **`Sheet`** | **Visible** | Intermediate DTW working sheet showing `SlpCode`, `ItemCode`, `CostingCode`, and VAT-exclusive values |
| **`H`** | **Visible** | **SAP B1 DTW Header (`ORIN`)** — Ready-to-import Credit Note header rows (`Series 113`, posting date, tag) |
| **`D`** | **Visible** | **SAP B1 DTW Lines (`RIN1`)** — Ready-to-import Credit Note line items (`ItemCode`, `WhsCode`, `VatGroup`, `OcrCode3/4/5`) |
| `DSL Sales Details - Spares` | Hidden | Original normalized brand sales slice for audit traceability |
| `COPY` | Hidden | Clean copy of normalized brand sales used during processing |
| `CN` | Hidden | Filtered `DSR` credit note rows matched to this brand |
| `<BRAND> SALE` | Hidden | Intermediate pivot/staging sales sheet |
| `NON ARCH` | Hidden | Excluded customers, excluded SPOs, and under-threshold records with `REASON` column |
| `FULL GRN` | Hidden | Invoices fully reversed by `DSR` credit notes |
