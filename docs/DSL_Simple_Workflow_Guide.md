![DSL Logo](../assets/dsl_logo.png)

# DSL Brandwise Discount Automation — Process & Workflow Guide

> Simple overview of how the **DSL - Auto Parts** monthly brandwise discount report runs automatically from MIS data download to Excel calculation, SAP Business One preparation, and management email delivery.

---

## Part 1 — Automated Monthly Workflow

### Flowchart 1 — End-to-End Monthly Process

```mermaid
flowchart TD
    A["1. Monthly Schedule (1st of Month, 7:50 AM IST · Google Apps Script)"] --> B["2. Cloud Pipeline (GitHub Actions Runner · Protected Lock)"]
    B --> C["3. MIS Portal Download (Previous Month Sales & Credit Notes)"]
    B --> D["4. Live Google Master Data (DSL SAP B1 MASTER DATA · Read-Only)"]
    C --> E["5. Excel Calculation Engine (Returns, Exclusions & Brand Discounts)"]
    D --> E
    E --> F["6. SAP B1 DTW Tabs (Add Sheet, H & D Upload Tabs)"]
    F --> G["7. Management Email Delivery (EMAIL_TO & EMAIL_CC · ~7:54 AM IST)"]
    G --> H["8. Saved Report Archive & Telegram Status Alert"]
```

### Quick Stage Summary

| Stage | What Happens | Source / Output |
| :--- | :--- | :--- |
| **1. Schedule** | Starts automatically on the 1st of every month at **7:50 AM IST** (with duplicate-run protection) | Monthly Trigger → Automated Pipeline |
| **2. Portal Export** | Securely logs into the MIS Portal and downloads the previous month's Sales and Credit Notes reports | `DSL_Sales_Raw.xlsx` & `DSL_Credit_Notes_Raw.xlsx` |
| **3. Live Master** | Reads live brand discount rates, thresholds, exclusions, and SAP rules from Google Sheets (read-only) | Google Sheet `DSL SAP B1 MASTER DATA` |
| **4. Excel Process** | Matches `DSR` returns, removes excluded records, checks minimum targets, and calculates payouts | `reports/<BRAND> - BRAND DISCOUNT REPORT - <MON> <YEAR>.xlsx` |
| **5. SAP B1 DTW** | Converts approved discounts into SAP Credit Memo format and removes 18% VAT (`/ 1.18`) | Visible tabs `Sheet`, `H` (Header), and `D` (Lines) |
| **6. Delivery** | Emails summary table + all 8 brand workbooks by ~7:54 AM IST, saves archive, and notifies via Telegram | `EMAIL_TO` / `EMAIL_CC` + Report Archive + Telegram |

### Email Distribution (`EMAIL_TO` & `EMAIL_CC`)

| Field | Configuration | Included Management & Operations Recipients |
| :--- | :--- | :--- |
| **TO** | `EMAIL_TO` | Director - Finance, Senior Manager - Credit Evaluation, Senior Sales Manager - Auto Parts Department, Director - Auto Parts Department |
| **CC** | `EMAIL_CC` | Credit Control Assistant - Finance, Sales Coordinator - Auto Parts Department |

---

## Part 2 — Step-by-Step Excel Calculation Process

### Flowchart 2 — How Each Brand Excel Report Is Prepared

```mermaid
flowchart TD
    CN["Raw Credit Notes (DSL_Credit_Notes_Raw.xlsx)"] --> CN1["Step 1: Filter DSR Returns & Sum by Reference Invoice"]
    SL["Raw Sales (DSL_Sales_Raw.xlsx)"] --> SL1["Step 2 & 3: Split 8 Brand Workbooks & Apply Approved Exclusions"]
    CN1 --> RM["Step 4: Match DSR Returns Against Invoices (Docnum)"]
    SL1 --> RM

    RM --> RD{"Return Check"}
    RD -->|"Full Return"| FG["Move to FULL GRN Sheet (No Discount Paid)"]
    RD -->|"Partial Return"| PR["Highlight Red & Deduct Return Value"]
    RD -->|"No Return"| NR["Keep 100% Invoice Value"]

    PR --> TH{"Customer Total >= Min Target?"}
    NR --> TH

    TH -->|"Below Target"| NA["Move to NON ARCH Sheet (Reason Noted)"]
    TH -->|"Qualified"| DC["Step 5: Apply Flat % (BRAND_MASTER) or Tiered % (BRAND_TIERS)"]
    DC --> OUT["Step 6: Format Final <BRAND> Report Sheet (Red Tab)"]
```

### Simple 6-Step Excel Walkthrough
1. **Shared `DSR` Return Lookup (`Sheet1`):** Reads raw credit notes once, keeps return rows starting with `DSR`, and totals return amounts per `REFERENCE INVOICE`.
2. **Split Per Brand Workbook:** Reads raw sales once and creates 8 clean brand workbooks (`GABRIEL`, `GOGO`, `KLN FILTERS`, `LEYPARTS`, `LUK`, `LUMAX`, `MERITOR`, `RDH`).
3. **Apply Approved Exclusions (`NON ARCH`):** Moves blocked customers (`EXCLUDED_CUSTOMERS`), excluded reps (`EXCLUDED_SPO`), negative discounts, and disallowed pre-discounted rows to hidden `NON ARCH` with clear reasons.
4. **Deduct Sales Returns:** Moves 100% returned invoices to hidden `FULL GRN` (0 payout), and deducts partial returns while highlighting those rows in **red** for easy review.
5. **Minimum Sales & Discount Rate:** Checks each customer's eligible net total against `Min Sales Threshold`, then applies flat `BRAND_MASTER` `%` or tiered `BRAND_TIERS` brackets (e.g., `LEYPARTS`).
6. **Format Management Sheet:** Builds the red-tabbed `<BRAND>` summary grouped by customer with customer subtotals, overall Grand Total, and clean borders.

---

## Part 3 — Business Rules & Simple Worked Examples

### 3.1 Exclusion Rules Applied Automatically (In Priority Order)

| Order | Check Performed | Recorded Reason | How It Is Handled |
| :--- | :--- | :--- | :--- |
| **1** | Customer listed in `EXCLUDED_CUSTOMERS` | Sheet `Reason` column | Excluded with 0 discount; stored in hidden `NON ARCH` tab |
| **2** | Sales Rep listed in `EXCLUDED_SPO` (e.g., `A103`) | Sheet `Reason` column | Excluded with 0 discount; stored in hidden `NON ARCH` tab |
| **3** | Invoice has negative discount (`Discount% < 0`) | `Negative Discount` | Removed before customer eligibility total is calculated |
| **4** | Invoice already carries a disallowed invoice discount | `Already Discounted` | Not counted toward minimum sales target; moved to `NON ARCH` |
| **5** | Customer eligible sales below `Min Sales Threshold` | `Below Threshold` | No brand discount paid for that customer; moved to `NON ARCH` |

### 3.2 How Discounts & SAP Amounts Are Calculated

| Calculation Step | Simple Rule / Formula | Business Explanation |
| :--- | :--- | :--- |
| **Customer Eligible Total** | Sum of valid `INVOICE AMNT WITH VAT` per customer | Already-discounted and negative-discount invoices are excluded first |
| **Partial Return Deduction** | `Remaining = Invoice With VAT - \|DSR Return\|` | If `Remaining > 0`: kept in **red**; if `<= 0`: moved to `FULL GRN` |
| **Allowed Invoice Gross-Up** | `GROSS AMNT = Invoice With VAT / (100 - Disc%) * 100` | Restores gross base only when netting is allowed (e.g., `LEYPARTS` 5% / 10%) |
| **Flat Brand Discount** | `Discount Value = GROSS AMNT * Brand Discount %` | Rate read directly from live `BRAND_MASTER` tab |
| **Tiered Brand (`LEYPARTS`)** | Pick highest achieved tier & subtract existing `Disc%` | `>= 25,000 -> 10%`, `>= 200,000 -> 15%` (net of existing 5% or 10% invoice discount) |
| **SAP Ex-VAT Unit Price** | `UnitPrice = Discount Value / 1.18` (rounded to 2 decimals) | Removes 18% VAT cleanly for SAP Credit Note upload |

### 3.3 Two Simple Worked Examples

* **Example 1 — Standard 5% Brand with Partial Return (e.g., `GABRIEL`):**
  * Customer `DSCA12345` has an invoice of **100,000.00** (`0%` invoice discount) and customer total `120,000.00` (meets `25,000` minimum).
  * Matched `DSR` return = **20,000.00** → Net eligible base = `100,000.00 - 20,000.00` = **80,000.00** (row highlighted **red**).
  * 5% Brand Discount = `80,000.00 × 5%` = **4,000.00** → SAP Cost Center = **DSA12345** → SAP Credit Note Unit Price (`÷ 1.18`) = **3,389.83**.
* **Example 2 — Tiered `LEYPARTS` + 5% Existing Invoice Discount:**
  * Customer `DSCA14010` has an invoice of **285,000.00** (`5%` invoice discount), total `285,000.00 >= 200,000` → qualifies for **Tier 2 (15% target)**.
  * Restored gross base = `285,000.00 / (100 - 5) × 100` = **300,000.00**.
  * Net brand rate (`15% - 5% = 10%`) → Discount Value = `300,000.00 × 10%` = **30,000.00** → SAP Cost Center = **DSA14010** → SAP Unit Price (`÷ 1.18`) = **25,423.73**.

---

## Part 4 — SAP Business One Output, Workbook Tabs & Security Controls

### Flowchart 3 — Generating SAP B1 DTW Upload Tabs (`Sheet`, `H`, `D`)

```mermaid
flowchart LR
    B["<BRAND> Discount Lines"] --> L["Live Google Master (SPO_CODES, BRAND_MASTER, SAP_SETTINGS)"]
    L --> T1["Cost Center: DSCAxxxxx -> DSAxxxxx"]
    L --> T2["Remove 18% VAT: Discount Value / 1.18"]
    T1 --> O["3 Visible Tabs: Sheet (Check), H (ORIN Header), D (RIN1 Lines)"]
    T2 --> O
```

### What Is Inside Each Final Excel Workbook

| Worksheet Tab | Visibility | Purpose for Management, Finance & SAP Upload |
| :--- | :--- | :--- |
| **`<BRAND>`** (Red Tab) | **Visible** | Main customer & invoice discount breakdown with customer subtotals and Grand Total |
| **`Sheet`** | **Visible** | Verification table showing mapped Sales Employee, Item Code, Cost Centers & Ex-VAT values |
| **`H`** | **Visible** | SAP Business One DTW **Credit Memo Header (ORIN)** — Series `113`, posting date & invoice ref |
| **`D`** | **Visible** | SAP Business One DTW **Credit Memo Lines (RIN1)** — Item, Warehouse (`S03`/`S04`), `VAT18` & Cost Centers |
| `DSL Sales Details - Spares`, `COPY`, `CN`, `<BRAND> SALE` | Hidden | Original raw sales slice, working copy, matched `DSR` returns & customer total lookup (audit trail) |
| `NON ARCH` / `FULL GRN` | Hidden | Excluded customers, excluded reps & below-target rows with reasons (`NON ARCH`) + full returns (`FULL GRN`) |

### Security, Governance & Safety Controls

* **Encrypted Credentials Only:** All 11 passwords, portal URLs, Sheet IDs, and email lists are stored in encrypted GitHub Secrets (zero hardcoded values in code or documents).
* **Read-Only Google Sheets:** Automation accesses `DSL SAP B1 MASTER DATA` with strict read-only permissions — it can never alter master rates or exclusions.
* **No-Guesswork Safety Stop:** If any brand warehouse, discount rate, threshold, or sales rep code is missing, the process stops cleanly before sending any report or SAP upload sheet.
* **Duplicate-Run Lock & Alerts:** The monthly scheduler prevents duplicate runs in the same month, and Telegram immediately notifies the team whether a run succeeded or stopped early.

---

## Part 5 — Real Excel Output Views: Brand Discount & Audit Sheets (November 2026)

### 1. Main Brand Report Tab (`RDH` Red Tab)
*(Shows customer groupings, **red-highlighted partial `DSR` return on Row 6**, and Grand Total)*

![RDH Main Brand Report View](excel_views/01_brand_report_view.png)

### 2. Hidden Exclusion Audit Tab (`NON ARCH` — RDH)
*(Isolates Excluded Customers, Excluded SPOs, Negative/Already-Discounted invoices, and Below-Target records with `REASON`)*

![NON ARCH Exclusion Audit View](excel_views/02_non_arch_view.png)

### 3. Hidden Full-Return Tab (`FULL GRN` — LEYPARTS)
*(Isolates invoices 100% reversed by `DSR` Credit Notes with zero payout)*

![FULL GRN Full Return View](excel_views/03_full_grn_view.png)

---

## Part 6 — Real Excel Output Views: SAP Business One DTW Tabs (November 2026)

### 4. DTW Working Verification Tab (`Sheet` — RDH)
![SAP Working Verification Sheet](excel_views/04_sap_sheet_view.png)

### 5. SAP B1 Credit Memo Header Tab (`H` / ORIN — RDH)
![SAP ORIN Header View](excel_views/05_sap_h_orin_view.png)

### 6. SAP B1 Credit Memo Lines Tab (`D` / RIN1 — RDH)
![SAP RIN1 Lines View](excel_views/06_sap_d_rin1_view.png)
