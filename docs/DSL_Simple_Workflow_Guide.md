![DSL Logo](../assets/dsl_logo.png)

# DSL Brandwise Discount Automation — Process Guide

> Concise overview of how **DSL - Auto Parts** monthly brandwise discounts are fetched, calculated, formatted for SAP Business One, and delivered to management.

---

## Part 1 — Automated Monthly Workflow & Impact

```mermaid
flowchart TD
    A["1. Monthly Trigger (1st of Month, 7:50 AM IST · Google Apps Script)"] --> B["2. Cloud Pipeline (GitHub Actions Runner · Duplicate-Run Lock)"]
    B --> C["3. MIS Portal Download (Previous Month Sales & Credit Notes)"]
    B --> D["4. Google Master Sheet (DSL SAP B1 MASTER DATA · Live Rules)"]
    C --> E["5. Excel Calculation (Returns & Brand Discounts · 8 Workbooks)"]
    D --> E
    E --> F["6. SAP B1 DTW Tabs (Embed Sheet, H & D Upload Tabs)"]
    F --> G["7. Email Delivery (EMAIL_TO & EMAIL_CC · Arrives ~7:54 AM IST)"]
    G --> H["8. Cloud Report Archive & Telegram Notification"]
```

### Before vs. After Automation

| Process Area | Previous Manual Process | Automated Pipeline |
| :--- | :--- | :--- |
| **Monthly Preparation Time** | 30–60+ minutes of manual filtering, pivots & checks | **~3.5 to 4 minutes** fully unattended (`7:50 → 7:54 AM IST`) |
| **Rule & Rate Maintenance** | Spreadsheet formulas updated manually per brand file | Maintained centrally in **Google Sheets** (zero code edits needed) |
| **Error & Omission Risk** | Manual VLOOKUPs could miss returns or exclusions | Automated matching + built-in safety stops if any rule is missing |
| **SAP B1 Credit Memos** | Prepared separately after Excel discount sheets | `Sheet`, `H` & `D` upload tabs embedded automatically per brand |

### Email Distribution (`EMAIL_TO` & `EMAIL_CC`)

| Field | Secret Name | Management & Operations Recipients |
| :--- | :--- | :--- |
| **TO** | `EMAIL_TO` | Director - Finance, Senior Manager - Credit Evaluation, Senior Sales Manager - Auto Parts Department, Director - Auto Parts Department |
| **CC** | `EMAIL_CC` | Credit Control Assistant - Finance, Sales Coordinator - Auto Parts Department |

---

## Part 2 — Excel Processing Flow & Automatic Exclusions

```mermaid
flowchart TD
    CN["Raw Credit Notes (DSL_Credit_Notes_Raw.xlsx)"] --> RM["Match DSR Returns Against Sales Invoices (Docnum)"]
    SL["Raw Sales (DSL_Sales_Raw.xlsx)"] --> SL2["Split 8 Brand Workbooks & Apply Exclusions"]
    SL2 --> RM

    RM --> RD{"Return Check"}
    RD -->|"Full Return"| FG["Move to FULL GRN Tab (No Discount Paid)"]
    RD -->|"Partial Return"| PR["Highlight Red & Deduct Return"]
    RD -->|"No Return"| NR["Keep 100% Invoice Value"]

    PR --> TH{"Customer Sales >= Min Target?"}
    NR --> TH

    TH -->|"Below Target"| NA["Move to NON ARCH Tab (Reason Logged)"]
    TH -->|"Qualified"| DC["Apply Flat % (BRAND_MASTER) or Tiered % (LEYPARTS 10%/15%)"]
    DC --> OUT["Format Final <BRAND> Report Sheet (Red Tab)"]
```

### Active DSL Brand Groups Automated
`GABRIEL` • `GOGO` • `KLN FILTERS` • `LEYPARTS (Tiered 10% / 15%)` • `LUK` • `LUMAX` • `MERITOR` • `RDH`
*(Any new brand configured in Google Sheets `BRAND_MASTER` runs automatically with zero code edits.)*

### Automatic Exclusion Priority (Preserved in Hidden `NON ARCH` Tab)

| Order | Check Performed | Recorded Reason | Handling |
| :--- | :--- | :--- | :--- |
| **1** | Customer in active `EXCLUDED_CUSTOMERS` | Sheet `Reason` | Excluded (0 payout); logged in `NON ARCH` |
| **2** | Sales Rep in active `EXCLUDED_SPO` (e.g. `A103`) | Sheet `Reason` | Excluded (0 payout); logged in `NON ARCH` |
| **3** | Negative invoice discount (`Discount% < 0`) | `Negative Discount` | Removed before customer sales total check |
| **4** | Disallowed existing invoice discount | `Already Discounted` | Not counted toward threshold; moved to `NON ARCH` |
| **5** | Customer eligible total `< Min Sales Threshold` | `Below Threshold` | No brand payout for customer; moved to `NON ARCH` |

---

## Part 3 — Discount Calculation Rules & SAP Business One Flow

### Core Formulas

| Calculation | Formula / Rule | Explanation |
| :--- | :--- | :--- |
| **Partial Return Deduction** | `Remaining = Invoice With VAT - \|DSR Return\|` | `> 0` kept in **red**; `<= 0` moved to `FULL GRN` (0 payout) |
| **Flat Brand Discount** | `Discount Value = GROSS AMNT * Brand Discount %` | Rate read live from `BRAND_MASTER` |
| **Tiered Brand (`LEYPARTS`)** | Achieved tier rate − existing `Disc%` (on gross base) | `>= 25,000 -> 10%`, `>= 200,000 -> 15%` (net of 5% / 10%) |
| **SAP Ex-VAT Unit Price** | `UnitPrice = Discount Value / 1.18` (2 decimals) | Removes 18% VAT cleanly for SAP Credit Memo import |

```mermaid
flowchart LR
    B["<BRAND> Discount Lines"] --> L["Live Google Master (SPO_CODES, BRAND_MASTER, SAP_SETTINGS)"]
    L --> T1["Cost Center: DSCAxxxxx -> DSAxxxxx"]
    L --> T2["Remove 18% VAT: Discount Value / 1.18"]
    T1 --> O["3 Visible SAP Tabs: Sheet, H (ORIN Header), D (RIN1 Lines)"]
    T2 --> O
```

### Key SAP Posting Parameters
* **Document Type & Series:** Credit Memo Items (`dDocument_Items`) • Series `113` • Month-end posting date
* **Tax & Reference Tag:** `VAT18` • `NumAtCard` formatted as `"<Docnum> <Rate%> ADD BRAND WISE <MON>"`
* **Per-Brand Warehouse & 5 Costing Dimensions:** Explicit `S03`/`S04` per brand • `Dim 1:` Brand Code, `Dim 2:` Rep Code, `Dim 3:` `D03`, `Dim 4:` `DSAxxxxx`, `Dim 5:` Warehouse

---

## Part 4 — Final Workbook Tabs & Security Governance

### Final Excel Workbook Tabs

| Worksheet Tab | Visibility | Purpose |
| :--- | :--- | :--- |
| **`<BRAND>`** (Red Tab) | **Visible** | Management & Finance report with customer subtotals, red partial returns & Grand Total |
| **`Sheet`** | **Visible** | Verification sheet showing SAP Sales Employee (`SlpCode`), Item Code & Ex-VAT values |
| **`H`** (`ORIN`) | **Visible** | SAP B1 DTW **Credit Memo Header** (`Series 113`, posting date & reference) |
| **`D`** (`RIN1`) | **Visible** | SAP B1 DTW **Credit Memo Lines** (Item, Warehouse `S03`/`S04`, `VAT18` & Cost Centers) |
| `DSL Sales Details - Spares`, `COPY`, `CN`, `<BRAND> SALE`, `NON ARCH`, `FULL GRN` | Hidden | Raw sales slice, working copy, `DSR` returns, excluded records & full returns audit trail |

### Security, Governance & Safety Pillars
1. **Encrypted Credentials Only:** All 11 logins, Sheet IDs, SMTP credentials, and email lists live in encrypted GitHub Secrets (zero hardcoded values).
2. **Read-Only Master Access:** Google Sheets uses `spreadsheets.readonly` scope — automation cannot overwrite master rates or exclusions.
3. **Zero Silent Guessing Stop:** Global fallback warehouse/rate defaults are disabled; any missing mapping aborts cleanly before emailing.
4. **Duplicate-Run Lock & Alerts:** Monthly scheduler blocks repeat runs in the same month, and Telegram alerts confirm completion or early stops.
