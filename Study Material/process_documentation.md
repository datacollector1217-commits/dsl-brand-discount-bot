# DSL Brand Discount Report Automation - Process Documentation

> **Note:** This technical reference documents the exact Excel formatting, calculation rules, exclusion priority, and SAP Business One DTW schema implemented in the unified **DSL Brand Discount Bot** ([`src/fully_automated_bot.py`](../src/fully_automated_bot.py) and [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py), launched via `run_all.bat`). See [`docs/Ekway_Automation_Process_Guide.md`](../docs/Ekway_Automation_Process_Guide.md) for the high-level overview.

---

## 🛠️ Prerequisites & Setup

Ensure **Python 3.11+** is installed and install dependencies from [requirements.txt](../requirements.txt):

```bash
pip install -r requirements.txt
```

---

## 🚀 How to Run the Process

### Automated Execution (Current DSL Pipeline)
Double-click `run_all.bat` or run `python src/fully_automated_bot.py` from the project root (optional flags: `--month <M> --year <Y>`, `--headful`, `--download-only`). One execution runs all stages end-to-end:

1. **Selenium Portal Downloader**: Fetches the previous month's **`DSL - Auto Parts`** (`value="Spares"`) Sales (`DSL_Sales_Raw.xlsx`) and Credit Notes (`DSL_Credit_Notes_Raw.xlsx`) into `.tmp_work/`.
2. **Live Google Sheets Master Load (`DSL SAP B1 MASTER DATA`)**: Loads `SPO_CODES` (166 active DSL reps), `BRAND_MASTER` (161 active brands / 164 keys with `Discount %`, `Min Sales Threshold`, and per-brand `Warehouse Code` `S03`/`S04`), `EXCLUDED_CUSTOMERS` (18 active `DSCA...` accounts with live `Reason`), `EXCLUDED_SPO` (`A103` with live `Reason = Excluded SPO`), `SETTINGS` (`CASH_DISCOUNT_RATES = NONE`), and `SAP_SETTINGS` from Google Sheet `19YCzbhqUQ1mUV0nXEq4H6sYHPFaUYDWs0ZpRJgw2PEc` via `config/service_account.json` (or `GOOGLE_SERVICE_ACCOUNT_JSON`). **Strictly aborts (`ValueError`) if any fallback is configured or any required brand attribute is blank.**
3. **Credit Notes Processing (Level 2 Part 1)**: Filters `DSR` and `ESR` return rows once and computes the shared return lookup table (`Sheet1`).
4. **Per-Brand Sales & Returns Processing (Level 1 + Level 2 Part 2)**: Reads `DSL Sales Details - Spares` once in memory and generates a separate lightweight workbook for each configured brand group under `reports\<Brand Name> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`.
5. **SAP B1 DTW Upload Tabs (`src/convert_to_sap_dtw.py`)**: Embeds visible `Sheet`, `H` (218-column `ORIN`), and `D` (171-column `RIN1`) directly after `ADD DIS` inside every brand workbook before cleanup and email dispatch.

---

## 📊 Sales Processing Steps Explained

### 1. Single-Pass Raw Loading & DSL Header Normalization
*   The raw worksheet **`DSL Sales Details - Spares`** (~80,000 rows across ~160 brands) is read into a `pandas` DataFrame **once** in `main()`.
*   DSL portal headers are normalized automatically:
    *   `Cus. code` → `Cus.code`
    *   `Rep.` → `Rep`
    *   `Line Amount Without VAT.` → `Lineamntwithoutvat`
    *   `Line VAT. Amnt.` → `Line Vat Amnt`
    *   `Line Amount With VAT` → `Lineamntwithvat`
*   Only rows belonging to the active brand group are written into each brand workbook's hidden `DSL Sales Details - Spares` sheet, keeping output files lightweight (`~130 KB`–`460 KB` instead of `11+ MB`).

### 2. Chronological Date Sorting (Oldest to Newest)
*   All brand-group rows are sorted by **`Docdate`** oldest to newest before separating `CN` and `IN` records.
*   The earliest valid `Docdate` determines the dynamic `<MONTH YEAR>` label (e.g., `OCTOBER 2026`) used in titles and filenames.

### 3. Separation of Credit Notes (`CN`) vs. Sales Invoices (`COPY`) & Pure Sales (`IN + CN`)
*   **`CN` Sheet**: Contains all brand-group rows where `Doctype == "CN"`.
*   **`COPY` & Detail Sheets**: Strictly retain `Doctype == "IN"` invoices only — **no `CN` document numbers are added to `<BRAND>`, `ADD DIS`, or `NON ARCH`**.
*   **Pure Net Sales (`IN + CN`)**: Both `IN` and `CN` rows are summed per customer (`Lineamntwithvat`) inside `<BRAND> SALE` and Column B (`TOTAL SALE`), and evaluated against the brand's `Min Sales Threshold`.

### 4. Configured Brand Groups & Per-Brand Rules

| Report Brand | Raw Brand(s) Filtered | SAP `ItemCode` | `CogsOcrCo` | Min Net Sales (LKR) | `Discount %` | Warehouse & `CogsOcrCo5` |
| :--- | :--- | :--- | :--- | ---: | ---: | :--- |
| **`GABRIEL`** | `GABRIEL` | `DSAS20461` | `B100` | `75,000` | `5%` | `S03` |
| **`GOGO`** | `GOGO` | `DSAS20546` | `B103` | `75,000` | `10%` | `S03` |
| **`KLN FILTERS`** | `KLN FILTERS` *(only; excludes `KLN`)* | `DSAS20456` | `B107` | `10,000` | `5%` | `S04` |
| **`LUK`** | `LUK CLUTCH D/C`, `LUK` | `DSAS20686` | `B147` | `100,000` | `10%` | `S03` |
| **`LUMAX`** | `LUMAX` | `DSAS20635` | `B148` | `50,000` | `5%` | `S03` |
| **`MERITOR`** | `MERITOR` + `MERITOR CLUTCH` | `DSAS20624` / `DSAS20913` | `B150` / `B245` | `100,000` *(combined)* | `5%` | `S03` |
| **`RDH`** | `RDH` | `DSAS20629` | `B152` | `50,000` | `5%` | `S03` |
| **`LEYPARTS`** *(tiered)* | `LEYPARTS` | `DSAS20697` | `B146` | `25,000` / `200,000` | `TIERED` (`10%` / `15%` net `5%, 10`) | `S03` |

*   **Multi-Brand Combination (`MERITOR`)**: `MERITOR` and `MERITOR CLUTCH` are consolidated into one brand group (`MULTI_BRAND_GROUPS = {"3BS", "MERITOR"}`). Combined net sales across both brands determine threshold eligibility (`100,000`), and Column M (`BRAND`, light green fill `#C1F0C8`) preserves each invoice's exact sub-brand for SAP DTW `ItemCode` and `COGSCostingCode2` mapping.
*   **Tiered & Netted Rules (`LEYPARTS` via `BRAND_TIERS`)**: `BRAND_MASTER` sets `Discount % = TIERED` and `Min Sales Threshold = 25000`, while `BRAND_TIERS` sets `< 25,000 -> Below Threshold`, `25,000 <= net < 200,000 -> 10%`, and `>= 200,000 -> 15%`, with `Net Existing Disc = Y` and `Allowed Invoice Disc % = 5, 10`. Eligible `5%`/`10%` invoices gross up `GROSS AMNT` (`=I{row}/95*100` or `=I{row}/90*100`) and net `ADD DIS = target_rate - disc%` (while `disc% >= target_rate`, e.g. `10%` on a `<200k` customer, goes to `NON ARCH` as `Already Discounted`). Partial CN returns on those rows deduct CN first and then gross up `(inv_with_vat - cn_val) / (100 - disc%) * 100`.

### 5. Summary, Detail & `NON ARCH` Sheet Generation (Per Brand Workbook)

1.  **Summary Sheet (`<BRAND> SALE`)**:
    *   Aggregates net (`IN + CN`) `Lineamntwithvat` per unique `Cus.code`.
    *   Row 3 headers (`Row Labels`, `Sum of Lineamntwithvat`), Row 4+ sorted by `Cus.code`, yellow `Grand Total` row at the bottom. Hidden in final output.
2.  **Detail Sheet (`<BRAND>`)**:
    *   Grouped `Doctype = "IN"` invoices by `Cus.code`, `Cus.name`, `Discount%`, `Docnum`, `Rep` (plus `Brand` for `MERITOR`), with `TOTAL SALE` looked up from `<BRAND> SALE`.
    *   **Standard Columns (A–L)**: `Cus.code`, `TOTAL SALE`, `Cus.name`, `Docnum`, `Discount%`, `Rep`, `INVOICE AMNT W/O VAT`, `VAT AMNT`, `INVOICE AMNT WITH VAT`, `GROSS AMNT`, `ADD DIS`, `ADD VALUE`.
    *   **`MERITOR` Column M**: `BRAND` (`MERITOR` or `MERITOR CLUTCH`), light green fill (`#C1F0C8`).
    *   **Formulas**:
        *   Because `SETTINGS` sets `CASH_DISCOUNT_RATES = NONE` for DSL, no cash discount gross-up is applied: `GROSS AMNT` starts as `=I{row}`.
        *   `ADD DIS` (Col K) uses the brand's exact `Discount %` from `BRAND_MASTER` Column G (no fallback).
        *   `ADD VALUE` (Col L) uses `=J{row}*K{row}`.
    *   Row 1 title: `<BRAND> - ADDITIONAL DISCOUNT REPORT (<MONTH YEAR>)` (bold, size 12, underlined). Yellow `Grand Total` row at bottom.
3.  **`NON ARCH` Sheet (Strict 5-Tier Exclusion Priority)**:
    *   Consolidates all excluded `Doctype = "IN"` invoices for that brand group with `ADD DIS = 0%` and `ADD VALUE = 0.0`.
    *   **Evaluation Order (first match wins)**:
        1. **`EXCLUDED_CUSTOMERS`**: Active `DSCA...` code in Google Sheets `EXCLUDED_CUSTOMERS` → uses that row's live `Reason` column.
        2. **`EXCLUDED_SPO`**: Active rep code in Google Sheets `EXCLUDED_SPO` (e.g. `A103`) → uses that row's live `Reason` column (`Excluded SPO`), taking precedence over negative or already-discounted flags.
        3. **`Discount% > 0`**: Any invoice already carrying a positive discount (e.g., `5%`) → `Already Discounted`.
        4. **`Discount% < 0`**: Any invoice carrying a negative discount → `Negative Discount`.
        5. **`clean_total_sale < brand_min_threshold`**: Net (`IN + CN`) pure sales below the brand's `BRAND_MASTER` Column H threshold → `Below Threshold`.
    *   Columns A–N: `Cus.code`, `TOTAL SALE`, `Cus.name`, `Docnum`, `Discount%`, `Rep`, `INVOICE AMNT W/O VAT`, `VAT AMNT`, `INVOICE AMNT WITH VAT`, `GROSS AMNT`, `ADD DIS`, `ADD VALUE`, `BRAND`, `REASON`.

---

## 🎨 Layout Formatting (Values & Number Formatting)

1.  **Gridlines:** Explicitly enabled across all sheets.
2.  **Aptos Narrow Font:** Applied consistently across data, headers, and total rows.
3.  **Brand Highlighting:** Yellow fill (`#FFFF00`) on Column P in `COPY`; light green fill (`#C1F0C8`) on Column M (`BRAND`) in `MERITOR`, `FULL GRN`, and `NON ARCH`.
4.  **Return Highlights:** Partial return rows on brand sheets use **Red text** (`#FF0000`) with **Green text** (`#008000`) on the remaining balance cell (`GROSS AMNT`).
5.  **Dynamic Column Auto-fit:** Fast `iter_cols(values_only=True)` scanning measures formatted numeric lengths (commas/decimals), starts at Row 3 on titled sheets, adds `+3` padding (min width `10`), and estimates formula cell widths from Column I to prevent `###` clipping.
6.  **Grand Total Yellow Fill:** Solid yellow (`#FFFF00`) with thin top and double-line bottom accounting borders.

---

## 🔒 Worksheet Visibility & SAP B1 DTW Tabs

Each per-brand workbook saved to **`reports\<Brand Name> - BRAND DISCOUNT REPORT - <MONTH YEAR>.xlsx`** hides all **6** supporting sheets (and does not create a duplicate `ADD DIS` sheet):
- `DSL Sales Details - Spares` (brand-filtered raw subset)
- `COPY` (sales `IN` block)
- `CN` (credit notes)
- `<BRAND> SALE` (`IN + CN` pure sales lookup)
- `NON ARCH` (exclusions audit)
- `FULL GRN` (fully returned invoices)

And displays **4 visible tabs** in exact order:
- **`<BRAND>`** — Active monthly brand discount schedule (Red tab `#FF0000`, e.g. `GOGO`, `KLN FILTERS`, `MERITOR`).
- **`Sheet`** — Working SAP B1 mapping table (Row 1 header `#1F4E3D`, `freeze_panes = "A2"`).
- **`H`** — **218-column** SAP B1 DTW Credit Memo Header (`ORIN`) template (`Series = 113`, `DocType = dDocument_Items`, `Comments`/`JournalMemo = CREDIT NOTE - ADDITIONAL DISCOUNTS`, `NumAtCard = <Docnum> <pct>%  ADD BRAND WISE <MONTH>`, `SalesPersonCode` from `SPO_CODES`, trailing DSL UDF columns matching `REEF_006.xlsx`).
- **`D`** — **171-column** SAP B1 DTW Credit Memo Lines (`RIN1`) template (`ItemCode` & `COGSCostingCode` from `BRAND_MASTER`, `COGSCostingCode2` = Rep, `UnitPrice = ADD VALUE / 1.18`, `TaxCode = VAT18`, `COGSCostingCode3 = D03`, `COGSCostingCode4` mapped `DSCA`→`DSA`/`DSCE`→`DSE`/`DSCT`→`DST`, and both `WarehouseCode` & `COGSCostingCode5` strictly populated per brand from `BRAND_MASTER` Column I: `S03` or `S04`).

---

## 🚫 Strict No-Fallback Guardrails

Both `src/fully_automated_bot.py` and `src/convert_to_sap_dtw.py` enforce hard aborts (`ValueError`) whenever fallback behavior is attempted or required master fields are incomplete:
*   `SAP_SETTINGS` must **never** contain `WAREHOUSE_CODE` or `COSTING_CODE_5`.
*   Every processed brand in `BRAND_MASTER` must explicitly specify `ItemCode`, `Brand Costing Code`, `Discount %` (percentage or `TIERED`), `Min Sales Threshold`, and `Warehouse Code` (and any `TIERED` brand must have matching active bracket rows in `BRAND_TIERS`).
*   `SPO_CODES`, `BRAND_MASTER`, `EXCLUDED_CUSTOMERS`, and `EXCLUDED_SPO` must all be present in Google Sheets.
*   Verify anytime with: `python src/convert_to_sap_dtw.py --test-sheets`.

---

# DSL Credit Notes Details Automation - Process Documentation

Implemented as `run_credit_notes_processing()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py).

1.  **File & Column Discovery**: Reads `DSL Credit Notes Details.xlsx` (`DSL Sales Return Details - Spar`) and dynamically maps `CUS. REF. NO.`, `REFERENCE INVOICE`, and `LINE AMT. WITH VAT.`.
2.  **Filtering & Sorting `DSR` / `ESR` Rows**: Retains rows where `CUS. REF. NO.` starts with **`"DSR"`** or **`"ESR"`** (case-insensitive), sorts ascending, deletes non-matching rows, and resizes native Excel table `dsl_sales_return_details_spar`.
3.  **Summary Generation (`Sheet1`)**: Groups retained return rows by `REFERENCE INVOICE`, sums `LINE AMT. WITH VAT.`, and writes a formatted lookup table starting on Row 3 with a yellow `Grand Total` row.

---

# DSL Sales Returns Application & `FULL GRN` - Process Documentation

Implemented as `run_returns_processing()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py), followed by `append_sap_dtw_sheets_to_workbook()` in [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py).

1.  **Lookup Return Values**: Reads `Sheet1` from `DSL Credit Notes Details Processed.xlsx` and converts return sums to positive absolute values keyed by `REFERENCE INVOICE`.
2.  **Brand Sheet Deductions**:
    *   Inserts helper columns `REF INV` and `VALUE` at the right edge (Columns M & N for standard single-brand sheets; Columns N & O for `MERITOR` to preserve its `BRAND` column).
    *   **Partial Return (`GROSS AMNT - CN_VALUE > 0`)**: Keeps row on brand sheet, updates `GROSS AMNT` to remaining balance, formats row text **Red** (`#FF0000`) and `GROSS AMNT` **Green** (`#008000`), and restores `ADD VALUE = J{row}*K{row}`.
    *   **Full / Over-Return (`GROSS AMNT - CN_VALUE <= 0`)**: Removes row from brand sheet and moves it to `FULL GRN` with remaining credit (`CN_VALUE - GROSS AMNT`) recorded.
3.  **`FULL GRN` & Circular Reference Prevention**: Writes `0.0` instead of `=SUM(L4:L3)` when a brand has zero fully returned invoices.

---

# 📥 Reports Downloader & Troubleshooting

Implemented as `run_downloader()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py).

*   **Dynamic Date Range**: Automatically calculates the previous calendar month (`01/MM/YY` to last day), handling year rollovers cleanly, with optional `--month <M> --year <Y>` CLI overrides.
*   **Department Selection**: Selects **`DSL - Auto Parts`** (`value="Spares"`, tag `"DSL"`) on both **Invoice Wise Sales Details** (`DSL_Sales_Raw.xlsx`) and **Credit Notes Detail Report - Dealer-Wise** (`DSL_Credit_Notes_Raw.xlsx`).
*   **Observed Runtime (Off-Peak MIS Portal)**: Measured on GitHub Actions (`ubuntu-latest`, 8 active brands including `LEYPARTS`) during **off-peak MIS portal hours** (non-peak load — peak office hours may take longer):
    *   **MIS Portal Download (`1m 48s` / `108s`)**: Chrome setup/login/navigation `22s`, Sales report `73s` (`30s` refresh + `43s` XLSX export), Credit Notes `13s` (`4s` refresh + `9s` XLSX export).
    *   **Processing, SAP DTW & Email (`1m 32s` / `92s`)**: Google Sheets rules `1s`, Credit Notes processing `20s`, raw sales load + 8 brand workbooks & SAP DTW `56s`, email aggregation & SMTP dispatch (`8` attachments) `15s`.
    *   **Total**: **`3m 20s` (`200s`)** script runtime (**`~3m 50s`** full GitHub Actions job including runner setup and artifact upload). Automated runs trigger via [`scripts/dsl_monthly_trigger.gs`](../scripts/dsl_monthly_trigger.gs) at **exact 7:45 AM IST** on the 1st of each month (off-peak MIS window) for **~7:49 AM IST** delivery.
*   **PermissionError**: If a target workbook in `reports\` is open in Excel (`~$*.xlsx` lock file), close Excel and re-run.
*   **Refresh SAP DTW Only**: Run `python src/convert_to_sap_dtw.py --no-prompt` to regenerate `Sheet`, `H`, and `D` tabs on existing workbooks in `reports\`.
