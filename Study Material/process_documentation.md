# Ekway Sales Report Automation - Process Documentation

> **Note:** This reference document originated with the modular script breakdown (`scripts/process_*.py` & `Download Process/main.py`) and captures the detailed Excel formatting/business rules. The live production pipeline is now unified in [`src/fully_automated_bot.py`](../src/fully_automated_bot.py) and [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py) (launched via `run_all.bat`). See [`docs/Ekway_Automation_Process_Guide.md`](../docs/Ekway_Automation_Process_Guide.md) for the current architecture.

---

## 🛠️ Prerequisites & Setup

To run this process on any computer, ensure **Python 3.11+** is installed and install dependencies from [requirements.txt](../requirements.txt):

### Installation Command
Run this command in your command prompt (cmd) or terminal to install the dependencies:
```bash
pip install -r requirements.txt
```

---

## 🚀 How to Run the Process

### Automated Execution (Current Pipeline)
Simply **double-click `run_all.bat`** (or run `python src/fully_automated_bot.py` from the project root). This executes all stages automatically in one run:
1. **Selenium Portal Downloader**: Fetches the previous month's Sales and Credit Notes spreadsheets into `.tmp_work/`.
2. **Sales Discount Report (Level 1)**: Processes raw sales details using dynamic per-brand `Discount %` loaded from Google Sheets `BRAND_MASTER` (defaulting missing brands to `10%`).
3. **Credit Notes Processing (Level 2 Part 1)**: Filters ESR rows and computes return lookup totals.
4. **Returns & GRN Application (Level 2 Part 2)**: Applies deductions, moves full returns to `FULL GRN`, builds `ADD DIS`, and writes the workbook to `reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`.
5. **SAP B1 DTW Upload Tabs (`src/convert_to_sap_dtw.py`)**: Fetches `SPO_CODES` and `BRAND_MASTER` from Google Sheets (`1c0X36lEbGf8_0FLM3c37cKX-wgrRTeUasUwoYu9ED0w` via `config/service_account.json`) and embeds visible `Sheet`, `H`, and `D` tabs right after `ADD DIS` inside the same report file before emailing.


---

## 📊 Process Steps Explained

Below is the exact list of steps that the automation script performs:

### 1. Chronological Date Sorting (Oldest to Newest)
*   **Sorting Step:** Before filtering or cutting data, the script automatically sorts the entire dataset by **`Docdate`** from oldest to newest.
*   **Why:** This guarantees that both the final `CN` sheet and all individual brand blocks in the `COPY` sheet are in chronological order.
*   **Dynamic Title Date:** The script dynamically parses the oldest valid `Docdate` from this sorted data to extract the Month and Year (e.g. `MAY 2026`) used in sheet titles.

### 2. Separation of Credit Notes (`CN` Sheet)
*   **Step:** Extract all rows where the **`Doctype`** is `"CN"`.
*   **Automation:** The script filters out these rows and copies them into a new worksheet named **`CN`**, including the table header row at the top.

### 3. Separation of Sales Invoices (`COPY` Sheet) & Pure Sales (`IN + CN`)
*   **Step:** Rows where `Doctype` is `"IN"` are used for the `COPY` sheet and all detail invoice tables (`BI TVS`, `3BS`, `WABCO`, `ADD DIS`, `NON ARCH`), ensuring **no `CN` document numbers appear in the final report**.
*   **Pure Sales Totals:** Both `Doctype = "IN"` and `Doctype = "CN"` rows are combined (`IN + CN`) when calculating each customer's net brand sales total in `<BRAND> SALE`, Column B (`TOTAL SALE`), and the `< 100,000` eligibility check.

### 4. Brand Filtering
*   **Step:** Keep only specified brands.
*   **Automation:** The script filters and retains only the following 5 brands:
    *   `BI TVS`
    *   `DANA`
    *   `SVL`
    *   `SVL CLUTCH`
    *   `WABCO`

### 5. Grouping & Layout Structuring
The script arranges the data in the `COPY` sheet into **3 distinct blocks**, separated by a blank row. The column header row is inserted at the top of each block:

*   **Block 1: BI TVS**
    *   *Row 1:* Column Headers
    *   *Rows 2 onwards:* `BI TVS` data (sorted chronologically)
*   *Separator:* 1 Blank Row
*   **Block 2: 3BS (DANA, SVL, & SVL CLUTCH)** (Grouped together alphabetically)
    *   *Row:* Column Headers
    *   *Rows onwards:* `DANA`, `SVL`, and `SVL CLUTCH` data (grouped by brand, and sorted chronologically within each brand)
*   *Separator:* 1 Blank Row
*   **Block 3: WABCO**
    *   *Row:* Column Headers
    *   *Rows onwards:* `WABCO` data (sorted chronologically)

### 6. Pivot Table Summaries & Detail Sheets Generation
The script automates the creation of Pivot-like summaries and detailed data breakdowns for each of the three brand groups. It creates 6 brand-specific sheets and 1 consolidated exclusion sheet:

1.  **Summary Sheets (`<BRAND> SALE`)**:
    *   *Sheets Created:* `BI TVS SALE`, `3BS SALE`, `WABCO SALE`.
    *   *Content:* Aggregates the net (`IN + CN` pure sales) `Lineamntwithvat` for each unique customer code (`Cus.code`).
    *   *Layout:*
        *   Row 3: Table headers (`Row Labels` and `Sum of Lineamntwithvat`).
        *   Row 4 onwards: Customer-wise totals sorted alphabetically by `Cus.code`.
        *   Bottom Row: A bolded `Grand Total` row summing the net sales value (yellow filled).
    *   *Visibility:* These sheets are **hidden** in the final output file.
2.  **Detail Sheets (`<BRAND>`)**:
    *   *Sheets Created:* `BI TVS`, `3BS`, `WABCO`.
    *   *Content:* Detailed tabular breakdown of `Doctype = "IN"` invoices grouped by `Cus.code`, `Cus.name`, `Discount%`, `Docnum`, `Rep`, summing numeric columns, with `TOTAL SALE` populated via customer-wise lookup from `<BRAND> SALE` (`IN + CN`).
    *   *Column Order:*
        *   **Standard**: `Cus.code`, `TOTAL SALE`, `Cus.name`, `Docnum`, `Discount%`, `Rep`, `INVOICE AMNT W/O VAT`, `VAT AMNT`, `INVOICE AMNT WITH VAT`, `GROSS AMNT`, `ADD DIS`, `ADD VALUE`.
        *   **3BS Sheet**: Contains an additional 13th column named `BRAND` (Column M) showing the exact sub-brand (`DANA`, `SVL`, or `SVL CLUTCH`), filled with a light green background (`#C1F0C8`).
    *   *Layout & Formulas:*
        *   Row 1: Bold, size 12, single underline title: `<BRAND> - ADDITIONAL DISCOUNT REPORT (MONTH YEAR)` (dynamic month/year).
        *   Row 2: Blank row.
        *   Row 3: Bold column headers.
        *   Row 4 onwards: Detailed rows sorted by `Cus.name` and `Discount%` ascending.
        *   **Dynamic Formulas:**
            *   **Cash Discounts:** If `Discount%` is `5` or `7.5`, the `GROSS AMNT` (Column J) uses the formula `=I{row}/divisor*100` (where `divisor = 100 - Discount%`).
            *   **Normal Situations:** `GROSS AMNT` equals `INVOICE AMNT WITH VAT` (Column I).
            *   **ADD VALUE:** Calculated using the formula `=J{row}*K{row}` in Column L.
        *   Bottom Row: Bolded `Grand Total` row showing sum for Column L (`ADD VALUE`), with a solid yellow background (`#FFFF00`) across all active columns.
3.  **NON ARCH Sheet**:
    *   *Sheet Created:* `NON ARCH`.
    *   *Content:* Tabular consolidation of all excluded `Doctype = "IN"` records (`CN`-only negative dealers have no `IN` rows and therefore do not appear).
    *   *Exclusion Criteria*:
        *   **Customer Code Exclusions**: Customer Code is `ELCA10008`, `ELCA11384`, `ELCA11386`, or `ELCA11404`.
        *   **Rep Exclusions**: Rep Code is `E31`.
        *   **Sales Threshold Exclusions**: Customer's clean net (`IN + CN`) brand sales (after excluding Rep `E31` and excluded customer codes) is `< 100,000` (including negative net totals).
        *   **Already Discounted**: Invoices carrying a discount `> 0%` other than `5%` or `7.5%` (e.g., `10%`) in the raw source file.
    *   *Special Logic for Excluded Records*:
        *   If moved because of "Already Discounted" (Discount% = 10), the `GROSS AMNT` equals `INVOICE AMNT WITH VAT`, `ADD DIS` is set to `0%`, and `ADD VALUE` is set to `0.0`.
        *   Other exclusions also have `ADD DIS` = `0%` and `ADD VALUE` = `0.0`.
    *   *Layout & Sorting*:
        *   Columns: `Cus.code`, `TOTAL SALE`, `Cus.name`, `Docnum`, `Discount%`, `Rep`, `INVOICE AMNT W/O VAT`, `VAT AMNT`, `INVOICE AMNT WITH VAT`, `GROSS AMNT`, `ADD DIS`, `ADD VALUE`, `BRAND`, `REASON`.
        *   Title on Row 1, Blank Row on Row 2, Headers on Row 3, Data on Row 4.
        *   **Sorting Order (Highest Priority)**: Grouped and sorted by exclusion reason:
            1. `Already Discounted`
            2. `Below Threshold`
            3. `Excluded Customer/Rep`
            Within each group, sorted by Brand Group, Customer Name, and Discount% ascending.
        *   Grand Total row at the bottom styled with a solid yellow background.

---

## 🎨 Layout Formatting (Values & Number Formatting)

The script copies the cells using the **`Values & Number Formatting`** style. This maintains a clean sheet:

1.  **Gridlines:** Gridlines are explicitly enabled across all sheets.
2.  **Aptos Narrow Font:** All cells are explicitly formatted with the **Aptos Narrow** font (regular for data, bold for headers/totals).
3.  **Yellow Column P (Brand):** Column P in the `COPY` sheet is highlighted with a solid **yellow background color** (`#FFFF00`).
4.  **Green Column M (Brand):** Column M (BRAND) in the `3BS` and `NON ARCH` sheets is highlighted with a solid **light green background color** (`#C1F0C8`).
5.  **Return Rows Text Color:** In the main brand sheets, matched return rows are formatted with **Red text** (`#FF0000`).
6.  **Remaining Balance Font Color:** The remaining balance cell (`GROSS AMNT` column) of return rows in the main sheets is formatted with **Green text** (`#008000`).
7.  **Dynamic Column Length (Auto-fit):** All columns in all sheets are dynamically sized to fit their longest value.
    *   **Performance Optimization**: Uses a high-performance column scanning routine via openpyxl `iter_cols(values_only=True)` to execute in seconds.
    *   **Formatted Length Measure**: For numeric columns, it measures the formatted string (with commas and decimal points) rather than raw float numbers to prevent any column clipping/`###` display errors.
    *   **Skip Title Rows**: For details and `NON ARCH` sheets, the autofit calculation starts from Row 3 (headers) so that the long title on Row 1 does not unnecessarily stretch Column A.
    *   **Breathing Room & Formulas**: Uses a safe padding of `+3` characters and a minimum column width of `10` across all sheets. It also estimates the displayed text length of formula cells (such as Columns J and L) based on their underlying/referenced values rather than the formula strings, preventing any truncation or `###` display errors.
8.  **Grand Total Yellow Fill**: The Grand Total row is styled with a solid yellow background (`#FFFF00`) across all columns.

---

## 🔒 Worksheet Visibility

To keep the final workbook clean and user-friendly in the automated pipeline (`run_all.bat` / [`src/fully_automated_bot.py`](../src/fully_automated_bot.py)), the following **11** supporting sheets are set to **hidden** after creating `ADD DIS`:
- `Ekway Sales Details` (Raw data)
- `BI TVS SALE`, `3BS SALE`, `WABCO SALE` (`IN + CN` pure sales lookups)
- `COPY` (Sales `IN` copy block)
- `CN` (Credit Notes)
- `NON ARCH` (Consolidated exclusions)
- `BI TVS`, `3BS`, `WABCO`, and `FULL GRN` (consolidated into `ADD DIS`)

The final workbook saved in **`reports\EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`** keeps **4 visible tabs** in exact order:
- **`ADD DIS`** — Consolidated monthly brand discount report
- **`Sheet`** — Working SAP B1 lookup table (header row 1, `freeze_panes = "A2"`)
- **`H`** — SAP B1 DTW Credit Memo Header (`ORIN`) upload table
- **`D`** — SAP B1 DTW Credit Memo Lines (`RIN1`) upload table

---

## 📝 Troubleshooting & Notes

*   **Permission Error:** If you see `PermissionError: [Errno 13] Permission denied`, it means the output file `Ekway Sales Details Processed.xlsx` is open in Excel. Close Excel and run the script again.
*   **File Selection:** The script dynamically picks up any xlsx file in the folder starting with `"Ekway Sales Details"` and processes it, making it easy to run on newer downloads (e.g. `Ekway Sales Details (4).xlsx`).

---

# Ekway Credit Notes Details Automation - Process Documentation

This section describes the step-by-step logic used to automate the Ekway Credit Notes Details processing (based on VBA `Macro2`), now implemented as `run_credit_notes_processing()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py).

## 🚀 How to Run the Process

This stage runs automatically as part of `run_all.bat` / `python src/fully_automated_bot.py`:
```bash
python src/fully_automated_bot.py
```

---

## 📊 Process Steps Explained

### 1. File & Column Discovery
*   The script searches for files matching `Ekway Credit Notes Details*.xlsx` (case-insensitive, excluding `"Processed"`).
*   It dynamically maps the key columns (`CUS. REF. NO.`, `REFERENCE INVOICE`, `LINE AMT. WITH VAT.`), stripping any accidental whitespace.

### 2. Filtering & Sorting ESR Rows
*   **Filter:** Retains only rows where the `CUS. REF. NO.` value starts with `"ESR"` (case-insensitive).
*   **Sort:** Sorts the filtered rows by `CUS. REF. NO.` in ascending order.
*   **Update Table:** Writes these rows back to the sheet `"DSL Sales Return Details - Spar"` starting from Row 2, and deletes all other rows.
*   **Table Resize:** Dynamically resizes the Excel Table object `dsl_sales_return_details_spar` and its associated auto-filter references to match the new count of ESR rows.

### 3. Summary Generation (`Sheet1`)
*   Creates a new sheet named `"Sheet1"`.
*   Groups the filtered ESR rows by `REFERENCE INVOICE` and sums their `LINE AMT. WITH VAT.`.
*   Sorts the reference invoices in ascending order.
*   Writes a summary table starting at row 3:
    *   **Headers (Row 3):** `Row Labels` and `Sum of LINE AMT. WITH VAT.`.
    *   **Data (Rows 4 onwards):** Unique invoices and their summed values.
    *   **Grand Total Row (Bottom Row):** Sum of the values, highlighted in solid yellow (`#FFFF00`).

### 4. Layout Formatting & Aesthetics
*   **Gridlines:** Explicitly enabled on all sheets.
*   **Consistency:** Measures the original cell font (family and size) of the raw sheet (typically `Helvetica` at `10pt`) and applies it to the new cells in `"Sheet1"` to remain completely native.
*   **Number Formatting:** Column B in `"Sheet1"` is styled in the standard Comma number format (`#,##0.00`). The Grand Total row uses a thin top border and an accounting double bottom border.
*   **Auto-fit Columns:** Auto-sizes all column widths in both sheets based on their formatted contents to ensure no text clipping or `###` display errors occur.
*   **Navigation & Cell Selection:** Automatically sets the active worksheet to `"DSL Sales Return Details - Spar"` and active cell selection to `I10` upon opening.

---

# Ekway Sales Returns Application & FULL GRN - Process Documentation

This section describes the step-by-step logic used to apply credit note returns to the sales details workbook (based on VBA `Macro1` and `Macro2`), now implemented as `run_returns_processing()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py), followed by SAP B1 DTW sheet embedding via [`src/convert_to_sap_dtw.py`](../src/convert_to_sap_dtw.py).

## 🚀 How to Run the Process

This stage runs automatically as part of `run_all.bat` / `python src/fully_automated_bot.py` (to refresh only SAP DTW tabs on an existing report, run `python src/convert_to_sap_dtw.py --no-prompt`).

---

## 📊 Process Steps Explained

### 1. Lookup Return Values
*   The script reads return values (sums of line amount with VAT) from the summary `Sheet1` in `Ekway Credit Notes Details Processed.xlsx`.
*   It automatically converts these returns to positive absolute values and creates a mapping using `REFERENCE INVOICE` as the key.

### 2. Processing Brand Sheets (`BI TVS`, `3BS`, `WABCO`)
For each sheet, the script matches invoice numbers (`Docnum`) against the return value lookup:
*   **Helper Columns:** Inserts columns `"REF INV"` and `"VALUE"` in the first available columns at the right edge of each sheet (Columns M and N for `BI TVS` and `WABCO`; Columns N and O for `3BS` to avoid overwriting its `BRAND` column).
*   **Deduction Calculations:**
    *   **Partial Return (`GROSS AMNT - CN_VALUE > 0`):**
        *   Row remains on the brand sheet.
        *   `GROSS AMNT` is updated to `GROSS AMNT - CN_VALUE`.
        *   Helper columns are populated: `REF INV` = invoice number, `VALUE` = CN value.
    *   **Full Return / Over-Return (`GROSS AMNT - CN_VALUE <= 0`):**
        *   Row is removed from the brand sheet.
        *   Row is moved to the new `"FULL GRN"` sheet.
        *   Deducted remaining value is calculated: `CN_VALUE - GROSS AMNT` (absolute difference). This remaining value is stored in both the `VALUE` and `GROSS AMNT` fields.
*   **Visual Highlights (Text Coloring):**
    *   **Return Rows:** Any matched return rows kept in the main brand sheets are formatted with **Red text** (`#FF0000`).
    *   **Remaining Balance:** The remaining balance cell (in the `GROSS AMNT` column) of these return rows is formatted with **Green text** (`#008000`) to highlight the remaining amount.
*   **Formula Restoration:** In the remaining rows, the formula for `ADD VALUE` (Column L) is rewritten as `=J{row}*K{row}` to link back to the updated `GROSS AMNT`.
*   **Grand Total Recalculation:** The brand sheet's Grand Total row is recalculated dynamically and re-appended at the bottom with a solid yellow background and standard accounting borders.

### 3. `"FULL GRN"` Worksheet Generation
*   Creates a fresh worksheet `"FULL GRN"`.
*   Lists all fully returned rows gathered across all brand sheets.
*   Header cells (Row 3) are styled with a bold font, a light gray background (`#F2F2F2`), and a bottom medium border.
*   Data rows start on Row 4:
    *   `ADD VALUE` is calculated using the formula `=J{row}*K{row}`.
    *   Amounts are formatted as Comma (`#,##0.00`) and discounts as percentage (`0%`).
    *   The `BRAND` column is filled with a solid light green background (`#C1F0C8`).
*   A recalculated, bolded `Grand Total` row is appended at the bottom, highlighted in solid yellow (`#FFFF00`) with a double-line bottom accounting border.
*   Auto-fits column widths and enables gridlines.
*   **Circular Reference Prevention**: The grand total sum formula dynamically checks the number of returned rows. If there are no fully returned rows (e.g. 0 rows), it writes a safe default value (`0.0`) instead of a circular range reference (like `=SUM(L4:L3)`) which would trigger a formula alert in Excel.
*   **Validation Guardrails**: Before returns are processed, the script explicitly verifies that both intermediate processed reports (`Ekway Sales Details Processed.xlsx` and `Ekway Credit Notes Details Processed.xlsx`) exist and are not empty. It also ensures that the final branded user workbook exists and is non-empty before initiating the email dispatch sequence.

---

# 📥 Reports Downloader - Process Documentation

This section describes the automated report download step implemented as `run_downloader()` inside [`src/fully_automated_bot.py`](../src/fully_automated_bot.py).

## 🚀 How to Run the Downloader
Execute the unified pipeline from `run_all.bat` or terminal:
```bash
python src/fully_automated_bot.py
```

## 📊 Process Details & Logic

### 1. Dynamic Date Calculation (Previous Month)
*   The script dynamically calculates the start and end dates of the **previous month** relative to the execution run date (with optional `--month` / `--year` CLI overrides).
    *   *Example:* If run on June 20, 2026, the script automatically selects the date range `01/05/26` to `31/05/26`.
*   This handles month and year rollovers (e.g. running in January will fetch December of the previous year) seamlessly.

### 2. Department Filtering (Ekway Only)
*   The script is configured to process **Ekway only** (DSL - Auto Parts and GC Roche have been completely removed).
*   It logs in to the DSL MIS portal, selects the `Ekway` department, sets the start/end dates, refreshes, and downloads the spreadsheet.

### 3. Sequential Report Downloads (Sales & Credit Notes)
*   The script downloads two reports sequentially:
    1.  **Invoice Wise Sales Details** (saved as `EKWAY_Sales_Raw.xlsx`).
    2.  **Credit Notes Detail Report - Dealer-Wise** (saved as `EKWAY_Credit_Notes_Raw.xlsx`).
*   After downloading the sales report, it dynamically redirects the session to the APEX home page (Page 1) and navigates to the Credit Notes report page, applying the same Ekway selection and date parameters.

---

# ⚡ Performance Optimization Summary

All processing scripts have been heavily optimized to reduce pipeline execution time:

| Script | Optimization Techniques | Original Time | Optimized Time | Speedup |
| :--- | :--- | :--- | :--- | :--- |
| `process_sales.py` | Memory caching via `iter_rows()`, batch `append()`, fast math-based column width calculation. | ~146s | ~32s | **~4.5x faster** |
| `process_credit_notes.py` | Cached cell rows, index lookup caching, batch writes. | ~13s | ~1.5s | **~8.5x faster** |
| `process_returns.py` | Cached cell updates, math-based autofit width. | ~22s | ~14s | **~1.5x faster** |
| **Total Pipeline** | Sequence executed via `run_all.bat` (cleans output files first). | **~3 mins** | **~48 seconds** | **~3.7x faster** |

*All optimized outputs are verified using `verify_equal.py` and are 100% identical in styling, fonts (Aptos Narrow), gridlines, and cell/formula values.*


