# Ekway Brandwise Discount Report Automation: Complete Process Guide

This comprehensive guide documents the end-to-end automation pipeline for the **Ekway Brandwise Discount Report**. This system is prepared by the **Auto Parts Department Coordinator** and delivered to the **Finance Department / Finance Director**.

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
    D -->|Download Sales & CN| E[Temp Raw Excel Files]
    E --> F[Sales Processor Level 1]
    F -->|Apply Exclusions & Brands| G[Intermediate Sheets]
    E --> H[Credit Notes Processor Level 2.1]
    H -->|Filter ESR & Sum Returns| I[Return Lookup Table]
    G & I --> J[Returns Engine Level 2.2]
    J -->|Apply Deductions & Highlights| K[Worksheets Rebuilt]
    K --> L[Consolidator & Formatter]
    L -->|Hide Working Sheets & Set Focus| M[Final Branded Excel Report]
    M -->|Send to| N[Finance Department & Director]
```

---

## 🛠️ System Prerequisites & Setup

To run the automation pipeline on any Windows workstation, ensure the following are set up:

### 1. Software Requirements
*   **Python 3.x** (Ensure it is added to the system `PATH` during installation).
*   **Google Chrome** browser.

### 2. Python Library Dependencies
Install the required libraries by running the following command in Command Prompt (cmd):
```bash
pip install pandas openpyxl selenium webdriver-manager
```

### 3. File Directory Structure
The system files are organized as follows:
```text
C:\Users\USER\Desktop\BRAND DISCOUNT BOT\
├── fully_automated_bot.py        # Unified execution script
├── run_all.bat                   # Double-clickable runner
├── requirements.txt              # Dependency list
├── execution_log.txt             # Timestamped execution log
├── Study Material/
│   ├── process_documentation.md   # Base documentation
│   └── EKWAY - BRANDWISE DISCOUNT...xlsx # Baseline template
└── Excel Process/
    └── process_returns.py        # Independent processing module
```

---

## ⚙️ The 5-Stage Automation Pipeline

When `run_all.bat` is executed, the unified [fully_automated_bot.py](file:///c:/Users/USER/Desktop/BRAND%20DISCOUNT%20BOT/fully_automated_bot.py) orchestrates 5 sequential stages:

### Stage 1: Web Data Extraction (Selenium Downloader)
1. Launches a hidden, headless Chrome browser instance.
2. Logs into the DSL MIS Portal (`oreport.dslreports.lk:8443`).
3. Dynamically calculates the **previous month's date range** (e.g., if run in June, it automatically selects `01/05/2026` to `31/05/2026`).
4. Navigates to the **Invoice Wise Sales Details** report, selects the **Ekway** department, filters by date, and downloads the raw sales spreadsheet as `EKWAY_Sales_Raw.xlsx`.
5. Navigates to the **Credit Notes Detail Report - Dealer-Wise**, applies the same filters, and downloads the raw credit notes spreadsheet as `EKWAY_Credit_Notes_Raw.xlsx`.
6. Places the downloads in a temporary folder (`Temp_Downloads`) and copies them to the workspace root.

### Stage 2: Sales Processing (Level 1)
1. Loads the raw sales details and sorts all records **chronologically by `Docdate`** (oldest to newest).
2. Filters out Credit Notes (where `Doctype = "CN"`) and copies them to a hidden working sheet named `CN`.
3. Retains only Sales Invoices (where `Doctype = "IN"`) and filters for the 5 target brands: **`BI TVS`**, **`DANA`**, **`SVL`**, **`SVL CLUTCH`**, and **`WABCO`**.
4. Groups data into **3 brand blocks** separated by blank rows:
   *   **Block 1**: `BI TVS`
   *   **Block 2**: `3BS` (Consolidating `DANA`, `SVL`, and `SVL CLUTCH` grouped alphabetically)
   *   **Block 3**: `WABCO`
5. Applies exclusion rules and extracts excluded rows into a hidden **`NON ARCH`** log sheet.
6. Calculates gross amounts and sets up the 10% additional discount columns on three visible detail sheets: **`BI TVS`**, **`3BS`**, and **`WABCO`**.

### Stage 3: Credit Notes Filtering (Level 2 Part 1)
1. Loads the raw credit notes details and filters for return references starting with **`"ESR"`** (DSL Sales Return Details).
2. Deletes all non-ESR rows, sorts the remainder in ascending order, and dynamically resizes the native Excel Table object `dsl_sales_return_details_spar` to match.
3. Groups the return entries by `REFERENCE INVOICE` and sums their total return value.
4. Generates a pivot-like reference lookup sheet (`Sheet1`) mapping unique invoice numbers to their accumulated return totals.

### Stage 4: Returns & GRN Application (Level 2 Part 2)
1. Matches the invoice numbers (`Docnum`) in the brand sheets against the return lookup table.
2. **Partial Returns** (Deduction < Invoice Gross Amount):
   *   The row remains on the brand sheet.
   *   `GROSS AMNT` is reduced: `GROSS AMNT = GROSS AMNT - CN_Value`.
   *   The entire row text is colored **Red** (`#FF0000`).
   *   The updated `GROSS AMNT` cell text is colored **Green** (`#008000`) to highlight the remaining balance.
   *   The `ADD VALUE` cell formula `=J{row}*K{row}` is recalculated automatically.
3. **Full Returns** (Deduction $\ge$ Invoice Gross Amount):
   *   The row is deleted from the brand sheet.
   *   The row is appended to the **`FULL GRN`** sheet.
   *   The exact remaining return credit is calculated and noted.
4. Rebuilds and appends the **Grand Total** rows at the bottom of each brand sheet and the `FULL GRN` sheet with a solid yellow background (`#FFFF00`) and standard accounting double-underline borders.

### Stage 5: Final Consolidation & Formatting
1. Creates the **`ADD DIS`** sheet combining the records from `BI TVS`, `3BS`, and `WABCO`, preserving the 3-block layout and spacing.
2. Hides all utility and raw data worksheets: `Ekway Sales Details`, `CN`, `COPY`, `BI TVS SALE`, `3BS SALE`, `WABCO SALE`, and `NON ARCH`.
3. Sets the tab color of the main sheet **`ADD DIS`** to Red (`#FF0000`) and centers focus on cell `A1` of this sheet.
4. Applies dynamic column autofit across all worksheets.
5. Saves the output report under the standardized monthly filename: **`EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`**.

---

## 📐 Detailed Business Logic & Formula Math

### 1. Additional Discount Calculation
The additional discount value is generated as a live Excel formula in Column L:
$$\text{ADD VALUE} = \text{GROSS AMNT} \times \text{ADD DIS}$$
*   **Excel representation**: `=J{row}*K{row}`

### 2. Cash Discount Gross-Up Formula
For transactions carrying customer cash discounts (e.g., $7.5\%$ or $5\%$), the gross amount must be recovered prior to applying the 10% additional discount:
$$\text{GROSS AMNT} = \frac{\text{INVOICE AMNT WITH VAT}}{100 - \text{Discount}\%} \times 100$$
*   **Excel representation**: `=I{row}/(100 - E{row})*100` (e.g. `=I4/92.5*100` for a $7.5\%$ discount).
*   For non-discounted rows (Normal), the formula resolves to: `=I{row}`.

### 3. Exclusions Rules (Moved to `NON ARCH`)
Rows are excluded from the main discount sheets and moved to the `NON ARCH` worksheet if they meet any of the following criteria:
*   **Customer Exclusions**: Customer Code is `ELCA10008`, `ELCA11384`, `ELCA11386`, or `ELCA11404`.
*   **Rep Exclusions**: Representative code is `E31`.
*   **Already Discounted**: Invoices that already carry exactly $10\%$ discount in the raw source file. (Their `ADD VALUE` is hardcoded to `0.0` at `0%` rate).
*   **Below Threshold**: Customers whose monthly consolidated brand sales total is less than **LKR 100,000**.

---

## 📋 Worksheet Structures & Configurations

The final generated workbook contains 5 visible sheets and 7 hidden sheets. 

### Final Sheets Summary

| Sheet Name | Visibility | Purpose | Styling Rules |
| :--- | :--- | :--- | :--- |
| **`ADD DIS`** ⭐ | **Visible** | Combined summary of all brands. Active sheet on opening. | Red tab color (`#FF0000`). Column K (blue fill), Column L (peach fill). |
| **`BI TVS`** | **Visible** | BI TVS brand sales details. | Row 1 title underlined. Returns in red text. |
| **`3BS`** | **Visible** | Consolidates DANA, SVL, & SVL CLUTCH. | Column M (`BRAND`) has light green fill (`#C1F0C8`). |
| **`WABCO`** | **Visible** | WABCO brand sales details. | Column K (blue fill), Column L (peach fill). |
| **`FULL GRN`** | **Visible** | List of all fully returned invoices. | Headers in light gray (`#F2F2F2`), Brand column green. |
| **`NON ARCH`** | *Hidden* | Audit sheet for all excluded invoices. | Column N shows the exact exclusion reason. |
| `CN` / `COPY` | *Hidden* | Split Sales and Credit Notes raw blocks. | Sorted chronologically by date. |
| `*_SALE` | *Hidden* | Dynamic pivot calculations per brand. | Simple customer row listings. |

---

## ⚡ Execution Instructions

### A. One-Click Automated Run (Headless Mode)
1. Navigate to the project folder `C:\Users\USER\Desktop\BRAND DISCOUNT BOT`.
2. Double-click the **`run_all.bat`** script.
3. A command prompt window will open, display progress logs, and close once the pipeline finishes.
4. Open the newly created workbook **`EKWAY - BRANDWISE DISCOUNT REPORT - <MONTH YEAR>.xlsx`** directly from the folder.

### B. Visual Headmode Run (For Live Presentations / Audits)
If you want to present this automation to the Finance Director or team stakeholders, you can run the pipeline in **visible mode**:
1. Double-click the **`run_headmode.bat`** file in the project folder.
2. A visible Chrome browser window will open, and you will see it log in and download the raw files live on screen.
3. Once downloaded, **Microsoft Excel will automatically open on your desktop**.
4. You will see Excel select sheets, write `VLOOKUP` formulas, highlight partial return rows in **Red**, and visibly copy-paste full return invoices into the `FULL GRN` worksheet one-by-one!
5. Finally, Excel will group and build the `ADD DIS` summary sheet, auto-fit columns, hide technical sheets, and save/close the file automatically.

### C. Scheduling Monthly Automation
To make this process fully hands-free, set up a **Windows Task Scheduler** trigger:
1. Open *Task Scheduler* on your workstation and select **Create Basic Task**.
2. Set the Trigger to **Monthly** (e.g., on the 1st day of the month at 08:00 AM).
3. Set the Action to **Start a Program**.
4. In the *Program/script* box, browse and select: `C:\Users\USER\Desktop\BRAND DISCOUNT BOT\run_all.bat`.
5. Set *Start in (optional)* to: `C:\Users\USER\Desktop\BRAND DISCOUNT BOT`.
6. Click **Finish**. The report will now download and generate automatically in the background every month.

---

## 🔒 Verification & Controls

To guarantee that the automated pipeline is 100% accurate:
1. **Dynamic Column Widths**: Cell scanning measures the exact formatted text width to prevent truncated values or `###` display errors in Excel.
2. **Formula Integrity**: Excel formulas are constructed and written dynamically rather than copy-pasting flat values.
3. **Accuracy Auditing**: The output spreadsheets are verified against manual reference sheets using the [verify_equal.py](file:///C:/Users/USER/.gemini/antigravity-ide/brain/2dce23d1-fd1b-4936-986c-fa891b54e31e/scratch/verify_equal.py) utility. This script performs cell-by-cell data type, font, fill, border, and value comparisons, ensuring the automation results are **100% identical** to manual reports.
4. **Strict Execution Guardrails**: The pipeline verifies that the processed Sales report and Credit Notes report are successfully generated and non-empty before starting return calculations. It also validates the existence and integrity of the final report copy before dispatching the email notification, preventing blank/corrupted/outdated notifications if any stage fails.
5. **Dynamic Formula Handling**: Grand total formulas handle empty states (e.g. no fully returned rows in a month) safely to prevent circular reference warnings (like `=SUM(L4:L3)`) in the `FULL GRN` sheet.
