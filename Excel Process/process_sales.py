import os
import copy
import datetime
import time
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill

def log(msg):
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {msg}")


def main():
    start_time = time.time()
    start_dt = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log(f"Process started at: {start_dt}")

    # Find files starting with 'Ekway Sales Details' (ignoring case)
    input_file = None
    for file in os.listdir("."):
        file_lower = file.lower()
        if file_lower.endswith(".xlsx"):
            if file_lower.startswith("ekway sales details") and "processed" not in file_lower:
                input_file = file
                
    output_file = "Ekway Sales Details Processed.xlsx"
    
    if not input_file:
        log("Error: Input file starting with 'Ekway Sales Details' not found in the current directory.")
        return

    log(f"Loading '{input_file}'...")
    try:
        df = pd.read_excel(input_file, sheet_name="Ekway Sales Details")
    except PermissionError:
        log(f"Error: Permission denied when reading '{input_file}'. Please close the file in Excel.")
        return
    
    # Convert Docdate to datetime and sort by oldest to newest first
    log("Sorting data chronologically by Docdate...")
    df["Docdate_dt"] = pd.to_datetime(df["Docdate"], errors="coerce")
    df = df.sort_values(by="Docdate_dt", ascending=True, kind="mergesort")
    
    # Extract Month and Year dynamically from the first valid Docdate
    valid_dates = df["Docdate_dt"].dropna()
    if not valid_dates.empty:
        first_date = valid_dates.iloc[0]
        month_year_str = first_date.strftime("%B %Y").upper()
        log(f"Dynamic report period detected from Docdate: {month_year_str}")
    else:
        month_year_str = "MAY 2026"
    
    # Load workbook with openpyxl to copy cells and formatting
    try:
        wb = openpyxl.load_workbook(input_file)
    except PermissionError:
        log(f"Error: Permission denied when loading '{input_file}' with openpyxl. Please close the file if it is open in Excel.")
        return
    src_sheet = wb["Ekway Sales Details"]
    
    # Cache all rows of src_sheet in memory to avoid slow cell-by-cell coordinate access
    log("Caching source sheet rows in memory...")
    src_rows = list(src_sheet.iter_rows())
    
    # Define sheets to clean
    sheets_to_clean = ["COPY", "CN", "NON ARCH"]
    brand_prefixes = ["BI TVS", "3BS", "WABCO", "DANA_SVL_CLUTCH"]
    for prefix in brand_prefixes:
        sheets_to_clean.append(f"{prefix} SALE")
        sheets_to_clean.append(f"{prefix}")
        
    # Re-create clean worksheets
    for sheet_name in sheets_to_clean:
        if sheet_name in wb.sheetnames:
            del wb[sheet_name]
            
    copy_sheet = wb.create_sheet("COPY")
    cn_sheet = wb.create_sheet("CN")
    
    # Enable gridlines visibility explicitly
    copy_sheet.views.sheetView[0].showGridLines = True
    cn_sheet.views.sheetView[0].showGridLines = True
            
    # Default fonts using Aptos Narrow
    default_font = Font(name="Aptos Narrow", size=11)
    bold_font = Font(name="Aptos Narrow", size=11, bold=True)
    title_font = Font(name="Aptos Narrow", size=12, bold=True, underline="single")
    
    # Yellow fill for grand total rows
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    brand_fill = PatternFill(start_color="C1F0C8", end_color="C1F0C8", fill_type="solid")
    yellow_fill_column = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            
    # Helper to copy cell value and style from src to dest (Values & Number Formatting ONLY + Aptos Narrow Font)
    # Using openpyxl sheet.append() and row caching for massive speedup
    def copy_row_fast(src_row_idx, dest_sheet):
        src_row_cells = src_rows[src_row_idx - 1]
        values = [c.value for c in src_row_cells]
        dest_sheet.append(values)
        dest_row_idx = dest_sheet.max_row
        for col_idx, src_cell in enumerate(src_row_cells, start=1):
            dest_cell = dest_sheet._cells[(dest_row_idx, col_idx)]
            dest_cell.number_format = src_cell.number_format
            dest_cell.font = default_font
            
            # Apply yellow fill to Column P (column 16) in COPY sheet inline
            if dest_sheet == copy_sheet and col_idx == 16:
                dest_cell.fill = yellow_fill_column

    # Helper to make a row bold
    def make_row_bold(sheet, row_idx):
        for col_idx in range(1, sheet.max_column + 1):
            if (row_idx, col_idx) in sheet._cells:
                sheet._cells[(row_idx, col_idx)].font = bold_font

    # Helper to estimate formatted width of numeric value without calling slow try/except and string formatting
    def get_numeric_len(val):
        if isinstance(val, int) and not isinstance(val, bool):
            return len(str(val))
        try:
            val_float = float(val)
            abs_val = abs(val_float)
            if abs_val < 1.0:
                val_str_len = 5 if val_float < 0 else 4
            else:
                int_len = len(str(int(abs_val)))
                val_str_len = int_len + (int_len - 1) // 3 + 3
                if val_float < 0:
                    val_str_len += 1
            return val_str_len
        except (ValueError, TypeError):
            return len(str(val))

    def autofit_sheet_columns(sheet):
        # If the sheet is a brand details sheet or NON ARCH, start from row 3 (headers)
        # to skip the title in Row 1 stretching Column A.
        start_row = 1
        if sheet.title in ["BI TVS", "3BS", "WABCO", "NON ARCH"]:
            start_row = 3
            
        cols_data = list(sheet.iter_cols(values_only=True))
        if not cols_data:
            return
            
        for col_idx, col_cells in enumerate(cols_data, start=1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            cells_to_scan = col_cells[start_row - 1:]
            non_none_cells = [x for x in cells_to_scan if x is not None]
            if not non_none_cells:
                sheet.column_dimensions[col_letter].width = 10
                continue
                
            has_formula = any(isinstance(x, str) and x.startswith("=") for x in non_none_cells)
            if has_formula:
                max_len = 0
                for r_idx in range(start_row - 1, len(col_cells)):
                    val = col_cells[r_idx]
                    if val is not None:
                        if isinstance(val, (datetime.datetime, datetime.date)):
                            val_str_len = 10
                        elif isinstance(val, str) and val.startswith("="):
                            if col_idx == 10:  # Column J (GROSS AMNT)
                                ref_val = col_cells[8] if len(col_cells) > 8 else None
                                val_str_len = get_numeric_len(ref_val) if ref_val is not None else len(val)
                            elif col_idx == 12:  # Column L (ADD VALUE)
                                ref_val = col_cells[8] if len(col_cells) > 8 else None
                                if ref_val is not None:
                                    try:
                                        val_str_len = get_numeric_len(float(ref_val) * 0.10)
                                    except (ValueError, TypeError):
                                        val_str_len = len(val)
                                else:
                                    val_str_len = len(val)
                            else:
                                val_str_len = len(val)
                        else:
                            val_str_len = get_numeric_len(val)
                        max_len = max(max_len, val_str_len)
            else:
                all_numeric = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in non_none_cells)
                if all_numeric:
                    min_val = min(non_none_cells)
                    max_val = max(non_none_cells)
                    max_len = max(get_numeric_len(min_val), get_numeric_len(max_val))
                else:
                    max_len = max(10 if isinstance(x, (datetime.datetime, datetime.date)) else get_numeric_len(x) for x in non_none_cells)
                        
            # Auto-adjust column width to the inside text character length with a padding of +3 and min width of 10
            sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)

    log("Processing sheet 'CN'...")
    # Extract CN rows (sorted chronologically)
    df_cn = df[df["Doctype"] == "CN"]
    
    # Write Header to CN sheet
    copy_row_fast(1, cn_sheet)
    make_row_bold(cn_sheet, 1)
    
    # Copy CN data rows
    for df_idx in df_cn.index:
        src_row = df_idx + 2
        copy_row_fast(src_row, cn_sheet)
        
    log("Processing sheet 'COPY'...")
    # Filter for non-CN (IN) rows
    df_in = df[df["Doctype"] != "CN"].copy()
    
    # Kept brands
    kept_brands = ["BI TVS", "WABCO", "DANA", "SVL CLUTCH", "SVL"]
    df_in_filtered = df_in[df_in["Brand"].isin(kept_brands)].copy()
    
    # We group into three blocks:
    # Block 1: BI TVS
    df_block1 = df_in_filtered[df_in_filtered["Brand"] == "BI TVS"]
    
    # Block 2: DANA, SVL, SVL CLUTCH (sorted to keep them adjacent, and sorted chronologically within each brand)
    df_block2 = df_in_filtered[df_in_filtered["Brand"].isin(["DANA", "SVL", "SVL CLUTCH"])].sort_values(
        by=["Brand", "Docdate_dt"], 
        ascending=[True, True], 
        kind="mergesort"
    )
    
    # Block 3: WABCO
    df_block3 = df_in_filtered[df_in_filtered["Brand"] == "WABCO"]
    
    # --- Write Block 1 (BI TVS) ---
    copy_row_fast(1, copy_sheet) # Header 1
    make_row_bold(copy_sheet, copy_sheet.max_row)
    
    for df_idx in df_block1.index:
        src_row = df_idx + 2
        copy_row_fast(src_row, copy_sheet)
        
    # --- Write Block 2 (DANA, SVL, SVL CLUTCH) ---
    # Add a blank row
    copy_sheet.append([])
    copy_sheet.cell(row=copy_sheet._current_row, column=16).fill = yellow_fill_column
    
    # Header 2
    copy_row_fast(1, copy_sheet)
    make_row_bold(copy_sheet, copy_sheet.max_row)
    
    for df_idx in df_block2.index:
        src_row = df_idx + 2
        copy_row_fast(src_row, copy_sheet)
        
    # --- Write Block 3 (WABCO) ---
    # Add a blank row
    copy_sheet.append([])
    copy_sheet.cell(row=copy_sheet._current_row, column=16).fill = yellow_fill_column
    
    # Header 3
    copy_row_fast(1, copy_sheet)
    make_row_bold(copy_sheet, copy_sheet.max_row)
    
    for df_idx in df_block3.index:
        src_row = df_idx + 2
        copy_row_fast(src_row, copy_sheet)
        
    # Global list to accumulate all non-archived rows
    non_arch_rows = []
        
    # --- Step 2 & 3: Generate Summary, Details, and Exclusions (NON ARCH) Sheets ---
    def process_brand_report(df_group, brand_name):
        log(f"Generating Sheets and applying Exclusions for '{brand_name}'...")
        summary_sheet_name = f"{brand_name} SALE"
        
        # --- 1. Summary Sheet ---
        df_sum = df_group.groupby("Cus.code", as_index=False)["Lineamntwithvat"].sum()
        df_sum = df_sum.sort_values(by="Cus.code", ascending=True)
        
        summary_sheet = wb.create_sheet(summary_sheet_name)
        summary_sheet.views.sheetView[0].showGridLines = True
        
        # Headers at Row 3
        summary_sheet.cell(row=3, column=1, value="Row Labels").font = bold_font
        summary_sheet.cell(row=3, column=2, value="Sum of Lineamntwithvat").font = bold_font
        
        # Get formatting from source sheet
        format_with_vat = src_sheet.cell(row=2, column=24).number_format or "General" # Column X (24)
        
        current_row = 4
        for _, row in df_sum.iterrows():
            c1 = summary_sheet.cell(row=current_row, column=1, value=row["Cus.code"])
            c2 = summary_sheet.cell(row=current_row, column=2, value=row["Lineamntwithvat"])
            c1.font = default_font
            c2.font = default_font
            c2.number_format = format_with_vat
            current_row += 1
            
        # Grand Total row (styled in yellow background)
        grand_total_val = df_sum["Lineamntwithvat"].sum()
        c1 = summary_sheet.cell(row=current_row, column=1, value="Grand Total")
        c2 = summary_sheet.cell(row=current_row, column=2, value=grand_total_val)
        c1.font = bold_font
        c2.font = bold_font
        c2.number_format = format_with_vat
        c1.fill = yellow_fill
        c2.fill = yellow_fill
        autofit_sheet_columns(summary_sheet)
        
        # Create lookup dictionary for TOTAL SALE (from original totals)
        total_sale_lookup = df_sum.set_index("Cus.code")["Lineamntwithvat"].to_dict()
        
        # Create lookup dictionary for brand names if brand_name is "3BS"
        docnum_to_brand = {}
        if brand_name == "3BS":
            for _, row in df_group.iterrows():
                dn = row["Docnum"]
                if dn not in docnum_to_brand:
                    docnum_to_brand[dn] = row["Brand"]

        # --- 2. Details Sheet (with Exclusions & Move to NON ARCH) ---
        group_cols = ["Cus.code", "Cus.name", "Discount%", "Docnum", "Rep"]
        agg_cols = ["Lineamntwithoutvat", "Line Vat Amnt", "Lineamntwithvat"]
        
        df_details = df_group.groupby(group_cols, as_index=False)[agg_cols].sum()
        
        kept_data = []
        excluded_cus_codes = ["ELCA10008", "ELCA11384", "ELCA11386", "ELCA11404"]
        
        # Calculate clean totals (excluding excluded customers and Rep E31) for threshold checks
        df_clean_rows = df_group[
            (~df_group["Cus.code"].isin(excluded_cus_codes)) & 
            (df_group["Rep"].astype(str).str.strip() != "E31")
        ]
        clean_total_sale_lookup = df_clean_rows.groupby("Cus.code")["Lineamntwithvat"].sum().to_dict()
        
        for _, row in df_details.iterrows():
            cus_code = row["Cus.code"]
            rep_code = row["Rep"]
            total_sale = total_sale_lookup.get(cus_code, 0.0)
            clean_total_sale = clean_total_sale_lookup.get(cus_code, 0.0)
            doc_num = row["Docnum"]
            
            # Determine brand value
            if brand_name == "3BS":
                brand_val = docnum_to_brand.get(row["Docnum"], "")
            else:
                brand_val = brand_name
                
            # Determine exclusion status and reason
            is_excluded = False
            excl_reason = ""
            sort_key = ""
            
            # Exclusion 1: Discount already given (Discount% is not 5 or 7.5 but > 0)
            if float(row["Discount%"]) > 0.0 and float(row["Discount%"]) not in [5.0, 7.5]:
                is_excluded = True
                excl_reason = "Already Discounted"
                sort_key = "1"
            # Exclusion 2: Excluded customer or Rep code E31
            elif cus_code in excluded_cus_codes or str(rep_code).strip() == "E31":
                is_excluded = True
                excl_reason = "Excluded Customer/Rep"
                sort_key = "3"
            # Exclusion 3: Sales below 100,000 threshold
            elif clean_total_sale < 100000.0:
                is_excluded = True
                excl_reason = "Below Threshold"
                sort_key = "2"
                
            # Calculate Gross Amount and Add Value for Python sum/data purposes
            invoice_amnt_with_vat = row["Lineamntwithvat"]
            disc_pct = float(row["Discount%"])
            
            if disc_pct in [5.0, 7.5]:
                divisor = 100.0 - disc_pct
                gross_amnt = invoice_amnt_with_vat / divisor * 100.0
            else:
                gross_amnt = invoice_amnt_with_vat
                
            add_value = gross_amnt * 0.10
            
            # Prepare detail row data
            row_dict = {
                "Cus.code": cus_code,
                "TOTAL SALE": total_sale,
                "Cus.name": row["Cus.name"],
                "Discount%": row["Discount%"],
                "Docnum": row["Docnum"],
                "Rep": rep_code,
                "INVOICE AMNT W/O VAT": row["Lineamntwithoutvat"],
                "VAT AMNT": row["Line Vat Amnt"],
                "INVOICE AMNT WITH VAT": invoice_amnt_with_vat,
                "GROSS AMNT": gross_amnt,
                "ADD DIS": 0.10, # 10%
                "ADD VALUE": add_value,
                "Brand_Group": brand_name,
                "BRAND": brand_val,
                "Excl_Reason": excl_reason,
                "Sort_Key": sort_key
            }
                
            if is_excluded:
                # Set discount to 0 and gross amount to normal in NON ARCH
                row_dict["GROSS AMNT"] = invoice_amnt_with_vat
                row_dict["ADD DIS"] = 0.0
                row_dict["ADD VALUE"] = 0.0
                non_arch_rows.append(row_dict)
            else:
                kept_data.append(row_dict)
                
        # Create final brand details sheet
        brand_sheet = wb.create_sheet(brand_name)
        brand_sheet.views.sheetView[0].showGridLines = True
        
        # Title on Row 1
        if brand_name == "3BS":
            title_text = f"DANA | SVL | SVL CLUTCH - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        else:
            title_text = f"{brand_name} - ADDITIONAL DISCOUNT REPORT ({month_year_str})"
        brand_sheet.cell(row=1, column=1, value=title_text).font = title_font
        
        # Fills for columns K and L
        accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid") # light blue
        accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid") # light orange
 
        # Headers at Row 3
        headers = [
            "Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep",
            "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT",
            "GROSS AMNT", "ADD DIS", "ADD VALUE"
        ]
        if brand_name == "3BS":
            headers.append("BRAND")
            
        brand_sheet.append([])  # Row 2 (blank)
        brand_sheet.append(headers)  # Row 3
        
        header_row_cells = brand_sheet[3]
        for col_idx in range(1, len(headers) + 1):
            c = header_row_cells[col_idx - 1]
            c.font = bold_font
            if col_idx == 11:
                c.fill = accent1_fill
            elif col_idx == 12:
                c.fill = accent2_fill
            elif col_idx == 13 and brand_name == "3BS":
                c.fill = brand_fill
                
        format_without_vat = src_sheet.cell(row=2, column=22).number_format or "General"
        format_vat = src_sheet.cell(row=2, column=23).number_format or "General"
        format_disc = src_sheet.cell(row=2, column=21).number_format or "General"
        
        # Sort kept data by Cus.name and Discount% ascending
        df_kept = pd.DataFrame(kept_data)
        if not df_kept.empty:
            df_kept = df_kept.sort_values(by=["Cus.name", "Discount%"], ascending=[True, True])
            
            # Write kept rows starting at Row 4
            for _, row in df_kept.iterrows():
                vals = [
                    row["Cus.code"], row["TOTAL SALE"], row["Cus.name"], row["Docnum"],
                    row["Discount%"], row["Rep"], row["INVOICE AMNT W/O VAT"], row["VAT AMNT"],
                    row["INVOICE AMNT WITH VAT"], row["GROSS AMNT"], row["ADD DIS"], row["ADD VALUE"]
                ]
                if brand_name == "3BS":
                    vals.append(row["BRAND"])
                    
                brand_sheet.append(vals)
                current_row = brand_sheet.max_row
                row_cells = brand_sheet[current_row]
                
                for col_idx, val in enumerate(vals, 1):
                    c = row_cells[col_idx - 1]
                    c.font = default_font
                    
                    # Overwrite GROSS AMNT and ADD VALUE with formulas if eligible
                    if col_idx == 10:
                        disc_pct = float(row["Discount%"])
                        if disc_pct > 0.0 and disc_pct != 10.0:
                            divisor_str = f"{100.0 - disc_pct:g}"
                            c.value = f"=I{current_row}/{divisor_str}*100"
                    elif col_idx == 12:
                        c.value = f"=J{current_row}*K{current_row}"
                        
                    # Apply number formatting
                    if col_idx in [2, 7, 8, 9, 10, 12]:
                        c.number_format = format_with_vat if col_idx != 7 and col_idx != 8 else (format_without_vat if col_idx == 7 else format_vat)
                    elif col_idx == 5:
                        c.number_format = format_disc
                    elif col_idx == 11:
                        c.number_format = "0%"
                        
                    # Apply background color fills
                    if col_idx == 11:
                        c.fill = accent1_fill
                    elif col_idx == 12:
                        c.fill = accent2_fill
                    elif col_idx == 13 and brand_name == "3BS":
                        c.fill = brand_fill
            
        # Grand Total Row (fully styled in yellow background)
        num_cols = 13 if brand_name == "3BS" else 12
        grand_total_vals = [None] * num_cols
        grand_total_vals[0] = "Grand Total"
        total_add_val = df_kept["ADD VALUE"].sum() if not df_kept.empty else 0.0
        grand_total_vals[11] = total_add_val
        
        brand_sheet.append(grand_total_vals)
        current_row = brand_sheet.max_row
        row_cells = brand_sheet[current_row]
        for col_idx in range(1, num_cols + 1):
            c = row_cells[col_idx - 1]
            c.font = bold_font
            c.fill = yellow_fill
            if col_idx == 12:
                c.number_format = format_with_vat
                
        autofit_sheet_columns(brand_sheet)

    # Generate sheets for all three brand blocks
    blocks = [
        (df_block1, "BI TVS"),
        (df_block2, "3BS"),
        (df_block3, "WABCO")
    ]
    
    for df_block, prefix in blocks:
        process_brand_report(df_block, prefix)
        
    # --- Step 3: Generate the NON ARCH Sheet ---
    log("Generating sheet 'NON ARCH'...")
    non_arch_sheet = wb.create_sheet("NON ARCH")
    non_arch_sheet.views.sheetView[0].showGridLines = True
    
    # Title on Row 1 (Shifted up from Row 2)
    non_arch_sheet.cell(row=1, column=1, value=f"NON ARCHIVED ADDITIONAL DISCOUNT REPORT ({month_year_str})").font = title_font
    
    accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")
    accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    # Headers at Row 3 (Shifted up from Row 4)
    headers = [
        "Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep",
        "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT",
        "GROSS AMNT", "ADD DIS", "ADD VALUE", "BRAND", "REASON"
    ]
    non_arch_sheet.append([])  # Row 2 (blank)
    non_arch_sheet.append(headers)  # Row 3
    
    header_row_cells = non_arch_sheet[3]
    for col_idx, header in enumerate(headers, 1):
        c = header_row_cells[col_idx - 1]
        c.font = bold_font
        if col_idx == 11:
            c.fill = accent1_fill
        elif col_idx == 12:
            c.fill = accent2_fill
        elif col_idx == 13:
            c.fill = brand_fill
        
    format_without_vat = src_sheet.cell(row=2, column=22).number_format or "General"
    format_vat = src_sheet.cell(row=2, column=23).number_format or "General"
    format_with_vat = src_sheet.cell(row=2, column=24).number_format or "General"
    format_disc = src_sheet.cell(row=2, column=21).number_format or "General"
    
    df_non_arch = pd.DataFrame(non_arch_rows)
    if not df_non_arch.empty:
        # Sort non archived rows by Excl_Reason (via Sort_Key) and then Brand_Group, Cus.name
        df_non_arch = df_non_arch.sort_values(by=["Sort_Key", "Brand_Group", "Cus.name", "Discount%"], ascending=[True, True, True, True])
        
        for _, row in df_non_arch.iterrows():
            vals = [
                row["Cus.code"], row["TOTAL SALE"], row["Cus.name"], row["Docnum"],
                row["Discount%"], row["Rep"], row["INVOICE AMNT W/O VAT"], row["VAT AMNT"],
                row["INVOICE AMNT WITH VAT"], row["GROSS AMNT"], row["ADD DIS"], row["ADD VALUE"],
                row["BRAND"], row["Excl_Reason"]
            ]
            non_arch_sheet.append(vals)
            current_row = non_arch_sheet.max_row
            row_cells = non_arch_sheet[current_row]
            for col_idx, val in enumerate(vals, 1):
                c = row_cells[col_idx - 1]
                c.font = default_font
                
                # Apply number formatting
                if col_idx in [2, 7, 8, 9, 10, 12]:
                    c.number_format = format_with_vat if col_idx != 7 and col_idx != 8 else (format_without_vat if col_idx == 7 else format_vat)
                elif col_idx == 5:
                    c.number_format = format_disc
                elif col_idx == 11:
                    c.number_format = "0%"
                    
                # Apply column fills
                if col_idx == 11:
                    c.fill = accent1_fill
                elif col_idx == 12:
                    c.fill = accent2_fill
                elif col_idx == 13 and val:
                    c.fill = brand_fill
            
    # Grand Total row for NON ARCH (fully styled in yellow background)
    grand_total_vals = [None] * 14
    grand_total_vals[0] = "Grand Total"
    total_non_arch_val = df_non_arch["ADD VALUE"].sum() if not df_non_arch.empty else 0.0
    grand_total_vals[11] = total_non_arch_val
    
    non_arch_sheet.append(grand_total_vals)
    current_row = non_arch_sheet.max_row
    row_cells = non_arch_sheet[current_row]
    for col_idx in range(1, 15):
        c = row_cells[col_idx - 1]
        c.font = bold_font
        c.fill = yellow_fill
        if col_idx == 12:
            c.number_format = format_with_vat
    
    autofit_sheet_columns(non_arch_sheet)

    # Auto-fit all columns in COPY, CN, and original sheets
    log("Auto-fitting column widths to match contents for COPY, CN, and original sheets...")
    autofit_sheet_columns(copy_sheet)
    autofit_sheet_columns(cn_sheet)
    autofit_sheet_columns(src_sheet)
    
    # Hide specified sheets
    log("Hiding worksheets...")
    sheets_to_hide = ["Ekway Sales Details", "BI TVS SALE", "3BS SALE", "WABCO SALE", "COPY", "CN", "NON ARCH"]
    for sheet_name in sheets_to_hide:
        if sheet_name in wb.sheetnames:
            wb[sheet_name].sheet_state = "hidden"
            
    log(f"Saving changes to '{output_file}'...")
    try:
        wb.save(output_file)
    except PermissionError:
        log(f"Error: Permission denied when saving '{output_file}'. Please close the file if it is open in Excel and run again.")
        return
    
    # Hide the raw base input file on Windows
    if os.name == 'nt' and input_file:
        import ctypes
        try:
            # 0x02 corresponds to FILE_ATTRIBUTE_HIDDEN
            ctypes.windll.kernel32.SetFileAttributesW(input_file, 0x02)
            log(f"Hidden base file: '{input_file}'")
        except Exception as e:
            log(f"Warning: Could not hide base file '{input_file}': {e}")
            
    log("Done! The file was successfully processed.")
    end_time = time.time()
    end_dt = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    elapsed = end_time - start_time
    log(f"Process finished at: {end_dt}")
    log(f"Total Execution Time: {elapsed:.2f} seconds")
    
    log_entry = f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - process_sales.py - Start: {start_dt}, End: {end_dt}, Elapsed: {elapsed:.2f}s\n"
    try:
        with open("execution_log.txt", "a") as f:
            f.write(log_entry)
    except Exception as e:
        log(f"Warning: Could not write to execution log: {e}")

if __name__ == "__main__":
    main()