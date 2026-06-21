import os
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

def log(msg):
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {msg}")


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

def autofit_sheet_columns(sheet, start_row=1):
    cols_data = list(sheet.iter_cols(values_only=True))
    if not cols_data:
        return
    for col_idx, col_cells in enumerate(cols_data, start=1):
        col_letter = openpyxl.utils.get_column_letter(col_idx)

        # Header floor: longest label in rows above start_row
        # Column A: skip header rows so the report title never widens the Cus.code column
        data_cells = col_cells[start_row - 1:]
        if col_idx == 1:
            header_max = 0
            data_cells = [x for x in data_cells if not (isinstance(x, str) and "REPORT" in x)]
        else:
            header_cells = [x for x in col_cells[:start_row - 1] if x is not None]
            header_max = max((get_numeric_len(x) for x in header_cells), default=0)

        non_none = [x for x in data_cells if x is not None]


        if not non_none:
            sheet.column_dimensions[col_letter].width = max(header_max + 3, 10)
            continue

        # Split into real values and formula strings
        real_vals    = [x for x in non_none if not (isinstance(x, str) and x.startswith("="))]
        formula_vals = [x for x in non_none if     (isinstance(x, str) and x.startswith("="))]

        # Measure real values
        if real_vals:
            all_numeric = all(isinstance(x, (int, float)) and not isinstance(x, bool) for x in real_vals)
            if all_numeric:
                data_max = max(get_numeric_len(min(real_vals)), get_numeric_len(max(real_vals)))
            else:
                data_max = max(10 if isinstance(x, (datetime.datetime, datetime.date)) else get_numeric_len(x) for x in real_vals)
        else:
            data_max = 0

        # For formula columns (GROSS AMNT, ADD VALUE) use col I (INVOICE AMNT WITH VAT) as width proxy
        if formula_vals:
            inv_col = cols_data[8] if len(cols_data) > 8 else []
            inv_data = [x for x in inv_col[start_row - 1:] if isinstance(x, (int, float)) and not isinstance(x, bool)]
            if inv_data:
                formula_proxy = max(get_numeric_len(min(inv_data)), get_numeric_len(max(inv_data)))
            else:
                formula_proxy = 14  # fallback: wide enough for any monetary amount
            data_max = max(data_max, formula_proxy)

        max_len = max(header_max, data_max)
        sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)

def create_combined_report(wb):
    import copy
    import re
    log("Creating combined 'ADD DIS' sheet...")
    
    brand_sheets = ["BI TVS", "3BS", "WABCO"]
    for s in brand_sheets:
        if s not in wb.sheetnames:
            log(f"Warning: Sheet '{s}' not found, skipping combination.")
            return

    # Delete existing 'ADD DIS' sheet if present
    if "ADD DIS" in wb.sheetnames:
        del wb["ADD DIS"]
    
    # Create the new 'ADD DIS' sheet right after 'BI TVS SALE' (index 4)
    try:
        bi_tvs_sale_idx = wb.sheetnames.index("BI TVS SALE")
        target_idx = bi_tvs_sale_idx + 1
    except ValueError:
        target_idx = 4
        
    ws_combined = wb.create_sheet("ADD DIS", index=target_idx)
    ws_combined.views.sheetView[0].showGridLines = True
    
    def adjust_formula(formula, offset):
        if not isinstance(formula, str) or not formula.startswith("="):
            return formula
        # Shift all row numbers preceded by a column letter by the offset
        def shift_match(match):
            val = int(match.group(0))
            if 1 <= val <= 10000:
                return str(val + offset)
            return match.group(0)
        return re.sub(r"(?<=[A-Z])\d+", shift_match, formula)

    target_row = 1
    
    for sheet_name in brand_sheets:
        ws_src = wb[sheet_name]
        source_max_row = ws_src.max_row
        source_max_col = ws_src.max_column
        
        # Calculate row offset for formula shifting
        offset = (target_row + 3) - 4
        
        for r in range(1, source_max_row + 1):
            is_grand_total = (r == source_max_row)
            
            # Copy all columns
            for c in range(1, source_max_col + 1):
                src_cell = ws_src.cell(row=r, column=c)
                tgt_cell = ws_combined.cell(row=target_row, column=c)
                
                # Copy value
                val = src_cell.value
                if isinstance(val, str) and val.startswith("="):
                    tgt_cell.value = adjust_formula(val, offset)
                else:
                    tgt_cell.value = val
                
                # Copy styles
                if src_cell.font:
                    tgt_cell.font = copy.copy(src_cell.font)
                if src_cell.fill:
                    tgt_cell.fill = copy.copy(src_cell.fill)
                if src_cell.border:
                    tgt_cell.border = copy.copy(src_cell.border)
                if src_cell.alignment:
                    tgt_cell.alignment = copy.copy(src_cell.alignment)
                if src_cell.number_format:
                    tgt_cell.number_format = src_cell.number_format
            
            # Copy row height if specified
            if r in ws_src.row_dimensions:
                h = ws_src.row_dimensions[r].height
                if h is not None:
                    ws_combined.row_dimensions[target_row].height = h
                
            target_row += 1
            
        # Add 3 blank rows after each brand section (except WABCO)
        if sheet_name != "WABCO":
            for _ in range(3):
                target_row += 1
                
    # Auto-fit columns of the combined sheet
    autofit_sheet_columns(ws_combined, start_row=3)
    
    # Hide all sheets except ADD DIS
    sheets_to_hide = ["Ekway Sales Details", "COPY", "CN", "BI TVS SALE", "BI TVS", "3BS SALE", "3BS", "WABCO SALE", "WABCO", "NON ARCH", "FULL GRN"]
    for s in sheets_to_hide:
        if s in wb.sheetnames:
            wb[s].sheet_state = "hidden"
            
    ws_combined.sheet_state = "visible"
    
    # Set the active sheet to ADD DIS using both active index and BookView activeTab
    wb.active = target_idx
    from openpyxl.workbook.views import BookView
    wb.views = [BookView(activeTab=target_idx)]

def main():
    import time
    start_time = time.time()
    start_dt = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log(f"Process started at: {start_dt}")

    # 1. Locate files
    credit_note_file = None
    for file in os.listdir("."):
        file_lower = file.lower()
        if file_lower.endswith(".xlsx") and "credit notes details processed" in file_lower and not file_lower.startswith("baseline_"):
            credit_note_file = file
            break
    if not credit_note_file:
        credit_note_file = "Ekway Credit Notes Details Processed.xlsx"
        
    sales_file = None
    for file in os.listdir("."):
        file_lower = file.lower()
        if file_lower.endswith(".xlsx") and "sales details processed" in file_lower and not file_lower.startswith("baseline_"):
            sales_file = file
            break
    if not sales_file:
        sales_file = "Ekway Sales Details Processed.xlsx"

    log(f"Using Credit Notes file: '{credit_note_file}'")
    log(f"Using Sales file: '{sales_file}'")

    if not os.path.exists(credit_note_file) or os.path.getsize(credit_note_file) == 0:
        log(f"Error: Credit report '{credit_note_file}' must be generated before making the final report! Pipeline aborted.")
        return
    if not os.path.exists(sales_file) or os.path.getsize(sales_file) == 0:
        log(f"Error: Sales report '{sales_file}' must be generated before making the final report! Pipeline aborted.")
        return

    # 2. Read Credit Notes Lookup
    log("Loading Credit Notes lookup data...")
    try:
        df_cn = pd.read_excel(credit_note_file, sheet_name="Sheet1", skiprows=2)
    except Exception as e:
        log(f"Error reading credit notes: {e}")
        return

    # Filter out Grand Total and non-invoices
    df_cn = df_cn[df_cn[df_cn.columns[0]] != "Grand Total"].copy()
    df_cn.columns = ['ref_inv', 'value']
    df_cn['ref_inv'] = pd.to_numeric(df_cn['ref_inv'], errors='coerce')
    df_cn['value'] = pd.to_numeric(df_cn['value'], errors='coerce').abs() # Ensure positive value
    df_cn = df_cn.dropna(subset=['ref_inv'])
    
    cn_lookup = df_cn.set_index('ref_inv')['value'].to_dict()
    log(f"Loaded {len(cn_lookup)} credit note invoice return values.")

    # 3. Load Sales Workbook
    log("Loading Sales workbook...")
    try:
        wb = openpyxl.load_workbook(sales_file)
    except PermissionError:
        log(f"Permission denied on '{sales_file}'. Please close the file in Excel and run again.")
        return
    except Exception as e:
        log(f"Error loading Sales workbook: {e}")
        return

    # Detect default font size and name from the sheet cells
    ref_font_name = "Helvetica"
    ref_font_size = 10.0
    for s_name in ["BI TVS", "3BS", "WABCO"]:
        if s_name in wb.sheetnames:
            ws_ref = wb[s_name]
            ref_cell = ws_ref.cell(row=4, column=1)
            if ref_cell and ref_cell.font and ref_cell.font.name:
                ref_font_name = ref_cell.font.name
                ref_font_size = ref_cell.font.size
                break

    default_font = Font(name=ref_font_name, size=ref_font_size)
    bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True)
    red_font = Font(name=ref_font_name, size=ref_font_size, color="FF0000")
    green_bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True, color="008000")
    brand_fill  = PatternFill(start_color="C1F0C8", end_color="C1F0C8", fill_type="solid")  # light green
    accent1_fill = PatternFill(start_color="DDEBF7", end_color="DDEBF7", fill_type="solid")  # light blue  (ADD DIS)
    accent2_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")  # light peach (ADD VALUE)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    grand_total_border = Border()

    full_grn_rows = []

    # 4. Process each brand worksheet
    for sheet_name in ["BI TVS", "3BS", "WABCO"]:
        if sheet_name not in wb.sheetnames:
            log(f"Warning: Sheet '{sheet_name}' not found. Skipping.")
            continue

        log(f"Processing sheet '{sheet_name}'...")
        ws = wb[sheet_name]
        ws.views.sheetView[0].showGridLines = True

        # Map headers
        headers = {}
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=3, column=col_idx).value
            if val is not None:
                headers[val.strip()] = col_idx

        col_docnum = headers.get("Docnum")
        col_gross = headers.get("GROSS AMNT")
        col_add_dis = headers.get("ADD DIS")
        col_add_value = headers.get("ADD VALUE")
        col_brand = headers.get("BRAND")

        if not col_docnum or not col_gross:
            log(f"Warning: Columns 'Docnum' or 'GROSS AMNT' missing in sheet '{sheet_name}'. Skipping.")
            continue

        # No helper columns written to worksheet (in-memory returns processing only)

        # Find data row boundaries using fast list(iter_rows())
        ws_rows = list(ws.iter_rows())
        grand_total_row_idx = None
        for r_idx, row in enumerate(ws_rows):
            if row[0].value == "Grand Total":
                grand_total_row_idx = r_idx + 1
                break

        end_data_row = grand_total_row_idx - 1 if grand_total_row_idx else len(ws_rows)

        kept_rows_data = []
        col_discount = headers.get("Discount%")
        col_inv_vat = headers.get("INVOICE AMNT WITH VAT")

        for r in range(4, end_data_row + 1):
            row_cells = ws_rows[r - 1]
            docnum_val = row_cells[col_docnum - 1].value
            gross_val = row_cells[col_gross - 1].value

            docnum_key = None
            if docnum_val is not None:
                try:
                    docnum_key = int(float(docnum_val))
                except (ValueError, TypeError):
                    docnum_key = docnum_val

            cn_val = cn_lookup.get(docnum_key, None)

            row_dict = {}
            for h_name, h_col in headers.items():
                row_dict[h_name] = row_cells[h_col - 1].value

            # Add BRAND key if not present
            if "BRAND" not in row_dict:
                row_dict["BRAND"] = sheet_name

            if cn_val is not None:
                cn_val = abs(cn_val)
                
                # Base returns deduction on INVOICE AMNT WITH VAT directly per request
                try:
                    vat_val = float(row_cells[col_inv_vat - 1].value) if col_inv_vat and row_cells[col_inv_vat - 1].value is not None else 0.0
                except (ValueError, TypeError):
                    vat_val = 0.0

                diff = vat_val - cn_val
                if diff > 0:
                    row_dict["GROSS AMNT"] = diff
                    row_dict["IS_RETURN"] = True
                    kept_rows_data.append(row_dict)
                else:
                    remaining_cn = cn_val - vat_val
                    row_dict["GROSS AMNT"] = remaining_cn
                    row_dict["ORIG_GROSS"] = vat_val
                    row_dict["ORIG_CN_VAL"] = cn_val
                    row_dict["IS_RETURN"] = True
                    full_grn_rows.append(row_dict)
            else:
                row_dict["IS_RETURN"] = False
                kept_rows_data.append(row_dict)

        # Clear rows 4 onwards in brand sheet
        if ws.max_row >= 4:
            ws.delete_rows(4, ws.max_row - 4 + 1)

        # Rewrite updated rows using append() and fast row formatting
        for row_dict in kept_rows_data:
            is_return = row_dict.get("IS_RETURN", False)
            row_font = red_font if is_return else default_font

            # Prepare values array matching the sheet columns
            vals = [None] * len(headers)
            for h_name, h_col in headers.items():
                vals[h_col - 1] = row_dict[h_name]

            # Reconstruct the formula for GROSS AMNT of non-return rows using the new current_row index
            current_row = ws.max_row + 1
            if not is_return:
                orig_gross_val = row_dict.get("GROSS AMNT")
                if isinstance(orig_gross_val, str) and orig_gross_val.startswith("="):
                    disc_val = float(row_dict.get("Discount%")) if col_discount and row_dict.get("Discount%") is not None else 0.0
                    if disc_val in [5.0, 7.5]:
                        divisor_str = f"{100.0 - disc_val:g}"
                        vals[col_gross - 1] = f"=I{current_row}/{divisor_str}*100"
                    else:
                        vals[col_gross - 1] = f"=I{current_row}"

            ws.append(vals)
            current_row = ws.max_row

            for h_name, h_col in headers.items():
                cell = ws._cells[(current_row, h_col)]
                cell.font = row_font

            if is_return and col_gross:
                ws._cells[(current_row, col_gross)].font = green_bold_font

            # Recalculate ADD VALUE formula
            col_gross_letter = openpyxl.utils.get_column_letter(col_gross)
            col_dis_letter = openpyxl.utils.get_column_letter(col_add_dis)
            c_add_val = ws._cells[(current_row, col_add_value)]
            c_add_val.value = f"={col_gross_letter}{current_row}*{col_dis_letter}{current_row}"
            c_add_val.font = row_font

            # Number formatting
            ws._cells[(current_row, col_gross)].number_format = '#,##0.00'
            c_add_val.number_format = '#,##0.00'
            if col_add_dis:
                ws._cells[(current_row, col_add_dis)].number_format = '0%'
            for c_idx in [2, 7, 8, 9]:
                if c_idx <= len(headers):
                    ws._cells[(current_row, c_idx)].number_format = '#,##0.00'
            
            # Apply column colour fills
            if col_add_dis:
                ws._cells[(current_row, col_add_dis)].fill = accent1_fill
            if col_add_value:
                ws._cells[(current_row, col_add_value)].fill = accent2_fill
            if col_brand and sheet_name == "3BS":
                ws._cells[(current_row, col_brand)].fill = brand_fill

        # Append new Grand Total Row using append()
        total_cols = len(headers)
        grand_total_vals = [None] * total_cols
        grand_total_vals[0] = "Grand Total"
        
        ws.append(grand_total_vals)
        current_row = ws.max_row
        for c_idx in range(1, total_cols + 1):
            cell = ws._cells[(current_row, c_idx)]
            cell.font = bold_font
            cell.fill = yellow_fill
            cell.border = grand_total_border

        sum_cols = [col_add_value]
        for c_idx in sum_cols:
            if c_idx <= total_cols:
                col_letter = openpyxl.utils.get_column_letter(c_idx)
                cell = ws._cells[(current_row, c_idx)]
                cell.value = f"=SUM({col_letter}4:{col_letter}{current_row-1})"
                cell.number_format = '#,##0.00'

        # Auto-fit columns
        autofit_sheet_columns(ws, start_row=3)

    # 5. Create or Clean FULL GRN Sheet
    log(f"Generating sheet 'FULL GRN' with {len(full_grn_rows)} fully returned rows...")
    if "FULL GRN" in wb.sheetnames:
        del wb["FULL GRN"]
    ws_grn = wb.create_sheet("FULL GRN")
    ws_grn.views.sheetView[0].showGridLines = True

    # Title on Row 1
    title_font = Font(name=ref_font_name, size=12, bold=True, underline="single")
    ws_grn.cell(row=1, column=1, value="FULL RETURNED INVOICES REPORT (FULL GRN)").font = title_font

    # Headers on Row 3
    grn_headers = [
        "Cus.code", "TOTAL SALE", "Cus.name", "Docnum", "Discount%", "Rep",
        "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT",
        "GROSS AMNT", "ADD DIS", "ADD VALUE", "BRAND"
    ]
    
    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    header_border = Border(top=Side(style='thin', color='D3D3D3'), bottom=Side(style='medium', color='000000'))
    
    ws_grn.append([])  # Row 2 (blank)
    ws_grn.append(grn_headers)  # Row 3
    
    header_row_cells = ws_grn[3]
    for col_idx, header in enumerate(grn_headers, 1):
        cell = header_row_cells[col_idx - 1]
        cell.font = bold_font
        cell.fill = header_fill
        cell.border = header_border

    # Write data rows using append()
    for row_dict in full_grn_rows:
        # Write matching fields
        vals = []
        for col_idx, h_name in enumerate(grn_headers, 1):
            val = row_dict.get(h_name, None)
            vals.append(val)
            
        ws_grn.append(vals)
        current_row = ws_grn.max_row
        
        for col_idx, h_name in enumerate(grn_headers, 1):
            cell = ws_grn._cells[(current_row, col_idx)]
            cell.font = default_font

            # Recalculate ADD VALUE formula
            if h_name == "ADD VALUE":
                cell.value = f"=J{current_row}*K{current_row}"

            # Number formatting
            if h_name in ["TOTAL SALE", "INVOICE AMNT W/O VAT", "VAT AMNT", "INVOICE AMNT WITH VAT", "GROSS AMNT", "ADD VALUE"]:
                cell.number_format = '#,##0.00'
            elif h_name in ["Discount%", "ADD DIS"]:
                cell.number_format = '0%'

            # BRAND Column Fill (Light Green)
            if h_name == "BRAND":
                cell.fill = brand_fill

    # Grand Total Row for FULL GRN
    total_cols = len(grn_headers)
    grand_total_vals = [None] * total_cols
    grand_total_vals[0] = "Grand Total"
    ws_grn.append(grand_total_vals)
    current_row = ws_grn.max_row
    for c_idx in range(1, total_cols + 1):
        cell = ws_grn._cells[(current_row, c_idx)]
        cell.font = bold_font
        cell.fill = yellow_fill
        cell.border = grand_total_border

    # Sum columns indices in grn_headers: 12 (ADD VALUE)
    sum_indices = [12]
    for c_idx in sum_indices:
        col_letter = openpyxl.utils.get_column_letter(c_idx)
        cell = ws_grn._cells[(current_row, c_idx)]
        if current_row > 4:
            cell.value = f"=SUM({col_letter}4:{col_letter}{current_row-1})"
        else:
            cell.value = 0.0
        cell.number_format = '#,##0.00'

    # Auto-fit columns
    autofit_sheet_columns(ws_grn, start_row=3)

    # Create combined ADD DIS report and set visibilities
    try:
        create_combined_report(wb)
    except Exception as cre:
        log(f"Error creating combined report: {cre}")

    # Save Sales file
    log(f"Saving changes to '{sales_file}'...")
    try:
        wb.save(sales_file)
        
        # Create a dynamically named copy for the user: EKWAY - BRANDWISE DISCOUNT REPORT - MONTH YEAR.xlsx
        try:
            import re
            import shutil
            ws_combined = wb["ADD DIS"]
            title_val = ws_combined.cell(row=1, column=1).value or ""
            match = re.search(r"\(([^)]+)\)", title_val)
            if match:
                month_year = match.group(1).strip()
                user_filename = f"EKWAY - BRANDWISE DISCOUNT REPORT - {month_year}.xlsx"
                
                # Set normal file attribute first if file exists to prevent permission error
                if os.path.exists(user_filename):
                    if os.name == 'nt':
                        try:
                            import ctypes
                            ctypes.windll.kernel32.SetFileAttributesW(user_filename, 0x80)
                        except:
                            pass
                    try:
                        os.remove(user_filename)
                    except:
                        pass
                
                shutil.copy(sales_file, user_filename)
                log(f"Created user-friendly copy: '{user_filename}'")
                
                # Send report email
                try:
                    import sys
                    if user_filename and os.path.exists(user_filename) and os.path.getsize(user_filename) > 0:
                        log("Dispatching report email...")
                        current_script_dir = os.path.dirname(os.path.abspath(__file__))
                        parent_dir = os.path.dirname(current_script_dir)
                        sys.path.append(os.path.join(parent_dir, "Email Combination"))
                        from send_report_email import send_email_report
                        send_email_report(user_filename)
                    else:
                        log("Error: Final report was not generated or is empty. Email will not be sent.")
                except Exception as email_err:
                    log(f"Warning: Email pipeline failed: {email_err}")
        except Exception as copy_err:
            log(f"Warning: Could not create user-friendly copy: {copy_err}")
            
    except PermissionError:
        log(f"Error: Permission denied when saving '{sales_file}'. Please close the file if it is open in Excel and run again.")
        return
    except Exception as e:
        log(f"Error saving updated workbook: {e}")
        return

    log("Done! Return values applied and FULL GRN sheet successfully processed.")
    end_time = time.time()
    end_dt = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    elapsed = end_time - start_time
    log(f"Process finished at: {end_dt}")
    log(f"Total Execution Time: {elapsed:.2f} seconds")
    
    log_entry = f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - process_returns.py - Start: {start_dt}, End: {end_dt}, Elapsed: {elapsed:.2f}s\n"
    try:
        with open("execution_log.txt", "a") as f:
            f.write(log_entry)
    except Exception as e:
        log(f"Warning: Could not write to execution log: {e}")

if __name__ == "__main__":
    main()