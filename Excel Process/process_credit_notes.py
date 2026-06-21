import os
import ctypes
import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.views import Selection

def log(msg):
    print(f"[{datetime.datetime.now().strftime('%H:%M:%S')}] {msg}")


def main():
    import time
    start_time = time.time()
    start_dt = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    log(f"Process started at: {start_dt}")

    # Find files starting with 'Ekway Credit Notes Details' (ignoring case)
    input_file = None
    for file in os.listdir("."):
        file_lower = file.lower()
        if file_lower.endswith(".xlsx"):
            if file_lower.startswith("ekway credit notes details") and "processed" not in file_lower:
                input_file = file
                break
                
    output_file = "Ekway Credit Notes Details Processed.xlsx"
    
    if not input_file:
        log("Error: Input file starting with 'Ekway Credit Notes Details' not found in the current directory.")
        return

    log(f"Loading '{input_file}'...")
    try:
        df = pd.read_excel(input_file, sheet_name="DSL Sales Return Details - Spar")
    except PermissionError:
        log(f"Error: Permission denied when reading '{input_file}'. Please close the file in Excel.")
        return
    except Exception as e:
        log(f"Error reading '{input_file}': {e}")
        return

    # Find the key columns dynamically to handle potential trailing/leading spaces
    col_mapping = {col.strip().upper(): col for col in df.columns}
    
    col_cus_ref = col_mapping.get("CUS. REF. NO.", None)
    col_ref_inv = col_mapping.get("REFERENCE INVOICE", None)
    col_line_amt = col_mapping.get("LINE AMT. WITH VAT.", None)
    
    if not col_cus_ref:
        log("Error: Column 'CUS. REF. NO.' not found in the sheet.")
        return
    if not col_ref_inv:
        log("Error: Column 'REFERENCE INVOICE' not found in the sheet.")
        return
    if not col_line_amt:
        log("Error: Column 'LINE AMT. WITH VAT.' not found in the sheet.")
        return

    log("Filtering and sorting ESR rows...")
    # Keep only rows where CUS. REF. NO. starts with 'ESR' (case-insensitive)
    df_esr = df[df[col_cus_ref].astype(str).str.strip().str.upper().str.startswith("ESR")].copy()
    # Sort these rows by CUS. REF. NO. ascending
    df_esr_sorted = df_esr.sort_values(by=col_cus_ref, ascending=True, kind="mergesort")
    
    log(f"Found {len(df_esr_sorted)} ESR data rows.")

    # Load workbook with openpyxl to modify in-place
    log(f"Loading workbook with openpyxl for formatting...")
    try:
        wb = openpyxl.load_workbook(input_file)
    except PermissionError:
        log(f"Error: Permission denied when loading '{input_file}' with openpyxl. Please close the file if it is open in Excel.")
        return
    except Exception as e:
        log(f"Error loading workbook with openpyxl: {e}")
        return

    ws = wb["DSL Sales Return Details - Spar"]
    
    # Enable gridlines visibility explicitly
    ws.views.sheetView[0].showGridLines = True

    # Identify the font properties of the raw sheet to keep it matching
    ref_cell = ws.cell(row=2, column=1)
    ref_font_name = ref_cell.font.name if ref_cell and ref_cell.font and ref_cell.font.name else "Helvetica"
    ref_font_size = ref_cell.font.size if ref_cell and ref_cell.font and ref_cell.font.size else 10.0
    
    default_font = Font(name=ref_font_name, size=ref_font_size)
    bold_font = Font(name=ref_font_name, size=ref_font_size, bold=True)
    
    # Save the original cells matching the sorted ESR rows
    # Index in pandas df is 0-based, so row in excel is idx + 2
    esr_excel_rows = [idx + 2 for idx in df_esr_sorted.index]
    
    log("Rewriting DSL Sales Return Details - Spar data rows...")
    ws_rows = list(ws.iter_rows())
    saved_rows_data = []
    max_cols = ws.max_column
    for r in esr_excel_rows:
        row_data = []
        src_row_cells = ws_rows[r - 1]
        for c in range(1, max_cols + 1):
            cell = src_row_cells[c - 1]
            row_data.append({
                "value": cell.value,
                "number_format": cell.number_format
            })
        saved_rows_data.append(row_data)
        
    # Overwrite rows 2 onwards with the saved data
    for i, row_data in enumerate(saved_rows_data, start=2):
        row_cells = ws[i]
        for col_idx, cell_info in enumerate(row_data, start=1):
            cell = row_cells[col_idx - 1]
            cell.value = cell_info["value"]
            cell.number_format = cell_info["number_format"]
            cell.font = default_font
            
    # Delete extra rows from the worksheet
    extra_rows_start = len(saved_rows_data) + 2
    if ws.max_row >= extra_rows_start:
        ws.delete_rows(extra_rows_start, ws.max_row - extra_rows_start + 1)
        
    # Resize Excel Table object dsl_sales_return_details_spar
    table_name = "dsl_sales_return_details_spar"
    if table_name in ws.tables:
        table = ws.tables[table_name]
        new_range = f"A1:N{len(saved_rows_data) + 1}"
        table.ref = new_range
        if table.autoFilter:
            table.autoFilter.ref = new_range
        log(f"Resized Excel table '{table_name}' reference to '{new_range}'")
    else:
        log(f"Warning: Excel table '{table_name}' not found in the sheet.")

    # --- Create Sheet1 (Pivot-like Summary) ---
    log("Generating Sheet1 summary details...")
    if "Sheet1" in wb.sheetnames:
        del wb["Sheet1"]
    sheet1 = wb.create_sheet("Sheet1")
    sheet1.views.sheetView[0].showGridLines = True
    
    # Calculate group-by in python: unique REFERENCE INVOICE and sum LINE AMT. WITH VAT.
    # Drop rows where REFERENCE INVOICE is nan
    df_pivot = df_esr_sorted.dropna(subset=[col_ref_inv])
    df_pivot = df_pivot.groupby(col_ref_inv, as_index=False)[col_line_amt].sum()
    df_pivot = df_pivot.sort_values(by=col_ref_inv, ascending=True)
    
    # Headers on Row 3
    sheet1.append([]) # Row 1 (blank)
    sheet1.append([]) # Row 2 (blank)
    sheet1.append(["Row Labels", "Sum of LINE AMT. WITH VAT."]) # Row 3
    
    # Professional Header style
    header_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    header_border = Border(top=Side(style='thin', color='D3D3D3'), bottom=Side(style='medium', color='000000'))
    
    header_row_cells = sheet1[3]
    header_row_cells[0].font = bold_font
    header_row_cells[1].font = bold_font
    header_row_cells[0].fill = header_fill
    header_row_cells[1].fill = header_fill
    header_row_cells[0].border = header_border
    header_row_cells[1].border = header_border
    
    comma_format = '#,##0.00'
    
    for _, row in df_pivot.iterrows():
        ref_val = row[col_ref_inv]
        # Clean .0 from floats representing integers
        if isinstance(ref_val, float) and ref_val.is_integer():
            ref_val = int(ref_val)
            
        sum_val = row[col_line_amt]
        
        sheet1.append([ref_val, sum_val])
        current_row = sheet1.max_row
        row_cells = sheet1[current_row]
        row_cells[0].font = default_font
        row_cells[1].font = default_font
        row_cells[1].number_format = comma_format
        
    # Grand Total row
    grand_total_val = df_pivot[col_line_amt].sum()
    sheet1.append(["Grand Total", grand_total_val])
    current_row = sheet1.max_row
    row_cells = sheet1[current_row]
    
    row_cells[0].font = bold_font
    row_cells[1].font = bold_font
    row_cells[1].number_format = comma_format
    
    # Yellow fill
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    row_cells[0].fill = yellow_fill
    row_cells[1].fill = yellow_fill
    
    # Accounting double line border for Grand Total
    grand_total_border = Border()
    row_cells[0].border = grand_total_border
    row_cells[1].border = grand_total_border
    
    # Helper to estimate formatted width of numeric value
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

    # Helper to auto-fit columns in a sheet
    def autofit_sheet_columns(sheet, start_row=1):
        cols_data = list(sheet.iter_cols(values_only=True))
        if not cols_data:
            return
        for col_idx, col_cells in enumerate(cols_data, start=1):
            col_letter = openpyxl.utils.get_column_letter(col_idx)
            max_len = 0
            for r_idx in range(start_row - 1, len(col_cells)):
                val = col_cells[r_idx]
                if val is not None:
                    if isinstance(val, (datetime.datetime, datetime.date)):
                        val_str_len = 10
                    else:
                        val_str_len = get_numeric_len(val)
                    max_len = max(max_len, val_str_len)
            sheet.column_dimensions[col_letter].width = max(max_len + 3, 10)

    # Auto-fit columns
    log("Auto-fitting column widths...")
    autofit_sheet_columns(ws, start_row=1)
    autofit_sheet_columns(sheet1, start_row=3)
    
    # Set DSL Sales Return Details - Spar as active worksheet and select cell I10
    log("Setting active sheet and cell selection...")
    wb.active = ws
    view = ws.views.sheetView[0]
    if view.selection:
        for sel in view.selection:
            sel.activeCell = 'I10'
            sel.sqref = 'I10'
    else:
        view.selection = [Selection(activeCell='I10', sqref='I10')]

    log(f"Saving changes to '{output_file}'...")
    try:
        wb.save(output_file)
    except PermissionError:
        log(f"Error: Permission denied when saving '{output_file}'. Please close the file if it is open in Excel and run again.")
        return
    except Exception as e:
        log(f"Error saving processed workbook: {e}")
        return
        
    # Hide the raw base input file on Windows
    if os.name == 'nt' and input_file:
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
    
    log_entry = f"{datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} - process_credit_notes.py - Start: {start_dt}, End: {end_dt}, Elapsed: {elapsed:.2f}s\n"
    try:
        with open("execution_log.txt", "a") as f:
            f.write(log_entry)
    except Exception as e:
        log(f"Warning: Could not write to execution log: {e}")

if __name__ == "__main__":
    main()