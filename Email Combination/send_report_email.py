import os
import sys
import re
import openpyxl
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders

# ================= CONFIGURATIONS =================
COORDINATOR_EMAIL = os.environ.get("COORDINATOR_EMAIL")
SALES_MANAGER_EMAIL = os.environ.get("SALES_MANAGER_EMAIL")

EMAIL_METHOD = os.environ.get("EMAIL_METHOD", "smtp")

SMTP_SERVER = os.environ.get("SMTP_SERVER", "smtp.gmail.com")
try:
    SMTP_PORT = int(os.environ.get("SMTP_PORT", "587"))
except ValueError:
    SMTP_PORT = 587
    
SMTP_USER = os.environ.get("SMTP_USER")
SMTP_PASSWORD = os.environ.get("SMTP_PASSWORD")

if not COORDINATOR_EMAIL or not SALES_MANAGER_EMAIL or (EMAIL_METHOD.lower() == "smtp" and (not SMTP_USER or not SMTP_PASSWORD)):
    if not os.environ.get("GITHUB_ACTIONS"):
        COORDINATOR_EMAIL = COORDINATOR_EMAIL or "ashenf@douglas.lk"
        SALES_MANAGER_EMAIL = SALES_MANAGER_EMAIL or "ashenf@douglas.lk"
        SMTP_USER = SMTP_USER or "reportsautoparts@gmail.com"
        SMTP_PASSWORD = SMTP_PASSWORD or "xvxg egco djom vdgp"
    else:
        raise ValueError("Email credentials not set in environment variables (COORDINATOR_EMAIL, SALES_MANAGER_EMAIL, SMTP_USER, SMTP_PASSWORD)")


def aggregate_brand_deductions(excel_path):
    if not os.path.exists(excel_path):
        raise FileNotFoundError(f"Excel report not found at: {excel_path}")

    print(f"[{sys.argv[0]}] Loading Excel report data from: {excel_path}")
    wb = openpyxl.load_workbook(excel_path, data_only=True)

    brand_data = {}
    brand_sheets = ["BI TVS", "3BS", "WABCO"]

    for s_name in brand_sheets:
        if s_name not in wb.sheetnames:
            print(f"Warning: Sheet {s_name} not found in workbook. Skipping.")
            continue

        ws = wb[s_name]
        headers = {}
        for col_idx in range(1, ws.max_column + 1):
            val = ws.cell(row=3, column=col_idx).value
            if val is not None:
                headers[val.strip()] = col_idx

        col_docnum  = headers.get("Docnum")
        col_inv_vat = headers.get("INVOICE AMNT WITH VAT")
        col_disc    = headers.get("Discount%")
        col_add_dis = headers.get("ADD DIS")
        col_gross   = headers.get("GROSS AMNT")
        col_add_val = headers.get("ADD VALUE")

        if not col_add_val or not col_inv_vat or not col_gross:
            print(f"Warning: Missing required columns in sheet {s_name}.")
            continue

        brand_sum = 0.0
        for r in range(4, ws.max_row + 1):
            docnum_val = ws.cell(row=r, column=col_docnum).value if col_docnum else None
            if docnum_val == "Grand Total" or docnum_val is None:
                continue

            inv_amt   = ws.cell(row=r, column=col_inv_vat).value
            disc_pct  = ws.cell(row=r, column=col_disc).value if col_disc else 0.0
            add_dis   = ws.cell(row=r, column=col_add_dis).value if col_add_dis else 0.10
            gross_val = ws.cell(row=r, column=col_gross).value

            if inv_amt is None:
                continue

            try:
                inv_amt_val = float(inv_amt)
            except Exception:
                continue

            if isinstance(gross_val, (int, float)):
                gross_amt = float(gross_val)
            else:
                try:
                    disc_pct_val = float(disc_pct) if disc_pct is not None else 0.0
                except Exception:
                    disc_pct_val = 0.0
                gross_amt = inv_amt_val / (100.0 - disc_pct_val) * 100.0 if disc_pct_val in [5.0, 7.5] else inv_amt_val

            try:
                add_dis_val = float(add_dis) if add_dis is not None else 0.10
            except Exception:
                add_dis_val = 0.10

            brand_sum += gross_amt * add_dis_val

        brand_data[s_name] = brand_sum
        print(f"  -> Brand '{s_name}' aggregated additional discount total: LKR {brand_sum:,.2f}")

    return brand_data


def generate_deductions_chart(brand_data, output_img_path):
    """Deprecated/unused — kept for codebase compatibility."""
    pass


def compose_html_body(brand_data, month_year, excel_path):
    """
    Composes the HTML body in a simple, pure elegant white card layout.
    Follows modern minimalist UI/UX concepts.
    """
    grand_total = sum(brand_data.values())
    filename    = os.path.basename(excel_path)

    # Build alternating table rows
    table_rows = []
    for idx, (brand, val) in enumerate(brand_data.items()):
        display_brand = "DANA | SVL | SVL CLUTCH" if brand == "3BS" else brand
        bg = "#f5f7ff" if idx % 2 == 1 else "#ffffff"
        table_rows.append(f"""
              <tr style="background-color:{bg};">
                <td class="data-cell" style="padding:14px 18px;border-bottom:1px solid #e2e8f0;font-size:13.5px;color:#334155;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;text-align:left;">{display_brand}</td>
                <td class="data-cell" style="padding:14px 18px;text-align:right;border-bottom:1px solid #e2e8f0;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;font-size:13.5px;color:#0f172a;font-weight:600;">LKR {val:,.2f}</td>
              </tr>""")

    rows_html = "\n".join(table_rows)

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1.0">
  <title>Ekway Brandwise Discount Report — {month_year}</title>
  <style>
    @media only screen and (max-width: 480px) {{
      .outer-table {{
        padding: 20px 10px !important;
      }}
      .card-container {{
        border-radius: 12px !important;
      }}
      .content-block {{
        padding: 28px 16px !important;
      }}
      .table-card-cell {{
        padding: 16px 10px !important;
      }}
      .header-cell {{
        padding: 10px 12px !important;
        font-size: 10px !important;
      }}
      .data-cell {{
        padding: 12px 12px !important;
        font-size: 12.5px !important;
      }}
      .grand-total-cell {{
        padding: 14px 12px !important;
        font-size: 13px !important;
      }}
    }}
  </style>
</head>
<body style="margin:0;padding:0;background-color:#f8fafc;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">

  <!-- Outer wrapper -->
  <table role="presentation" class="outer-table" width="100%" cellpadding="0" cellspacing="0" style="background-color:#f8fafc;padding:60px 20px;min-height:100vh;">
    <tr>
      <td align="center">
        <!-- Card Container -->
        <table role="presentation" class="card-container" width="560" cellpadding="0" cellspacing="0" style="max-width:560px;width:100%;background-color:#ffffff;border:1px solid #e2e8f0;border-radius:16px;box-shadow:0 10px 25px -5px rgba(0,0,0,0.02), 0 8px 10px -6px rgba(0,0,0,0.02);overflow:hidden;">
          
          <!-- Content Block -->
          <tr>
            <td class="content-block" style="padding:45px 40px 35px 40px;">
              
              <!-- Header Section -->
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:32px;">
                <tr>
                  <td>
                    <p style="margin:0 0 6px;font-size:10px;letter-spacing:0.12em;color:#94a3b8;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;text-transform:uppercase;font-weight:600;">Auto Parts Division</p>
                    <h2 style="margin:0;font-size:22px;font-weight:700;color:#0f172a;letter-spacing:-0.02em;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">Ekway Brandwise Discount Report</h2>
                  </td>
                </tr>
              </table>

              <p style="margin:0 0 16px;font-size:14px;color:#475569;line-height:1.6;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">Dear Team,</p>
              <p style="margin:0 0 32px;font-size:14px;color:#475569;line-height:1.6;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
                The automated discount report for the period of <strong>{month_year}</strong> has been successfully processed and finalized. The brand-wise summary totals are presented below:
              </p>

              <!-- Attachment Badge -->
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:32px;background-color:#f8fafc;border:1px solid #e2e8f0;border-radius:8px;">
                <tr>
                  <td style="padding:14px 20px;">
                    <span style="display:block;font-size:10px;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;color:#94a3b8;text-transform:uppercase;letter-spacing:0.05em;margin-bottom:4px;">Attached Report File</span>
                    <span style="display:block;font-size:13px;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;color:#334155;font-weight:600;word-break:break-all;">{filename}</span>
                  </td>
                </tr>
              </table>

              <!-- Table Card Container -->
              <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:32px;background-color:#f8fafc;border:1px solid #e2e8f0;border-radius:12px;border-collapse:separate;overflow:hidden;">
                <tr>
                  <td class="table-card-cell" style="padding:24px 20px;">
                    <!-- Section Subtitle -->
                    <p style="margin:0 0 16px;font-size:9.5px;font-weight:600;letter-spacing:0.08em;text-transform:uppercase;color:#94a3b8;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;">Brand Breakdown Summary</p>

                    <!-- Table Container -->
                    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;background-color:#ffffff;border:1px solid #e2e8f0;border-radius:8px;overflow:hidden;">
                      <thead>
                        <tr style="background-color:#eef2ff;border-bottom:2px solid #c7d2fe;">
                          <th class="header-cell" style="text-align:left;padding:14px 18px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.05em;color:#4f46e5;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">Brand</th>
                          <th class="header-cell" style="text-align:right;padding:14px 18px;font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:0.05em;color:#4f46e5;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">Total Discount Value</th>
                        </tr>
                      </thead>
                      <tbody>
{rows_html}
                        <!-- Grand Total Row -->
                        <tr style="background-color:#ffffff;">
                          <td class="grand-total-cell" style="padding:18px;font-size:13.5px;font-weight:700;color:#0f172a;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;border-top:2px solid #e2e8f0;text-align:left;">Grand Total</td>
                          <td class="grand-total-cell" style="padding:18px;text-align:right;font-family:Consolas,'SF Mono','Liberation Mono',Menlo,monospace;font-size:14.5px;font-weight:700;color:#0f172a;border-top:2px solid #e2e8f0;">LKR {grand_total:,.2f}</td>
                        </tr>
                      </tbody>
                    </table>
                  </td>
                </tr>
              </table>



            </td>
          </tr>

          <!-- Footer Block -->
          <tr>
            <td style="background-color:#f8fafc;border-top:1px solid #e2e8f0;padding:24px 40px;border-bottom-left-radius:16px;border-bottom-right-radius:16px;text-align:center;">
              <p style="margin:0 0 8px;font-size:11px;color:#64748b;line-height:1.6;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
                This is an automated email. Please do not reply directly to this message.
              </p>
              <p style="margin:0;font-size:9px;font-weight:600;text-transform:uppercase;letter-spacing:0.08em;color:#4f46e5;font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,Helvetica,Arial,sans-serif;">
                Developed by ASHEN
              </p>
            </td>
          </tr>

        </table>
      </td>
    </tr>
  </table>

</body>
</html>"""
    return html



def send_via_outlook(excel_path, brand_data, month_year):
    import win32com.client
    print(f"[{sys.argv[0]}] Connecting to Outlook Application COM interface...")
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = f"{COORDINATOR_EMAIL}; {SALES_MANAGER_EMAIL}"
    mail.Subject = f"EKWAY - BRANDWISE DISCOUNT REPORT - {month_year.upper()}"
    mail.HTMLBody = compose_html_body(brand_data, month_year, excel_path)
    mail.Attachments.Add(os.path.abspath(excel_path))
    print(f"[{sys.argv[0]}] Dispatching email via Outlook desktop client...")
    mail.Send()
    print("SUCCESS: Email sent via Outlook client.")


def send_via_smtp(excel_path, brand_data, month_year):
    print(f"[{sys.argv[0]}] Connecting to SMTP Server: {SMTP_SERVER}:{SMTP_PORT}...")
    msg = MIMEMultipart("related")
    msg["Subject"] = f"EKWAY - BRANDWISE DISCOUNT REPORT - {month_year.upper()}"
    msg["From"]    = SMTP_USER
    msg["To"]      = f"{COORDINATOR_EMAIL}, {SALES_MANAGER_EMAIL}"

    msg_alt = MIMEMultipart("alternative")
    msg.attach(msg_alt)
    msg_alt.attach(MIMEText(compose_html_body(brand_data, month_year, excel_path), "html"))

    part = MIMEBase("application", "octet-stream")
    with open(excel_path, "rb") as f:
        part.set_payload(f.read())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(excel_path)}"')
    msg.attach(part)

    server = smtplib.SMTP(SMTP_SERVER, SMTP_PORT)
    server.starttls()
    server.login(SMTP_USER, SMTP_PASSWORD)
    server.sendmail(SMTP_USER, [COORDINATOR_EMAIL, SALES_MANAGER_EMAIL], msg.as_string())
    server.quit()
    print("SUCCESS: Email sent via SMTP.")


def send_email_report(excel_path):
    filename   = os.path.basename(excel_path)
    match      = re.search(r"REPORT - ([^.]+)", filename)
    month_year = match.group(1).strip() if match else "Selected Month"

    try:
        brand_data = aggregate_brand_deductions(excel_path)

        if EMAIL_METHOD.lower() == "outlook":
            try:
                send_via_outlook(excel_path, brand_data, month_year)
            except Exception as outlook_err:
                print(f"Warning: Outlook dispatch failed ({outlook_err}). Falling back to SMTP...")
                send_via_smtp(excel_path, brand_data, month_year)
        else:
            send_via_smtp(excel_path, brand_data, month_year)

    except Exception as e:
        print(f"Error executing email pipeline: {e}")
        raise


if __name__ == "__main__":
    report_file = None
    for file in os.listdir("."):
        if file.lower().endswith(".xlsx") and "brandwise discount report" in file.lower():
            if "may 2026" in file.lower():
                report_file = file
                break
            else:
                report_file = file

    if report_file:
        try:
            send_email_report(report_file)
        except Exception as err:
            print(f"Local test execution failed: {err}")
    else:
        print("No brandwise discount report workbook found in current directory.")
