"""
Step 4 helpers: send the confirmation email (Gmail) and build the Excel file.
These functions only do ONE job each and know nothing about Flask.
"""
import html as htmllib
import os
import smtplib
import sqlite3
import ssl
from email.message import EmailMessage

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill



# ---------------------------------------------------------------------------
# EMAIL (Gmail + App Password)
# ---------------------------------------------------------------------------
def send_confirmation_email(order, item_name):
    """Send the 'order confirmed' email. Raises an error if anything fails;
    the caller decides what to do (we never want an email problem to break a payment)."""
    gmail_address = os.getenv("GMAIL_ADDRESS", "")
    app_password = os.getenv("GMAIL_APP_PASSWORD", "").replace(" ", "")  # Google shows it with spaces
    if not gmail_address or not app_password:
        raise RuntimeError("GMAIL_ADDRESS / GMAIL_APP_PASSWORD missing in .env")

    # Read these NOW (not at import time), so the values from .env are really used
    SHOP_NAME = os.getenv("SHOP_NAME", "College Merch")
    PICKUP_INFO = os.getenv("PICKUP_INFO", "Pickup details will be shared by the organisers.")
    esc = htmllib.escape  # students type their own name: never put raw text into HTML

    msg = EmailMessage()
    msg["Subject"] = f"Order #{order['id']} confirmed - {SHOP_NAME}"
    msg["From"] = f"{SHOP_NAME} <{gmail_address}>"
    msg["To"] = order["email"]

    text = f"""Hi {order['name']},

Your payment was received and your order is confirmed.

Order number : #{order['id']}
Item         : {item_name} ({order['size']}) x {order['qty']}
Amount paid  : Rs {order['amount']}
Payment ID   : {order['razorpay_payment_id']}
USN          : {order['usn']}

Pickup: {PICKUP_INFO}
Please carry your college ID card and show this email.

Thank you!
{SHOP_NAME}
"""
    html = f"""<div style="font-family:Arial,sans-serif;max-width:520px">
<h2 style="margin-bottom:4px">Order #{order['id']} confirmed</h2>
<p>Hi {esc(order['name'])}, your payment was received.</p>
<table cellpadding="6" style="border-collapse:collapse">
<tr><td><b>Item</b></td><td>{esc(item_name)} ({esc(order['size'])}) &times; {order['qty']}</td></tr>
<tr><td><b>Amount paid</b></td><td>&#8377;{order['amount']}</td></tr>
<tr><td><b>Payment ID</b></td><td>{esc(str(order['razorpay_payment_id']))}</td></tr>
<tr><td><b>USN</b></td><td>{esc(order['usn'])}</td></tr>
</table>
<p><b>Pickup:</b> {esc(PICKUP_INFO)}<br>Please carry your college ID card and show this email.</p>
<p>Thank you!<br>{esc(SHOP_NAME)}</p></div>"""
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")

    context = ssl.create_default_context()
    try:
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context, timeout=20) as server:
            server.login(gmail_address, app_password)
            server.send_message(msg)
    except (OSError, smtplib.SMTPConnectError):
        # Some hosts only allow port 587. Try that before giving up.
        with smtplib.SMTP("smtp.gmail.com", 587, timeout=20) as server:
            server.starttls(context=context)
            server.login(gmail_address, app_password)
            server.send_message(msg)


# ---------------------------------------------------------------------------
# EXCEL
# We REBUILD the whole file from the database every time. That is much safer
# than editing an existing file (no corruption, no duplicates).
# ---------------------------------------------------------------------------
COLUMNS = [
    "Order ID", "Name", "USN", "Email", "Phone", "Branch/Year", "Item", "Size", "Qty",
    "Amount", "Payment Status", "Razorpay Payment ID", "Order Time", "Email Sent",
]
STATUS_COLORS = {"PAID": "C6EFCE", "PENDING": "FFEB9C", "FAILED": "FFC7CE", "EXPIRED": "E7E6E6"}


def export_orders_to_excel(db_path, xlsx_path, product_names):
    db = sqlite3.connect(db_path)
    db.row_factory = sqlite3.Row
    orders = db.execute("SELECT * FROM orders ORDER BY id").fetchall()
    db.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Orders"
    ws.append(COLUMNS)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F4FD8")
        cell.alignment = Alignment(vertical="center")

    for o in orders:
        ws.append([
            o["id"], o["name"], o["usn"], o["email"], o["phone"], o["branch_year"],
            product_names.get(o["item"], o["item"]), o["size"], o["qty"], o["amount"],
            o["payment_status"], o["razorpay_payment_id"] or "", o["created_at"],
            "Yes" if o["email_sent"] else "No",
        ])
        row = ws[ws.max_row]
        # SECURITY: a name like "=HYPERLINK(...)" would run as an Excel formula.
        # Forcing every text cell to be plain text stops that.
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = "s"
        color = STATUS_COLORS.get(o["payment_status"])
        if color:
            row[10].fill = PatternFill("solid", fgColor=color)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, col in enumerate(COLUMNS, start=1):
        longest = max([len(col)] + [len(str(c.value or "")) for c in ws[ws.cell(1, i).column_letter]])
        ws.column_dimensions[ws.cell(1, i).column_letter].width = min(longest + 3, 40)

    # Save to a temp file first, then swap it in, so a crash never leaves a half-written file.
    tmp_path = xlsx_path + ".tmp"
    wb.save(tmp_path)
    os.replace(tmp_path, xlsx_path)  # fails with PermissionError if the file is open in Excel
