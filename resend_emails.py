"""
Safety net: for every PAID order whose email was NOT sent (email_sent = 0),
send it now. Also rebuilds orders.xlsx. Run it any time:
    python resend_emails.py
"""
import sqlite3
from app import DATABASE, after_payment

db = sqlite3.connect(DATABASE)
ids = [r[0] for r in db.execute(
    "SELECT id FROM orders WHERE payment_status = 'PAID' AND email_sent = 0")]
db.close()

print(f"{len(ids)} paid order(s) waiting for an email.")
for order_id in ids:
    print("Processing order", order_id)
    after_payment(order_id)
print("Done.")
