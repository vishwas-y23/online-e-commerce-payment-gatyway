"""
Pretend to be Razorpay and send a signed 'payment.captured' webhook to your own app.
No ngrok needed. Usage (app.py must be running in another terminal):

    python test_webhook.py order_XXXXXXXX

Get the order id from the database: the 'razorpay_order_id' column of an order
where you clicked Pay but did NOT finish paying.
"""
import hashlib
import hmac
import json
import os
import sys

import requests
from dotenv import load_dotenv

load_dotenv()
secret = os.getenv("RAZORPAY_WEBHOOK_SECRET", "")
if not secret:
    sys.exit("RAZORPAY_WEBHOOK_SECRET is missing in .env")
if len(sys.argv) < 2:
    sys.exit("Usage: python test_webhook.py <razorpay_order_id> [amount_in_rupees]")

rp_order_id = sys.argv[1]
amount_rupees = int(sys.argv[2]) if len(sys.argv) > 2 else 199  # must match the order's total in rupees

body = json.dumps({
    "event": "payment.captured",
    "payload": {"payment": {"entity": {
        "id": "pay_FAKE" + rp_order_id[-6:],
        "order_id": rp_order_id,
        "amount": amount_rupees * 100,
        "status": "captured",
    }}},
}).encode()

signature = hmac.new(secret.encode(), body, hashlib.sha256).hexdigest()
r = requests.post("http://127.0.0.1:5000/webhook", data=body,
                  headers={"X-Razorpay-Signature": signature, "Content-Type": "application/json"})
print(r.status_code, r.text)
