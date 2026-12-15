"""
Send ONE test email to yourself to check your Gmail settings.
    python test_email.py
"""
import os
from dotenv import load_dotenv
load_dotenv()

from notifications import send_confirmation_email

fake_order = {
    "id": 0, "name": "Test Student", "email": os.getenv("GMAIL_ADDRESS", ""),
    "size": "M", "qty": 1, "amount": 399, "razorpay_payment_id": "pay_TEST123", "usn": "1AB21CS001",
}
send_confirmation_email(fake_order, "College T-shirt")
print("Sent! Check your inbox (and the spam folder).")
