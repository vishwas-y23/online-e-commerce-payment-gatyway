# College Merch Shop

A small web shop for selling college merchandise (T-shirts, hoodies, caps) to students.
A student fills in an order form, pays online with **UPI or card through Razorpay**, and only
**after the payment is confirmed** does the order count as paid: the confirmation email is
sent and the order appears as `PAID` in the Excel sheet.

Built with free and open-source tools (Python, Flask, SQLite). The only paid part is
Razorpay's per-transaction fee once you accept real payments.
WEBSITE LINK:https://vishwasy.pythonanywhere.com/

> This is a learning project built step by step. Read the code comments in `app.py`: they
> explain each part.

## Features

- Order form with validation (name, USN, branch/year, email, mobile, item, size, quantity)
- Prices are calculated **on the server**, so they cannot be edited in the browser
- Razorpay Checkout popup (UPI, cards, and other methods Razorpay offers)
- Payment is confirmed in two independent ways:
  - **Signature check** when the student returns from the payment popup (`/verify`)
  - **Webhook** sent directly by Razorpay's server (`/webhook`), which works even if the
    student closes the browser after paying
- Each order becomes `PAID` only once, so there are no duplicate emails
- Confirmation email through Gmail (App Password)
- Excel file (`orders.xlsx`) rebuilt from the database, with a payment status column
- Password-protected admin page:
  - search by name, USN, email, phone or order number
  - totals, and how many of each item and size to order from your supplier
  - download the Excel file
  - resend a confirmation email
  - manually mark an order as paid (for the rare case where the webhook never arrived)
- Unpaid orders are marked `EXPIRED` after 24 hours
- One paid order per USN per item

## How it works

```
Student fills form
      |
      v
Order saved in SQLite  (status = PENDING)
      |
      v
Student pays in the Razorpay popup
      |
      +--> browser sends proof to /verify ----+
      |                                       |  whichever arrives first
      +--> Razorpay calls /webhook -----------+  marks the order PAID (once)
                                              |
                                              v
                     email is sent + orders.xlsx is rebuilt
```

The database is the real record. The Excel file is only a report generated from it, which
avoids corrupted or out-of-sync spreadsheets.

## Order statuses

| Status | Meaning |
|---|---|
| `PENDING` | Order saved, payment not completed yet |
| `PAID` | Payment confirmed (by signature check or webhook) |
| `EXPIRED` | Still unpaid after 24 hours. If the student pays late anyway, it becomes `PAID` |

## Excel columns

`Order ID | Name | USN | Email | Phone | Branch/Year | Item | Size | Qty | Amount | Payment Status | Razorpay Payment ID | Order Time | Email Sent`

## Project structure

```
merch-shop/
├── app.py               # Flask app: routes, validation, payment, webhook, admin
├── notifications.py     # Gmail email + Excel export
├── resend_emails.py     # Sends missed emails for PAID orders (run manually)
├── test_email.py        # Sends one test email to check Gmail settings
├── test_webhook.py      # Sends a signed fake webhook to your local app
├── requirements.txt
├── .env.example         # Copy to .env and fill in
├── .gitignore
├── templates/
│   ├── order.html       # Order form
│   ├── summary.html     # Order summary + Pay button
│   ├── login.html       # Admin login
│   └── admin.html       # Admin dashboard
└── static/
    └── style.css
```

## Getting started (local)

Requires **Python 3.10 or newer**.

```bash
# 1. Create and activate a virtual environment
python -m venv venv
venv\Scripts\activate            # Windows
# source venv/bin/activate       # Mac / Linux

# 2. Install packages
pip install -r requirements.txt

# 3. Create your settings file
copy .env.example .env           # Windows
# cp .env.example .env           # Mac / Linux
# then open .env and fill in your values (see the table below)

# 4. Run
python app.py
```

Open <http://127.0.0.1:5000>. The database (`orders.db`) is created automatically.

> On Windows PowerShell, if activating the virtual environment is blocked, run
> `Set-ExecutionPolicy -Scope CurrentUser RemoteSigned` once.

## Configuration (`.env`)

Never commit this file. It is already listed in `.gitignore`.

| Variable | Required | Description |
|---|---|---|
| `SECRET_KEY` | Yes | Long random text that protects login sessions. Generate with `python -c "import secrets; print(secrets.token_hex(32))"` |
| `RAZORPAY_KEY_ID` | Yes | Starts with `rzp_test_` (test mode) or `rzp_live_` (live) |
| `RAZORPAY_KEY_SECRET` | Yes | Shown once when you generate the key |
| `RAZORPAY_WEBHOOK_SECRET` | Yes | Any long random text **you** choose. It must match the secret typed in the Razorpay webhook settings exactly. Not the same as the API key secret |
| `GMAIL_ADDRESS` | Yes | The Gmail account that sends confirmations |
| `GMAIL_APP_PASSWORD` | Yes | A 16-character Google App Password (needs 2-Step Verification). Not your normal password |
| `ADMIN_PASSWORD` | Yes | Password for `/admin`. If empty, the admin page is disabled. Use 12+ characters |
| `SHOP_NAME` | No | Name used in emails |
| `PICKUP_INFO` | No | Pickup instructions included in the confirmation email |
| `PRODUCTION` | No | Set to `1` on a real server so the login cookie is HTTPS-only |

### Changing products and prices

Edit the `PRODUCTS` dictionary near the top of `app.py`. Prices are in rupees and are always
read on the server.

## Setting up Razorpay (test mode)

1. Create a free account at [razorpay.com](https://razorpay.com) and switch the dashboard to **Test Mode**.
2. Generate test API keys (Account & Settings, then API Keys) and put them in `.env`.
3. Test with fake money:
   - UPI ID `success@razorpay` simulates a successful payment
   - UPI ID `failure@razorpay` simulates a failed payment
   - Test card `4111 1111 1111 1111`, any future expiry, any CVV
4. Set up the **webhook** (see the next section).

Amounts sent to Razorpay are in **paise** (Rs 399 is `39900`). The code does this conversion.

## Testing the webhook

Razorpay needs a public URL to reach your server.

**Option A: no tunnel needed.** Pretend to be Razorpay with the helper script. Start the app,
click **Pay** on an order and close the popup (so the order has a Razorpay order ID), then:

```bash
python test_webhook.py order_XXXXXXXX 399
```

The second value is the order total in rupees.

**Option B: real webhook with [ngrok](https://ngrok.com).** Run `ngrok http 5000`, then in the
Razorpay dashboard (Account & Settings, Webhooks) add `https://<your-ngrok-address>/webhook`
with your `RAZORPAY_WEBHOOK_SECRET` and the events `payment.captured` and `payment.failed`.
The free ngrok address changes every time you restart it.

To check your email settings on their own: `python test_email.py`

## Admin page

Visit `/admin` and log in with `ADMIN_PASSWORD`.

- **Mark paid** is only for emergencies, such as a student's money being debited but the
  webhook never arriving. Check the payment in the Razorpay dashboard first, then paste the
  payment ID. It is saved as `MANUAL:<payment id>`.
- Missed emails can be resent from the page or with `python resend_emails.py`.

## Deploying on PythonAnywhere (free tier)

1. Upload the project and create a virtual environment: `mkvirtualenv --python=python3.12 merch`, then `pip install -r requirements.txt`.
2. Create a `.env` file on the server with your values (include `PRODUCTION=1`).
3. In the **Web** tab choose **Manual configuration**, set the virtualenv path, map `/static/` to your `static` folder, and use this WSGI file:
   ```python
   import sys
   path = '/home/YOUR_USERNAME/merch-shop'
   if path not in sys.path:
       sys.path.insert(0, path)

   from app import app as application
   ```
4. Press **Reload**, and change the Razorpay webhook URL to `https://YOUR_USERNAME.pythonanywhere.com/webhook`.

Notes for the free plan:

- Free accounts can only call allowlisted sites. Gmail's mail servers are allowed according
  to PythonAnywhere's documentation, but check that `api.razorpay.com` works from your account
  before building on it (`python3 -c "import requests; print(requests.get('https://api.razorpay.com').status_code)"`,
  where `403` means it is blocked).
- Server time is UTC, so order times in the admin page and Excel are about 5.5 hours behind India time.
- Press **Reload** after every change to the code or `.env`.
- Back up `orders.db` regularly.

## Going live with real money

- Complete Razorpay activation (KYC) and switch the dashboard to **Live Mode**.
- Live mode has its **own API keys and its own webhook**. Test ones do not carry over.
- Check that **Payment Capture** is set to automatic in the dashboard settings.
- Do a real Rs 1 payment before sharing the link, and clear test data from `orders.db` before real sales.
- Settlements reach your bank account in batches, usually a couple of working days after payment.

## Security notes

- Prices are computed on the server, never taken from the form
- Payment confirmation uses HMAC-SHA256 signature checks; the webhook verifies the raw request body
- The webhook rejects wrong signatures and mismatched amounts
- All database queries use parameters (no SQL injection)
- Admin forms use CSRF tokens, the login is rate-limited, and passwords are compared in constant time
- Student-entered text is escaped in the email and forced to plain text in Excel (no formula injection)
- Secrets live in `.env` and are never committed

## Known limitations

- Refunds made in the Razorpay dashboard are not reflected in the app. The order still shows `PAID`
- There is no automatic order deadline or per-size stock limit. Watch the supplier table in the admin page
- "One paid order per USN per item" is checked when the order is created, so someone could open two
  tabs and pay for two pending orders. Search the USN in the admin page to catch this
- Gmail allows roughly 500 emails a day
- SQLite is perfect for one small server, but not for several servers at once

## License

Choose a license before making the repository public (for example MIT) and add a `LICENSE` file.
