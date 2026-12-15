"""
Merch shop - STEP 1: order form + SQLite storage.
Every order is saved with payment_status = 'PENDING'.
Payment (Razorpay), webhook, Excel and email come in the next steps.
"""
import hashlib
import hmac
import os
import re
import secrets
import sqlite3
import time
from datetime import datetime, timedelta
from functools import wraps

import requests
from dotenv import load_dotenv
from flask import (Flask, abort, flash, g, jsonify, redirect, render_template, request,
                   send_file, session, url_for)

from notifications import export_orders_to_excel, send_confirmation_email

# Load .env from THIS folder (an absolute path, so it also works on a server)
load_dotenv(os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env"))

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "dev-only-secret")
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,   # JavaScript cannot read the login cookie
    SESSION_COOKIE_SAMESITE="Lax",  # browser won't send it on cross-site POSTs
    SESSION_COOKIE_SECURE=os.getenv("PRODUCTION") == "1",  # HTTPS-only once deployed
)
ADMIN_PASSWORD = os.getenv("ADMIN_PASSWORD", "")  # empty = admin page disabled

# Razorpay keys come from the .env file (never write them in the code!)
RAZORPAY_KEY_ID = os.getenv("RAZORPAY_KEY_ID", "")
RAZORPAY_KEY_SECRET = os.getenv("RAZORPAY_KEY_SECRET", "")
# A DIFFERENT secret, made up by you when you create the webhook in the Razorpay dashboard
RAZORPAY_WEBHOOK_SECRET = os.getenv("RAZORPAY_WEBHOOK_SECRET", "")

DATABASE = os.path.join(os.path.dirname(__file__), "orders.db")
XLSX_PATH = os.path.join(os.path.dirname(__file__), "orders.xlsx")

# ---------------------------------------------------------------------------
# PRODUCTS: the price lives HERE on the server, never in the form.
# (If we trusted the form, a student could change the price in their browser.)
# Prices are in rupees.
# ---------------------------------------------------------------------------
PRODUCTS = {
    "tshirt": {"name": "College T-shirt", "price": 399, "sizes": ["S", "M", "L", "XL", "XXL"]},
    "hoodie": {"name": "College Hoodie", "price": 799, "sizes": ["S", "M", "L", "XL", "XXL"]},
    "cap": {"name": "College Cap", "price": 199, "sizes": ["Free size"]},
}
MAX_QTY = 5


# ---------------------------------------------------------------------------
# DATABASE helpers
# ---------------------------------------------------------------------------
def get_db():
    """Open one database connection per request."""
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE)
        g.db.row_factory = sqlite3.Row  # lets us use row["name"]
    return g.db


@app.teardown_appcontext
def close_db(exception):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    """Create the orders table the first time the app runs."""
    db = sqlite3.connect(DATABASE)
    db.execute(
        """
        CREATE TABLE IF NOT EXISTS orders (
            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
            name                TEXT NOT NULL,
            usn                 TEXT NOT NULL,
            email               TEXT NOT NULL,
            phone               TEXT NOT NULL,
            branch_year         TEXT NOT NULL,
            item                TEXT NOT NULL,
            size                TEXT NOT NULL,
            qty                 INTEGER NOT NULL,
            amount              INTEGER NOT NULL,          -- total in rupees
            payment_status      TEXT NOT NULL DEFAULT 'PENDING',
            razorpay_order_id   TEXT,                      -- filled in step 2
            razorpay_payment_id TEXT,                      -- filled by webhook
            created_at          TEXT NOT NULL,
            email_sent          INTEGER NOT NULL DEFAULT 0 -- 0 = no, 1 = yes
        )
        """
    )
    db.commit()
    db.close()


# ---------------------------------------------------------------------------
# VALIDATION
# ---------------------------------------------------------------------------
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")
PHONE_RE = re.compile(r"^[6-9]\d{9}$")  # Indian mobile: 10 digits starting 6-9


def validate(form):
    """Return (clean_data, errors). Errors is a dict: field -> message."""
    errors = {}
    data = {
        "name": form.get("name", "").strip(),
        "usn": form.get("usn", "").strip().upper(),  # 1ab21cs045 -> 1AB21CS045
        "email": form.get("email", "").strip().lower(),
        "phone": re.sub(r"[\s\-+]", "", form.get("phone", "")).removeprefix("91")
        if len(re.sub(r"[\s\-+]", "", form.get("phone", ""))) == 12
        else re.sub(r"[\s\-+]", "", form.get("phone", "")),
        "branch_year": form.get("branch_year", "").strip(),
        "item": form.get("item", ""),
        "size": form.get("size", ""),
        "qty": form.get("qty", "1"),
    }

    if len(data["name"]) < 2:
        errors["name"] = "Enter your full name."
    if len(data["usn"]) < 5:
        errors["usn"] = "Enter your USN."
    if not EMAIL_RE.match(data["email"]):
        errors["email"] = "Enter a valid email address."
    if not PHONE_RE.match(data["phone"]):
        errors["phone"] = "Enter a 10-digit mobile number."
    if not data["branch_year"]:
        errors["branch_year"] = "Enter your branch and year, e.g. CSE 3rd year."

    if data["item"] not in PRODUCTS:
        errors["item"] = "Choose an item."
    else:
        if data["size"] not in PRODUCTS[data["item"]]["sizes"]:
            errors["size"] = "Choose a size."

    try:
        data["qty"] = int(data["qty"])
        if not 1 <= data["qty"] <= MAX_QTY:
            raise ValueError
    except ValueError:
        errors["qty"] = f"Quantity must be between 1 and {MAX_QTY}."

    return data, errors


# ---------------------------------------------------------------------------
# ROUTES
# ---------------------------------------------------------------------------
@app.route("/", methods=["GET", "POST"])
def order_form():
    if request.method == "GET":
        return render_template("order.html", products=PRODUCTS, form={}, errors={})

    data, errors = validate(request.form)

    # Rule: one PAID order per USN per item.
    if not errors:
        existing = get_db().execute(
            "SELECT id FROM orders WHERE usn = ? AND item = ? AND payment_status = 'PAID'",
            (data["usn"], data["item"]),
        ).fetchone()
        if existing:
            errors["usn"] = "This USN has already paid for this item."

    if errors:
        return render_template("order.html", products=PRODUCTS, form=request.form, errors=errors), 400

    # Price is calculated on the SERVER.
    amount = PRODUCTS[data["item"]]["price"] * data["qty"]

    db = get_db()
    cur = db.execute(
        """
        INSERT INTO orders (name, usn, email, phone, branch_year, item, size, qty,
                            amount, payment_status, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'PENDING', ?)
        """,
        (
            data["name"], data["usn"], data["email"], data["phone"], data["branch_year"],
            data["item"], data["size"], data["qty"], amount,
            datetime.now().isoformat(timespec="seconds"),
        ),
    )
    db.commit()
    return redirect(url_for("order_summary", order_id=cur.lastrowid))


@app.route("/order/<int:order_id>")
def order_summary(order_id):
    order = get_db().execute("SELECT * FROM orders WHERE id = ?", (order_id,)).fetchone()
    if order is None:
        return "Order not found", 404
    return render_template("summary.html", order=order, product=PRODUCTS[order["item"]])


# ---------------------------------------------------------------------------
# PAYMENT (Razorpay)
# Flow: browser asks /pay/<id> -> we create a Razorpay order -> popup opens ->
# student pays -> browser sends proof to /verify -> we check the signature.
# ---------------------------------------------------------------------------
@app.route("/pay/<int:order_id>", methods=["POST"])
def create_payment(order_id):
    """Create a Razorpay order for one of OUR orders."""
    if not RAZORPAY_KEY_ID or not RAZORPAY_KEY_SECRET:
        return jsonify(error="Razorpay keys are missing in the .env file."), 500

    db = get_db()
    order = db.execute("SELECT * FROM orders WHERE id = ?", (order_id,)).fetchone()
    if order is None:
        return jsonify(error="Order not found."), 404
    if order["payment_status"] != "PENDING":
        return jsonify(error="This order is already " + order["payment_status"] + "."), 400

    # Razorpay wants the amount in PAISE: Rs 499 -> 49900
    resp = requests.post(
        "https://api.razorpay.com/v1/orders",
        auth=(RAZORPAY_KEY_ID, RAZORPAY_KEY_SECRET),
        json={
            "amount": order["amount"] * 100,
            "currency": "INR",
            "receipt": f"order_{order_id}",
            "notes": {"our_order_id": str(order_id), "usn": order["usn"]},
        },
        timeout=15,
    )
    if resp.status_code != 200:
        print("Razorpay error:", resp.status_code, resp.text)  # read this in your terminal
        return jsonify(error="Could not start payment. Check the terminal for details."), 502

    rp_order_id = resp.json()["id"]
    db.execute("UPDATE orders SET razorpay_order_id = ? WHERE id = ?", (rp_order_id, order_id))
    db.commit()

    return jsonify(
        key_id=RAZORPAY_KEY_ID,
        razorpay_order_id=rp_order_id,
        amount=order["amount"] * 100,
        name=order["name"],
        email=order["email"],
        phone=order["phone"],
    )


def mark_paid(order_id, razorpay_payment_id):
    """Change PENDING (or EXPIRED) -> PAID. Used by BOTH /verify (browser) and /webhook (Razorpay).
    Returns True only the FIRST time the order becomes PAID, so whoever gets
    there second does nothing. Step 4 will send the email only when this is True."""
    db = get_db()
    cur = db.execute(
        "UPDATE orders SET payment_status = 'PAID', razorpay_payment_id = ? "
        "WHERE id = ? AND payment_status IN ('PENDING', 'EXPIRED')",
        (razorpay_payment_id, order_id),
    )
    db.commit()
    return cur.rowcount == 1


def after_payment(order_id):
    """Runs once, right after an order becomes PAID: send the email, update Excel.
    It NEVER raises an error: the payment is already safe in the database, and
    a failed email must not break anything. Failures are printed, and email_sent
    stays 0 so resend_emails.py can retry later."""
    db = sqlite3.connect(DATABASE)  # own connection (not tied to a web request)
    db.row_factory = sqlite3.Row
    try:
        order = db.execute("SELECT * FROM orders WHERE id = ?", (order_id,)).fetchone()
        if order is not None and not order["email_sent"]:
            try:
                send_confirmation_email(order, PRODUCTS[order["item"]]["name"])
                db.execute("UPDATE orders SET email_sent = 1 WHERE id = ?", (order_id,))
                db.commit()
                print(f"[email] sent for order {order_id}")
            except Exception as e:
                print(f"[email] FAILED for order {order_id}: {e!r}")
        try:
            names = {k: v["name"] for k, v in PRODUCTS.items()}
            export_orders_to_excel(DATABASE, XLSX_PATH, names)
            print("[excel] orders.xlsx updated")
        except Exception as e:
            print(f"[excel] FAILED (is orders.xlsx open in Excel? close it): {e!r}")
    finally:
        db.close()


def signature_is_valid(razorpay_order_id, razorpay_payment_id, signature):
    """Razorpay signs 'order_id|payment_id' with our secret key (HMAC-SHA256).
    Only someone who knows the secret can produce a matching signature,
    so a fake 'payment done' message from a browser will fail this check."""
    message = f"{razorpay_order_id}|{razorpay_payment_id}".encode()
    expected = hmac.new(RAZORPAY_KEY_SECRET.encode(), message, hashlib.sha256).hexdigest()
    return hmac.compare_digest(expected, signature or "")


@app.route("/verify", methods=["POST"])
def verify_payment():
    data = request.get_json(silent=True) or {}
    rp_order_id = data.get("razorpay_order_id", "")
    rp_payment_id = data.get("razorpay_payment_id", "")
    signature = data.get("razorpay_signature", "")

    if not signature_is_valid(rp_order_id, rp_payment_id, signature):
        return jsonify(error="Payment could not be verified."), 400

    db = get_db()
    order = db.execute("SELECT * FROM orders WHERE razorpay_order_id = ?", (rp_order_id,)).fetchone()
    if order is None:
        return jsonify(error="Order not found."), 404

    newly_paid = mark_paid(order["id"], rp_payment_id)
    print(f"[verify] order {order['id']} newly_paid={newly_paid}")
    if newly_paid:
        after_payment(order["id"])
    return jsonify(ok=True, redirect=url_for("order_summary", order_id=order["id"]))


@app.route("/webhook", methods=["POST"])
def razorpay_webhook():
    """Razorpay's SERVER calls this URL after a payment event.
    It works even if the student closed their browser."""
    if not RAZORPAY_WEBHOOK_SECRET:
        print("[webhook] RAZORPAY_WEBHOOK_SECRET missing in .env")
        return "server not configured", 500

    # IMPORTANT: sign the RAW bytes exactly as received, not re-formatted JSON.
    raw_body = request.get_data()
    received_sig = request.headers.get("X-Razorpay-Signature", "")
    expected_sig = hmac.new(RAZORPAY_WEBHOOK_SECRET.encode(), raw_body, hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected_sig, received_sig):
        print("[webhook] REJECTED: bad signature")
        return "invalid signature", 400

    event = request.get_json(force=True, silent=True) or {}
    event_name = event.get("event", "")
    print("[webhook] received:", event_name)

    if event_name == "payment.captured":
        payment = event["payload"]["payment"]["entity"]
        rp_order_id = payment.get("order_id")
        rp_payment_id = payment.get("id")

        order = get_db().execute(
            "SELECT * FROM orders WHERE razorpay_order_id = ?", (rp_order_id,)
        ).fetchone()
        if order is None:
            print("[webhook] no matching order for", rp_order_id)
        elif payment.get("amount") != order["amount"] * 100:
            print("[webhook] AMOUNT MISMATCH, not marking paid:", payment.get("amount"))
        else:
            newly_paid = mark_paid(order["id"], rp_payment_id)
            print(f"[webhook] order {order['id']} newly_paid={newly_paid}")
            if newly_paid:
                after_payment(order["id"])

    elif event_name == "payment.failed":
        # Order stays PENDING so the student can retry. We just log it.
        print("[webhook] a payment failed")

    # Always answer 200 for a valid message, even for events we ignore.
    # If we answered with an error, Razorpay would keep retrying.
    return "ok", 200


# ---------------------------------------------------------------------------
# ADMIN AREA (password protected)
# ---------------------------------------------------------------------------
def csrf_token():
    """A random value tied to the logged-in browser. Every admin form includes it,
    so another website can't trick your browser into clicking 'Mark paid'."""
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(16)
    return session["csrf"]


app.jinja_env.globals["csrf_token"] = csrf_token


def check_csrf():
    if not hmac.compare_digest(request.form.get("csrf", ""), session.get("csrf", "")):
        abort(400, "Bad form token. Go back, refresh the page and try again.")


def admin_required(view):
    @wraps(view)
    def wrapper(*args, **kwargs):
        if not ADMIN_PASSWORD:
            return "Admin is disabled. Set ADMIN_PASSWORD in .env.", 503
        if not session.get("is_admin"):
            return redirect(url_for("admin_login"))
        return view(*args, **kwargs)
    return wrapper


FAILED_LOGINS = {}  # ip -> list of timestamps (simple brute-force protection)


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    if not ADMIN_PASSWORD:
        return "Admin is disabled. Set ADMIN_PASSWORD in .env.", 503
    error = ""
    if request.method == "POST":
        check_csrf()
        ip = request.remote_addr or "unknown"
        recent = [t for t in FAILED_LOGINS.get(ip, []) if time.time() - t < 600]
        FAILED_LOGINS[ip] = recent
        if len(recent) >= 5:
            error = "Too many wrong attempts. Wait 10 minutes."
        elif hmac.compare_digest(request.form.get("password", ""), ADMIN_PASSWORD):
            session.clear()
            session["is_admin"] = True
            return redirect(url_for("admin_dashboard"))
        else:
            FAILED_LOGINS[ip].append(time.time())
            error = "Wrong password."
    return render_template("login.html", error=error)


@app.route("/admin/logout", methods=["POST"])
def admin_logout():
    check_csrf()
    session.clear()
    return redirect(url_for("admin_login"))


def expire_old_pending(hours=24):
    """Orders still PENDING after 24 hours were abandoned: mark them EXPIRED."""
    cutoff = (datetime.now() - timedelta(hours=hours)).isoformat(timespec="seconds")
    db = get_db()
    db.execute(
        "UPDATE orders SET payment_status = 'EXPIRED' "
        "WHERE payment_status = 'PENDING' AND created_at < ?", (cutoff,))
    db.commit()


@app.route("/admin")
@admin_required
def admin_dashboard():
    expire_old_pending()
    db = get_db()

    q = request.args.get("q", "").strip()
    status = request.args.get("status", "").strip().upper()
    sql, params = "SELECT * FROM orders WHERE 1=1", []
    if q:
        sql += " AND (name LIKE ? OR usn LIKE ? OR email LIKE ? OR phone LIKE ? OR CAST(id AS TEXT) = ?)"
        like = f"%{q}%"
        params += [like, like, like, like, q.lstrip("#")]
    if status in ("PAID", "PENDING", "EXPIRED", "FAILED"):
        sql += " AND payment_status = ?"
        params.append(status)
    orders = db.execute(sql + " ORDER BY id DESC", params).fetchall()

    counts = {r["payment_status"]: r["n"] for r in db.execute(
        "SELECT payment_status, COUNT(*) AS n FROM orders GROUP BY payment_status")}
    revenue = db.execute(
        "SELECT COALESCE(SUM(amount), 0) AS total FROM orders WHERE payment_status = 'PAID'"
    ).fetchone()["total"]
    # How many of each item+size to order from the supplier (PAID orders only)
    to_order = db.execute(
        "SELECT item, size, SUM(qty) AS qty FROM orders WHERE payment_status = 'PAID' "
        "GROUP BY item, size ORDER BY item, size").fetchall()

    return render_template("admin.html", orders=orders, products=PRODUCTS, q=q, status=status,
                           counts=counts, revenue=revenue, to_order=to_order)


@app.route("/admin/download")
@admin_required
def admin_download():
    try:
        export_orders_to_excel(DATABASE, XLSX_PATH, {k: v["name"] for k, v in PRODUCTS.items()})
    except Exception as e:
        flash(f"Could not build the Excel file (is orders.xlsx open in Excel?): {e}")
        return redirect(url_for("admin_dashboard"))
    return send_file(XLSX_PATH, as_attachment=True, download_name="merch-orders.xlsx")


@app.route("/admin/order/<int:order_id>/mark-paid", methods=["POST"])
@admin_required
def admin_mark_paid(order_id):
    """For the rare case: student's money was debited but our server never heard.
    Verify in the Razorpay dashboard FIRST, then paste the payment ID here."""
    check_csrf()
    ref = request.form.get("payment_ref", "").strip()
    if len(ref) < 6:
        flash("Enter the Razorpay payment ID (like pay_AbC123...) from the Razorpay dashboard.")
        return redirect(url_for("admin_dashboard"))
    if mark_paid(order_id, "MANUAL:" + ref):
        flash(f"Order #{order_id} marked PAID manually.")
        after_payment(order_id)
    else:
        flash(f"Order #{order_id} was not changed (it may already be PAID).")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/order/<int:order_id>/resend", methods=["POST"])
@admin_required
def admin_resend(order_id):
    check_csrf()
    db = get_db()
    order = db.execute("SELECT payment_status FROM orders WHERE id = ?", (order_id,)).fetchone()
    if order is None or order["payment_status"] != "PAID":
        flash("Only PAID orders can get a confirmation email.")
        return redirect(url_for("admin_dashboard"))
    db.execute("UPDATE orders SET email_sent = 0 WHERE id = ?", (order_id,))
    db.commit()
    after_payment(order_id)
    sent = db.execute("SELECT email_sent FROM orders WHERE id = ?", (order_id,)).fetchone()["email_sent"]
    flash(f"Email for order #{order_id} " + ("sent." if sent else "FAILED. See the terminal for the reason."))
    return redirect(url_for("admin_dashboard"))


init_db()  # make sure the table exists

if __name__ == "__main__":
    app.run(debug=True)  # debug=True: auto-reload + readable errors. Turn OFF when deployed.
