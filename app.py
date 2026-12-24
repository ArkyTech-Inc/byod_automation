import base64, hashlib, hmac, io, os, secrets
from datetime import date, datetime, timedelta, timezone
from functools import wraps
from zoneinfo import ZoneInfo

import holidays, qrcode, requests
from dotenv import load_dotenv
from flask import Flask, Response, abort, request, send_file
from markupsafe import escape
from openpyxl import Workbook
from supabase import create_client

load_dotenv()
env = os.environ.get
BASE = env("BASE_URL", "http://localhost:5000").rstrip("/")
LAGOS = ZoneInfo("Africa/Lagos")
FIELDS = {"Full Name": "name", "Email Address": "email", "Phone Number": "phone",
          "Department": "department", "Device Type": "device_type",
          "Device Make/Model": "device_model", "Operating System": "os",
          "MAC Address": "mac_address", "Serial Number": "serial_number",
          "Supervisor Name": "supervisor_name", "Supervisor Email": "supervisor_email"}
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 64 * 1024
_db = None

def table(name="byod_requests"):
    global _db
    _db = _db or create_client(env("SUPABASE_URL"), env("SUPABASE_KEY"))
    return _db.table(name)

def now(): return datetime.now(timezone.utc)
def digest(t): return hashlib.sha256(t.encode()).hexdigest()
def find(col, val):
    rows = table().select("*").eq(col, val).limit(1).execute().data
    return rows[0] if rows else None
def update(row_id, **data):
    table().update(data).eq("id", row_id).execute()

def send(to, subject, html, attachment=None):
    body = {"sender": {"email": env("SENDER_EMAIL"), "name": "NITDA BYOD"},
            "to": [{"email": to}], "subject": subject, "htmlContent": html}
    if attachment:
        body["attachment"] = [{"name": "byod-pass.png", "content": base64.b64encode(attachment).decode()}]
    requests.post("https://api.brevo.com/v3/smtp/email", json=body, timeout=20,
                  headers={"api-key": env("BREVO_API_KEY", "")}).raise_for_status()

def window(): return env("INSPECTION_WINDOW") or "between 11:00 AM and 2:00 PM"

def inspection_date(start, lead=2, cutoff=16):
    local = start.astimezone(LAGOS)
    day = local.date()
    closed = set(filter(None, env("EXTRA_HOLIDAYS", "").split(",")))
    ng = holidays.Nigeria(years=[day.year, day.year + 1])
    def working(d): return d.weekday() < 5 and d not in ng and d.isoformat() not in closed
    def following(d):
        d += timedelta(days=1)
        while not working(d): d += timedelta(days=1)
        return d
    if local.hour >= cutoff or not working(day):
        day = following(day)   # this is day 0
    for _ in range(lead): day = following(day)
    return day

def details(r):
    keys = ["request_id", *FIELDS.values()]
    return "<ul>" + "".join(f"<li>{k.replace('_', ' ').title()}: {escape(r.get(k) or '')}</li>" for k in keys) + "</ul>"

def qr_png(url):
    out = io.BytesIO()
    qrcode.make(url).save(out, format="PNG")
    return out.getvalue()

def notify(r):
    """Send whatever the current status calls for. Safe to repeat; old links stop working."""
    status, rid = r["status"], r["request_id"]
    token = secrets.token_urlsafe(32)
    if status == "pending":
        update(r["id"], token_hash=digest(token), token_expires=(now() + timedelta(days=7)).isoformat())
        send(r["supervisor_email"], f"BYOD approval needed: {rid}",
             details(r) + f'<p><a href="{BASE}/decide/{token}">Review request</a> (valid 7 days)</p>')
        send(r["email"], f"BYOD request received: {rid}", "<p>Awaiting your supervisor's approval.</p>")
    elif status == "approved":
        update(r["id"], token_hash=digest(token), token_expires=(now() + timedelta(days=30)).isoformat())
        send(r["email"], f"BYOD approved - inspection {r['inspection_date']}: {rid}",
             f"<p>Your request has been approved.</p><p>Bring your device to the IT Center on "
             f"<b>{date.fromisoformat(r['inspection_date']):%A, %d %B %Y}</b>, <b>{escape(window())}</b>.</p>"
             f"<p>Request ID: {rid}</p>")
    elif status == "compliant":
        update(r["id"], token_hash=digest(token), token_expires=None)
        send(r["email"], f"Your BYOD gate pass: {rid}", "<p>Your pass is attached.</p>",
             qr_png(f"{BASE}/verify/{token}"))
    else:
        send(r["email"], f"BYOD request {status}: {rid}",
             f"<p>Status: {escape(status)}.</p><p>{escape(r.get('remarks') or '')}</p>")
    update(r["id"], notified=True, email_error=None)

def try_notify(row_id):
    try:
        notify(find("id", row_id))
        return True
    except Exception as e:
        app.logger.exception("email failed")
        update(row_id, notified=False, email_error=str(e)[:300])
        return False

def page(body, code=200):
    return (f'<!doctype html><meta name="viewport" content="width=device-width,initial-scale=1">'
            f'<body style="font-family:sans-serif;max-width:34rem;margin:2rem auto;padding:0 1rem">{body}', code,
            {"Referrer-Policy": "no-referrer", "Cache-Control": "no-store"})

@app.get("/")
def health():
    table().select("id").limit(1).execute()
    return "ok"

@app.post("/webhook/registration")
def register():
    secret = env("WEBHOOK_SECRET")
    if not secret or not hmac.compare_digest(request.headers.get("X-Webhook-Secret", "").encode(), secret.encode()):
        abort(401)
    data = request.get_json(silent=True) or {}
    key, form = data.get("submission_key"), data.get("fields") or {}
    row = {col: str(form.get(label, "")).strip()[:200] for label, col in FIELDS.items()}
    for col in ("email", "supervisor_email"): row[col] = row[col].lower()
    missing = [c for c, v in row.items() if not v and c not in ("phone", "os")]
    if not key or missing:
        return {"error": "missing fields", "fields": missing}, 400
    old = find("submission_key", key)
    if old:
        if not old["notified"]: try_notify(old["id"])
        return {"request_id": old["request_id"], "duplicate": True}
    domain = env("ALLOWED_EMAIL_DOMAIN")
    approved = table("byod_supervisors").select("email").eq("email", row["supervisor_email"]).execute().data
    reason = None
    if domain and not row["email"].endswith("@" + domain): reason = "Use your official email address."
    elif not approved or row["email"] == row["supervisor_email"]: reason = "Supervisor email is not an authorised approver."
    row.update(submission_key=key, status="rejected" if reason else "pending", remarks=reason)
    new = table().insert(row).execute().data[0]
    sent = try_notify(new["id"])
    return {"request_id": new["request_id"], "status": new["status"], "emailed": sent}

def by_token(token, status):
    r = find("token_hash", digest(token))
    expired = r and r["token_expires"] and datetime.fromisoformat(r["token_expires"]) < now()
    return None if not r or expired or r["status"] != status else r

def decision(token, current, choices, title):
    r = by_token(token, current)
    if not r: return page("<h2>This link is invalid, expired or already used.</h2>", 410)
    if request.method == "GET":
        buttons = "".join(f'<button name="choice" value="{v}" style="padding:.7rem 1rem;margin-right:.5rem">{l}</button>' for v, l in choices.items())
        return page(f'<h2>{title}</h2>{details(r)}<form method="post"><textarea name="remarks" placeholder="Remarks" rows="3" style="width:100%"></textarea><p>{buttons}</p></form>')
    choice = request.form.get("choice")
    if choice not in choices: abort(400)
    data = {"status": choice, "remarks": request.form.get("remarks", "")[:500], "token_hash": None}
    if choice == "approved":
        data.update(decided_at=now().isoformat(), inspection_date=inspection_date(now()).isoformat())
    elif choice == "declined": data["decided_at"] = now().isoformat()
    else: data["inspected_at"] = now().isoformat()
    # conditional update: only one click can win
    done = table().update(data).eq("id", r["id"]).eq("token_hash", digest(token)).execute().data
    if not done: return page("<h2>Already processed.</h2>", 409)
    sent = try_notify(r["id"])
    return page("<h2>Saved.</h2>" + ("" if sent else "<p>The email failed. Ask the administrator to resend it.</p>"))

@app.route("/decide/<token>", methods=["GET", "POST"])
def decide(token):
    return decision(token, "pending", {"approved": "Approve", "declined": "Decline"}, "Supervisor approval")

@app.route("/inspect/<token>", methods=["GET", "POST"])
def inspect(token):
    return decision(token, "approved", {"compliant": "Compliant", "non_compliant": "Not compliant"}, "IT inspection")

@app.get("/verify/<token>")
def verify(token):
    r = by_token(token, "compliant")
    if not r: return page('<h1 style="color:#b00">NOT VALID</h1>', 404)
    info = " / ".join(str(escape(r[k])) for k in ("name", "device_model", "serial_number"))
    return page(f'<h1 style="color:#070">VALID PASS</h1><p>{info}</p><p>{escape(r["request_id"])}</p>')

def admin(view):
    @wraps(view)
    def wrapped(*a, **k):
        auth, pw = request.authorization, env("ADMIN_PASSWORD")
        if not pw or not auth or not hmac.compare_digest((auth.password or "").encode(), pw.encode()):
            return Response("Login required", 401, {"WWW-Authenticate": 'Basic realm="BYOD"'})
        return view(*a, **k)
    return wrapped

def csrf(): return hmac.new(env("ADMIN_PASSWORD", "").encode(), b"csrf", hashlib.sha256).hexdigest()

def awaiting():
    return table().select("*").eq("status", "approved").order("inspection_date").execute().data

@app.get("/admin")
@admin
def dashboard():
    today = datetime.now(LAGOS).date().isoformat()
    cell = lambda v: f'<td style="border-bottom:1px solid #ddd;padding:.4rem">{v}</td>'
    rows = "".join("<tr>" + cell(("<b>OVERDUE</b> " if r["inspection_date"] < today else "") + r["inspection_date"])
        + "".join(cell(escape(r[k])) for k in ("request_id", "name", "department", "device_model", "serial_number"))
        + cell(f'<a href="/admin/inspect/{r["request_id"]}">Inspect</a>') + "</tr>" for r in awaiting())
    return page(f'<h2>Awaiting inspection</h2><p>Time: {escape(window())}. Use Ctrl+F to find a name.</p>'
                f'<p><a href="/admin/export">Download Excel report</a></p><div style="overflow-x:auto">'
                f'<table style="border-collapse:collapse">{rows or "<tr><td>Nothing waiting.</td></tr>"}</table></div>')

@app.route("/admin/inspect/<request_id>", methods=["GET", "POST"])
@admin
def admin_inspect(request_id):
    r = find("request_id", request_id)
    if not r or r["status"] != "approved": return page('<h2>Not awaiting inspection.</h2><a href="/admin">Back</a>', 409)
    if request.method == "GET":
        return page(f'<h2>IT inspection</h2>{details(r)}<form method="post"><input type="hidden" name="csrf" value="{csrf()}">'
                    '<textarea name="remarks" placeholder="Remarks" rows="3" style="width:100%"></textarea><p>'
                    '<button name="choice" value="compliant">Compliant</button> '
                    '<button name="choice" value="non_compliant">Not compliant</button></p></form>')
    choice = request.form.get("choice")
    if choice not in ("compliant", "non_compliant") or not hmac.compare_digest(request.form.get("csrf", ""), csrf()): abort(400)
    done = table().update({"status": choice, "remarks": request.form.get("remarks", "")[:500], "token_hash": None,
                           "inspected_at": now().isoformat()}).eq("id", r["id"]).eq("status", "approved").execute().data
    if not done: return page("<h2>Already processed.</h2>", 409)
    sent = try_notify(r["id"])
    return page(("<h2>Saved.</h2>" if sent else "<h2>Saved, but the email failed.</h2>") + '<a href="/admin">Back to list</a>')

@app.post("/webhook/digest")
def digest_email():
    secret = env("WEBHOOK_SECRET")
    if not secret or not hmac.compare_digest(request.headers.get("X-Webhook-Secret", "").encode(), secret.encode()):
        abort(401)
    today = datetime.now(LAGOS).date()
    due = sum(r["inspection_date"] <= today.isoformat() for r in awaiting())
    if due and today.weekday() < 5:
        send(env("IT_EMAIL"), f"BYOD inspections due: {due}",
             f'<p>{due} device(s) due today or overdue.</p><p><a href="{BASE}/admin">Open the inspection list</a></p>')
    return {"due": due}

@app.get("/admin/export")
@admin
def export():
    cols = ["request_id", *FIELDS.values(), "status", "remarks", "created_at", "decided_at",
            "inspection_date", "inspected_at", "email_error"]
    wb = Workbook(); ws = wb.active; ws.append(cols)
    start = 0
    while True:   # Supabase returns at most 1000 rows per request
        rows = table().select("*").order("id").range(start, start + 999).execute().data
        for r in rows:
            vals = [str(r.get(c) or "") for c in cols]
            ws.append(["'" + v if v.startswith(("=", "+", "-", "@")) else v for v in vals])
        if len(rows) < 1000: break
        start += 1000
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out, as_attachment=True, download_name=f"byod-{date.today()}.xlsx")

@app.get("/admin/resend/<request_id>")
@admin
def resend(request_id):
    r = find("request_id", request_id)
    if not r: abort(404)
    return page("Sent." if try_notify(r["id"]) else "Email failed. Check the logs.")
