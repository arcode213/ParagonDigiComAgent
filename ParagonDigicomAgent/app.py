"""
ParagonDigicom Email Sending Agent — Flask web app.

Lets you organise recipients into GROUPS, import them by dragging & dropping an
Excel file (columns: Name, Service, Email, Contact), compose a proposal, and
send it to a whole group (or everyone) one-by-one from your OUTLOOK account over
SMTP with paced, spam-safe delivery, live progress, and crash-safe state in
SQLite.

Run:   python app.py     then open http://127.0.0.1:5000
"""
import os
import re
import sys
import ssl
import json
import time
import secrets
import sqlite3
import smtplib
import threading
import urllib.request
import urllib.error
from datetime import timedelta
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.utils import formataddr, formatdate, make_msgid

from flask import Flask, request, jsonify, render_template, session, redirect, url_for
from werkzeug.security import generate_password_hash, check_password_hash

try:
    from dotenv import load_dotenv
except ImportError:  # dotenv optional; in production the vars come from the host
    def load_dotenv(*a, **k):
        return False

import proposals

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# DB_PATH is overridable so it can live on a persistent disk in production.
DB_PATH = os.environ.get("DB_PATH", os.path.join(BASE_DIR, "outreach.db"))

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]+$")

# Load secrets / locked config from .env (local) or process env (production).
load_dotenv(os.path.join(BASE_DIR, ".env"))

# These settings come from the environment and are LOCKED in the web UI when set —
# the server always uses these values, ignoring any DB or browser changes.
ENV_SETTINGS = {k: v for k, v in {
    "smtp_host":   os.environ.get("SMTP_HOST", ""),
    "smtp_port":   os.environ.get("SMTP_PORT", ""),
    "smtp_user":   os.environ.get("SMTP_USER", ""),
    "smtp_pass":   os.environ.get("SMTP_PASS", ""),
    # Resend HTTPS transport (bypasses blocked SMTP ports on Railway/Vercel/etc).
    # When set, the app sends over https://api.resend.com instead of SMTP.
    "resend_api_key": os.environ.get("RESEND_API_KEY", ""),
    "from_email":  os.environ.get("FROM_EMAIL", ""),
    "reply_to":    os.environ.get("REPLY_TO", ""),
    "sender_name": os.environ.get("SENDER_NAME", ""),
    "title":       os.environ.get("SENDER_TITLE", ""),
    "company":     os.environ.get("COMPANY", ""),
}.items() if v != ""}

# Only the email ACCOUNT / transport config stays locked to the environment —
# credentials and deliverability settings must never be editable from the browser.
# Everything else the environment provides (sender identity, reply-to) is treated
# as a starting value that CAN be edited and saved from the web UI.
ACCOUNT_KEYS = {"smtp_host", "smtp_port", "smtp_user", "smtp_pass",
                "resend_api_key", "from_email"}
LOCKED_KEYS = {k for k in ENV_SETTINGS if k in ACCOUNT_KEYS}

DEFAULT_SETTINGS = {
    # Outlook / Office 365 SMTP defaults. Personal outlook.com and many M365
    # tenants accept SMTP AUTH on smtp.office365.com:587 with an app password.
    "smtp_host":   "smtp.office365.com",
    "smtp_port":   "587",
    "smtp_user":   "",          # your Outlook email address
    "smtp_pass":   "",          # your Outlook app password
    "resend_api_key": "",       # if set, send via Resend HTTPS API instead of SMTP
    "from_email":  "",          # SMTP: defaults to smtp_user. Resend: MUST be a verified-domain address.
    "reply_to":    "",
    "sender_name": "",
    "title":       "",
    "company":     "ParagonDigicom",
    "greeting_fallback": "Sir/Madam",
    # Custom proposal composed at run time from the UI.
    "custom_subject": "",
    "custom_body": "",
    # Campaign targeting: "" = all recipients, or a group id as a string.
    "target_group": "",
    "draft_id": proposals.DEFAULT_DRAFT,
    "gap_seconds": "20",        # pause between sends (slow & safe)
    "daily_cap": "300",         # max sends per calendar day
    # Brand overrides for the HTML email shell (all optional).
    "brand_name": "",
    "brand_tagline": "",
    "brand_website": "",
    "brand_email": "",
    "brand_phone": "",
}

# Values applied to the SMTP defaults from the environment (so .env can override
# host/port too, not just the locked identity fields).
for _k in ("smtp_host", "smtp_port"):
    _v = os.environ.get(_k.upper())
    if _v:
        DEFAULT_SETTINGS[_k] = _v

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 16 * 1024 * 1024  # 16 MB upload cap

# ---------------------------------------------------------------------------
# Authentication / session security
# ---------------------------------------------------------------------------
_secret = os.environ.get("SECRET_KEY")
if not _secret:
    _secret = secrets.token_hex(32)
    print("WARNING: SECRET_KEY not set — using a temporary key (sessions reset on "
          "restart). Set SECRET_KEY in the environment for production.")
app.secret_key = _secret

# Fixed admin credentials.
#   username: admin
#   password: Paragon@2026
# The password is NEVER stored in plaintext — only this irreversible scrypt hash
# (salted, work-factored) is kept, and the plaintext is verified against it at
# login. To change the login, either:
#   * set ADMIN_USERNAME / ADMIN_PASSWORD (or ADMIN_PASSWORD_HASH) in .env, or
#   * replace the hash below (generate one with:
#       python -c "from werkzeug.security import generate_password_hash as g; print(g('NEW_PASS'))")
ADMIN_USERNAME = os.environ.get("ADMIN_USERNAME", "admin")
_DEFAULT_ADMIN_HASH = (
    "scrypt:32768:8:1$lk46aUdBu78gxXpm$96c8f9ea2a6e031b40d986213839a09a26bf440db0f9"
    "1de7b3c6366918d19ed3ba0b0ee66a18802b1194b06aadba1f9dada6535c2f7f1f996c8d0bc23f604f81"
)
_HASH_PREFIXES = ("pbkdf2:", "scrypt:", "argon2")
_pw_hash = (os.environ.get("ADMIN_PASSWORD_HASH") or "").strip()
_pw_plain = (os.environ.get("ADMIN_PASSWORD") or "").strip()
if _pw_hash and not _pw_hash.startswith(_HASH_PREFIXES):
    # A value was placed in ADMIN_PASSWORD_HASH that isn't actually a hash (a very
    # common .env mistake). Treat it as a plaintext password and hash it, so login
    # still works — the plaintext is never stored, only the derived hash is kept.
    print("NOTE: ADMIN_PASSWORD_HASH is not a real hash; treating its value as a "
          "plaintext password. Tip: use ADMIN_PASSWORD for plaintext instead.")
    _pw_hash = generate_password_hash(_pw_hash)
elif not _pw_hash:
    _pw_hash = generate_password_hash(_pw_plain) if _pw_plain else _DEFAULT_ADMIN_HASH
ADMIN_PASSWORD_HASH = _pw_hash

_is_prod = bool(os.environ.get("RENDER") or os.environ.get("SECURE_COOKIES"))
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=_is_prod,
    PERMANENT_SESSION_LIFETIME=timedelta(hours=12),
)

_login_fails = {}
LOGIN_MAX_FAILS = 5
LOGIN_LOCK_SECONDS = 300

PUBLIC_ENDPOINTS = {"login", "logout", "healthz", "static"}


@app.before_request
def _require_login():
    if request.endpoint in PUBLIC_ENDPOINTS:
        return
    if not session.get("user"):
        if request.path.startswith("/api/"):
            return jsonify({"ok": False, "error": "Authentication required."}), 401
        return redirect(url_for("login", next=request.path))


# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------
def db():
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db():
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY, value TEXT
            );
            CREATE TABLE IF NOT EXISTS groups (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT UNIQUE NOT NULL,
                description TEXT DEFAULT '',
                created_at TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS recipients (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT DEFAULT '',
                service TEXT DEFAULT '',
                email TEXT UNIQUE,
                contact TEXT DEFAULT '',
                group_id INTEGER REFERENCES groups(id) ON DELETE SET NULL,
                included INTEGER DEFAULT 1,
                status TEXT DEFAULT 'pending',      -- pending|sent|failed|skipped
                error TEXT DEFAULT '',
                draft_used TEXT DEFAULT '',
                sent_at TEXT DEFAULT ''
            );
            CREATE TABLE IF NOT EXISTS log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                ts TEXT, level TEXT, message TEXT
            );
            -- Permanent send history. recipients.status is per-campaign and gets
            -- reset between campaigns, so the daily cap counts from here instead.
            CREATE TABLE IF NOT EXISTS sends (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                recipient_id INTEGER,
                email TEXT DEFAULT '',
                sent_at TEXT DEFAULT ''
            );
            CREATE INDEX IF NOT EXISTS idx_sends_sent_at ON sends(sent_at);
            """
        )
        for k, v in DEFAULT_SETTINGS.items():
            conn.execute("INSERT OR IGNORE INTO settings(key,value) VALUES(?,?)", (k, v))
        # One-time backfill: seed the send history from already-sent recipients so
        # the daily cap stays accurate on databases created before this table.
        if not conn.execute("SELECT 1 FROM sends LIMIT 1").fetchone():
            conn.execute(
                "INSERT INTO sends (recipient_id, email, sent_at) "
                "SELECT id, email, sent_at FROM recipients "
                "WHERE status='sent' AND sent_at<>''"
            )
        conn.commit()


def get_settings():
    with db() as conn:
        rows = conn.execute("SELECT key,value FROM settings").fetchall()
    s = {r["key"]: r["value"] for r in rows}
    for k, v in DEFAULT_SETTINGS.items():
        s.setdefault(k, v)
    # Account/transport keys from the environment are authoritative — always use
    # them, ignoring any DB or browser value.
    for k in LOCKED_KEYS:
        s[k] = ENV_SETTINGS[k]
    # Other env values (sender identity, reply-to) only SEED the field: they show
    # until the user saves their own value from the UI, which then takes over.
    for k, v in ENV_SETTINGS.items():
        if k not in LOCKED_KEYS and not (s.get(k) or "").strip():
            s[k] = v
    return s


def save_settings(updates):
    with db() as conn:
        for k, v in updates.items():
            if k in DEFAULT_SETTINGS and k not in LOCKED_KEYS:
                conn.execute(
                    "INSERT INTO settings(key,value) VALUES(?,?) "
                    "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                    (k, str(v)),
                )
        conn.commit()


def log(level, message):
    ts = time.strftime("%Y-%m-%d %H:%M:%S")
    with db() as conn:
        conn.execute("INSERT INTO log(ts,level,message) VALUES(?,?,?)", (ts, level, message))
        conn.commit()
    line = f"[{ts}] {level.upper()}: {message}"
    try:
        print(line)
    except UnicodeEncodeError:
        enc = (sys.stdout.encoding or "utf-8")
        print(line.encode(enc, "replace").decode(enc, "replace"))


# ---------------------------------------------------------------------------
# Excel / CSV import  (columns: Name, Service, Email, Contact)
# ---------------------------------------------------------------------------
def _rows_from_upload(filename, data):
    """Return a list of row tuples from an uploaded .xlsx/.xls/.csv file."""
    lower = (filename or "").lower()
    if lower.endswith(".csv"):
        import csv
        import io
        text = data.decode("utf-8-sig", "replace")
        return [tuple(r) for r in csv.reader(io.StringIO(text))]

    import io
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(data), read_only=True, data_only=True)
    ws = wb.active
    return list(ws.iter_rows(values_only=True))


def import_rows(rows, group_id=None):
    """
    Import recipient rows into a group. Expects columns Name, Service, Email,
    Contact (header detected case-insensitively; if no header is found the first
    four columns are assumed to be Name/Service/Email/Contact in order).
    Returns (added, skipped).
    """
    if not rows:
        return 0, 0

    # locate the header row (one containing "email")
    header_idx = None
    for i, r in enumerate(rows[:5]):
        cells = [str(c).strip().lower() if c is not None else "" for c in (r or [])]
        if "email" in cells:
            header_idx = i
            break

    if header_idx is None:
        # No header — assume positional: Name, Service, Email, Contact
        ci = {"name": 0, "service": 1, "email": 2, "contact": 3}
        data_rows = rows
    else:
        header = [str(c).strip().lower() if c is not None else "" for c in rows[header_idx]]

        def col(*names):
            for nm in names:
                if nm in header:
                    return header.index(nm)
            return None

        ci = {
            "name": col("name", "agency", "agency name", "company"),
            "service": col("service", "services", "type", "business type"),
            "email": col("email", "e-mail", "mail"),
            "contact": col("contact", "phone", "mobile", "number"),
        }
        data_rows = rows[header_idx + 1:]

    added, skipped = 0, 0
    seen = set()
    with db() as conn:
        for r in data_rows:
            if not r:
                continue

            def g(key):
                idx = ci.get(key)
                if idx is None or idx >= len(r):
                    return ""
                return str(r[idx]).strip() if r[idx] is not None else ""

            email = g("email").lower()
            if not EMAIL_RE.match(email) or email in seen:
                skipped += 1
                continue
            seen.add(email)
            try:
                conn.execute(
                    """INSERT INTO recipients (name, service, email, contact, group_id, status)
                       VALUES (?,?,?,?,?,'pending')""",
                    (proposals.clean_name(g("name")), g("service"), email, g("contact"), group_id),
                )
                added += 1
            except sqlite3.IntegrityError:
                # email already exists — move it into this group instead
                if group_id is not None:
                    conn.execute("UPDATE recipients SET group_id=? WHERE email=?", (group_id, email))
                skipped += 1
        conn.commit()
    return added, skipped


# ---------------------------------------------------------------------------
# Sender engine (single background thread, state machine)
# ---------------------------------------------------------------------------
class Sender:
    def __init__(self):
        self.status = "idle"
        self.lock = threading.Lock()
        self.thread = None
        self.current = None
        self.wake = threading.Event()

    def _target_clause(self, settings):
        """SQL fragment + args restricting to the campaign's target group."""
        tg = (settings.get("target_group") or "").strip()
        if tg and tg.isdigit():
            return " AND group_id=?", [int(tg)]
        return "", []

    def sent_today(self):
        today = time.strftime("%Y-%m-%d")
        with db() as conn:
            row = conn.execute(
                "SELECT COUNT(*) c FROM sends WHERE substr(sent_at,1,10)=?",
                (today,),
            ).fetchone()
        return row["c"]

    def reset_cycle(self, settings=None, include_sent=True):
        """Put recipients back to 'pending' so a new campaign can run over them.

        Called automatically when a campaign is started and nothing is pending
        (i.e. the previous campaign already processed everyone), and manually
        from the UI. Only touches the campaign's target group.
        """
        settings = settings or get_settings()
        clause, args = self._target_clause(settings)
        states = "('sent','failed','skipped')" if include_sent else "('failed','skipped')"
        with db() as conn:
            cur = conn.execute(
                f"UPDATE recipients SET status='pending', error='', sent_at='' "
                f"WHERE status IN {states}" + clause, args
            )
            conn.commit()
        return cur.rowcount

    def next_pending(self, settings=None):
        settings = settings or get_settings()
        clause, args = self._target_clause(settings)
        with db() as conn:
            return conn.execute(
                "SELECT * FROM recipients WHERE included=1 AND status='pending'"
                + clause + " ORDER BY id LIMIT 1", args
            ).fetchone()

    def counts(self, settings=None):
        settings = settings or get_settings()
        clause, args = self._target_clause(settings)
        with db() as conn:
            rows = conn.execute(
                "SELECT status, COUNT(*) c FROM recipients WHERE 1=1" + clause
                + " GROUP BY status", args
            ).fetchall()
            total = conn.execute(
                "SELECT COUNT(*) c FROM recipients WHERE 1=1" + clause, args
            ).fetchone()["c"]
            included = conn.execute(
                "SELECT COUNT(*) c FROM recipients WHERE included=1" + clause, args
            ).fetchone()["c"]
        by = {r["status"]: r["c"] for r in rows}
        return {
            "total": total,
            "included": included,
            "sent": by.get("sent", 0),
            "failed": by.get("failed", 0),
            "pending": by.get("pending", 0),
            "skipped": by.get("skipped", 0),
            "sent_today": self.sent_today(),
        }

    # ---- core send of one message (Resend HTTPS when configured, else SMTP) ----
    def send_one(self, recipient, settings):
        """Send to one recipient row (sqlite Row or dict). Returns (ok, error)."""
        rec = dict(recipient)
        rendered = proposals.render(settings.get("draft_id"), rec, settings)
        if rendered["unresolved"]:
            return False, "Unresolved placeholders: " + ", ".join(rendered["unresolved"])

        # Prefer the Resend HTTPS API when a key is configured — this sends over
        # port 443 and works on hosts (Railway, Vercel, …) that block SMTP ports.
        if (settings.get("resend_api_key") or "").strip():
            return self._send_via_resend(rec, rendered, settings)

        user = (settings.get("smtp_user") or "").strip()
        # Outlook rejects a From that isn't the authenticated mailbox, so default
        # the From address to the login address.
        from_email = (settings.get("from_email") or user).strip()

        msg = MIMEMultipart("alternative")
        msg["Subject"] = rendered["subject"]
        msg["From"] = formataddr((settings.get("sender_name") or from_email, from_email))
        msg["To"] = rec["email"]
        if settings.get("reply_to"):
            msg["Reply-To"] = settings["reply_to"]
        msg["Date"] = formatdate(localtime=True)
        msg["Message-ID"] = make_msgid(domain=from_email.split("@")[-1] if "@" in from_email else "outlook.com")
        msg.attach(MIMEText(rendered["body"], "plain", "utf-8"))
        msg.attach(MIMEText(rendered["html"], "html", "utf-8"))

        host = settings.get("smtp_host", "smtp.office365.com")
        port = int(settings.get("smtp_port") or 587)
        pw = settings.get("smtp_pass", "")
        ctx = ssl.create_default_context()
        try:
            if port == 465:
                with smtplib.SMTP_SSL(host, port, context=ctx, timeout=30) as server:
                    server.login(user, pw)
                    server.sendmail(from_email, [rec["email"]], msg.as_string())
            else:
                with smtplib.SMTP(host, port, timeout=30) as server:
                    server.ehlo()
                    server.starttls(context=ctx)
                    server.ehlo()
                    server.login(user, pw)
                    server.sendmail(from_email, [rec["email"]], msg.as_string())
            return True, ""
        except Exception as e:
            return False, f"{type(e).__name__}: {e}"

    # ---- send one message over the Resend HTTPS API (port 443) ----
    def _send_via_resend(self, rec, rendered, settings):
        """POST the rendered email to https://api.resend.com/emails.

        Resend requires the From address to live on a domain you've verified in
        the Resend dashboard (you can't send as an arbitrary outlook.com address).
        Returns (ok, error).
        """
        api_key = (settings.get("resend_api_key") or "").strip()
        from_email = (settings.get("from_email") or "").strip()
        if not from_email:
            return False, "Resend needs a From address on your verified domain (set From / FROM_EMAIL)."

        sender = formataddr((settings.get("sender_name") or from_email, from_email))
        payload = {
            "from": sender,
            "to": [rec["email"]],
            "subject": rendered["subject"],
            "html": rendered["html"],
            "text": rendered["body"],
        }
        if settings.get("reply_to"):
            payload["reply_to"] = settings["reply_to"]

        data = json.dumps(payload).encode("utf-8")
        req = urllib.request.Request(
            "https://api.resend.com/emails",
            data=data,
            method="POST",
            headers={
                "Authorization": f"Bearer {api_key}",
                "Content-Type": "application/json",
                # Resend sits behind Cloudflare, which blocks the default
                # "Python-urllib/x" agent with a 403 (error code 1010). Send a
                # normal User-Agent so the request isn't filtered.
                "User-Agent": "ParagonDigicomAgent/1.0",
            },
        )
        try:
            with urllib.request.urlopen(req, timeout=30) as resp:
                resp.read()  # drain; a 2xx means Resend accepted the message
            return True, ""
        except urllib.error.HTTPError as e:
            body = ""
            try:
                body = e.read().decode("utf-8", "replace")[:300]
            except Exception:
                pass
            return False, f"Resend HTTP {e.code}: {body or e.reason}"
        except Exception as e:
            return False, f"{type(e).__name__}: {e}"

    def _mark(self, rid, status, error="", draft=""):
        now = time.strftime("%Y-%m-%d %H:%M:%S")
        with db() as conn:
            conn.execute(
                "UPDATE recipients SET status=?, error=?, draft_used=?, sent_at=? WHERE id=?",
                (status, error, draft, now if status == "sent" else "", rid),
            )
            if status == "sent":
                row = conn.execute("SELECT email FROM recipients WHERE id=?", (rid,)).fetchone()
                conn.execute(
                    "INSERT INTO sends (recipient_id, email, sent_at) VALUES (?,?,?)",
                    (rid, row["email"] if row else "", now),
                )
            conn.commit()

    def validate_ready(self, settings):
        problems = []
        if (settings.get("resend_api_key") or "").strip():
            # Resend transport: needs an API key + a From on the verified domain.
            if not settings.get("from_email") or not EMAIL_RE.match(settings.get("from_email", "")):
                problems.append("Resend From address (on your verified domain) is missing or invalid.")
        else:
            # Outlook SMTP transport.
            if not settings.get("smtp_user") or not EMAIL_RE.match(settings.get("smtp_user", "")):
                problems.append("Outlook email address (SMTP user) is missing or invalid.")
            if not settings.get("smtp_pass"):
                problems.append("Outlook app password is missing.")
        if not settings.get("sender_name"):
            problems.append("Your Name is required (used in the email body & signature).")
        if not (settings.get("custom_subject") or "").strip():
            problems.append("Proposal subject is empty — write it in the Compose tab.")
        if not (settings.get("custom_body") or "").strip():
            problems.append("Proposal body is empty — write it in the Compose tab.")
        return problems

    def send_to(self, rid):
        """Send the proposal to one specific recipient now (synchronous)."""
        with self.lock:
            if self.status == "running":
                return {"ok": False, "error": "Auto-send is running; pause it first."}
        settings = get_settings()
        problems = self.validate_ready(settings)
        if problems:
            return {"ok": False, "error": " ".join(problems)}
        with db() as conn:
            rec = conn.execute("SELECT * FROM recipients WHERE id=?", (rid,)).fetchone()
        if not rec:
            return {"ok": False, "error": "Recipient not found."}
        if self.sent_today() >= int(settings.get("daily_cap") or 300):
            return {"ok": False, "error": "Daily cap reached."}
        self.current = rec["email"]
        ok, err = self.send_one(rec, settings)
        self._mark(rec["id"], "sent" if ok else "failed", err, settings.get("draft_id"))
        self.current = None
        log("info" if ok else "error",
            f"Sent to {rec['name']} <{rec['email']}>" if ok else f"FAILED {rec['email']} — {err}")
        return {"ok": ok, "email": rec["email"], "error": err}

    def send_next_manual(self):
        """Send exactly one pending email synchronously (manual mode)."""
        with self.lock:
            if self.status == "running":
                return {"ok": False, "error": "Auto-send is running; pause it first."}
        settings = get_settings()
        problems = self.validate_ready(settings)
        if problems:
            return {"ok": False, "error": " ".join(problems)}
        rec = self.next_pending(settings)
        if not rec:
            return {"ok": False, "error": "No pending recipients."}
        if self.sent_today() >= int(settings.get("daily_cap") or 300):
            return {"ok": False, "error": "Daily cap reached."}
        self.current = rec["email"]
        ok, err = self.send_one(rec, settings)
        self._mark(rec["id"], "sent" if ok else "failed", err, settings.get("draft_id"))
        self.current = None
        log("info" if ok else "error",
            f"Sent to {rec['email']}" if ok else f"FAILED {rec['email']} — {err}")
        return {"ok": ok, "email": rec["email"], "error": err}

    def start(self):
        with self.lock:
            if self.status == "running":
                return {"ok": False, "error": "Already running."}
            settings = get_settings()
            problems = self.validate_ready(settings)
            if problems:
                return {"ok": False, "error": " ".join(problems)}
            if not self.next_pending(settings):
                # Previous campaign already processed everyone — start a fresh
                # cycle by putting them back to pending.
                n = self.reset_cycle(settings)
                if n:
                    log("info", f"New campaign cycle — reset {n} recipient(s) to pending.")
                if not self.next_pending(settings):
                    return {"ok": False,
                            "error": "No recipients to send to (check the target group and that rows are included)."}
            self.status = "running"
            self.wake.set()
            if not self.thread or not self.thread.is_alive():
                self.thread = threading.Thread(target=self._run, daemon=True)
                self.thread.start()
        log("info", "Campaign started.")
        return {"ok": True}

    def pause(self):
        with self.lock:
            if self.status == "running":
                self.status = "paused"
        log("info", "Campaign paused.")
        return {"ok": True}

    def resume(self):
        with self.lock:
            if self.status == "paused":
                self.status = "running"
                self.wake.set()
        log("info", "Campaign resumed.")
        return {"ok": True}

    def stop(self):
        with self.lock:
            if self.status in ("running", "paused"):
                self.status = "stopping"
                self.wake.set()
        log("info", "Stopping campaign…")
        return {"ok": True}

    def _interruptible_sleep(self, seconds):
        end = time.time() + seconds
        while time.time() < end:
            if self.status == "stopping":
                return
            time.sleep(min(1.0, end - time.time()))

    def _run(self):
        while True:
            with self.lock:
                st = self.status
            if st == "stopping":
                break
            if st == "paused":
                self.wake.wait(timeout=1.0)
                self.wake.clear()
                continue
            if st != "running":
                break

            settings = get_settings()
            cap = int(settings.get("daily_cap") or 300)
            if self.sent_today() >= cap:
                log("warn", f"Daily cap of {cap} reached. Pausing until tomorrow / manual resume.")
                with self.lock:
                    self.status = "paused"
                continue

            rec = self.next_pending(settings)
            if not rec:
                log("info", "All recipients processed. Campaign finished.")
                with self.lock:
                    self.status = "idle"
                break

            self.current = rec["email"]
            ok, err = self.send_one(rec, settings)
            self._mark(rec["id"], "sent" if ok else "failed", err, settings.get("draft_id"))
            self.current = None
            if ok:
                log("info", f"Sent to {rec['name']} <{rec['email']}>  ({self.sent_today()}/{cap} today)")
            else:
                log("error", f"FAILED {rec['email']} — {err}")

            gap = float(settings.get("gap_seconds") or 20)
            self._interruptible_sleep(gap)

        with self.lock:
            if self.status == "stopping":
                self.status = "idle"


sender = Sender()


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.route("/healthz")
def healthz():
    return jsonify({"ok": True})


@app.route("/login", methods=["GET", "POST"])
def login():
    if session.get("user"):
        return redirect(url_for("index"))
    error = None
    if request.method == "POST":
        ip = request.remote_addr or "?"
        now = time.time()
        rec = _login_fails.get(ip)
        if rec and rec[1] > now:
            wait = int(rec[1] - now)
            return render_template("login.html",
                                   error=f"Too many attempts. Try again in {wait}s."), 429
        username = (request.form.get("username") or "").strip()
        password = request.form.get("password") or ""
        if username == ADMIN_USERNAME and check_password_hash(ADMIN_PASSWORD_HASH, password):
            session.clear()
            session["user"] = username
            session.permanent = True
            _login_fails.pop(ip, None)
            log("info", f"Admin login from {ip}.")
            nxt = request.args.get("next") or url_for("index")
            if not nxt.startswith("/") or nxt.startswith("//"):
                nxt = url_for("index")
            return redirect(nxt)
        cnt = (rec[0] if rec else 0) + 1
        locked = now + LOGIN_LOCK_SECONDS if cnt >= LOGIN_MAX_FAILS else 0
        _login_fails[ip] = [cnt, locked]
        log("warn", f"Failed admin login from {ip} (attempt {cnt}).")
        error = "Invalid username or password."
    return render_template("login.html", error=error)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/state")
def api_state():
    s = get_settings()
    safe = dict(s)
    safe["smtp_pass"] = "********" if s.get("smtp_pass") else ""
    safe["resend_api_key"] = "********" if s.get("resend_api_key") else ""
    return jsonify({
        "status": sender.status,
        "current": sender.current,
        "counts": sender.counts(s),
        "settings": safe,
        "groups": _groups_with_counts(),
        "drafts": proposals.draft_list(s),
        "ready_problems": sender.validate_ready(s),
        "locked": sorted(LOCKED_KEYS),
    })


@app.route("/api/settings", methods=["POST"])
def api_settings():
    data = request.get_json(force=True) or {}
    if data.get("smtp_pass") in ("********", None):
        data.pop("smtp_pass", None)
    if data.get("resend_api_key") in ("********", None):
        data.pop("resend_api_key", None)
    save_settings(data)
    return jsonify({"ok": True})


# ---------------------------------------------------------------------------
# Groups
# ---------------------------------------------------------------------------
def _groups_with_counts():
    with db() as conn:
        rows = conn.execute(
            """SELECT g.id, g.name, g.description,
                      (SELECT COUNT(*) FROM recipients r WHERE r.group_id=g.id) AS members,
                      (SELECT COUNT(*) FROM recipients r WHERE r.group_id=g.id AND r.status='sent') AS sent
               FROM groups g ORDER BY g.name"""
        ).fetchall()
        ungrouped = conn.execute(
            "SELECT COUNT(*) c FROM recipients WHERE group_id IS NULL"
        ).fetchone()["c"]
    out = [dict(r) for r in rows]
    return {"groups": out, "ungrouped": ungrouped}


@app.route("/api/groups")
def api_groups():
    return jsonify(_groups_with_counts())


@app.route("/api/group/add", methods=["POST"])
def api_group_add():
    data = request.get_json(force=True) or {}
    name = (data.get("name") or "").strip()
    if not name:
        return jsonify({"ok": False, "error": "Group name is required."})
    with db() as conn:
        exists = conn.execute("SELECT 1 FROM groups WHERE lower(name)=lower(?)", (name,)).fetchone()
        if exists:
            return jsonify({"ok": False, "error": "A group with that name already exists."})
        cur = conn.execute(
            "INSERT INTO groups(name, description, created_at) VALUES(?,?,?)",
            (name, (data.get("description") or "").strip(), time.strftime("%Y-%m-%d %H:%M:%S")),
        )
        conn.commit()
        gid = cur.lastrowid
    log("info", f"Group created: {name}")
    return jsonify({"ok": True, "id": gid})


@app.route("/api/group/<int:gid>", methods=["POST"])
def api_group_update(gid):
    data = request.get_json(force=True) or {}
    fields = {}
    if "name" in data:
        nm = (data.get("name") or "").strip()
        if not nm:
            return jsonify({"ok": False, "error": "Group name cannot be empty."})
        fields["name"] = nm
    if "description" in data:
        fields["description"] = (data.get("description") or "").strip()
    if not fields:
        return jsonify({"ok": False, "error": "nothing to update"})
    sets = ", ".join(f"{k}=?" for k in fields)
    args = list(fields.values()) + [gid]
    with db() as conn:
        try:
            conn.execute(f"UPDATE groups SET {sets} WHERE id=?", args)
            conn.commit()
        except sqlite3.IntegrityError:
            return jsonify({"ok": False, "error": "That group name is already used."})
    return jsonify({"ok": True})


@app.route("/api/group/<int:gid>/delete", methods=["POST"])
def api_group_delete(gid):
    """Delete a group. Members are kept but moved to 'ungrouped' (group_id=NULL)."""
    with db() as conn:
        conn.execute("UPDATE recipients SET group_id=NULL WHERE group_id=?", (gid,))
        cur = conn.execute("DELETE FROM groups WHERE id=?", (gid,))
        conn.commit()
    # If the deleted group was the campaign target, reset the target to "all".
    s = get_settings()
    if (s.get("target_group") or "") == str(gid):
        save_settings({"target_group": ""})
    if cur.rowcount:
        log("info", f"Group #{gid} deleted (members moved to ungrouped).")
    return jsonify({"ok": True, "deleted": cur.rowcount})


# ---------------------------------------------------------------------------
# Import (drag & drop Excel / CSV)
# ---------------------------------------------------------------------------
@app.route("/api/import", methods=["POST"])
def api_import():
    """
    Accept a dropped .xlsx/.xls/.csv file (multipart field 'file') and import its
    Name/Service/Email/Contact rows into the chosen group.
    Optional form field 'group_id' (existing group) or 'new_group' (create it).
    """
    f = request.files.get("file")
    if not f or not f.filename:
        return jsonify({"ok": False, "error": "No file uploaded."})

    group_id = None
    new_group = (request.form.get("new_group") or "").strip()
    gid_raw = (request.form.get("group_id") or "").strip()
    if new_group:
        with db() as conn:
            row = conn.execute("SELECT id FROM groups WHERE lower(name)=lower(?)", (new_group,)).fetchone()
            if row:
                group_id = row["id"]
            else:
                cur = conn.execute(
                    "INSERT INTO groups(name, description, created_at) VALUES(?,?,?)",
                    (new_group, "", time.strftime("%Y-%m-%d %H:%M:%S")),
                )
                conn.commit()
                group_id = cur.lastrowid
    elif gid_raw.isdigit():
        group_id = int(gid_raw)

    # A group is REQUIRED — recipients must always be imported into a group.
    if group_id is None:
        return jsonify({"ok": False,
                        "error": "Select an existing group or type a new group name before importing."})

    try:
        rows = _rows_from_upload(f.filename, f.read())
    except Exception as e:
        return jsonify({"ok": False, "error": f"Could not read file: {type(e).__name__}: {e}"})

    added, skipped = import_rows(rows, group_id)
    log("info", f"Imported {added} recipients ({skipped} skipped) from {f.filename}"
                + (f" into group #{group_id}" if group_id else ""))
    return jsonify({"ok": True, "added": added, "skipped": skipped, "group_id": group_id})


# ---------------------------------------------------------------------------
# Recipients
# ---------------------------------------------------------------------------
@app.route("/api/recipients")
def api_recipients():
    q = (request.args.get("q") or "").strip().lower()
    status = request.args.get("status") or ""
    group = (request.args.get("group") or "").strip()
    sql = ("SELECT r.*, g.name AS group_name FROM recipients r "
           "LEFT JOIN groups g ON g.id=r.group_id WHERE 1=1")
    args = []
    if q:
        sql += " AND (lower(r.name) LIKE ? OR lower(r.email) LIKE ? OR lower(r.service) LIKE ?)"
        args += [f"%{q}%", f"%{q}%", f"%{q}%"]
    if status:
        sql += " AND r.status=?"
        args.append(status)
    if group == "none":
        sql += " AND r.group_id IS NULL"
    elif group.isdigit():
        sql += " AND r.group_id=?"
        args.append(int(group))
    sql += " ORDER BY r.id"
    with db() as conn:
        rows = [dict(r) for r in conn.execute(sql, args).fetchall()]
    return jsonify(rows)


EDITABLE_RECIPIENT_FIELDS = ("name", "service", "email", "contact", "included", "group_id")


@app.route("/api/recipient/add", methods=["POST"])
def api_recipient_add():
    data = request.get_json(force=True) or {}
    email = (data.get("email") or "").strip().lower()
    if not EMAIL_RE.match(email):
        return jsonify({"ok": False, "error": "A valid email address is required."})
    name = proposals.clean_name(data.get("name") or "")
    gid = data.get("group_id")
    gid = int(gid) if (gid not in (None, "", "null") and str(gid).isdigit()) else None
    with db() as conn:
        exists = conn.execute("SELECT 1 FROM recipients WHERE email=?", (email,)).fetchone()
        if exists:
            return jsonify({"ok": False, "error": "A recipient with that email already exists."})
        included = 0 if data.get("included") in (0, "0", False) else 1
        cur = conn.execute(
            """INSERT INTO recipients (name, service, email, contact, group_id, included, status)
               VALUES (?,?,?,?,?,?,'pending')""",
            (name, (data.get("service") or "").strip(), email,
             (data.get("contact") or "").strip(), gid, included),
        )
        conn.commit()
        rid = cur.lastrowid
    log("info", f"Recipient added: {name} <{email}>")
    return jsonify({"ok": True, "id": rid})


@app.route("/api/recipient/<int:rid>", methods=["POST"])
def api_recipient_update(rid):
    data = request.get_json(force=True) or {}
    fields = {}
    for k in EDITABLE_RECIPIENT_FIELDS:
        if k in data:
            if k == "name":
                fields[k] = proposals.clean_name(data[k] or "")
            elif k == "email":
                em = (data[k] or "").strip().lower()
                if not EMAIL_RE.match(em):
                    return jsonify({"ok": False, "error": "Invalid email address."})
                fields[k] = em
            elif k == "included":
                fields[k] = 1 if data[k] else 0
            elif k == "group_id":
                v = data[k]
                fields[k] = int(v) if (v not in (None, "", "null") and str(v).isdigit()) else None
            else:
                fields[k] = (data[k] or "").strip() if isinstance(data[k], str) else data[k]
    if not fields:
        return jsonify({"ok": False, "error": "nothing to update"})
    sets = ", ".join(f"{k}=?" for k in fields)
    args = list(fields.values()) + [rid]
    with db() as conn:
        try:
            conn.execute(f"UPDATE recipients SET {sets} WHERE id=?", args)
            conn.commit()
        except sqlite3.IntegrityError:
            return jsonify({"ok": False, "error": "That email is already used by another recipient."})
    return jsonify({"ok": True})


@app.route("/api/recipient/<int:rid>/delete", methods=["POST"])
def api_recipient_delete(rid):
    with db() as conn:
        cur = conn.execute("DELETE FROM recipients WHERE id=?", (rid,))
        conn.commit()
    if cur.rowcount:
        log("info", f"Recipient #{rid} deleted.")
    return jsonify({"ok": True, "deleted": cur.rowcount})


@app.route("/api/recipients/delete", methods=["POST"])
def api_recipients_bulk_delete():
    """Delete many recipients at once. Body: {"ids": [1,2,3]}."""
    data = request.get_json(force=True) or {}
    ids = [int(i) for i in (data.get("ids") or []) if str(i).isdigit()]
    if not ids:
        return jsonify({"ok": False, "error": "No recipients selected."})
    placeholders = ",".join("?" * len(ids))
    with db() as conn:
        cur = conn.execute(f"DELETE FROM recipients WHERE id IN ({placeholders})", ids)
        conn.commit()
    log("info", f"Bulk-deleted {cur.rowcount} recipient(s).")
    return jsonify({"ok": True, "deleted": cur.rowcount})


@app.route("/api/recipient/<int:rid>/reset", methods=["POST"])
def api_recipient_reset(rid):
    with db() as conn:
        conn.execute("UPDATE recipients SET status='pending', error='', sent_at='' WHERE id=?", (rid,))
        conn.commit()
    return jsonify({"ok": True})


@app.route("/api/reset_failed", methods=["POST"])
def api_reset_failed():
    with db() as conn:
        cur = conn.execute("UPDATE recipients SET status='pending', error='' WHERE status='failed'")
        conn.commit()
    return jsonify({"ok": True, "reset": cur.rowcount})


@app.route("/api/reset_campaign", methods=["POST"])
def api_reset_campaign():
    """Reset the target group back to 'pending' for a fresh campaign run."""
    if sender.status in ("running", "paused", "stopping"):
        return jsonify({"ok": False, "error": "Stop the campaign before resetting."})
    n = sender.reset_cycle()
    log("info", f"Campaign reset — {n} recipient(s) set back to pending.")
    return jsonify({"ok": True, "reset": n})


@app.route("/api/recipient/<int:rid>/send", methods=["POST"])
def api_recipient_send(rid):
    return jsonify(sender.send_to(rid))


@app.route("/api/preview", methods=["POST"])
def api_preview():
    data = request.get_json(force=True) or {}
    s = get_settings()
    draft_id = data.get("draft_id") or s.get("draft_id")
    rid = data.get("recipient_id")
    if rid:
        with db() as conn:
            row = conn.execute("SELECT * FROM recipients WHERE id=?", (rid,)).fetchone()
        rec = dict(row) if row else {}
    else:
        rec = {"name": "Sample Client", "service": "Web Development",
               "email": "sample@example.com", "contact": ""}
    rendered = proposals.render(draft_id, rec, s)
    rendered["to"] = rec.get("email", "")
    rendered["name"] = proposals.clean_name(rec.get("name", ""))
    return jsonify(rendered)


@app.route("/api/test", methods=["POST"])
def api_test():
    data = request.get_json(force=True) or {}
    s = get_settings()
    problems = sender.validate_ready(s)
    if problems:
        return jsonify({"ok": False, "error": " ".join(problems)})
    to = (data.get("to") or s.get("reply_to") or s.get("from_email") or s.get("smtp_user") or "").strip().lower()
    if not EMAIL_RE.match(to):
        return jsonify({"ok": False, "error": "Enter a real email address to send the test to."})
    rec = {"name": data.get("name") or "Your Test Recipient",
           "service": "Sample Service", "email": to, "contact": ""}
    ok, err = sender.send_one(rec, s)
    log("info" if ok else "error", f"Test email to {to}: {'OK' if ok else err}")
    return jsonify({"ok": ok, "error": err, "to": to})


@app.route("/api/start", methods=["POST"])
def api_start():
    return jsonify(sender.start())


@app.route("/api/pause", methods=["POST"])
def api_pause():
    return jsonify(sender.pause())


@app.route("/api/resume", methods=["POST"])
def api_resume():
    return jsonify(sender.resume())


@app.route("/api/stop", methods=["POST"])
def api_stop():
    return jsonify(sender.stop())


@app.route("/api/send_next", methods=["POST"])
def api_send_next():
    return jsonify(sender.send_next_manual())


@app.route("/api/log")
def api_log():
    limit = int(request.args.get("limit") or 60)
    with db() as conn:
        rows = conn.execute(
            "SELECT ts,level,message FROM log ORDER BY id DESC LIMIT ?", (limit,)
        ).fetchall()
    return jsonify([dict(r) for r in rows][::-1])


def bootstrap():
    init_db()
    log("info", "ParagonDigicom Email Sending Agent ready (Outlook SMTP mode).")


bootstrap()


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    print(f"\n  ParagonDigicom Email Sending Agent running ->  http://127.0.0.1:{port}\n")
    app.run(host="127.0.0.1", port=port, debug=False, threaded=True)
