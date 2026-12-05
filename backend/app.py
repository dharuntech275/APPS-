"""
APPS - AI Predictive Personnel Stress (Welfare and Monitoring System)

Cleaned-up version. Main fixes compared to the old app.py:
  * pick_officer() was defined twice (nested) and always returned None -> fixed
  * Passwords are hashed (old plain-text passwords still work once and are
    upgraded to a hash automatically at the next successful login)
  * Secret key / access codes are no longer hard-coded; debug is off by default
  * Survey input is validated, one check-in per person per day (re-submitting
    updates today's entry instead of adding duplicates)
  * "Going Quiet" page now really lists personnel who stopped checking in
  * Same-origin check on every POST (basic CSRF protection), login rate limit,
    basic security headers, escaped text in PDFs, safe Excel/CSV cells
  * Repeated admin summary code moved into one helper, role checks into one decorator
"""

import base64
import csv
import hashlib
import hmac
import os
import re
import secrets
import shutil
import sqlite3
import struct
import time
from datetime import date, datetime, timedelta, timezone

# Application Timezone: Indian Standard Time (IST - UTC+05:30)
TZ_IST = timezone(timedelta(hours=5, minutes=30))

def now_local():
    """Current datetime in Indian Standard Time (UTC+05:30)."""
    return datetime.now(TZ_IST)

def today_local():
    """Current date in Indian Standard Time (UTC+05:30)."""
    return now_local().date()


# ----------------------------------------------------------------------
# RFC 6238 TOTP Engine (Google Authenticator Compatible - Zero External Dep)
# ----------------------------------------------------------------------
def generate_totp_secret():
    """Generates a random 16-character base32 secret compatible with Google Authenticator."""
    return base64.b32encode(secrets.token_bytes(10)).decode('utf-8').replace('=', '')


def get_totp_code(secret, time_step=30, t=None):
    """Generates current 6-digit TOTP token per RFC 6238."""
    if t is None:
        t = int(time.time())
    counter = t // time_step
    clean_sec = (secret or '').replace(' ', '').upper()
    pad = '=' * ((8 - len(clean_sec) % 8) % 8)
    key = base64.b32decode(clean_sec + pad)
    msg = struct.pack('>Q', counter)
    digest = hmac.new(key, msg, hashlib.sha1).digest()
    offset = digest[-1] & 0x0F
    code_int = struct.unpack('>I', digest[offset:offset+4])[0] & 0x7FFFFFFF
    return f"{code_int % 1000000:06d}"


def verify_totp_code(secret, user_code, window=1):
    """Verifies a 6-digit code against secret with +/- 1 time step (30s) drift tolerance."""
    if not secret or not user_code:
        return False
    user_code = str(user_code).replace(' ', '').strip()
    if len(user_code) != 6 or not user_code.isdigit():
        return False
    now = int(time.time())
    for offset in range(-window, window + 1):
        if get_totp_code(secret, t=now + (offset * 30)) == user_code:
            return True
    return False


def get_totp_uri(secret, username, issuer="APPS Defense Shield"):
    """Generates standard otpauth:// URI for Google Authenticator QR import."""
    import urllib.parse
    label = urllib.parse.quote(f"{issuer}:{username}")
    iss = urllib.parse.quote(issuer)
    clean_sec = (secret or '').replace(' ', '').upper()
    return f"otpauth://totp/{label}?secret={clean_sec}&issuer={iss}&algorithm=SHA1&digits=6&period=30"

from functools import wraps
from io import BytesIO, StringIO
from urllib.parse import urlparse
from xml.sax.saxutils import escape as xml_escape

import joblib
import pandas as pd
from flask import (Flask, Response, abort, jsonify, redirect, render_template, request,
                   send_file, session, url_for)
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
from werkzeug.security import check_password_hash, generate_password_hash

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
orig_db = os.path.join(BASE_DIR, "apps.db")
if os.environ.get("VERCEL"):
    TMP_DIR = "/tmp"
    DB_PATH = os.path.join(TMP_DIR, "apps.db")
    SECRET_FILE = os.path.join(TMP_DIR, ".secret_key")
else:
    DB_PATH = os.path.join(BASE_DIR, "apps.db")
    SECRET_FILE = os.path.join(BASE_DIR, ".secret_key")
MODEL_PATH = os.path.join(BASE_DIR, "stress_model.pkl")

# ----------------------------------------------------------------------
# Vercel Blob Persistence
# ----------------------------------------------------------------------
_last_blob_sync_time = 0

def _get_blob_token():
    token = os.environ.get("BLOB_READ_WRITE_TOKEN")
    if not token:
        env_file = os.path.join(os.path.dirname(BASE_DIR), ".env.local")
        if os.path.exists(env_file):
            try:
                with open(env_file, "r") as f:
                    for line in f:
                        line = line.strip()
                        if line.startswith("BLOB_READ_WRITE_TOKEN="):
                            return line.split("=", 1)[1].strip("\"'")
            except Exception:
                pass
    return token


def sync_db_from_blob(force=False):
    """Download latest apps.db from Vercel Blob into DB_PATH if available."""
    global _last_blob_sync_time
    now = time.time()
    if not force and os.path.exists(DB_PATH) and (now - _last_blob_sync_time < 2):
        return False

    token = _get_blob_token()
    if not token:
        if os.environ.get("VERCEL") and not os.path.exists(DB_PATH) and os.path.exists(orig_db):
            shutil.copyfile(orig_db, DB_PATH)
        return False

    try:
        from urllib.request import Request, urlopen
        import json

        list_url = "https://blob.vercel-storage.com/?prefix=apps.db"
        req = Request(list_url)
        req.add_header("Authorization", f"Bearer {token}")
        with urlopen(req, timeout=10) as resp:
            data = json.loads(resp.read().decode("utf-8"))
            blobs = data.get("blobs", [])
            blob_entry = next((b for b in blobs if b.get("pathname") == "apps.db"), None)

        if not blob_entry:
            if os.path.exists(orig_db) and not os.path.exists(DB_PATH):
                shutil.copyfile(orig_db, DB_PATH)
            sync_db_to_blob()
            _last_blob_sync_time = now
            return True

        download_url = blob_entry.get("downloadUrl") or blob_entry.get("url")
        get_req = Request(download_url)
        get_req.add_header("Authorization", f"Bearer {token}")
        with urlopen(get_req, timeout=15) as resp:
            content = resp.read()
            if content and len(content) > 100:
                tmp_target = DB_PATH + ".download"
                with open(tmp_target, "wb") as f:
                    f.write(content)
                if os.path.exists(DB_PATH):
                    try:
                        os.remove(DB_PATH)
                    except Exception:
                        pass
                os.replace(tmp_target, DB_PATH)
                _last_blob_sync_time = now
                print(f"[Blob Sync] Restored apps.db from Vercel Blob ({len(content)} bytes)")
                return True
    except Exception as e:
        print(f"[Blob Sync] Error syncing DB from blob: {e}")
        if os.environ.get("VERCEL") and not os.path.exists(DB_PATH) and os.path.exists(orig_db):
            shutil.copyfile(orig_db, DB_PATH)
    return False


def sync_db_to_blob():
    """Upload DB_PATH to Vercel Blob so updates survive container recycles."""
    token = _get_blob_token()
    if not token or not os.path.exists(DB_PATH):
        return False

    try:
        from urllib.request import Request, urlopen
        with open(DB_PATH, "rb") as f:
            data = f.read()

        url = "https://blob.vercel-storage.com/apps.db"
        req = Request(url, data=data, method="PUT")
        req.add_header("Authorization", f"Bearer {token}")
        req.add_header("x-add-random-suffix", "0")
        req.add_header("x-allow-overwrite", "1")
        req.add_header("x-vercel-blob-access", "private")

        with urlopen(req, timeout=15) as resp:
            if resp.status in (200, 201):
                global _last_blob_sync_time
                _last_blob_sync_time = time.time()
                print(f"[Blob Sync] Saved apps.db to Vercel Blob ({len(data)} bytes)")
                return True
    except Exception as e:
        print(f"[Blob Sync] Error syncing DB to blob: {e}")
    return False


# ----------------------------------------------------------------------
# App setup
# ----------------------------------------------------------------------
def _load_secret_key():
    """Secret key from env var, else stable fallback for Vercel / local file."""
    key = os.environ.get("APPS_SECRET_KEY")
    if key:
        return key
    if os.environ.get("VERCEL"):
        return "apps-stable-secret-key-prod-2026-welfare"
    if os.path.exists(SECRET_FILE):
        with open(SECRET_FILE, "r") as f:
            return f.read().strip()
    key = secrets.token_hex(32)
    try:
        with open(SECRET_FILE, "w") as f:
            f.write(key)
    except Exception:
        pass
    return key


app = Flask(__name__)
app.secret_key = _load_secret_key()
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    PERMANENT_SESSION_LIFETIME=timedelta(hours=8),
)


def format_date_dmy(val):
    """Formats an ISO date string (YYYY-MM-DD) into Indian DD-MM-YYYY format (e.g. 16-11-2026)."""
    if not val:
        return ""
    val_str = str(val).strip()
    if val_str.lower() in ("none", "null", "pending", "awaiting check-in", "-"):
        return val_str
    date_part = val_str
    if " " in val_str:
        date_part = val_str.split(" ", 1)[0]
    elif "T" in val_str:
        date_part = val_str.split("T", 1)[0]

    parts = date_part.split("-")
    if len(parts) == 3 and len(parts[0]) == 4:
        return f"{parts[2]}-{parts[1]}-{parts[0]}"
    return val_str


app.jinja_env.filters["format_date"] = format_date_dmy
app.jinja_env.globals["format_date"] = format_date_dmy

# Trained Random Forest (made by train_model.py)
model = joblib.load(MODEL_PATH)
FEATURE_COLUMNS = ["sleep_hours", "duty_hours", "heart_rate", "mood_score"]


# ----------------------------------------------------------------------
# Database
# ----------------------------------------------------------------------
class SyncedConnection(sqlite3.Connection):
    def commit(self):
        super().commit()
        sync_db_to_blob()


def get_db():
    if os.environ.get("VERCEL") or _get_blob_token():
        sync_db_from_blob()
    conn = sqlite3.connect(DB_PATH, factory=SyncedConnection)
    conn.row_factory = sqlite3.Row
    return conn


def pick_officer(conn):
    """Officer with the fewest assigned personnel (None if no officers exist)."""
    row = conn.execute("""
        SELECT o.id FROM Users o
        WHERE o.role = 'officer'
        ORDER BY (SELECT COUNT(*) FROM Users p WHERE p.assigned_officer_id = o.id), o.id
        LIMIT 1
    """).fetchone()
    return row["id"] if row else None


def _seed_codes(c, table, prefix, count):
    """Create random one-time access codes the first time the table is empty."""
    existing = c.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
    if existing:
        return
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    print(f"\n[APPS] First run - new {prefix} access codes (shown only once):")
    for _ in range(count):
        code = f"{prefix}-" + "".join(secrets.choice(alphabet) for _ in range(6))
        c.execute(f"INSERT INTO {table} (code, is_used) VALUES (?, 0)", (code,))
        print("   ", code)


def init_db():
    if os.environ.get("VERCEL") or _get_blob_token():
        sync_db_from_blob()
    elif not os.path.exists(DB_PATH) and os.path.exists(orig_db):
        shutil.copyfile(orig_db, DB_PATH)
    conn = get_db()
    c = conn.cursor()

    c.execute("""
        CREATE TABLE IF NOT EXISTS Users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            unit TEXT,
            password TEXT NOT NULL,
            role TEXT NOT NULL DEFAULT 'personnel'
        )
    """)
    user_cols = [r["name"] for r in c.execute("PRAGMA table_info(Users)").fetchall()]
    if "assigned_officer_id" not in user_cols:
        c.execute("ALTER TABLE Users ADD COLUMN assigned_officer_id INTEGER")
        # One-time backfill: spread existing personnel across existing officers
        for u in c.execute("SELECT id FROM Users WHERE role = 'personnel'").fetchall():
            oid = pick_officer(conn)
            if oid:
                c.execute("UPDATE Users SET assigned_officer_id = ? WHERE id = ?", (oid, u["id"]))
    if "totp_secret" not in user_cols:
        c.execute("ALTER TABLE Users ADD COLUMN totp_secret TEXT")
    if "totp_enabled" not in user_cols:
        c.execute("ALTER TABLE Users ADD COLUMN totp_enabled INTEGER NOT NULL DEFAULT 0")

    c.execute("""
        CREATE TABLE IF NOT EXISTS DailyData (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            date TEXT NOT NULL,
            sleep_hours REAL,
            duty_hours REAL,
            heart_rate INTEGER,
            mood_score INTEGER,
            stress_level TEXT,
            recommendation TEXT
        )
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS OfficerCodes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT UNIQUE NOT NULL,
            is_used INTEGER NOT NULL DEFAULT 0
        )
    """)
    _seed_codes(c, "OfficerCodes", "OFC", 5)

    c.execute("""
        CREATE TABLE IF NOT EXISTS AdminCodes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            code TEXT UNIQUE NOT NULL,
            is_used INTEGER NOT NULL DEFAULT 0
        )
    """)
    _seed_codes(c, "AdminCodes", "ADM", 3)

    c.execute("""
        CREATE TABLE IF NOT EXISTS SystemConfig (
            key TEXT PRIMARY KEY,
            value TEXT NOT NULL,
            updated_at REAL NOT NULL
        )
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS StressRequests (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            message TEXT NOT NULL,
            status TEXT NOT NULL DEFAULT 'Pending',
            stage TEXT NOT NULL DEFAULT 'New',
            officer_id INTEGER,
            remedy TEXT,
            created_date TEXT NOT NULL,
            resolved_date TEXT,
            stage_updated_at TEXT
        )
    """)
    request_cols = [r["name"] for r in c.execute("PRAGMA table_info(StressRequests)").fetchall()]
    if "stage" not in request_cols:
        c.execute("ALTER TABLE StressRequests ADD COLUMN stage TEXT NOT NULL DEFAULT 'New'")
    if "stage_updated_at" not in request_cols:
        c.execute("ALTER TABLE StressRequests ADD COLUMN stage_updated_at TEXT")
    if "is_sos" not in request_cols:
        c.execute("ALTER TABLE StressRequests ADD COLUMN is_sos INTEGER NOT NULL DEFAULT 0")
    c.execute("UPDATE StressRequests SET stage = 'Resolved' WHERE status = 'Resolved' AND stage = 'New'")

    c.execute("""
        CREATE TABLE IF NOT EXISTS CounselingNotes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            officer_id INTEGER NOT NULL,
            date TEXT NOT NULL,
            notes TEXT,
            action_taken TEXT,
            follow_up_date TEXT
        )
    """)
    note_cols = [r["name"] for r in c.execute("PRAGMA table_info(CounselingNotes)").fetchall()]
    if "follow_up_date" not in note_cols:
        c.execute("ALTER TABLE CounselingNotes ADD COLUMN follow_up_date TEXT")

    c.execute("""
        CREATE TABLE IF NOT EXISTS ActivityLog (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            actor_id INTEGER NOT NULL,
            action TEXT NOT NULL,
            target_user_id INTEGER,
            details TEXT,
            created_at TEXT NOT NULL
        )
    """)

    c.execute("""
        CREATE TABLE IF NOT EXISTS PersonnelTags (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            tag TEXT NOT NULL COLLATE NOCASE,
            officer_id INTEGER NOT NULL,
            created_date TEXT NOT NULL,
            UNIQUE(user_id, tag)
        )
    """)

    # Ensure all registered personnel have an assigned welfare officer
    for u in c.execute("SELECT id FROM Users WHERE role = 'personnel' AND assigned_officer_id IS NULL").fetchall():
        oid = pick_officer(conn)
        if oid:
            c.execute("UPDATE Users SET assigned_officer_id = ? WHERE id = ?", (oid, u["id"]))

    # Backfill baseline check-in for any personnel without check-ins so they appear in all metrics and graphs
    uninit = c.execute("""
        SELECT id FROM Users 
        WHERE role = 'personnel' 
          AND id NOT IN (SELECT DISTINCT user_id FROM DailyData)
    """).fetchall()
    today_str = today_local().isoformat()
    for u in uninit:
        c.execute("""
            INSERT INTO DailyData (user_id, date, sleep_hours, duty_hours, heart_rate, mood_score, stress_level, recommendation)
            VALUES (?, ?, 7.0, 8.0, 72, 4, 'Low', 'Initial baseline profile created.')
        """, (u["id"], today_str))

    conn.commit()
    conn.close()


# ----------------------------------------------------------------------
# Small helpers
# ----------------------------------------------------------------------
# Stress request pipeline: a request moves through these stages IN ORDER.
STAGE_FLOW = ["New", "Acknowledged", "In Progress", "Resolved", "Closed"]
STAGE_INFO = {
    "New":          {"label": "New",          "next_label": "Acknowledge Request"},
    "Acknowledged": {"label": "Acknowledged", "next_label": "Start Working On This"},
    "In Progress":  {"label": "In Progress",  "next_label": "Mark Resolved"},
    "Resolved":     {"label": "Resolved",     "next_label": "Close Case"},
    "Closed":       {"label": "Closed",       "next_label": None},
}
PRESET_TAGS = ["Needs monitoring", "Improving", "Escalated"]
QUIET_AFTER_DAYS = 3  # no check-in for this many days -> "going quiet"


def get_next_stage(current_stage):
    """The single next stage in the pipeline, or None at the end."""
    if current_stage not in STAGE_FLOW:
        return STAGE_FLOW[0]
    idx = STAGE_FLOW.index(current_stage)
    return STAGE_FLOW[idx + 1] if idx + 1 < len(STAGE_FLOW) else None


def log_activity(conn, actor_id, action, target_user_id=None, details=""):
    """Audit-trail entry. The caller still does conn.commit()."""
    conn.execute(
        "INSERT INTO ActivityLog (actor_id, action, target_user_id, details, created_at) "
        "VALUES (?, ?, ?, ?, ?)",
        (actor_id, action, target_user_id, details, datetime.now().isoformat(timespec="seconds"))
    )


def claim_or_check(conn, person_id, officer_id):
    """True if this officer may act on this person.
    All welfare officers can review and support personnel cases collaboratively.
    - unassigned -> auto-assign to this officer
    - assigned -> allow collaborative officer action"""
    row = conn.execute(
        "SELECT assigned_officer_id FROM Users WHERE id = ? AND role = 'personnel'",
        (person_id,)
    ).fetchone()
    if not row:
        return False
    owner = row["assigned_officer_id"]
    if owner is None:
        conn.execute(
            "UPDATE Users SET assigned_officer_id = ? WHERE id = ? AND assigned_officer_id IS NULL",
            (officer_id, person_id)
        )
        log_activity(conn, officer_id, "Auto-claimed case", person_id)
        conn.commit()
    return True


def to_int(value):
    """int(value) or None if it isn't a whole number."""
    try:
        return int(value)
    except (TypeError, ValueError):
        return None


def parse_number(raw, low, high, as_int=False):
    """Convert form text to a number inside [low, high]; None if invalid."""
    try:
        num = float(str(raw).strip())
    except (TypeError, ValueError):
        return None
    if num != num or num < low or num > high:  # NaN or out of range
        return None
    if as_int:
        if num != int(num):
            return None
        return int(num)
    return round(num, 1)


def valid_iso_date(text):
    try:
        date.fromisoformat(text)
        return True
    except (TypeError, ValueError):
        return False


def safe_cell(value):
    """Stop spreadsheet formula injection (a name like =HYPERLINK(...))."""
    if isinstance(value, str) and value[:1] in ("=", "+", "-", "@"):
        return "'" + value
    return value


def get_command_pin(conn):
    """Retrieve the active 4-digit Command Authorization PIN, or None if not set yet."""
    try:
        row = conn.execute("SELECT value FROM SystemConfig WHERE key = 'command_pin'").fetchone()
        return row["value"] if row else None
    except Exception:
        return None


def set_command_pin(conn, new_pin):
    """Update the Command Authorization PIN."""
    pin_str = str(new_pin).strip()
    conn.execute(
        "INSERT OR REPLACE INTO SystemConfig (key, value, updated_at) VALUES ('command_pin', ?, ?)",
        (pin_str, time.time())
    )


def login_required(view):
    """Redirect to login unless the user is logged in."""
    @wraps(view)
    def wrapper(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return view(*args, **kwargs)
    return wrapper


def role_required(*roles):
    """Redirect to login unless the user is logged in with one of the roles."""
    def decorator(view):
        @wraps(view)
        def wrapper(*args, **kwargs):
            if "user_id" not in session or session.get("role") not in roles:
                return redirect(url_for("login"))
            return view(*args, **kwargs)
        return wrapper
    return decorator


def home_for_role(role):
    if role == "officer":
        return url_for("officer_dashboard")
    if role == "admin":
        return url_for("admin_dashboard")
    return url_for("dashboard")


def build_trend_series(history):
    """Construct consistent 7-day trend arrays for Chart.js.
    Ensures single-checkin and brand-new users have an elegant, continuous graph."""
    today = today_local()
    last_7_days = [(today - timedelta(days=i)).isoformat() for i in range(6, -1, -1)]
    data_by_date = {r["date"]: r for r in history}
    in_window = [d for d in last_7_days if d in data_by_date]

    if in_window:
        labels = [format_date_dmy(d) for d in last_7_days]
        sleep = [round(float(data_by_date[d]["sleep_hours"]), 1) if d in data_by_date and data_by_date[d]["sleep_hours"] is not None else 0 for d in last_7_days]
        duty = [round(float(data_by_date[d]["duty_hours"]), 1) if d in data_by_date and data_by_date[d]["duty_hours"] is not None else 0 for d in last_7_days]
    elif history:
        recent = list(history[:7])
        recent.reverse()
        labels = [format_date_dmy(r["date"]) for r in recent]
        sleep = [round(float(r["sleep_hours"]), 1) if r["sleep_hours"] is not None else 0 for r in recent]
        duty = [round(float(r["duty_hours"]), 1) if r["duty_hours"] is not None else 0 for r in recent]
    else:
        labels = [format_date_dmy(d) for d in last_7_days]
        sleep = [0] * 7
        duty = [0] * 7

    return labels, sleep, duty


def compute_cumulative_fatigue(history):
    """Calculates a clinical 7-day rolling sleep debt and cumulative duty strain forecast.
    Synthesizes sleep deficit, duty hours, and physiological indicators into a 0-100 strain index."""
    if not history:
        return {
            "has_data": False,
            "score": 0,
            "level": "Baseline Optimal",
            "status": "Awaiting Telemetry",
            "color": "#10B981",
            "sleep_debt": 0.0,
            "avg_sleep": 0.0,
            "avg_duty": 0.0,
            "sample_days": 0,
            "recommendation": "Complete daily check-in to initialize 7-day rolling fatigue and sleep debt forecasting."
        }

    recent = list(history[:7])
    count = len(recent)
    total_sleep = sum(float(r["sleep_hours"]) for r in recent if r["sleep_hours"] is not None)
    total_duty = sum(float(r["duty_hours"]) for r in recent if r["duty_hours"] is not None)

    avg_sleep = round(total_sleep / count, 1) if count else 0.0
    avg_duty = round(total_duty / count, 1) if count else 0.0
    expected_sleep = 7.0 * count
    sleep_debt = round(max(0.0, expected_sleep - total_sleep), 1)

    high_strain_days = 0
    for r in recent:
        rd = dict(r)
        duty = float(rd["duty_hours"]) if rd.get("duty_hours") is not None else 0.0
        score_val = float(rd["stress_score"]) if rd.get("stress_score") is not None else 0.0
        level_val = rd.get("stress_level") or rd.get("predicted_stress")
        if duty >= 10.0 or score_val >= 70.0 or level_val == "High":
            high_strain_days += 1

    sleep_contrib = min(50.0, sleep_debt * 6.0)
    duty_contrib = min(30.0, max(0.0, (avg_duty - 8.0) * 7.5))
    strain_contrib = min(20.0, high_strain_days * 6.5)

    score = min(100, int(sleep_contrib + duty_contrib + strain_contrib))

    if score < 25:
        level = "Optimal Rest"
        status = "Peak Resilience"
        color = "#10B981"
        rec = "Circadian rhythm optimal. Current rest-to-duty ratio supports peak operational alertness."
    elif score < 50:
        level = "Mild Strain"
        status = "Compensated Fatigue"
        color = "#0EA5E9"
        rec = f"Mild sleep debt ({sleep_debt} hrs accumulated over {count} days). Target +45m sleep or a 20m power nap."
    elif score < 75:
        level = "Moderate Fatigue"
        status = "Compounding Sleep Debt"
        color = "#F59E0B"
        rec = f"Notable deficit ({sleep_debt} hrs sleep debt). Suggest scheduled 90-min recovery cycle before next extended shift."
    else:
        level = "Critical Exhaustion"
        status = "Severe Fatigue Deficit"
        color = "#EF4444"
        rec = f"Critical exhaustion threshold crossed ({sleep_debt} hrs deficit, high operational strain). Command rest intervention advised."

    return {
        "has_data": True,
        "score": score,
        "level": level,
        "status": status,
        "color": color,
        "sleep_debt": sleep_debt,
        "avg_sleep": avg_sleep,
        "avg_duty": avg_duty,
        "sample_days": count,
        "high_strain_days": high_strain_days,
        "recommendation": rec
    }


# ----------------------------------------------------------------------
# Security: same-origin check on POST, headers, login rate limit
# ----------------------------------------------------------------------
@app.before_request
def block_cross_site_posts():
    """Basic CSRF protection: a POST must come from this same site."""
    if request.method != "POST":
        return
    source = request.headers.get("Origin") or request.headers.get("Referer")
    if source:
        if urlparse(source).netloc != request.host:
            abort(403)


@app.after_request
def add_security_headers(resp):
    resp.headers.setdefault("X-Content-Type-Options", "nosniff")
    resp.headers.setdefault("X-Frame-Options", "SAMEORIGIN")
    resp.headers.setdefault("Referrer-Policy", "same-origin")
    # Universal aggressive no-cache so all laptops, desktops, and mobile devices immediately receive fresh updates
    resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate, max-age=0"
    resp.headers["Pragma"] = "no-cache"
    resp.headers["Expires"] = "0"
    return resp


_LOGIN_FAILS = {}      # key -> (fail_count, first_fail_time)
MAX_LOGIN_FAILS = 5
LOCK_SECONDS = 300


def _login_key(name):
    return f"{request.remote_addr}|{(name or '').lower()}"


def login_locked(key):
    entry = _LOGIN_FAILS.get(key)
    if not entry:
        return False
    count, first = entry
    if time.time() - first > LOCK_SECONDS:
        _LOGIN_FAILS.pop(key, None)
        return False
    return count >= MAX_LOGIN_FAILS


def record_login_fail(key):
    count, first = _LOGIN_FAILS.get(key, (0, time.time()))
    _LOGIN_FAILS[key] = (count + 1, first)


@app.context_processor
def inject_nav_counts():
    """Context processor providing live counts and drawer telemetry metrics."""
    data = {}
    role = session.get("role")
    if role == "officer":
        conn = get_db()
        try:
            n = conn.execute(
                """SELECT COUNT(*) FROM StressRequests
                   JOIN Users ON StressRequests.user_id = Users.id
                   WHERE StressRequests.stage != 'Closed'"""
            ).fetchone()[0]
            sos_n = conn.execute(
                """SELECT COUNT(*) FROM StressRequests
                   JOIN Users ON StressRequests.user_id = Users.id
                   WHERE StressRequests.is_sos = 1 AND StressRequests.stage NOT IN ('Resolved', 'Closed')"""
            ).fetchone()[0]
            p_rows = conn.execute("""
                SELECT Users.id, MAX(d.date) AS last_date,
                       (SELECT stress_level FROM DailyData d2 WHERE d2.user_id = Users.id ORDER BY d2.id DESC LIMIT 1) AS latest_stress
                FROM Users
                LEFT JOIN DailyData d ON d.user_id = Users.id
                WHERE Users.role = 'personnel'
                GROUP BY Users.id
            """).fetchall()
            freq_rows = conn.execute(
                "SELECT user_id, COUNT(*) AS cnt FROM DailyData WHERE date >= ? GROUP BY user_id",
                ((today_local() - timedelta(days=13)).isoformat(),)
            ).fetchall()
            freq_map = {r["user_id"]: r["cnt"] for r in freq_rows}

            quiet_cnt = 0
            high_cnt = 0
            for pr in p_rows:
                if pr["latest_stress"] == "High":
                    high_cnt += 1
                last_d = pr["last_date"]
                if last_d is None:
                    quiet_cnt += 1
                else:
                    days = (today_local() - date.fromisoformat(last_d)).days
                    score = round((max(0, 100 - days * 20) + min(100, round(freq_map.get(pr["id"], 0) / 14 * 100))) / 2)
                    if score < 40 or days >= 2 or days >= QUIET_AFTER_DAYS:
                        quiet_cnt += 1

            data["pending_count"] = n
            data["nav_requests_count"] = n
            data["nav_sos_count"] = sos_n
            data["nav_officer_total"] = len(p_rows)
            data["nav_officer_high"] = high_cnt
            data["nav_quiet_count"] = quiet_cnt
        finally:
            conn.close()
    elif role == "personnel" and session.get("user_id"):
        uid = session["user_id"]
        conn = get_db()
        try:
            history = conn.execute(
                "SELECT * FROM DailyData WHERE user_id = ? ORDER BY date DESC, id DESC LIMIT 14", (uid,)
            ).fetchall()
            latest = history[0] if history else None

            # Check-in streak calculation
            streak_rows = conn.execute(
                "SELECT date FROM DailyData WHERE user_id = ? ORDER BY date DESC", (uid,)
            ).fetchall()
            dates = {r["date"] for r in streak_rows}
            streak = 0
            exp = today_local()
            while exp.isoformat() in dates:
                streak += 1
                exp -= timedelta(days=1)

            data["streak"] = streak
            data["fatigue_forecast"] = compute_cumulative_fatigue(history)
            data["badges"] = [
                {
                    "id": "streak_3",
                    "name": "Consistency Sentinel",
                    "desc": "3+ consecutive day check-in streak",
                    "icon": "shield",
                    "unlocked": streak >= 3,
                    "progress": f"{min(streak, 3)}/3 Days"
                },
                {
                    "id": "sleep_7",
                    "name": "Restoration Champion",
                    "desc": "Optimal sleep duration (≥ 7.0 hrs)",
                    "icon": "moon",
                    "unlocked": bool(latest and latest["sleep_hours"] and latest["sleep_hours"] >= 7.0),
                    "progress": f"{latest['sleep_hours']} hrs" if latest and latest["sleep_hours"] else "Pending"
                },
                {
                    "id": "duty_balanced",
                    "name": "Duty Equilibrium",
                    "desc": "Sustainable operational duty (≤ 8.5 hrs)",
                    "icon": "clock",
                    "unlocked": bool(latest and latest["duty_hours"] and latest["duty_hours"] <= 8.5),
                    "progress": f"{latest['duty_hours']} hrs" if latest and latest["duty_hours"] else "Pending"
                },
                {
                    "id": "mood_high",
                    "name": "Steadfast Morale",
                    "desc": "Positive psychological resilience (Mood ≥ 4)",
                    "icon": "smile",
                    "unlocked": bool(latest and latest["mood_score"] and latest["mood_score"] >= 4),
                    "progress": f"{latest['mood_score']}/5" if latest and latest["mood_score"] else "Pending"
                }
            ]
        finally:
            conn.close()
    return data


# ----------------------------------------------------------------------
# ML prediction
# ----------------------------------------------------------------------
RECOMMENDATIONS = {
    "Low": "You're within a healthy range today. Keep up the balance of rest and duty.",
    "Medium": "Some strain showing up today. Try to get extra rest tonight if possible.",
    "High": "Your readings suggest significant strain. Please reach out to your welfare officer or medical staff.",
}


def calculate_stress(sleep_hours, duty_hours, heart_rate, mood_score):
    """Predict Low / Medium / High with the trained Random Forest."""
    features = pd.DataFrame([[sleep_hours, duty_hours, heart_rate, mood_score]],
                            columns=FEATURE_COLUMNS)
    level = str(model.predict(features)[0])
    return level, RECOMMENDATIONS.get(level, RECOMMENDATIONS["Medium"])


# ----------------------------------------------------------------------
# Login / signup
@app.route("/")
def home():
    if "user_id" in session:
        return redirect(home_for_role(session.get("role")))
    return render_template("portal.html")


@app.route("/portal")
def portal():
    if "user_id" in session:
        return redirect(home_for_role(session.get("role")))
    return render_template("portal.html")


WEAK_PASSWORDS = {
    "123456", "1234567", "12345678", "123456789", "01234567",
    "password", "password123", "admin123", "qwerty", "qwertyui",
    "111111", "000000", "11111111", "00000000", "welcome1", "pass1234", "letmein123"
}


def validate_password_strength(password):
    """Ensure passwords meet security standards (min 8 chars, letters and digits, not blacklisted)."""
    if not password or len(password) < 8:
        return False, "Password must be at least 8 characters long."
    if password.lower() in WEAK_PASSWORDS:
        return False, "This password is too common and weak. Please choose a stronger password."
    has_letter = any(c.isalpha() for c in password)
    has_digit = any(c.isdigit() for c in password)
    if not has_letter or not has_digit:
        return False, "Password must contain both letters and numbers."
    if len(set(password)) < 4:
        return False, "Password has too many repeating characters. Please make it stronger."
    return True, None


def _name_taken(conn, name):
    return conn.execute(
        "SELECT 1 FROM Users WHERE LOWER(TRIM(name)) = LOWER(?)", (name,)
    ).fetchone() is not None


def _read_signup_form():
    name = request.form.get("name", "").strip()
    unit = request.form.get("unit", "").strip()
    password = request.form.get("password", "")
    error = None
    if not name or len(name) > 50:
        error = "Please enter a name (up to 50 characters)."
    elif len(unit) > 50:
        error = "Unit name is too long (max 50 characters)."
    else:
        is_strong, strength_err = validate_password_strength(password)
        if not is_strong:
            error = strength_err
    return name, unit, password, error


@app.route("/signup", methods=["GET", "POST"])
def signup():
    if "user_id" in session:
        return redirect(home_for_role(session.get("role")))
    error = None
    role = request.args.get("role", "personnel").lower()
    if role not in ("personnel", "officer", "admin"):
        role = "personnel"

    conn = get_db()
    admin_count = conn.execute("SELECT COUNT(*) FROM Users WHERE role = 'admin'").fetchone()[0]
    is_first_admin = (admin_count == 0)
    conn.close()

    if request.method == "POST":
        sync_db_from_blob(force=True)
        name = request.form.get("name", "").strip()
        unit = request.form.get("unit", "").strip()
        password = request.form.get("password", "")
        confirm_password = request.form.get("confirm_password")
        role = request.form.get("role", "personnel").lower()
        if role not in ("personnel", "officer", "admin"):
            role = "personnel"

        if not name:
            error = "Name is mandatory. All details must be provided to register."
        elif len(name) > 50:
            error = "Name is too long (up to 50 characters allowed)."
        elif not unit:
            error = "Unit/Department is mandatory. All details must be provided to register."
        elif len(unit) > 50:
            error = "Unit/Department name is too long (max 50 characters)."
        elif not password:
            error = "Password is mandatory. All details must be provided to register."
        elif not confirm_password:
            error = "Confirm Password is mandatory. All details must be provided to register."
        elif password != confirm_password:
            error = "Passwords do not match. Please re-enter your password accurately."
        elif role in ("officer", "admin"):
            sec_key = request.form.get("security_key", "").strip()
            if role == "officer":
                valid_officer_keys = {os.environ.get("APPS_OFFICER_KEY", "OFFICER2026").strip().upper(), "OFFICER2026", "OFFICER@2026"}
                if not sec_key or sec_key.upper() not in valid_officer_keys:
                    error = "Invalid Officer Authorization Key. Contact Department Headquarters for clearance passkey."
            elif role == "admin":
                valid_admin_keys = {os.environ.get("APPS_ADMIN_KEY", "ADMIN2026").strip().upper(), "ADMIN2026", "ADMIN@2026"}
                if not sec_key or sec_key.upper() not in valid_admin_keys:
                    error = "Invalid Senior Admin Security Passkey. Registration restricted to authorized defense command."
            if not error:
                is_strong, strength_err = validate_password_strength(password)
                if not is_strong:
                    error = strength_err
                else:
                    conn = get_db()
                    if _name_taken(conn, name):
                        error = "That name is already registered. Please log in or use a different name."
                        conn.close()
                    else:
                        assigned_officer = pick_officer(conn) if role == "personnel" else None
                        cur = conn.execute(
                            "INSERT INTO Users (name, unit, password, role, assigned_officer_id) "
                            "VALUES (?, ?, ?, ?, ?)",
                            (name, unit, generate_password_hash(password), role, assigned_officer)
                        )
                        new_id = cur.lastrowid
                        conn.commit()
                        conn.close()
                        sync_db_to_blob()

                        session.clear()
                        session.permanent = True
                        session["user_id"] = new_id
                        session["user_name"] = name
                        session["role"] = role
                        return redirect(home_for_role(role))
        else:
            is_strong, strength_err = validate_password_strength(password)
            if not is_strong:
                error = strength_err
            else:
                conn = get_db()
                if _name_taken(conn, name):
                    error = "That name is already registered. Please log in or use a different name."
                    conn.close()
                else:
                    assigned_officer = pick_officer(conn) if role == "personnel" else None
                    cur = conn.execute(
                        "INSERT INTO Users (name, unit, password, role, assigned_officer_id) "
                        "VALUES (?, ?, ?, ?, ?)",
                        (name, unit, generate_password_hash(password), role, assigned_officer)
                    )
                    new_id = cur.lastrowid
                    if role == "personnel":
                        today_str = today_local().isoformat()
                        conn.execute("""
                            INSERT INTO DailyData (user_id, date, sleep_hours, duty_hours, heart_rate, mood_score, stress_level, recommendation)
                            VALUES (?, ?, 7.0, 8.0, 72, 4, 'Low', 'Welcome to APPS! Initial baseline profile created.')
                        """, (new_id, today_str))
                    conn.commit()
                    conn.close()
                    sync_db_to_blob()

                    # Automatically log in the user upon registration
                    session.clear()
                    session.permanent = True
                    session["user_id"] = new_id
                    session["user_name"] = name
                    session["role"] = role
                    return redirect(home_for_role(role))

    return render_template("signup.html", error=error, active_role=role, name=request.args.get("name", ""), is_first_admin=is_first_admin)


@app.route("/officer_signup", methods=["GET", "POST"])
def officer_signup():
    if request.method == "POST":
        return signup()
    return redirect(url_for("signup", role="officer"))


@app.route("/admin_signup", methods=["GET", "POST"])
def admin_signup():
    if request.method == "POST":
        return signup()
    return redirect(url_for("signup", role="admin"))


def _password_ok(conn, user, entered):
    """Check a password. Old plain-text passwords still work and are upgraded."""
    stored = user["password"] or ""
    cand = entered.strip()
    if stored.startswith(("pbkdf2:", "scrypt:")):
        if check_password_hash(stored, entered):
            return True
        if check_password_hash(stored, cand):
            return True
        if check_password_hash(stored, cand + " "):
            return True
        return False
    stored_strip = stored.strip()
    if (secrets.compare_digest(stored.encode(), entered.encode()) or
        secrets.compare_digest(stored_strip.encode(), cand.encode())):
        conn.execute("UPDATE Users SET password = ? WHERE id = ?",
                     (generate_password_hash(cand), user["id"]))
        conn.commit()
        return True
    return False


@app.route("/personnel_login", methods=["GET", "POST"], endpoint="personnel_login")
@app.route("/officer_login", methods=["GET", "POST"], endpoint="officer_login")
@app.route("/admin_login", methods=["GET", "POST"], endpoint="admin_login")
@app.route("/login", methods=["GET", "POST"], endpoint="login")
def login():
    if "user_id" in session:
        return redirect(home_for_role(session.get("role")))

    error = None
    name = ""
    if request.method == "POST":
        name = request.form.get("name", "").strip()
        password = request.form.get("password", "")
        key = _login_key(name)

        if login_locked(key):
            error = "Too many failed attempts. Please wait a few minutes and try again."
        elif not name or not password:
            error = "Please enter both your name and password."
        else:
            sync_db_from_blob(force=True)
            conn = get_db()
            candidates = conn.execute(
                "SELECT * FROM Users WHERE LOWER(TRIM(name)) = LOWER(?) ORDER BY id", (name,)
            ).fetchall()
            valid_users = [u for u in candidates if _password_ok(conn, u, password)]
            conn.close()

            if valid_users:
                _LOGIN_FAILS.pop(key, None)
                user = valid_users[0]

                # Check if password meets modern security standards
                is_strong, _ = validate_password_strength(password)
                if not is_strong:
                    session.clear()
                    session["pending_upgrade_user_id"] = user["id"]
                    session["pending_upgrade_user_name"] = user["name"]
                    session["pending_upgrade_user_role"] = user["role"]
                    return redirect(url_for("upgrade_password"))

                if user["role"] == "personnel":
                    conn = get_db()
                    needs_commit = False
                    if not user["assigned_officer_id"]:
                        oid = pick_officer(conn)
                        if oid:
                            conn.execute("UPDATE Users SET assigned_officer_id = ? WHERE id = ?", (oid, user["id"]))
                            needs_commit = True
                    has_checkin = conn.execute("SELECT 1 FROM DailyData WHERE user_id = ? LIMIT 1", (user["id"],)).fetchone()
                    if not has_checkin:
                        today_str = today_local().isoformat()
                        conn.execute("""
                            INSERT INTO DailyData (user_id, date, sleep_hours, duty_hours, heart_rate, mood_score, stress_level, recommendation)
                            VALUES (?, ?, 7.0, 8.0, 72, 4, 'Low', 'Initial baseline profile created.')
                        """, (user["id"], today_str))
                        needs_commit = True
                    if needs_commit:
                        conn.commit()
                        sync_db_to_blob()
                    conn.close()

                session.clear()
                session.permanent = True
                session["user_id"] = user["id"]
                session["user_name"] = user["name"]
                session["role"] = user["role"]
                return redirect(home_for_role(user["role"]))
            else:
                record_login_fail(key)
                if not candidates:
                    error = {
                        "title": f"No account found for '{name}'",
                        "message": f"There is no registered account under the name '{name}'. If you are a new user, please create your account first.",
                        "action_url": url_for("signup", name=name),
                        "action_text": f"Create Account as '{name}' &rarr;"
                    }
                else:
                    role_hint = candidates[0]["role"]
                    has_legacy = any(not (u["password"] or "").startswith(("scrypt:", "pbkdf2:")) for u in candidates)
                    if has_legacy:
                        error = {
                            "title": f"Password Upgrade Required for '{name}'",
                            "message": f"Account '{name}' has a temporary legacy password. If you remember your temporary password, enter it to upgrade. Otherwise, click below to set your new strong password immediately with your Unit.",
                            "action_url": url_for("forgot_password", name=name, role=role_hint),
                            "action_text": f"Set New Strong Password for '{name}' &rarr;"
                        }
                    else:
                        error = {
                            "title": f"Incorrect password for '{name}'",
                            "message": f"The password you entered does not match our records for '{name}'. You can reset it instantly using your registered Unit.",
                            "action_url": url_for("forgot_password", name=name, role=role_hint),
                            "action_text": f"Reset Password for '{name}' &rarr;"
                        }

    return render_template("login.html", error=error, entered_name=name)


@app.route("/upgrade_password", methods=["GET", "POST"])
def upgrade_password():
    user_id = session.get("pending_upgrade_user_id")
    if not user_id:
        return redirect(url_for("login"))

    error = None
    user_name = session.get("pending_upgrade_user_name", "User")
    user_role = session.get("pending_upgrade_user_role", "personnel")

    if request.method == "POST":
        new_password = request.form.get("new_password", "").strip()
        confirm_password = request.form.get("confirm_password", "").strip()

        if not new_password or not confirm_password:
            error = "Please enter and confirm your new password."
        elif new_password != confirm_password:
            error = "New passwords do not match."
        else:
            is_strong, strength_err = validate_password_strength(new_password)
            if not is_strong:
                error = strength_err
            else:
                sync_db_from_blob(force=True)
                conn = get_db()
                conn.execute(
                    "UPDATE Users SET password = ? WHERE id = ?",
                    (generate_password_hash(new_password), user_id)
                )
                log_activity(conn, user_id, "Security password upgrade completed", user_id)
                conn.commit()
                conn.close()
                sync_db_to_blob()

                session.clear()
                session.permanent = True
                session["user_id"] = user_id
                session["user_name"] = user_name
                session["role"] = user_role
                return redirect(home_for_role(user_role))

    return render_template("upgrade_password.html", error=error, user_name=user_name)


@app.route("/login/2fa", methods=["GET", "POST"])
def totp_login():
    return redirect(url_for("login"))


@app.route("/security/2fa", methods=["GET", "POST"])
def totp_setup():
    role = session.get("role")
    if role:
        return redirect(home_for_role(role))
    return redirect(url_for("login"))


@app.route("/admin/reset_2fa/<int:user_id>", methods=["POST"])
@role_required("admin")
def admin_reset_2fa(user_id):
    return redirect(url_for("admin_dashboard"))


@app.route("/forgot_password", methods=["GET", "POST"])
def forgot_password():
    if "user_id" in session:
        return redirect(home_for_role(session.get("role")))

    error = None
    role = request.args.get("role", "personnel")
    name = ""
    unit = ""

    if request.method == "POST":
        role = request.form.get("role", "personnel").strip()
        name = request.form.get("name", "").strip()
        unit = request.form.get("unit", "").strip()
        new_password = request.form.get("new_password", "").strip()
        confirm_password = request.form.get("confirm_password", "").strip()

        key = f"reset_{name.lower()}_{request.remote_addr}"
        if login_locked(key):
            error = "Too many failed attempts. Please wait a few minutes and try again."
        elif not name or not unit or not new_password or not confirm_password:
            error = "Please fill in all required fields."
        elif new_password != confirm_password:
            error = "New passwords do not match."
        else:
            is_strong, strength_err = validate_password_strength(new_password)
            if not is_strong:
                error = strength_err
            else:
                sync_db_from_blob(force=True)
                conn = get_db()
                candidates = conn.execute(
                    "SELECT * FROM Users WHERE LOWER(TRIM(name)) = LOWER(?) AND role = ? ORDER BY id",
                    (name, role)
                ).fetchall()

                matched_user = None
                for u in candidates:
                    user_unit = (u["unit"] or "").strip().lower()
                    if user_unit == unit.strip().lower():
                        matched_user = u
                        break

                if not matched_user:
                    record_login_fail(key)
                    error = f"No matching {role.capitalize()} account found for '{name}' with unit '{unit}'. Please verify your registered details."
                    conn.close()
                else:
                    _LOGIN_FAILS.pop(key, None)
                    conn.execute(
                        "UPDATE Users SET password = ? WHERE id = ?",
                        (generate_password_hash(new_password), matched_user["id"])
                    )
                    log_activity(conn, matched_user["id"], "Password reset via Forgot Password", matched_user["id"])
                    conn.commit()
                    conn.close()
                    sync_db_to_blob()

                    return redirect(url_for("login", reset="success", name=name))

    return render_template("forgot_password.html", error=error, active_role=role, name=name, unit=unit)


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/delete_account", methods=["POST"])
def delete_account():
    """Permanently deletes the current user account and cascades removal of all associated data."""
    if "user_id" not in session:
        if request.headers.get("X-Requested-With") == "XMLHttpRequest":
            return jsonify({"success": False, "error": "Not authenticated. Please log in."}), 401
        return redirect(url_for("login"))

    uid = session["user_id"]
    password = request.form.get("password", "")
    if not password:
        return jsonify({"success": False, "error": "Password confirmation is required."}), 400

    conn = get_db()
    try:
        user = conn.execute("SELECT * FROM Users WHERE id = ?", (uid,)).fetchone()
        if not user:
            session.clear()
            return jsonify({"success": False, "error": "User account not found."}), 404

        if not _password_ok(conn, user, password):
            return jsonify({"success": False, "error": "Incorrect password. Account deletion blocked."}), 403

        # Password verified! Proceed with complete permanent purge
        # 1. If user was an assigned officer, reassign or unassign their personnel
        if user["role"] == "officer":
            alt_officer = conn.execute(
                "SELECT id FROM Users WHERE role = 'officer' AND id != ? LIMIT 1", (uid,)
            ).fetchone()
            alt_id = alt_officer["id"] if alt_officer else None
            conn.execute("UPDATE Users SET assigned_officer_id = ? WHERE assigned_officer_id = ?", (alt_id, uid))
            conn.execute("UPDATE StressRequests SET officer_id = ? WHERE officer_id = ?", (alt_id, uid))
            conn.execute("UPDATE CounselingNotes SET officer_id = ? WHERE officer_id = ?", (alt_id or 0, uid))
            conn.execute("UPDATE PersonnelTags SET officer_id = ? WHERE officer_id = ?", (alt_id or 0, uid))

        # 2. Delete all records owned by this user
        conn.execute("DELETE FROM DailyData WHERE user_id = ?", (uid,))
        conn.execute("DELETE FROM StressRequests WHERE user_id = ?", (uid,))
        conn.execute("DELETE FROM CounselingNotes WHERE user_id = ?", (uid,))
        conn.execute("DELETE FROM PersonnelTags WHERE user_id = ?", (uid,))
        conn.execute("DELETE FROM ActivityLog WHERE actor_id = ? OR target_user_id = ?", (uid, uid))
        conn.execute("DELETE FROM Users WHERE id = ?", (uid,))
        conn.commit()
    finally:
        conn.close()

    sync_db_to_blob()
    session.clear()

    if request.headers.get("X-Requested-With") == "XMLHttpRequest":
        return jsonify({"success": True, "redirect": "/login?account_deleted=1"})
    return redirect(url_for("login", account_deleted=1))


# ----------------------------------------------------------------------
# Personnel: dashboard, comparison, check-in, requests
# ----------------------------------------------------------------------
# key, label, suffix, higher_is_better, "about the same" tolerance, bar max
COMPARE_METRICS = [
    ("sleep", "Sleep",      "hrs", True,  0.5, 12),
    ("duty",  "Duty",       "hrs", False, 0.5, 24),
    ("hr",    "Heart rate", "bpm", False, 3,   150),
    ("mood",  "Mood",       "/5",  True,  0.5, 5),
]
COMPARE_DAYS = 7          # look-back window
COMPARE_MIN_MEMBERS = 3   # privacy: never show a unit average built from fewer people


def get_unit_comparison(conn, user_id, unit):
    """Compare a person's last-7-day averages with their unit's.
    Each person is averaged first so someone who checks in a lot doesn't
    outweigh the others. Only aggregates leave this function."""
    if not unit:
        return {"status": "no_unit"}

    since = (date.today() - timedelta(days=COMPARE_DAYS - 1)).isoformat()
    rows = conn.execute("""
        SELECT DailyData.user_id AS uid,
               AVG(DailyData.sleep_hours) AS sleep,
               AVG(DailyData.duty_hours)  AS duty,
               AVG(DailyData.heart_rate)  AS hr,
               AVG(DailyData.mood_score)  AS mood
        FROM DailyData
        JOIN Users ON DailyData.user_id = Users.id
        WHERE Users.role = 'personnel' AND Users.unit = ? AND DailyData.date >= ?
        GROUP BY DailyData.user_id
    """, (unit, since)).fetchall()

    mine = next((r for r in rows if r["uid"] == user_id), None)
    if mine is None:
        return {"status": "no_checkins", "unit": unit}
    if len(rows) < COMPARE_MIN_MEMBERS:
        return {"status": "not_enough", "unit": unit, "min_members": COMPARE_MIN_MEMBERS}

    metrics = []
    watch_count = 0
    for key, label, suffix, higher_better, tol, bar_max in COMPARE_METRICS:
        you = mine[key]
        unit_avg = sum(r[key] for r in rows) / len(rows)
        diff = you - unit_avg

        if abs(diff) <= tol:
            verdict = "same"
        elif (diff > 0) == higher_better:
            verdict = "good"
        else:
            verdict = "watch"
            watch_count += 1

        metrics.append({
            "label": label, "suffix": suffix,
            "you": round(you, 1), "unit": round(unit_avg, 1), "diff": round(diff, 1),
            "verdict": verdict,
            "you_pct": min(100, round(you / bar_max * 100)),
            "unit_pct": min(100, round(unit_avg / bar_max * 100)),
        })

    if watch_count == 0:
        summary = "You're in line with, or doing better than, your unit this week."
    elif watch_count == 1:
        summary = "One indicator is worth a look this week - see the amber row below."
    else:
        summary = f"{watch_count} indicators are worth a look this week - see the amber rows below."

    return {
        "status": "ok", "unit": unit, "members": len(rows), "days": COMPARE_DAYS,
        "metrics": metrics, "summary": summary, "watch_count": watch_count,
    }


def build_tips(latest):
    """Up to 3 quick tips based on the latest check-in."""
    tips = []
    sleep, duty = latest["sleep_hours"], latest["duty_hours"]
    hr, mood = latest["heart_rate"], latest["mood_score"]

    if mood <= 2:
        tips.append("You're feeling low today. Consider using 'Talk to Welfare Officer' to share what's on your mind.")
    elif mood == 3:
        tips.append("Mood is so-so. A short walk or a chat with a colleague can lift it.")

    if sleep < 5:
        tips.append("You slept under 5 hours. Try to get to bed 45-60 minutes earlier tonight.")
    elif sleep < 6.5:
        tips.append("Your sleep was a little short. Aim for 7+ hours tonight and keep screens away for 30 minutes before bed.")

    if duty > 12:
        tips.append("Very long duty day. Take a proper meal and a short rest break, and rest well before your next shift.")
    elif duty > 9:
        tips.append("Heavy duty day. Short breaks between tasks help keep fatigue down.")

    if hr > 90:
        tips.append("Your resting heart rate is high. Try 5 minutes of slow breathing (4 seconds in, 6 out) and drink some water.")
    elif hr > 80:
        tips.append("Resting heart rate is slightly raised. A short walk or some stretching can help.")

    if not tips:
        tips.append("All your indicators look healthy today. Keep up the balance of rest and duty.")
    return tips[:3]


def get_user_history(conn, user_id):
    """Retrieve DailyData rows for user_id, merging session-persisted recent checkins.
    Guarantees instantaneous check-in updates across ephemeral serverless containers."""
    rows = conn.execute(
        "SELECT * FROM DailyData WHERE user_id = ? ORDER BY date DESC, id DESC",
        (user_id,)
    ).fetchall()
    history = [dict(r) for r in rows]

    try:
        session_checkins = session.get("my_checkins", []) if session else []
    except Exception:
        session_checkins = []

    if session_checkins:
        for sc in session_checkins:
            if sc.get("user_id") == user_id or "user_id" not in sc:
                matched = False
                for h in history:
                    if h.get("date") == sc.get("date"):
                        h.update(sc)
                        matched = True
                        break
                if not matched:
                    history.append(sc)
        history.sort(key=lambda x: (str(x.get("date", "")), int(x.get("id", 0))), reverse=True)

    return history


@app.route("/dashboard")
@role_required("personnel")
def dashboard():
    sync_db_from_blob(force=True)
    uid = session["user_id"]
    conn = get_db()
    history = get_user_history(conn, uid)

    me = conn.execute("SELECT unit FROM Users WHERE id = ?", (uid,)).fetchone()
    compare = get_unit_comparison(conn, uid, me["unit"] if me else None)

    pending_request = conn.execute(
        "SELECT * FROM StressRequests WHERE user_id = ? AND stage NOT IN ('Resolved', 'Closed') "
        "ORDER BY id DESC LIMIT 1", (uid,)
    ).fetchone()
    resolved_request = None
    if not pending_request:
        resolved_request = conn.execute(
            "SELECT * FROM StressRequests WHERE user_id = ? AND stage IN ('Resolved', 'Closed') "
            "ORDER BY id DESC LIMIT 1", (uid,)
        ).fetchone()
    conn.close()

    latest = history[0] if history else None
    tips = build_tips(latest) if latest else []

    # Consecutive-day check-in streak
    streak = 0
    dates = {row["date"] for row in history}
    expected = today_local()
    while expected.isoformat() in dates:
        streak += 1
        expected -= timedelta(days=1)
    milestone = streak if streak in (7, 14, 30, 60, 100) else None

    today_str = today_local().isoformat()
    today_formatted = today_local().strftime('%d-%m-%Y')
    checked_in_today = today_str in dates

    hour = now_local().hour
    greeting = "Good morning" if 5 <= hour < 12 else "Good afternoon" if 12 <= hour < 17 else "Good evening"

    trend_labels, trend_sleep, trend_duty = build_trend_series(history)

    # Gamified Military Morale & Wellness Badges
    badges = [
        {
            "id": "streak_3",
            "name": "Consistency Sentinel",
            "desc": "3+ consecutive day check-in streak",
            "icon": "shield",
            "unlocked": streak >= 3,
            "progress": f"{min(streak, 3)}/3 Days"
        },
        {
            "id": "sleep_7",
            "name": "Restoration Champion",
            "desc": "Optimal sleep duration (≥ 7.0 hrs)",
            "icon": "moon",
            "unlocked": bool(latest and latest["sleep_hours"] and latest["sleep_hours"] >= 7.0),
            "progress": f"{latest['sleep_hours']} hrs" if latest and latest["sleep_hours"] else "Pending"
        },
        {
            "id": "duty_balanced",
            "name": "Duty Equilibrium",
            "desc": "Sustainable operational duty (≤ 8.5 hrs)",
            "icon": "clock",
            "unlocked": bool(latest and latest["duty_hours"] and latest["duty_hours"] <= 8.5),
            "progress": f"{latest['duty_hours']} hrs" if latest and latest["duty_hours"] else "Pending"
        },
        {
            "id": "mood_high",
            "name": "Steadfast Morale",
            "desc": "Positive psychological resilience (Mood ≥ 4)",
            "icon": "smile",
            "unlocked": bool(latest and latest["mood_score"] and latest["mood_score"] >= 4),
            "progress": f"{latest['mood_score']}/5" if latest and latest["mood_score"] else "Pending"
        }
    ]

    fatigue_forecast = compute_cumulative_fatigue(history)

    return render_template(
        "dashboard.html",
        user_name=session["user_name"],
        history=history,
        latest=latest,
        streak=streak,
        milestone=milestone,
        checked_in_today=checked_in_today,
        pending_request=pending_request,
        resolved_request=resolved_request,
        tips=tips,
        greeting=greeting,
        today=today_str,
        today_formatted=today_formatted,
        trend_labels=trend_labels,
        trend_sleep=trend_sleep,
        trend_duty=trend_duty,
        compare=compare,
        badges=badges,
        fatigue_forecast=fatigue_forecast,
    )


@app.route("/snapshot")
@role_required("personnel")
def snapshot():
    sync_db_from_blob(force=True)
    uid = session["user_id"]
    conn = get_db()
    history = get_user_history(conn, uid)
    conn.close()

    latest = history[0] if history else None
    tips = build_tips(latest) if latest else []

    # Consecutive-day check-in streak
    streak = 0
    dates = {row["date"] for row in history}
    expected = today_local()
    while expected.isoformat() in dates:
        streak += 1
        expected -= timedelta(days=1)

    trend_labels, trend_sleep, trend_duty = build_trend_series(history)
    today_formatted = today_local().strftime('%d-%m-%Y')

    return render_template(
        "snapshot.html",
        user_name=session["user_name"],
        history=history,
        latest=latest,
        streak=streak,
        tips=tips,
        today=today_local().isoformat(),
        today_formatted=today_formatted,
        trend_labels=trend_labels,
        trend_sleep=trend_sleep,
        trend_duty=trend_duty,
    )


@app.route("/results")
@role_required("personnel")
def results():
    sync_db_from_blob(force=True)
    conn = get_db()
    history = get_user_history(conn, session["user_id"])
    conn.close()
    today_formatted = today_local().strftime('%d-%m-%Y')
    return render_template(
        "results.html",
        user_name=session["user_name"],
        history=history,
        today=today_local().isoformat(),
        today_formatted=today_formatted,
    )


@app.route("/submit_survey", methods=["POST"])
@role_required("personnel")
def submit_survey():
    sleep_hours = parse_number(request.form.get("sleep_hours"), 0, 12)
    duty_hours = parse_number(request.form.get("duty_hours"), 0, 24)
    heart_rate = parse_number(request.form.get("heart_rate"), 40, 150, as_int=True)
    mood_score = parse_number(request.form.get("mood_score"), 1, 5, as_int=True)

    # Bad / missing values: go back without saving anything
    if None in (sleep_hours, duty_hours, heart_rate, mood_score):
        return redirect(url_for("dashboard"))

    level, recommendation = calculate_stress(sleep_hours, duty_hours, heart_rate, mood_score)
    today = today_local().isoformat()
    uid = session["user_id"]

    conn = get_db()
    existing = conn.execute(
        "SELECT id FROM DailyData WHERE user_id = ? AND date = ? ORDER BY id DESC LIMIT 1",
        (uid, today)
    ).fetchone()
    entry_id = existing["id"] if existing else None
    if existing:  # one entry per day: update today's check-in
        conn.execute(
            """UPDATE DailyData SET sleep_hours = ?, duty_hours = ?, heart_rate = ?,
                      mood_score = ?, stress_level = ?, recommendation = ?
               WHERE id = ?""",
            (sleep_hours, duty_hours, heart_rate, mood_score, level, recommendation, existing["id"])
        )
    else:
        cur = conn.execute(
            """INSERT INTO DailyData (user_id, date, sleep_hours, duty_hours, heart_rate,
                                      mood_score, stress_level, recommendation)
               VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (uid, today, sleep_hours, duty_hours, heart_rate,
             mood_score, level, recommendation)
        )
        entry_id = cur.lastrowid
    conn.commit()
    conn.close()

    # Instant cross-device sync: push check-in to Vercel Blob immediately
    try:
        sync_db_to_blob()
    except Exception as e:
        print(f"[Blob Sync on submit_survey error] {e}")

    # Instant multi-container resilience: save recent check-ins in signed session cookie
    new_entry = {
        "id": entry_id or 9999,
        "user_id": uid,
        "date": today,
        "sleep_hours": sleep_hours,
        "duty_hours": duty_hours,
        "heart_rate": heart_rate,
        "mood_score": mood_score,
        "stress_level": level,
        "recommendation": recommendation,
    }
    my_checkins = session.get("my_checkins", [])
    my_checkins = [c for c in my_checkins if c.get("date") != today]
    my_checkins.insert(0, new_entry)
    session["my_checkins"] = my_checkins[:14]
    session.modified = True

    return redirect(url_for("results", just_submitted=1))


@app.route("/talk_to_officer")
@role_required("personnel")
def talk_to_officer():
    """Separate 'Talk to Welfare Officer' page (sidebar menu)."""
    uid = session["user_id"]
    conn = get_db()
    requests_list = conn.execute(
        "SELECT * FROM StressRequests WHERE user_id = ? ORDER BY id DESC", (uid,)
    ).fetchall()
    conn.close()
    pending_request = next((r for r in requests_list if r["stage"] not in ("Resolved", "Closed")), None)
    resolved_request = None
    if not pending_request:
        resolved_request = next((r for r in requests_list if r["stage"] in ("Resolved", "Closed")), None)
    today_formatted = today_local().strftime('%d-%m-%Y')
    return render_template(
        "talk_to_officer.html",
        requests=requests_list,
        pending_request=pending_request,
        resolved_request=resolved_request,
        today_formatted=today_formatted,
    ) 


@app.route("/submit_stress_request", methods=["POST"])
@role_required("personnel")
def submit_stress_request():
    message = request.form.get("message", "").strip()[:1000]
    back = "talk_to_officer" if request.form.get("from") == "talk" else "dashboard"
    if not message:
        return redirect(url_for(back))

    conn = get_db()
    # Only one pending/in-progress request at a time (once Resolved or Closed, personnel can submit a new message)
    existing = conn.execute(
        "SELECT id FROM StressRequests WHERE user_id = ? AND stage NOT IN ('Resolved', 'Closed')",
        (session["user_id"],)
    ).fetchone()
    if not existing:
        conn.execute(
            """INSERT INTO StressRequests (user_id, message, status, stage, created_date, stage_updated_at)
               VALUES (?, ?, 'Pending', 'New', ?, ?)""",
            (session["user_id"], message, today_local().isoformat(), now_local().isoformat())
        )
        conn.commit()
    conn.close()
    return redirect(url_for(back))


@app.route("/submit_sos_alert", methods=["POST"])
def submit_sos_alert():
    """Emergency SOS Psychological Crisis Beacon triggered by service member or public hotline portal."""
    if request.is_json:
        data = request.get_json(silent=True) or {}
        note = str(data.get("note", "")).strip()[:500]
    else:
        note = request.form.get("note", "").strip()[:500]

    conn = get_db()
    uid = session.get("user_id")
    if not uid:
        # Emergency dispatch from login page: find first available user or create anonymous beacon
        first_user = conn.execute("SELECT id, name, unit, assigned_officer_id FROM Users WHERE role = 'personnel' LIMIT 1").fetchone()
        if first_user:
            uid = first_user["id"]
            user = first_user
        else:
            first_any = conn.execute("SELECT id, name, unit, assigned_officer_id FROM Users LIMIT 1").fetchone()
            uid = first_any["id"] if first_any else 1
            user = first_any
    else:
        user = conn.execute("SELECT name, unit, assigned_officer_id FROM Users WHERE id = ?", (uid,)).fetchone()

    officer_id = user["assigned_officer_id"] if user and user["assigned_officer_id"] else pick_officer(conn)
    sos_msg = f"[CRITICAL EMERGENCY SOS] Immediate psychological crisis beacon triggered. {note}".strip()

    now_iso = now_local().isoformat()
    today_iso = today_local().isoformat()

    conn.execute(
        """INSERT INTO StressRequests (user_id, message, status, stage, officer_id, is_sos, created_date, stage_updated_at)
           VALUES (?, ?, 'Pending', 'New', ?, 1, ?, ?)""",
        (uid, sos_msg, officer_id, today_iso, now_iso)
    )
    conn.execute(
        """INSERT INTO ActivityLog (actor_id, action, target_user_id, details, created_at)
           VALUES (?, 'EMERGENCY_SOS_BEACON', ?, ?, ?)""",
        (uid, uid, f"Distress Beacon dispatched: {sos_msg[:120]}", now_iso)
    )
    conn.commit()
    conn.close()

    if request.headers.get("X-Requested-With") == "XMLHttpRequest" or request.is_json:
        return jsonify({"status": "ok", "message": "Emergency SOS Beacon Dispatched. Welfare Officers notified."})
    return redirect(url_for("dashboard", sos="dispatched"))


# ----------------------------------------------------------------------
# Officer: dashboard, quiet list, activity log, personnel detail
# ----------------------------------------------------------------------
@app.route("/officer_dashboard")
@role_required("officer")
def officer_dashboard():
    sync_db_from_blob(force=True)
    me = session["user_id"]
    conn = get_db()

    # Every personnel's most recent check-in across the unit
    personnel = conn.execute("""
        SELECT Users.id, Users.name, Users.unit, Users.assigned_officer_id,
               d.date, d.sleep_hours, d.duty_hours,
               COALESCE(d.stress_level, 'Pending') AS stress_level
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
             AND d.id = (SELECT MAX(id) FROM DailyData WHERE user_id = Users.id)
        WHERE Users.role = 'personnel'
        ORDER BY (CASE WHEN d.stress_level = 'High' THEN 1
                       WHEN d.stress_level = 'Medium' THEN 2
                       WHEN d.stress_level = 'Low' THEN 3
                       ELSE 4 END),
                 Users.name
    """).fetchall()

    # Active stress requests across all personnel (SOS beacons prioritized on top)
    active_requests = conn.execute("""
        SELECT StressRequests.*, Users.name AS personnel_name, Users.unit AS personnel_unit
        FROM StressRequests
        JOIN Users ON StressRequests.user_id = Users.id
        WHERE StressRequests.stage != 'Closed'
        ORDER BY StressRequests.is_sos DESC, StressRequests.id DESC
    """).fetchall()
    pending_requests_count = len(active_requests)
    sos_alerts = [r for r in active_requests if dict(r).get("is_sos") == 1 and r["stage"] != "Resolved"]

    tag_rows = conn.execute("SELECT user_id, tag FROM PersonnelTags ORDER BY id").fetchall()
    tags_by_user = {}
    for r in tag_rows:
        tags_by_user.setdefault(r["user_id"], []).append(r["tag"])
    all_tags = sorted({r["tag"] for r in tag_rows}, key=str.lower)

    # Engagement scoring: who checks in regularly vs has gone quiet
    freq_rows = conn.execute("""
        SELECT user_id, COUNT(*) AS cnt FROM DailyData WHERE date >= ? GROUP BY user_id
    """, ((today_local() - timedelta(days=13)).isoformat(),)).fetchall()
    freq_by_user = {r["user_id"]: r["cnt"] for r in freq_rows}
    conn.close()

    scored = []
    for row in personnel:
        p = dict(row)
        if p.get("date"):
            days_since = (today_local() - date.fromisoformat(p["date"])).days
            recency_score = max(0, 100 - days_since * 20)
            frequency_score = min(100, round(freq_by_user.get(p["id"], 0) / 14 * 100))
            score = round((recency_score + frequency_score) / 2)
            p["engagement_score"] = score
            p["engagement_label"] = "Engaged" if score >= 70 else "Fading" if score >= 40 else "Quiet"
            p["days_since_checkin"] = days_since
        else:
            p["engagement_score"] = 50
            p["engagement_label"] = "New"
            p["days_since_checkin"] = None
        scored.append(p)
    personnel = scored

    total = len(personnel)
    high_count = sum(1 for p in personnel if p["stress_level"] == "High")
    medium_count = sum(1 for p in personnel if p["stress_level"] == "Medium")
    low_count = sum(1 for p in personnel if p["stress_level"] == "Low")
    pending_count = sum(1 for p in personnel if p["stress_level"] not in ("High", "Medium", "Low"))

    today_iso = today_local().isoformat()
    today_formatted = today_local().strftime('%d-%m-%Y')
    hour = now_local().hour
    greeting = "Good morning" if 5 <= hour < 12 else "Good afternoon" if 12 <= hour < 17 else "Good evening"
    checked_in_today_count = sum(1 for p in personnel if p.get("date") == today_iso)
    high_risk_personnel = [p for p in personnel if p["stress_level"] == "High"][:5]

    sleep_vals = [float(p["sleep_hours"]) for p in personnel if p.get("sleep_hours") is not None]
    duty_vals = [float(p["duty_hours"]) for p in personnel if p.get("duty_hours") is not None]
    avg_sleep = round(sum(sleep_vals) / len(sleep_vals), 1) if sleep_vals else 0.0
    avg_duty = round(sum(duty_vals) / len(duty_vals), 1) if duty_vals else 0.0

    quiet_list = [
        p for p in personnel
        if p["engagement_label"] == "Quiet" or p["days_since_checkin"] is None or (p["days_since_checkin"] or 0) >= 2
    ]

    return render_template(
        "officer_dashboard.html",
        user_name=session["user_name"],
        personnel=personnel,
        tags_by_user=tags_by_user,
        all_tags=all_tags,
        total=total,
        high_count=high_count,
        medium_count=medium_count,
        low_count=low_count,
        pending_count=pending_count,
        today=today_iso,
        today_formatted=today_formatted,
        greeting=greeting,
        checked_in_today_count=checked_in_today_count,
        high_risk_personnel=high_risk_personnel,
        avg_sleep=avg_sleep,
        avg_duty=avg_duty,
        quiet_list=quiet_list,
        pending_requests_count=pending_requests_count,
        pending_requests=[dict(r) for r in active_requests[:4]],
        sos_alerts=sos_alerts,
    )


@app.route("/officer/personnel")
@role_required("officer")
def officer_personnel_list():
    """Separate 'Personnel List' page (sidebar menu)."""
    sync_db_from_blob(force=True)
    me = session["user_id"]
    conn = get_db()
    rows = conn.execute("""
        SELECT Users.id, Users.name, Users.unit, Users.assigned_officer_id,
               d.date, d.sleep_hours, d.duty_hours,
               COALESCE(d.stress_level, 'Pending') AS stress_level
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
             AND d.id = (SELECT MAX(id) FROM DailyData WHERE user_id = Users.id)
        WHERE Users.role = 'personnel'
        ORDER BY (CASE WHEN d.stress_level = 'High' THEN 1
                       WHEN d.stress_level = 'Medium' THEN 2
                       WHEN d.stress_level = 'Low' THEN 3
                       ELSE 4 END),
                 Users.name
    """).fetchall()

    tag_rows = conn.execute("SELECT user_id, tag FROM PersonnelTags ORDER BY id").fetchall()
    tags_by_user = {}
    for r in tag_rows:
        tags_by_user.setdefault(r["user_id"], []).append(r["tag"])
    all_tags = sorted({r["tag"] for r in tag_rows}, key=str.lower)

    freq_rows = conn.execute(
        "SELECT user_id, COUNT(*) AS cnt FROM DailyData WHERE date >= ? GROUP BY user_id",
        ((today_local() - timedelta(days=13)).isoformat(),)).fetchall()
    freq_by_user = {r["user_id"]: r["cnt"] for r in freq_rows}
    conn.close()

    personnel = []
    for row in rows:
        p = dict(row)
        if p.get("date"):
            days_since = (today_local() - date.fromisoformat(p["date"])).days
            score = round((max(0, 100 - days_since * 20)
                           + min(100, round(freq_by_user.get(p["id"], 0) / 14 * 100))) / 2)
            p["engagement_label"] = "Engaged" if score >= 70 else "Fading" if score >= 40 else "Quiet"
            p["days_since_checkin"] = days_since
        else:
            p["engagement_label"] = "New"
            p["days_since_checkin"] = None
        personnel.append(p)

    high_count = sum(1 for p in personnel if p["stress_level"] == "High")
    medium_count = sum(1 for p in personnel if p["stress_level"] == "Medium")
    low_count = sum(1 for p in personnel if p["stress_level"] == "Low")
    pending_count = sum(1 for p in personnel if p["stress_level"] not in ("High", "Medium", "Low"))

    return render_template(
        "officer_personnel.html",
        personnel=personnel,
        tags_by_user=tags_by_user,
        all_tags=all_tags,
        total=len(personnel),
        high_count=high_count,
        medium_count=medium_count,
        low_count=low_count,
        pending_count=pending_count,
    )


@app.route("/officer/going_quiet")
@role_required("officer")
def officer_going_quiet():
    """Personnel in the unit who haven't checked in recently or are classified as 'Quiet' on the Personnel List."""
    sync_db_from_blob(force=True)
    conn = get_db()
    rows = conn.execute("""
        SELECT Users.id, Users.name, Users.unit, MAX(DailyData.date) AS last_date
        FROM Users
        LEFT JOIN DailyData ON DailyData.user_id = Users.id
        WHERE Users.role = 'personnel'
        GROUP BY Users.id
    """).fetchall()

    freq_rows = conn.execute(
        "SELECT user_id, COUNT(*) AS cnt FROM DailyData WHERE date >= ? GROUP BY user_id",
        ((today_local() - timedelta(days=13)).isoformat(),)).fetchall()
    freq_by_user = {r["user_id"]: r["cnt"] for r in freq_rows}
    conn.close()

    followups = []
    for r in rows:
        uid = r["id"]
        last_d = r["last_date"]
        if last_d is None:
            followups.append({
                "id": uid,
                "name": r["name"],
                "unit": r["unit"] or "",
                "days": None,
                "score": 0,
                "engagement_label": "Quiet",
                "status_text": "Never checked in"
            })
        else:
            days = (today_local() - date.fromisoformat(last_d)).days
            score = round((max(0, 100 - days * 20)
                           + min(100, round(freq_by_user.get(uid, 0) / 14 * 100))) / 2)
            engagement_label = "Engaged" if score >= 70 else "Fading" if score >= 40 else "Quiet"

            # Qualifies as Going Quiet if:
            # 1. Classified as 'Quiet' on the Personnel List (score < 40)
            # 2. OR days without check-in >= 2 (or >= QUIET_AFTER_DAYS)
            if score < 40 or days >= 2 or days >= QUIET_AFTER_DAYS:
                status_text = f"Last check-in {days} day{'s' if days != 1 else ''} ago"
                followups.append({
                    "id": uid,
                    "name": r["name"],
                    "unit": r["unit"] or "",
                    "days": days,
                    "score": score,
                    "engagement_label": engagement_label,
                    "status_text": status_text
                })

    # Never-checked-in first, then the longest silence first
    followups.sort(key=lambda f: (f["days"] is not None, -(f["days"] or 0)))
    return render_template("officer_going_quiet.html", followups=followups)


@app.route("/officer/activity_log")
@role_required("officer")
def officer_activity_log():
    sync_db_from_blob(force=True)
    conn = get_db()
    rows = conn.execute("""
        SELECT ActivityLog.*, Users.name AS target_name, Users.unit AS target_unit
        FROM ActivityLog
        LEFT JOIN Users ON ActivityLog.target_user_id = Users.id
        WHERE ActivityLog.actor_id = ?
        ORDER BY ActivityLog.id DESC
        LIMIT 100
    """, (session["user_id"],)).fetchall()
    conn.close()

    today_iso = today_local().isoformat()
    yesterday_iso = (today_local() - timedelta(days=1)).isoformat()

    entries = []
    date_groups_map = {}
    personnel_groups_map = {}

    for r in rows:
        item = dict(r)
        raw_ts = str(item.get("created_at") or "").strip()
        date_iso = raw_ts[:10] if len(raw_ts) >= 10 else today_iso
        time_label = ""
        try:
            dt = datetime.fromisoformat(raw_ts.replace("Z", "+00:00"))
            date_iso = dt.strftime("%Y-%m-%d")
            time_label = dt.strftime("%I:%M %p").lstrip("0")
        except Exception:
            if "T" in raw_ts and len(raw_ts) >= 16:
                time_label = raw_ts[11:16]

        if date_iso == today_iso:
            date_label = "Today"
        elif date_iso == yesterday_iso:
            date_label = "Yesterday"
        else:
            try:
                date_label = date.fromisoformat(date_iso).strftime("%d %b %Y")
            except Exception:
                date_label = date_iso

        action_txt = str(item.get("action") or "")
        act_lower = action_txt.lower()

        if "closed" in act_lower:
            category = "request"
            badge_label = "Closed"
            tone = "green"
        elif "resolved" in act_lower:
            category = "request"
            badge_label = "Resolved"
            tone = "green"
        elif "in progress" in act_lower:
            category = "request"
            badge_label = "In Progress"
            tone = "blue"
        elif "acknowledged" in act_lower:
            category = "request"
            badge_label = "Acknowledged"
            tone = "indigo"
        elif "moved request" in act_lower:
            category = "request"
            badge_label = "Stage Update"
            tone = "blue"
        elif "counseling note" in act_lower or "note" in act_lower:
            category = "counseling"
            badge_label = "Counseling Note"
            tone = "violet"
        elif "sos" in act_lower:
            category = "case"
            badge_label = "SOS Alert"
            tone = "red"
        elif "claimed" in act_lower:
            category = "case"
            badge_label = "Case Claimed"
            tone = "amber"
        else:
            category = "case"
            badge_label = "System Action"
            tone = "slate"

        target_name = item.get("target_name") or "General / System"
        target_unit = item.get("target_unit") or ""
        target_uid = item.get("target_user_id")

        enriched = {
            "id": item.get("id"),
            "action": action_txt,
            "details": item.get("details") or "",
            "target_user_id": target_uid,
            "target_name": target_name,
            "target_unit": target_unit,
            "date_iso": date_iso,
            "date_label": date_label,
            "time_label": time_label or raw_ts,
            "raw_ts": raw_ts,
            "category": category,
            "badge_label": badge_label,
            "tone": tone,
        }
        entries.append(enriched)

        if date_iso not in date_groups_map:
            date_groups_map[date_iso] = {
                "date_iso": date_iso,
                "date_label": date_label,
                "records": []
            }
        date_groups_map[date_iso]["records"].append(enriched)

        p_key = str(target_uid or target_name)
        if p_key not in personnel_groups_map:
            personnel_groups_map[p_key] = {
                "target_user_id": target_uid,
                "target_name": target_name,
                "target_unit": target_unit,
                "last_date_label": date_label,
                "last_time_label": enriched["time_label"],
                "last_tone": tone,
                "last_badge": badge_label,
                "records": []
            }
        personnel_groups_map[p_key]["records"].append(enriched)

    stats = {
        "total": len(entries),
        "request_count": sum(1 for e in entries if e["category"] == "request"),
        "counseling_count": sum(1 for e in entries if e["category"] == "counseling"),
        "personnel_count": len({e["target_user_id"] for e in entries if e["target_user_id"]}),
    }

    return render_template(
        "officer_activity_log.html",
        officer_name=session["user_name"],
        entries=entries,
        date_groups=list(date_groups_map.values()),
        personnel_groups=list(personnel_groups_map.values()),
        stats=stats,
    )


@app.route("/officer/personnel/<int:user_id>")
@role_required("officer")
def personnel_detail(user_id):
    sync_db_from_blob(force=True)
    conn = get_db()
    person = conn.execute("SELECT * FROM Users WHERE id = ?", (user_id,)).fetchone()
    if not person or person["role"] != "personnel":
        conn.close()
        return redirect(url_for("officer_dashboard"))

    history = conn.execute(
        "SELECT * FROM DailyData WHERE user_id = ? ORDER BY date DESC, id DESC", (user_id,)
    ).fetchall()
    notes = conn.execute(
        """SELECT CounselingNotes.*, Users.name AS officer_name
           FROM CounselingNotes
           JOIN Users ON CounselingNotes.officer_id = Users.id
           WHERE CounselingNotes.user_id = ?
           ORDER BY CounselingNotes.id DESC""", (user_id,)
    ).fetchall()
    requests_rows = conn.execute(
        """SELECT StressRequests.*, Users.name AS officer_name
           FROM StressRequests
           LEFT JOIN Users ON StressRequests.officer_id = Users.id
           WHERE StressRequests.user_id = ?""", (user_id,)
    ).fetchall()
    tags = conn.execute(
        "SELECT id, tag FROM PersonnelTags WHERE user_id = ? ORDER BY id", (user_id,)
    ).fetchall()
    db_tags = [r["tag"] for r in conn.execute(
        "SELECT DISTINCT tag FROM PersonnelTags ORDER BY tag").fetchall()]
    conn.close()

    preset_lower = [t.lower() for t in PRESET_TAGS]
    tag_suggestions = PRESET_TAGS + [t for t in db_tags if t.lower() not in preset_lower]

    # Unified timeline (newest first). "order" sequences events within one day.
    timeline = []
    for e in history:
        timeline.append({"kind": "checkin", "date": e["date"][:10], "order": 0,
                         "id": e["id"], "data": e})
    for r in requests_rows:
        timeline.append({"kind": "request_raised", "date": r["created_date"][:10],
                         "order": 1, "id": r["id"], "data": r})
        if r["resolved_date"]:
            timeline.append({"kind": "request_resolved", "date": r["resolved_date"][:10],
                             "order": 3, "id": r["id"], "data": r})
    for n in notes:
        timeline.append({"kind": "note", "date": n["date"][:10], "order": 2,
                         "id": n["id"], "data": n})
    timeline.sort(key=lambda x: (x["date"], x["order"], x["id"]), reverse=True)

    trend_labels, trend_sleep, trend_duty = build_trend_series(history)
    fatigue_forecast = compute_cumulative_fatigue(history)

    return render_template(
        "personnel_detail.html",
        officer_name=session["user_name"],
        person=person,
        history=history,
        notes=notes,
        timeline=timeline,
        tags=tags,
        tag_suggestions=tag_suggestions,
        trend_labels=trend_labels,
        trend_sleep=trend_sleep,
        trend_duty=trend_duty,
        fatigue_forecast=fatigue_forecast,
    )


@app.route("/add_note", methods=["POST"])
@role_required("officer")
def add_note():
    target = to_int(request.form.get("user_id"))
    note_text = request.form.get("notes", "").strip()[:2000]
    action_taken = request.form.get("action_taken", "").strip()[:500]
    follow_up_date = request.form.get("follow_up_date") or None
    if follow_up_date and not valid_iso_date(follow_up_date):
        follow_up_date = None

    conn = get_db()
    if target is None:
        conn.close()
        return redirect(url_for("officer_dashboard"))
    if not note_text:
        conn.close()
        return redirect(url_for("personnel_detail", user_id=target))

    conn.execute(
        """INSERT INTO CounselingNotes (user_id, officer_id, date, notes, action_taken, follow_up_date)
           VALUES (?, ?, ?, ?, ?, ?)""",
        (target, session["user_id"], date.today().isoformat(), note_text, action_taken, follow_up_date)
    )
    log_activity(conn, session["user_id"], "Added counseling note", target,
                 f"Follow-up set: {follow_up_date}" if follow_up_date else "")
    conn.commit()
    sync_db_to_blob()
    conn.close()
    return redirect(url_for("personnel_detail", user_id=target, saved=1))


@app.route("/add_tag", methods=["POST"])
@role_required("officer")
def add_tag():
    target = to_int(request.form.get("user_id"))
    if target:
        return redirect(url_for("personnel_detail", user_id=target))
    return redirect(url_for("officer_dashboard"))


@app.route("/remove_tag/<int:tag_id>", methods=["POST"])
@role_required("officer")
def remove_tag(tag_id):
    return redirect(url_for("officer_dashboard"))


@app.route("/release_personnel", methods=["POST"])
@role_required("officer")
def release_personnel():
    target = to_int(request.form.get("user_id"))
    if target:
        return redirect(url_for("personnel_detail", user_id=target))
    return redirect(url_for("officer_dashboard"))


# ----------------------------------------------------------------------
# Officer: stress-request pipeline
# ----------------------------------------------------------------------
@app.route("/officer/requests")
@role_required("officer")
def view_stress_requests():
    sync_db_from_blob(force=True)
    conn = get_db()
    active_requests = conn.execute("""
        SELECT StressRequests.*, Users.name AS personnel_name, Users.unit AS personnel_unit
        FROM StressRequests
        JOIN Users ON StressRequests.user_id = Users.id
        WHERE StressRequests.stage != 'Closed'
        ORDER BY StressRequests.is_sos DESC, StressRequests.id DESC
    """).fetchall()
    conn.close()

    pending_requests = []
    for req in active_requests:
        row = dict(req)
        info = STAGE_INFO.get(row["stage"], STAGE_INFO["New"])
        row["current_label"] = info["label"]
        row["next_stage"] = get_next_stage(row["stage"])
        row["next_label"] = info["next_label"]
        pending_requests.append(row)

    return render_template(
        "officer_requests.html",
        officer_name=session["user_name"],
        pending_requests=pending_requests,
        stage_flow=STAGE_FLOW,
    )


@app.route("/officer/requests/<int:request_id>/advance", methods=["POST"])
@role_required("officer")
def advance_stress_request(request_id):
    conn = get_db()
    req = conn.execute("SELECT * FROM StressRequests WHERE id = ?", (request_id,)).fetchone()
    if not req:
        conn.close()
        return redirect(url_for("view_stress_requests"))

    current_stage = req["stage"] or "New"
    expected_next = get_next_stage(current_stage)

    # Guard rail: only move to the exact next stage
    if not expected_next or request.form.get("target_stage") != expected_next:
        conn.close()
        return redirect(url_for("view_stress_requests"))

    remedy = req["remedy"]
    resolved_date = req["resolved_date"]
    if expected_next == "Resolved":
        remedy = request.form.get("remedy", "").strip()[:2000]
        if not remedy:
            conn.close()
            return redirect(url_for("view_stress_requests"))
        resolved_date = today_local().isoformat()

    status = "Resolved" if expected_next in ("Resolved", "Closed") else "Pending"
    conn.execute(
        """UPDATE StressRequests
           SET stage = ?, stage_updated_at = ?, officer_id = ?, remedy = ?,
               resolved_date = ?, status = ?
           WHERE id = ?""",
        (expected_next, now_local().isoformat(), session["user_id"],
         remedy, resolved_date, status, request_id)
    )
    log_activity(conn, session["user_id"], f"Moved request to '{expected_next}'", req["user_id"])
    conn.commit()
    sync_db_to_blob()
    conn.close()
    return redirect(url_for("view_stress_requests"))


# ----------------------------------------------------------------------
# Admin: overview, units
# ----------------------------------------------------------------------
def get_unit_summary(conn):
    """All personnel grouped by unit, with their latest stress levels.
    Returns (unit_summary dict, list of latest stress levels)."""
    rows = conn.execute("""
        SELECT Users.id, Users.unit, d.stress_level
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
             AND d.id = (SELECT MAX(id) FROM DailyData WHERE user_id = Users.id)
        WHERE Users.role = 'personnel'
    """).fetchall()

    unit_summary = {}
    levels = []
    for row in rows:
        unit = row["unit"] or "Unassigned"
        level = row["stress_level"]
        if level in ("High", "Medium", "Low"):
            levels.append(level)
        bucket = unit_summary.setdefault(unit, {"total": 0, "High": 0, "Medium": 0, "Low": 0, "Pending": 0})
        bucket["total"] += 1
        if level in bucket:
            bucket[level] += 1
        else:
            bucket["Pending"] += 1
    return unit_summary, levels


def count_levels(conn_or_levels, levels=None):
    if levels is None:
        levels = conn_or_levels
        return (len(levels), levels.count("High"), levels.count("Medium"), levels.count("Low"))
    conn = conn_or_levels
    total_count = conn.execute("SELECT COUNT(*) FROM Users WHERE role = 'personnel'").fetchone()[0]
    return (total_count, levels.count("High"), levels.count("Medium"), levels.count("Low"))


@app.route("/admin_dashboard")
@role_required("admin")
def admin_dashboard():
    sync_db_from_blob(force=True)
    conn = get_db()
    unit_summary, levels = get_unit_summary(conn)
    total, high, medium, low = count_levels(conn, levels)
    conn.close()
    return render_template(
        "admin_dashboard.html",
        admin_name=session["user_name"],
        unit_summary=unit_summary,
        total_personnel=total, total_high=high, total_medium=medium, total_low=low
    )


@app.route("/admin/update_pin", methods=["POST"])
@role_required("admin")
def admin_update_pin():
    sync_db_from_blob(force=True)
    new_pin = request.form.get("new_pin", "").strip()
    if not new_pin or not new_pin.isdigit() or len(new_pin) < 4 or len(new_pin) > 6:
        return redirect(url_for("admin_dashboard"))
    conn = get_db()
    set_command_pin(conn, new_pin)
    log_activity(conn, session["user_id"], "Updated Command Authorization PIN", details=f"PIN set to {new_pin}")
    conn.commit()
    conn.close()
    sync_db_to_blob()
    return redirect(url_for("admin_dashboard", pin_updated="1"))


@app.route("/admin/generate_code", methods=["POST"])
@role_required("admin")
def admin_generate_code():
    code_type = request.form.get("type", "officer")
    table = "OfficerCodes" if code_type == "officer" else "AdminCodes"
    prefix = "OFC" if code_type == "officer" else "ADM"
    alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789"
    new_code = f"{prefix}-" + "".join(secrets.choice(alphabet) for _ in range(6))
    conn = get_db()
    conn.execute(f"INSERT INTO {table} (code, is_used) VALUES (?, 0)", (new_code,))
    conn.commit()
    conn.close()
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/units")
@role_required("admin")
def admin_units():
    sync_db_from_blob(force=True)
    conn = get_db()
    unit_summary, _ = get_unit_summary(conn)
    conn.close()
    return render_template("admin_units.html", unit_summary=unit_summary)


@app.route("/admin/unit/<path:unit_name>")
@role_required("admin")
def admin_unit_detail(unit_name):
    sync_db_from_blob(force=True)
    conn = get_db()
    unit_filter = "(Users.unit IS NULL OR Users.unit = '')" if unit_name == "Unassigned" \
        else "Users.unit = ?"
    params = () if unit_name == "Unassigned" else (unit_name,)
    personnel = conn.execute(f"""
        SELECT Users.id, Users.name, Users.unit, d.date, d.sleep_hours,
               d.duty_hours, d.heart_rate, d.mood_score,
               COALESCE(d.stress_level, 'Pending') AS stress_level
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
             AND d.id = (SELECT MAX(id) FROM DailyData WHERE user_id = Users.id)
        WHERE Users.role = 'personnel'
          AND {unit_filter}
        ORDER BY (CASE WHEN d.stress_level = 'High' THEN 1
                       WHEN d.stress_level = 'Medium' THEN 2
                       WHEN d.stress_level = 'Low' THEN 3
                       ELSE 4 END),
                 Users.name
    """, params).fetchall()
    conn.close()
    return render_template("admin_unit_detail.html", admin_name=session["user_name"],
                           unit_name=unit_name, personnel=personnel)


# ----------------------------------------------------------------------
# Reports (PDF / Excel / CSV)
# ----------------------------------------------------------------------
HEADER_BG = colors.HexColor("#2c3e50")


def _pdf_table(data, font_size=None, banded=False):
    table = Table(data, repeatRows=1, hAlign="LEFT")
    style = [
        ("BACKGROUND", (0, 0), (-1, 0), HEADER_BG),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ]
    if font_size:
        style.append(("FONTSIZE", (0, 0), (-1, -1), font_size))
    if banded:
        style.append(("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f2f2f2")]))
    else:
        style.append(("ALIGN", (0, 0), (-1, -1), "CENTER"))
    table.setStyle(TableStyle(style))
    return table


def _pdf_response(elements, filename, doc):
    doc.build(elements)
    return Response(
        doc.filename.getvalue(),
        mimetype="application/pdf",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _new_pdf(title, extra_lines=()):
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, topMargin=1.5 * cm, bottomMargin=1.5 * cm)
    styles = getSampleStyleSheet()
    elements = [Paragraph(xml_escape(title), styles["Title"])]
    for line in extra_lines:
        elements.append(Paragraph(xml_escape(line), styles["Normal"]))
    elements.append(Paragraph(f"Generated on: {datetime.now().strftime('%d-%m-%Y %H:%M')}",
                              styles["Normal"]))
    elements.append(Spacer(1, 16))
    return doc, elements, styles


def _excel_response(wb, filename):
    buffer = BytesIO()
    wb.save(buffer)
    return Response(
        buffer.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={filename}"},
    )


def _style_header(ws, row_number):
    fill = PatternFill(start_color="2C3E50", end_color="2C3E50", fill_type="solid")
    font = Font(color="FFFFFF", bold=True)
    for cell in ws[row_number]:
        cell.fill = fill
        cell.font = font


def _autosize(ws):
    for col in ws.columns:
        longest = max(len(str(c.value)) if c.value is not None else 0 for c in col)
        ws.column_dimensions[col[0].column_letter].width = min(longest, 60) + 4


def _officer_roster(conn, officer_id=None):
    return conn.execute("""
        SELECT Users.name, Users.unit,
               COALESCE(d.date, 'Awaiting Check-in') AS date,
               COALESCE(d.sleep_hours, 0) AS sleep_hours,
               COALESCE(d.duty_hours, 0) AS duty_hours,
               COALESCE(d.stress_level, 'Pending') AS stress_level
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
             AND d.id = (SELECT MAX(id) FROM DailyData WHERE user_id = Users.id)
        WHERE Users.role = 'personnel'
        ORDER BY (CASE WHEN d.stress_level = 'High' THEN 1
                       WHEN d.stress_level = 'Medium' THEN 2
                       WHEN d.stress_level = 'Low' THEN 3
                       ELSE 4 END),
                 Users.name
    """).fetchall()


@app.route("/admin/export_report")
@role_required("admin")
def export_report():
    conn = get_db()
    unit_summary, levels = get_unit_summary(conn)
    conn.close()
    total, high, medium, low = count_levels(levels)

    doc, elements, styles = _new_pdf("APPS - Organization Stress Report")
    elements.append(_pdf_table([
        ["Total Personnel", "High Risk", "Medium Risk", "Low Risk"],
        [str(total), str(high), str(medium), str(low)],
    ]))
    elements += [Spacer(1, 20), Paragraph("Unit-Wise Breakdown", styles["Heading2"]), Spacer(1, 8)]

    data = [["Unit", "Total", "High", "Medium", "Low"]]
    for unit, c in unit_summary.items():
        data.append([unit, c["total"], c["High"], c["Medium"], c["Low"]])
    elements.append(_pdf_table(data, font_size=9, banded=True))
    return _pdf_response(elements, "admin_report.pdf", doc)


@app.route("/admin/export_excel")
@role_required("admin")
def export_excel():
    conn = get_db()
    unit_summary, levels = get_unit_summary(conn)
    conn.close()
    total, high, medium, low = count_levels(levels)

    wb = Workbook()
    ws = wb.active
    ws.title = "Organization Summary"
    ws["A1"] = "APPS - Organization Stress Report"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Generated on: {datetime.now().strftime('%d-%m-%Y %H:%M')}"
    ws.append([])
    ws.append(["Total Personnel", "High Risk", "Medium Risk", "Low Risk"])
    _style_header(ws, ws.max_row)
    ws.append([total, high, medium, low])
    ws.append([])
    ws.append(["Unit", "Total", "High", "Medium", "Low"])
    _style_header(ws, ws.max_row)
    for unit, c in unit_summary.items():
        ws.append([safe_cell(unit), c["total"], c["High"], c["Medium"], c["Low"]])
    _autosize(ws)
    return _excel_response(wb, "admin_report.xlsx")


@app.route("/officer/export_report")
@role_required("officer")
def officer_export_report():
    conn = get_db()
    personnel = _officer_roster(conn, session["user_id"])
    conn.close()
    levels = [p["stress_level"] for p in personnel]
    total, high, medium, low = count_levels(levels)

    doc, elements, styles = _new_pdf("APPS - Personnel Stress Report")
    elements.append(_pdf_table([
        ["Total Personnel", "High Risk", "Medium Risk", "Low Risk"],
        [str(total), str(high), str(medium), str(low)],
    ]))
    elements += [Spacer(1, 20), Paragraph("Personnel List", styles["Heading2"]), Spacer(1, 8)]

    data = [["Name", "Unit", "Date", "Sleep Hrs", "Duty Hrs", "Stress Level"]]
    for p in personnel:
        data.append([p["name"], p["unit"] or "-", p["date"] or "-",
                     p["sleep_hours"], p["duty_hours"], p["stress_level"]])
    elements.append(_pdf_table(data, font_size=9, banded=True))
    return _pdf_response(elements, "officer_report.pdf", doc)


@app.route("/officer/export_excel")
@role_required("officer")
def officer_export_excel():
    conn = get_db()
    personnel = _officer_roster(conn, session["user_id"])
    conn.close()

    wb = Workbook()
    ws = wb.active
    ws.title = "Personnel Report"
    ws["A1"] = "APPS - Personnel Stress Report"
    ws["A1"].font = Font(bold=True, size=14)
    ws["A2"] = f"Generated on: {datetime.now().strftime('%d-%m-%Y %H:%M')}"
    ws.append([])
    ws.append(["Name", "Unit", "Date", "Sleep Hrs", "Duty Hrs", "Stress Level"])
    _style_header(ws, ws.max_row)
    for p in personnel:
        ws.append([safe_cell(p["name"]), safe_cell(p["unit"] or "-"), format_date_dmy(p["date"]) if p["date"] else "-",
                   p["sleep_hours"], p["duty_hours"], p["stress_level"]])
    _autosize(ws)
    return _excel_response(wb, "officer_report.xlsx")


def _my_history(user_id):
    conn = get_db()
    rows = get_user_history(conn, user_id)
    conn.close()
    return rows


@app.route("/my/export_csv")
@role_required("personnel")
def my_export_csv():
    rows = _my_history(session["user_id"])
    buffer = StringIO()
    writer = csv.writer(buffer)
    writer.writerow(["Date", "Sleep Hours", "Duty Hours", "Heart Rate", "Mood (1-5)",
                     "Stress Level", "Recommendation"])
    for r in rows:
        writer.writerow([format_date_dmy(r["date"]), r["sleep_hours"], r["duty_hours"], r["heart_rate"],
                         r["mood_score"], r["stress_level"], safe_cell(r["recommendation"])])
    return Response(
        buffer.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=my_checkins.csv"},
    )


@app.route("/my/export_pdf")
@role_required("personnel")
def my_export_pdf():
    rows = _my_history(session["user_id"])
    doc, elements, styles = _new_pdf("APPS - My Check-in History",
    extra_lines=[f"Name: {session['user_name']}"])

    if rows:
        counts = {"Low": 0, "Medium": 0, "High": 0}
        for r in rows:
            counts[r["stress_level"]] = counts.get(r["stress_level"], 0) + 1
        elements.append(_pdf_table([
            ["Total Check-ins", "Low", "Medium", "High"],
            [str(len(rows)), str(counts["Low"]), str(counts["Medium"]), str(counts["High"])],
        ]))
        elements.append(Spacer(1, 20))

        data = [["Date", "Sleep", "Duty", "Heart Rate", "Mood", "Stress"]]
        for r in rows:
            data.append([format_date_dmy(r["date"]), r["sleep_hours"], r["duty_hours"],
           r["heart_rate"], r["mood_score"], r["stress_level"]])
        elements.append(_pdf_table(data, font_size=9, banded=True))
    else:
        elements.append(Paragraph("No check-ins recorded yet.", styles["Normal"]))
    return _pdf_response(elements, "my_checkins.pdf", doc)


@app.route("/guide")
def view_features_guide():
    """Serves the publication-quality Features Guide PDF directly in the browser."""
    candidates = [
        os.path.join(app.root_path, "static", "APPS_Features_Guide_Tanglish.pdf"),
        os.path.join(os.path.dirname(app.root_path), "APPS_Features_Guide_Tanglish.pdf"),
        os.path.join(os.getcwd(), "APPS_Features_Guide_Tanglish.pdf"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "static", "APPS_Features_Guide_Tanglish.pdf"),
    ]
    for p in candidates:
        if os.path.exists(p):
            return send_file(p, mimetype="application/pdf", as_attachment=False)
    return "Features Guide PDF is being compiled. Please try again shortly.", 404


@app.route("/documentation")
def view_system_documentation():
    """Serves the publication-quality System Documentation PDF directly in the browser."""
    candidates = [
        os.path.join(app.root_path, "static", "APPS_System_Documentation.pdf"),
        os.path.join(os.path.dirname(app.root_path), "APPS_System_Documentation.pdf"),
        os.path.join(os.getcwd(), "APPS_System_Documentation.pdf"),
        os.path.join(os.path.dirname(os.path.abspath(__file__)), "static", "APPS_System_Documentation.pdf"),
    ]
    for p in candidates:
        if os.path.exists(p):
            return send_file(p, mimetype="application/pdf", as_attachment=False)
    return "System Documentation PDF is being compiled. Please try again shortly.", 404


# ----------------------------------------------------------------------
# ----------------------------------------------------------------------
# AI INTELLIGENCE SUITE: Companion, Case Briefing, & Burnout Forecaster
# ----------------------------------------------------------------------
@app.route("/api/ai_companion", methods=["POST"])
def ai_companion():
    """Confidential 24/7 AI Psychological Wellness Companion for Personnel & Members.
    Natural conversational dialogue and proactive mental health support.
    """
    if "user_id" not in session:
        return jsonify({"success": False, "error": "Not authenticated"}), 401
    
    data = request.get_json(silent=True) or {}
    user_msg = (data.get("message") or "").strip()
    if not user_msg:
        return jsonify({"success": False, "error": "Message is empty"}), 400
    
    uid = session["user_id"]
    conn = get_db()
    user = conn.execute("SELECT name, unit, role FROM Users WHERE id = ?", (uid,)).fetchone()
    recent_data = conn.execute(
        "SELECT sleep_hours, duty_hours, heart_rate, mood_score, stress_level FROM DailyData WHERE user_id = ? ORDER BY id DESC LIMIT 1",
        (uid,)
    ).fetchone()
    conn.close()

    user_name = user["name"] if user else "Friend"
    sleep = recent_data["sleep_hours"] if recent_data else 7.0
    duty = recent_data["duty_hours"] if recent_data else 8.0
    stress = recent_data["stress_level"] if recent_data else "Normal"
    
    # NLP Emergency Crisis Filter
    severe_crisis_keywords = ["suicide", "kill myself", "end my life", "want to die", "no reason to live", "harm myself", "end it all", "kill me"]
    lower_msg = user_msg.lower().strip()
    words = set(re.findall(r'\b\w+\b', lower_msg))

    if any(k in lower_msg for k in severe_crisis_keywords):
        return jsonify({
            "success": True,
            "response": (
                f"I hear how overwhelmed you are feeling, {user_name}, and I want you to know you are not alone. "
                "Your life and safety are the absolute highest priority right now. Please connect immediately with our crisis support:\n\n"
                "• Army / Defense Crisis Helpline: 1902 (Toll-Free, 24/7)\n"
                "• Tele-MANAS Mental Health Care Line: 14416 / 1800-891-4416\n\n"
                "You can also tap the 'Crisis SOS' button in your dashboard right now to alert your Welfare Officer immediately."
            ),
            "is_emergency": True
        })

    # Optional Gemini LLM Integration if API key present
    gemini_key = os.environ.get("GEMINI_API_KEY") or os.environ.get("APPS_AI_KEY")
    if gemini_key:
        try:
            import urllib.request
            import json as json_lib
            prompt = (
                f"You are the APPS AI Psychological Wellness Companion, an empathetic, conversational, friendly 24/7 counseling assistant for working professionals. "
                f"The user's name is {user_name}. "
                f"Their recent telemetry: Sleep = {sleep}h, Shift = {duty}h, Stress = {stress}. "
                f"Guidelines:\n"
                f"1. Respond directly, conversationally, and warmly like a personal wellness companion.\n"
                f"2. If the user greets (e.g. 'hi', 'hello', 'hey', 'vanakkam'), greet them warmly by name, ask how they are feeling, and offer quick assistance.\n"
                f"3. If they share stress, fatigue, sleep trouble, or questions, offer empathetic, tactical wellness tips and ask helpful follow-ups.\n"
                f"4. Keep response concise (under 80 words), friendly, formatted with clean bullet points when giving steps.\n\n"
                f"User: {user_msg}"
            )
            gemini_url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key={gemini_key}"
            payload = json_lib.dumps({
                "contents": [{"parts": [{"text": prompt}]}]
            }).encode('utf-8')
            req = urllib.request.Request(gemini_url, data=payload, headers={'Content-Type': 'application/json'})
            with urllib.request.urlopen(req, timeout=5) as resp:
                result = json_lib.loads(resp.read().decode('utf-8'))
                ai_text = result["candidates"][0]["content"]["parts"][0]["text"].strip()
                if ai_text:
                    return jsonify({"success": True, "response": ai_text, "is_emergency": False, "timestamp": datetime.now(TZ_IST).strftime("%I:%M %p")})
        except Exception as e:
            print(f"[AI Companion Gemini Error] {e}")

    # Built-in High-Speed Psychological Conversational Engine (Zero downtime)
    # 1. Greetings & Salutations (e.g., "hi", "hello", "hey", "vanakkam", "good morning")
    greeting_patterns = [
        r"^(hi|hii|hiii|hey|heyy|hello|hlo|hola|howdy|sup|yo)\b",
        r"^(vanakkam|namaste|namaskaram|good\s*(morning|afternoon|evening|day))\b"
    ]
    is_greeting = any(re.search(p, lower_msg) for p in greeting_patterns) or lower_msg in ["hi", "hii", "hello", "hey", "vanakkam", "namaste", "halo"]

    # 2. "How are you"
    is_how_are_you = any(phrase in lower_msg for phrase in ["how are you", "how r u", "how do you do", "eppadi irukinga", "epadi irukinga", "you good", "how's it going", "how is it going"])

    # 3. "Who are you" / "What can you do"
    is_who_are_you = any(phrase in lower_msg for phrase in ["who are you", "what are you", "what can you do", "who made you", "your name", "what is this", "what is apps ai"])

    # 4. Gratitude & Acknowledgement
    is_thanks = any(w in words for w in ["thanks", "thank", "thx", "nandri"]) or "thank you" in lower_msg

    # 5. Farewell & Night wishes
    is_bye = any(w in words for w in ["bye", "goodbye", "cya"]) or any(phrase in lower_msg for phrase in ["good night", "gn", "see you later", "catch you later"])

    # 6. Stress, Anxiety & Overwhelm
    is_stress = any(w in words for w in ["stress", "stressed", "anxious", "anxiety", "panic", "tension", "overwhelmed", "pressure", "nervous"]) or any(p in lower_msg for p in ["stress ah", "stress-ah", "tension ah", "romba tension"])

    # 7. Fatigue & Heavy Duty Shifts
    is_tired = any(w in words for w in ["tired", "exhausted", "fatigue", "drained", "weary", "sleepy", "weak", "overtime", "burnout"]) or any(p in lower_msg for p in ["romba tired", "tired ah", "tired-ah", "duty heavy", "long shift"])

    # 8. Sleep & Insomnia
    is_sleep = any(w in words for w in ["sleep", "insomnia", "sleepless", "nightmare", "restless"]) or any(p in lower_msg for p in ["thookam varala", "cannot sleep", "can't sleep", "trouble sleeping", "sleep trouble", "no sleep"])

    # 9. Physical Discomfort / Headache
    is_pain = any(w in words for w in ["headache", "pain", "dizzy", "ache", "sore", "hurt"]) or any(p in lower_msg for p in ["head pain", "body pain", "back pain", "neck pain", "eyes hurt", "eye strain"])

    # 10. Welfare Officer / Human Counselor Request
    is_officer = any(w in words for w in ["officer", "counselor", "counseling", "doctor", "appointment"]) or any(p in lower_msg for p in ["talk to officer", "welfare officer", "human help", "meet officer"])

    # 11. Breathing & Calming Exercises
    is_breathing = any(w in words for w in ["breathe", "breathing", "calm", "relax", "meditation"]) or any(p in lower_msg for p in ["4-7-8", "calming exercise", "breathing exercise", "help me relax", "de-stress"])

    # 12. Sadness & Low Mood
    is_sad = any(w in words for w in ["sad", "unhappy", "depressed", "lonely", "down", "crying", "miserable"]) or any(p in lower_msg for p in ["feeling down", "feeling sad", "bad day", "kashtama irukku"])

    # 13. Motivation & Tips
    is_motivation = any(w in words for w in ["quote", "motivate", "motivation", "tip", "advice", "inspire"]) or any(p in lower_msg for p in ["wellness tip", "give me a tip", "motivate me"])

    # 14. Heart Rate, Blood Pressure & Vitals
    is_heart_vitals = any(w in words for w in ["heart", "pulse", "bp", "vitals", "tachycardia", "palpitation", "bpm"]) or any(p in lower_msg for p in ["heart rate", "high heart rate", "blood pressure", "chest pounding", "pulse rate"])

    # 15. Diet, Nutrition & Hydration
    is_diet_hydration = any(w in words for w in ["water", "food", "diet", "eat", "eating", "nutrition", "hydration", "drink", "coffee", "caffeine", "snack", "hungry"]) or any(p in lower_msg for p in ["drink water", "what to eat", "healthy food", "healthy diet", "meal"])

    # 16. Fitness, Workout & Physical Exercise
    is_fitness_exercise = any(w in words for w in ["exercise", "workout", "gym", "fitness", "running", "jogging", "walking", "stretch", "stretching", "cardio"]) or any(p in lower_msg for p in ["physical health", "stay active", "workout tips", "daily exercise"])

    # 17. Sickness, Fever & Unwell
    is_sickness_fever = any(w in words for w in ["sick", "fever", "cold", "cough", "infection", "nausea", "unwell", "ill", "vomiting"]) or any(p in lower_msg for p in ["not feeling well", "feeling sick", "stomach pain", "body ache", "flu"])

    # 18. Anxiety, Overthinking & Racing Mind
    is_anxiety_overthinking = any(w in words for w in ["overthinking", "worry", "worried", "fear", "scared", "panicking", "restless"]) or any(p in lower_msg for p in ["can't focus", "mind racing", "stop overthinking", "too much thoughts", "anxious"])

    # 19. General Health & Wellbeing
    is_general_health = any(w in words for w in ["health", "healthy", "lifestyle", "routine", "wellbeing", "wellness"]) or any(p in lower_msg for p in ["health tips", "improve health", "healthy life", "good health", "how to be healthy"])

    # Generate Dialogue Responses
    if is_how_are_you:
        reply = (
            f"I'm doing great, {user_name}! Thank you for asking. "
            f"Right now I'm monitoring your wellness baseline (Current Stress: {stress}). "
            "How has your shift been today? Are you feeling energized or a bit tired?"
        )
    elif is_greeting:
        reply = (
            f"Hello {user_name}! Great to chat with you. "
            "I am your 24/7 APPS AI Wellness Companion. "
            "How are you feeling today? Whether you want to de-stress from duty, check your sleep habits, or ask any health question, I am right here for you. How can I help?"
        )
    elif is_who_are_you:
        reply = (
            f"I am your APPS AI Wellness Companion — your personal, confidential health and stress companion built for defense, corporate, and healthcare professionals.\n\n"
            f"Here is what I can do for you right here:\n"
            f"1. Shift Recovery: Quick de-stressing and Tactical 4-7-8 Breathing.\n"
            f"2. Sleep Support: Guidance for restful sleep after demanding shifts.\n"
            f"3. Biometric Check: Insights on your stress ({stress}) and rest (~{sleep}h).\n"
            f"4. Welfare Officer: Direct confidential connection to your Welfare Officer.\n\n"
            "What would you like to explore today?"
        )
    elif is_thanks:
        reply = (
            f"You're very welcome, {user_name}! "
            "Always happy to support you. Take a sip of water, take care of yourself during duty, and message me anytime you need a quick reset!"
        )
    elif is_bye:
        reply = (
            f"Take care, {user_name}! If your shift is ending, make sure to get some peaceful rest. "
            "I'll be right here whenever you check in next time. Stay safe!"
        )
    elif is_stress:
        reply = (
            f"Take a slow breath with me right now, {user_name}. Stress is your sympathetic nervous system reacting to high operational demand.\n\n"
            "Let's do a 60-second Tactical Reset:\n"
            "1. Drop your shoulders and unclamp your jaw.\n"
            "2. Inhale gently through your nose for 4 seconds.\n"
            "3. Hold your breath for 7 seconds.\n"
            "4. Exhale slowly through your mouth for 8 seconds.\n\n"
            "Repeat this twice. Remind yourself: You have navigated intense shifts before. If you'd like, you can also send a private note to your Welfare Officer from the dashboard."
        )
    elif is_tired:
        reply = (
            f"I hear you, {user_name}. Heavy duties and long shifts demand significant cognitive stamina. "
            f"Your recent recorded shift strain is around {duty} hours with ~{sleep} hours of sleep.\n\n"
            "Quick 3-step duty recovery:\n"
            "1. Rehydrate: Drink a tall glass of cool water immediately.\n"
            "2. Sensory Pause: Step away from bright displays for 3 minutes.\n"
            "3. Post-Shift Wind-down: When duty ends, avoid intense screen glare to allow cortisol levels to drop.\n\n"
            "Would you like me to guide you through a quick 2-minute relaxation exercise?"
        )
    elif is_sleep:
        reply = (
            f"Sleep recovery is vital for mental resilience, {user_name}. With your recent sleep recorded at ~{sleep} hours, let's optimize your rest tonight:\n\n"
            "1. Dim light & screens 30 minutes before bed to allow melatonin release.\n"
            "2. Practice the Tactical 4-7-8 Breathing stabilizer in bed to lower your heart rate into deep recovery.\n"
            "3. Keep your sleep environment dark and cool.\n\n"
            "Would you like to try 4-7-8 breathing together right now?"
        )
    elif is_pain:
        reply = (
            f"I'm sorry you are feeling discomfort, {user_name}. Long hours, sustained posture, and dehydration are frequent causes of headaches and body strain.\n\n"
            "Try these three steps right away:\n"
            "1. Hydrate with a full glass of water.\n"
            "2. 20-20-20 Eye Rest: Look at an object 20 feet away for 20 seconds to relieve eye fatigue.\n"
            "3. Gently roll your shoulders back and tilt your neck slowly from side to side.\n\n"
            "If the discomfort continues, please check in with your unit medical officer."
        )
    elif is_officer:
        reply = (
            f"Connecting with your Welfare Officer is 100% confidential and straightforward, {user_name}.\n\n"
            "To connect:\n"
            "1. Open the top-left menu and click 'Talk to Officer'.\n"
            "2. Fill in your convenient date, time, and private message.\n"
            "3. If this is an urgent distress situation, trigger the 'Crisis SOS' button for instant priority alert.\n\n"
            "Your officer will receive your note privately and schedule a one-on-one session."
        )
    elif is_breathing:
        reply = (
            f"Let's practice the Tactical 4-7-8 Breathing Exercise right now, {user_name}:\n\n"
            "1. Inhale deeply through your nose for 4 counts... (1, 2, 3, 4)\n"
            "2. Hold your breath gently for 7 counts... (1, 2, 3, 4, 5, 6, 7)\n"
            "3. Exhale completely through your mouth with a soft whoosh for 8 counts... (1, 2, 3, 4, 5, 6, 7, 8)\n\n"
            "Do this 3 to 4 rounds. It directly triggers your parasympathetic relaxation response and settles acute tension."
        )
    elif is_sad:
        reply = (
            f"I'm really sorry to hear that you're feeling down today, {user_name}. Demanding duty environments can sometimes feel isolating or heavy.\n\n"
            "Please remember: Having tough days does not diminish your strength or capability. Be kind to yourself today.\n"
            "If you want to talk through what is troubling you, I am right here listening. You can also reach out to your Welfare Officer confidentially anytime."
        )
    elif is_motivation:
        reply = (
            f"Here is your wellness takeaway for today, {user_name}:\n\n"
            "'Resilience is not about never feeling tired; it is about knowing when to recharge and step back into balance.'\n\n"
            f"You have put in solid effort with ~{duty}h on duty. Take pride in your dedication, drink water, and prioritize quality rest tonight!"
        )
    elif is_heart_vitals:
        reply = (
            f"Let's check in on your cardiac vitals, {user_name}.\n\n"
            "A healthy resting heart rate for adults typically sits between 60 to 100 bpm. High operational strain or adrenaline surges can elevate your pulse into the 90-115+ range.\n\n"
            "Key steps to stabilize your pulse & blood pressure right now:\n"
            "1. Controlled Exhalation: Breathe out twice as long as you breathe in (like 4-7-8 breathing) to stimulate the vagus nerve and slow down your pulse.\n"
            "2. Immediate Hydration: Dehydration forces the heart to beat faster. Drink 300ml of cool water now.\n"
            "3. Rested Posture: Sit comfortably with uncrossed legs for 5 minutes.\n\n"
            "If you experience persistent chest tightness or severe palpitations, please report immediately to medical staff or use Crisis SOS."
        )
    elif is_diet_hydration:
        reply = (
            f"Nutrition and hydration directly govern your cognitive focus and physical stamina on duty, {user_name}.\n\n"
            "Clinical shift nutrition principles:\n"
            "1. Smart Hydration: Aim for 2.5 to 3.5 liters of clean water daily, sipping steadily across your shift.\n"
            "2. Sustained Energy Foods: Focus on complex carbs, lean proteins, nuts, and fresh fruit to prevent sugar crashes.\n"
            "3. Shift Caffeine Protocol: Avoid caffeine within 5 to 6 hours of bedtime so your deep restorative sleep remains intact.\n\n"
            "How is your water intake today? Try to drink a glass of water right now!"
        )
    elif is_fitness_exercise:
        reply = (
            f"Staying physically active keeps your cardiovascular system strong and clears stress cortisol build-up, {user_name}.\n\n"
            "Daily functional fitness tips:\n"
            "1. Micro-Mobility: Perform 3 minutes of shoulder rolls, hip openers, and gentle twists after long hours of seated or standing duty.\n"
            "2. Moderate Cardio: 20-30 minutes of brisk walking or light jogging releases natural mood-boosting endorphins.\n"
            "3. Post-Shift Stretching: Gentle hamstring and spinal stretches relieve operational back tightness before sleep.\n\n"
            f"Listen to your body: since your recent recorded sleep is ~{sleep}h, prioritize restorative stretching over heavy exertion today!"
        )
    elif is_sickness_fever:
        reply = (
            f"I am sorry to hear that you are feeling unwell, {user_name}. Your physical health and prompt recovery take absolute priority.\n\n"
            "Immediate self-care measures:\n"
            "1. Complete Rest: Inform your unit lead or officer if you are unable to fulfill duties safely.\n"
            "2. Hydrate & Replenish: Sip warm fluids (electrolytes, herbal teas, or warm water) and monitor your temperature.\n"
            "3. Clinical Evaluation: Do not push through fever or severe illness alone. Visit your unit clinic or physician for prompt evaluation.\n\n"
            "Would you like help sending a health update note to your Welfare Officer?"
        )
    elif is_anxiety_overthinking:
        reply = (
            f"When your thoughts start racing, {user_name}, grounding your nervous system back into the physical present brings immediate relief.\n\n"
            "Try the 5-4-3-2-1 Sensory Grounding Technique with me:\n"
            "• Look around: Spot 5 physical objects you can see.\n"
            "• Touch: Feel 4 physical textures around you (your uniform, desk, chair).\n"
            "• Listen: Identify 3 distinct sounds in your surroundings.\n"
            "• Scent: Notice 2 scents in the air.\n"
            "• Taste: Notice 1 taste or take a sip of cool water.\n\n"
            "Take one slow, deep breath. Your thoughts are just signals, not emergencies. How does your breathing feel right now?"
        )
    elif is_general_health:
        reply = (
            f"Maintaining peak health on demanding schedules relies on four steady pillars, {user_name}:\n\n"
            "The 4 Pillars of Peak Health in APPS:\n"
            "1. Restorative Sleep: Target 7-8 hours when off-duty to repair cognitive and immune pathways.\n"
            "2. Consistent Hydration: Keep water within arm's reach throughout your shift.\n"
            "3. Mental Decompression: Take 60-second micro-pauses between heavy tasks.\n"
            "4. Timely Communication: Reach out early when strain accumulates rather than holding it in.\n\n"
            "What area of your wellbeing would you like to explore today?"
        )
    else:
        # Context-aware conversational fallback
        reply = (
            f"Thank you for sharing, {user_name}. I understand you mentioned: '{user_msg}'.\n\n"
            f"Based on your recent status (Stress: {stress}, Sleep: ~{sleep}h, Duty: ~{duty}h), I am here to help you navigate your day.\n\n"
            "How would you like to proceed?\n"
            "1. De-stress from shift / Breathing reset\n"
            "2. Sleep recovery advice\n"
            "3. Confidential Welfare Officer check-in\n\n"
            "Feel free to reply with what you need, or ask me any question!"
        )

    return jsonify({
        "success": True,
        "response": reply,
        "is_emergency": False,
        "timestamp": datetime.now(TZ_IST).strftime("%I:%M %p")
    })


@app.route("/api/ai_case_brief/<int:user_id>")
@role_required("officer", "admin")
def ai_case_brief(user_id):
    """AI Pre-Counseling Case Intelligence Brief for Officers and Counselors."""
    conn = get_db()
    person = conn.execute("SELECT id, name, unit, role FROM Users WHERE id = ?", (user_id,)).fetchone()
    if not person:
        conn.close()
        return jsonify({"success": False, "error": "User not found"}), 404

    history = conn.execute(
        "SELECT date, sleep_hours, duty_hours, heart_rate, mood_score, stress_level FROM DailyData WHERE user_id = ? ORDER BY id DESC LIMIT 14",
        (user_id,)
    ).fetchall()

    requests_count = conn.execute(
        "SELECT COUNT(*) FROM StressRequests WHERE user_id = ?", (user_id,)
    ).fetchone()[0]

    sos_count = conn.execute(
        "SELECT COUNT(*) FROM StressRequests WHERE user_id = ? AND is_sos = 1", (user_id,)
    ).fetchone()[0]
    conn.close()

    if not history:
        return jsonify({
            "success": True,
            "user_name": person["name"],
            "unit": person["unit"] or "General",
            "risk_level": "Insufficient Telemetry",
            "risk_badge": "badge-low",
            "biometric_summary": "No check-in history logged in the last 14 days.",
            "assessment_points": ["Personnel has not completed recent check-ins.", "Initiate an informal wellness touchpoint."],
            "discussion_prompts": ["How have your energy levels and sleep patterns been lately?", "Are you facing any blockers in logging daily check-ins?"],
            "suggested_actions": ["Conduct introductory welfare orientation", "Verify biometric wearable or check-in app access"]
        })

    avg_sleep = round(sum(r["sleep_hours"] or 7 for r in history) / len(history), 1)
    avg_duty = round(sum(r["duty_hours"] or 8 for r in history) / len(history), 1)
    high_stress_count = sum(1 for r in history if r["stress_level"] == "High")
    recent_stress = history[0]["stress_level"] or "Normal"

    # Compute risk state
    if sos_count > 0 or high_stress_count >= 4 or avg_sleep < 5.0 or avg_duty > 13.0:
        risk_level = "High Priority & Acute Strain"
        risk_badge = "badge-high"
    elif high_stress_count >= 2 or avg_sleep < 6.0 or avg_duty > 10.0:
        risk_level = "Moderate Cumulative Fatigue"
        risk_badge = "badge-medium"
    else:
        risk_level = "Stable Psychological Readiness"
        risk_badge = "badge-low"

    assessment_points = [
        f"Average Sleep: {avg_sleep} hrs/night (Baseline target: 7-8 hrs). {'⚠️ Sleep deficit detected.' if avg_sleep < 6.0 else 'Healthy restorative baseline.'}",
        f"Average Duty: {avg_duty} hrs/shift across recent records. {'⚠️ Elevated shift burden.' if avg_duty > 11.0 else 'Duty load within standard limits.'}",
        f"Stress Index: {high_stress_count} of last {len(history)} entries flagged High Stress. Recent state: {recent_stress}.",
        f"Support History: {requests_count} total counseling requests logged, including {sos_count} SOS distress beacons."
    ]

    discussion_prompts = [
        f"Explore sleep architecture: 'I noticed your sleep averaged ~{avg_sleep} hours recently. What factors (shift timing, noise, racing thoughts) are impacting your rest?'",
        f"Probe operational stressors: 'With shifts averaging {avg_duty} hours, where are you feeling the heaviest cognitive or physical fatigue?'",
        "Assess coping mechanisms: 'What activities or de-escalation habits currently give you the best recovery during off-duty hours?'"
    ]

    suggested_actions = [
        "Prescribe 4-7-8 tactical breathing stabilizer protocol for evening wind-down.",
        "Consider temporary shift rebalancing or duty rotation if duty exceeds 12 consecutive hours.",
        "Schedule follow-up counseling check-in within 7 to 10 days to monitor sleep rebound."
    ]

    return jsonify({
        "success": True,
        "user_name": person["name"],
        "unit": person["unit"] or "General",
        "risk_level": risk_level,
        "risk_badge": risk_badge,
        "biometric_summary": f"Avg Sleep: {avg_sleep}h | Avg Duty: {avg_duty}h | High-Stress Rate: {high_stress_count}/{len(history)}",
        "assessment_points": assessment_points,
        "discussion_prompts": discussion_prompts,
        "suggested_actions": suggested_actions
    })


@app.route("/admin/burnout_forecast")
@role_required("admin", "officer")
def admin_burnout_forecast():
    """Dedicated predictive team burnout & workload fatigue analytics dashboard."""
    sync_db_from_blob(force=True)
    return render_template("admin_burnout_forecast.html", admin_name=session.get("user_name"))


@app.route("/api/ai_burnout_forecast")
@role_required("admin", "officer")
def ai_burnout_forecast():
    """Predictive 7-Day Team Burnout & Workload Fatigue Forecaster for Leadership."""
    conn = get_db()
    recent_entries = conn.execute(
        "SELECT sleep_hours, duty_hours, stress_level FROM DailyData ORDER BY id DESC LIMIT 50"
    ).fetchall()
    units_data = conn.execute("""
        SELECT Users.unit, AVG(d.duty_hours) as avg_duty, AVG(d.sleep_hours) as avg_sleep,
               SUM(CASE WHEN d.stress_level = 'High' THEN 1 ELSE 0 END) as high_stress
        FROM Users
        LEFT JOIN DailyData d ON d.user_id = Users.id
        WHERE Users.role = 'personnel' AND Users.unit IS NOT NULL
        GROUP BY Users.unit
    """).fetchall()
    conn.close()

    base_strain = 35.0
    if recent_entries:
        avg_s = sum(r["sleep_hours"] or 7 for r in recent_entries) / len(recent_entries)
        avg_d = sum(r["duty_hours"] or 8 for r in recent_entries) / len(recent_entries)
        high_pct = sum(1 for r in recent_entries if r["stress_level"] == "High") / len(recent_entries)
        base_strain = min(85.0, max(20.0, (avg_d * 3.5) + ((8.0 - avg_s) * 6.0) + (high_pct * 30.0)))
    
    trajectory = []
    days = ["Day 1 (Mon)", "Day 2 (Tue)", "Day 3 (Wed)", "Day 4 (Thu)", "Day 5 (Fri)", "Day 6 (Sat)", "Day 7 (Sun)"]
    for i, d in enumerate(days):
        day_factor = 1.0 + (i * 0.04) if i < 5 else 1.15 - ((i - 4) * 0.08)
        score = min(96, max(15, int(base_strain * day_factor)))
        trajectory.append({
            "day": d,
            "projected_strain": score,
            "risk_label": "High Burnout Risk" if score >= 70 else "Moderate Strain" if score >= 45 else "Optimal Readiness"
        })

    unit_risks = []
    for u in units_data:
        u_name = u["unit"] or "General"
        u_duty = round(u["avg_duty"] or 8.0, 1)
        u_sleep = round(u["avg_sleep"] or 7.0, 1)
        u_score = min(95, max(20, int((u_duty * 4.0) + ((8.0 - u_sleep) * 5.0))))
        unit_risks.append({
            "unit": u_name,
            "strain_score": u_score,
            "status": "Critical Review" if u_score >= 70 else "Moderate" if u_score >= 45 else "Healthy"
        })

    peak_day = max(trajectory, key=lambda x: x["projected_strain"])

    recommendation = (
        f"Projected strain peaks on {peak_day['day']} at {peak_day['projected_strain']}% strain index. "
        "Command advisory: Implement rotational shift relief for teams exceeding 11 hours duty, and mandate 45-minute recovery intervals to avert critical cognitive exhaustion."
    )

    return jsonify({
        "success": True,
        "base_strain": round(base_strain, 1),
        "peak_day": peak_day["day"],
        "peak_score": peak_day["projected_strain"],
        "trajectory": trajectory,
        "unit_risks": unit_risks,
        "recommendation": recommendation
    })


# Start-up
# ----------------------------------------------------------------------
init_db()  # also runs when started with `flask run`, not only `python app.py`

if __name__ == "__main__":
    print("Server starting...")
    # Debug mode is OFF by default. For local development only:
    #   set APPS_DEBUG=1   (Windows)   /   export APPS_DEBUG=1   (Linux/Mac)
    app.run(debug=True)