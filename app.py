from flask import Flask, render_template, render_template_string, request, redirect, session, jsonify, flash, url_for, send_from_directory
from flask_compress import Compress
from openpyxl import load_workbook
from datetime import datetime, date, timedelta
import math
from functools import wraps
import gspread
from google.oauth2.service_account import Credentials
import time
import threading
from dotenv import load_dotenv
import os
import re
import sqlalchemy as sa
from db import db
from models import User, Customer, Cylinder, CylinderMaintenance, Scan, CustomerMap, BulkTank, Product, DuraGasHistory, SystemSetting, AdminScanLog, AccountsBatch, AccountsBatchItem, DriverJob, CommercialOffer, SpareItem, SpareTransaction, Vehicle, VehicleRefuelling, CylinderAlias, GasTypeHistory, PendingCylinderReview
from apscheduler.schedulers.background import BackgroundScheduler
from werkzeug.security import generate_password_hash, check_password_hash
from concurrent.futures import ThreadPoolExecutor

# Initialize global background executor for Google Sheets
sheets_executor = ThreadPoolExecutor(max_workers=3)

def async_sheets_write(fn, *args, **kwargs):
    """Submits a Google Sheets API call to the background executor and clears cache upon completion."""
    def wrapped(*a, **kw):
        try:
            fn(*a, **kw)
        finally:
            clear_cache()
    try:
        sheets_executor.submit(wrapped, *args, **kwargs)
    except Exception as e:
        print(f"[sheets_executor] Error submitting task: {e}")

load_dotenv()

app = Flask(__name__)
app.secret_key = 'cyl-tracker-secret-2026'

# ── Gas Bank helpers ─────────────────────────────────────────────────────────
import re as _re
_GAS_BANK_RE = _re.compile(r'^(GASBANK|GB)[\s_-]*(\d+)$', _re.IGNORECASE)

def is_gas_bank(uid: str) -> bool:
    """Return True if uid is a Gas Bank ID (GB-NNN, gb101, GASBANK-101, etc.)."""
    return bool(_GAS_BANK_RE.match((uid or '').strip()))

def normalize_gas_bank_uid(uid: str) -> str:
    """Normalize any Gas Bank variant to canonical GB-NNN at entry time.
    gb101 / GB101 / GASBANK-101 / GB 101  →  GB-101
    Non-gas-bank UIDs are returned stripped+uppercased unchanged."""
    m = _GAS_BANK_RE.match((uid or '').strip())
    if m:
        return f"GB-{m.group(2)}"
    return (uid or '').strip().upper()

# Register as Jinja2 global so templates can call is_gas_bank() directly
app.jinja_env.globals['is_gas_bank'] = is_gas_bank
# ─────────────────────────────────────────────────────────────────────────────

# Flask-Compress: compress text responses only, exclude already-compressed/binary exports
app.config['COMPRESS_MIMETYPES'] = [
    'text/html',
    'text/css',
    'text/xml',
    'text/javascript',
    'application/json',
    'application/javascript',
    'image/svg+xml'
]
app.config['COMPRESS_LEVEL'] = 6
app.config['COMPRESS_MIN_SIZE'] = 500
app.config['COMPRESS_ALGORITHM'] = ['br', 'gzip']
Compress(app)

@app.template_filter('strip')
def strip_filter(s):
    if s is None:
        return ''
    if isinstance(s, str):
        return s.strip()
    return str(s).strip()

@app.template_filter('to_ist')
def to_ist_filter(dt):
    if dt is None:
        return ''
    if isinstance(dt, str):
        return dt
    try:
        ist_time = dt + timedelta(hours=5, minutes=30)
        return ist_time.strftime('%H:%M')
    except Exception as e:
        print("Error formatting to IST:", e)
        return ''


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Groq AI Setup ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
_groq_client = None

def _get_groq():
    global _groq_client
    if _groq_client is not None:
        return _groq_client
    api_key = os.environ.get('GROQ_API_KEY', '')
    if not api_key:
        return None
    try:
        from groq import Groq
        _groq_client = Groq(api_key=api_key)
        return _groq_client
    except Exception as e:
        print(f"[Groq] Init error: {e}")
        return None


def _build_dashboard_context():
    """Build a comprehensive text snapshot of current operations for Gemini."""
    lines = []
    today_str = date.today().strftime('%d-%m-%Y')
    lines.append(f"Today's date: {today_str}")

    # Outstanding data
    try:
        from models import CustomerMap
        all_cm = CustomerMap.query.all()
        customer_totals = {}
        for row in all_cm:
            c = row.customer or 'Unknown'
            if c not in customer_totals:
                customer_totals[c] = {'count': 0, 'last': row.scan_date or ''}
            customer_totals[c]['count'] += 1
            if row.scan_date and row.scan_date > customer_totals[c]['last']:
                customer_totals[c]['last'] = row.scan_date

        total_out = sum(v['count'] for v in customer_totals.values())
        lines.append(f"Total cylinders outstanding: {total_out} across {len(customer_totals)} customers")

        # Age buckets using Scan table
        from models import Scan
        today = date.today()
        buckets = {'0_7': 0, '7_30': 0, '30_60': 0, '60_plus': 0}
        top_customers = sorted(customer_totals.items(), key=lambda x: x[1]['count'], reverse=True)[:8]
        for cname, cdata in top_customers:
            pass  # used below

        lines.append(f"High outstanding customers (>10 cylinders): {sum(1 for v in customer_totals.values() if v['count'] > 10)}")

        top5 = sorted(customer_totals.items(), key=lambda x: x[1]['count'], reverse=True)[:5]
        lines.append("Top 5 customers by outstanding:")
        for cname, cdata in top5:
            lines.append(f"  - {cname}: {cdata['count']} cylinders (last activity: {cdata['last']})")

        # Scan stats
        scan_rows = Scan.query.filter_by(scan_date=today_str).all()
        deliveries = sum(1 for r in scan_rows if r.action == 'Delivery')
        collections = sum(1 for r in scan_rows if r.action == 'Collection')
        fillings = sum(1 for r in scan_rows if r.action == 'Filling')
        lines.append(f"Today's scans: {len(scan_rows)} total ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â {deliveries} deliveries, {collections} collections, {fillings} fillings")

        # This week vs last week
        week_ago = (today - timedelta(days=7)).strftime('%d-%m-%Y')
        two_weeks_ago = (today - timedelta(days=14)).strftime('%d-%m-%Y')
        this_week_scans = Scan.query.filter(Scan.scan_date >= week_ago).count()
        last_week_scans = Scan.query.filter(
            Scan.scan_date >= two_weeks_ago,
            Scan.scan_date < week_ago
        ).count()
        lines.append(f"This week scans: {this_week_scans} (last week: {last_week_scans})")

        # Driver stats today
        driver_counts = {}
        for r in scan_rows:
            d = r.driver or 'Unknown'
            driver_counts[d] = driver_counts.get(d, 0) + 1
        if driver_counts:
            lines.append("Driver scan counts today: " + ", ".join(f"{d}: {c}" for d, c in sorted(driver_counts.items(), key=lambda x: -x[1])))

    except Exception as e:
        lines.append(f"(Could not load full data: {e})")

    return "\n".join(lines)


def _build_cylinder_context(uid):
    """Fetch full data for a specific cylinder UID."""
    lines = [f"Cylinder UID: {uid}"]
    try:
        from models import Cylinder, Scan, CylinderMaintenance
        cyl = Cylinder.query.filter_by(uid=uid).first()
        if cyl:
            lines.append(f"Gas type: {cyl.gas_type or 'Unknown'}")
            lines.append(f"Cylinder type: {cyl.cylinder_type or 'Unknown'}")
            lines.append(f"Current owner/location: {cyl.owner or cyl.location or 'Unknown'}")
            lines.append(f"Status: {cyl.status or 'Unknown'}")
            lines.append(f"Last activity date: {cyl.last_activity_date or 'Unknown'}")
        else:
            lines.append("Cylinder not found in master record.")

        maint = CylinderMaintenance.query.filter_by(cylinder_uid=uid).first()
        if maint:
            lines.append(f"Manufacture date: {maint.manufacture_date or 'N/A'}")
            lines.append(f"Last hydro test: {maint.last_hydro_date or 'N/A'}")
            lines.append(f"Next hydro due: {maint.next_hydro_due or 'N/A'}")
            lines.append(f"Hydro test status: {maint.hydro_test_status or 'N/A'}")

        scans = Scan.query.filter_by(cylinder_uid=uid).order_by(Scan.id.desc()).limit(15).all()
        if scans:
            lines.append(f"Last {len(scans)} scan records (newest first):")
            for s in scans:
                lines.append(f"  - {s.scan_date} {s.scan_time or ''}: {s.action} at {s.customer or 'Depot'} by {s.driver or 'N/A'}")
        else:
            lines.append("No scan records found for this cylinder.")
    except Exception as e:
        lines.append(f"Error fetching cylinder data: {e}")

    return "\n".join(lines)


def _build_customer_context(customer_name):
    """Fetch outstanding + scan history for a specific customer."""
    lines = [f"Customer: {customer_name}"]
    try:
        from models import CustomerMap, Scan
        cm_rows = CustomerMap.query.filter_by(customer=customer_name).all()
        lines.append(f"Currently outstanding cylinders: {len(cm_rows)}")
        if cm_rows:
            for row in cm_rows[:10]:
                lines.append(f"  - UID: {row.cylinder_uid or 'N/A'}, since: {row.scan_date or 'N/A'}")

        scans = Scan.query.filter_by(customer=customer_name).order_by(Scan.id.desc()).limit(20).all()
        if scans:
            lines.append(f"Last {len(scans)} scan records:")
            for s in scans:
                lines.append(f"  - {s.scan_date} {s.scan_time or ''}: {s.action}, UID: {s.cylinder_uid}, Driver: {s.driver or 'N/A'}")
        else:
            lines.append("No scan records found for this customer.")
    except Exception as e:
        lines.append(f"Error fetching customer data: {e}")

    return "\n".join(lines)


def _detect_uid_in_question(text):
    """Return cylinder UID if one is found in the question text."""
    try:
        from models import Cylinder
        all_uids = [c.uid for c in Cylinder.query.with_entities(Cylinder.uid).all()]
        text_upper = text.upper()
        for uid in all_uids:
            if uid.upper() in text_upper:
                return uid
    except Exception:
        pass
    return None


def _detect_customer_in_question(text):
    """Return customer name if one is found (fuzzy) in the question text."""
    try:
        from models import CustomerMap
        customers = list(set(
            r.customer for r in CustomerMap.query.with_entities(CustomerMap.customer).distinct().all()
            if r.customer
        ))
        text_lower = text.lower()
        for cname in sorted(customers, key=len, reverse=True):
            if cname.lower() in text_lower:
                return cname
    except Exception:
        pass
    return None


def _get_ai_insights(force=False):
    """Return cached AI insights or generate fresh ones from Gemini."""
    CACHE_KEY = 'ai_insights_cache'
    TIME_KEY = 'ai_insights_generated_at'
    MAX_AGE_SECONDS = 3600  # 1 hour

    if not force:
        cached = get_setting(CACHE_KEY, '')
        cached_time = get_setting(TIME_KEY, '')
        if cached and cached_time:
            try:
                generated_at = datetime.fromisoformat(cached_time)
                age = (datetime.utcnow() - generated_at).total_seconds()
                if age < MAX_AGE_SECONDS:
                    import json
                    return json.loads(cached), int(age)
            except Exception:
                pass

    client = _get_groq()
    if not client:
        return ['ÃƒÂ¢Ã…Â¡ÃƒÂ¯ Groq API key not configured. Add GROQ_API_KEY to environment variables.'], -1

    try:
        context = _build_dashboard_context()
        prompt = f"""You are an operations analyst for Noble Air Gases, a gas cylinder distribution company in India.
Analyze the following operational data and write exactly 5 concise insights for the admin.

Rules:
- Each insight must be 1-2 sentences max
- Be specific: use actual numbers and names from the data
- Start each with exactly one emoji: ÃƒÂ¢Ã…Â¡ÃƒÂ¯ (risk/alert), ÃƒÂ°Ã…Â¸Ã¢â‚¬Å“Ã‹â€  (trend), ÃƒÂ¢Ã…â€œÃ¢â‚¬Â¦ (good news), or ÃƒÂ°Ã…Â¸Ã¢â‚¬â„¢ (action needed)
- Write in plain English, no jargon
- If data is all zeros or empty, note that operations haven't started yet and suggest syncing data

Operational Data:
{context}

Return exactly 5 bullet points, one per line, no numbering, no extra text."""

        response = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.3,
            max_completion_tokens=500
        )
        raw = response.choices[0].message.content.strip()
        insights = [line.strip() for line in raw.split('\n') if line.strip()][:6]

        import json
        set_setting(CACHE_KEY, json.dumps(insights))
        set_setting(TIME_KEY, datetime.utcnow().isoformat())
        return insights, 0
    except Exception as e:
        print(f"[Groq] Insights generation error: {e}")
        cached = get_setting(CACHE_KEY, '')
        if cached:
            import json
            return json.loads(cached), -2  # -2 = using stale cache
        return ['ÃƒÂ¢Ã…Â¡ÃƒÂ¯ Could not generate insights: Failed, please try again.'], -1


# SQLAlchemy Database Configuration
db_url = os.environ.get('DATABASE_URL')
if not db_url:
    print("[warning] DATABASE_URL environment variable is not set. Falling back to Google Sheets for operations.")
    db_url = 'sqlite:///:memory:'
# Fix: Render sometimes sets postgresql+psycopg:// (psycopg v3) but we use psycopg2-binary.
# Replace both postgresql:// and postgresql+psycopg:// with postgresql+psycopg2://
if db_url.startswith('postgresql+psycopg://'):
    db_url = db_url.replace('postgresql+psycopg://', 'postgresql+psycopg2://', 1)
elif db_url.startswith('postgres://'):
    db_url = db_url.replace('postgres://', 'postgresql+psycopg2://', 1)
elif db_url.startswith('postgresql://'):
    db_url = db_url.replace('postgresql://', 'postgresql+psycopg2://', 1)
app.config['SQLALCHEMY_DATABASE_URI'] = db_url
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SQLALCHEMY_ENGINE_OPTIONS'] = {
    'pool_pre_ping': True,
    'pool_recycle': 300,
    'pool_size': 10,
    'max_overflow': 20,
    'connect_args': {'connect_timeout': 3}
}
db.init_app(app)

# In-memory TTL data cache configurations
_data_cache = {
    'scans'              : None, 'scans_time'          : 0,
    'map'                : None, 'map_time'            : 0,
    'cylinders'          : None, 'cylinders_time'      : 0,
    'maintenance'        : None, 'maintenance_time'    : 0,
    'customer_names'     : None, 'customer_names_time' : 0,
    'customer_emails'    : None, 'customer_emails_time': 0,
    'customer_info'      : None, 'customer_info_time'  : 0,
    'products'           : None, 'products_time'       : 0,
    'events'             : None, 'events_time'         : 0,
    'outstanding'        : None, 'outstanding_time'    : 0,
    'aging'              : None, 'aging_time'          : 0,
    'movement'           : None, 'movement_time'       : 0,
}
_settings_cache = {}
CACHE_TTL = 60  # seconds

def clear_cache():
    """Wipes every cached value so the next read fetches fresh data."""
    for key in list(_data_cache.keys()):
        _data_cache[key] = 0 if key.endswith('_time') else None
    _settings_cache.clear()

# Auto-create any missing tables on startup (safe — checkfirst=True skips existing tables)
with app.app_context():
    try:
        db.create_all()
    except Exception as e:
        print("[startup] Warning: Could not create tables (DB unreachable or timeout):", e)
    if os.environ.get('DATABASE_URL'):
        try:
            from sqlalchemy import text
            db.session.execute(text("ALTER TABLE scans ADD COLUMN IF NOT EXISTS gas_type VARCHAR(50);"))
            db.session.execute(text("ALTER TABLE scans ADD COLUMN IF NOT EXISTS entry_source VARCHAR(50) DEFAULT 'qr';"))
            db.session.execute(text("ALTER TABLE scans ADD COLUMN IF NOT EXISTS cylinder_type VARCHAR(50) DEFAULT 'Standard';"))
            db.session.execute(text("ALTER TABLE accounts_batch_items ADD COLUMN IF NOT EXISTS cylinder_type VARCHAR(50) DEFAULT 'Standard';"))
            db.session.execute(text("ALTER TABLE admin_scan_logs ADD COLUMN IF NOT EXISTS cylinder_type VARCHAR(50) DEFAULT 'Standard';"))
            db.session.execute(text("ALTER TABLE products ADD COLUMN IF NOT EXISTS entry_source VARCHAR(50) DEFAULT 'qr';"))
            # Auto-add new internal log context fields
            db.session.execute(text("ALTER TABLE admin_scan_logs ADD COLUMN IF NOT EXISTS entry_source VARCHAR(50) DEFAULT 'qr';"))
            db.session.execute(text("ALTER TABLE admin_scan_logs ADD COLUMN IF NOT EXISTS last_known_customer VARCHAR(255);"))
            db.session.execute(text("ALTER TABLE admin_scan_logs ADD COLUMN IF NOT EXISTS last_activity_date VARCHAR(50);"))
            db.session.execute(text("ALTER TABLE admin_scan_logs ADD COLUMN IF NOT EXISTS days_outstanding INTEGER;"))
            db.session.execute(text("ALTER TABLE customers ADD COLUMN IF NOT EXISTS gst_number VARCHAR(100);"))
            db.session.execute(text("ALTER TABLE accounts_batch_items ADD COLUMN IF NOT EXISTS status VARCHAR(50) DEFAULT 'Registered';"))
            db.session.execute(text("ALTER TABLE vehicle_refuellings ADD COLUMN IF NOT EXISTS fuel_rate_per_litre NUMERIC(10, 2);"))
            db.session.execute(text("ALTER TABLE vehicle_refuellings ADD COLUMN IF NOT EXISTS fuel_pump VARCHAR(150);"))
            db.session.execute(text("ALTER TABLE vehicle_refuellings ADD COLUMN IF NOT EXISTS payment_status VARCHAR(20) DEFAULT 'unpaid';"))
            db.session.execute(text("ALTER TABLE vehicle_refuellings ADD COLUMN IF NOT EXISTS paid_date VARCHAR(50);"))
            db.session.execute(text("ALTER TABLE vehicle_refuellings ADD COLUMN IF NOT EXISTS payment_ref VARCHAR(100);"))
            # Auto-create cylinder_aliases and gas_type_history if missing
            db.session.execute(text("""
                CREATE TABLE IF NOT EXISTS cylinder_aliases (
                    id SERIAL PRIMARY KEY,
                    cylinder_id INTEGER REFERENCES cylinders(id) ON DELETE CASCADE,
                    alias_name VARCHAR(100) UNIQUE NOT NULL,
                    created_by VARCHAR(50),
                    created_at TIMESTAMP DEFAULT NOW()
                );
            """))
            db.session.execute(text("""
                CREATE TABLE IF NOT EXISTS gas_type_history (
                    id SERIAL PRIMARY KEY,
                    cylinder_id INTEGER REFERENCES cylinders(id) ON DELETE CASCADE,
                    old_gas_type VARCHAR(50),
                    new_gas_type VARCHAR(50),
                    changed_by VARCHAR(50),
                    entry_source VARCHAR(50) DEFAULT 'qr',
                    changed_at TIMESTAMP DEFAULT NOW()
                );
            """))
            db.session.execute(text("ALTER TABLE cylinders ADD COLUMN IF NOT EXISTS id_history TEXT DEFAULT '';"))
            db.session.execute(text("""
                CREATE TABLE IF NOT EXISTS pending_cylinder_reviews (
                    id SERIAL PRIMARY KEY,
                    entered_id VARCHAR(100) NOT NULL,
                    scan_date VARCHAR(50) NOT NULL,
                    scan_time VARCHAR(50),
                    staff_member VARCHAR(100),
                    customer VARCHAR(255),
                    action VARCHAR(50),
                    gas_type VARCHAR(50),
                    status VARCHAR(20) DEFAULT 'pending',
                    resolved_by VARCHAR(100),
                    resolved_at TIMESTAMP,
                    mapped_to_uid VARCHAR(100),
                    notes TEXT,
                    created_at TIMESTAMP DEFAULT NOW()
                );
            """))
            db.session.commit()
            clear_cache()
            print("[startup] Checked and added pending_cylinder_reviews table and cylinders.id_history.")
        except Exception as e:
            print("[startup] table alter check failed:", e)

    # Create accounts tables if they don't exist
    try:
        from sqlalchemy import text as sa_text
        db.session.execute(sa_text("""
            CREATE TABLE IF NOT EXISTS accounts_batches (
                id SERIAL PRIMARY KEY,
                batch_ref VARCHAR(30) UNIQUE,
                batch_date VARCHAR(50) NOT NULL,
                batch_time VARCHAR(50),
                customer VARCHAR(255),
                admin_name VARCHAR(100),
                status VARCHAR(20) DEFAULT 'Pending',
                billed_at TIMESTAMP,
                billed_by VARCHAR(100),
                notes TEXT,
                created_at TIMESTAMP DEFAULT NOW()
            );
        """))
        db.session.execute(sa_text("""
            CREATE TABLE IF NOT EXISTS accounts_batch_items (
                id SERIAL PRIMARY KEY,
                batch_id INTEGER REFERENCES accounts_batches(id) ON DELETE CASCADE,
                cylinder_uid VARCHAR(100),
                gas_type VARCHAR(50)
            );
        """))
        db.session.commit()
        clear_cache()
        print("[startup] Accounts tables verified/created.")
    except Exception as e:
        db.session.rollback()
        print("[startup] Accounts table creation failed:", e)

    # Create driver_jobs table if not exists
    try:
        from sqlalchemy import text as sa_text2
        db.session.execute(sa_text2("""
            CREATE TABLE IF NOT EXISTS driver_jobs (
                id SERIAL PRIMARY KEY,
                job_ref VARCHAR(30) UNIQUE,
                driver_username VARCHAR(100) NOT NULL,
                customer VARCHAR(255) NOT NULL,
                action VARCHAR(20) NOT NULL,
                status VARCHAR(20) DEFAULT 'Pending',
                queue_position INTEGER DEFAULT 0,
                assigned_by VARCHAR(100),
                assigned_at TIMESTAMP DEFAULT NOW(),
                completed_at TIMESTAMP,
                notes VARCHAR(255)
            );
        """))
        db.session.commit()
        clear_cache()
        print("[startup] driver_jobs table verified/created.")
    except Exception as e:
        db.session.rollback()
        print("[startup] driver_jobs table creation failed:", e)

    # Create vehicle fuel tracking tables if they don't exist
    try:
        from sqlalchemy import text as sa_veh
        db.session.execute(sa_veh("""
            CREATE TABLE IF NOT EXISTS vehicles (
                id SERIAL PRIMARY KEY,
                vehicle_number VARCHAR(50) UNIQUE NOT NULL,
                registration_number VARCHAR(50),
                vehicle_type VARCHAR(50),
                fuel_type VARCHAR(20),
                status VARCHAR(20) DEFAULT 'active',
                notes TEXT,
                created_at TIMESTAMP DEFAULT NOW(),
                updated_at TIMESTAMP DEFAULT NOW()
            );
        """))
        db.session.execute(sa_veh("""
            CREATE TABLE IF NOT EXISTS vehicle_refuellings (
                id SERIAL PRIMARY KEY,
                vehicle_id INTEGER NOT NULL REFERENCES vehicles(id) ON DELETE CASCADE,
                fuel_date VARCHAR(50) NOT NULL,
                fuel_quantity_litres NUMERIC(10,3) NOT NULL,
                fuel_price_total NUMERIC(12,2) NOT NULL,
                starting_odometer_km NUMERIC(12,2) NOT NULL,
                ending_odometer_km NUMERIC(12,2) NOT NULL,
                distance_km NUMERIC(10,2) NOT NULL,
                mileage_km_per_litre NUMERIC(8,3) NOT NULL,
                driver_name VARCHAR(100),
                receipt_number VARCHAR(100),
                notes TEXT,
                created_at TIMESTAMP DEFAULT NOW()
            );
        """))
        db.session.execute(sa_veh("CREATE INDEX IF NOT EXISTS idx_vr_vehicle_id ON vehicle_refuellings(vehicle_id);"))
        db.session.execute(sa_veh("CREATE INDEX IF NOT EXISTS idx_vr_fuel_date ON vehicle_refuellings(fuel_date);"))
        db.session.execute(sa_veh("CREATE INDEX IF NOT EXISTS idx_vr_start_odo ON vehicle_refuellings(starting_odometer_km);"))
        db.session.execute(sa_veh("CREATE INDEX IF NOT EXISTS idx_vr_end_odo ON vehicle_refuellings(ending_odometer_km);"))
        db.session.execute(sa_veh("CREATE INDEX IF NOT EXISTS idx_vehicles_status ON vehicles(status);"))
        db.session.commit()
        clear_cache()
        print("[startup] Vehicle fuel tracking tables verified/created.")
    except Exception as e:
        db.session.rollback()
        print("[startup] Vehicle tables creation failed:", e)

    print("[startup] DB tables verified/created.")

# Session Security Configuration
app.config['SESSION_COOKIE_HTTPONLY'] = True
app.config['SESSION_COOKIE_SAMESITE'] = 'Lax'
app.config['SESSION_COOKIE_SECURE'] = not os.environ.get('FLASK_DEBUG') == '1'
app.config['PERMANENT_SESSION_LIFETIME'] = timedelta(days=7)


@app.context_processor
def static_version_processor():
    def static_v(filename):
        try:
            full_path = os.path.join(app.static_folder or 'static', filename)
            if os.path.exists(full_path):
                return f"/static/{filename}?v={int(os.path.getmtime(full_path))}"
        except Exception:
            pass
        return f"/static/{filename}"
    return dict(static_v=static_v)


@app.after_request
def add_header(response):
    # Serve static assets with public immutable caching, excluding manifest.json
    if request.path.startswith('/static/'):
        if not request.path.endswith('manifest.json'):
            response.headers['Cache-Control'] = 'public, max-age=31536000, immutable'
    else:
        # Prevent browser and CDN caching for all dynamic endpoints and /sw.js
        response.headers['Cache-Control'] = 'no-store, no-cache, must-revalidate, post-check=0, pre-check=0, max-age=0'
        response.headers['Pragma'] = 'no-cache'
        response.headers['Expires'] = '-1'
    return response



SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

creds = Credentials.from_service_account_file(
    "credentials.json",
    scopes=SCOPES
)
client = gspread.authorize(creds)

SPREADSHEET_NAME    = "Cylinder Tracking"
SCAN_SHEET_NAME     = "Sheet1"
MAP_SHEET_NAME      = "Customer Map"
USERS_SHEET_NAME    = "Users"
CUSTOMER_SHEET_NAME = "Customers"
CYLINDER_SHEET_NAME = "Cylinders"
CYLINDER_MAINT_NAME = "Cylinder Maintenance"
BULK_TANKS_NAME     = "Bulk Tanks"
PRODUCTS_SHEET_NAME = "Products"

# Cache worksheet objects at startup to avoid roundtrip sheet lookup calls
try:
    doc = client.open(SPREADSHEET_NAME)
    scan_ws = doc.worksheet(SCAN_SHEET_NAME)
    map_ws = doc.worksheet(MAP_SHEET_NAME)
    users_ws = doc.worksheet(USERS_SHEET_NAME)
    customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
    sheet = scan_ws
    try:
        cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
    except Exception:
        cyl_ws = None
    try:
        cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
    except Exception:
        cyl_maint_ws = None
    try:
        bulk_tanks_ws = doc.worksheet(BULK_TANKS_NAME)
    except Exception:
        bulk_tanks_ws = None
    try:
        products_ws = doc.worksheet(PRODUCTS_SHEET_NAME)
    except Exception:
        products_ws = None
except Exception as e:
    print("Error caching Google Sheets worksheets:", e)
    doc = None
    scan_ws = None
    map_ws = None
    users_ws = None
    customer_ws = None
    sheet = None
    cyl_ws = None
    cyl_maint_ws = None
    bulk_tanks_ws = None
    products_ws = None

# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Default products list (fallback if Products sheet not found) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
DEFAULT_PRODUCTS_CONFIG = [
    {'id': 'arg_pura',     'name': 'ARG Pura',      'gas_type': 'ARG', 'cylinder_type': 'Standard', 'gas_per_cyl': 7.0,    'unit': 'Cum', 'is_virtual': False},
    {'id': 'acm_90_10',   'name': 'ACM (90.10)_',  'gas_type': 'ACM', 'cylinder_type': 'Standard', 'gas_per_cyl': 6.3512, 'unit': 'Cum', 'is_virtual': False},
    {'id': 'co2_90_10',   'name': 'Co2 (90.10)_',  'gas_type': 'ACM', 'cylinder_type': 'Standard', 'gas_per_cyl': 1.35,   'unit': 'KG',  'is_virtual': True},
    {'id': 'co2_pure',    'name': 'Co2',            'gas_type': 'CO2', 'cylinder_type': 'Standard', 'gas_per_cyl': 30.0,   'unit': 'KG',  'is_virtual': False},
    {'id': 'n2_cyl',      'name': 'N2 Cyl',         'gas_type': 'N2',  'cylinder_type': 'Standard', 'gas_per_cyl': 7.0,    'unit': 'Cum', 'is_virtual': False},
    {'id': 'oxygen_pure', 'name': 'OXYGEN',          'gas_type': 'OXY', 'cylinder_type': 'Standard', 'gas_per_cyl': 7.0,    'unit': 'Cum', 'is_virtual': False},
    {'id': 'ahm_92_08',   'name': 'AHM(92.08)',     'gas_type': 'AHM', 'cylinder_type': 'Standard', 'gas_per_cyl': 6.92,   'unit': 'Cum', 'is_virtual': False},
    {'id': 'ahm_98_02',   'name': 'AHM (98.02)',    'gas_type': 'AHM', 'cylinder_type': 'Standard', 'gas_per_cyl': 6.98,   'unit': 'Cum', 'is_virtual': False},
    {'id': 'arg_dura',    'name': 'ARG Dura',       'gas_type': 'ARG', 'cylinder_type': 'Dura',     'gas_per_cyl': 0.0,    'unit': 'Cum', 'is_virtual': False},
    {'id': 'n2_dura',     'name': 'N2Dura',         'gas_type': 'N2',  'cylinder_type': 'Dura',     'gas_per_cyl': 0.88,   'unit': 'Cum', 'is_virtual': False},
    {'id': 'oxygen_dura', 'name': 'Oxygen Dura',    'gas_type': 'OXY', 'cylinder_type': 'Dura',     'gas_per_cyl': 0.0,    'unit': 'Cum', 'is_virtual': False},
]

def get_products_config():
    """Reads product rows from cache, then DB, then Google Sheets."""
    now = time.time()
    if _data_cache['products'] is not None and (now - _data_cache['products_time']) < CACHE_TTL:
        return _data_cache['products']

    out = None
    try:
        if os.environ.get('DATABASE_URL'):
            products = Product.query.all()
            if products:
                out = [{
                    'id':            p.product_id,
                    'name':          p.name,
                    'gas_type':      p.gas_type,
                    'cylinder_type': p.cylinder_type,
                    'gas_per_cyl':   p.gas_per_cyl,
                    'unit':          p.unit,
                    'is_virtual':    p.is_virtual,
                } for p in products]
    except Exception as e:
        try:
            db.session.rollback()
        except Exception:
            pass
        print("[db] get_products_config read error, falling back to Sheets:", e)

    if not out:
        global products_ws
        try:
            if products_ws is None and doc:
                try:
                    products_ws = doc.worksheet(PRODUCTS_SHEET_NAME)
                except Exception:
                    pass
            if products_ws is not None:
                rows = products_ws.get_all_values()
                if len(rows) >= 2:
                    config = []
                    for r in rows[1:]:  # skip header
                        if len(r) < 6 or not r[0].strip():
                            continue
                        try:
                            gas_per = float(r[4].strip()) if r[4].strip() else 0.0
                        except ValueError:
                            gas_per = 0.0
                        is_virtual = str(r[6]).strip().upper() == 'TRUE' if len(r) > 6 else False
                        config.append({
                            'id':            r[0].strip(),
                            'name':          r[1].strip(),
                            'gas_type':      r[2].strip().upper(),
                            'cylinder_type': r[3].strip().capitalize(),
                            'gas_per_cyl':   gas_per,
                            'unit':          r[5].strip(),
                            'is_virtual':    is_virtual,
                        })
                    if config:
                        out = config
        except Exception as e:
            print("get_products_config error:", e)

    final_val = out if out else DEFAULT_PRODUCTS_CONFIG
    _data_cache['products'] = final_val
    _data_cache['products_time'] = now
    return final_val

# Helper functions to fetch customer details from Google Sheets
def get_customer_names():
    now = time.time()
    if _data_cache['customer_names'] is not None and (now - _data_cache['customer_names_time']) < CACHE_TTL:
        return _data_cache['customer_names']

    result = []
    if os.environ.get('DATABASE_URL'):
        try:
            customers = Customer.query.all()
            if customers:
                names = [c.name.strip() for c in customers if c.name.strip()]
                result = sorted(list(set(names)))
        except Exception as e:
            print("[db] Error getting customer names from DB, falling back to Sheets:", e)

    if not result:
        try:
            if customer_ws is not None:
                values = customer_ws.get_all_values()
                if len(values) >= 2:
                    names = [row[1].strip() for row in values[1:] if len(row) > 1 and row[1].strip()]
                    result = sorted(list(set(names)))
        except Exception as e:
            print("Error getting customer names from sheet:", e)
            if _data_cache['customer_names'] is not None:
                return _data_cache['customer_names']

    _data_cache['customer_names'] = result
    _data_cache['customer_names_time'] = now
    return result

def get_customer_emails():
    """Returns a dict of {customer_name: email}"""
    now = time.time()
    if _data_cache['customer_emails'] is not None and (now - _data_cache['customer_emails_time']) < CACHE_TTL:
        return _data_cache['customer_emails']

    out = {}
    if os.environ.get('DATABASE_URL'):
        try:
            customers = Customer.query.all()
            if customers:
                for c in customers:
                    if c.name.strip():
                        out[c.name.strip()] = c.email.strip() if c.email else ''
        except Exception as e:
            print("[db] Error getting customer emails from DB, falling back to Sheets:", e)

    if not out:
        try:
            if customer_ws is not None:
                values = customer_ws.get_all_values()
                if len(values) >= 2:
                    for row in values[1:]:
                        if len(row) > 1 and row[1].strip():
                            name = row[1].strip()
                            email = row[2].strip() if len(row) > 2 else ''
                            out[name] = email
        except Exception as e:
            print("Error getting customer emails from sheet:", e)
            if _data_cache['customer_emails'] is not None:
                return _data_cache['customer_emails']

    _data_cache['customer_emails'] = out
    _data_cache['customer_emails_time'] = now
    return out

# Helper to ensure customers sheet has phone column D and address column E
def ensure_customer_columns():
    """Ensures that the Customers sheet contains necessary columns (Phone in D, Address in E)"""
    global customer_ws
    try:
        if customer_ws is None:
            if doc:
                try: customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
                except Exception: return
            else:
                return
        if customer_ws:
            rows = customer_ws.get_all_values()
            if len(rows) > 0:
                headers = rows[0]
                if len(headers) < 4:
                    customer_ws.update_cell(1, 4, "Phone")
                if len(headers) < 5:
                    customer_ws.update_cell(1, 5, "Address")
    except Exception as e:
        print("Error ensuring customer columns:", e)

# Backward compatibility alias
def ensure_phone_column():
    ensure_customer_columns()

def rename_customer_in_sheets(old_name, new_name):
    """Cascades a customer name change across registry, log, and map sheets, and database."""
    global cyl_ws, map_ws, scan_ws
    old_u = old_name.strip().upper()
    new_n = new_name.strip()
    
    if os.environ.get('DATABASE_URL'):
        try:
            cust = Customer.query.filter(Customer.name.ilike(old_name.strip())).first()
            if cust:
                cust.name = new_n
            cyls = Cylinder.query.filter(Cylinder.location.ilike(old_name.strip())).all()
            for c in cyls:
                c.location = new_n
            scans = Scan.query.filter(Scan.customer.ilike(old_name.strip())).all()
            for s in scans:
                s.customer = new_n
            cmaps = CustomerMap.query.filter(CustomerMap.customer.ilike(old_name.strip())).all()
            for cm in cmaps:
                cm.customer = new_n
            db.session.commit()
            clear_cache()
            print(f"[db] Cascaded customer rename from '{old_name}' to '{new_name}' in DB.")
        except Exception as e:
            db.session.rollback()
            print("[db] Error cascading customer rename in DB:", e)

    # 1. Update Cylinders Registry (Column F: Current Location)
    try:
        if cyl_ws is None and doc:
            try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
            except Exception: pass
        if cyl_ws:
            rows = cyl_ws.get_all_values()
            for idx, r in enumerate(rows):
                if idx == 0: continue
                if len(r) >= 6 and r[5].strip().upper() == old_u:
                    cyl_ws.update_cell(idx + 1, 6, new_n)
    except Exception as e:
        print("Error renaming customer in Cylinders registry:", e)
        
    # 2. Update Customer Map (Column G: Customer Name)
    try:
        if map_ws is None and doc:
            try: map_ws = doc.worksheet(MAP_SHEET_NAME)
            except Exception: pass
        if map_ws:
            rows = map_ws.get_all_values()
            for idx, r in enumerate(rows):
                if idx == 0: continue
                if len(r) >= 7 and r[6].strip().upper() == old_u:
                    map_ws.update_cell(idx + 1, 7, new_n)
    except Exception as e:
        print("Error renaming customer in Customer Map:", e)
        
    # 3. Update Scan Log Sheet1 (Column F: Customer)
    try:
        if scan_ws is None and doc:
            try: scan_ws = doc.worksheet(SCAN_SHEET_NAME)
            except Exception: pass
        if scan_ws:
            rows = scan_ws.get_all_values()
            for idx, r in enumerate(rows):
                if idx == 0: continue
                if len(r) >= 6 and r[5].strip().upper() == old_u:
                    scan_ws.update_cell(idx + 1, 6, new_n)
    except Exception as e:
        print("Error renaming customer in Scan Log:", e)


# ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ System Settings helpers ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
SETTINGS_SHEET_NAME = "Settings"

def get_setting(key, default_value):
    """Gets setting from memory cache first, then DB, then Google Sheets, with fallback."""
    now = time.time()
    if key in _settings_cache and (now - _settings_cache[key]['time']) < CACHE_TTL:
        return _settings_cache[key]['value']

    val_found = None
    if os.environ.get('DATABASE_URL'):
        try:
            s = SystemSetting.query.filter_by(key=key).first()
            if s:
                val_found = s.value
        except Exception as e:
            print("[settings] Error reading setting from DB:", e)
            
    # Try reading from Sheets if not found in DB
    if val_found is None:
        global doc
        if doc:
            try:
                ws = doc.worksheet(SETTINGS_SHEET_NAME)
                records = ws.get_all_values()
                for r in records:
                    if len(r) >= 2 and r[0].strip().lower() == key.strip().lower():
                        val_found = r[1].strip()
                        # Cache in DB if possible
                        if os.environ.get('DATABASE_URL') and val_found:
                            try:
                                s = SystemSetting(key=key, value=val_found)
                                db.session.add(s)
                                db.session.commit()
                                clear_cache()
                            except Exception:
                                db.session.rollback()
                        break
            except Exception as e:
                print(f"[settings] Error reading '{key}' from sheets:", e)
    
    final_val = val_found if val_found is not None else default_value
    _settings_cache[key] = {'value': final_val, 'time': now}
    return final_val

def set_setting(key, value):
    """Sets setting in DB and updates Google Sheets in the background."""
    if os.environ.get('DATABASE_URL'):
        try:
            s = SystemSetting.query.filter_by(key=key).first()
            if not s:
                s = SystemSetting(key=key, value=value)
                db.session.add(s)
            else:
                s.value = value
            db.session.commit()
            clear_cache()
        except Exception as e:
            db.session.rollback()
            print("[settings] Error saving setting to DB:", e)
            
    # Background update to Google Sheets
    def background_save_setting_sheets():
        global doc
        if not doc:
            return
        try:
            try:
                ws = doc.worksheet(SETTINGS_SHEET_NAME)
            except Exception:
                # Create the worksheet if missing
                ws = doc.add_worksheet(title=SETTINGS_SHEET_NAME, rows=50, cols=2)
                ws.append_row(["Setting Key", "Setting Value"])
                
            rows = ws.get_all_values()
            row_num = None
            for idx, r in enumerate(rows):
                if len(r) > 0 and r[0].strip().lower() == key.strip().lower():
                    row_num = idx + 1
                    break
            if row_num:
                ws.update(f'B{row_num}', [[value]])
            else:
                ws.append_row([key, value])
        except Exception as se:
            print("[sheets] Error saving setting to Sheets:", se)

    async_sheets_write(background_save_setting_sheets)


# ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Cylinder Registry helpers ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
def get_all_cylinders():
    """Returns list of dicts from Cylinders table, falling back to Sheets."""
    now = time.time()
    if _data_cache['cylinders'] is not None and (now - _data_cache['cylinders_time']) < CACHE_TTL:
        return _data_cache['cylinders']

    out = None
    if os.environ.get('DATABASE_URL'):
        try:
            cyls = Cylinder.query.all()
            if cyls:
                out = [{
                    'uid'           : c.uid,
                    'gas_type'      : c.gas_type or '',
                    'cylinder_type' : c.cylinder_type or '',
                    'owner'         : c.owner or '',
                    'status'        : c.status or 'Active',
                    'location'      : c.location or 'Depot',
                    'last_activity' : c.last_activity_date or '',
                } for c in cyls]
        except Exception as e:
            print("[db] Error getting cylinders from DB, falling back to Sheets:", e)

    if out is None:
        global cyl_ws
        try:
            if cyl_ws is None:
                if doc:
                    try:
                        cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                    except Exception:
                        pass
            if cyl_ws is not None:
                rows = cyl_ws.get_all_values()
                if len(rows) >= 2:
                    out = []
                    for r in rows[1:]:
                        if len(r) >= 1 and r[0].strip():
                            out.append({
                                'uid'           : r[0].strip() if len(r) > 0 else '',
                                'gas_type'      : r[1].strip() if len(r) > 1 else '',
                                'cylinder_type' : r[2].strip() if len(r) > 2 else '',
                                'owner'         : r[3].strip() if len(r) > 3 else '',
                                'status'        : r[4].strip() if len(r) > 4 else 'Active',
                                'location'      : r[5].strip() if len(r) > 5 else 'Depot',
                                'last_activity' : r[6].strip() if len(r) > 6 else '',
                            })
        except Exception as e:
            print("Error reading cylinders sheet:", e)

    if out is None:
        out = _data_cache['cylinders'] if _data_cache['cylinders'] is not None else []
    else:
        _data_cache['cylinders'] = out
        _data_cache['cylinders_time'] = now

    return out

def get_all_maintenance():
    """Returns dict of {uid: maintenance_dict} from Cylinder Maintenance table, falling back to Sheets."""
    now = time.time()
    if _data_cache['maintenance'] is not None and (now - _data_cache['maintenance_time']) < CACHE_TTL:
        return _data_cache['maintenance']

    out = None
    if os.environ.get('DATABASE_URL'):
        try:
            maints = CylinderMaintenance.query.all()
            if maints:
                out = {}
                for m in maints:
                    if m.cylinder_uid:
                        out[m.cylinder_uid] = {
                            'uid'              : m.cylinder_uid,
                            'water_capacity'   : m.water_capacity or '',
                            'fill_pressure'    : m.fill_pressure or '',
                            'gas_capacity'     : m.gas_capacity or '',
                            'unit'             : m.unit or '',
                            'is_mixture'       : m.is_mixture or 'No',
                            'mix_ratio'        : m.mix_ratio or '',
                            'manufacture_date' : m.manufacture_date or '',
                            'last_hydro_date'  : m.last_hydro_date or '',
                            'next_hydro_due'   : m.next_hydro_due or '',
                            'hydro_test_status': m.hydro_test_status or '',
                            'cert_no'          : m.cert_no or '',
                            'is_uhp'           : m.is_uhp or 'No',
                        }
        except Exception as e:
            print("[db] Error getting maintenance data from DB, falling back to Sheets:", e)

    if out is None:
        global cyl_maint_ws
        try:
            if cyl_maint_ws is None:
                if doc:
                    try:
                        cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                    except Exception:
                        pass
            if cyl_maint_ws is not None:
                rows = cyl_maint_ws.get_all_values()
                if len(rows) >= 2:
                    out = {}
                    for r in rows[1:]:
                        if len(r) >= 1 and r[0].strip():
                            uid = r[0].strip()
                            out[uid] = {
                                'uid'              : uid,
                                'water_capacity'   : r[1].strip() if len(r) > 1 else '',
                                'fill_pressure'    : r[2].strip() if len(r) > 2 else '',
                                'gas_capacity'     : r[3].strip() if len(r) > 3 else '',
                                'unit'             : r[4].strip() if len(r) > 4 else '',
                                'is_mixture'       : r[5].strip() if len(r) > 5 else 'No',
                                'mix_ratio'        : r[6].strip() if len(r) > 6 else '',
                                'manufacture_date' : r[7].strip() if len(r) > 7 else '',
                                'last_hydro_date'  : r[8].strip() if len(r) > 8 else '',
                                'next_hydro_due'   : r[9].strip() if len(r) > 9 else '',
                                'hydro_test_status': r[10].strip() if len(r) > 10 else '',
                                'cert_no'          : r[11].strip() if len(r) > 11 else '',
                                'is_uhp'           : r[12].strip() if len(r) > 12 else 'No',
                            }
        except Exception as e:
            print("Error getting maintenance data:", e)

    if out is None:
        out = _data_cache['maintenance'] if _data_cache['maintenance'] is not None else {}
    else:
        _data_cache['maintenance'] = out
        _data_cache['maintenance_time'] = now

    return out

def compute_hydro_badge(next_hydro_due_str):
    """Returns ('OK'|'Due Soon'|'Overdue'|'Not Set') based on next_hydro_due date string."""
    if not next_hydro_due_str:
        return 'Not Set'
    d = parse_date(next_hydro_due_str)
    if not d:
        return 'Not Set'
    today = date.today()
    delta = (d - today).days
    if delta < 0:
        return 'Overdue'
    elif delta <= 30:
        return 'Due Soon'
    else:
        return 'OK'

def merge_cylinder_data():
    """Merges Cylinders + Cylinder Maintenance sheets, computes hydro badge, and merges history/customer logs."""
    cylinders   = get_all_cylinders()
    maintenance = get_all_maintenance()
    
    # Load last customer mappings ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â use an optimised query that only fetches
    # the most-recent scan per cylinder instead of loading all scan rows.
    last_customers = {}
    try:
        if os.environ.get('DATABASE_URL'):
            from sqlalchemy import func
            # Subquery: max id per cylinder_uid (proxy for most-recent)
            sub = (
                db.session.query(
                    Scan.cylinder_uid,
                    func.max(Scan.id).label('max_id')
                )
                .filter(Scan.customer != None, Scan.customer != '')
                .group_by(Scan.cylinder_uid)
                .subquery()
            )
            rows = (
                db.session.query(Scan.cylinder_uid, Scan.customer)
                .join(sub, (Scan.cylinder_uid == sub.c.cylinder_uid) & (Scan.id == sub.c.max_id))
                .all()
            )
            for uid, customer in rows:
                if uid:
                    last_customers[uid.strip().upper()] = customer
        else:
            scans = get_scan_rows()
            for s in reversed(scans):
                uid_upper = s['uid'].strip().upper()
                if uid_upper not in last_customers and s.get('customer'):
                    last_customers[uid_upper] = s['customer']
    except Exception as e:
        print("Error building last_customers map:", e)

    # Load latest DuraGasHistory mappings ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â same approach, only most-recent row per UID
    latest_history = {}
    try:
        if os.environ.get('DATABASE_URL'):
            from sqlalchemy import func
            sub2 = (
                db.session.query(
                    DuraGasHistory.cylinder_uid,
                    func.max(DuraGasHistory.id).label('max_id')
                )
                .group_by(DuraGasHistory.cylinder_uid)
                .subquery()
            )
            hist_rows = (
                db.session.query(
                    DuraGasHistory.cylinder_uid,
                    DuraGasHistory.previous_gas,
                    DuraGasHistory.purge_required
                )
                .join(sub2, (DuraGasHistory.cylinder_uid == sub2.c.cylinder_uid) & (DuraGasHistory.id == sub2.c.max_id))
                .all()
            )
            for uid, prev_gas, purge_req in hist_rows:
                if uid:
                    latest_history[uid.strip().upper()] = {
                        'previous_gas': prev_gas or '',
                        'purge_required': 'Yes' if purge_req else 'No'
                    }
    except Exception as e:
        print("Error building latest_history map:", e)

    merged = []
    for cyl in cylinders:
        maint = maintenance.get(cyl['uid'], {})
        hydro_badge = compute_hydro_badge(maint.get('next_hydro_due', ''))
        
        uid_upper = cyl['uid'].strip().upper()
        # Default Dura fields
        prev_gas = ''
        purge_req = 'No'
        last_cust = last_customers.get(uid_upper, '')
        
        hist = latest_history.get(uid_upper)
        if hist:
            prev_gas = hist['previous_gas']
            purge_req = hist['purge_required']
            
        merged.append({
            **cyl,
            **maint,
            'hydro_badge': hydro_badge,
            'previous_gas': prev_gas,
            'purge_required': purge_req,
            'last_customer': last_cust
        })
    return merged

def find_cylinder_rows(uid):
    """Returns (cyl_row_1indexed, maint_row_1indexed) for a given UID. Returns (None, None) if not found."""
    global cyl_ws, cyl_maint_ws
    cyl_row = None
    maint_row = None
    try:
        if cyl_ws:
            rows = cyl_ws.get_all_values()
            for i, r in enumerate(rows):
                if i == 0:
                    continue
                if r and r[0].strip().upper() == uid.strip().upper():
                    cyl_row = i + 1
                    break
    except Exception as e:
        print("Error finding cylinder row:", e)
    try:
        if cyl_maint_ws:
            rows = cyl_maint_ws.get_all_values()
            for i, r in enumerate(rows):
                if i == 0:
                    continue
                if r and r[0].strip().upper() == uid.strip().upper():
                    maint_row = i + 1
                    break
    except Exception as e:
        print("Error finding maintenance row:", e)
    return cyl_row, maint_row


# In-memory TTL data cache configurations
# TTL is 60s - all write routes call clear_cache() immediately after mutating
# data, so the dashboard is never stale after an intentional change.
_data_cache = {
    'scans'              : None, 'scans_time'          : 0,
    'map'                : None, 'map_time'            : 0,
    'cylinders'          : None, 'cylinders_time'      : 0,
    'maintenance'        : None, 'maintenance_time'    : 0,
    'customer_names'     : None, 'customer_names_time' : 0,
    'customer_emails'    : None, 'customer_emails_time': 0,
    'customer_info'      : None, 'customer_info_time'  : 0,
    'products'           : None, 'products_time'       : 0,
    'events'             : None, 'events_time'         : 0,
    'outstanding'        : None, 'outstanding_time'    : 0,
    'aging'              : None, 'aging_time'          : 0,
    'movement'           : None, 'movement_time'       : 0,
}
_settings_cache = {}
CACHE_TTL = 60  # seconds

def clear_cache():
    """Wipes every cached value so the next read fetches fresh data."""
    for key in list(_data_cache.keys()):
        _data_cache[key] = 0 if key.endswith('_time') else None
    _settings_cache.clear()

def sheets_write_with_retry(fn, *args, retries=3, **kwargs):
    """Call a gspread write function with exponential-backoff retry.

    Usage:  sheets_write_with_retry(ws.append_row, row_data)
    Catches rate-limit / transient errors (HTTP 429 / 503) and retries
    up to `retries` times with 1 s, 2 s, 4 s waits between attempts.
    """
    for attempt in range(retries):
        try:
            return fn(*args, **kwargs)
        except Exception as e:
            if attempt < retries - 1:
                wait = 2 ** attempt  # 1 s ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ 2 s ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ 4 s
                print(f"[sheets_write] error on attempt {attempt + 1}/{retries}, "
                      f"retrying in {wait}s: {e}")
                time.sleep(wait)
            else:
                raise



# ================================================================
#  AUTH HELPERS
# ================================================================

def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user' not in session:
            if request.is_json or request.path.startswith('/api/'):
                return jsonify({'error': 'Session expired or not logged in. Please refresh or re-login.'}), 401
            return redirect('/login')
        return f(*args, **kwargs)
    return decorated

def admin_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user' not in session:
            if request.is_json or request.path.startswith('/api/'):
                return jsonify({'error': 'Session expired or not logged in. Please refresh or re-login.'}), 401
            return redirect('/login')
        if session.get('user', {}).get('role') not in ['manager', 'owner']:
            if request.is_json or request.path.startswith('/api/'):
                return jsonify({'error': 'Unauthorized: Admin access required'}), 403
            return redirect('/login')
        return f(*args, **kwargs)
    return decorated


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ AI Insights API routes (placed after admin_required is defined) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/api/ai_insights')
@admin_required
def admin_ai_insights():
    force = request.args.get('force') == '1'
    insights, age = _get_ai_insights(force=force)
    if age >= 0:
        mins = age // 60
        age_label = 'just now' if mins == 0 else f'{mins} min ago'
    elif age == -2:
        age_label = 'cached (refresh failed)'
    else:
        age_label = ''
    return jsonify({'insights': insights, 'age': age_label})


@app.route('/admin/api/ai_chat', methods=['POST'])
@admin_required
def admin_ai_chat():
    data = request.get_json(silent=True) or {}
    question = (data.get('question') or '').strip()
    if not question:
        return jsonify({'answer': 'Please ask a question.'}), 400

    client = _get_groq()
    if not client:
        return jsonify({'answer': 'ÃƒÂ¢Ã…Â¡ÃƒÂ¯ Groq API key not configured.'}), 503

    try:
        uid = _detect_uid_in_question(question)
        customer = _detect_customer_in_question(question)

        if uid:
            context = _build_cylinder_context(uid)
            context_type = f"cylinder {uid}"
        elif customer:
            context = _build_customer_context(customer)
            context_type = f"customer {customer}"
        else:
            context = _build_dashboard_context()
            context_type = "general operations"

        prompt = f"""You are an operations assistant for Noble Air Gases, a gas cylinder distribution company in India.
Answer the admin's question using only the data provided below. Be concise (2-4 sentences max).
If the data doesn't contain enough information to answer, say so clearly.
Do not make up numbers or information not in the data.

Context ({context_type}):
{context}

Admin's question: {question}

Answer:"""

        response = client.chat.completions.create(
            model="llama-3.3-70b-versatile",
            messages=[{"role": "user", "content": prompt}],
            temperature=0.5,
            max_completion_tokens=500
        )
        answer = response.choices[0].message.content.strip()
        return jsonify({'answer': answer})
    except Exception as e:
        print(f"[Groq] Chat error: {e}")
        return jsonify({'answer': 'ÃƒÂ¢Ã…Â¡ÃƒÂ¯ Error generating response: Failed, please try again.'}), 500


def accounts_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if 'user' not in session:
            return redirect('/login')
        if session['user']['role'] not in ['accounts', 'manager', 'owner']:
            return redirect('/login')
        return f(*args, **kwargs)
    return decorated

def check_login(username, password):
    try:
        if os.environ.get('DATABASE_URL'):
            u = User.query.filter(db.func.lower(User.username) == username.lower()).first()
            if u:
                password_valid = False
                is_hashed = u.password.startswith('pbkdf2:') or u.password.startswith('scrypt:')
                
                if is_hashed:
                    password_valid = check_password_hash(u.password, password)
                else:
                    # Plain text comparison
                    password_valid = (u.password == password)
                    if password_valid:
                        # Auto-upgrade the plain text password to hashed format in database
                        try:
                            u.password = generate_password_hash(password)
                            db.session.commit()
                            clear_cache()
                            print(f"[security] Successfully auto-upgraded password hash for user: {u.username}")
                        except Exception as upgrade_err:
                            db.session.rollback()
                            print(f"[security] Error auto-upgrading password hash for {u.username}:", upgrade_err)
                
                if password_valid:
                    return {
                        'username': u.username,
                        'role': u.role.lower() if u.role else 'driver',
                        'name': u.name or u.username
                    }
    except Exception as e:
        print("[db] Login check error, falling back to Sheets:", e)

    try:
        if users_ws is None:
            return None
        records  = users_ws.get_all_records()
        for r in records:
            u = str(r.get('Username', '')).strip()
            p = str(r.get('Password', '')).strip()
            if u.lower() == username.lower() and p == password:
                return {
                    'username': u,
                    'role'    : str(r.get('Role', 'driver')).strip().lower(),
                    'name'    : str(r.get('Name', u)).strip()
                }
    except Exception as e:
        print("Login check error:", e)
    return None


# ================================================================
#  DATE HELPERS
# ================================================================

def parse_date(value):
    if not value:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    for fmt in ('%d-%m-%Y', '%Y-%m-%d', '%m/%d/%Y', '%d/%m/%Y'):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None

def fmt_date(value):
    if not value:
        return ''
    if isinstance(value, datetime):
        return value.strftime('%d-%m-%Y')
    if isinstance(value, date):
        return value.strftime('%d-%m-%Y')
    return str(value).strip()


# ================================================================
#  DATA HELPERS  (all read from Google Sheets)
# ================================================================

def get_scan_rows():
    """List of dicts from Sheet1: date, time, driver, action, uid, customer, gas_type (cached)"""
    now = time.time()
    if _data_cache['scans'] is not None and (now - _data_cache['scans_time']) < CACHE_TTL:
        return _data_cache['scans']

    out = None
    if os.environ.get('DATABASE_URL'):
        try:
            scans = Scan.query.all()
            if scans:
                out = [{
                    'date': s.scan_date,
                    'time': s.scan_time or '',
                    'driver': s.driver or '',
                    'action': s.action,
                    'uid': s.cylinder_uid,
                    'customer': s.customer or '',
                    'gas_type': s.gas_type or ''
                } for s in scans]
        except Exception as e:
            print("[db] Error reading scans from DB, falling back to Sheets:", e)

    if out is None:
        try:
            if scan_ws is not None:
                rows = scan_ws.get_all_values()
                out = []
                for r in rows[1:]:
                    if len(r) >= 5 and r[4].strip():
                        out.append({
                            'date'  : r[0].strip(),
                            'time'  : r[1].strip(),
                            'driver': r[2].strip(),
                            'action': r[3].strip(),
                            'uid'   : r[4].strip(),
                            'customer': r[5].strip() if len(r) > 5 else '',
                            'gas_type': r[6].strip() if len(r) > 6 else ''
                        })
        except Exception as e:
            print("Error reading scans:", e)

    if out is None:
        out = _data_cache['scans'] if _data_cache['scans'] is not None else []
    else:
        _data_cache['scans'] = out
        _data_cache['scans_time'] = now

    return out

def get_map_rows():
    """List of dicts from Customer Map: date, time, driver, action, customer (cached)"""
    now = time.time()
    if _data_cache['map'] is not None and (now - _data_cache['map_time']) < CACHE_TTL:
        return _data_cache['map']

    out = None
    if os.environ.get('DATABASE_URL'):
        try:
            maps = CustomerMap.query.all()
            if maps:
                out = [{
                    'date': m.scan_date,
                    'time': m.scan_time or '',
                    'driver': m.driver or '',
                    'action': m.action or '',
                    'customer': m.customer or ''
                } for m in maps]
        except Exception as e:
            print("[db] Error reading map from DB, falling back to Sheets:", e)

    if out is None:
        try:
            if map_ws is not None:
                rows = map_ws.get_all_values()
                out = []
                for r in rows[1:]:
                    if len(r) >= 7 and r[6].strip():
                        out.append({
                            'date'    : r[0].strip(),
                            'time'    : r[1].strip(),
                            'driver'  : r[2].strip(),
                            'action'  : r[3].strip(),
                            'customer': r[6].strip()
                        })
        except Exception as e:
            print("Error reading map:", e)

    if out is None:
        out = _data_cache['map'] if _data_cache['map'] is not None else []
    else:
        _data_cache['map'] = out
        _data_cache['map_time'] = now

    return out

def build_batch_map():
    """dict: 'date||time||driver||action' ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ customer"""
    result = {}
    for r in get_map_rows():
        key = f"{r['date']}||{r['time']}||{r['driver']}||{r['action']}"
        result[key] = r['customer']
    return result

def build_events():
    """Sorted list of scan events enriched with customer name"""
    now = time.time()
    if _data_cache['events'] is not None and (now - _data_cache['events_time']) < CACHE_TTL:
        return _data_cache['events']

    batch_map = build_batch_map()
    events    = []
    for r in get_scan_rows():
        customer = r.get('customer', '').strip()
        if not customer:
            key      = f"{r['date']}||{r['time']}||{r['driver']}||{r['action']}"
            customer = batch_map.get(key)
        if not customer:
            continue
        events.append({**r, 'customer': customer, 'date_obj': parse_date(r['date'])})
    events.sort(key=lambda x: (x['date_obj'] or date.min, x['time']))
    
    _data_cache['events'] = events
    _data_cache['events_time'] = now
    return events

def get_activity_events():
    """Sorted list of all activity scans from Sheet1, grouped by submission, enriched with Customer column or batch_map fallback"""
    try:
        if os.environ.get('DATABASE_URL'):
            scans = Scan.query.all()
            if scans:
                grouped = {}
                for s in scans:
                    date_str = s.scan_date
                    time_str = s.scan_time or ''
                    driver = s.driver or ''
                    action = s.action
                    customer = s.customer or ''
                    cust_display = customer if customer else ('Depot' if action == 'Filling' else 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â')
                    
                    group_key = (date_str, time_str, driver, action, cust_display)
                    if group_key not in grouped:
                        grouped[group_key] = []
                    grouped[group_key].append({
                        'uid': s.cylinder_uid,
                        'gas_type': s.gas_type or '',
                        'cylinder_type': getattr(s, 'cylinder_type', 'Standard') or 'Standard',
                        'is_gas_bank': is_gas_bank(s.cylinder_uid),
                    })
                
                events = []
                for (date_str, time_str, driver, action, cust_display), uids in grouped.items():
                    events.append({
                        'date': date_str,
                        'time': time_str,
                        'driver': driver,
                        'action': action,
                        'uids': uids,
                        'customer': cust_display,
                        'date_obj': parse_date(date_str)
                    })
                events.sort(key=lambda x: (x['date_obj'] or date.min, x['time']), reverse=True)
                return events
    except Exception as e:
        print("[db] Error getting activity events from DB, falling back to Sheets:", e)

    try:
        if scan_ws is None:
            return []
        rows = scan_ws.get_all_values()
        if len(rows) < 2:
            return []
        
        batch_map = build_batch_map()
        grouped = {}
        for r in rows[1:]:
            if len(r) >= 5 and r[4].strip():
                uid = r[4].strip()
                date_str = r[0].strip()
                time_str = r[1].strip()
                driver = r[2].strip()
                action = r[3].strip()
                gas_type = r[6].strip() if len(r) > 6 else ''
                
                # Retrieve from Column F (index 5) if present, otherwise fall back to batch_map
                customer = r[5].strip() if len(r) > 5 else ''
                if not customer:
                    key = f"{date_str}||{time_str}||{driver}||{action}"
                    customer = batch_map.get(key, '')
                
                # Standardize Customer name display
                cust_display = customer if customer else ('Depot' if action == 'Filling' else 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â')
                
                group_key = (date_str, time_str, driver, action, cust_display)
                if group_key not in grouped:
                    grouped[group_key] = []
                grouped[group_key].append({
                    'uid': uid,
                    'gas_type': gas_type,
                    'is_gas_bank': is_gas_bank(uid),
                })
        
        events = []
        for (date_str, time_str, driver, action, cust_display), uids in grouped.items():
            events.append({
                'date': date_str,
                'time': time_str,
                'driver': driver,
                'action': action,
                'uids': uids,
                'customer': cust_display,
                'date_obj': parse_date(date_str)
            })
        
        # Sort newest first for chronological view
        events.sort(key=lambda x: (x['date_obj'] or date.min, x['time']), reverse=True)
        return events
    except Exception as e:
        print("Error getting activity events:", e)
        return []

def get_mapping_mismatches():
    """
    Finds mismatches between Delivery and Collection customers for all cylinders.
    A mismatch occurs when a cylinder is collected from Customer B, but was last
    delivered to Customer A (where A != B).
    """
    events = build_events()
    cylinder_owner = {}
    mismatches = []

    for ev in events:
        uid = ev['uid']
        cust = ev['customer']
        
        if ev['action'] == 'Delivery':
            cylinder_owner[uid] = {
                'customer': cust,
                'date': ev['date'],
                'time': ev['time'],
                'driver': ev['driver'],
                'action': 'Delivery'
            }
        elif ev['action'] == 'Collection':
            prev = cylinder_owner.pop(uid, None)
            if prev and prev['customer'].lower() != cust.lower():
                mismatches.append({
                    'uid': uid,
                    'delivery': prev,
                    'collection': {
                        'customer': cust,
                        'date': ev['date'],
                        'time': ev['time'],
                        'driver': ev['driver'],
                        'action': 'Collection'
                    }
                })
        elif ev['action'] == 'Filling':
            cylinder_owner.pop(uid, None)

    return mismatches


def build_outstanding():
    """Outstanding cylinders per customer"""
    now = time.time()
    if _data_cache['outstanding'] is not None and (now - _data_cache['outstanding_time']) < CACHE_TTL:
        return _data_cache['outstanding']

    events          = build_events()
    cylinder_owner  = {}
    customer_stats  = {}

    for ev in events:
        if ev.get('action') == 'Party Refill':
            continue
        c = ev['customer']
        if c not in customer_stats:
            customer_stats[c] = {'total_delivered': 0, 'total_collected': 0, 'last_activity': ev['date']}
        customer_stats[c]['last_activity'] = ev['date']

        if ev['action'] == 'Delivery':
            cylinder_owner[ev['uid']] = c
            customer_stats[c]['total_delivered'] += 1
        elif ev['action'] == 'Collection':
            cylinder_owner.pop(ev['uid'], None)
            customer_stats[c]['total_collected'] += 1
        elif ev['action'] == 'Filling':
            cylinder_owner.pop(ev['uid'], None)

    customer_outstanding = {}
    for uid, cust in cylinder_owner.items():
        customer_outstanding.setdefault(cust, []).append(uid)

    result = []
    for cust, stats in customer_stats.items():
        uid_list = customer_outstanding.get(cust, [])
        result.append({
            'customer'       : cust,
            'total_delivered': stats['total_delivered'],
            'total_collected': stats['total_collected'],
            'outstanding'    : len(uid_list),
            'cylinder_uids'  : uid_list,              # list for template iteration
            'uids'           : ', '.join(uid_list) if uid_list else '—',  # string fallback
            'last_activity'  : stats['last_activity']
        })

    result.sort(key=lambda x: x['outstanding'], reverse=True)
    _data_cache['outstanding'] = result
    _data_cache['outstanding_time'] = now
    return result

def build_aging():
    """Days outstanding per cylinder currently with a customer"""
    now = time.time()
    if _data_cache['aging'] is not None and (now - _data_cache['aging_time']) < CACHE_TTL:
        return _data_cache['aging']

    events                 = build_events()
    cylinder_owner         = {}
    cylinder_delivery_date = {}

    for ev in events:
        if ev['action'] == 'Delivery':
            cylinder_owner[ev['uid']]         = ev['customer']
            cylinder_delivery_date[ev['uid']] = ev['date_obj']
        elif ev['action'] in ('Collection', 'Filling'):
            cylinder_owner.pop(ev['uid'], None)
            cylinder_delivery_date.pop(ev['uid'], None)

    today  = date.today()
    result = []
    for uid, cust in cylinder_owner.items():
        d_date   = cylinder_delivery_date.get(uid)
        days_out = (today - d_date).days if d_date else None
        status   = (
            'overdue' if days_out and days_out > 20 else
            'warning' if days_out and days_out >= 10 else
            'ok'
        )
        result.append({
            'cylinder_uid' : uid,          # matches aging.html template
            'uid'          : uid,          # kept for backward compat
            'customer'     : cust,
            'delivered_on' : fmt_date(d_date),   # matches aging.html template
            'date'         : fmt_date(d_date),   # kept for backward compat
            'days_out'     : days_out if days_out is not None else 0,
            'status'       : status
        })

    result.sort(key=lambda x: x['days_out'], reverse=True)
    _data_cache['aging'] = result
    _data_cache['aging_time'] = now
    return result

def build_rotation(from_date=None, to_date=None, gas_filter='', customer_filter='', direction_filter=''):
    """Builds cylinder rotation data ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â  every in/out movement event in a date range.

    Direction logic:
      'out'  = Delivery (cylinder left depot to customer)
      'in'   = Collection OR Filling (cylinder is back at depot)
    """
    events = build_events()
    all_scan_rows = get_scan_rows()  # for Filling events (no customer in batch_map)

    # Master registry lookup for gas types
    cyls = get_all_cylinders()
    cyl_gas_map = {c['uid'].strip().upper(): c['gas_type'].strip().upper() for c in cyls if c.get('gas_type')}

    # Build a delivery-date lookup per UID so we can compute days_out for returns
    # uid -> list of (delivery_date, customer) tuples, chronological
    delivery_log = {}
    for ev in events:
        uid = ev['uid']
        if ev['action'] == 'Delivery':
            delivery_log.setdefault(uid, []).append((ev['date_obj'], ev.get('customer', '')))

    movements = []

    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Delivery + Collection from events (have customer) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
    for ev in events:
        d = ev.get('date_obj')
        if from_date and d and d < from_date:
            continue
        if to_date and d and d > to_date:
            continue

        action = ev.get('action', '')
        uid    = ev.get('uid', '')
        uid_upper = uid.strip().upper()
        gas = ev.get('gas_type', '').strip().upper()
        if not gas:
            if uid_upper in cyl_gas_map:
                gas = cyl_gas_map[uid_upper]
            else:
                gas = uid.split('-')[0].upper() if '-' in uid else ''

        if gas_filter and gas != gas_filter.upper():
            continue

        customer = ev.get('customer', '')
        if customer_filter and customer.lower() != customer_filter.lower():
            continue

        if action == 'Delivery':
            direction = 'out'
        elif action == 'Collection':
            direction = 'in'
        else:
            continue   # Filling handled separately below

        if direction_filter and direction != direction_filter:
            continue

        # For Collection: find how many days out since last delivery to same customer
        days_out = None
        if action == 'Collection' and d:
            deliveries_for_uid = delivery_log.get(uid, [])
            # Last delivery to same customer before this collection date
            prior = [x for x in deliveries_for_uid if x[0] < d and x[1].lower() == customer.lower()]
            if prior:
                last_del = max(prior, key=lambda x: x[0])
                days_out = (d - last_del[0]).days

        movements.append({
            'uid'      : uid,
            'gas_type' : gas,
            'direction': direction,
            'action'   : action,
            'customer' : customer,
            'driver'   : ev.get('driver', ''),
            'date'     : ev.get('date', ''),
            'time'     : ev.get('time', ''),
            'date_obj' : d,
            'days_out' : days_out,
        })
    # Sort chronologically descending
    movements.sort(key=lambda x: (x['date_obj'] or date.min, x['time']), reverse=True)
    return movements


def build_cylinder_journey(uid):
    """Returns the full chronological journey of a single cylinder UID."""
    events    = build_events()
    all_rows  = get_scan_rows()
    journey   = []

    for ev in events:
        if ev.get('uid', '').strip().upper() != uid.strip().upper():
            continue
        journey.append({
            'action'  : ev['action'],
            'customer': ev.get('customer', ''),
            'driver'  : ev.get('driver', ''),
            'date'    : ev.get('date', ''),
            'time'    : ev.get('time', ''),
            'date_obj': ev.get('date_obj'),
        })

    for r in all_rows:
        if r.get('uid', '').strip().upper() != uid.strip().upper():
            continue
        if r.get('action') != 'Filling':
            continue
        d = parse_date(r.get('date', ''))
        journey.append({
            'action'  : 'Filling',
            'customer': 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Depot ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â',
            'driver'  : r.get('driver', ''),
            'date'    : r.get('date', ''),
            'time'    : r.get('time', ''),
            'date_obj': d,
        })

    journey.sort(key=lambda x: (x['date_obj'] or date.min, x['time']))
    return journey

def build_driver_stats():
    """Delivery / collection stats per driver"""
    scan_rows   = get_scan_rows()
    today       = date.today()
    week_start  = today - timedelta(days=today.weekday())
    month_start = today.replace(day=1)
    stats       = {}

    for r in scan_rows:
        d = r['driver']
        if d not in stats:
            stats[d] = {
                'driver'           : d,
                'total_deliveries' : 0,
                'total_collections': 0,
                'this_week'        : 0,
                'this_month'       : 0,
                'last_active'      : r['date']
            }
        stats[d]['last_active'] = r['date']
        rd = parse_date(r['date'])

        if r['action'] == 'Delivery':
            stats[d]['total_deliveries'] += 1
            if rd and rd >= week_start : stats[d]['this_week']  += 1
            if rd and rd >= month_start: stats[d]['this_month'] += 1
        elif r['action'] == 'Collection':
            stats[d]['total_collections'] += 1

    result = list(stats.values())
    result.sort(key=lambda x: x['total_deliveries'] + x['total_collections'], reverse=True)
    return result

def build_daily_movement():
    """Cylinders delivered vs collected per day (last 30 days)"""
    now = time.time()
    if _data_cache['movement'] is not None and (now - _data_cache['movement_time']) < CACHE_TTL:
        return _data_cache['movement']

    scan_rows = get_scan_rows()
    daily     = {}

    for r in scan_rows:
        d = r['date']
        if d not in daily:
            daily[d] = {'date': d, 'delivered': 0, 'collected': 0, 'date_obj': parse_date(d)}
        if   r['action'] == 'Delivery'  : daily[d]['delivered'] += 1  # matches movement.html
        elif r['action'] == 'Collection': daily[d]['collected'] += 1

    result = sorted(daily.values(), key=lambda x: x['date_obj'] or date.min)
    final_res = result[-30:]
    
    _data_cache['movement'] = final_res
    _data_cache['movement_time'] = now
    return final_res

def resolve_all_cylinder_uids(uid):
    """Returns a set of all related UIDs for a cylinder, including its master UID, all aliases, and id_history."""
    if not uid:
        return set()
    uid_upper = uid.strip().upper()
    all_uids = {uid_upper}
    try:
        if os.environ.get('DATABASE_URL'):
            # Check if searched UID is an alias
            alias_rec = CylinderAlias.query.filter_by(alias_name=uid_upper).first()
            if alias_rec:
                master_c = Cylinder.query.get(alias_rec.cylinder_id)
                if master_c:
                    all_uids.add(master_c.uid.strip().upper())
                    for sib in CylinderAlias.query.filter_by(cylinder_id=master_c.id).all():
                        if sib.alias_name:
                            all_uids.add(sib.alias_name.strip().upper())
                    if getattr(master_c, 'id_history', ''):
                        for h in master_c.id_history.split(','):
                            if h.strip():
                                all_uids.add(h.strip().upper())
            else:
                # Check if searched UID is master cylinder
                c_rec = Cylinder.query.filter(Cylinder.uid.ilike(uid_upper)).first()
                if c_rec:
                    all_uids.add(c_rec.uid.strip().upper())
                    for sib in CylinderAlias.query.filter_by(cylinder_id=c_rec.id).all():
                        if sib.alias_name:
                            all_uids.add(sib.alias_name.strip().upper())
                    if getattr(c_rec, 'id_history', ''):
                        for h in c_rec.id_history.split(','):
                            if h.strip():
                                all_uids.add(h.strip().upper())
    except Exception as e:
        print("[resolve_uids] Error:", e)
    return all_uids

def get_cylinder_history(uid):
    """Full event history for a single cylinder UID (including mapped aliases & historical IDs)"""
    all_uids = resolve_all_cylinder_uids(uid)
    batch_map = build_batch_map()
    history   = []

    for r in get_scan_rows():
        r_uid = (r.get('uid') or '').strip().upper()
        if r_uid in all_uids:
            key      = f"{r['date']}||{r['time']}||{r['driver']}||{r['action']}"
            customer = (r.get('customer') or '').strip()
            if not customer:
                customer = batch_map.get(key, '(Not mapped yet)')
            history.append({**r, 'customer': customer})

    history.sort(key=lambda x: (parse_date(x['date']) or date.min, x['time']))
    return history

def get_cylinder_status(uid):
    uid_upper = uid.strip().upper()
    all_uids = resolve_all_cylinder_uids(uid)
    
    # Check if the UID is registered in Cylinders sheet
    registered = False
    try:
        cyls = get_all_cylinders()
        registered = any(c['uid'].strip().upper() in all_uids for c in cyls)
    except Exception:
        registered = False
        
    scan_rows = get_scan_rows()
    history = [r for r in scan_rows if (r.get('uid') or '').strip().upper() in all_uids]
    
    if not history:
        return {'status': 'Empty', 'owner': None, 'date': None, 'registered': registered}
    
    history.sort(key=lambda x: (parse_date(x['date']) or date.min, x['time']))
    last_event = history[-1]
    action = last_event['action']
    last_gas_ev = next((h for h in reversed(history) if (h.get('gas_type') or '').strip()), None)
    event_gas = (last_gas_ev.get('gas_type') if last_gas_ev else last_event.get('gas_type', '')) or ''
    
    if action == 'Filling':
        return {'status': 'Filled', 'owner': 'Depot', 'date': last_event['date'], 'registered': registered, 'gas_type': event_gas}
    elif action == 'Delivery':
        customer = (last_event.get('customer') or '').strip()
        if not customer:
            batch_map = build_batch_map()
            key = f"{last_event['date']}||{last_event['time']}||{last_event['driver']}||{last_event['action']}"
            customer = batch_map.get(key, '(Unknown Customer)')
        return {'status': 'Delivered', 'owner': customer, 'date': last_event['date'], 'registered': registered, 'gas_type': event_gas}
    elif action == 'Collection':
        return {'status': 'Empty', 'owner': 'Depot', 'date': last_event['date'], 'registered': registered, 'gas_type': event_gas}
        
    return {'status': 'Empty', 'owner': None, 'date': None, 'registered': registered, 'gas_type': event_gas}

@app.route('/api/cylinder_status/<uid>')
def api_cylinder_status(uid):
    if is_gas_bank(uid):
        uid = normalize_gas_bank_uid(uid)
    status_data = get_cylinder_status(uid)
    return jsonify(status_data)


@app.route('/admin/api/mapping_mismatches')
@admin_required
def admin_api_mapping_mismatches():
    mismatches = get_mapping_mismatches()
    return jsonify({'mismatches': mismatches})


# ================================================================
#  ERROR HANDLERS
# ================================================================
@app.errorhandler(500)
def internal_error(error):
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': False, 'error': 'Failed, please try again.', 'message': 'Failed, please try again.'}), 500
    return render_template_string("""
    {% extends "admin_base.html" %}
    {% block title %}Error{% endblock %}
    {% block content %}
    <div style="text-align:center; padding: 50px; background:#fff; border-radius:12px; margin-top:20px; box-shadow:0 2px 8px rgba(0,0,0,0.05);">
        <h2 style="color: #b91c1c; font-size: 24px; margin-bottom: 16px;">Action Failed</h2>
        <p style="color: #666; font-size: 16px;">Something went wrong. Please try again.</p>
        <button class="btn btn-primary" style="margin-top:24px; padding: 10px 24px;" onclick="window.history.back()">Go Back</button>
    </div>
    {% endblock %}
    """), 500

# ================================================================
#  AUTH ROUTES
# ================================================================

@app.route('/sw.js')
def service_worker():
    return send_from_directory('static', 'sw.js', mimetype='application/javascript')

@app.route('/login', methods=['GET', 'POST'])
@app.route('/admin/login', methods=['GET', 'POST'])   # alias ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â login.html posts here
def login():
    if 'user' in session:
        if session['user']['role'] in ['manager', 'owner']:
            return redirect('/admin/dashboard')
        elif session['user']['role'] == 'accounts':
            return redirect('/accounts/dashboard')
        else:
            return redirect('/scan')

    if request.method == 'POST':
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        user     = check_login(username, password)
        if user:
            session.permanent = True
            session['user'] = user
            if user['role'] in ['manager', 'owner']:
                return redirect('/admin/dashboard')
            elif user['role'] == 'accounts':
                return redirect('/accounts/dashboard')
            else:
                return redirect('/scan')
        return render_template('login.html', error='Invalid username or password')
    return render_template('login.html', error=None)

@app.route('/logout')
@app.route('/admin/logout')
def logout():
    session.clear()
    return redirect('/login')


# ================================================================
#  ADMIN ROUTES
# ================================================================

@app.route('/admin')
@admin_required
def admin():
    return redirect('/admin/dashboard')

@app.route('/admin/sync_from_sheets', methods=['POST'])
@admin_required
def admin_sync_from_sheets():
    user = session.get('user')
    if user.get('role') not in ['manager', 'owner']:
        flash("Unauthorized: Only managers/owners can trigger a manual sync.", "danger")
        return redirect('/admin/dashboard')
        
    try:
        from sync import sync_sheets_to_db
        if doc:
            success = sync_sheets_to_db(doc)
            if success:
                clear_cache()
                flash("Successfully synced all tables (Scans, Cylinders, Customers, etc.) from Google Sheets to database!", "success")
                if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
                    return jsonify({'success': True, 'message': 'Successfully synced all tables from Google Sheets to database!'})
            else:
                flash("Sync completed with warnings. Please check the logs.", "warning")
                if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
                    return jsonify({'success': False, 'message': 'Sync completed with warnings. Please check the logs.'})
        else:
            flash("Sheets document is not connected. Unable to sync.", "danger")
            if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
                return jsonify({'success': False, 'message': 'Sheets document is not connected. Unable to sync.'}), 500
    except Exception as e:
        print("[sync] Manual sync error:", e)
        flash("Sync error: Failed, please try again.", "danger")
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'message': 'Sync error: Failed, please try again.'}), 500
        
    return redirect('/admin/dashboard')

@app.route('/admin/dashboard')
@admin_required
def admin_dashboard():
    outstanding  = build_outstanding()
    total_out    = sum(c['outstanding'] for c in outstanding)
    cust_count   = len([c for c in outstanding if c['outstanding'] > 0])
    high_count   = len([c for c in outstanding if c['outstanding'] > 10])

    today_str    = date.today().strftime('%d-%m-%Y')
    scan_rows    = get_scan_rows()
    # Individual cylinder-action rows for today
    today_rows   = [r for r in scan_rows if r['date'] == today_str]
    # today_scans = cylinder-level count so it always matches the hover breakdown sum
    today_scans  = len(today_rows)

    top_customers = [c for c in outstanding if c['outstanding'] > 0][:5]

    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Hover-insight hints (derived in-memory, no extra DB queries) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬

    # Card 1: top 3 customers by outstanding count
    hint_top_cylinders = [
        {'customer': c['customer'], 'count': c['outstanding']}
        for c in outstanding if c['outstanding'] > 0
    ][:3]

    # Card 2: top 3 most recently active customers (outstanding > 0)
    recent = sorted(
        [c for c in outstanding if c['outstanding'] > 0],
        key=lambda x: x['last_activity'], reverse=True
    )[:3]
    hint_recent_customers = [
        {'customer': c['customer'], 'last_activity': c['last_activity']}
        for c in recent
    ]

    # Card 3: customers with outstanding > 10
    hint_high_customers = [
        {'customer': c['customer'], 'count': c['outstanding']}
        for c in outstanding if c['outstanding'] > 10
    ][:5]

    # Card 4: today's breakdown ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Deliveries / Collections / Fillings
    hint_today_split = {
        'deliveries' : sum(1 for r in today_rows if r.get('action') == 'Delivery'),
        'collections': sum(1 for r in today_rows if r.get('action') == 'Collection'),
        'fillings'   : sum(1 for r in today_rows if r.get('action') == 'Filling'),
    }


    fill_required = get_setting('fill_required_before_delivery', 'true').lower() == 'true'

    return render_template('dashboard.html',
        user                  = session['user'],
        total_out             = total_out,
        cust_count            = cust_count,
        high_count            = high_count,
        today_scans           = today_scans,
        top_customers         = top_customers,
        hint_top_cylinders    = hint_top_cylinders,
        hint_recent_customers = hint_recent_customers,
        hint_high_customers   = hint_high_customers,
        hint_today_split      = hint_today_split,
        fill_required         = fill_required,
    )

@app.route('/admin/toggle_fill_required', methods=['POST'])
@admin_required
def toggle_fill_required():
    current = get_setting('fill_required_before_delivery', 'true').lower() == 'true'
    new_val = 'false' if current else 'true'
    set_setting('fill_required_before_delivery', new_val)
    return {'status': 'ok', 'fill_required': new_val == 'true'}

@app.route('/admin/activity')
@admin_required
def admin_activity():
    events = get_activity_events()
    drivers = sorted(list(set(e['driver'] for e in events if e.get('driver'))))
    customer_names = get_customer_names()
    today_str = date.today().strftime('%d-%m-%Y')
    # Build product options list for the Edit Batch modal dropdown
    products = get_products_config()
    product_options = []
    seen_keys = set()
    for p in products:
        g = (p.get('gas_type') or '').strip().upper()
        c_type = (p.get('cylinder_type') or 'Standard').strip().capitalize()
        name = p.get('name') or g
        key = (g, c_type)
        if g and key not in seen_keys:
            seen_keys.add(key)
            product_options.append({
                'gas_type': g,
                'cylinder_type': c_type,
                'label': f"{name} ({c_type})" if c_type == 'Dura' or 'dura' in name.lower() else name
            })
    return render_template('activity.html',
        user      = session['user'],
        events    = events,
        drivers   = drivers,
        today_str = today_str,
        gas_types = product_options,
        customer_names = customer_names,
    )


@app.route('/admin/activity/edit', methods=['POST'])
@admin_required
def edit_activity():
    """Full batch edit. Supports:
    - Customer rename (new_customer)
    - Action type change (new_action)
    - Driver change (new_driver)
    - Per-cylinder UID + gas type edits (cylinder_edits)
    - Add new cylinders to batch (cylinders_add)
    - Remove cylinders from batch (cylinders_remove)
    All cascaded to Scan, CustomerMap, Cylinder master records.
    """
    if session.get('user', {}).get('role') not in ['manager', 'owner']:
        return jsonify({'error': 'Unauthorized'}), 403

    data = request.json or {}
    date_str     = (data.get('date')         or '').strip()
    time_str     = (data.get('time')         or '').strip()
    driver       = (data.get('driver')       or '').strip()
    action       = (data.get('action')       or '').strip()
    old_customer = (data.get('old_customer') or '').strip()

    new_customer   = data.get('new_customer')
    new_action     = data.get('new_action')
    new_driver     = data.get('new_driver')
    cylinder_edits = data.get('cylinder_edits')   # [{old_uid, new_uid, gas_type}]
    cylinders_add  = data.get('cylinders_add')    # [{uid, gas_type}]
    cylinders_remove = data.get('cylinders_remove')  # [uid, ...]

    if not date_str or not action:
        return jsonify({'error': 'Missing required fields: date and action.'}), 400

    has_changes = any([
        new_customer  is not None,
        new_action    is not None,
        new_driver    is not None,
        cylinder_edits and len(cylinder_edits) > 0,
        cylinders_add and len(cylinders_add) > 0,
        cylinders_remove and len(cylinders_remove) > 0,
    ])
    if not has_changes:
        return jsonify({'error': 'Nothing to update.'}), 400

    if new_customer is not None:
        new_customer = new_customer.strip()
    if new_action is not None:
        new_action = new_action.strip()
    if new_driver is not None:
        new_driver = new_driver.strip()

    if not os.environ.get('DATABASE_URL'):
        return jsonify({'error': 'Edit is only supported with database backend.'}), 400

    try:
        # ── 1. Find the matching Scan rows ─────────────────────────────────────
        query = Scan.query.filter(
            Scan.scan_date == date_str,
            Scan.action    == action
        )
        if time_str:
            query = query.filter(Scan.scan_time == time_str)
        if driver:
            query = query.filter(Scan.driver == driver)

        all_scans = query.all()

        def cust_display(s):
            c = s.customer or ''
            return c if c else ('Depot' if s.action == 'Filling' else '\u2014')

        matched_scans = [
            s for s in all_scans
            if cust_display(s).lower() == old_customer.lower()
            or (s.customer or '').lower() == old_customer.lower()
        ]

        if not matched_scans and not cylinders_add:
            return jsonify({'error': 'No matching scan records found.'}), 404

        updated_count = 0
        final_customer = new_customer if new_customer is not None else old_customer
        final_action   = new_action   if new_action   is not None else action
        final_driver   = new_driver   if new_driver   is not None else driver

        # ── 2. Remove cylinders from batch ────────────────────────────────────
        if cylinders_remove:
            remove_upper = {u.strip().upper() for u in cylinders_remove if u}
            to_delete = [s for s in matched_scans if s.cylinder_uid.strip().upper() in remove_upper]
            for s in to_delete:
                matched_scans.remove(s)
                # Revert Cylinder master
                uid = s.cylinder_uid
                cyl = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                if cyl:
                    prev = Scan.query.filter(
                        Scan.cylinder_uid.ilike(uid)
                    ).filter(Scan.id != s.id).order_by(
                        Scan.scan_date.desc(), Scan.scan_time.desc()
                    ).first()
                    if prev:
                        if prev.action == 'Delivery':
                            cyl.status   = 'Delivered'
                            cyl.location = prev.customer or 'Customer'
                        elif prev.action == 'Collection':
                            cyl.status   = 'Empty'
                            cyl.location = 'Depot'
                        elif prev.action == 'Filling':
                            cyl.status   = 'Filled'
                            cyl.location = 'Depot'
                    else:
                        cyl.status   = 'Active'
                        cyl.location = 'Depot'
                db.session.delete(s)

        # ── 3. Per-cylinder edits (UID rename + gas type + cylinder type) ─────
        if cylinder_edits:
            edit_map = {}
            for ce in cylinder_edits:
                old_u = (ce.get('old_uid') or '').strip().upper()
                new_u = (ce.get('new_uid') or '').strip().upper() or old_u
                gas   = (ce.get('gas_type') or '').strip()
                c_type= (ce.get('cylinder_type') or 'Standard').strip()
                if old_u:
                    edit_map[old_u] = {'new_uid': new_u, 'gas_type': gas, 'cylinder_type': c_type}

            for s in matched_scans:
                uid_upper = s.cylinder_uid.strip().upper()
                ce = edit_map.get(uid_upper)

                if new_customer is not None:
                    s.customer = new_customer
                if new_action is not None:
                    s.action = new_action
                if new_driver is not None:
                    s.driver = new_driver

                if ce:
                    new_uid = ce['new_uid']
                    new_gas = ce['gas_type']
                    new_cyl_type = ce.get('cylinder_type')
                    old_uid = s.cylinder_uid

                    if new_gas:
                        s.gas_type = new_gas
                    if new_cyl_type:
                        s.cylinder_type = new_cyl_type

                    if new_uid and new_uid != uid_upper:
                        s.cylinder_uid = new_uid
                        # Revert old cylinder
                        old_cyl = Cylinder.query.filter(Cylinder.uid.ilike(old_uid)).first()
                        if old_cyl:
                            prev_scans = Scan.query.filter(
                                Scan.cylinder_uid.ilike(old_uid)
                            ).order_by(Scan.scan_date.desc(), Scan.scan_time.desc()).all()
                            prev = next((p for p in prev_scans if p.id != s.id), None)
                            if prev:
                                if prev.action == 'Delivery':
                                    old_cyl.status = 'Delivered'; old_cyl.location = prev.customer or 'Customer'
                                elif prev.action == 'Collection':
                                    old_cyl.status = 'Empty';     old_cyl.location = 'Depot'
                                elif prev.action == 'Filling':
                                    old_cyl.status = 'Filled';    old_cyl.location = 'Depot'
                            else:
                                old_cyl.status = 'Active'; old_cyl.location = 'Depot'
                        # Update new cylinder
                        new_cyl = Cylinder.query.filter(Cylinder.uid.ilike(new_uid)).first()
                        if new_cyl:
                            if new_gas:
                                new_cyl.gas_type = new_gas
                            if new_cyl_type:
                                new_cyl.cylinder_type = new_cyl_type
                            if final_action == 'Delivery':
                                new_cyl.status = 'Delivered'; new_cyl.location = final_customer
                            elif final_action == 'Collection':
                                new_cyl.status = 'Empty';     new_cyl.location = 'Depot'
                            elif final_action == 'Filling':
                                new_cyl.status = 'Filled';    new_cyl.location = 'Depot'
                    else:
                        cyl = Cylinder.query.filter(Cylinder.uid.ilike(uid_upper)).first()
                        if cyl:
                            latest = Scan.query.filter(
                                Scan.cylinder_uid.ilike(uid_upper)
                            ).order_by(Scan.scan_date.desc(), Scan.scan_time.desc()).first()
                            if latest and latest.scan_date == date_str and (latest.scan_time or '') == time_str:
                                if new_gas:
                                    cyl.gas_type = new_gas
                                if new_cyl_type:
                                    cyl.cylinder_type = new_cyl_type
                                if new_customer is not None and final_action == 'Delivery':
                                    cyl.location = new_customer
                updated_count += 1

        else:
            # No per-cylinder edits — apply batch-level changes to all matched rows
            for s in matched_scans:
                if new_customer is not None:
                    s.customer = new_customer
                if new_action is not None:
                    s.action = new_action
                if new_driver is not None:
                    s.driver = new_driver
                updated_count += 1

            # Cascade to Cylinder master records
            for s in matched_scans:
                uid = s.cylinder_uid
                cyl = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                if not cyl:
                    continue
                latest_scan = Scan.query.filter(
                    Scan.cylinder_uid.ilike(uid)
                ).order_by(Scan.scan_date.desc(), Scan.scan_time.desc()).first()
                if latest_scan and latest_scan.scan_date == date_str and (latest_scan.scan_time or '') == time_str:
                    if new_customer is not None and final_action == 'Delivery':
                        cyl.location = new_customer
                    if new_action is not None:
                        if final_action == 'Delivery':
                            cyl.status   = 'Delivered'
                            cyl.location = final_customer
                        elif final_action == 'Collection':
                            cyl.status   = 'Empty'
                            cyl.location = 'Depot'
                        elif final_action == 'Filling':
                            cyl.status   = 'Filled'
                            cyl.location = 'Depot'

        # ── 4. Add new cylinders to batch ─────────────────────────────────────
        if cylinders_add:
            for ca in cylinders_add:
                new_uid = (ca.get('uid') or '').strip().upper()
                new_gas = (ca.get('gas_type') or '').strip()
                new_cyl_type = (ca.get('cylinder_type') or 'Standard').strip()
                if not new_uid:
                    continue
                new_scan = Scan(
                    scan_date    = date_str,
                    scan_time    = time_str,
                    driver       = final_driver,
                    action       = final_action,
                    cylinder_uid = new_uid,
                    customer     = final_customer if final_customer not in ('\u2014', '—') else None,
                    gas_type     = new_gas or None,
                    cylinder_type= new_cyl_type or 'Standard',
                    entry_source = 'manual_edit',
                )
                db.session.add(new_scan)
                # Update Cylinder master
                cyl = Cylinder.query.filter(Cylinder.uid.ilike(new_uid)).first()
                if cyl:
                    if new_gas:
                        cyl.gas_type = new_gas
                    if new_cyl_type:
                        cyl.cylinder_type = new_cyl_type
                    if final_action == 'Delivery':
                        cyl.status   = 'Delivered'
                        cyl.location = final_customer if final_customer not in ('\u2014', '—') else 'Customer'
                    elif final_action == 'Collection':
                        cyl.status   = 'Empty'
                        cyl.location = 'Depot'
                    elif final_action == 'Filling':
                        cyl.status   = 'Filled'
                        cyl.location = 'Depot'
                updated_count += 1

        # ── 4b. Cascade to AccountsBatch & AccountsBatchItem if present ────────
        try:
            acct_b = AccountsBatch.query.filter_by(batch_date=date_str, batch_time=time_str).first()
            if acct_b:
                if final_customer and final_customer not in ('\u2014', '—'):
                    acct_b.customer = final_customer
                if cylinder_edits:
                    for ce in cylinder_edits:
                        old_u = (ce.get('old_uid') or '').strip().upper()
                        new_u = (ce.get('new_uid') or '').strip().upper() or old_u
                        gas = (ce.get('gas_type') or '').strip()
                        c_type = (ce.get('cylinder_type') or 'Standard').strip()
                        for item in acct_b.items:
                            if item.cylinder_uid.strip().upper() == old_u:
                                item.cylinder_uid = new_u
                                if gas: item.gas_type = gas
                                if c_type: item.cylinder_type = c_type
        except Exception as e_acct:
            print("[edit_activity] AccountsBatch cascade note:", e_acct)

        # ── 5. Cascade CustomerMap (customer / action / driver changes) ────────
        cmap_q = CustomerMap.query.filter(
            CustomerMap.scan_date == date_str,
        )
        if time_str:
            cmap_q = cmap_q.filter(CustomerMap.scan_time == time_str)
        if driver:
            cmap_q = cmap_q.filter(CustomerMap.driver == driver)
        if action:
            cmap_q = cmap_q.filter(CustomerMap.action == action)

        for cm in cmap_q.all():
            cm_cust    = cm.customer or ''
            cm_display = cm_cust if cm_cust else ('Depot' if cm.action == 'Filling' else '\u2014')
            if cm_display.lower() == old_customer.lower() or cm_cust.lower() == old_customer.lower():
                if new_customer is not None:
                    cm.customer = new_customer
                if new_action is not None:
                    cm.action = new_action
                if new_driver is not None:
                    cm.driver = new_driver
                # Update count if cylinders were added or removed
                if cylinders_add or cylinders_remove:
                    remaining = Scan.query.filter(
                        Scan.scan_date == date_str,
                        Scan.scan_time == time_str,
                        Scan.driver    == final_driver,
                        Scan.action    == final_action,
                    ).count()
                    cm.count = remaining

        db.session.commit()
        clear_cache()

        return jsonify({
            'success':       True,
            'updated_count': updated_count,
            'message':       f'Batch updated: {updated_count} scan record(s) modified.'
        })

    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'Failed to update batch: {str(e)}'}), 500


@app.route('/admin/activity/delete', methods=['POST'])
@admin_required
def delete_activity():
    user = session.get('user')
    if user.get('role') not in ['manager', 'owner']:
        flash("Unauthorized: Only managers/owners can delete activity records.", "danger")
        return redirect('/admin/activity')
        
    date_str = request.form.get('date', '').strip()
    time_str = request.form.get('time', '').strip()
    driver   = request.form.get('driver', '').strip()
    action   = request.form.get('action', '').strip()
    customer = request.form.get('customer', '').strip()

    if not date_str or not action:
        flash("Invalid activity parameters.", "danger")
        return redirect('/admin/activity')

    db_written = False
    uids_to_revert = []
    rows_to_del_data = []
    
    if os.environ.get('DATABASE_URL'):
        try:
            # Find scans to delete in DB
            query = Scan.query.filter(
                Scan.scan_date == date_str,
                Scan.action == action
            )
            if time_str:
                query = query.filter(Scan.scan_time == time_str)
            if driver:
                query = query.filter(Scan.driver == driver)
            
            scans_to_delete = query.all()
            matched_scans = []
            for s in scans_to_delete:
                s_cust = s.customer or ''
                s_cust_display = s_cust if s_cust else ('Depot' if s.action == 'Filling' else 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â')
                if s_cust_display.lower() == customer.lower() or s_cust.lower() == customer.lower():
                    matched_scans.append(s)
                    
            if not matched_scans:
                flash("No matching activity scans found in database.", "warning")
                return redirect('/admin/activity')
                
            uids_to_revert = list(set(s.cylinder_uid for s in matched_scans))
            rows_to_del_data = [{
                'date': s.scan_date,
                'time': s.scan_time or '',
                'driver': s.driver or '',
                'action': s.action,
                'uid': s.cylinder_uid
            } for s in matched_scans]
            
            # Delete the scans
            for s in matched_scans:
                db.session.delete(s)
                
            # Revert Cylinder statuses
            for uid in uids_to_revert:
                all_prev = Scan.query.filter(
                    Scan.cylinder_uid.ilike(uid)
                ).all()
                remaining = [s for s in all_prev if s.id not in [m.id for m in matched_scans]]
                
                c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                if c_db:
                    if remaining:
                        remaining.sort(key=lambda s: (parse_date(s.scan_date) or date.min, s.scan_time or ''), reverse=True)
                        latest = remaining[0]
                        if latest.action == 'Delivery':
                            c_db.status = 'Delivered'
                            c_db.location = latest.customer or 'Customer'
                        elif latest.action == 'Collection':
                            c_db.status = 'Empty'
                            c_db.location = 'Depot'
                        elif latest.action == 'Filling':
                            c_db.status = 'Filled'
                            c_db.location = 'Depot'
                        c_db.last_activity_date = latest.scan_date
                    else:
                        c_db.status = 'Active'
                        c_db.location = 'Depot'
                        c_db.last_activity_date = ''

            # Delete from CustomerMap
            cmap_query = CustomerMap.query.filter(
                CustomerMap.scan_date == date_str,
                CustomerMap.action == action
            )
            if time_str:
                cmap_query = cmap_query.filter(CustomerMap.scan_time == time_str)
            if driver:
                cmap_query = cmap_query.filter(CustomerMap.driver == driver)
                
            cmaps = cmap_query.all()
            for cmap in cmaps:
                cmap_cust = cmap.customer or ''
                cmap_cust_display = cmap_cust if cmap_cust else ('Depot' if cmap.action == 'Filling' else 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â')
                if cmap_cust_display.lower() == customer.lower() or cmap_cust.lower() == customer.lower():
                    db.session.delete(cmap)

            db.session.commit()

            clear_cache()
            db_written = True
            
        except Exception as dbe:
            db.session.rollback()
            print("[db] Error deleting activity scans:", dbe)
            flash(f"Database error deleting activity: {str(dbe)}", "danger")
            return redirect('/admin/activity')

    # Build revert map for sheets
    revert_map = {}
    if os.environ.get('DATABASE_URL'):
        for uid in uids_to_revert:
            c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
            if c_db:
                revert_map[uid.upper()] = {
                    'status': c_db.status or 'Active',
                    'location': c_db.location or 'Depot',
                    'last_activity': c_db.last_activity_date or ''
                }
            else:
                revert_map[uid.upper()] = {
                    'status': 'Active',
                    'location': 'Depot',
                    'last_activity': ''
                }
    else:
        rows_to_del_data = [{
            'date': date_str,
            'time': time_str,
            'driver': driver,
            'action': action,
            'uid': ''
        }]

    # Offload Sheets deletes to background
    def background_delete_activity_sheets():
        try:
            global sheet, cyl_ws, doc
            if sheet is None and doc:
                try: sheet = doc.worksheet(SCAN_SHEET_NAME)
                except Exception: pass
            if cyl_ws is None and doc:
                try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                except Exception: pass

            if sheet and rows_to_del_data:
                all_rows = sheet.get_all_values()
                rows_to_delete_indices = []
                for idx, r in enumerate(all_rows):
                    if idx == 0:
                        continue
                    r_date   = r[0].strip() if len(r) > 0 else ''
                    r_time   = r[1].strip() if len(r) > 1 else ''
                    r_driver = r[2].strip() if len(r) > 2 else ''
                    r_action = r[3].strip() if len(r) > 3 else ''
                    r_uid    = r[4].strip() if len(r) > 4 else ''
                    r_cust   = r[5].strip() if len(r) > 5 else ''
                    
                    for d_row in rows_to_del_data:
                        date_matches = (r_date == d_row['date'])
                        action_matches = (r_action == d_row['action'])
                        time_matches = (not d_row['time'] or r_time == d_row['time'])
                        driver_matches = (not d_row['driver'] or r_driver.lower() == d_row['driver'].lower())
                        uid_matches = (not d_row['uid'] or r_uid.lower() == d_row['uid'].lower())
                        
                        if date_matches and action_matches and time_matches and driver_matches and uid_matches:
                            r_cust_display = r_cust if r_cust else ('Depot' if r_action == 'Filling' else 'ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â')
                            if r_cust_display.lower() == customer.lower() or r_cust.lower() == customer.lower():
                                rows_to_delete_indices.append(idx + 1)
                                break
                
                rows_to_delete_indices.sort(reverse=True)
                for row_idx in rows_to_delete_indices:
                    sheets_write_with_retry(sheet.delete_rows, row_idx)

            if cyl_ws and revert_map:
                cyl_rows = cyl_ws.get_all_values()
                uid_row_map = {}
                for idx, r in enumerate(cyl_rows):
                    if idx == 0:
                        continue
                    if r and r[0].strip():
                        uid_row_map[r[0].strip().upper()] = idx + 1
                
                batch_data = []
                for uid_upper, state in revert_map.items():
                    row_num = uid_row_map.get(uid_upper)
                    if row_num:
                        batch_data.append({
                            'range': f'E{row_num}:G{row_num}',
                            'values': [[state['status'], state['location'], state['last_activity']]]
                        })
                if batch_data:
                    sheets_write_with_retry(cyl_ws.batch_update, batch_data)
                    
        except Exception as se:
            print("[sheets] Error mirroring activity deletion to Sheets:", se)

    async_sheets_write(background_delete_activity_sheets)

    flash("Activity record deleted successfully.", "success")
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': True, 'message': 'Activity record deleted successfully.'})
    return redirect('/admin/activity')

@app.route('/admin/daily_summary')
@admin_required
def admin_daily_summary():
    target_date_str = request.args.get('date', '').strip()
    if target_date_str:
        try:
            # HTML input type="date" yields YYYY-MM-DD
            parsed_dt = datetime.strptime(target_date_str, '%Y-%m-%d')
            selected_date_str = parsed_dt.strftime('%d-%m-%Y')
            display_date_input = target_date_str
        except ValueError:
            try:
                # Fallback if in DD-MM-YYYY format
                parsed_dt = datetime.strptime(target_date_str, '%d-%m-%Y')
                selected_date_str = target_date_str
                display_date_input = parsed_dt.strftime('%Y-%m-%d')
            except ValueError:
                selected_date = date.today()
                selected_date_str = selected_date.strftime('%d-%m-%Y')
                display_date_input = selected_date.strftime('%Y-%m-%d')
    else:
        selected_date = date.today()
        selected_date_str = selected_date.strftime('%d-%m-%Y')
        display_date_input = selected_date.strftime('%Y-%m-%d')

    scan_rows = get_scan_rows()
    today_rows = [r for r in scan_rows if r['date'] == selected_date_str]

    # Group by driver ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â track counts AND UID lists per action
    driver_stats = {}
    for r in today_rows:
        d = r['driver'].strip()
        if not d:
            continue
        if d not in driver_stats:
            driver_stats[d] = {
                'deliveries': 0, 'collections': 0, 'fillings': 0, 'total': 0,
                'uid_deliveries': [], 'uid_collections': [], 'uid_fillings': []
            }
        action = r['action'].strip()
        uid    = r.get('uid', '').strip()
        if action == 'Delivery':
            driver_stats[d]['deliveries'] += 1
            if uid:
                driver_stats[d]['uid_deliveries'].append(uid)
        elif action == 'Collection':
            driver_stats[d]['collections'] += 1
            if uid:
                driver_stats[d]['uid_collections'].append(uid)
        elif action == 'Filling':
            driver_stats[d]['fillings'] += 1
            if uid:
                driver_stats[d]['uid_fillings'].append(uid)
        driver_stats[d]['total'] += 1

    total_deliveries  = sum(v['deliveries']  for v in driver_stats.values())
    total_collections = sum(v['collections'] for v in driver_stats.values())
    total_fillings    = sum(v['fillings']    for v in driver_stats.values())
    total_scans       = len(today_rows)

    outstanding = build_outstanding()
    outstanding_snapshot = [c for c in outstanding if c['outstanding'] > 0]
    total_out = sum(c['outstanding'] for c in outstanding_snapshot)

    return render_template('daily_summary.html',
        user               = session['user'],
        today              = selected_date_str,
        display_date_input = display_date_input,
        driver_stats       = driver_stats,
        total_deliveries   = total_deliveries,
        total_collections  = total_collections,
        total_fillings     = total_fillings,
        total_scans        = total_scans,
        outstanding_snapshot = outstanding_snapshot,
        total_out          = total_out,
    )

@app.route('/admin/outstanding')
@admin_required
def admin_outstanding():
    all_data = build_outstanding()
    # Filter only customers with > 0 outstanding cylinders
    data = [c for c in all_data if c['outstanding'] > 0]
    return render_template('outstanding.html',
        user = session['user'],
        data = data,
        total_out = sum(c['outstanding'] for c in data)
    )

@app.route('/admin/aging')
@admin_required
def admin_aging():
    data     = build_aging()
    overdue  = [r for r in data if r['status'] == 'overdue']
    warning  = [r for r in data if r['status'] == 'warning']
    ok       = [r for r in data if r['status'] == 'ok']
    return render_template('aging.html',
        user    = session['user'],
        data    = data,
        overdue = len(overdue),
        warning = len(warning),
        ok_count= len(ok)
    )

@app.route('/admin/rotation')
@admin_required
def admin_rotation():
    today_str = date.today().isoformat()
    from_str         = request.args.get('from', today_str)
    to_str           = request.args.get('to',   today_str)
    gas_filter       = request.args.get('gas',  '')
    customer_filter  = request.args.get('customer', '')
    direction_filter = request.args.get('direction', '')
    try:
        from_date = date.fromisoformat(from_str)
    except Exception:
        from_date = date.today()
    try:
        to_date = date.fromisoformat(to_str)
    except Exception:
        to_date = date.today()

    movements = build_rotation(from_date=from_date, to_date=to_date,
                               gas_filter=gas_filter, customer_filter=customer_filter,
                               direction_filter=direction_filter)

    in_count       = sum(1 for m in movements if m['direction'] == 'in')
    out_count      = sum(1 for m in movements if m['direction'] == 'out')
    days_out_vals  = [m['days_out'] for m in movements if m['days_out'] is not None]
    avg_days       = round(sum(days_out_vals) / len(days_out_vals), 1) if days_out_vals else 0
    customers      = sorted(get_customer_names())

    return render_template('rotation.html',
        user=session['user'],
        movements=movements,
        in_count=in_count,
        out_count=out_count,
        avg_days=avg_days,
        net_movement=out_count - in_count,
        from_str=from_str,
        to_str=to_str,
        gas_filter=gas_filter,
        customer_filter=customer_filter,
        direction_filter=direction_filter,
        customers=customers,
    )

@app.route('/admin/rotation/journey/<path:uid>')
@admin_required
def admin_rotation_journey(uid):
    from flask import jsonify
    journey = build_cylinder_journey(uid)
    for j in journey:
        j.pop('date_obj', None)
    return jsonify(journey)

# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Products Config Editor ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/products')
@admin_required
def admin_products():
    """Show the Products Config editor ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â lets admin edit Table 1 rows."""
    config = get_products_config()
    source = 'sheet' if products_ws is not None else 'default'
    return render_template('products_config.html',
        user=session['user'],
        products=config,
        source=source,
    )

@app.route('/admin/products/save', methods=['POST'])
@admin_required
def admin_products_save():
    """Save all product rows back to the Products Google Sheet."""
    global products_ws
    from flask import jsonify as _jsonify

    # Collect all rows from form
    ids      = request.form.getlist('pid[]')
    names    = request.form.getlist('name[]')
    gas_types= request.form.getlist('gas_type[]')
    cyl_types= request.form.getlist('cylinder_type[]')
    gas_vals = request.form.getlist('gas_per_cyl[]')
    units    = request.form.getlist('unit[]')
    virtuals = request.form.getlist('is_virtual[]')   # checkboxes ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â only present if checked

    # Build a set of checked virtual product IDs
    virtual_set = set(virtuals)

    rows = []
    for i, pid in enumerate(ids):
        if not pid.strip():
            continue
        is_virt = 'TRUE' if pid.strip() in virtual_set else 'FALSE'
        try:
            gval = float(gas_vals[i]) if i < len(gas_vals) else 0.0
        except ValueError:
            gval = 0.0
        rows.append([
            pid.strip(),
            names[i].strip()      if i < len(names)     else '',
            gas_types[i].strip()  if i < len(gas_types)  else '',
            cyl_types[i].strip()  if i < len(cyl_types)  else 'Standard',
            gval,
            units[i].strip()      if i < len(units)      else 'Cum',
            is_virt,
        ])

    if not rows:
        return _jsonify({'ok': False, 'msg': 'No rows to save.'}), 400

    db_written = False
    if os.environ.get('DATABASE_URL'):
        try:
            Product.query.delete()
            for r in rows:
                p_db = Product(
                    product_id=r[0],
                    name=r[1],
                    gas_type=r[2],
                    cylinder_type=r[3],
                    gas_per_cyl=r[4],
                    unit=r[5],
                    is_virtual=(r[6] == 'TRUE')
                )
                db.session.add(p_db)
            db.session.commit()
            clear_cache()
            db_written = True
            print(f"[db] Saved {len(rows)} products to database.")
        except Exception as dbe:
            db.session.rollback()
            print("[db] Error saving products in DB:", dbe)
            from sqlalchemy.exc import OperationalError, InterfaceError
            is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
            if not is_connection_error:
                return _jsonify({'ok': False, 'msg': f"Database error: {str(dbe)}"}), 500

    try:
        # Ensure Products sheet exists
        if products_ws is None and doc:
            try:
                products_ws = doc.worksheet(PRODUCTS_SHEET_NAME)
            except Exception:
                products_ws = doc.add_worksheet(
                    title=PRODUCTS_SHEET_NAME, rows=100, cols=7)

        if products_ws is None:
            if not db_written:
                return _jsonify({'ok': False, 'msg': 'Cannot connect to Google Sheets and DB offline.'}), 500
        else:
            # Clear and rewrite
            products_ws.clear()
            header = ['Product ID', 'Display Name', 'Gas Type',
                      'Cylinder Type', 'Gas Per Cylinder', 'Unit', 'Is Virtual?']
            products_ws.append_row(header, value_input_option='RAW')
            products_ws.append_rows(rows, value_input_option='RAW')

        clear_cache()
        return _jsonify({'ok': True, 'msg': f'Saved {len(rows)} products successfully.'})
    except Exception as e:
        print("admin_products_save sheets error:", e)
        if not db_written:
            return _jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500
        clear_cache()
        return _jsonify({'ok': True, 'msg': f'Saved {len(rows)} products to DB (failed mirroring to Sheets).'})

@app.route('/admin/drivers')
@admin_required
def admin_drivers():
    data = build_driver_stats()
    driver_jobs = {}
    if os.environ.get('DATABASE_URL'):
        try:
            drivers_with_roles = User.query.filter(User.role.in_(['driver', 'filler'])).all()
            for d in drivers_with_roles:
                pending = DriverJob.query.filter_by(
                    driver_username=d.username, status='Pending'
                ).order_by(DriverJob.queue_position).all()
                in_progress = DriverJob.query.filter_by(
                    driver_username=d.username, status='In Progress'
                ).order_by(DriverJob.queue_position).all()
                completed_today = DriverJob.query.filter(
                    DriverJob.driver_username == d.username,
                    DriverJob.status == 'Completed',
                    db.func.date(DriverJob.completed_at) == datetime.now().date()
                ).all()
                driver_jobs[d.username] = {
                    'pending': pending,
                    'in_progress': in_progress,
                    'completed_today': completed_today,
                    'driver_name': d.name or d.username,
                    'username': d.username,
                    'role': d.role
                }
        except Exception as e:
            print("[admin_drivers] error loading job queues:", e)

    customers_list = []
    try:
        customers_list = [c.name for c in Customer.query.order_by(Customer.name).all()]
    except Exception as e:
        print("[admin_drivers] error loading customers list:", e)

    today_str = date.today().strftime('%d-%m-%Y')

    return render_template('drivers.html',
        user=session['user'],
        data=data,
        driver_jobs=driver_jobs,
        customers_list=customers_list,
        today_str=today_str
    )

@app.route('/admin/movement')
@admin_required
def admin_movement():
    data        = build_daily_movement()
    labels      = [r['date'] for r in data]
    delivered   = [r['delivered'] for r in data]   # fixed: was 'out'
    collected   = [r['collected'] for r in data]
    return render_template('movement.html',
        user      = session['user'],
        data      = data,
        labels    = labels,
        delivered = delivered,
        collected = collected
    )

@app.route('/admin/search')
@admin_required
def admin_search():
    uid     = request.args.get('uid', '').strip()
    history = get_cylinder_history(uid) if uid else []
    all_uids = resolve_all_cylinder_uids(uid) if uid else set()
    current = None
    if history:
        # Current status = last delivery not yet collected
        events = build_events()
        cyl_owner = {}
        for ev in events:
            ev_uid = (ev.get('uid') or '').strip().upper()
            if ev_uid in all_uids:
                if ev['action'] == 'Delivery':
                    cyl_owner['owner'] = ev['customer']
                    cyl_owner['since'] = ev['date']
                elif ev['action'] == 'Collection':
                    cyl_owner = {}
        current = cyl_owner if cyl_owner else None

    scan_rows = get_scan_rows()
    drivers = sorted(list(set(r['driver'].strip() for r in scan_rows if r.get('driver') and r['driver'].strip())))

    return render_template('search.html',
        user    = session['user'],
        uid     = uid,
        history = history,
        current = current,
        drivers = drivers
    )
def get_customer_receipt_history(customer_name):
    """Returns receipt send history for a customer from the Customer Map table, falling back to Sheets.
    Returns list of dicts: {date, time, driver, action, count, status}
    """
    try:
        if os.environ.get('DATABASE_URL'):
            maps = CustomerMap.query.filter(CustomerMap.customer.ilike(customer_name)).all()
            if maps:
                out = []
                for m in maps:
                    status = m.receipt_status or ''
                    if not status.lower().startswith('sent'):
                        continue
                    out.append({
                        'date':   m.scan_date,
                        'time':   m.scan_time or '',
                        'driver': m.driver or '',
                        'action': m.action or '',
                        'count':  str(m.count or 0),
                        'status': status,
                    })
                out.reverse()
                return out
    except Exception as e:
        print("[db] Error reading receipt history from DB, falling back to Sheets:", e)

    if map_ws is None:
        return []
    try:
        rows = map_ws.get_all_values()
        if len(rows) < 2:
            return []
        out = []
        for r in rows[1:]:
            if len(r) < 7:
                continue
            cust = r[6].strip() if len(r) > 6 else ''
            status = r[8].strip() if len(r) > 8 else ''
            if cust.lower() != customer_name.lower():
                continue
            if not status.lower().startswith('sent'):
                continue
            out.append({
                'date':   r[0].strip(),
                'time':   r[1].strip(),
                'driver': r[2].strip(),
                'action': r[3].strip(),
                'count':  r[4].strip() if len(r) > 4 else '0',
                'status': status,
            })
        out.reverse()
        return out
    except Exception as e:
        print('Error reading receipt history from sheet:', e)
        return []

def get_customer_map_batches():
    """Returns list of all Customer Map batches from PostgreSQL, falling back to Sheets."""
    try:
        if os.environ.get('DATABASE_URL'):
            maps = CustomerMap.query.all()
            if maps:
                out = [{
                    'row_num': None,
                    'date': m.scan_date,
                    'time': m.scan_time or '',
                    'driver': m.driver or '',
                    'action': m.action or '',
                    'count': str(m.count or 0),
                    'uids': m.uids or '',
                    'customer': m.customer or '',
                    'send_receipt': 'TRUE' if m.send_receipt else 'FALSE',
                    'status': m.receipt_status or ''
                } for m in maps]
                out.reverse()
                return out
    except Exception as e:
        print("[db] Error reading map batches from DB, falling back to Sheets:", e)

    if map_ws is None:
        return []
    try:
        rows = map_ws.get_all_values()
        if len(rows) < 2:
            return []
        out = []
        for idx, r in enumerate(rows[1:]):
            # Columns: Date(0), Time(1), Driver(2), Action(3), Count(4), UIDs(5), Customer(6), Send Receipt?(7), Receipt Status(8)
            if len(r) >= 4:
                out.append({
                    'row_num': idx + 2,
                    'date': r[0].strip(),
                    'time': r[1].strip(),
                    'driver': r[2].strip(),
                    'action': r[3].strip(),
                    'count': r[4].strip() if len(r) > 4 else '0',
                    'uids': r[5].strip() if len(r) > 5 else '',
                    'customer': r[6].strip() if len(r) > 6 else '',
                    'send_receipt': r[7].strip() if len(r) > 7 else 'FALSE',
                    'status': r[8].strip() if len(r) > 8 else ''
                })
        # Show newest batches first (reverse order)
        out.reverse()
        return out
    except Exception as e:
        print("Error reading Customer Map from sheet:", e)
        return []

@app.route('/admin/receipts')
@admin_required
def admin_receipts():
    batches = get_customer_map_batches()
    customers = get_customer_names()
    emails = get_customer_emails()
    
    for b in batches:
        uids_list = [u.strip() for u in (b.get('uids') or '').split(',') if u.strip()]
        b['has_gas_bank'] = any(is_gas_bank(u) for u in uids_list)

    # Calculate counts in Python to avoid template filter errors
    sent_count = sum(1 for b in batches if str(b.get('status', '')).startswith('Sent'))
    pending_count = sum(1 for b in batches if b.get('customer') and not str(b.get('status', '')).startswith('Sent'))
    unmapped_count = sum(1 for b in batches if not b.get('customer'))
    
    return render_template('receipts.html',
        user=session['user'],
        batches=batches,
        customers=customers,
        emails=emails,
        sent_count=sent_count,
        pending_count=pending_count,
        unmapped_count=unmapped_count
    )

@app.route('/admin/update_mapping', methods=['POST'])
@admin_required
def admin_update_mapping():
    data = request.get_json() or {}
    date_val = data.get('date', '').strip()
    time_val = data.get('time', '').strip()
    driver_val = data.get('driver', '').strip()
    action_val = data.get('action', '').strip()
    customer_val = data.get('customer', '').strip()

    if not (date_val and time_val and driver_val and action_val):
        return jsonify({'status': 'Error', 'message': 'Missing batch identifiers'})

    try:
        db_written = False
        if os.environ.get('DATABASE_URL'):
            try:
                # 1. Update CustomerMap
                cmap = CustomerMap.query.filter_by(
                    scan_date=date_val,
                    scan_time=time_val,
                    driver=driver_val,
                    action=action_val
                ).first()
                if cmap:
                    cmap.customer = customer_val

                # 2. Update individual Scan records
                scans_to_update = Scan.query.filter_by(
                    scan_date=date_val,
                    scan_time=time_val,
                    driver=driver_val,
                    action=action_val
                ).all()
                for s in scans_to_update:
                    s.customer = customer_val

                # 3. If Delivery, update location of UIDs in Cylinder registry table
                if action_val == 'Delivery':
                    uids = []
                    if cmap and cmap.uids:
                        uids = [u.strip().upper() for u in cmap.uids.split(',') if u.strip()]
                    else:
                        uids = [s.cylinder_uid.upper() for s in scans_to_update]
                    
                    for uid in uids:
                        c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                        if c_db:
                            c_db.location = customer_val

                db.session.commit()

                clear_cache()
                db_written = True
                print(f"[db] Mapped customer {customer_val} to batch, individual scans, and cylinders in DB.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error mapping customer in DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return jsonify({'status': 'Error', 'message': f"Database error: {str(dbe)}"})

        # Mirror to Google Sheets
        try:
            if map_ws is not None:
                rows = map_ws.get_all_values()
                for idx, r in enumerate(rows):
                    if idx == 0:
                        continue
                    if len(r) >= 4:
                        if (r[0].strip() == date_val and 
                            r[1].strip() == time_val and 
                            r[2].strip() == driver_val and 
                            r[3].strip() == action_val):
                            map_ws.update_cell(idx + 1, 7, customer_val) # Column G is 7
                            break
        except Exception as se:
            print("[sheets] Error mirroring mapping update to Sheets:", se)
            if not db_written:
                raise se

        clear_cache()
        return jsonify({'status': 'Success', 'message': 'Customer mapped successfully'})
    except Exception as e:
        return jsonify({'status': 'Error', 'message': 'Failed, please try again.'})

@app.route('/admin/send_receipt', methods=['POST'])
@admin_required
def admin_send_receipt():
    data = request.get_json() or {}
    date_val = data.get('date', '').strip()
    time_val = data.get('time', '').strip()
    driver_val = data.get('driver', '').strip()
    action_val = data.get('action', '').strip()

    if not (date_val and time_val and driver_val and action_val):
        return jsonify({'status': 'Error', 'message': 'Missing batch identifiers'})

    try:
        # Determine customer name from DB first
        customer_name = ""
        db_record = None
        if os.environ.get('DATABASE_URL'):
            try:
                db_record = CustomerMap.query.filter_by(
                    scan_date=date_val,
                    scan_time=time_val,
                    driver=driver_val,
                    action=action_val
                ).first()
                if db_record:
                    customer_name = db_record.customer or ""
            except Exception as dbe:
                print("[db] Error looking up customer map for receipt in DB:", dbe)

        # If not found in DB or DB offline, read from Sheets
        if not customer_name:
            if map_ws is not None:
                rows = map_ws.get_all_values()
                for idx, r in enumerate(rows):
                    if idx == 0:
                        continue
                    if len(r) >= 7:
                        if (r[0].strip() == date_val and 
                            r[1].strip() == time_val and 
                            r[2].strip() == driver_val and 
                            r[3].strip() == action_val):
                            customer_name = r[6].strip()
                            break

        if not customer_name:
            return jsonify({'status': 'Error', 'message': 'Please map a customer first'})

        # Validate if email exists for this customer
        emails = get_customer_emails()
        email = emails.get(customer_name, '').strip()
        if not email or '@' not in email:
            return jsonify({'status': 'Error', 'message': f"Missing Email: Please enter an email address for {customer_name} in the Customers page first."})

        # Database update first
        db_written = False
        if os.environ.get('DATABASE_URL'):
            try:
                if not db_record:
                    db_record = CustomerMap.query.filter_by(
                        scan_date=date_val,
                        scan_time=time_val,
                        driver=driver_val,
                        action=action_val
                    ).first()
                if db_record:
                    db_record.send_receipt = True
                    db_record.receipt_status = "Sending..."
                    db.session.commit()
                    clear_cache()
                    db_written = True
                    print("[db] Triggered send receipt in database.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error triggering send receipt in DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return jsonify({'status': 'Error', 'message': f"Database error: {str(dbe)}"})

        # Sheets update
        try:
            if map_ws is not None:
                rows = map_ws.get_all_values()
                for idx, r in enumerate(rows):
                    if idx == 0:
                        continue
                    if len(r) >= 4:
                        if (r[0].strip() == date_val and 
                            r[1].strip() == time_val and 
                            r[2].strip() == driver_val and 
                            r[3].strip() == action_val):
                            map_ws.update(f"H{idx + 1}:I{idx + 1}", [[True, "Sending..."]], value_input_option='USER_ENTERED')
                            break
        except Exception as se:
            print("[sheets] Error mirroring send receipt trigger to Sheets:", se)
            if not db_written:
                raise se

        clear_cache()
        return jsonify({'status': 'Success', 'message': 'Receipt trigger sent'})
    except Exception as e:
        return jsonify({'status': 'Error', 'message': 'Failed, please try again.'})

@app.route('/admin/receipt_status')
@admin_required
def admin_receipt_status():
    date_val = request.args.get('date', '').strip()
    time_val = request.args.get('time', '').strip()
    driver_val = request.args.get('driver', '').strip()
    action_val = request.args.get('action', '').strip()

    if not (date_val and time_val and driver_val and action_val):
        return jsonify({'status': 'Error', 'message': 'Missing batch identifiers'})

    try:
        db_record = None
        # 1. Fast path: check DB first
        if os.environ.get('DATABASE_URL'):
            try:
                db_record = CustomerMap.query.filter_by(
                    scan_date=date_val,
                    scan_time=time_val,
                    driver=driver_val,
                    action=action_val
                ).first()
                if db_record:
                    db_status = db_record.receipt_status or ''
                    # If DB already has a final status, return immediately
                    if db_status and db_status != 'Sending...' and not db_status.startswith('Error:'):
                        return jsonify({
                            'status': 'Success',
                            'send_receipt': 'TRUE' if db_record.send_receipt else 'FALSE',
                            'receipt_status': db_status
                        })
            except Exception as dbe:
                print("[db] Error reading receipt status from DB:", dbe)

        # 2. Slow path: read from Sheets (Apps Script writes here directly)
        if map_ws is not None:
            try:
                rows = map_ws.get_all_values()
                for idx, r in enumerate(rows[1:]):
                    if len(r) >= 4:
                        if (r[0].strip() == date_val and
                            r[1].strip() == time_val and
                            r[2].strip() == driver_val and
                            r[3].strip() == action_val):
                            send_receipt = r[7].strip() if len(r) > 7 else 'FALSE'
                            sheet_status = r[8].strip() if len(r) > 8 else ''

                            # Mirror final status back to DB immediately so future polls are fast
                            if sheet_status and sheet_status != 'Sending...' and db_record:
                                try:
                                    db_record.receipt_status = sheet_status
                                    db_record.send_receipt = send_receipt.upper() in ('TRUE', '1', 'YES')
                                    db.session.commit()
                                    clear_cache()
                                    print(f"[db] Mirrored receipt status from Sheets to DB: {sheet_status}")
                                except Exception as dbe2:
                                    db.session.rollback()
                                    print("[db] Error mirroring receipt status to DB:", dbe2)

                            return jsonify({
                                'status': 'Success',
                                'send_receipt': send_receipt,
                                'receipt_status': sheet_status
                            })
            except Exception as se:
                print("[sheets] Error reading receipt status from Sheets:", se)

        # 3. If DB had a Sending... record but Sheets is unavailable, return DB value
        if db_record:
            return jsonify({
                'status': 'Success',
                'send_receipt': 'TRUE' if db_record.send_receipt else 'FALSE',
                'receipt_status': db_record.receipt_status or ''
            })

        return jsonify({'status': 'Error', 'message': 'Batch row not found'})
    except Exception as e:
        return jsonify({'status': 'Error', 'message': 'Failed, please try again.'})


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Inventory & Bulk Tanks Calculations ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬

def parse_mix_ratio(mix_ratio_str, gas_type):
    """Parses mix ratio percentages from a string."""
    if not mix_ratio_str:
        if gas_type == 'ACM':
            return {'Argon': 0.9073, 'CO2': 0.1928}  # default ACM 90/10 ratio
        elif gas_type == 'AHM':
            return {'Argon': 0.9886}  # default AHM
        return {}
    
    mix_ratio_str = str(mix_ratio_str).upper()
    arg_match = re.search(r'(\d+)%\s*(?:ARG|ARGON)', mix_ratio_str)
    co2_match = re.search(r'(\d+)%\s*(?:CO2|CARBON)', mix_ratio_str)
    n2_match = re.search(r'(\d+)%\s*(?:N2|NITROGEN)', mix_ratio_str)
    oxy_match = re.search(r'(\d+)%\s*(?:O2|OXY|OXYGEN)', mix_ratio_str)
    
    parts = {}
    if arg_match: parts['Argon'] = float(arg_match.group(1)) / 100.0
    if co2_match: parts['CO2'] = float(co2_match.group(1)) / 100.0
    if n2_match: parts['N2'] = float(n2_match.group(1)) / 100.0
    if oxy_match: parts['Oxygen'] = float(oxy_match.group(1)) / 100.0
    
    if not parts:
        slash_match = re.search(r'(\d+)\s*/\s*(\d+)', mix_ratio_str)
        if slash_match:
            val1 = float(slash_match.group(1))
            val2 = float(slash_match.group(2))
            if gas_type == 'ACM':
                if val1 == 90 and val2 == 10:
                    return {'Argon': 0.9073, 'CO2': 0.1928}
                elif val1 == 80 and val2 == 20:
                    return {'Argon': 0.80, 'CO2': 0.20}
                else:
                    total = val1 + val2
                    return {'Argon': val1 / total, 'CO2': val2 / total}
            elif gas_type == 'AHM':
                total = val1 + val2
                return {'Argon': val1 / total}
                
    if not parts:
        if gas_type == 'ACM':
            return {'Argon': 0.9073, 'CO2': 0.1928}
        elif gas_type == 'AHM':
            return {'Argon': 0.9886}
            
    return parts

def get_tank_data_for_date(target_date_str):
    """Fetches opening stock, dead volume, capacity, and unit for bulk tanks."""
    global bulk_tanks_ws
    defaults = {
        'Argon': {'opening': 5664.03, 'dead_volume': 500.0, 'capacity': 10000.0, 'unit': 'Cum'},
        'CO2': {'opening': 10941.05, 'dead_volume': 200.0, 'capacity': 15000.0, 'unit': 'KG'},
        'N2': {'opening': 4271.20, 'dead_volume': 300.0, 'capacity': 8000.0, 'unit': 'Cum'},
        'Oxygen': {'opening': 9215.30, 'dead_volume': 400.0, 'capacity': 12000.0, 'unit': 'Cum'}
    }
    try:
        records = []
        db_loaded = False
        if os.environ.get('DATABASE_URL'):
            try:
                tanks = BulkTank.query.all()
                if tanks:
                    for t in tanks:
                        records.append({
                            'date': t.date,
                            'date_obj': parse_date(t.date),
                            'gas': t.gas,
                            'opening': t.opening,
                            'dead_volume': t.dead_volume,
                            'capacity': t.capacity,
                            'unit': t.unit
                        })
                    db_loaded = True
            except Exception as dbe:
                print("[db] Error reading bulk tanks from DB, falling back to Sheets:", dbe)

        if not db_loaded:
            if bulk_tanks_ws is None and doc:
                try: bulk_tanks_ws = doc.worksheet(BULK_TANKS_NAME)
                except Exception: pass
            if bulk_tanks_ws is None:
                return defaults
            
            rows = bulk_tanks_ws.get_all_values()
            if len(rows) < 2:
                return defaults
                
            for r in rows[1:]:
                if len(r) >= 6 and r[0].strip():
                    try:
                        records.append({
                            'date': r[0].strip(),
                            'date_obj': parse_date(r[0]),
                            'gas': r[1].strip(),
                            'opening': float(r[2].strip() or 0.0),
                            'dead_volume': float(r[3].strip() or 0.0),
                            'capacity': float(r[4].strip() or 0.0),
                            'unit': r[5].strip()
                        })
                    except ValueError:
                        continue
                    
        target_records = [rec for rec in records if rec['date'] == target_date_str]
        if target_records:
            out = {}
            for rec in target_records:
                out[rec['gas']] = {
                    'opening': rec['opening'],
                    'dead_volume': rec['dead_volume'],
                    'capacity': rec['capacity'],
                    'unit': rec['unit']
                }
            for g in defaults:
                if g not in out:
                    out[g] = defaults[g]
            return out
            
        # Rollover closing stock of previous date
        sorted_records = sorted([r for r in records if r['date_obj'] is not None], key=lambda x: x['date_obj'])
        if not sorted_records:
            return defaults
            
        target_date_obj = parse_date(target_date_str)
        prev_records = []
        if target_date_obj:
            prev_records = [r for r in sorted_records if r['date_obj'] < target_date_obj]
            
        if prev_records:
            latest_prev_date = prev_records[-1]['date']
            prev_date_records = [r for r in prev_records if r['date'] == latest_prev_date]
        else:
            latest_date = sorted_records[-1]['date']
            prev_date_records = [r for r in sorted_records if r['date'] == latest_date]
            latest_prev_date = latest_date
            
        prev_used = calculate_used_today(latest_prev_date)
        out = {}
        for rec in prev_date_records:
            used = prev_used.get(rec['gas'], 0.0)
            closing = max(0.0, rec['opening'] - used)
            out[rec['gas']] = {
                'opening': round(closing, 2),
                'dead_volume': rec['dead_volume'],
                'capacity': rec['capacity'],
                'unit': rec['unit']
            }
        for g in defaults:
            if g not in out:
                out[g] = defaults[g]
        return out
        
    except Exception as e:
        print("Error fetching bulk tank data:", e)
        return defaults

def calculate_used_today(target_date_str):
    """Calculates used gas today from fillings logged in scan log."""
    used = {'Argon': 0.0, 'CO2': 0.0, 'N2': 0.0, 'Oxygen': 0.0}
    try:
        fillings = []
        db_loaded = False
        if os.environ.get('DATABASE_URL'):
            try:
                scans = Scan.query.filter_by(scan_date=target_date_str, action='Filling').all()
                fillings = [s.cylinder_uid.strip().upper() for s in scans if s.cylinder_uid]
                db_loaded = True
            except Exception as dbe:
                print("[db] Error querying scans for calculate_used_today, falling back to Sheets:", dbe)

        if not db_loaded:
            if scan_ws is None and doc:
                try: scan_ws = doc.worksheet(SCAN_SHEET_NAME)
                except Exception: pass
            if scan_ws is None:
                return used
                
            rows = scan_ws.get_all_values()
            if len(rows) < 2:
                return used
                
            for r in rows[1:]:
                if len(r) >= 5:
                    if r[0].strip() == target_date_str and r[3].strip() == 'Filling':
                        fillings.append(r[4].strip().upper())
                        
        if not fillings:
            return used
            
        cylinders = get_all_cylinders()
        maintenance = get_all_maintenance()
        cyl_map = {c['uid'].upper(): c for c in cylinders}
        
        for uid in fillings:
            cyl = cyl_map.get(uid)
            if cyl:
                gas_type = cyl['gas_type'].upper()
                cyl_type = cyl['cylinder_type'].capitalize()
            else:
                cyl_type = 'Standard'
                if uid.startswith('ARG'): gas_type = 'ARG'
                elif uid.startswith('CO2'): gas_type = 'CO2'
                elif uid.startswith('N2'): gas_type = 'N2'
                elif uid.startswith('OXY'): gas_type = 'OXY'
                elif uid.startswith('ACM'): gas_type = 'ACM'
                else: continue
                
            maint = maintenance.get(uid, {})
            try:
                capacity = float(maint.get('gas_capacity') or 0.0) if maint.get('gas_capacity') else None
            except ValueError:
                capacity = None
                
            mix_ratio = maint.get('mix_ratio', '')
            
            if capacity is None:
                if gas_type == 'ARG':
                    capacity = 7.0 if cyl_type == 'Standard' else 0.88
                elif gas_type == 'CO2':
                    capacity = 30.0
                elif gas_type == 'N2':
                    capacity = 7.0 if cyl_type == 'Standard' else 0.88
                elif gas_type == 'OXY':
                    capacity = 7.0 if cyl_type == 'Standard' else 0.88
                elif gas_type == 'ACM':
                    capacity = 7.0
                elif gas_type == 'AHM':
                    capacity = 7.0
                else:
                    capacity = 0.0
                    
            if gas_type == 'ARG':
                used['Argon'] += capacity
            elif gas_type == 'CO2':
                used['CO2'] += capacity
            elif gas_type == 'N2':
                used['N2'] += capacity
            elif gas_type == 'OXY':
                used['Oxygen'] += capacity
            elif gas_type == 'ACM':
                ratios = parse_mix_ratio(mix_ratio, 'ACM')
                used['Argon'] += capacity * ratios.get('Argon', 0.80)
                used['CO2'] += capacity * ratios.get('CO2', 0.20)
            elif gas_type == 'AHM':
                ratios = parse_mix_ratio(mix_ratio, 'AHM')
                used['Argon'] += capacity * ratios.get('Argon', 0.92)
                
        for k in used:
            used[k] = round(used[k], 2)
        return used
    except Exception as e:
        print("Error calculating used today:", e)
        return used

def calculate_fleet_sizes():
    """Calculates fleet size (total cylinder count) by gas type."""
    cylinders = get_all_cylinders()
    fleet = {'Argon': 0, 'CO2': 0, 'N2': 0, 'Oxygen': 0}
    for c in cylinders:
        if (c.get('status') or '').strip().capitalize() == 'Party':
            continue
        owner = (c.get('owner') or '').strip().upper()
        if owner and owner not in ('DEPOT', 'COMPANY'):
            continue
        gas = c.get('gas_type', '').upper()
        if gas in ('ARG', 'ACM', 'AHM'):
            fleet['Argon'] += 1
        elif gas == 'CO2':
            fleet['CO2'] += 1
        elif gas in ('N2', 'N2D'):
            fleet['N2'] += 1
        elif gas == 'OXY':
            fleet['Oxygen'] += 1
    return fleet

def calculate_table1_filled_inventory():
    """Calculates Table 1 ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Filled Cylinder Inventory."""
    cylinders = get_all_cylinders()
    maintenance = get_all_maintenance()
    
    products_config = get_products_config()
    
    t1_rows = {p['id']: {**p, 'filled_count': 0, 'total_gas': 0.0} for p in products_config}
    
    for c in cylinders:
        if c.get('status') != 'Filled':
            continue
            
        uid = c.get('uid', '').strip().upper()
        gas_type = c.get('gas_type', '').upper()
        cyl_type = c.get('cylinder_type', '').capitalize()
        maint = maintenance.get(uid, {})
        
        try:
            capacity = float(maint.get('gas_capacity') or 0.0) if maint.get('gas_capacity') else None
        except ValueError:
            capacity = None
            
        mix_ratio = maint.get('mix_ratio', '')
        
        pid = None
        if gas_type == 'ARG':
            pid = 'arg_pura' if cyl_type == 'Standard' else 'arg_dura'
        elif gas_type == 'CO2':
            pid = 'co2_pure'
        elif gas_type == 'N2':
            pid = 'n2_cyl' if cyl_type == 'Standard' else 'n2_dura'
        elif gas_type == 'OXY':
            pid = 'oxygen_pure' if cyl_type == 'Standard' else 'oxygen_dura'
        elif gas_type == 'ACM':
            pid = 'acm_90_10'
        elif gas_type == 'AHM':
            if '98' in mix_ratio:
                pid = 'ahm_98_02'
            else:
                pid = 'ahm_92_08'
                
        if pid:
            if pid == 'acm_90_10':
                t1_rows['acm_90_10']['filled_count'] += 1
                t1_rows['co2_90_10']['filled_count'] += 1
                cap_val = capacity if capacity is not None else 7.0
                t1_rows['acm_90_10']['total_gas'] += cap_val * 0.9073
                t1_rows['co2_90_10']['total_gas'] += cap_val * 0.1928
            else:
                t1_rows[pid]['filled_count'] += 1
                cap_val = capacity if capacity is not None else t1_rows[pid]['gas_per_cyl']
                t1_rows[pid]['total_gas'] += cap_val
                
    results = []
    total_physical_filled = 0
    total_cum = 0.0
    total_kg = 0.0
    
    for p in products_config:
        res = t1_rows[p['id']]
        res['total_gas'] = round(res['total_gas'], 3)
        results.append(res)
        
        if not res.get('is_virtual'):
            total_physical_filled += res['filled_count']
        if res['unit'] == 'Cum':
            total_cum += res['total_gas']
        elif res['unit'] == 'KG':
            total_kg += res['total_gas']
            
    return {
        'rows': results,
        'total_filled': total_physical_filled,
        'total_cum': round(total_cum, 3),
        'total_kg': round(total_kg, 3)
    }

def calculate_table2_bulk_inventory(target_date_str):
    """Calculates Table 2 ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Bulk Tank Inventory."""
    tanks = get_tank_data_for_date(target_date_str)
    used = calculate_used_today(target_date_str)
    fleet = calculate_fleet_sizes()
    
    gases = [
        {'id': 'Argon', 'name': 'Argon'},
        {'id': 'CO2', 'name': 'CO2'},
        {'id': 'N2', 'name': 'N2'},
        {'id': 'Oxygen', 'name': 'Oxygen'}
    ]
    
    rows = []
    for g in gases:
        tank_data = tanks.get(g['id'], {'opening': 0.0, 'dead_volume': 0.0, 'capacity': 10000.0, 'unit': 'Cum'})
        used_today = used.get(g['id'], 0.0)
        closing = round(max(0.0, tank_data['opening'] - used_today), 2)
        usable = round(max(0.0, tank_data['opening'] - tank_data['dead_volume']), 2)
        
        rows.append({
            'gas': g['name'],
            'opening': tank_data['opening'],
            'used_today': used_today,
            'closing': closing,
            'usable': usable,
            'dead_volume': tank_data['dead_volume'],
            'capacity': tank_data['capacity'],
            'fleet': fleet.get(g['id'], 0),
            'unit': tank_data['unit']
        })
        
    return rows

def update_tank_opening_stock(date_str, gas_name, opening, capacity, dead_volume, unit):
    """Updates opening stock, capacity, and dead volume for a specific gas and date in database first, then mirror to Sheets."""
    global bulk_tanks_ws
    try:
        db_written = False
        if os.environ.get('DATABASE_URL'):
            try:
                bt = BulkTank.query.filter_by(date=date_str, gas=gas_name).first()
                if bt:
                    bt.opening = float(opening)
                    bt.dead_volume = float(dead_volume)
                    bt.capacity = float(capacity)
                    bt.unit = unit
                else:
                    bt = BulkTank(
                        date=date_str,
                        gas=gas_name,
                        opening=float(opening),
                        dead_volume=float(dead_volume),
                        capacity=float(capacity),
                        unit=unit
                    )
                    db.session.add(bt)
                db.session.commit()
                clear_cache()
                db_written = True
                print(f"[db] Updated bulk tank stock for {gas_name} on {date_str} in DB.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error updating bulk tank stock in DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return False

        # Mirror to Google Sheets
        try:
            if bulk_tanks_ws is None and doc:
                try: bulk_tanks_ws = doc.worksheet(BULK_TANKS_NAME)
                except Exception: pass
            
            if bulk_tanks_ws is not None:
                rows = bulk_tanks_ws.get_all_values()
                row_num = None
                for idx, r in enumerate(rows):
                    if idx == 0: continue
                    if len(r) >= 2 and r[0].strip() == date_str and r[1].strip() == gas_name:
                        row_num = idx + 1
                        break
                        
                row_data = [date_str, gas_name, float(opening), float(dead_volume), float(capacity), unit]
                if row_num:
                    bulk_tanks_ws.update(f'A{row_num}:F{row_num}', [row_data])
                else:
                    bulk_tanks_ws.append_row(row_data)
        except Exception as se:
            print("[sheets] Error mirroring bulk tank update to Sheets:", se)
            if not db_written:
                raise se

        return True
    except Exception as e:
        print("Error updating tank opening stock:", e)
        return False

def calculate_daily_dispatch_report(target_date_str):
    """Calculates customer-wise dispatches (deliveries) and collections on target_date_str.
    Gas columns are built dynamically from get_products_config() so any product
    add/rename/delete is automatically reflected in the matrix.
    """
    global scan_ws

    # ── Build dynamic gas columns from products config ──────────────────────
    # Each entry: {'key': str, 'label': str, 'is_dura': bool}
    # 'Dura' is always the last column (cylinder type, not gas type)
    products = get_products_config()
    seen_gas = {}   # upper_key → display label (preserves insertion order)
    for p in products:
        g = (p.get('gas_type') or '').strip()
        if not g:
            continue
        key = g.upper()
        if key not in seen_gas:
            # Use the product name as label if it's informative, else the gas_type
            label = (p.get('name') or g).strip()
            seen_gas[key] = label

    # gas_cols is a list of {'key': 'OXY', 'label': 'Oxygen'} — used by backend and template
    gas_cols = [{'key': k, 'label': l} for k, l in seen_gas.items()]
    # Always append Dura as the last column (cylinder type col)
    gas_cols.append({'key': 'DURA', 'label': 'Dura'})
    # Append UNKNOWN column so unidentifiable cylinders are never silently dropped
    gas_cols.append({'key': 'UNKNOWN', 'label': 'Unknown'})

    all_col_keys = [c['key'] for c in gas_cols]  # e.g. ['OXY', 'ACM', ..., 'DURA']

    def make_empty_row():
        """Return a zeroed dict for all gas columns."""
        row = {}
        for c in gas_cols:
            if c['key'] == 'DURA':
                row['DURA'] = {'count': 0, 'gases': {}}
            else:
                row[c['key']] = 0
        return row

    def make_empty_totals():
        row = {c['key']: 0 for c in gas_cols}
        return {
            'dispatch':   dict(row),
            'collection': dict(row),
            'dispatch_total':   0,
            'collection_total': 0
        }

    empty_report = {
        'company_rows':   [],
        'party_rows':     [],
        'company_totals': make_empty_totals(),
        'party_totals':   make_empty_totals(),
        'grand_totals':   make_empty_totals(),
        'gas_cols':       gas_cols,
    }

    try:
        # ── 1. Load scans for the day ────────────────────────────────────────
        day_scans = []
        db_loaded = False
        if os.environ.get('DATABASE_URL'):
            try:
                scans = Scan.query.filter(
                    Scan.scan_date == target_date_str,
                    Scan.action.in_(['Delivery', 'Collection', 'Party Refill'])
                ).all()
                for s in scans:
                    day_scans.append({
                        'action':    s.action,
                        'uid':       s.cylinder_uid.strip().upper(),
                        'customer':  s.customer.strip() if s.customer else '',
                        'gas_type':  (s.gas_type or '').strip()
                    })
                db_loaded = True
            except Exception as dbe:
                print("[db] Error in calculate_daily_dispatch_report query, falling back to Sheets:", dbe)

        if not db_loaded:
            if scan_ws is None and doc:
                try: scan_ws = doc.worksheet(SCAN_SHEET_NAME)
                except Exception: pass
            if scan_ws is None:
                return empty_report

            rows = scan_ws.get_all_values()
            if len(rows) < 2:
                return empty_report

            for r in rows[1:]:
                if len(r) >= 6:
                    if r[0].strip() == target_date_str and r[3].strip() in ('Delivery', 'Collection', 'Party Refill'):
                        day_scans.append({
                            'action':   r[3].strip(),
                            'uid':      r[4].strip().upper(),
                            'customer': r[5].strip(),
                            'gas_type': r[6].strip() if len(r) > 6 else ''
                        })

        if not day_scans:
            return empty_report

        # ── 2. Build cylinder lookup ─────────────────────────────────────────
        cylinders  = get_all_cylinders()
        cyl_map    = {c['uid'].upper(): c for c in cylinders}

        # ── 3. Build a gas-type → column-key lookup (case-insensitive prefix) ─
        def resolve_col_key(gas_type_raw, uid):
            """Map a gas_type string to the matching column key, or create a new one."""
            gas = gas_type_raw.strip().upper()

            # Exact match first
            if gas in seen_gas:
                return gas

            # Prefix / substring match against known keys
            for k in seen_gas:
                if k in gas or gas in k:
                    return k

            # Special fallbacks by UID prefix
            if 'DURA' in uid:
                return 'DURA'

            # If not found in products at all, register it as a new column on the fly
            if gas and gas != 'DURA':
                if gas not in seen_gas:
                    seen_gas[gas] = gas
                    # Insert before DURA and UNKNOWN
                    insert_idx = max(0, len(gas_cols) - 2) if 'UNKNOWN' in [c['key'] for c in gas_cols] else max(0, len(gas_cols) - 1)
                    gas_cols.insert(insert_idx, {'key': gas, 'label': gas})
                    # Backfill 0 for existing rows (handled below via .get(..., 0))
                return gas

            return None   # truly unknown — skip

        # ── 4. Build last_gas history map for fallback ───────────────────────
        last_gas = {}
        if os.environ.get('DATABASE_URL'):
            try:
                earlier_scans = Scan.query.filter(
                    Scan.gas_type.isnot(None),
                    Scan.gas_type != '',
                    Scan.scan_date != target_date_str
                ).order_by(Scan.id.asc()).all()
                for es in earlier_scans:
                    es_uid = (es.cylinder_uid or '').strip().upper()
                    es_gas = (es.gas_type or '').strip().upper()
                    if es_uid and es_gas:
                        last_gas[es_uid] = es_gas
            except Exception as he:
                print("[dispatch_report] Error building last_gas history map:", he)
        elif scan_ws:
            try:
                for r in scan_ws.get_all_values()[1:]:
                    if len(r) >= 7 and r[0].strip() != target_date_str and r[4].strip() and r[6].strip():
                        last_gas[r[4].strip().upper()] = r[6].strip().upper()
            except Exception:
                pass

        # ── 5. Accumulate counts ─────────────────────────────────────────────
        company_customers = {}
        party_customers   = {}

        for s in day_scans:
            uid      = (s.get('uid') or '').strip().upper()
            action   = (s.get('action') or '').strip().lower()
            customer = (s.get('customer') or '').strip() or '(No Customer)'
            scan_gas = (s.get('gas_type') or '').strip().upper()
            if not scan_gas:
                scan_gas = last_gas.get(uid, '')

            cyl     = cyl_map.get(uid)
            owner   = (cyl.get('owner', '') if cyl else '').strip()
            is_company_owned = not owner or owner.upper() in ('COMPANY', 'DEPOT')

            # Determine gas type and cylinder type
            cyl_type = 'Standard'
            if cyl:
                reg_gas = (cyl.get('gas_type') or '').strip().upper()
                gas_type = reg_gas or scan_gas
                cyl_type = (cyl.get('cylinder_type') or 'Standard').capitalize()
                if not reg_gas and scan_gas and ('DURA' in scan_gas or 'DURA' in uid):
                    cyl_type = 'Dura'
            elif scan_gas:
                gas_type = scan_gas
                cyl_type = 'Dura' if 'DURA' in scan_gas or 'DURA' in uid else 'Standard'
            else:
                # Fallback: guess from UID prefix
                gas_type = ''
                if 'DURA' in uid:
                    cyl_type = 'Dura'
                for k in seen_gas:
                    if uid.startswith(k):
                        gas_type = k
                        break

            # Determine column key
            if cyl_type == 'Dura' or 'DURA' in gas_type:
                col_key = 'DURA'
            else:
                col_key = resolve_col_key(gas_type, uid) if gas_type else None

            if col_key is None:
                col_key = 'UNKNOWN' 

            group = company_customers if is_company_owned else party_customers

            if customer not in group:
                group[customer] = {
                    'dispatch':      make_empty_row(),
                    'collection':    make_empty_row(),
                    'has_gas_bank':  False,
                    'dispatch_gb':   {},
                    'collection_gb': {},
                }

            act_key  = 'dispatch' if action in ('delivery', 'party refill') else 'collection'
            row_dict = group[customer][act_key]

            if is_gas_bank(uid):
                group[customer]['has_gas_bank'] = True
                gb_map_key = 'dispatch_gb' if act_key == 'dispatch' else 'collection_gb'
                group[customer][gb_map_key][col_key] = True

            if col_key == 'DURA':
                row_dict['DURA']['count'] += 1
                gas_symbol = gas_type or 'Gen'
                row_dict['DURA']['gases'][gas_symbol] = row_dict['DURA']['gases'].get(gas_symbol, 0) + 1
            else:
                row_dict[col_key] = row_dict.get(col_key, 0) + 1

        # ── 5. Format helpers ────────────────────────────────────────────────
        def format_dura(dura_dict):
            if dura_dict['count'] == 0:
                return ''
            parts = [f"{cnt} {gas}" for gas, cnt in sorted(dura_dict['gases'].items())]
            return ' / '.join(parts) if parts else str(dura_dict['count'])

        def convert_to_list(group_dict):
            out = []
            for cust, data in sorted(group_dict.items()):
                def fmt_row(r):
                    return {k: (format_dura(v) if k == 'DURA' else v) for k, v in r.items()}
                def raw_row(r):
                    return {k: (v['count'] if k == 'DURA' else v) for k, v in r.items()}
                out.append({
                    'customer':        cust,
                    'dispatch':        fmt_row(data['dispatch']),
                    'collection':      fmt_row(data['collection']),
                    'raw_dispatch':    raw_row(data['dispatch']),
                    'raw_collection':  raw_row(data['collection']),
                    'has_gas_bank':    data.get('has_gas_bank', False),
                    'dispatch_gb':     data.get('dispatch_gb', {}),
                    'collection_gb':   data.get('collection_gb', {}),
                })
            return out

        company_rows = convert_to_list(company_customers)
        party_rows   = convert_to_list(party_customers)

        # ── 6. Calculate totals ──────────────────────────────────────────────
        def calc_totals(rows_list):
            tot = make_empty_totals()
            for r in rows_list:
                for k in r['raw_dispatch']:
                    tot['dispatch'][k]   = tot['dispatch'].get(k, 0)   + r['raw_dispatch'].get(k, 0)
                    tot['collection'][k] = tot['collection'].get(k, 0) + r['raw_collection'].get(k, 0)
            tot['dispatch_total']   = sum(v if not isinstance(v, dict) else v['count'] for v in tot['dispatch'].values())
            tot['collection_total'] = sum(v if not isinstance(v, dict) else v['count'] for v in tot['collection'].values())
            return tot

        company_totals = calc_totals(company_rows)
        party_totals   = calc_totals(party_rows)

        grand_totals = {
            'dispatch':         {k: company_totals['dispatch'].get(k, 0) + party_totals['dispatch'].get(k, 0) for k in all_col_keys},
            'collection':       {k: company_totals['collection'].get(k, 0) + party_totals['collection'].get(k, 0) for k in all_col_keys},
            'dispatch_total':   company_totals['dispatch_total']   + party_totals['dispatch_total'],
            'collection_total': company_totals['collection_total'] + party_totals['collection_total'],
        }

        # Only show UNKNOWN in gas_cols if there are actually unknown entries counted
        has_unknown = (
            grand_totals['dispatch'].get('UNKNOWN', 0) > 0 or 
            grand_totals['collection'].get('UNKNOWN', 0) > 0
        )
        if not has_unknown:
            gas_cols = [c for c in gas_cols if c['key'] != 'UNKNOWN']

        return {
            'company_rows':   company_rows,
            'party_rows':     party_rows,
            'company_totals': company_totals,
            'party_totals':   party_totals,
            'grand_totals':   grand_totals,
            'gas_cols':       gas_cols,   # ← passed to template for dynamic columns
        }

    except Exception as e:
        print("Error calculating daily dispatch report:", e)
        return empty_report



# ================================================================
#  CYLINDER REGISTRY ROUTES
# ================================================================


@app.route('/admin/cylinders')
@admin_required
def admin_cylinders():
    cylinders = merge_cylinder_data()
    
    # Global counts for KPI cards (before filtering)
    total = len(cylinders)
    active = sum(1 for c in cylinders if c.get('status') in ('Active', 'Empty', 'Filled', 'Delivered'))
    overdue = sum(1 for c in cylinders if c.get('hydro_badge') == 'Overdue')
    due_soon = sum(1 for c in cylinders if c.get('hydro_badge') == 'Due Soon')

    products = get_products_config()
    prod_gases = [p['gas_type'] for p in products if p.get('gas_type')]
    cyl_gases  = [c['gas_type'] for c in cylinders if c.get('gas_type')]
    gas_types  = sorted(list(set(prod_gases + cyl_gases)))
    statuses  = ['Empty', 'Filled', 'Delivered']

    # Read server-side filters
    search_q = request.args.get('search', '').strip().lower()
    filter_gas = request.args.get('gas_type', '').strip().lower()
    filter_status = request.args.get('status', '').strip().lower()
    filter_hydro = request.args.get('hydro', '').strip().lower()
    current_tab = request.args.get('tab', 'all').strip().lower()

    # Apply filters in Python
    filtered = []
    for c in cylinders:
        match = True
        
        # Tab filter (Dura / Gas Bank)
        if current_tab == 'dura' and c.get('cylinder_type') != 'Dura':
            match = False
        elif current_tab == 'gas_bank' and not is_gas_bank(c.get('uid', '')):
            match = False

        # Search match (UID, Current Customer, Last Known Customer)
        if match and search_q:
            uid_match = search_q in str(c.get('uid', '')).lower()
            cust_match = search_q in str(c.get('customer', '')).lower()
            last_cust_match = search_q in str(c.get('last_known_customer', '')).lower()
            if not (uid_match or cust_match or last_cust_match):
                match = False
                
        # Gas Type match
        if match and filter_gas and filter_gas != str(c.get('gas_type', '')).lower():
            match = False
            
        # Status match
        if match and filter_status and filter_status != str(c.get('status', '')).lower():
            match = False
            
        # Hydro match
        if match and filter_hydro:
            if filter_hydro == 'overdue' and c.get('hydro_badge') != 'Overdue':
                match = False
            elif filter_hydro == 'due soon' and c.get('hydro_badge') != 'Due Soon':
                match = False
                
        if match:
            filtered.append(c)

    # Server-Side Pagination
    page = request.args.get('page', 1, type=int)
    per_page = 100
    total_filtered = len(filtered)
    total_pages = max(1, math.ceil(total_filtered / per_page))
    
    # Bound the page
    if page < 1: page = 1
    if page > total_pages: page = total_pages

    start_idx = (page - 1) * per_page
    end_idx = start_idx + per_page
    paginated_cylinders = filtered[start_idx:end_idx]

    return render_template('cylinders.html',
        user       = session['user'],
        cylinders  = paginated_cylinders,
        gas_types  = gas_types,
        statuses   = statuses,
        total      = total,
        active     = active,
        overdue    = overdue,
        due_soon   = due_soon,
        # Pagination Context
        current_page = page,
        total_pages  = total_pages,
        total_filtered = total_filtered,
        search_q = search_q,
        filter_gas = filter_gas,
        filter_status = filter_status,
        filter_hydro = filter_hydro,
        current_tab = current_tab
    )

@app.route('/admin/cylinders/sync_sheets', methods=['POST'])
@admin_required
def admin_cylinders_sync_sheets():
    def run_sync():
        try:
            from app import doc, CYLINDER_SHEET_NAME, CYLINDER_MAINT_NAME, USERS_SHEET_NAME
            if not doc:
                return
            cylinders = Cylinder.query.all()
            maints = {m.cylinder_uid: m for m in CylinderMaintenance.query.all()}
            
            cyl_rows = []
            maint_rows = []
            
            for c in cylinders:
                cyl_rows.append([
                    c.uid, c.gas_type, c.cylinder_type, c.owner, c.status, c.location, c.last_activity_date
                ])
                m = maints.get(c.uid)
                if m:
                    maint_rows.append([
                        c.uid, m.water_capacity, m.fill_pressure, m.gas_capacity, m.unit, m.is_mixture, '', 
                        m.manufacture_date, m.last_hydro_date, m.next_hydro_due, m.hydro_test_status, m.cert_no, m.is_uhp
                    ])

            try:
                cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                cyl_ws.resize(1)
                if cyl_rows:
                    cyl_ws.append_rows(cyl_rows)
            except Exception as e:
                print("Error with Cylinders sheet:", e)
                
            try:
                maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                maint_ws.resize(1)
                if maint_rows:
                    maint_ws.append_rows(maint_rows)
            except Exception as e:
                print("Error with Maintenance sheet:", e)

            try:
                users_ws = doc.worksheet(USERS_SHEET_NAME)
                users_ws.resize(1)
                users = User.query.all()
                user_rows = []
                for u in users:
                    user_rows.append([
                        u.username, u.password, u.role, u.name or u.username
                    ])
                if user_rows:
                    users_ws.append_rows(user_rows)
            except Exception as e:
                print("Error with Users sheet sync:", e)
                
        except Exception as e:
            print("[sheets] Error forcing sync:", e)

    async_sheets_write(run_sync)
    flash("Background sync to Google Sheets started! Please wait 15-30 seconds for it to fully populate.", "info")
    return redirect('/admin/cylinders')

@app.route('/admin/cylinders/bulk_delete', methods=['POST'])
@admin_required
def admin_cylinders_bulk_delete():
    data = request.get_json()
    if not data or 'uids' not in data:
        return "Invalid request format", 400
        
    uids_to_delete = [str(u).strip() for u in data['uids'] if str(u).strip()]
    if not uids_to_delete:
        return "No cylinders selected", 400
        
    global cyl_ws, cyl_maint_ws, doc
    
    try:
        # Delete from PostgreSQL
        if os.environ.get('DATABASE_URL'):
            try:
                CylinderMaintenance.query.filter(CylinderMaintenance.cylinder_uid.in_(uids_to_delete)).delete(synchronize_session=False)
                Cylinder.query.filter(Cylinder.uid.in_(uids_to_delete)).delete(synchronize_session=False)
                db.session.commit()
                clear_cache()
                print(f"[db] Bulk deleted {len(uids_to_delete)} cylinders from PostgreSQL.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error in bulk delete:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return f"Database error: {str(dbe)}", 500

        # Delete from Google Sheets (Background Sync)
        def background_bulk_delete_sheets():
            try:
                global cyl_ws, cyl_maint_ws, doc
                if cyl_ws is None and doc:
                    try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                    except Exception: pass
                if cyl_maint_ws is None and doc:
                    try: cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                    except Exception: pass

                uids_lower = set([u.lower() for u in uids_to_delete])

                def bulk_delete_sheet(ws):
                    if not ws: return
                    rows = ws.get_all_values()
                    rows_to_del = []
                    for idx, r in enumerate(rows):
                        if idx == 0: continue
                        if len(r) > 0 and r[0].strip().lower() in uids_lower:
                            rows_to_del.append(idx + 1)
                    
                    if not rows_to_del: return
                    
                    rows_to_del.sort()
                    ranges = []
                    start = rows_to_del[0]
                    end = rows_to_del[0]
                    for r_idx in rows_to_del[1:]:
                        if r_idx == end + 1:
                            end = r_idx
                        else:
                            ranges.append((start, end))
                            start = r_idx
                            end = r_idx
                    ranges.append((start, end))
                    
                    # Sort ranges descending so deleting doesn't shift later ranges
                    ranges.sort(key=lambda x: x[0], reverse=True)
                    
                    requests = []
                    for r_start, r_end in ranges:
                        requests.append({
                            "deleteDimension": {
                                "range": {
                                    "sheetId": ws.id,
                                    "dimension": "ROWS",
                                    "startIndex": r_start - 1,
                                    "endIndex": r_end
                                }
                            }
                        })
                    try:
                        ws.spreadsheet.batch_update({"requests": requests})
                    except Exception as e:
                        print(f"[sheets] batch_update error on {ws.title}: {e}")

                bulk_delete_sheet(cyl_ws)
                bulk_delete_sheet(cyl_maint_ws)

            except Exception as se:
                print("[sheets] Error mirroring bulk delete to Sheets:", se)

        async_sheets_write(background_bulk_delete_sheets)

        flash(f"Successfully deleted {len(uids_to_delete)} cylinders.", "success")
        return "OK", 200
        
    except Exception as e:
        return 'Failed, please try again.', 500

@app.route('/admin/cylinders/upload', methods=['POST'])
@admin_required
def admin_cylinders_upload():
    import pandas as pd
    import traceback
    from datetime import date
    from flask import flash
    global cyl_ws, cyl_maint_ws, doc
    
    if 'file' not in request.files:
        flash("No file provided.", "danger")
        return redirect('/admin/cylinders')
        
    file = request.files['file']
    if file.filename == '':
        flash("No file selected.", "danger")
        return redirect('/admin/cylinders')
        
    try:
        if file.filename.endswith('.csv'):
            df = pd.read_csv(file)
        elif file.filename.endswith(('.xls', '.xlsx')):
            df = pd.read_excel(file)
        else:
            flash("Invalid file format. Please upload a CSV or Excel file.", "danger")
            return redirect('/admin/cylinders')
            
        df.columns = df.columns.str.strip()
        
        uid_aliases = ['Cylinder ID', 'UID', 'CylinderID', 'ID']
        uid_col = next((c for c in df.columns if c in uid_aliases), None)
        
        if not uid_col:
            flash("The file must contain a 'Cylinder ID' column.", "danger")
            return redirect('/admin/cylinders')
            
        added = 0
        skipped = 0
        
        existing_uids = set(c[0] for c in Cylinder.query.with_entities(Cylinder.uid).all())
        
        cyl_rows_to_append = []
        cyl_maint_rows_to_append = []
        today_str = date.today().strftime('%d-%m-%Y')
        
        def get_col(row, *col_names, default=''):
            for c in col_names:
                if c in df.columns:
                    val = row.get(c)
                    if pd.notna(val) and str(val).strip() != '':
                        return str(val).strip()
            return default

        for _, row in df.iterrows():
            uid = str(row.get(uid_col, '')).strip()
            
            if not uid or uid.lower() == 'nan':
                continue
                
            if uid in existing_uids:
                skipped += 1
                continue
                
            raw_gas = get_col(row, 'Gas Type', default='')
            gas_map = {
                'ARGON': 'ARG', 'OXYGEN': 'OXY', 'NITROGEN': 'N2', 
                'CARBON DIOXIDE': 'CO2', 'HELIUM': 'Helium', 'ACETYLENE': 'DA'
            }
            gas_type = gas_map.get(raw_gas.upper(), raw_gas)
            
            water_cap = get_col(row, 'Water Capacity', default='')
            raw_cyl_type = get_col(row, 'Cylinder Type', default='')

            cyl_type = raw_cyl_type if raw_cyl_type else ('Standard' if '46.7' in water_cap else 'Standard')
            if 'DURA' in uid.upper() and cyl_type.upper() != 'DURA':
                cyl_type = 'Dura'
                
            owner = get_col(row, 'Owner', default='Depot')
            fill_pressure = get_col(row, 'Fill Pressure', 'Fill Pressure (bar)', default='')
            gas_capacity = get_col(row, 'Gas Capacity', default='')
            unit = get_col(row, 'Unit', default='')
            is_mixture = get_col(row, 'Is Mixture?', 'Is Mixture', default='No')
            manufacture_date = get_col(row, 'Manufacture Date', default='')
            last_hydro = get_col(row, 'Last Hydro Test Date', 'Last Hydro Date', default='')
            next_hydro = get_col(row, 'Next Hydro Test Due', 'Next Hydro Due', default='')
            hydro_status = get_col(row, 'Hydro Test Status', default='')
            is_uhp = get_col(row, 'Is UHP?', 'Is UHP (Ultra High Purity)?', 'Is UHP', default='No')
            cert_no = get_col(row, 'Test Certificate No.', 'Test Certificate No', 'Cert No', default='')
            
            status_val = get_col(row, 'Status', default='Active')
            location_val = get_col(row, 'Location', default='Depot')
            
            db.session.add(Cylinder(uid=uid, gas_type=gas_type, cylinder_type=cyl_type, owner=owner, status=status_val, location=location_val, last_activity_date=today_str))
            db.session.add(CylinderMaintenance(cylinder_uid=uid, water_capacity=water_cap or raw_cyl_type, fill_pressure=fill_pressure, gas_capacity=gas_capacity, unit=unit, is_mixture=is_mixture, manufacture_date=manufacture_date, last_hydro_date=last_hydro, next_hydro_due=next_hydro, hydro_test_status=hydro_status, cert_no=cert_no, is_uhp=is_uhp))
            
            cyl_rows_to_append.append([uid, gas_type, cyl_type, owner, status_val, location_val, today_str])
            cyl_maint_rows_to_append.append([uid, water_cap or raw_cyl_type, fill_pressure, gas_capacity, unit, is_mixture, '', manufacture_date, last_hydro, next_hydro, hydro_status, cert_no, is_uhp])
            
            existing_uids.add(uid)
            added += 1
            
        db.session.commit()
            
        clear_cache()
        
        if added > 0:
            def background_upload_sheets():
                try:
                    global cyl_ws, cyl_maint_ws, doc
                    if cyl_ws is None and doc:
                        try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                        except Exception: pass
                    if cyl_maint_ws is None and doc:
                        try: cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                        except Exception: pass
                        
                    if cyl_ws: cyl_ws.append_rows(cyl_rows_to_append)
                    if cyl_maint_ws: cyl_maint_ws.append_rows(cyl_maint_rows_to_append)
                except Exception as se:
                    print("[sheets] Error mirroring bulk upload to Sheets:")
                    traceback.print_exc()

            async_sheets_write(background_upload_sheets)
            flash(f"Successfully added {added} new cylinders to Database and syncing to Sheets! Skipped {skipped} duplicates.", "success")
        else:
            flash(f"No new cylinders added. Skipped {skipped} duplicates.", "info")
            
    except Exception as e:
        db.session.rollback()
        print(f"[bulk_upload] FATAL ERROR: {e}")
        traceback.print_exc()
        flash("Error processing file: Failed, please try again.", "danger")
        
    return redirect('/admin/cylinders')

@app.route('/admin/cylinders/add', methods=['GET', 'POST'])
@admin_required
def admin_cylinders_add():
    global cyl_ws, cyl_maint_ws
    products = get_products_config()
    gas_types = sorted(list(set(p['gas_type'] for p in products if p.get('gas_type'))))
    cylinder_types = sorted(list(set(p['cylinder_type'] for p in products if p.get('cylinder_type'))))

    if request.method == 'POST':
        data = request.form
        uid = data.get('uid', '').strip()
        if uid and is_gas_bank(uid):
            uid = normalize_gas_bank_uid(uid)
        if not uid:
            return render_template('cylinders_form.html',
                user=session['user'], mode='add',
                error='Cylinder UID is required.', form=data,
                gas_types=gas_types, cylinder_types=cylinder_types)
        # Check duplicate
        existing = get_all_cylinders()
        if any(c['uid'].upper() == uid.upper() for c in existing):
            return render_template('cylinders_form.html',
                user=session['user'], mode='add',
                error=f'Cylinder UID "{uid}" already exists.', form=data,
                gas_types=gas_types, cylinder_types=cylinder_types)
        try:
            db_written = False
            # Write to database (PostgreSQL) first
            if os.environ.get('DATABASE_URL'):
                try:
                    c_db = Cylinder(
                        uid=uid,
                        gas_type=data.get('gas_type', '').strip(),
                        cylinder_type=data.get('cylinder_type', '').strip(),
                        owner=data.get('owner', 'Depot').strip(),
                        status=data.get('status', 'Active').strip(),
                        location=data.get('location', 'Depot').strip(),
                        last_activity_date=date.today().strftime('%d-%m-%Y')
                    )
                    db.session.add(c_db)
                    
                    m_db = CylinderMaintenance(
                        cylinder_uid=uid,
                        water_capacity=data.get('water_capacity', '').strip(),
                        fill_pressure=data.get('fill_pressure', '').strip(),
                        gas_capacity=data.get('gas_capacity', '').strip(),
                        unit=data.get('unit', '').strip(),
                        is_mixture=data.get('is_mixture', 'No').strip(),
                        mix_ratio=data.get('mix_ratio', '').strip(),
                        manufacture_date=data.get('manufacture_date', '').strip(),
                        last_hydro_date=data.get('last_hydro_date', '').strip(),
                        next_hydro_due=data.get('next_hydro_due', '').strip(),
                        hydro_test_status=data.get('hydro_test_status', '').strip(),
                        cert_no=data.get('cert_no', '').strip(),
                        is_uhp='Yes' if data.get('is_uhp') == 'Yes' else 'No'
                    )
                    db.session.add(m_db)
                    db.session.commit()
                    clear_cache()
                    db_written = True
                    print(f"[db] Added cylinder {uid} to PostgreSQL database.")
                except Exception as dbe:
                    db.session.rollback()
                    print("[db] Error adding cylinder to DB:", dbe)
                    from sqlalchemy.exc import OperationalError, InterfaceError
                    is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                    if not is_connection_error:
                        return render_template('cylinders_form.html',
                            user=session['user'], mode='add',
                            error=f"Database validation error: {str(dbe)}", form=data,
                            gas_types=gas_types, cylinder_types=cylinder_types)

            # Add to Google Sheets (Background Sync)
            def background_add_cylinder_sheets():
                try:
                    global cyl_ws, cyl_maint_ws, doc
                    if cyl_ws is None and doc:
                        try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                        except Exception: pass
                    if cyl_maint_ws is None and doc:
                        try: cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                        except Exception: pass

                    if cyl_ws:
                        cyl_ws.append_row([
                            uid,
                            data.get('gas_type', '').strip(),
                            data.get('cylinder_type', '').strip(),
                            data.get('owner', 'Depot').strip(),
                            data.get('status', 'Active').strip(),
                            data.get('location', 'Depot').strip(),
                            date.today().strftime('%d-%m-%Y'),
                        ])
                    if cyl_maint_ws:
                        cyl_maint_ws.append_row([
                            uid,
                            data.get('water_capacity', '').strip(),
                            data.get('fill_pressure', '').strip(),
                            data.get('gas_capacity', '').strip(),
                            data.get('unit', '').strip(),
                            data.get('is_mixture', 'No').strip(),
                            data.get('mix_ratio', '').strip(),
                            data.get('manufacture_date', '').strip(),
                            data.get('last_hydro_date', '').strip(),
                            data.get('next_hydro_due', '').strip(),
                            data.get('hydro_test_status', '').strip(),
                            data.get('cert_no', '').strip(),
                            'Yes' if data.get('is_uhp') == 'Yes' else 'No',
                        ])
                except Exception as se:
                    print("[sheets] Error mirroring cylinder write to Sheets:", se)
                    if not db_written:
                        raise se

            async_sheets_write(background_add_cylinder_sheets)

            flash(f"Cylinder '{uid}' added successfully!", "success")
            return redirect('/admin/cylinders')
        except Exception as e:
            flash("Error adding cylinder: Failed, please try again.", "danger")
            return render_template('cylinders_form.html',
                user=session['user'], mode='add',
                error='Failed, please try again.', form=data,
                gas_types=gas_types, cylinder_types=cylinder_types)
    return render_template('cylinders_form.html',
        user=session['user'], mode='add', error=None, form={},
        gas_types=gas_types, cylinder_types=cylinder_types)

@app.route('/admin/cylinders/<uid>/delete', methods=['POST'])
@admin_required
def admin_cylinders_delete(uid):
    global cyl_ws, cyl_maint_ws, doc
    try:
        # Delete from PostgreSQL
        if os.environ.get('DATABASE_URL'):
            try:
                c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                if c_db:
                    db.session.delete(c_db)
                m_db = CylinderMaintenance.query.filter(CylinderMaintenance.cylinder_uid.ilike(uid)).first()
                if m_db:
                    db.session.delete(m_db)
                db.session.commit()
                clear_cache()
                print(f"[db] Deleted cylinder {uid} from PostgreSQL.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error deleting cylinder from DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    flash(f"Database error deleting cylinder: {str(dbe)}", "danger")
                    return redirect('/admin/cylinders')

        # Delete from Google Sheets (Background Sync)
        def background_delete_cylinder_sheets():
            try:
                global cyl_ws, cyl_maint_ws, doc
                if cyl_ws is None and doc:
                    try: cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                    except Exception: pass
                if cyl_maint_ws is None and doc:
                    try: cyl_maint_ws = doc.worksheet(CYLINDER_MAINT_NAME)
                    except Exception: pass

                if cyl_ws:
                    rows = cyl_ws.get_all_values()
                    for idx, r in enumerate(rows):
                        if idx == 0: continue
                        if len(r) > 0 and r[0].strip().lower() == uid.lower():
                            cyl_ws.delete_rows(idx + 1)
                            break
                if cyl_maint_ws:
                    mrows = cyl_maint_ws.get_all_values()
                    for idx, r in enumerate(mrows):
                        if idx == 0: continue
                        if len(r) > 0 and r[0].strip().lower() == uid.lower():
                            cyl_maint_ws.delete_rows(idx + 1)
                            break
            except Exception as se:
                print("[sheets] Error mirroring cylinder deletion to Sheets:", se)

        async_sheets_write(background_delete_cylinder_sheets)

        flash(f"Cylinder {uid} deleted successfully.", "success")
    except Exception as e:
        flash("Error deleting cylinder: Failed, please try again.", "danger")
        
    return redirect('/admin/cylinders')

@app.route('/admin/cylinders/<uid>/edit', methods=['GET', 'POST'])
@admin_required
def admin_cylinders_edit(uid):
    cylinders   = get_all_cylinders()
    maintenance = get_all_maintenance()
    cyl  = next((c for c in cylinders if c['uid'].upper() == uid.upper()), None)
    maint = maintenance.get(uid, maintenance.get(uid.upper(), {}))
    if not cyl:
        return redirect('/admin/cylinders')

    products = get_products_config()
    gas_types = sorted(list(set(p['gas_type'] for p in products if p.get('gas_type'))))
    cylinder_types = sorted(list(set(p['cylinder_type'] for p in products if p.get('cylinder_type'))))

    if request.method == 'POST':
        data = request.form
        try:
            db_written = False
            # Update database first
            if os.environ.get('DATABASE_URL'):
                try:
                    c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                    if c_db:
                        c_db.gas_type = data.get('gas_type', '').strip()
                        c_db.cylinder_type = data.get('cylinder_type', '').strip()
                        c_db.owner = data.get('owner', '').strip()
                        c_db.status = data.get('status', 'Active').strip()
                        c_db.location = data.get('location', '').strip()
                    
                    m_db = CylinderMaintenance.query.filter(CylinderMaintenance.cylinder_uid.ilike(uid)).first()
                    if not m_db:
                        m_db = CylinderMaintenance(cylinder_uid=uid)
                        db.session.add(m_db)
                    
                    m_db.water_capacity = data.get('water_capacity', '').strip()
                    m_db.fill_pressure = data.get('fill_pressure', '').strip()
                    m_db.gas_capacity = data.get('gas_capacity', '').strip()
                    m_db.unit = data.get('unit', '').strip()
                    m_db.is_mixture = data.get('is_mixture', 'No').strip()
                    m_db.mix_ratio = data.get('mix_ratio', '').strip()
                    m_db.manufacture_date = data.get('manufacture_date', '').strip()
                    m_db.last_hydro_date = data.get('last_hydro_date', '').strip()
                    m_db.next_hydro_due = data.get('next_hydro_due', '').strip()
                    m_db.hydro_test_status = data.get('hydro_test_status', '').strip()
                    m_db.cert_no = data.get('cert_no', '').strip()
                    m_db.is_uhp = 'Yes' if data.get('is_uhp') == 'Yes' else 'No'
                    
                    db.session.commit()
                    
                    clear_cache()
                    db_written = True
                    print(f"[db] Updated cylinder {uid} in PostgreSQL database.")
                except Exception as dbe:
                    db.session.rollback()
                    print("[db] Error updating cylinder in DB:", dbe)
                    from sqlalchemy.exc import OperationalError, InterfaceError
                    is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                    if not is_connection_error:
                        merged = {**cyl, **maint}
                        return render_template('cylinders_form.html',
                            user=session['user'], mode='edit',
                            error=f"Database validation error: {str(dbe)}", form=merged, uid=uid,
                            gas_types=gas_types, cylinder_types=cylinder_types)

            # Mirror edit to Sheets (Background Sync)
            def background_edit_cylinder_sheets():
                try:
                    cyl_row, maint_row = find_cylinder_rows(uid)
                    if cyl_row and cyl_ws:
                        cyl_ws.update(f'A{cyl_row}:G{cyl_row}', [[
                            uid,
                            data.get('gas_type', '').strip(),
                            data.get('cylinder_type', '').strip(),
                            data.get('owner', '').strip(),
                            data.get('status', 'Active').strip(),
                            data.get('location', '').strip(),
                            cyl.get('last_activity', ''),
                        ]])
                    if maint_row and cyl_maint_ws:
                        cyl_maint_ws.update(f'A{maint_row}:M{maint_row}', [[
                            uid,
                            data.get('water_capacity', '').strip(),
                            data.get('fill_pressure', '').strip(),
                            data.get('gas_capacity', '').strip(),
                            data.get('unit', '').strip(),
                            data.get('is_mixture', 'No').strip(),
                            data.get('mix_ratio', '').strip(),
                            data.get('manufacture_date', '').strip(),
                            data.get('last_hydro_date', '').strip(),
                            data.get('next_hydro_due', '').strip(),
                            data.get('hydro_test_status', '').strip(),
                            data.get('cert_no', '').strip(),
                            'Yes' if data.get('is_uhp') == 'Yes' else 'No',
                        ]])
                except Exception as se:
                    print("[sheets] Error mirroring cylinder edit to Sheets:", se)
                    if not db_written:
                        raise se
                        
            async_sheets_write(background_edit_cylinder_sheets)
            
            flash("Cylinder updated successfully!", "success")
            return redirect('/admin/cylinders')
        except Exception as e:
            flash("Error updating cylinder: Failed, please try again.", "danger")
            merged = {**cyl, **maint}
            return render_template('cylinders_form.html',
                user=session['user'], mode='edit',
                error='Failed, please try again.', form=merged, uid=uid,
                gas_types=gas_types, cylinder_types=cylinder_types)

    merged = {**cyl, **maint}
    return render_template('cylinders_form.html',
        user=session['user'], mode='edit', error=None, form=merged, uid=uid,
        gas_types=gas_types, cylinder_types=cylinder_types)

@app.route('/admin/cylinders/<uid>')
@admin_required
def admin_cylinder_detail(uid):
    cylinders   = get_all_cylinders()
    maintenance = get_all_maintenance()
    cyl   = next((c for c in cylinders if c['uid'].upper() == uid.upper()), None)
    if not cyl:
        return redirect('/admin/cylinders')
    maint = maintenance.get(uid, maintenance.get(uid.upper(), {}))
    hydro_badge = compute_hydro_badge(maint.get('next_hydro_due', ''))
    history = get_cylinder_history(uid)
    return render_template('cylinder_detail.html',
        user        = session['user'],
        cyl         = cyl,
        maint       = maint,
        hydro_badge = hydro_badge,
        history     = history,
    )


@app.route('/admin/cylinders/mark_collected', methods=['POST'])
@admin_required
def admin_mark_collected():
    uid = request.form.get('uid', '').strip()
    customer = request.form.get('customer', '').strip()
    redirect_url = request.form.get('redirect_url', '/admin/dashboard').strip()
    
    if not uid:
        return redirect(redirect_url)
        
    driver_type = request.form.get('driver_type', 'select')
    if driver_type == 'custom':
        driver = request.form.get('driver_custom', '').strip()
        if not driver:
            driver = "Admin (Manual)"
    else:
        driver = request.form.get('driver_select', '').strip()
        if not driver:
            driver = "Admin (Manual)"
            
    now = datetime.now()
    # Resolve current gas type of the cylinder at scan time
    current_gas = ''
    try:
        if os.environ.get('DATABASE_URL'):
            c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
            if c_db:
                current_gas = c_db.gas_type or ''
        if not current_gas:
            sheet_cyls = get_all_cylinders()
            match = next((c for c in sheet_cyls if c['uid'].strip().upper() == uid.upper()), None)
            if match:
                current_gas = match.get('gas_type', '')
    except Exception as ge:
        print("[scan] Error looking up gas type for collection scan:", ge)

    # Columns: Date, Time, Driver, Action, UID, Customer, Gas Type (Column G)
    row_to_append = [
        now.strftime('%d-%m-%Y'),
        now.strftime('%H:%M:%S'),
        driver,
        'Collection',
        uid,
        customer,
        current_gas
    ]
    db_written = False
    try:
        if os.environ.get('DATABASE_URL'):
            try:
                with db.session.no_autoflush:
                    scan = Scan(
                        scan_date=now.strftime('%d-%m-%Y'),
                        scan_time=now.strftime('%H:%M:%S'),
                        driver=driver,
                        action='Collection',
                        cylinder_uid=uid,
                        customer=customer,
                        gas_type=current_gas
                    )
                    db.session.add(scan)
                    
                    c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                    if c_db:
                        c_db.status = 'Empty'
                        c_db.location = 'Depot'
                        c_db.last_activity_date = now.strftime('%d-%m-%Y')
                        
                    # Save CustomerMap batch record
                    cmap = CustomerMap(
                        scan_date=now.strftime('%d-%m-%Y'),
                        scan_time=now.strftime('%H:%M:%S'),
                        driver=driver,
                        action='Collection',
                        count=1,
                        uids=uid,
                        customer=customer,
                        send_receipt=False,
                        receipt_status=''
                    )
                    db.session.add(cmap)
                    
                db.session.commit()
                    
                clear_cache()
                db_written = True
                print(f"[db] Logged manual collection scan and updated cylinder {uid} status in DB.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error logging manual collection scan in DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return f"Database error logging manual collection: {str(dbe)}", 500

        # Mirror to Google Sheets
        try:
            global sheet, map_ws
            if sheet:
                sheets_write_with_retry(sheet.append_rows, [row_to_append])
                
            if map_ws:
                map_row = [
                    now.strftime('%d-%m-%Y'),
                    now.strftime('%H:%M:%S'),
                    driver,
                    'Collection',
                    1,
                    uid,
                    customer,
                    'FALSE',
                    ''
                ]
                sheets_write_with_retry(map_ws.append_rows, [map_row])
                
            # Update Cylinders registry sheet
            global cyl_ws
            if cyl_ws is None and doc:
                try:
                    cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                except Exception:
                    cyl_ws = None
            if cyl_ws:
                cyl_rows = cyl_ws.get_all_values()
                row_num = None
                for idx, r in enumerate(cyl_rows):
                    if idx == 0:
                        continue
                    if r and r[0].strip().upper() == uid.upper():
                        row_num = idx + 1
                        break
                if row_num:
                    today_str = now.strftime('%d-%m-%Y')
                    cyl_ws.update(f'E{row_num}:G{row_num}', [['Empty', 'Depot', today_str]])
        except Exception as se:
            print("[sheets] Error mirroring manual collection to Sheets:", se)
            if not db_written:
                raise se
    except Exception as e:
        print("Manual collection log write / registry update error:", e)
        return 'Failed, please try again.', 500
        
    clear_cache()
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': True, 'uid': uid, 'customer': customer, 'driver': driver})
    return redirect(redirect_url)


@app.route('/admin/customers/bulk_collect', methods=['POST'])
@admin_required
def admin_bulk_collect():
    customer = request.form.get('customer', '').strip()
    uids_raw = request.form.get('uids', '').strip()
    redirect_url = request.form.get('redirect_url', '/admin/dashboard').strip()
    
    if not uids_raw or not customer:
        return redirect(redirect_url)
        
    uids = [u.strip().upper() for u in uids_raw.split(',') if u.strip()]
    if not uids:
        return redirect(redirect_url)
        
    driver_type = request.form.get('driver_type', 'select')
    if driver_type == 'custom':
        driver = request.form.get('driver_custom', '').strip()
        if not driver:
            driver = "Admin (Manual)"
    else:
        driver = request.form.get('driver_select', '').strip()
        if not driver:
            driver = "Admin (Manual)"
            
    now = datetime.now()
    today_str = now.strftime('%d-%m-%Y')
    time_str = now.strftime('%H:%M:%S')
    
    # 1. Resolve gas types for the cylinders
    cyl_gas_map = {}
    try:
        if os.environ.get('DATABASE_URL'):
            cyls = Cylinder.query.filter(Cylinder.uid.in_(uids)).all()
            for c in cyls:
                cyl_gas_map[c.uid.strip().upper()] = c.gas_type or ''
        # Fallback to Sheets mapping for missing ones
        missing_uids = [u for u in uids if u not in cyl_gas_map]
        if missing_uids:
            sheet_cyls = get_all_cylinders()
            for c in sheet_cyls:
                uid_up = c['uid'].strip().upper()
                if uid_up in missing_uids:
                    cyl_gas_map[uid_up] = c.get('gas_type', '')
    except Exception as ge:
        print("[scan] Error looking up gas types for bulk collection scans:", ge)

    # 2. Create Scan rows to append
    rows_to_append = []
    for uid in uids:
        gas = cyl_gas_map.get(uid.strip().upper(), '')
        rows_to_append.append([
            today_str,
            time_str,
            driver,
            'Collection',
            uid,
            customer,
            gas
        ])
        
    # 3. CustomerMap batch row to append
    # Columns in Sheet 2: Date, Time, Driver, Action, Count, UIDs, Customer, Send Receipt?, Status
    map_row = [
        today_str,
        time_str,
        driver,
        'Collection',
        len(uids),
        ', '.join(uids),
        customer,
        'FALSE',
        ''
    ]
    
    db_written = False
    try:
        if os.environ.get('DATABASE_URL'):
            try:
                with db.session.no_autoflush:
                    # Save individual scans
                    for uid in uids:
                        gas = cyl_gas_map.get(uid.strip().upper(), '')
                        scan = Scan(
                            scan_date=today_str,
                            scan_time=time_str,
                            driver=driver,
                            action='Collection',
                            cylinder_uid=uid,
                            customer=customer,
                            gas_type=gas
                        )
                        db.session.add(scan)
                        
                        # Update Cylinder registry
                        c_db = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                        if c_db:
                            c_db.status = 'Empty'
                            c_db.location = 'Depot'
                            c_db.last_activity_date = today_str
                            
                    # Save CustomerMap batch record
                    cmap = CustomerMap(
                        scan_date=today_str,
                        scan_time=time_str,
                        driver=driver,
                        action='Collection',
                        count=len(uids),
                        uids=', '.join(uids),
                        customer=customer,
                        send_receipt=False,
                        receipt_status=''
                    )
                    db.session.add(cmap)
                    
                db.session.commit()
                    
                clear_cache()
                db_written = True
                print(f"[db] Logged bulk collection scans ({len(uids)}) and updated cylinder status in DB.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error logging bulk collection in DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return f"Database error logging bulk collection: {str(dbe)}", 500
                    
        # Mirror to Google Sheets
        try:
            global sheet, map_ws, cyl_ws
            if sheet and rows_to_append:
                sheets_write_with_retry(sheet.append_rows, rows_to_append)
            if map_ws:
                sheets_write_with_retry(map_ws.append_rows, [map_row])
                
            # Update Cylinders registry sheet
            if cyl_ws is None and doc:
                try:
                    cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                except Exception:
                    cyl_ws = None
            if cyl_ws:
                cyl_rows = cyl_ws.get_all_values()
                uid_row_map = {r[0].strip().upper(): idx + 1 for idx, r in enumerate(cyl_rows) if r and r[0].strip()}
                
                # Perform cell updates
                for uid in uids:
                    row_num = uid_row_map.get(uid)
                    if row_num:
                        cyl_ws.update(f'E{row_num}:G{row_num}', [['Empty', 'Depot', today_str]])
        except Exception as se:
            print("[sheets] Error mirroring bulk collection to Sheets:", se)
            if not db_written:
                raise se
    except Exception as e:
        print("Bulk collection log write / registry update error:", e)
        return 'Failed, please try again.', 500
        
    clear_cache()
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': True, 'count': len(uids), 'uids': uids, 'customer': customer, 'driver': driver})
    return redirect(redirect_url)


# ================================================================
#  EXISTING ROUTES (unchanged)
# ================================================================

# ================================================================
#  CUSTOMER PROFILE ROUTES
# ================================================================

def get_all_customer_info():
    """Returns list of dicts from Customers database table, falling back to Sheets: {id, name, email, phone, address, cold_call_done}"""
    now = time.time()
    if _data_cache['customer_info'] is not None and (now - _data_cache['customer_info_time']) < CACHE_TTL:
        return _data_cache['customer_info']

    out = None
    try:
        if os.environ.get('DATABASE_URL'):
            customers = Customer.query.all()
            if customers:
                out = [{
                    'id'             : c.customer_id,
                    'name'           : c.name,
                    'email'          : c.email or '',
                    'phone'          : c.phone or '',
                    'address'        : c.address or '',
                    'gst_number'     : c.gst_number or '',
                    'cold_call_done' : bool(c.cold_call_done),
                } for c in customers]
    except Exception as e:
        print('[db] Error getting customer info from DB, falling back to Sheets:', e)

    if out is None:
        try:
            if customer_ws is not None:
                values = customer_ws.get_all_values()
                if len(values) >= 2:
                    out = []
                    for i, row in enumerate(values[1:], start=1):
                        if len(row) < 2 or not row[1].strip():
                            continue
                        is_done = False
                        if len(row) > 5:
                            val = row[5].strip().upper()
                            is_done = (val in ('ON', 'TRUE', '1', 'YES'))
                        out.append({
                            'id'             : row[0].strip() if len(row) > 0 else f'C{str(i).zfill(3)}',
                            'name'           : row[1].strip() if len(row) > 1 else '',
                            'email'          : row[2].strip() if len(row) > 2 else '',
                            'phone'          : row[3].strip() if len(row) > 3 else '',
                            'address'        : row[4].strip() if len(row) > 4 else '',
                            'gst_number'     : row[6].strip() if len(row) > 6 else '', # Column G
                            'cold_call_done' : is_done,
                        })
        except Exception as e:
            print('Error getting customer info from sheet:', e)

    if out is None:
        out = _data_cache['customer_info'] if _data_cache['customer_info'] is not None else []
    else:
        _data_cache['customer_info'] = out
        _data_cache['customer_info_time'] = now
    return out

def build_customer_outstanding_detail(customer_name):
    """
    Returns list of dicts for cylinders currently with this customer:
    {uid, gas_type, delivered_on, days_out, overdue}
    """
    events = build_events()
    cylinder_owner = {}
    cylinder_delivery_date = {}
    cylinder_scan_gas = {}

    for ev in events:
        if ev['action'] == 'Delivery':
            cylinder_owner[ev['uid']] = ev['customer']
            cylinder_delivery_date[ev['uid']] = ev['date_obj']
            if ev.get('gas_type'):
                cylinder_scan_gas[ev['uid']] = ev['gas_type']
        elif ev['action'] in ('Collection', 'Filling'):
            cylinder_owner.pop(ev['uid'], None)
            cylinder_delivery_date.pop(ev['uid'], None)

    # Build gas type map from Cylinders registry (if available)
    gas_map = {}
    try:
        cyls = get_all_cylinders()
        gas_map = {c['uid'].upper(): c.get('gas_type', '') for c in cyls}
    except Exception:
        pass

    today = date.today()
    result = []
    for uid, cust in cylinder_owner.items():
        if cust.lower() != customer_name.lower():
            continue
        d_date   = cylinder_delivery_date.get(uid)
        days_out = (today - d_date).days if d_date else None
        
        reg_gas = gas_map.get(uid.upper(), '')
        final_gas = reg_gas if reg_gas else cylinder_scan_gas.get(uid, 'Unknown')
        
        result.append({
            'uid'         : uid,
            'gas_type'    : final_gas,
            'delivered_on': fmt_date(d_date),
            'days_out'    : days_out,
            'overdue'     : days_out is not None and days_out > 30,
        })

    result.sort(key=lambda x: x['days_out'] or 0, reverse=True)
    return result

def build_customer_history(customer_name):
    """
    All delivery/collection events for a customer, newest first.
    Returns list of dicts: {date, time, driver, action, uids, count}
    """
    batch_map = build_batch_map()
    scan_rows = get_scan_rows()

    # Collect all batches that belong to this customer
    matching_batches = set()
    for key, cust in batch_map.items():
        if cust.lower() == customer_name.lower():
            matching_batches.add(key)

    # Group scan rows by batch key
    batches = {}
    for r in scan_rows:
        key = f"{r['date']}||{r['time']}||{r['driver']}||{r['action']}"
        if key not in matching_batches:
            continue
        if key not in batches:
            batches[key] = {
                'date'    : r['date'],
                'time'    : r['time'],
                'driver'  : r['driver'],
                'action'  : r['action'],
                'uids'    : [],
                'date_obj': parse_date(r['date']),
            }
        batches[key]['uids'].append(r['uid'])

    result = []
    for b in batches.values():
        result.append({
            **b,
            'count': len(b['uids']),
            'uids_str': ', '.join(b['uids']),
        })

    result.sort(key=lambda x: (x['date_obj'] or date.min, x['time']), reverse=True)
    return result

def build_customer_statement(customer_name):
    """
    Running balance statement for a customer ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â like a bank statement for cylinders.
    Returns list of dicts: {date, time, driver, action, change, balance, uids_str}
    """
    history = build_customer_history(customer_name)
    # history is newest first ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â reverse for running balance
    history_asc = list(reversed(history))
    balance = 0
    statement = []
    for event in history_asc:
        if event['action'] == 'Delivery':
            change  = +event['count']
        elif event['action'] == 'Collection':
            change  = -event['count']
        else:
            change  = 0
        balance += change
        statement.append({
            **event,
            'change' : change,
            'balance': balance,
        })
    # Return newest first for display
    return list(reversed(statement))

def build_gas_type_breakdown(outstanding_detail):
    """
    Returns dict of {gas_type: count} from outstanding cylinders.
    """
    breakdown = {}
    for c in outstanding_detail:
        gt = c.get('gas_type') or 'Unknown'
        breakdown[gt] = breakdown.get(gt, 0) + 1
    return dict(sorted(breakdown.items()))


# ================================================================
#  USER MANAGEMENT ROUTES
# ================================================================

@app.route('/admin/users')
@admin_required
def admin_users():
    users = User.query.order_by(User.username.asc()).all()
    return render_template('users_list.html', user=session['user'], users=users)

@app.route('/admin/users/add', methods=['GET', 'POST'])
@admin_required
def admin_users_add():
    if request.method == 'POST':
        name     = request.form.get('name', '').strip()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        role     = request.form.get('role', 'driver').strip().lower()

        if not username or not password or not name:
            return render_template('users_form.html', user=session['user'], mode='add', error="Name, username, and password are required.", form=request.form)

        # Check unique username
        existing = User.query.filter(db.func.lower(User.username) == username.lower()).first()
        if existing:
            return render_template('users_form.html', user=session['user'], mode='add', error=f"Username '{username}' is already taken.", form=request.form)

        if role not in ['driver', 'filler', 'manager', 'owner', 'accounts']:
            return render_template('users_form.html', user=session['user'], mode='add', error="Invalid role selected.", form=request.form)

        try:
            hashed_pw = generate_password_hash(password)
            new_user = User(username=username, name=name, password=hashed_pw, role=role)
            db.session.add(new_user)
            db.session.commit()
            clear_cache()
            
            # Local background sync function
            def background_add_user_sheets():
                try:
                    global users_ws, doc
                    if users_ws is None and doc:
                        try: users_ws = doc.worksheet(USERS_SHEET_NAME)
                        except Exception: pass
                    if users_ws:
                        users_ws.append_row([
                            username,
                            hashed_pw,
                            role,
                            name
                        ])
                except Exception as se:
                    print("[sheets] Error syncing user addition:", se)
            
            async_sheets_write(background_add_user_sheets)
            flash(f"User '{username}' created successfully.", "success")
            return redirect('/admin/users')
            
        except Exception as e:
            db.session.rollback()
            flash("Error adding user: Failed, please try again.", "danger")
            return render_template('users_form.html', user=session['user'], mode='add', error="Database error: Failed, please try again.", form=request.form)

    return render_template('users_form.html', user=session['user'], mode='add', error=None, form={})

@app.route('/admin/users/edit/<int:user_id>', methods=['GET', 'POST'])
@admin_required
def admin_users_edit(user_id):
    target_user = User.query.filter_by(id=user_id).first()
    if not target_user:
        flash("User not found.", "danger")
        return redirect('/admin/users')

    if request.method == 'POST':
        name     = request.form.get('name', '').strip()
        username = request.form.get('username', '').strip()
        password = request.form.get('password', '').strip()
        role     = request.form.get('role', 'driver').strip().lower()

        if not username or not name:
            return render_template('users_form.html', user=session['user'], mode='edit', user_id=user_id, error="Name and username are required.", form=request.form)

        # Check unique username
        existing = User.query.filter(db.func.lower(User.username) == username.lower()).filter(User.id != user_id).first()
        if existing:
            return render_template('users_form.html', user=session['user'], mode='edit', user_id=user_id, error=f"Username '{username}' is already taken.", form=request.form)

        if role not in ['driver', 'filler', 'manager', 'owner', 'accounts']:
            return render_template('users_form.html', user=session['user'], mode='edit', user_id=user_id, error="Invalid role selected.", form=request.form)

        old_username = target_user.username
        
        try:
            target_user.name = name
            target_user.username = username
            target_user.role = role
            
            if password:
                hashed_pw = generate_password_hash(password)
                target_user.password = hashed_pw
            else:
                hashed_pw = target_user.password
                
            db.session.commit()
                
            clear_cache()
            
            # Local background sync function
            def background_edit_user_sheets():
                try:
                    global users_ws, doc
                    if users_ws is None and doc:
                        try: users_ws = doc.worksheet(USERS_SHEET_NAME)
                        except Exception: pass
                    if users_ws:
                        rows = users_ws.get_all_values()
                        for idx, r in enumerate(rows):
                            if idx == 0: continue
                            if len(r) > 0 and r[0].strip().lower() == old_username.strip().lower():
                                users_ws.update(f'A{idx+1}:D{idx+1}', [[username, hashed_pw, role, name]])
                                break
                except Exception as se:
                    print("[sheets] Error syncing user update:", se)
            
            async_sheets_write(background_edit_user_sheets)
            
            # If editing yourself, update session to reflect new role or username
            if session['user']['username'].lower() == old_username.lower():
                session['user']['username'] = username
                session['user']['role'] = role
                session['user']['name'] = name
                
            flash(f"User '{username}' updated successfully.", "success")
            return redirect('/admin/users')
            
        except Exception as e:
            db.session.rollback()
            flash("Error updating user: Failed, please try again.", "danger")
            return render_template('users_form.html', user=session['user'], mode='edit', user_id=user_id, error="Database error: Failed, please try again.", form=request.form)

    # Prepopulate form
    form_data = {
        'name': target_user.name,
        'username': target_user.username,
        'role': target_user.role
    }
    return render_template('users_form.html', user=session['user'], mode='edit', user_id=user_id, error=None, form=form_data)

@app.route('/admin/users/delete/<int:user_id>', methods=['POST'])
@admin_required
def admin_users_delete(user_id):
    target_user = User.query.filter_by(id=user_id).first()
    if not target_user:
        flash("User not found.", "danger")
        return redirect('/admin/users')
    
    # Prevent self-deletion
    if target_user.username.lower() == session['user']['username'].lower():
        flash("You cannot delete your own user account.", "danger")
        return redirect('/admin/users')
        
    username = target_user.username
    try:
        db.session.delete(target_user)
        db.session.commit()
        clear_cache()
        
        # Local background sync function
        def background_delete_user_sheets():
            try:
                global users_ws, doc
                if users_ws is None and doc:
                    try: users_ws = doc.worksheet(USERS_SHEET_NAME)
                    except Exception: pass
                if users_ws:
                    rows = users_ws.get_all_values()
                    for idx, r in enumerate(rows):
                        if idx == 0: continue
                        if len(r) > 0 and r[0].strip().lower() == username.strip().lower():
                            users_ws.delete_rows(idx + 1)
                            break
            except Exception as se:
                print("[sheets] Error syncing user deletion:", se)
                
        async_sheets_write(background_delete_user_sheets)
        flash(f"User '{username}' deleted successfully.", "success")
        
    except Exception as e:
        db.session.rollback()
        flash("Database error deleting user: Failed, please try again.", "danger")
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
        
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': True, 'user_id': user_id, 'username': username})
    return redirect('/admin/users')


@app.route('/admin/customers')
@admin_required
def admin_customers():
    # All customers from Customers sheet
    all_info   = get_all_customer_info()
    info_map   = {c['name'].lower(): c for c in all_info}
    outstanding = build_outstanding()

    # Build aging data for overdue flags
    aging = build_aging()
    overdue_customers = set()
    for a in aging:
        if a['status'] == 'overdue':
            overdue_customers.add(a['customer'].lower())

    # Merge: customer sheet info + outstanding stats
    result = []
    seen = set()
    for o in outstanding:
        name  = o['customer']
        name_l = name.lower()
        seen.add(name_l)
        info = info_map.get(name_l, {})
        result.append({
            'name'            : name,
            'email'           : info.get('email', ''),
            'phone'           : info.get('phone', ''),
            'id'              : info.get('id', ''),
            'outstanding'     : o['outstanding'],
            'total_delivered' : o['total_delivered'],
            'total_collected' : o['total_collected'],
            'last_activity'   : o['last_activity'],
            'has_overdue'     : name_l in overdue_customers,
        })

    # Include customers from Customers sheet who have no scans yet
    for info in all_info:
        if info['name'].lower() not in seen:
            result.append({
                'name'           : info['name'],
                'email'          : info['email'],
                'phone'          : info['phone'],
                'id'             : info['id'],
                'outstanding'    : 0,
                'total_delivered': 0,
                'total_collected': 0,
                'last_activity'  : '',
                'has_overdue'    : False,
            })

    overdue_customers_list = sorted([
        c['name'] for c in result if c['has_overdue']
    ])

    return render_template('customers_list.html',
        user      = session['user'],
        customers = result,
        total     = len(result),
        with_outstanding = sum(1 for c in result if c['outstanding'] > 0),
        overdue_count    = len(overdue_customers),
        overdue_customers_list = overdue_customers_list,
    )


@app.route('/admin/customers/<path:customer_name>')
@admin_required
def admin_customer_profile(customer_name):
    # Decode URL-encoded name
    from urllib.parse import unquote
    customer_name = unquote(customer_name)

    # Basic info from Customers sheet
    all_info = get_all_customer_info()
    info = next((c for c in all_info if c['name'].lower() == customer_name.lower()), {})

    # Outstanding detail
    outstanding_detail = build_customer_outstanding_detail(customer_name)
    overdue_cyls  = [c for c in outstanding_detail if c['overdue']]

    # Gas type breakdown
    gas_breakdown = build_gas_type_breakdown(outstanding_detail)

    # History + statement
    history   = build_customer_history(customer_name)
    statement = build_customer_statement(customer_name)

    # Summary stats
    total_delivered = sum(e['count'] for e in history if e['action'] == 'Delivery')
    total_collected = sum(e['count'] for e in history if e['action'] == 'Collection')

    scan_rows = get_scan_rows()
    drivers = sorted(list(set(r['driver'].strip() for r in scan_rows if r.get('driver') and r['driver'].strip())))

    receipt_history = get_customer_receipt_history(customer_name)

    return render_template('customer_profile.html',
        user               = session['user'],
        info               = info,
        customer_name      = customer_name,
        outstanding_detail = outstanding_detail,
        outstanding_count  = len(outstanding_detail),
        overdue_cyls       = overdue_cyls,
        gas_breakdown      = gas_breakdown,
        history            = history,
        statement          = statement,
        total_delivered    = total_delivered,
        total_collected    = total_collected,
        drivers            = drivers,
        receipt_history    = receipt_history,
    )


# ================================================================
#  CUSTOMER ADD / EDIT ROUTES
# ================================================================

@app.route('/admin/customers/add', methods=['GET', 'POST'])
@admin_required
def admin_customers_add():
    global customer_ws
    ensure_customer_columns()
    
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip()
        phone = request.form.get('phone', '').strip()
        address = request.form.get('address', '').strip()
        gst_number = request.form.get('gst_number', '').strip()
        
        if not name:
            return render_template('customers_form.html',
                user=session['user'], mode='add',
                error='Customer Name is required.', form=request.form)
                
        # Check duplicate
        existing = get_customer_names()
        if any(x.lower() == name.lower() for x in existing):
            return render_template('customers_form.html',
                user=session['user'], mode='add',
                error=f'Customer "{name}" already exists.', form=request.form)
                
        try:
            # Generate ID
            all_info = get_all_customer_info()
            max_id = 0
            for c in all_info:
                id_str = c.get('id', '')
                if id_str.startswith('C'):
                    try:
                        val = int(id_str[1:])
                        if val > max_id: max_id = val
                    except ValueError: pass
            new_id = f"C{str(max_id + 1).zfill(3)}"

            db_written = False
            if os.environ.get('DATABASE_URL'):
                try:
                    cust_db = Customer(
                        customer_id=new_id,
                        name=name,
                        email=email,
                        phone=phone,
                        address=address,
                        gst_number=gst_number
                    )
                    db.session.add(cust_db)
                    db.session.commit()
                    clear_cache()
                    db_written = True
                    print(f"[db] Added customer {name} to PostgreSQL.")
                except Exception as dbe:
                    db.session.rollback()
                    print("[db] Error adding customer to DB:", dbe)
                    from sqlalchemy.exc import OperationalError, InterfaceError
                    is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                    if not is_connection_error:
                        return render_template('customers_form.html',
                            user=session['user'], mode='add',
                            error=f"Database validation error: {str(dbe)}", form=request.form)

            # Mirror to Google Sheets (Background Sync)
            def background_add_customer_sheets():
                try:
                    global customer_ws, doc
                    if customer_ws is None and doc:
                        customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
                        
                    if customer_ws:
                        # Find the first row where Name (Column B) is empty
                        all_rows = customer_ws.get_all_values()
                        empty_row_idx = None
                        for idx, r in enumerate(all_rows):
                            if idx == 0: continue # Skip header
                            # Check if Column B (Name) is empty
                            if len(r) < 2 or not r[1].strip():
                                empty_row_idx = idx + 1 # 1-based row index
                                break
                        
                        if empty_row_idx:
                            existing_row = all_rows[empty_row_idx - 1]
                            existing_id = existing_row[0].strip() if len(existing_row) > 0 else ""
                            new_id_sheets = existing_id if existing_id else new_id
                            customer_ws.update(f'A{empty_row_idx}:G{empty_row_idx}', [[new_id_sheets, name, email, phone, address, '', gst_number]])
                        else:
                            customer_ws.append_row([new_id, name, email, phone, address])
                except Exception as se:
                    print("[sheets] Error mirroring customer write to Sheets:", se)
                    if not db_written:
                        raise se

            async_sheets_write(background_add_customer_sheets)

            clear_cache()
            flash("Customer added successfully!", "success")
            return redirect('/admin/customers')
        except Exception as e:
            flash("Error adding customer: Failed, please try again.", "danger")
            return render_template('customers_form.html',
                user=session['user'], mode='add',
                error='Failed, please try again.', form=request.form)
                
    return render_template('customers_form.html',
        user=session['user'], mode='add', error=None, form={})

@app.route('/admin/customers/<path:customer_name>/edit', methods=['GET', 'POST'])
@admin_required
def admin_customers_edit(customer_name):
    from urllib.parse import unquote
    customer_name = unquote(customer_name).strip()
    global customer_ws
    ensure_customer_columns()
    
    all_info = get_all_customer_info()
    cust = next((c for c in all_info if c['name'].lower() == customer_name.lower()), None)
    if not cust:
        return redirect('/admin/customers')
        
    if request.method == 'POST':
        name = request.form.get('name', '').strip()
        email = request.form.get('email', '').strip()
        phone = request.form.get('phone', '').strip()
        address = request.form.get('address', '').strip()
        gst_number = request.form.get('gst_number', '').strip()
        
        if not name:
            return render_template('customers_form.html',
                user=session['user'], mode='edit', uid=customer_name,
                error='Customer Name is required.', form=request.form)
                
        # Check duplicate if name is changing
        if name.lower() != customer_name.lower():
            existing = get_customer_names()
            if any(x.lower() == name.lower() for x in existing):
                return render_template('customers_form.html',
                    user=session['user'], mode='edit', uid=customer_name,
                    error=f'Customer Name "{name}" is already taken.', form=request.form)
                    
        try:
            db_written = False
            if os.environ.get('DATABASE_URL'):
                try:
                    c_db = Customer.query.filter(Customer.name.ilike(customer_name)).first()
                    if c_db:
                        c_db.name = name
                        c_db.email = email
                        c_db.phone = phone
                        c_db.address = address
                        c_db.gst_number = gst_number
                        db.session.commit()
                        clear_cache()
                        db_written = True
                        print(f"[db] Updated customer {name} in PostgreSQL.")
                except Exception as dbe:
                    db.session.rollback()
                    print("[db] Error updating customer in DB:", dbe)
                    from sqlalchemy.exc import OperationalError, InterfaceError
                    is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                    if not is_connection_error:
                        return render_template('customers_form.html',
                            user=session['user'], mode='edit', uid=customer_name,
                            error=f"Database validation error: {str(dbe)}", form=request.form)

            # Mirror edit to Sheets (Background Sync)
            def background_edit_customer_sheets():
                try:
                    global customer_ws, doc
                    if customer_ws is None and doc:
                        customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
                        
                    if customer_ws is not None:
                        rows = customer_ws.get_all_values()
                        row_num = None
                        for idx, r in enumerate(rows):
                            if idx == 0: continue
                            if len(r) > 1 and r[1].strip().lower() == customer_name.lower():
                                row_num = idx + 1
                                break
                                
                        if row_num:
                            # If name changed, cascade
                            if name.lower() != customer_name.lower():
                                rename_customer_in_sheets(customer_name, name)
                            customer_ws.update(f'A{row_num}:G{row_num}', [[cust.get('id', ''), name, email, phone, address, '', gst_number]])
                except Exception as se:
                    print("[sheets] Error mirroring customer edit to Sheets:", se)
                    if not db_written:
                        raise se

            async_sheets_write(background_edit_customer_sheets)

            clear_cache()
            flash("Customer updated successfully!", "success")
            return redirect(f'/admin/customers/{name}')
        except Exception as e:
            flash("Error updating customer: Failed, please try again.", "danger")
            return render_template('customers_form.html',
                user=session['user'], mode='edit', uid=customer_name,
                error='Failed, please try again.', form=request.form)
                
    return render_template('customers_form.html',
        user=session['user'], mode='edit', uid=customer_name, error=None, form=cust)

@app.route('/admin/customers/<path:customer_name>/delete', methods=['POST'])
@admin_required
def admin_customers_delete(customer_name):
    from urllib.parse import unquote
    customer_name = unquote(customer_name).strip()
    global customer_ws
    try:
        db_deleted = False
        if os.environ.get('DATABASE_URL'):
            try:
                c_db = Customer.query.filter(Customer.name.ilike(customer_name)).first()
                if c_db:
                    db.session.delete(c_db)
                    db.session.commit()
                    clear_cache()
                    db_deleted = True
                    print(f"[db] Deleted customer {customer_name} from PostgreSQL.")
            except Exception as dbe:
                db.session.rollback()
                print("[db] Error deleting customer from DB:", dbe)
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return f"Database error deleting customer: {str(dbe)}", 500

        # Mirror delete to Sheets (Background Sync)
        def background_delete_customer_sheets():
            try:
                global customer_ws, doc
                if customer_ws is None and doc:
                    customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
                if customer_ws is not None:
                    rows = customer_ws.get_all_values()
                    row_num = None
                    for idx, r in enumerate(rows):
                        if idx == 0: continue
                        if len(r) > 1 and r[1].strip().lower() == customer_name.lower():
                            row_num = idx + 1
                            break
                    if row_num:
                        customer_ws.update(f'B{row_num}:E{row_num}', [["", "", "", ""]])
            except Exception as se:
                print("[sheets] Error mirroring customer deletion to Sheets:", se)
                if not db_deleted:
                    raise se

        async_sheets_write(background_delete_customer_sheets)
        clear_cache()
        return redirect('/admin/customers')
    except Exception as e:
        print("Error deleting customer:", e)
        return 'Failed, please try again.', 500



# ================================================================
#  CUSTOMER COLD CALL CHECKLIST ROUTES
# ================================================================

@app.route('/admin/cold_calls')
@admin_required
def admin_cold_calls():
    customers = get_all_customer_info()
    return render_template('cold_call_checklist.html', user=session['user'], customers=customers)


@app.route('/admin/api/cold_call/toggle', methods=['POST'])
@admin_required
def admin_api_cold_call_toggle():
    global customer_ws
    data = request.get_json() or {}
    cust_name = data.get('customer_name', '').strip()
    if not cust_name:
        return jsonify({'success': False, 'error': 'Customer name required'}), 400

    new_state = False
    db_written = False
    
    # 1. Update database
    if os.environ.get('DATABASE_URL'):
        try:
            cust = Customer.query.filter(Customer.name.ilike(cust_name)).first()
            if cust:
                cust.cold_call_done = not cust.cold_call_done
                new_state = cust.cold_call_done
                db.session.commit()
                clear_cache()
                db_written = True
        except Exception as e:
            db.session.rollback()
            print("[db] Error toggling cold call in DB:", e)
            
    # 2. Update Sheets
    try:
        if customer_ws is None and doc:
            customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
        if customer_ws is not None:
            rows = customer_ws.get_all_values()
            row_num = None
            for idx, r in enumerate(rows):
                if idx == 0: continue
                if len(r) > 1 and r[1].strip().lower() == cust_name.lower():
                    row_num = idx + 1
                    # If we don't have db, determine next state from Sheets row
                    if not db_written:
                        current_val = r[5].strip().upper() if len(r) > 5 else 'OFF'
                        new_state = (current_val not in ('ON', 'TRUE', '1', 'YES'))
                    break
            if row_num:
                # Ensure the sheet has F1 header as "Cold Call Done" if missing
                if len(rows[0]) < 6:
                    customer_ws.update_cell(1, 6, "Cold Call Done")
                customer_ws.update(f'F{row_num}', [["ON" if new_state else "OFF"]])
    except Exception as e:
        print("[sheets] Error mirroring cold call toggle to Sheets:", e)
        if not db_written:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500

    clear_cache()
    return jsonify({'success': True, 'cold_call_done': new_state})


@app.route('/admin/api/cold_call/reset_all', methods=['POST'])
@admin_required
def admin_api_cold_call_reset_all():
    global customer_ws
    db_written = False
    
    # 1. Reset database
    if os.environ.get('DATABASE_URL'):
        try:
            Customer.query.update({Customer.cold_call_done: False})
            db.session.commit()
            clear_cache()
            db_written = True
        except Exception as e:
            db.session.rollback()
            print("[db] Error resetting cold calls in DB:", e)

    # 2. Reset Sheets
    try:
        if customer_ws is None and doc:
            customer_ws = doc.worksheet(CUSTOMER_SHEET_NAME)
        if customer_ws is not None:
            rows = customer_ws.get_all_values()
            if len(rows) > 1:
                # Ensure header F1 exists
                if len(rows[0]) < 6:
                    customer_ws.update_cell(1, 6, "Cold Call Done")
                
                # Build list of updates to make it faster
                updates = []
                for idx in range(2, len(rows) + 1):
                    updates.append({
                        'range': f'F{idx}',
                        'values': [['OFF']]
                    })
                customer_ws.batch_update(updates)
    except Exception as e:
        print("[sheets] Error resetting cold calls in Sheets:", e)
        if not db_written:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500

    clear_cache()
    return jsonify({'success': True})



# ================================================================
#  DURA CYLINDER FILL API ROUTE
# ================================================================

@app.route('/admin/api/dura_fill', methods=['POST'])
@admin_required
def admin_api_dura_fill():
    global cyl_ws
    data = request.get_json() or {}
    uid = data.get('uid', '').strip()
    fill_new = bool(data.get('fill_new_gas', False))
    new_gas = data.get('new_gas', '').strip()
    purge_ack = bool(data.get('purge_acknowledged', False))

    if not uid:
        return jsonify({'success': False, 'error': 'Cylinder UID required'}), 400

    now = datetime.now()
    date_str = now.strftime('%d-%m-%Y')
    time_str = now.strftime('%H:%M:%S')
    operator_name = session.get('user', {}).get('name', session.get('user', {}).get('username', 'Admin'))

    db_written = False
    old_gas = ''

    # 1. Fetch current cylinder and update DB (or create if missing)
    if os.environ.get('DATABASE_URL'):
        try:
            cyl = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
            if cyl:
                old_gas = cyl.gas_type or ''
                if fill_new and new_gas:
                    cyl.gas_type = new_gas
            else:
                # Cylinder not in DB yet ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â get old gas from Sheets for history, then insert cylinder row
                if cyl_ws is None and doc:
                    try:
                        cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                    except Exception:
                        pass
                if cyl_ws is not None:
                    try:
                        sheet_cyls = get_all_cylinders()
                        match = next((c for c in sheet_cyls if c['uid'].strip().upper() == uid.upper()), None)
                        if match:
                            old_gas = match.get('gas_type', '')
                    except Exception:
                        pass
                # Insert the cylinder into DB so future updates work
                new_cyl = Cylinder(
                    uid=uid,
                    gas_type=new_gas if (fill_new and new_gas) else old_gas,
                    cylinder_type='Dura',
                    owner='Depot',
                    status='Active',
                    location='Depot'
                )
                db.session.add(new_cyl)

            # Always log to dura_gas_history
            hist = DuraGasHistory(
                cylinder_uid=uid,
                gas_filled=new_gas if fill_new else old_gas,
                previous_gas=old_gas,
                purge_required=(old_gas.upper() != new_gas.upper()) if (fill_new and old_gas) else False,
                purge_acknowledged=purge_ack,
                operator=operator_name,
                fill_date=date_str,
                fill_time=time_str
            )
            db.session.add(hist)
            db.session.commit()
            clear_cache()
            db_written = True
            print(f"[db] Refill registered for {uid} in DB.")
        except Exception as e:
            db.session.rollback()
            print("[db] Error updating Dura refill in DB:", e)
            # Return error immediately ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â don't pretend success if DB write failed
            return jsonify({'success': False, 'error': 'Database write failed: Failed, please try again.'}), 500

    # 2. Sync to Sheets (best-effort ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â DB is source of truth)
    try:
        if cyl_ws is None and doc:
            cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
        if cyl_ws is not None:
            # Read directly from sheet to get correct row number (not from get_all_cylinders
            # which may return DB rows in a different order than the sheet)
            sheet_rows = cyl_ws.get_all_values()
            row_num = None
            for idx, r in enumerate(sheet_rows):
                if idx == 0:
                    continue  # skip header
                if r and r[0].strip().upper() == uid.upper():
                    row_num = idx + 1  # 1-based
                    break

            if row_num:
                target_gas = new_gas if fill_new else old_gas
                cyl_ws.update(f'B{row_num}', [[target_gas]])
                print(f"[sheets] Updated cylinder {uid} Gas Type to {target_gas} on Sheet row {row_num}.")
    except Exception as e:
        print("[sheets] Error updating Dura refill on Sheets:", e)
        # Don't fail ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â DB is already updated successfully

    clear_cache()
    return jsonify({'success': True})



@app.route('/admin/customers/<path:customer_name>/offer')
@admin_required
def admin_customer_offer_form(customer_name):
    from urllib.parse import unquote
    customer_name = unquote(customer_name).strip()
    global customer_ws
    ensure_customer_columns()
    
    # Get customer details
    all_info = get_all_customer_info()
    cust = next((c for c in all_info if c['name'].lower() == customer_name.lower()), None)
    if not cust:
        return redirect('/admin/customers')
        
    # Generate sequential Quotation Number: NAG/26-27/XXXX
    try:
        curr_num = int(get_setting('last_quotation_number', '6674'))
    except (ValueError, TypeError):
        curr_num = 6674
    next_num = curr_num + 1
    set_setting('last_quotation_number', str(next_num))
    q_no = f"NAG/26-27/{next_num}"
    
    # Format today's date with suffix (e.g. 25th May 2026)
    today = date.today()
    day = today.day
    if 4 <= day <= 20 or 24 <= day <= 30:
        suffix = "th"
    else:
        suffix = ["st", "nd", "rd"][day % 10 - 1]
    date_str = f"{day}{suffix} {today.strftime('%B %Y')}"
    
    # Default products matching the sample exactly
    default_products = [
        {"name": "Argon (5.5 Grade)", "capacity": "07 Cum", "price": "630", "unit": "Per Cum"},
        {"name": "Argon (5.0 Grade)", "capacity": "07 Cum", "price": "390", "unit": "Per Cum"},
        {"name": "Helium (5.0 Grade)", "capacity": "07 Cum", "price": "5700", "unit": "Per Cum"},
        {"name": "Nitrogen (5.0 Grade)", "capacity": "07 Cum", "price": "135", "unit": "Per Cum"},
        {"name": "Hydrogen (5.0 Grade)", "capacity": "07 Cum", "price": "250", "unit": "Per Cum"},
        {"name": "SF6 Gas", "capacity": "50 Kg", "price": "1050", "unit": "Per Kg"},
    ]
    
    # Default terms as list of {label, value} for dynamic T&C table
    default_terms_list = [
        {"label": "1. Prices",              "value": "As Quoted"},
        {"label": "2. GST",                 "value": "@18% Extra."},
        {"label": "3. Transportation",      "value": "Inclusive Delivery."},
        {"label": "4. Payment",             "value": "30 Days"},
        {"label": "5. Valve Damage",        "value": "Rs. 1000/- per Valve"},
        {"label": "6. Cylinder Lost / Damage", "value": "Rs.10,000/- Per Cylinder"}
    ]

    return render_template('offer_form.html',
        user=session['user'],
        customer=cust,
        customer_name=customer_name,
        q_no=q_no,
        date_str=date_str,
        products=default_products,
        terms_list=default_terms_list,
        standalone=False
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Standalone offer routes (no customer required) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/offer/new')
@admin_required
def admin_offer_new():
    """Standalone Commercial Offer form ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â not tied to a registered customer."""
    # Generate sequential Quotation Number: NAG/26-27/XXXX
    try:
        curr_num = int(get_setting('last_quotation_number', '6674'))
    except (ValueError, TypeError):
        curr_num = 6674
    next_num = curr_num + 1
    set_setting('last_quotation_number', str(next_num))
    q_no = f"NAG/26-27/{next_num}"
    today = date.today()
    day = today.day
    suffix = "th" if 4 <= day <= 20 or 24 <= day <= 30 else ["st", "nd", "rd"][day % 10 - 1]
    date_str = f"{day}{suffix} {today.strftime('%B %Y')}"

    default_products = [
        {"name": "Argon (5.5 Grade)",    "capacity": "07 Cum", "price": "630",  "unit": "Per Cum"},
        {"name": "Argon (5.0 Grade)",    "capacity": "07 Cum", "price": "390",  "unit": "Per Cum"},
        {"name": "Helium (5.0 Grade)",   "capacity": "07 Cum", "price": "5700", "unit": "Per Cum"},
        {"name": "Nitrogen (5.0 Grade)", "capacity": "07 Cum", "price": "135",  "unit": "Per Cum"},
        {"name": "Hydrogen (5.0 Grade)", "capacity": "07 Cum", "price": "250",  "unit": "Per Cum"},
        {"name": "SF6 Gas",              "capacity": "50 Kg",  "price": "1050", "unit": "Per Kg"},
    ]
    default_terms_list = [
        {"label": "1. Prices",               "value": "As Quoted"},
        {"label": "2. GST",                  "value": "@18% Extra."},
        {"label": "3. Transportation",       "value": "Inclusive Delivery."},
        {"label": "4. Payment",              "value": "30 Days"},
        {"label": "5. Valve Damage",         "value": "Rs. 1000/- per Valve"},
        {"label": "6. Cylinder Lost / Damage", "value": "Rs.10,000/- Per Cylinder"}
    ]
    customers = get_all_customer_info()
    return render_template('offer_form.html',
        user=session['user'],
        customer=None,
        customers=customers,
        customer_name='',
        q_no=q_no,
        date_str=date_str,
        products=default_products,
        terms_list=default_terms_list,
        standalone=True
    )

# ================================================================
#  COMMERCIAL OFFERS DASHBOARD
# ================================================================

@app.route('/admin/offers')
@admin_required
def admin_offers():
    offers = []
    if os.environ.get('DATABASE_URL'):
        offers = CommercialOffer.query.order_by(CommercialOffer.created_at.desc()).all()
    return render_template('admin_offers.html', user=session['user'], offers=offers)

@app.route('/admin/offers/<int:offer_id>/download')
@admin_required
def admin_offers_download(offer_id):
    if not os.environ.get('DATABASE_URL'):
        return redirect('/admin/offers')
        
    offer = CommercialOffer.query.get_or_404(offer_id)
    import json
    try:
        data = json.loads(offer.form_data)
        return _generate_offer_pdf(offer.customer_name, saved_data=data)
    except Exception as e:
        flash("Error generating PDF from saved data: Failed, please try again.", "danger")
        return redirect('/admin/offers')

@app.route('/admin/offers/<int:offer_id>/delete', methods=['POST'])
@admin_required
def admin_offers_delete(offer_id):
    if os.environ.get('DATABASE_URL'):
        offer = CommercialOffer.query.get_or_404(offer_id)
        db.session.delete(offer)
        db.session.commit()
        clear_cache()
        flash("Offer deleted successfully.", "success")
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'offer_id': offer_id})
    return redirect('/admin/offers')

@app.route('/admin/offer/generate', methods=['POST'])
@admin_required
def admin_offer_generate_standalone():
    """Generates PDF for standalone offer (customer name comes from form)."""
    customer_name = request.form.get('customer_name', 'Customer').strip()
    return _generate_offer_pdf(customer_name)
# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬

@app.route('/admin/customers/<path:customer_name>/offer/generate', methods=['POST'])
@admin_required
def admin_generate_offer_pdf(customer_name):
    from urllib.parse import unquote
    customer_name = unquote(customer_name).strip()
    return _generate_offer_pdf(customer_name)

def _generate_offer_pdf(customer_name, saved_data=None):
    import json
    
    # Use saved_data if provided (for regeneration), else extract from request.form
    if saved_data:
        data = saved_data
        is_new = False
    else:
        # Extract form values into a standard dict that can be serialized to JSON
        data = {
            'attn': request.form.get('attn', '').strip(),
            'tel': request.form.get('tel', '').strip(),
            'date': request.form.get('date', '').strip(),
            'q_no': request.form.get('q_no', '').strip(),
            'ref': request.form.get('ref', '').strip(),
            'product_names': request.form.getlist('product_name[]'),
            'product_contents': request.form.getlist('product_content[]'),
            'product_prices': request.form.getlist('product_price[]'),
            'product_units': request.form.getlist('product_unit[]'),
            'term_labels': request.form.getlist('term_label[]'),
            'term_values': request.form.getlist('term_value[]'),
            'gst_number': ''
        }
        
        # Try to find GST number from DB if this is a known customer
        if os.environ.get('DATABASE_URL'):
            cust_db = Customer.query.filter(Customer.name.ilike(customer_name)).first()
            if cust_db and cust_db.gst_number:
                data['gst_number'] = cust_db.gst_number
                
        is_new = True

    attn = data.get('attn', '')
    tel = data.get('tel', '')
    q_date = data.get('date', '')
    q_no = data.get('q_no', '')
    ref = data.get('ref', '')
    gst_number = data.get('gst_number', '')

    product_names = data.get('product_names', [])
    product_contents = data.get('product_contents', [])
    product_prices = data.get('product_prices', [])
    product_units = data.get('product_units', [])

    term_labels = data.get('term_labels', [])
    term_values = data.get('term_values', [])
    terms_pairs = list(zip(term_labels, term_values))
    
    # Save the new offer to DB
    if is_new and os.environ.get('DATABASE_URL'):
        try:
            total = sum(float(p) for p in product_prices if p.replace('.', '', 1).isdigit())
            offer = CommercialOffer(
                offer_ref=q_no,
                date=q_date,
                customer_name=customer_name,
                total_amount=str(total),
                generated_by=session['user']['name'],
                form_data=json.dumps(data)
            )
            db.session.add(offer)
            db.session.commit()
            clear_cache()
        except Exception as e:
            db.session.rollback()
            print("[db] Error saving commercial offer:", e)
    
    # Generate PDF using ReportLab
    from io import BytesIO
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    
    buffer = BytesIO()
    # Tighten margins from 36 to 24 to maximize printable vertical space (extra 24pt total height)
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []
    
    # ReportLab Styles
    styles = getSampleStyleSheet()
    
    # Brand Typography & Colors
    blue_brand = colors.HexColor('#0c5ca8')
    green_brand = colors.HexColor('#3fb549')
    dark_gray = colors.HexColor('#2c2c2a')
    
    # Custom Styles (compressed leading and sizes slightly where appropriate)
    brand_style1 = ParagraphStyle('Brand1', fontName='Helvetica-Bold', fontSize=26, leading=30, textColor=blue_brand, alignment=1)
    brand_style2 = ParagraphStyle('Brand2', fontName='Helvetica-Bold', fontSize=14, leading=16, textColor=green_brand, alignment=1)
    address_style = ParagraphStyle('Address', fontName='Helvetica-Bold', fontSize=10, leading=12, textColor=dark_gray, alignment=1)
    header_contact_style = ParagraphStyle('HeaderContact', fontName='Helvetica-Bold', fontSize=9.5, leading=11.5, textColor=dark_gray, alignment=1)
    
    title_style = ParagraphStyle('Title', fontName='Helvetica-Bold', fontSize=14, leading=16, textColor=colors.black, alignment=1, spaceAfter=6)
    
    intro_style = ParagraphStyle('Intro', fontName='Helvetica-Bold', fontSize=9.5, leading=12, textColor=colors.HexColor('#1D9E75'), alignment=1, spaceBefore=4, spaceAfter=6)
    
    cell_style = ParagraphStyle('Cell', fontName='Helvetica', fontSize=9.5, leading=12, textColor=colors.black, alignment=1)
    cell_bold_style = ParagraphStyle('CellBold', fontName='Helvetica-Bold', fontSize=10, leading=12.5, textColor=colors.black, alignment=1)
    
    left_cell_style = ParagraphStyle('LeftCell', fontName='Helvetica', fontSize=9.5, leading=12, textColor=colors.black, alignment=0)
    left_cell_bold_style = ParagraphStyle('LeftCellBold', fontName='Helvetica-Bold', fontSize=10, leading=12.5, textColor=colors.black, alignment=0)
    
    terms_title_style = ParagraphStyle('TermsTitle', fontName='Helvetica-Bold', fontSize=10.5, leading=12.5, textColor=colors.black, spaceBefore=8, spaceAfter=4)
    terms_item_style = ParagraphStyle('TermsItem', fontName='Helvetica', fontSize=9.5, leading=14, textColor=colors.black, spaceAfter=2)
    
    footer_text_style = ParagraphStyle('FooterText', fontName='Helvetica', fontSize=9.5, leading=14, textColor=colors.black, alignment=0)
    
    # 1. Noble Air Gases Header Layout ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â use actual logo image
    import os as _os
    from reportlab.platypus import Image as RLImage

    logo_path = _os.path.join(_os.path.dirname(__file__), 'static', 'img', 'noble_logo.png')

    if _os.path.exists(logo_path):
        # Centre the logo: fit within 240pt wide ÃƒÆ’Ã¢â‚¬â€ 60pt tall, keep aspect ratio
        logo_img = RLImage(logo_path, width=240, height=60, kind='proportional')
        logo_img.hAlign = 'CENTER'
        story.append(logo_img)
        story.append(Spacer(1, 8))
    else:
        # Fallback to text if logo file not found
        story.append(Paragraph("NOBLE", brand_style1))
        story.append(Paragraph("air gases", brand_style2))
        story.append(Spacer(1, 4))

    story.append(Paragraph("Plot No. A/12, MIDC Waluj, Chhatrapati Sambhajinagar", address_style))
    story.append(Spacer(1, 4))
    story.append(Paragraph("Email: sales@nobleairgases.com &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; Mobile: +91 9225309555", header_contact_style))
    story.append(Spacer(1, 8))

    story.append(HRFlowable(width="100%", thickness=1, color=colors.HexColor('#d8d9d4'), spaceAfter=8))
    
    # 2. Document Title
    story.append(Paragraph("COMMERCIAL OFFER", title_style))
    
    # 3. Metadata block table
    meta_data = [
        [
            Paragraph("<b>To</b>", left_cell_bold_style),
            Paragraph(f": M/s {customer_name}", left_cell_style),
            Paragraph("<b>K.Attn</b>", left_cell_bold_style),
            Paragraph(f": {attn}", left_cell_style)
        ],
        [
            Paragraph("<b>Tel</b>", left_cell_bold_style),
            Paragraph(f": {tel}", left_cell_style),
            Paragraph("<b>Date</b>", left_cell_bold_style),
            Paragraph(f": {q_date}", left_cell_style)
        ],
        [
            Paragraph("<b>Q. No.</b>", left_cell_bold_style),
            Paragraph(f": {q_no}", left_cell_style),
            Paragraph("<b>Ref</b>", left_cell_bold_style),
            Paragraph(f": {ref}", left_cell_style)
        ]
    ]
    
    if gst_number:
        meta_data.append([
            Paragraph("<b>GST No.</b>", left_cell_bold_style),
            Paragraph(f": {gst_number}", left_cell_style),
            Paragraph("", left_cell_bold_style),
            Paragraph("", left_cell_style)
        ])
    meta_table = Table(meta_data, colWidths=[50, 220, 50, 220])
    meta_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('LEFTPADDING', (0,0), (-1,-1), 0),
        ('RIGHTPADDING', (0,0), (-1,-1), 0),
        ('LINEBELOW', (0,0), (-1,-1), 0.5, colors.HexColor('#888888')),
    ]))
    
    story.append(meta_table)
    story.append(Spacer(1, 10))
    
    # 4. Intro text
    story.append(Paragraph("Thank you for your interest in our products & services. We are pleased to offer our most Competitive quote for your consideration with regards to your requirements", intro_style))
    
    # 5. Quote product table
    table_data = [
        [
            Paragraph("<b>No.</b>", cell_bold_style),
            Paragraph("<b>Product</b>", cell_bold_style),
            Paragraph("<b>Content per Cylinder</b>", cell_bold_style),
            Paragraph("<b>Price<br/>(Rs/unit)</b>", cell_bold_style),
            Paragraph("<b>Unit</b>", cell_bold_style)
        ]
    ]
    
    idx_no = 1
    for name, content, price, unit in zip(product_names, product_contents, product_prices, product_units):
        if not name.strip(): continue
        table_data.append([
            Paragraph(f"{idx_no:02d}", cell_style),
            Paragraph(f"<b>{name.strip()}</b>", left_cell_bold_style),
            Paragraph(content.strip(), cell_style),
            Paragraph(f"{price.strip()}/-", cell_style),
            Paragraph(unit.strip(), cell_style)
        ])
        idx_no += 1
        
    prod_table = Table(table_data, colWidths=[40, 200, 120, 90, 90])
    prod_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#d8d9d4')),
        ('LINEBELOW', (0,0), (-1,0), 1.5, colors.black),
        ('TOPPADDING', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ('LEFTPADDING', (0,0), (-1,-1), 8),
        ('RIGHTPADDING', (0,0), (-1,-1), 8),
        ('BACKGROUND', (0,0), (-1,0), colors.white),
    ]))
    story.append(prod_table)
    story.append(Spacer(1, 10))
    
    # 6. Terms and conditions ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â dynamic labels and values from form
    story.append(Paragraph("<b>TERMS &amp; CONDITIONS:</b>", terms_title_style))
    for label, value in terms_pairs:
        if label.strip():
            story.append(Paragraph(f"<b>{label.strip()}</b> : {value.strip()}", terms_item_style))

    story.append(Spacer(1, 10))
    
    # 7. Footer text
    story.append(Paragraph("For any further queries, please feel free to contact us. We value your business association.", footer_text_style))
    story.append(Spacer(1, 6))
    story.append(Paragraph("Thanking you,", footer_text_style))
    story.append(Spacer(1, 15))
    
    # Signature line
    sig_data = [
        [
            Paragraph("<b>For Noble Air Gases</b>", left_cell_bold_style),
            Paragraph("", cell_style)
        ],
        [
            Paragraph("<br/><br/>Authorized Signatory", left_cell_style),
            Paragraph("", cell_style)
        ]
    ]
    sig_table = Table(sig_data, colWidths=[270, 270])
    sig_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'BOTTOM'),
        ('LEFTPADDING', (0,0), (-1,-1), 0),
        ('RIGHTPADDING', (0,0), (-1,-1), 0),
    ]))
    story.append(sig_table)
    
    doc.build(story)
    buffer.seek(0)
    
    filename = f"Commercial_Offer_{customer_name.replace(' ', '_')}_{q_no.replace('/', '_')}.pdf"
    from flask import send_file
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="application/pdf")



# ================================================================
#  SALES ORDER CREATOR ROUTES
# ================================================================

@app.route('/admin/orders/new')
@admin_required
def admin_orders_new():
    import random
    order_no = f"NAG/ORD/26-27/{random.randint(3000, 9999)}"
    today = date.today()
    day = today.day
    suffix = "th" if 4 <= day <= 20 or 24 <= day <= 30 else ["st", "nd", "rd"][day % 10 - 1]
    date_str = f"{day}{suffix} {today.strftime('%B %Y')}"

    customers = get_all_customer_info()
    
    default_terms = [
        {"label": "1. Delivery", "value": "Within 2-3 days"},
        {"label": "2. GST", "value": "@18% Extra."},
        {"label": "3. Transportation", "value": "Inclusive Delivery."},
        {"label": "4. Payment", "value": "30 Days"},
        {"label": "5. Valve Damage", "value": "Rs. 1000/- per Valve"},
        {"label": "6. Cylinder Lost / Damage", "value": "Rs. 10,000/- Per Cylinder"}
    ]

    return render_template('order_form.html',
        user=session['user'],
        customers=customers,
        order_no=order_no,
        date_str=date_str,
        terms_list=default_terms
    )


@app.route('/admin/orders/generate', methods=['POST'])
@admin_required
def admin_orders_generate():
    customer_name = request.form.get('customer_name', '').strip()
    if customer_name == 'custom':
        customer_name = request.form.get('custom_customer_name', 'Customer').strip()
    
    order_no = request.form.get('order_no', '').strip()
    attn = request.form.get('attn', '').strip()
    tel = request.form.get('tel', '').strip()
    o_date = request.form.get('date', '').strip()
    ref = request.form.get('ref', '').strip()

    # Product list
    product_names = request.form.getlist('product_name[]')
    product_contents = request.form.getlist('product_content[]')
    product_qtys = request.form.getlist('product_qty[]')

    # PDF generation
    from io import BytesIO
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, HRFlowable
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []

    styles = getSampleStyleSheet()

    blue_brand = colors.HexColor('#0c5ca8')
    green_brand = colors.HexColor('#3fb549')
    dark_gray = colors.HexColor('#2c2c2a')

    brand_style1 = ParagraphStyle('Brand1', fontName='Helvetica-Bold', fontSize=26, leading=30, textColor=blue_brand, alignment=1)
    brand_style2 = ParagraphStyle('Brand2', fontName='Helvetica-Bold', fontSize=14, leading=16, textColor=green_brand, alignment=1)
    address_style = ParagraphStyle('Address', fontName='Helvetica-Bold', fontSize=10, leading=12, textColor=dark_gray, alignment=1)
    header_contact_style = ParagraphStyle('HeaderContact', fontName='Helvetica-Bold', fontSize=9.5, leading=11.5, textColor=dark_gray, alignment=1)
    title_style = ParagraphStyle('Title', fontName='Helvetica-Bold', fontSize=14, leading=16, textColor=colors.black, alignment=1, spaceAfter=6)
    intro_style = ParagraphStyle('Intro', fontName='Helvetica-Bold', fontSize=9.5, leading=12, textColor=colors.HexColor('#1D9E75'), alignment=1, spaceBefore=4, spaceAfter=6)
    
    cell_style = ParagraphStyle('Cell', fontName='Helvetica', fontSize=9.5, leading=12, textColor=colors.black, alignment=1)
    cell_bold_style = ParagraphStyle('CellBold', fontName='Helvetica-Bold', fontSize=10, leading=12.5, textColor=colors.black, alignment=1)
    left_cell_style = ParagraphStyle('LeftCell', fontName='Helvetica', fontSize=9.5, leading=12, textColor=colors.black, alignment=0)
    left_cell_bold_style = ParagraphStyle('LeftCellBold', fontName='Helvetica-Bold', fontSize=10, leading=12.5, textColor=colors.black, alignment=0)
    
    footer_text_style = ParagraphStyle('FooterText', fontName='Helvetica', fontSize=9.5, leading=14, textColor=colors.black, alignment=0)

    # 1. Noble Air Gases Header Layout
    import os as _os
    from reportlab.platypus import Image as RLImage

    logo_path = _os.path.join(_os.path.dirname(__file__), 'static', 'img', 'noble_logo.png')

    if _os.path.exists(logo_path):
        logo_img = RLImage(logo_path, width=240, height=60, kind='proportional')
        logo_img.hAlign = 'CENTER'
        story.append(logo_img)
        story.append(Spacer(1, 8))
    else:
        story.append(Paragraph("NOBLE", brand_style1))
        story.append(Paragraph("air gases", brand_style2))
        story.append(Spacer(1, 4))

    story.append(Paragraph("Plot No. A/12, MIDC Waluj, Chhatrapati Sambhajinagar", address_style))
    story.append(Spacer(1, 4))
    story.append(Paragraph("Email: sales@nobleairgases.com &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; Mobile: +91 9225309555", header_contact_style))
    story.append(Spacer(1, 8))

    story.append(HRFlowable(width="100%", thickness=1, color=colors.HexColor('#d8d9d4'), spaceAfter=8))

    # 2. Document Title
    story.append(Paragraph("SALES ORDER", title_style))

    # 3. Metadata Table
    meta_data = [
        [
            Paragraph("<b>To</b>", left_cell_bold_style),
            Paragraph(f": M/s {customer_name}", left_cell_style),
            Paragraph("<b>K.Attn</b>", left_cell_bold_style),
            Paragraph(f": {attn}", left_cell_style)
        ],
        [
            Paragraph("<b>Tel</b>", left_cell_bold_style),
            Paragraph(f": {tel}", left_cell_style),
            Paragraph("<b>Date</b>", left_cell_bold_style),
            Paragraph(f": {o_date}", left_cell_style)
        ],
        [
            Paragraph("<b>Order No.</b>", left_cell_bold_style),
            Paragraph(f": {order_no}", left_cell_style),
            Paragraph("<b>Ref</b>", left_cell_bold_style),
            Paragraph(f": {ref}", left_cell_style)
        ]
    ]
    meta_table = Table(meta_data, colWidths=[55, 215, 50, 220])
    meta_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BOTTOMPADDING', (0,0), (-1,-1), 4),
        ('TOPPADDING', (0,0), (-1,-1), 4),
        ('LEFTPADDING', (0,0), (-1,-1), 0),
        ('RIGHTPADDING', (0,0), (-1,-1), 0),
        ('LINEBELOW', (0,0), (-1,-1), 0.5, colors.HexColor('#888888')),
    ]))
    story.append(meta_table)
    story.append(Spacer(1, 10))

    # 4. Intro text
    story.append(Paragraph("We are pleased to confirm registration of the following order placed with us. Product description and quantities are outlined below:", intro_style))

    # 5. Products Table
    table_data = [
        [
            Paragraph("<b>No.</b>", cell_bold_style),
            Paragraph("<b>Product Description</b>", cell_bold_style),
            Paragraph("<b>Content</b>", cell_bold_style),
            Paragraph("<b>Quantity (Qty)</b>", cell_bold_style)
        ]
    ]

    idx_no = 1
    for name, content, qty_str in zip(product_names, product_contents, product_qtys):
        if not name.strip(): continue
        
        try:
            qty = int(qty_str) if qty_str.strip() else 0
        except ValueError:
            qty = 0

        table_data.append([
            Paragraph(f"{idx_no:02d}", cell_style),
            Paragraph(f"<b>{name.strip()}</b>", left_cell_bold_style),
            Paragraph(content.strip(), cell_style),
            Paragraph(str(qty), cell_style)
        ])
        idx_no += 1

    prod_table = Table(table_data, colWidths=[40, 280, 120, 100])
    prod_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.HexColor('#d8d9d4')),
        ('LINEBELOW', (0,0), (-1,0), 1.5, colors.black),
        ('TOPPADDING', (0,0), (-1,-1), 8),
        ('BOTTOMPADDING', (0,0), (-1,-1), 8),
        ('LEFTPADDING', (0,0), (-1,-1), 8),
        ('RIGHTPADDING', (0,0), (-1,-1), 8),
        ('BACKGROUND', (0,0), (-1,0), colors.white),
    ]))
    story.append(prod_table)
    story.append(Spacer(1, 20))

    # 7. Footer
    story.append(Paragraph("For any further queries, please feel free to contact us. We value your business association.", footer_text_style))
    story.append(Spacer(1, 10))
    story.append(Paragraph("Thanking you,", footer_text_style))
    story.append(Spacer(1, 20))

    # Signature line
    sig_data = [
        [
            Paragraph("<b>For Noble Air Gases</b>", left_cell_bold_style),
            Paragraph("", cell_style)
        ],
        [
            Paragraph("<br/><br/>Authorized Signatory", left_cell_style),
            Paragraph("", cell_style)
        ]
    ]
    sig_table = Table(sig_data, colWidths=[270, 270])
    sig_table.setStyle(TableStyle([
        ('VALIGN', (0,0), (-1,-1), 'BOTTOM'),
        ('LEFTPADDING', (0,0), (-1,-1), 0),
        ('RIGHTPADDING', (0,0), (-1,-1), 0),
    ]))
    story.append(sig_table)

    doc.build(story)
    buffer.seek(0)

    filename = f"Sales_Order_{customer_name.replace(' ', '_')}_{order_no.replace('/', '_')}.pdf"
    from flask import send_file
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="application/pdf")



@app.route('/')
@login_required
def home():
    user = session.get('user')
    if user:
        if user.get('role') in ['manager', 'owner']:
            return redirect('/admin')
        elif user.get('role') == 'accounts':
            return redirect('/accounts/dashboard')
    return redirect('/scan')

@app.route('/scan')
@login_required
def scan_app():
    user = session.get('user')
    customers = get_customer_names()
    fill_required = get_setting('fill_required_before_delivery', 'true').lower() == 'true'
    products = get_products_config()
    product_options = []
    seen_keys = set()
    for p in products:
        g = (p.get('gas_type') or '').strip().upper()
        c_type = (p.get('cylinder_type') or 'Standard').strip().capitalize()
        name = p.get('name') or g
        key = (g, c_type)
        if g and key not in seen_keys:
            seen_keys.add(key)
            product_options.append({
                'value': g,
                'gas_type': g,
                'cylinder_type': c_type,
                'label': f"{name} ({c_type})" if c_type == 'Dura' or 'dura' in name.lower() else (f"{name} ({c_type})" if 'standard' not in name.lower() and c_type else name)
            })
    return render_template('scan.html', user=user, customers=customers, fill_required=fill_required, gas_types=product_options)

@app.route('/submit', methods=['POST'])
def submit():
    global cyl_ws
    now = datetime.now()
    rows_to_append = []

    # Check and add headers in Sheet 1 if missing (Customer Col F, Gas Type Col G)
    try:
        if scan_ws is not None:
            headers = scan_ws.row_values(1)
            if len(headers) < 6:
                scan_ws.update_cell(1, 6, "Customer")
            if len(headers) < 7:
                scan_ws.update_cell(1, 7, "Gas Type")
    except Exception as e:
        print("Error checking/updating Sheet1 headers:", e)

    parsed_scans = []
    driver = ""
    active_job = None
    driver_username = session.get('user', {}).get('username', '')

    # Support JSON payload (modern split-actions submission)
    if request.is_json:
        data = request.get_json()
        driver = data.get('driver', '').strip()
        customer = data.get('customer', '').strip()
        scans = data.get('scans', [])
        
        if not driver_username and driver:
            try:
                user_obj = User.query.filter((User.name == driver) | (User.username == driver)).first()
                if user_obj:
                    driver_username = user_obj.username
            except Exception:
                pass
        if not driver_username:
            driver_username = driver

        if os.environ.get('DATABASE_URL') and driver_username:
            try:
                active_job = DriverJob.query.filter_by(
                    driver_username=driver_username, status='Pending'
                ).order_by(DriverJob.queue_position).first()
                if active_job:
                    customer = active_job.customer
            except Exception:
                pass

        for s in scans:
            uid = s.get('uid', '').strip()
            uid = normalize_gas_bank_uid(uid) if is_gas_bank(uid) else uid.upper()
            action = s.get('action', '').strip()
            if active_job:
                action = active_job.action
            if uid and action:
                cust_val = customer if action in ['Delivery', 'Collection'] else ''
                parsed_scans.append({
                    'uid': uid,
                    'action': action,
                    'cust_val': cust_val
                })
    else:
        # Fallback to standard form-data
        action    = request.form['action']
        driver    = request.form['driver']
        customer  = request.form.get('customer', '').strip()
        cylinders = request.form.getlist('cylinders')
        
        if not driver_username and driver:
            try:
                user_obj = User.query.filter((User.name == driver) | (User.username == driver)).first()
                if user_obj:
                    driver_username = user_obj.username
            except Exception:
                pass
        if not driver_username:
            driver_username = driver

        if os.environ.get('DATABASE_URL') and driver_username:
            try:
                active_job = DriverJob.query.filter_by(
                    driver_username=driver_username, status='Pending'
                ).order_by(DriverJob.queue_position).first()
                if active_job:
                    customer = active_job.customer
                    action = active_job.action
            except Exception:
                pass
    
        for uid in cylinders:
            uid = uid.strip()
            uid = normalize_gas_bank_uid(uid) if is_gas_bank(uid) else uid.upper()
            if uid:
                cust_val = customer if action in ['Delivery', 'Collection'] else ''
                parsed_scans.append({
                    'uid': uid,
                    'action': action,
                    'cust_val': cust_val
                })

    return process_cylinder_action(parsed_scans, driver_username, source='qr')

@app.route('/manager')
def manager():
    wb    = load_workbook('data.xlsx')
    ws    = wb['Scan_Log']
    scans = list(ws.iter_rows(min_row=2, values_only=True))
    scans.reverse()
    return render_template('manager.html', scans=scans)

@app.route('/customers')
def customers():
    wb        = load_workbook('data.xlsx')
    ws        = wb['Customers']
    customers = list(ws.iter_rows(min_row=2, values_only=True))
    return render_template('customers.html', customers=customers)

@app.route('/add_customer', methods=['POST'])
def add_customer():
    customer = request.form['customer']
    email    = request.form['email']
    phone    = request.form['phone']
    wb       = load_workbook('data.xlsx')
    ws       = wb['Customers']
    ws.append([customer, email, phone])
    wb.save('data.xlsx')
    return redirect('/customers')


# ================================================================
#  INVENTORY & BULK TANKS ROUTES
# ================================================================

@app.route('/admin/daily-dispatch')
@app.route('/admin/daily_dispatch')
@app.route('/admin/inventory')
@admin_required
def admin_inventory():
    selected_date = request.args.get('date', '')
    parsed = parse_date(selected_date) if selected_date else date.today()
    target_date_str = parsed.strftime('%d-%m-%Y')
    target_date_iso = parsed.strftime('%Y-%m-%d')
    
    t1 = calculate_table1_filled_inventory()
    t2 = calculate_table2_bulk_inventory(target_date_str)
    dispatch_report = calculate_daily_dispatch_report(target_date_str)
    
    hydro_alerts = [c for c in merge_cylinder_data() if c.get('hydro_badge') in ('Overdue', 'Due Soon')]
    hydro_alerts.sort(key=lambda x: parse_date(x.get('next_hydro_due')) or date.max)
    
    return render_template('inventory.html',
        user=session['user'],
        target_date=target_date_str,
        target_date_iso=target_date_iso,
        t1=t1,
        t2=t2,
        dispatch_report=dispatch_report,
        hydro_alerts=hydro_alerts
    )

@app.route('/admin/tanks/update', methods=['POST'])
@admin_required
def admin_tanks_update():
    target_date = request.form.get('date', date.today().strftime('%d-%m-%Y'))
    
    gases = ['Argon', 'CO2', 'N2', 'Oxygen']
    success = True
    for g in gases:
        opening = request.form.get(f'{g}_opening', '0').strip() or '0'
        capacity = request.form.get(f'{g}_capacity', '0').strip() or '0'
        dead_volume = request.form.get(f'{g}_dead', '0').strip() or '0'
        unit = 'KG' if g == 'CO2' else 'Cum'
        
        ok = update_tank_opening_stock(target_date, g, opening, capacity, dead_volume, unit)
        if not ok:
            success = False
            
    if success:
        clear_cache()
        return redirect(f'/admin/inventory?date={target_date}')
    else:
        return "Error updating some tank levels. Please verify your sheets connection.", 500

@app.route('/admin/inventory/export/excel')
@admin_required
def export_excel():
    target_date = request.args.get('date', date.today().strftime('%d-%m-%Y'))
    
    t1 = calculate_table1_filled_inventory()
    t2 = calculate_table2_bulk_inventory(target_date)
    dr = calculate_daily_dispatch_report(target_date)
    
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    
    wb = Workbook()
    
    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Tab 1: Inventory Report ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
    ws1 = wb.active
    ws1.title = "Inventory Report"
    ws1.views.sheetView[0].showGridLines = True
    
    title_font = Font(name='Arial', size=16, bold=True, color='0F6E56')
    header_font = Font(name='Arial', size=11, bold=True, color='FFFFFF')
    sub_font = Font(name='Arial', size=11, bold=True, color='0F6E56')
    normal_font = Font(name='Arial', size=11)
    bold_font = Font(name='Arial', size=11, bold=True)
    
    green_fill = PatternFill(start_color='0F6E56', end_color='0F6E56', fill_type='solid')
    yellow_fill = PatternFill(start_color='FFFFCC', end_color='FFFFCC', fill_type='solid')
    orange_fill = PatternFill(start_color='C25E3B', end_color='C25E3B', fill_type='solid')
    gray_fill = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')
    
    border_thin = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )
    
    ws1['A1'] = "Daily Dispatch & Tank Status Report"
    ws1['A1'].font = title_font
    ws1['A2'] = f"Report Date: {target_date}"
    ws1['A2'].font = Font(name='Arial', size=11, italic=True)
    
    ws1['A4'] = "Cyl Status Dispatch Stock (Filled Cylinder Inventory)"
    ws1['A4'].font = sub_font
    
    t1_headers = ["Product", "Full Feeling Cyl", "Gas per Cyl", "Total Gas", "Unit"]
    for col_idx, h in enumerate(t1_headers, 1):
        cell = ws1.cell(row=5, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = green_fill
        cell.alignment = Alignment(horizontal='center')
        
    row_idx = 6
    for row in t1['rows']:
        ws1.cell(row=row_idx, column=1, value=row['name']).font = normal_font
        ws1.cell(row=row_idx, column=2, value=row['filled_count']).font = normal_font
        ws1.cell(row=row_idx, column=3, value=row['gas_per_cyl']).font = normal_font
        ws1.cell(row=row_idx, column=4, value=row['total_gas']).font = normal_font
        ws1.cell(row=row_idx, column=5, value=row['unit']).font = normal_font
        
        for col_idx in range(1, 6):
            ws1.cell(row=row_idx, column=col_idx).border = border_thin
            
        row_idx += 1
        
    total_cell = ws1.cell(row=row_idx, column=1, value="TOTAL FILLED")
    total_cell.font = bold_font
    total_cell.fill = yellow_fill
    
    cnt_cell = ws1.cell(row=row_idx, column=2, value=t1['total_filled'])
    cnt_cell.font = bold_font
    cnt_cell.fill = yellow_fill
    ws1.cell(row=row_idx, column=3, value="").fill = yellow_fill
    
    gas_tot_cell = ws1.cell(row=row_idx, column=4, value=f"{t1['total_cum']} Cum + {t1['total_kg']} KG")
    gas_tot_cell.font = bold_font
    gas_tot_cell.fill = yellow_fill
    
    ws1.cell(row=row_idx, column=5, value="Mixed").font = bold_font
    ws1.cell(row=row_idx, column=5).fill = yellow_fill
    
    for col_idx in range(1, 6):
        ws1.cell(row=row_idx, column=col_idx).border = border_thin
        
    row_idx += 3
    
    ws1.cell(row=row_idx, column=1, value="Total USED Stock (Bulk Tank Gas Inventory)").font = sub_font
    row_idx += 1
    
    t2_headers = ["Gas", "Opening Stock", "Used Today", "Closing Stock", "Fleet Size", "Usable Stock", "Unit"]
    for col_idx, h in enumerate(t2_headers, 1):
        cell = ws1.cell(row=row_idx, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = orange_fill
        cell.alignment = Alignment(horizontal='center')
        
    row_idx += 1
    for row in t2:
        ws1.cell(row=row_idx, column=1, value=row['gas']).font = normal_font
        ws1.cell(row=row_idx, column=2, value=row['opening']).font = normal_font
        ws1.cell(row=row_idx, column=3, value=row['used_today']).font = normal_font
        ws1.cell(row=row_idx, column=4, value=row['closing']).font = normal_font
        ws1.cell(row=row_idx, column=5, value=row['fleet']).font = normal_font
        ws1.cell(row=row_idx, column=6, value=row['usable']).font = normal_font
        ws1.cell(row=row_idx, column=7, value=row['unit']).font = normal_font
        
        for col_idx in range(1, 8):
            ws1.cell(row=row_idx, column=col_idx).border = border_thin
            
        row_idx += 1
        
    for col in ws1.columns:
        max_len = max(len(str(cell.value or '')) for cell in col)
        col_letter = col[0].column_letter
        ws1.column_dimensions[col_letter].width = max(max_len + 3, 12)
        
    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Tab 2: Dispatch Report ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
    ws2 = wb.create_sheet(title="Dispatch Report")
    ws2.views.sheetView[0].showGridLines = True
    
    def style_range(ws, cell_range, font=None, fill=None, border=None, alignment=None):
        for row in ws[cell_range]:
            for cell in row:
                if font: cell.font = font
                if fill: cell.fill = fill
                if border: cell.border = border
                if alignment: cell.alignment = alignment
                
    ws2['A1'] = "Daily Dispatch Report"
    ws2['A1'].font = title_font
    ws2['A2'] = f"Report Date: {target_date}"
    ws2['A2'].font = Font(name='Arial', size=11, italic=True)
    
    ws2.merge_cells('A4:A5')
    ws2['A4'] = "Today Dispatch & Empty Collection Party Name"
    ws2['A4'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws2['A4'].font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    ws2['A4'].fill = green_fill
    
    ws2.merge_cells('B4:I4')
    ws2['B4'] = "Today Dispatch Cyld."
    ws2['B4'].alignment = Alignment(horizontal='center', vertical='center')
    ws2['B4'].font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    ws2['B4'].fill = green_fill
    
    ws2.merge_cells('J4:Q4')
    ws2['J4'] = "Today Empty Collection Cyld."
    ws2['J4'].alignment = Alignment(horizontal='center', vertical='center')
    ws2['J4'].font = Font(name='Arial', size=10, bold=True, color='FFFFFF')
    ws2['J4'].fill = green_fill
    
    cols = ['ACM', 'ARG', 'CO2', 'N2', 'Oxy', 'Helium', 'DA', 'Dura']
    for idx, col_name in enumerate(cols):
        c1 = ws2.cell(row=5, column=2 + idx, value=col_name)
        c1.font = Font(name='Arial', size=9, bold=True, color='FFFFFF')
        c1.fill = green_fill
        c1.alignment = Alignment(horizontal='center')
        
        c2 = ws2.cell(row=5, column=10 + idx, value=col_name)
        c2.font = Font(name='Arial', size=9, bold=True, color='FFFFFF')
        c2.fill = green_fill
        c2.alignment = Alignment(horizontal='center')
        
    for r_idx in (4, 5):
        for c_idx in range(1, 18):
            ws2.cell(row=r_idx, column=c_idx).border = border_thin
            
    row_idx = 6
    if dr.get('company_rows'):
        for row in dr['company_rows']:
            ws2.cell(row=row_idx, column=1, value=row['customer']).font = normal_font
            for col_idx, k in enumerate(cols):
                v1 = row['dispatch'][k]
                ws2.cell(row=row_idx, column=2 + col_idx, value=v1 if v1 != 0 else '').font = normal_font
                ws2.cell(row=row_idx, column=2 + col_idx).alignment = Alignment(horizontal='center')
                
                v2 = row['collection'][k]
                ws2.cell(row=row_idx, column=10 + col_idx, value=v2 if v2 != 0 else '').font = normal_font
                ws2.cell(row=row_idx, column=10 + col_idx).alignment = Alignment(horizontal='center')
            for c_idx in range(1, 18):
                ws2.cell(row=row_idx, column=c_idx).border = border_thin
            row_idx += 1
            
    c_tot_cell = ws2.cell(row=row_idx, column=1, value="Dispatch Cyld")
    c_tot_cell.font = bold_font
    c_tot_cell.fill = yellow_fill
    
    comp_t = dr.get('company_totals', {'dispatch': {}, 'collection': {}, 'dispatch_total': 0, 'collection_total': 0})
    for col_idx, k in enumerate(cols):
        v1 = comp_t['dispatch'].get(k, 0)
        ws2.cell(row=row_idx, column=2 + col_idx, value=v1 if v1 != 0 else '').font = bold_font
        ws2.cell(row=row_idx, column=2 + col_idx).fill = yellow_fill
        ws2.cell(row=row_idx, column=2 + col_idx).alignment = Alignment(horizontal='center')
        
        v2 = comp_t['collection'].get(k, 0)
        ws2.cell(row=row_idx, column=10 + col_idx, value=v2 if v2 != 0 else '').font = bold_font
        ws2.cell(row=row_idx, column=10 + col_idx).fill = yellow_fill
        ws2.cell(row=row_idx, column=10 + col_idx).alignment = Alignment(horizontal='center')
        
    for c_idx in range(1, 18):
        ws2.cell(row=row_idx, column=c_idx).border = border_thin
    row_idx += 1
    
    ws2.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=9)
    ws2.cell(row=row_idx, column=1, value=f"Today Dispatch Cyld: {comp_t['dispatch_total']}").font = bold_font
    ws2.cell(row=row_idx, column=1).alignment = Alignment(horizontal='center')
    style_range(ws2, f'A{row_idx}:I{row_idx}', fill=yellow_fill)
    
    ws2.merge_cells(start_row=row_idx, start_column=10, end_row=row_idx, end_column=17)
    ws2.cell(row=row_idx, column=10, value=f"Today Empty Collection Cyld: {comp_t['collection_total']}").font = bold_font
    ws2.cell(row=row_idx, column=10).alignment = Alignment(horizontal='center')
    style_range(ws2, f'J{row_idx}:Q{row_idx}', fill=yellow_fill)
    
    for c_idx in range(1, 18):
        ws2.cell(row=row_idx, column=c_idx).border = border_thin
    row_idx += 1
    
    # Party Header Row
    header_party_row = row_idx
    ws2.merge_cells(start_row=header_party_row, start_column=1, end_row=header_party_row, end_column=9)
    ws2.cell(row=header_party_row, column=1, value="Party Name & Today Dispatch Party Cyld").font = bold_font
    style_range(ws2, f'A{header_party_row}:I{header_party_row}', fill=gray_fill)
    
    ws2.merge_cells(start_row=header_party_row, start_column=10, end_row=header_party_row, end_column=17)
    ws2.cell(row=header_party_row, column=10, value="").fill = gray_fill
    
    for c_idx in range(1, 18):
        ws2.cell(row=header_party_row, column=c_idx).border = border_thin
    row_idx += 1
    
    if dr.get('party_rows'):
        for row in dr['party_rows']:
            ws2.cell(row=row_idx, column=1, value=row['customer']).font = normal_font
            for col_idx, k in enumerate(cols):
                v1 = row['dispatch'][k]
                ws2.cell(row=row_idx, column=2 + col_idx, value=v1 if v1 != 0 else '').font = normal_font
                ws2.cell(row=row_idx, column=2 + col_idx).alignment = Alignment(horizontal='center')
                
                v2 = row['collection'][k]
                ws2.cell(row=row_idx, column=10 + col_idx, value=v2 if v2 != 0 else '').font = normal_font
                ws2.cell(row=row_idx, column=10 + col_idx).alignment = Alignment(horizontal='center')
            for c_idx in range(1, 18):
                ws2.cell(row=row_idx, column=c_idx).border = border_thin
            row_idx += 1
            
    p_tot_cell = ws2.cell(row=row_idx, column=1, value="Total")
    p_tot_cell.font = bold_font
    p_tot_cell.fill = gray_fill
    
    party_t = dr.get('party_totals', {'dispatch': {}, 'collection': {}, 'dispatch_total': 0, 'collection_total': 0})
    for col_idx, k in enumerate(cols):
        v1 = party_t['dispatch'].get(k, 0)
        ws2.cell(row=row_idx, column=2 + col_idx, value=v1 if v1 != 0 else '').font = bold_font
        ws2.cell(row=row_idx, column=2 + col_idx).fill = gray_fill
        ws2.cell(row=row_idx, column=2 + col_idx).alignment = Alignment(horizontal='center')
        
        v2 = party_t['collection'].get(k, 0)
        ws2.cell(row=row_idx, column=10 + col_idx, value=v2 if v2 != 0 else '').font = bold_font
        ws2.cell(row=row_idx, column=10 + col_idx).fill = gray_fill
        ws2.cell(row=row_idx, column=10 + col_idx).alignment = Alignment(horizontal='center')
        
    for c_idx in range(1, 18):
        ws2.cell(row=row_idx, column=c_idx).border = border_thin
    row_idx += 1
    
    ws2.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=9)
    ws2.cell(row=row_idx, column=1, value=f"Today Party Cyld Dispatch Total: {party_t['dispatch_total']}").font = bold_font
    ws2.cell(row=row_idx, column=1).alignment = Alignment(horizontal='center')
    style_range(ws2, f'A{row_idx}:I{row_idx}', fill=yellow_fill)
    
    ws2.merge_cells(start_row=row_idx, start_column=10, end_row=row_idx, end_column=17)
    ws2.cell(row=row_idx, column=10, value=f"Today Party Cyld Collection Total: {party_t['collection_total']}").font = bold_font
    ws2.cell(row=row_idx, column=10).alignment = Alignment(horizontal='center')
    style_range(ws2, f'J{row_idx}:Q{row_idx}', fill=yellow_fill)
    
    for c_idx in range(1, 18):
        ws2.cell(row=row_idx, column=c_idx).border = border_thin
    row_idx += 1
    
    # Grand Totals
    grand_t = dr.get('grand_totals', {'dispatch_total': 0, 'collection_total': 0})
    ws2.merge_cells(start_row=row_idx, start_column=1, end_row=row_idx, end_column=9)
    ws2.cell(row=row_idx, column=1, value=f"Today Total Dispatch Cylinders: {grand_t['dispatch_total']}").font = Font(name='Arial', size=11, bold=True)
    ws2.cell(row=row_idx, column=1).alignment = Alignment(horizontal='center')
    style_range(ws2, f'A{row_idx}:I{row_idx}', fill=orange_fill)
    
    ws2.merge_cells(start_row=row_idx, start_column=10, end_row=row_idx, end_column=17)
    ws2.cell(row=row_idx, column=10, value=f"Today Total Collection Cylinders: {grand_t['collection_total']}").font = Font(name='Arial', size=11, bold=True)
    ws2.cell(row=row_idx, column=10).alignment = Alignment(horizontal='center')
    style_range(ws2, f'J{row_idx}:Q{row_idx}', fill=orange_fill)
    
    border_double = Border(
        top=Side(style='medium', color='000000'),
        bottom=Side(style='double', color='000000'),
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD')
    )
    for c_idx in range(1, 18):
        ws2.cell(row=row_idx, column=c_idx).border = border_double
        
    ws2.column_dimensions['A'].width = 32
    for c_letter in ['B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q']:
        ws2.column_dimensions[c_letter].width = 8
        
    from io import BytesIO
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    
    filename = f"Inventory_Report_{target_date}.xlsx"
    from flask import send_file
    return send_file(out, as_attachment=True, download_name=filename, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route('/admin/inventory/export/pdf')
@admin_required
def export_pdf():
    target_date = request.args.get('date', date.today().strftime('%d-%m-%Y'))
    
    t1 = calculate_table1_filled_inventory()
    t2 = calculate_table2_bulk_inventory(target_date)
    dr = calculate_daily_dispatch_report(target_date)
    
    from io import BytesIO
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import letter
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    
    buffer = BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=letter, rightMargin=36, leftMargin=36, topMargin=36, bottomMargin=36)
    story = []
    
    styles = getSampleStyleSheet()
    primary_color = colors.HexColor('#0F6E56')
    dark_text = colors.HexColor('#2C2C2A')
    orange_color = colors.HexColor('#C25E3B')
    
    title_style = ParagraphStyle(
        'DocTitle',
        parent=styles['Heading1'],
        fontName='Helvetica-Bold',
        fontSize=18,
        textColor=primary_color,
        spaceAfter=4
    )
    subtitle_style = ParagraphStyle(
        'DocSubTitle',
        parent=styles['Normal'],
        fontName='Helvetica-Oblique',
        fontSize=10,
        textColor=dark_text,
        spaceAfter=12
    )
    section_style = ParagraphStyle(
        'SectionHeader',
        parent=styles['Heading2'],
        fontName='Helvetica-Bold',
        fontSize=12,
        textColor=primary_color,
        spaceBefore=10,
        spaceAfter=6
    )
    
    # Page 1: Stock Status & Bulk Tanks
    story.append(Paragraph("Cylinder Tracker ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Daily Inventory & Tanks Report", title_style))
    story.append(Paragraph(f"Report Generated for Date: {target_date}", subtitle_style))
    
    story.append(Paragraph("Cyl Status Dispatch Stock (Filled Cylinder Inventory)", section_style))
    
    t1_data = [["Product", "Full Feeling Cyl", "Gas/Cyl", "Total Gas", "Unit"]]
    for row in t1['rows']:
        t1_data.append([
            row['name'],
            str(row['filled_count']),
            f"{row['gas_per_cyl']:.4f}".rstrip('0').rstrip('.'),
            f"{row['total_gas']:.4f}".rstrip('0').rstrip('.'),
            row['unit']
        ])
    t1_data.append([
        "TOTAL FILLED",
        str(t1['total_filled']),
        "",
        f"{t1['total_cum']} Cum + {t1['total_kg']} KG",
        "Mixed"
    ])
    
    table1 = Table(t1_data, colWidths=[150, 100, 100, 120, 60])
    table1.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), primary_color),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 9),
        ('ALIGN', (0,0), (-1,0), 'CENTER'),
        ('BOTTOMPADDING', (0,0), (-1,0), 5),
        ('TOPPADDING', (0,0), (-1,0), 5),
        ('ALIGN', (1,1), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,1), (-1,-2), 'Helvetica'),
        ('FONTSIZE', (0,1), (-1,-2), 9),
        ('GRID', (0,0), (-1,-2), 0.5, colors.lightgrey),
        ('BACKGROUND', (0,-1), (-1,-1), colors.HexColor('#FFFFCC')),
        ('FONTNAME', (0,-1), (-1,-1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,-1), (-1,-1), 9),
        ('GRID', (0,-1), (-1,-1), 0.5, colors.HexColor('#CCCCCC')),
        ('TOPPADDING', (0,-1), (-1,-1), 5),
        ('BOTTOMPADDING', (0,-1), (-1,-1), 5),
    ]))
    story.append(table1)
    
    story.append(Spacer(1, 15))
    
    story.append(Paragraph("Total USED Stock (Bulk Tank Gas Inventory)", section_style))
    
    t2_data = [["Gas", "Opening Stock", "Used Today", "Closing Stock", "Fleet Size", "Usable Stock", "Unit"]]
    for row in t2:
        t2_data.append([
            row['gas'],
            f"{row['opening']:.2f}",
            f"{row['used_today']:.2f}",
            f"{row['closing']:.2f}",
            str(row['fleet']),
            f"{row['usable']:.2f}",
            row['unit']
        ])
        
    table2 = Table(t2_data, colWidths=[90, 85, 75, 85, 65, 85, 45])
    table2.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), orange_color),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 9),
        ('ALIGN', (0,0), (-1,0), 'CENTER'),
        ('BOTTOMPADDING', (0,0), (-1,0), 5),
        ('TOPPADDING', (0,0), (-1,0), 5),
        ('ALIGN', (1,1), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,1), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,1), (-1,-1), 9),
        ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
        ('ROWBACKGROUNDS', (0,1), (-1,-1), [colors.white, colors.HexColor('#FAF5F3')])
    ]))
    story.append(table2)
    
    # Page 2: Daily Dispatch Report Matrix
    story.append(PageBreak())
    story.append(Paragraph("Cylinder Tracker ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â Daily Dispatch Report", title_style))
    story.append(Paragraph(f"Report Generated for Date: {target_date}", subtitle_style))
    story.append(Paragraph("Today Dispatch & Empty Collection Party-wise Matrix", section_style))
    
    dp_data = []
    dp_data.append(["Today Dispatch & Empty Collection Party Name", "Today Dispatch Cyld.", "", "", "", "", "", "", "", "Today Empty Collection Cyld.", "", "", "", "", "", "", ""])
    dp_data.append(["", "ACM", "ARG", "CO2", "N2", "Oxy", "Hel", "DA", "Dur", "ACM", "ARG", "CO2", "N2", "Oxy", "Hel", "DA", "Dur"])
    
    cols = ['ACM', 'ARG', 'CO2', 'N2', 'Oxy', 'Helium', 'DA', 'Dura']
    
    # 1. Company Rows
    if dr.get('company_rows'):
        for r in dr['company_rows']:
            dp_data.append([
                r['customer'],
                str(r['dispatch']['ACM'] or ''),
                str(r['dispatch']['ARG'] or ''),
                str(r['dispatch']['CO2'] or ''),
                str(r['dispatch']['N2'] or ''),
                str(r['dispatch']['Oxy'] or ''),
                str(r['dispatch']['Helium'] or ''),
                str(r['dispatch']['DA'] or ''),
                str(r['dispatch']['Dura'] or ''),
                str(r['collection']['ACM'] or ''),
                str(r['collection']['ARG'] or ''),
                str(r['collection']['CO2'] or ''),
                str(r['collection']['N2'] or ''),
                str(r['collection']['Oxy'] or ''),
                str(r['collection']['Helium'] or ''),
                str(r['collection']['DA'] or ''),
                str(r['collection']['Dura'] or '')
            ])
            
    comp_t = dr.get('company_totals', {'dispatch': {}, 'collection': {}, 'dispatch_total': 0, 'collection_total': 0})
    dp_data.append([
        "Dispatch Cyld",
        str(comp_t['dispatch'].get('ACM', '') or ''),
        str(comp_t['dispatch'].get('ARG', '') or ''),
        str(comp_t['dispatch'].get('CO2', '') or ''),
        str(comp_t['dispatch'].get('N2', '') or ''),
        str(comp_t['dispatch'].get('Oxy', '') or ''),
        str(comp_t['dispatch'].get('Helium', '') or ''),
        str(comp_t['dispatch'].get('DA', '') or ''),
        str(comp_t['dispatch'].get('Dura', '') or ''),
        str(comp_t['collection'].get('ACM', '') or ''),
        str(comp_t['collection'].get('ARG', '') or ''),
        str(comp_t['collection'].get('CO2', '') or ''),
        str(comp_t['collection'].get('N2', '') or ''),
        str(comp_t['collection'].get('Oxy', '') or ''),
        str(comp_t['collection'].get('Helium', '') or ''),
        str(comp_t['collection'].get('DA', '') or ''),
        str(comp_t['collection'].get('Dura', '') or '')
    ])
    
    dp_data.append([
        f"Today Dispatch Cyld: {comp_t['dispatch_total']}", "", "", "", "", "", "", "", "",
        f"Today Empty Collection Cyld: {comp_t['collection_total']}", "", "", "", "", "", "", ""
    ])
    
    # Party Header Row
    dp_data.append(["Party Name & Today Dispatch Party Cyld", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "", ""])
    
    # 2. Party Rows
    if dr.get('party_rows'):
        for r in dr['party_rows']:
            dp_data.append([
                r['customer'],
                str(r['dispatch']['ACM'] or ''),
                str(r['dispatch']['ARG'] or ''),
                str(r['dispatch']['CO2'] or ''),
                str(r['dispatch']['N2'] or ''),
                str(r['dispatch']['Oxy'] or ''),
                str(r['dispatch']['Helium'] or ''),
                str(r['dispatch']['DA'] or ''),
                str(r['dispatch']['Dura'] or ''),
                str(r['collection']['ACM'] or ''),
                str(r['collection']['ARG'] or ''),
                str(r['collection']['CO2'] or ''),
                str(r['collection']['N2'] or ''),
                str(r['collection']['Oxy'] or ''),
                str(r['collection']['Helium'] or ''),
                str(r['collection']['DA'] or ''),
                str(r['collection']['Dura'] or '')
            ])
            
    party_t = dr.get('party_totals', {'dispatch': {}, 'collection': {}, 'dispatch_total': 0, 'collection_total': 0})
    dp_data.append([
        "Total",
        str(party_t['dispatch'].get('ACM', '') or ''),
        str(party_t['dispatch'].get('ARG', '') or ''),
        str(party_t['dispatch'].get('CO2', '') or ''),
        str(party_t['dispatch'].get('N2', '') or ''),
        str(party_t['dispatch'].get('Oxy', '') or ''),
        str(party_t['dispatch'].get('Helium', '') or ''),
        str(party_t['dispatch'].get('DA', '') or ''),
        str(party_t['dispatch'].get('Dura', '') or ''),
        str(party_t['collection'].get('ACM', '') or ''),
        str(party_t['collection'].get('ARG', '') or ''),
        str(party_t['collection'].get('CO2', '') or ''),
        str(party_t['collection'].get('N2', '') or ''),
        str(party_t['collection'].get('Oxy', '') or ''),
        str(party_t['collection'].get('Helium', '') or ''),
        str(party_t['collection'].get('DA', '') or ''),
        str(party_t['collection'].get('Dura', '') or '')
    ])
    
    dp_data.append([
        f"Today Party Cyld Dispatch Total: {party_t['dispatch_total']}", "", "", "", "", "", "", "", "",
        f"Today Party Cyld Collection Total: {party_t['collection_total']}", "", "", "", "", "", "", ""
    ])
    
    # Grand Totals
    grand_t = dr.get('grand_totals', {'dispatch_total': 0, 'collection_total': 0})
    dp_data.append([
        f"Today Total Dispatch Cylinders: {grand_t['dispatch_total']}", "", "", "", "", "", "", "", "",
        f"Today Total Collection Cylinders: {grand_t['collection_total']}", "", "", "", "", "", "", ""
    ])
    
    col_widths = [124] + [26] * 16
    
    comp_len = len(dr.get('company_rows', []))
    party_len = len(dr.get('party_rows', []))
    
    comp_sub_idx = 2 + comp_len
    comp_tot_idx = 3 + comp_len
    party_head_idx = 4 + comp_len
    party_sub_idx = 5 + comp_len + party_len
    party_tot_idx = 6 + comp_len + party_len
    grand_tot_idx = 7 + comp_len + party_len
    
    t_style = [
        ('SPAN', (0,0), (0,1)),
        ('SPAN', (1,0), (8,0)),
        ('SPAN', (9,0), (16,0)),
        ('BACKGROUND', (0,0), (-1,1), primary_color),
        ('TEXTCOLOR', (0,0), (-1,1), colors.white),
        ('FONTNAME', (0,0), (-1,1), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,1), 8),
        ('ALIGN', (0,0), (-1,1), 'CENTER'),
        ('VALIGN', (0,0), (-1,1), 'MIDDLE'),
        ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
        ('ALIGN', (1,2), (-1,-1), 'CENTER'),
        ('FONTNAME', (0,2), (-1,-1), 'Helvetica'),
        ('FONTSIZE', (0,2), (-1,-1), 7.5),
        ('VALIGN', (0,2), (-1,-1), 'MIDDLE'),
        
        ('SPAN', (0, comp_tot_idx), (8, comp_tot_idx)),
        ('SPAN', (9, comp_tot_idx), (16, comp_tot_idx)),
        ('SPAN', (0, party_head_idx), (8, party_head_idx)),
        ('SPAN', (9, party_head_idx), (16, party_head_idx)),
        ('SPAN', (0, party_tot_idx), (8, party_tot_idx)),
        ('SPAN', (9, party_tot_idx), (16, party_tot_idx)),
        ('SPAN', (0, grand_tot_idx), (8, grand_tot_idx)),
        ('SPAN', (9, grand_tot_idx), (16, grand_tot_idx)),
        
        ('BACKGROUND', (0, comp_sub_idx), (-1, comp_sub_idx), colors.HexColor('#FFFFCC')),
        ('FONTNAME', (0, comp_sub_idx), (-1, comp_sub_idx), 'Helvetica-Bold'),
        
        ('BACKGROUND', (0, comp_tot_idx), (-1, comp_tot_idx), colors.HexColor('#FFFF99')),
        ('FONTNAME', (0, comp_tot_idx), (-1, comp_tot_idx), 'Helvetica-Bold'),
        ('ALIGN', (0, comp_tot_idx), (-1, comp_tot_idx), 'CENTER'),
        
        ('BACKGROUND', (0, party_head_idx), (-1, party_head_idx), colors.HexColor('#F0F0F0')),
        ('FONTNAME', (0, party_head_idx), (-1, party_head_idx), 'Helvetica-Bold'),
        ('ALIGN', (0, party_head_idx), (-1, party_head_idx), 'CENTER'),
        
        ('BACKGROUND', (0, party_sub_idx), (-1, party_sub_idx), colors.HexColor('#EAEAEA')),
        ('FONTNAME', (0, party_sub_idx), (-1, party_sub_idx), 'Helvetica-Bold'),
        
        ('BACKGROUND', (0, party_tot_idx), (-1, party_tot_idx), colors.HexColor('#FFFF99')),
        ('FONTNAME', (0, party_tot_idx), (-1, party_tot_idx), 'Helvetica-Bold'),
        ('ALIGN', (0, party_tot_idx), (-1, party_tot_idx), 'CENTER'),
        
        ('BACKGROUND', (0, grand_tot_idx), (-1, grand_tot_idx), colors.HexColor('#FFE6CC')),
        ('FONTNAME', (0, grand_tot_idx), (-1, grand_tot_idx), 'Helvetica-Bold'),
        ('FONTSIZE', (0, grand_tot_idx), (-1, grand_tot_idx), 8),
        ('ALIGN', (0, grand_tot_idx), (-1, grand_tot_idx), 'CENTER'),
    ]
    
    table_dispatch = Table(dp_data, colWidths=col_widths)
    table_dispatch.setStyle(TableStyle(t_style))
    story.append(table_dispatch)
    
    doc.build(story)
    buffer.seek(0)
    
    filename = f"Inventory_Report_{target_date}.pdf"
    from flask import send_file
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype="application/pdf")
def start_scheduler():
    from sync import sync_db_to_sheets
    scheduler = BackgroundScheduler(daemon=True)
    def run_sync():
        with app.app_context():
            try:
                sync_db_to_sheets(doc)
            except Exception as e:
                print("Scheduler DBÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢Sheets sync error:", e)
    # Mirror DB ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ Sheets every 5 minutes
    scheduler.add_job(run_sync, 'interval', minutes=5)
    scheduler.start()
    print("Background DBÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢Sheets scheduler started successfully.")

# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Admin Scanning (Internal Logs) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/scanner')
@admin_required
def admin_scanner_page():
    ensure_customer_columns()
    all_customers = [c['name'] for c in get_all_customer_info() if c['name']]
    products = get_products_config()
    product_options = []
    seen_keys = set()
    for p in products:
        g = (p.get('gas_type') or '').strip().upper()
        c_type = (p.get('cylinder_type') or 'Standard').strip().capitalize()
        name = (p.get('name') or g).strip()
        key = (g, c_type)
        if g and key not in seen_keys:
            seen_keys.add(key)
            product_options.append({
                'value': g,
                'gas_type': g,
                'cylinder_type': c_type,
                'label': name if (c_type.lower() in name.lower() or c_type == 'Standard') else f"{name} ({c_type})"
            })
    return render_template('admin_scanner.html', customers=sorted(list(set(all_customers))), products=product_options)

@app.route('/admin/scanner/logs')
@admin_required
def admin_scanner_logs():
    logs = []
    if os.environ.get('DATABASE_URL'):
        from models import AdminScanLog
        from datetime import datetime
        db_logs = AdminScanLog.query.order_by(AdminScanLog.id.desc()).all()
        now = datetime.now()
        for log in db_logs:
            log_dict = log.to_dict()
            try:
                log_date = datetime.strptime(log.scan_date, '%d-%m-%Y')
                log_dict['days_outstanding'] = (now - log_date).days
            except:
                pass
            logs.append(log_dict)
    return render_template('admin_scan_logs.html', logs=logs)

@app.route('/admin/scanner/logs/<int:log_id>/delete', methods=['POST'])
@admin_required
def admin_scanner_logs_delete(log_id):
    if not os.environ.get('DATABASE_URL'):
        flash("Delete requires database.", "error")
        return redirect(url_for('admin_scanner_logs'))
        
    from models import AdminScanLog
    log = AdminScanLog.query.get_or_404(log_id)
    try:
        db.session.delete(log)
        db.session.commit()
        clear_cache()
        flash("Scan log deleted successfully.", "success")
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'log_id': log_id})
    except Exception as e:
        db.session.rollback()
        flash("Error deleting log: Failed, please try again.", "error")
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
    return redirect(url_for('admin_scanner_logs'))

@app.route('/admin/scanner/logs/bulk_delete', methods=['POST'])
@admin_required
def admin_scanner_logs_bulk_delete():
    data = request.json
    log_ids = data.get('log_ids', [])
    if not log_ids:
        return jsonify({'success': False, 'error': 'No logs selected'})
        
    if not os.environ.get('DATABASE_URL'):
        return jsonify({'success': False, 'error': 'Database required'})
        
    from models import AdminScanLog
    try:
        AdminScanLog.query.filter(AdminScanLog.id.in_(log_ids)).delete(synchronize_session=False)
        db.session.commit()
        clear_cache()
        return jsonify({'success': True, 'message': f'Deleted {len(log_ids)} logs'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': 'Failed, please try again.'})

def generate_accounts_batch_ref(d_str, now_dt):
    """Generate a collision-free sequential batch reference ACCT-YYYYMMDD-XXX."""
    today_compact = now_dt.strftime('%Y%m%d')
    prefix = f'ACCT-{today_compact}-'
    try:
        existing_batches = AccountsBatch.query.filter(
            AccountsBatch.batch_ref.like(f'{prefix}%')
        ).all()
        max_seq = 0
        for b in existing_batches:
            ref = (b.batch_ref or '').strip()
            if ref.startswith(prefix):
                suffix = ref[len(prefix):]
                try:
                    num = int(suffix)
                    if num > max_seq:
                        max_seq = num
                except (ValueError, TypeError):
                    pass
        candidate_seq = max_seq + 1
        while AccountsBatch.query.filter_by(batch_ref=f'{prefix}{candidate_seq:03d}').first():
            candidate_seq += 1
        return f'{prefix}{candidate_seq:03d}'
    except Exception as e:
        print(f"[accounts] Error generating batch_ref: {e}")
        return f'ACCT-{today_compact}-{now_dt.strftime("%H%M%S")}'

@app.route('/admin/scanner/submit', methods=['POST'])
@admin_required
def admin_scanner_submit():
    data = request.json or {}
    action = data.get('action')
    customer = (data.get('customer') or '').strip()
    selected_gas = (data.get('gas_type') or '').strip().upper()
    selected_cyl_type = (data.get('cylinder_type') or 'Standard').strip().capitalize()
    uids = [normalize_gas_bank_uid(u) if is_gas_bank(u) else u.strip().upper()
            for u in data.get('uids', []) if u.strip()]
    is_party = (action == 'Party Refill')
    req_count = int(data.get('count') or len(uids) or 0)

    if not action:
        return jsonify({'error': 'Missing required field: action is required.'}), 400

    if is_party:
        if not customer:
            return jsonify({'error': 'Party/Customer name is required for Party Refill.'}), 400
        if not selected_gas:
            return jsonify({'error': 'Product / Gas Type is required for Party Refill.'}), 400
        if req_count <= 0 and not uids:
            return jsonify({'error': 'Cylinder count must be at least 1.'}), 400
    elif not uids:
        return jsonify({'error': 'No cylinder UIDs provided.'}), 400

    admin_name = session.get('user', {}).get('name', 'Admin')
    now = datetime.now()
    d_str = now.strftime('%d-%m-%Y')
    t_str = now.strftime('%H:%M:%S')
    today_compact = now.strftime('%Y%m%d')

    # Generate sequential placeholders for Party Refill if needed
    if is_party:
        needed = max(req_count, len(uids))
        if len(uids) < needed:
            prefix = f"PARTY-{today_compact}-"
            existing_count = 0
            if os.environ.get('DATABASE_URL'):
                try:
                    existing_count = Cylinder.query.filter(Cylinder.uid.like(f"{prefix}%")).count()
                except Exception:
                    existing_count = 0
            curr_idx = existing_count + 1
            while len(uids) < needed:
                gen_uid = f"{prefix}{curr_idx:03d}"
                if gen_uid not in uids:
                    uids.append(gen_uid)
                curr_idx += 1

        # Register or update party-owned cylinders (status = 'Party', owner = customer)
        if os.environ.get('DATABASE_URL'):
            try:
                for uid in uids:
                    c_party = Cylinder.query.filter(Cylinder.uid.ilike(uid)).first()
                    if c_party:
                        c_party.owner = customer
                        c_party.status = 'Party'
                        c_party.location = customer
                        c_party.gas_type = selected_gas
                        c_party.cylinder_type = selected_cyl_type
                        c_party.last_activity_date = d_str
                    else:
                        db.session.add(Cylinder(
                            uid=uid,
                            gas_type=selected_gas,
                            cylinder_type=selected_cyl_type,
                            owner=customer,
                            status='Party',
                            location=customer,
                            last_activity_date=d_str
                        ))
                db.session.commit()
                clear_cache()
            except Exception as pce:
                db.session.rollback()
                print("[admin_scanner] Error registering party cylinders:", pce)

        # Write permanent scan transactions to Scan table for Party Refill
        if os.environ.get('DATABASE_URL'):
            try:
                for uid in uids:
                    scan_record = Scan(
                        scan_date=d_str,
                        scan_time=t_str,
                        driver=admin_name,
                        action='Party Refill',
                        cylinder_uid=uid,
                        customer=customer,
                        gas_type=selected_gas,
                        cylinder_type=selected_cyl_type,
                        entry_source='admin_scanner'
                    )
                    db.session.add(scan_record)
                db.session.commit()
                clear_cache()
            except Exception as se:
                db.session.rollback()
                print("[admin_scanner] Error adding scans for party refill:", se)

        # Create CustomerMap record for Receipts section (/admin/receipts)
        if os.environ.get('DATABASE_URL'):
            try:
                cmap_record = CustomerMap(
                    scan_date=d_str,
                    scan_time=t_str,
                    driver=admin_name,
                    action='Party Refill',
                    count=len(uids),
                    uids=', '.join(uids),
                    customer=customer,
                    send_receipt=False,
                    receipt_status=''
                )
                db.session.add(cmap_record)
                db.session.commit()
                clear_cache()
            except Exception as cme:
                db.session.rollback()
                print("[admin_scanner] Error creating CustomerMap for party refill:", cme)

    # Resolve aliases and context data for each uid
    cyls_dict = {}
    if os.environ.get('DATABASE_URL'):
        from models import CylinderAlias
        resolved_uids = []
        for uid in uids:
            uid_upper = uid.upper()
            alias = CylinderAlias.query.filter_by(alias_name=uid_upper).first()
            if alias and alias.cylinder:
                resolved_uids.append(alias.cylinder.uid.upper())
            else:
                resolved_uids.append(uid_upper)
        uids = resolved_uids

        db_cyls = Cylinder.query.filter(Cylinder.uid.in_(uids)).all()
        for c in db_cyls:
            cyls_dict[c.uid.upper()] = {
                'gas_type': c.gas_type or '',
                'owner': c.owner or '',
                'last_activity_date': c.last_activity_date or ''
            }
    else:
        sheet_cyls = get_all_cylinders()
        for c in sheet_cyls:
            if c['uid'].upper() in [u.upper() for u in uids]:
                cyls_dict[c['uid'].upper()] = {
                    'gas_type': c.get('gas_type', ''),
                    'owner': c.get('owner', ''),
                    'last_activity_date': c.get('last_activity_date', '')
                }

    rows_to_append = []
    if os.environ.get('DATABASE_URL'):
        from models import AdminScanLog
        try:
            with db.session.no_autoflush:
                for uid in uids:
                    uid_upper = uid.upper()
                    c_data = cyls_dict.get(uid_upper, {})
                    gas = selected_gas if selected_gas else c_data.get('gas_type', '')
                    cyl_type = selected_cyl_type if selected_gas else (c_data.get('cylinder_type') or 'Standard')
                    owner = c_data.get('owner', '')

                    # Aging = days since last DELIVERY scan (purely internal, no registry change)
                    last_delivery = Scan.query.filter_by(
                        cylinder_uid=uid_upper, action='Delivery'
                    ).order_by(Scan.id.desc()).first()
                    last_act_str = last_delivery.scan_date if last_delivery else ''

                    days_out = None
                    if last_act_str:
                        try:
                            last_act = datetime.strptime(last_act_str, '%d-%m-%Y')
                            days_out = (now - last_act).days
                        except:
                            pass
                    log = AdminScanLog(
                        scan_date=d_str,
                        scan_time=t_str,
                        cylinder_uid=uid_upper,
                        gas_type=gas,
                        cylinder_type=cyl_type,
                        customer=customer,
                        action=action,
                        admin_name=admin_name,
                        last_known_customer=owner,
                        last_activity_date=last_act_str,
                        days_outstanding=days_out
                    )
                    db.session.add(log)
                    rows_to_append.append([
                        d_str, t_str, uid_upper, gas, customer, action, admin_name,
                        owner, last_act_str, days_out if days_out is not None else ""
                    ])
            db.session.commit()
            clear_cache()
        except Exception as e:
            db.session.rollback()
            return jsonify({'error': 'Failed, please try again.'}), 500

    # Auto-save to Accounts Batch for billable dispatches only (Delivery & Party Refill; Collections do not bill)
    if os.environ.get('DATABASE_URL') and rows_to_append and action in ('Delivery', 'Party Refill'):
        try:
            # Generate batch ref: ACCT-YYYYMMDD-<id>
            batch_ref = generate_accounts_batch_ref(d_str, now)

            acct_batch = AccountsBatch(
                batch_ref=batch_ref,
                batch_date=d_str,
                batch_time=t_str,
                customer=customer,
                admin_name=admin_name,
                status='Pending',
                notes='Party Refill' if is_party else 'Admin scanner log'
            )
            db.session.add(acct_batch)
            db.session.flush()  # get acct_batch.id

            for uid in uids:
                uid_upper = uid.upper()
                c_data = cyls_dict.get(uid_upper, {}) if isinstance(cyls_dict.get(uid_upper), dict) else {}
                gas = selected_gas if selected_gas else c_data.get('gas_type', '')
                cyl_type = selected_cyl_type if selected_gas else (c_data.get('cylinder_type') or 'Standard')
                db.session.add(AccountsBatchItem(
                    batch_id=acct_batch.id,
                    cylinder_uid=uid_upper,
                    gas_type=gas,
                    cylinder_type=cyl_type
                ))
            db.session.commit()
            clear_cache()
        except Exception as e:
            db.session.rollback()
            print("[accounts] Error saving accounts batch:", e)

    # Append to Google Sheets 'AdminScans' tab
    def _append_admin_scans():
        try:
            client = gspread.authorize(creds)
            sheet = client.open(SPREADSHEET_NAME)
            try:
                ws = sheet.worksheet("AdminScans")
            except gspread.exceptions.WorksheetNotFound:
                ws = sheet.add_worksheet(title="AdminScans", rows=1000, cols=12)
                ws.append_row([
                    "Date", "Time", "UID", "Gas Type", "Customer", "Action", "Admin Name", 
                    "Last Known Customer", "Last Activity Date", "Days Outstanding"
                ])
            sheets_write_with_retry(ws.append_rows, rows_to_append)
        except Exception as e:
            print("[admin_scanner] Error appending to Sheets:", e)
            
    threading.Thread(target=_append_admin_scans).start()

    return jsonify({'success': True, 'count': len(uids)})


# ================================================================
#  ACCOUNTS PANEL ROUTES  (purely internal, no registry changes)
# ================================================================

@app.route('/accounts/login', methods=['GET', 'POST'])
def accounts_login():
    # No separate login ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â use the single main login page
    return redirect('/login')

@app.route('/accounts/logout')
def accounts_logout():
    session.pop('user', None)
    return redirect('/login')

@app.route('/accounts/dashboard')
@accounts_required
def accounts_dashboard():
    batches = []
    deleted_counts = {}
    if os.environ.get('DATABASE_URL'):
        from sqlalchemy.orm import selectinload
        batches = AccountsBatch.query.options(selectinload(AccountsBatch.items)).order_by(AccountsBatch.id.desc()).all()
        from models import Scan, AdminScanLog
        batch_dates = list(set([b.batch_date for b in batches]))
        valid_uids_by_date = {d: set() for d in batch_dates}
        if batch_dates:
            scans = Scan.query.filter(Scan.scan_date.in_(batch_dates)).all()
            for s in scans:
                valid_uids_by_date[s.scan_date].add(s.cylinder_uid.upper())
            admin_logs = AdminScanLog.query.filter(AdminScanLog.scan_date.in_(batch_dates)).all()
            for l in admin_logs:
                valid_uids_by_date[l.scan_date].add(l.cylinder_uid.upper())
        for b in batches:
            valid_set = valid_uids_by_date.get(b.batch_date, set())
            del_count = sum(1 for i in b.items if i.cylinder_uid.upper() not in valid_set)
            deleted_counts[b.id] = del_count
    gas_bank_batch_ids = set()
    if batches:
        gas_bank_batch_ids = {
            b.id for b in batches
            if any(is_gas_bank(i.cylinder_uid) for i in b.items)
        }
    return render_template('accounts_dashboard.html', batches=batches, deleted_counts=deleted_counts, gas_bank_batch_ids=gas_bank_batch_ids)

@app.route('/accounts/batch/<int:batch_id>')
@accounts_required
def accounts_batch_detail(batch_id):
    batch = AccountsBatch.query.get_or_404(batch_id)
    deleted_uids = set()
    if os.environ.get('DATABASE_URL'):
        from models import Scan, AdminScanLog
        valid_uids = set()
        scans = Scan.query.filter_by(scan_date=batch.batch_date).all()
        for s in scans:
            valid_uids.add(s.cylinder_uid.upper())
        admin_logs = AdminScanLog.query.filter_by(scan_date=batch.batch_date).all()
        for l in admin_logs:
            valid_uids.add(l.cylinder_uid.upper())
            
        for item in batch.items:
            if item.cylinder_uid.upper() not in valid_uids:
                deleted_uids.add(item.cylinder_uid.upper())
                
    return render_template('accounts_batch_detail.html', batch=batch, deleted_uids=deleted_uids)

@app.route('/accounts/batch/<int:batch_id>/edit', methods=['POST'])
@accounts_required
def accounts_batch_edit(batch_id):
    batch = AccountsBatch.query.get_or_404(batch_id)
    batch.customer = request.form.get('customer', batch.customer)
    batch.notes = request.form.get('notes', batch.notes)
    try:
        db.session.commit()
        clear_cache()
        flash('Batch updated successfully.', 'success')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'customer': batch.customer, 'notes': batch.notes})
    except Exception as e:
        db.session.rollback()
        flash('Error: Failed, please try again.', 'error')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': str(e)}), 500
    return redirect(url_for('accounts_batch_detail', batch_id=batch_id))

@app.route('/accounts/batch/<int:batch_id>/mark_billed', methods=['POST'])
@accounts_required
def accounts_batch_mark_billed(batch_id):
    batch = AccountsBatch.query.get_or_404(batch_id)
    batch.status = 'Billed'
    batch.billed_at = datetime.utcnow() + timedelta(hours=5, minutes=30)
    batch.billed_by = session.get('user', {}).get('name', 'Accounts')
    try:
        db.session.commit()
        clear_cache()
        flash('Batch marked as Billed.', 'success')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({
                'success': True,
                'status': 'Billed',
                'batch_id': batch_id,
                'billed_by': batch.billed_by,
                'billed_at': batch.billed_at.strftime('%d-%m-%Y %H:%M')
            })
    except Exception as e:
        db.session.rollback()
        flash('Error: Failed, please try again.', 'error')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
    return redirect(url_for('accounts_batch_detail', batch_id=batch_id))

@app.route('/accounts/batch/<int:batch_id>/unmark_billed', methods=['POST'])
@accounts_required
def accounts_batch_unmark_billed(batch_id):
    batch = AccountsBatch.query.get_or_404(batch_id)
    batch.status = 'Pending'
    batch.billed_at = None
    batch.billed_by = None
    try:
        db.session.commit()
        clear_cache()
        flash('Batch reverted to Pending.', 'success')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'status': 'Pending', 'batch_id': batch_id})
    except Exception as e:
        db.session.rollback()
        flash('Error: Failed, please try again.', 'error')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
    return redirect(url_for('accounts_batch_detail', batch_id=batch_id))

@app.route('/accounts/batch/<int:batch_id>/item/<int:item_id>/delete', methods=['POST'])
@accounts_required
def accounts_batch_item_delete(batch_id, item_id):
    item = AccountsBatchItem.query.get_or_404(item_id)
    try:
        db.session.delete(item)
        db.session.commit()
        clear_cache()
        flash('Cylinder removed from batch.', 'success')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'item_id': item_id, 'batch_id': batch_id})
    except Exception as e:
        db.session.rollback()
        flash('Error: Failed, please try again.', 'error')
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
    return redirect(url_for('accounts_batch_detail', batch_id=batch_id))

@app.route('/accounts/batch/<int:batch_id>/delete', methods=['POST'])
@accounts_required
def accounts_batch_delete(batch_id):
    batch = AccountsBatch.query.get_or_404(batch_id)
    try:
        db.session.delete(batch)
        db.session.commit()
        clear_cache()
        flash('Batch deleted.', 'success')
    except Exception as e:
        db.session.rollback()
        flash('Error: Failed, please try again.', 'error')
    return redirect(url_for('accounts_dashboard'))

@app.route('/accounts/batches/bulk_delete', methods=['POST'])
@accounts_required
def accounts_batches_bulk_delete():
    data = request.json
    batch_ids = data.get('batch_ids', [])
    if not batch_ids:
        return jsonify({'success': False, 'error': 'No batches selected'})
        
    if not os.environ.get('DATABASE_URL'):
        return jsonify({'success': False, 'error': 'Database required'})
        
    try:
        batches = AccountsBatch.query.filter(AccountsBatch.id.in_(batch_ids)).all()
        for b in batches:
            db.session.delete(b)
        db.session.commit()
        clear_cache()
        return jsonify({'success': True, 'message': f'Deleted {len(batch_ids)} batches'})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500

@app.route('/accounts/api/latest_batches')
def accounts_api_latest_batches():
    user = session.get('user')
    if not user or user.get('role') not in ['accounts', 'manager', 'owner']:
        return jsonify({'error': 'Unauthorized', 'new_batches': []}), 401

    if not os.environ.get('DATABASE_URL'):
        return jsonify({
            'new_batches': [],
            'stats': {'total': 0, 'pending': 0, 'billed': 0},
            'highest_id': 0
        })

    is_initial = request.args.get('initial') == '1'
    since_id = request.args.get('since_id', 0, type=int)

    max_id = db.session.query(db.func.max(AccountsBatch.id)).scalar() or 0

    total_count = AccountsBatch.query.count()
    pending_count = AccountsBatch.query.filter(AccountsBatch.status == 'Pending').count()
    billed_count = AccountsBatch.query.filter(AccountsBatch.status == 'Billed').count()

    stats = {
        'total': total_count,
        'pending': pending_count,
        'billed': billed_count
    }

    if is_initial:
        return jsonify({
            'new_batches': [],
            'stats': stats,
            'highest_id': max_id
        })

    # Find batches strictly greater than since_id
    new_batches_q = AccountsBatch.query.filter(AccountsBatch.id > since_id).order_by(AccountsBatch.id.asc()).all()

    new_batches = []
    for b in new_batches_q:
        gas_groups = {}
        for item in b.items:
            g = item.gas_type or 'Unknown'
            if g not in gas_groups:
                gas_groups[g] = []
            if item.cylinder_uid:
                gas_groups[g].append(item.cylinder_uid.strip().upper())

        gas_chips = []
        for gas, uids in gas_groups.items():
            g_lower = gas.lower()
            badge_class = 'gen'
            if 'arg' in g_lower or 'ar' == g_lower: badge_class = 'arg'
            elif 'oxy' in g_lower or 'o2' in g_lower: badge_class = 'oxy'
            elif 'nitr' in g_lower or 'n2' in g_lower: badge_class = 'n2'
            elif 'co2' in g_lower or 'carbon' in g_lower: badge_class = 'co2'
            elif 'helium' in g_lower or 'he' == g_lower: badge_class = 'helium'
            elif 'hydrogen' in g_lower or 'h2' in g_lower: badge_class = 'hydrogen'
            elif 'acetyl' in g_lower or 'acm' in g_lower: badge_class = 'acm'
            elif 'ahm' in g_lower: badge_class = 'ahm'

            gas_chips.append({
                'gas': gas,
                'count': len(uids),
                'badge_class': badge_class,
                'uids': uids
            })

        new_batches.append({
            'id': b.id,
            'batch_ref': b.batch_ref or '—',
            'batch_date': b.batch_date,
            'batch_time': b.batch_time or '',
            'customer': b.customer or '—',
            'status': b.status or 'Pending',
            'total_cylinders': len(b.items),
            'billed_by': b.billed_by or '',
            'billed_at': b.billed_at.strftime('%d-%m-%Y %H:%M') if b.billed_at else '',
            'gas_chips': gas_chips,
            'notes': b.notes or '',
            'is_party_refill': bool((b.notes and 'Party' in b.notes) or (b.customer and 'Party' in b.customer)),
            'has_gas_bank': any(is_gas_bank(i.cylinder_uid) for i in b.items)
        })

    return jsonify({
        'new_batches': new_batches,
        'stats': stats,
        'highest_id': max(max_id, since_id)
    })

# Admin read-only view of accounts batches
@app.route('/admin/accounts_batches')
@admin_required
def admin_accounts_batches():
    batches = []
    deleted_counts = {}
    if os.environ.get('DATABASE_URL'):
        from sqlalchemy.orm import selectinload
        batches = AccountsBatch.query.options(selectinload(AccountsBatch.items)).order_by(AccountsBatch.id.desc()).all()
        from models import Scan, AdminScanLog
        batch_dates = list(set([b.batch_date for b in batches]))
        valid_uids_by_date = {d: set() for d in batch_dates}
        if batch_dates:
            scans = Scan.query.filter(Scan.scan_date.in_(batch_dates)).all()
            for s in scans:
                valid_uids_by_date[s.scan_date].add(s.cylinder_uid.upper())
            admin_logs = AdminScanLog.query.filter(AdminScanLog.scan_date.in_(batch_dates)).all()
            for l in admin_logs:
                valid_uids_by_date[l.scan_date].add(l.cylinder_uid.upper())
        for b in batches:
            valid_set = valid_uids_by_date.get(b.batch_date, set())
            del_count = sum(1 for i in b.items if i.cylinder_uid.upper() not in valid_set)
            deleted_counts[b.id] = del_count
    gas_bank_batch_ids = set()
    if batches:
        gas_bank_batch_ids = {
            b.id for b in batches
            if any(is_gas_bank(i.cylinder_uid) for i in b.items)
        }
    return render_template('admin_accounts_batches.html', batches=batches, deleted_counts=deleted_counts, gas_bank_batch_ids=gas_bank_batch_ids)


# ================================================================
#  DRIVER JOB QUEUE ROUTES
# ================================================================

@app.route('/admin/drivers/assign_job', methods=['POST'])
@admin_required
def admin_assign_job():
    is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest'
    driver_username = request.form.get('driver_username', '').strip()
    customer = request.form.get('customer', '').strip()
    action = request.form.get('action', '').strip()
    notes = request.form.get('notes', '').strip()
    admin_name = session.get('user', {}).get('name', 'Admin')

    if not driver_username or not customer or not action:
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Driver, customer and action are required.'}), 400
        flash('Driver, customer and action are required.', 'error')
        return redirect('/admin/drivers')

    if not os.environ.get('DATABASE_URL'):
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Database required for job assignment.'}), 500
        flash('Database required for job assignment.', 'error')
        return redirect('/admin/drivers')

    try:
        # Get next queue position for this driver
        max_pos = db.session.query(db.func.max(DriverJob.queue_position)).filter(
            DriverJob.driver_username == driver_username,
            DriverJob.status == 'Pending'
        ).scalar() or 0

        # Generate job ref
        today_compact = datetime.now().strftime('%Y%m%d')
        job_count = DriverJob.query.filter(
            db.func.date(DriverJob.assigned_at) == datetime.now().date()
        ).count() + 1
        job_ref = f'JOB-{today_compact}-{job_count:03d}'

        job = DriverJob(
            job_ref=job_ref,
            driver_username=driver_username,
            customer=customer,
            action=action,
            status='Pending',
            queue_position=max_pos + 1,
            assigned_by=admin_name,
            notes=notes
        )
        db.session.add(job)
        db.session.commit()
        clear_cache()
        if is_ajax:
            ist_offset = timedelta(hours=5, minutes=30)
            assigned_at_ist = (job.assigned_at + ist_offset) if job.assigned_at else None
            assigned_at_str = assigned_at_ist.strftime('%H:%M') if assigned_at_ist else ''
            return jsonify({
                'ok': True,
                'job_ref': job_ref,
                'job_id': job.id,
                'customer': customer,
                'action': action,
                'notes': notes,
                'queue_position': job.queue_position,
                'assigned_at': assigned_at_str
            })
        flash(f'Job {job_ref} assigned to {driver_username}.', 'success')
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500
        flash('Error assigning job: Failed, please try again.', 'error')

    return redirect('/admin/drivers')


@app.route('/admin/drivers/<username>/clear_queue', methods=['POST'])
@admin_required
def admin_clear_driver_queue(username):
    try:
        DriverJob.query.filter_by(
            driver_username=username, status='Pending'
        ).update({'status': 'Cancelled'})
        db.session.commit()
        clear_cache()
        return jsonify({'ok': True})
    except Exception as e:
        db.session.rollback()
        return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500

@app.route('/admin/drivers/job/<int:job_id>/cancel', methods=['POST'])
@admin_required
def admin_cancel_job(job_id):
    is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest'
    job = DriverJob.query.get_or_404(job_id)
    if job.status != 'Pending':
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Only pending jobs can be cancelled.'}), 400
        flash('Only pending jobs can be cancelled.', 'error')
        return redirect('/admin/drivers')
    driver = job.driver_username
    pos = job.queue_position
    try:
        job.status = 'Cancelled'
        # Shift remaining queue positions down
        DriverJob.query.filter(
            DriverJob.driver_username == driver,
            DriverJob.status == 'Pending',
            DriverJob.queue_position > pos
        ).update({'queue_position': DriverJob.queue_position - 1})
        db.session.commit()
        clear_cache()
        if is_ajax:
            return jsonify({'ok': True})
        flash('Job cancelled.', 'success')
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500
        flash('Error: Failed, please try again.', 'error')
    return redirect('/admin/drivers')


@app.route('/admin/drivers/job/<int:job_id>/move_up', methods=['POST'])
@admin_required
def admin_job_move_up(job_id):
    is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest'
    job = DriverJob.query.get_or_404(job_id)
    if job.status != 'Pending' or job.queue_position <= 1:
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Cannot move job up.'}), 400
        return redirect('/admin/drivers')
    try:
        # Swap with the job above
        above = DriverJob.query.filter(
            DriverJob.driver_username == job.driver_username,
            DriverJob.status == 'Pending',
            DriverJob.queue_position == job.queue_position - 1
        ).first()
        if above:
            above.queue_position = job.queue_position
            job.queue_position = job.queue_position - 1
            db.session.commit()
            clear_cache()
            if is_ajax:
                return jsonify({'ok': True})
        elif is_ajax:
            return jsonify({'ok': False, 'msg': 'No job above to swap.'}), 400
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500
    return redirect('/admin/drivers')


@app.route('/admin/drivers/job/<int:job_id>/move_down', methods=['POST'])
@admin_required
def admin_job_move_down(job_id):
    is_ajax = request.headers.get('X-Requested-With') == 'XMLHttpRequest'
    job = DriverJob.query.get_or_404(job_id)
    if job.status != 'Pending':
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Cannot move job down.'}), 400
        return redirect('/admin/drivers')
    try:
        below = DriverJob.query.filter(
            DriverJob.driver_username == job.driver_username,
            DriverJob.status == 'Pending',
            DriverJob.queue_position == job.queue_position + 1
        ).first()
        if below:
            below.queue_position = job.queue_position
            job.queue_position = job.queue_position + 1
            db.session.commit()
            clear_cache()
            if is_ajax:
                return jsonify({'ok': True})
        elif is_ajax:
            return jsonify({'ok': False, 'msg': 'No job below to swap.'}), 400
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500
    return redirect('/admin/drivers')


@app.route('/api/admin/drivers/<username>/jobs')
@admin_required
def admin_get_driver_jobs(username):
    if not os.environ.get('DATABASE_URL'):
        return jsonify({'ok': False, 'msg': 'Database offline'}), 500
    try:
        pending = DriverJob.query.filter_by(
            driver_username=username, status='Pending'
        ).all()
        in_progress = DriverJob.query.filter_by(
            driver_username=username, status='In Progress'
        ).all()
        
        all_active = pending + in_progress
        all_active.sort(key=lambda x: x.queue_position)
        
        ist_offset = timedelta(hours=5, minutes=30)
        jobs_list = []
        for j in all_active:
            assigned_at_ist = (j.assigned_at + ist_offset) if j.assigned_at else None
            jobs_list.append({
                'id': j.id,
                'job_ref': j.job_ref,
                'customer': j.customer,
                'action': j.action,
                'status': j.status,
                'queue_position': j.queue_position,
                'assigned_at': assigned_at_ist.strftime('%H:%M') if assigned_at_ist else '',
                'notes': j.notes or ''
            })
        return jsonify({'ok': True, 'jobs': jobs_list})
    except Exception as e:
        return jsonify({'ok': False, 'msg': 'Failed, please try again.'}), 500


@app.route('/api/driver/active_job')
@login_required
def api_driver_active_job():
    """Returns the driver's current active job ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â customer name intentionally excluded."""
    username = session.get('user', {}).get('username', '')
    if not os.environ.get('DATABASE_URL') or not username:
        return jsonify({'job': None})
    try:
        pending = DriverJob.query.filter_by(
            driver_username=username, status='Pending'
        ).order_by(DriverJob.queue_position).all()

        if not pending:
            return jsonify({'job': None, 'total': 0, 'position': 0})

        current = pending[0]
        total = len(pending)
        # Count completed jobs for this driver today for display index
        completed_today = DriverJob.query.filter(
            DriverJob.driver_username == username,
            DriverJob.status == 'Completed',
            db.func.date(DriverJob.completed_at) == datetime.now().date()
        ).count()

        serialized_pending = []
        for p in pending:
            serialized_pending.append({
                'id': p.id,
                'job_ref': p.job_ref,
                'action': p.action,
                'notes': p.notes or ''
            })

        return jsonify({
            'job': {
                'id': current.id,
                'job_ref': current.job_ref,
                'action': current.action,
                'notes': current.notes or '',
                # customer intentionally NOT included
            },
            'pending_jobs': serialized_pending,
            'position': completed_today + 1,
            'total': completed_today + total
        })
    except Exception as e:
        print('[active_job] error:', e)
        return jsonify({'job': None})


# ================================================================
#  SPARE PARTS INVENTORY ROUTES
# ================================================================

@app.route('/admin/spares')
@admin_required
def admin_spares():
    items = SpareItem.query.order_by(SpareItem.category, SpareItem.name).all()
    categories = sorted(set(i.category for i in items if i.category))
    low_stock_count = sum(1 for i in items if i.current_stock <= i.min_stock and i.min_stock > 0)
    total_items = len(items)
    return render_template('spares.html',
        user            = session['user'],
        items           = [i.to_dict() | {'id': i.id} for i in items],
        categories      = categories,
        total_items     = total_items,
        low_stock_count = low_stock_count,
    )


@app.route('/admin/spares/add', methods=['POST'])
@admin_required
def admin_spares_add():
    data = request.get_json() or request.form
    item_code = str(data.get('item_code', '')).strip()
    name      = str(data.get('name', '')).strip()
    if not item_code or not name:
        return jsonify({'success': False, 'error': 'Item code and name are required.'}), 400
    if SpareItem.query.filter_by(item_code=item_code).first():
        return jsonify({'success': False, 'error': f'Item code "{item_code}" already exists.'}), 400
    try:
        item = SpareItem(
            item_code     = item_code,
            name          = name,
            category      = str(data.get('category', 'Other')).strip(),
            unit          = str(data.get('unit', 'pcs')).strip(),
            current_stock = int(data.get('current_stock', 0)),
            min_stock     = int(data.get('min_stock', 0)),
        )
        db.session.add(item)
        db.session.commit()
        clear_cache()
        return jsonify({'success': True, 'item': item.to_dict() | {'id': item.id}})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500


@app.route('/admin/spares/<int:item_id>/restock', methods=['POST'])
@admin_required
def admin_spares_restock(item_id):
    item = SpareItem.query.get_or_404(item_id)
    data = request.get_json() or request.form
    try:
        qty  = int(data.get('quantity', 0))
        if qty <= 0:
            return jsonify({'success': False, 'error': 'Quantity must be positive.'}), 400
        txn = SpareTransaction(
            item_id       = item.id,
            txn_type      = 'Purchase',
            quantity      = qty,
            reference     = str(data.get('reference', '')).strip(),
            cost_per_unit = float(data.get('cost_per_unit', 0) or 0),
            notes         = str(data.get('notes', '')).strip(),
            recorded_by   = session.get('user', ''),
        )
        item.current_stock += qty
        db.session.add(txn)
        db.session.commit()
        clear_cache()
        return jsonify({'success': True, 'new_stock': item.current_stock})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500


@app.route('/admin/spares/<int:item_id>/use', methods=['POST'])
@admin_required
def admin_spares_use(item_id):
    item = SpareItem.query.get_or_404(item_id)
    data = request.get_json() or request.form
    try:
        qty = int(data.get('quantity', 0))
        if qty <= 0:
            return jsonify({'success': False, 'error': 'Quantity must be positive.'}), 400
        if item.current_stock < qty:
            return jsonify({'success': False, 'error': f'Insufficient stock. Only {item.current_stock} {item.unit} available.'}), 400
        txn = SpareTransaction(
            item_id     = item.id,
            txn_type    = 'Usage',
            quantity    = -qty,
            reference   = str(data.get('reference', '')).strip(),
            notes       = str(data.get('notes', '')).strip(),
            recorded_by = session.get('user', ''),
        )
        item.current_stock -= qty
        db.session.add(txn)
        db.session.commit()
        clear_cache()
        return jsonify({'success': True, 'new_stock': item.current_stock})
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500


def _sync_refuelling_to_sheets(vehicle_number, ref_data):
    """Append a refuelling row to the 'Vehicle Fuel Register' tab (best-effort)."""
    try:
        if doc is None:
            return
        try:
            fuel_ws = doc.worksheet('Vehicle Fuel Register')
        except Exception:
            fuel_ws = doc.add_worksheet(title='Vehicle Fuel Register', rows=1000, cols=16)
            fuel_ws.append_row([
                'Vehicle', 'Sr No', 'Fuel Date', 'Fuel QTY LTR', 'Fuel Prices',
                'Starting KM', 'To', 'Ending KM', 'Total KM', 'Fuel KMPL',
                'Fuel Pump', 'Driver', 'Receipt No', 'Notes'
            ])
        all_rows = fuel_ws.get_all_values()
        sr_no = max(len(all_rows), 1)  # header = row 1
        
        # Support both dict and model object
        if isinstance(ref_data, dict):
            f_date   = ref_data.get('fuel_date')
            f_qty    = float(ref_data.get('fuel_quantity_litres', 0))
            f_price  = float(ref_data.get('fuel_price_total', 0))
            f_start  = float(ref_data.get('starting_odometer_km', 0))
            f_end    = float(ref_data.get('ending_odometer_km', 0))
            f_dist   = float(ref_data.get('distance_km', 0))
            f_mile   = float(ref_data.get('mileage_km_per_litre', 0))
            f_pump   = ref_data.get('fuel_pump', '')
            f_driver = ref_data.get('driver_name', '')
            f_rcpt   = ref_data.get('receipt_number', '')
            f_notes  = ref_data.get('notes', '')
        else:
            f_date   = ref_data.fuel_date
            f_qty    = float(ref_data.fuel_quantity_litres or 0)
            f_price  = float(ref_data.fuel_price_total or 0)
            f_start  = float(ref_data.starting_odometer_km or 0)
            f_end    = float(ref_data.ending_odometer_km or 0)
            f_dist   = float(ref_data.distance_km or 0)
            f_mile   = float(ref_data.mileage_km_per_litre or 0)
            f_pump   = getattr(ref_data, 'fuel_pump', '') or ''
            f_driver = ref_data.driver_name or ''
            f_rcpt   = ref_data.receipt_number or ''
            f_notes  = ref_data.notes or ''

        row = [
            vehicle_number,
            sr_no,
            f_date,
            f_qty,
            f_price,
            f_start,
            'To',
            f_end,
            f_dist,
            f_mile,
            f_pump,
            f_driver,
            f_rcpt,
            f_notes
        ]
        fuel_ws.append_row(row)
    except Exception as e:
        print(f"[Sheets] Vehicle fuel sync failed: {e}")


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Validation helper ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
def _validate_refuelling_form(form):
    """Returns (errors list, parsed values dict)."""
    errors = []
    vals = {}

    # fuel_date
    fuel_date = form.get('fuel_date', '').strip()
    if not fuel_date:
        errors.append("Fuel date is required.")
    else:
        try:
            # <input type="date"> sends YYYY-MM-DD
            parsed_date = datetime.strptime(fuel_date, '%Y-%m-%d')
            vals['fuel_date'] = parsed_date.strftime('%d-%m-%Y')
        except ValueError:
            try:
                # fallback just in case
                datetime.strptime(fuel_date, '%d-%m-%Y')
                vals['fuel_date'] = fuel_date
            except ValueError:
                errors.append("Fuel date must be a valid date.")

    # fuel_rate_per_litre (fixed pump rate per litre)
    try:
        rate = float(form.get('fuel_rate_per_litre', '').strip() or 0)
        if rate > 0:
            vals['fuel_rate_per_litre'] = round(rate, 2)
    except (ValueError, TypeError):
        pass

    # fuel_price_total (total money paid for fuel)
    try:
        price = float(form.get('fuel_price_total', '').strip() or 0)
        if price < 0:
            errors.append("Fuel price cannot be negative.")
        else:
            vals['fuel_price_total'] = price
    except (ValueError, TypeError):
        errors.append("Fuel price must be a valid number.")

    # fuel_quantity_litres (litres pumped)
    try:
        qty_str = form.get('fuel_quantity_litres', '').strip()
        qty = float(qty_str) if qty_str else 0
        # If quantity was not filled, calculate Quantity = Price / Rate
        if qty <= 0 and 'fuel_rate_per_litre' in vals and vals['fuel_rate_per_litre'] > 0 and 'fuel_price_total' in vals and vals['fuel_price_total'] > 0:
            qty = round(vals['fuel_price_total'] / vals['fuel_rate_per_litre'], 3)
        if qty <= 0:
            errors.append("Fuel quantity must be greater than zero.")
        else:
            vals['fuel_quantity_litres'] = qty
    except (ValueError, TypeError):
        errors.append("Fuel quantity must be a valid number.")

    # If rate was not provided, calculate from price / quantity
    if 'fuel_rate_per_litre' not in vals and 'fuel_price_total' in vals and 'fuel_quantity_litres' in vals and vals['fuel_quantity_litres'] > 0:
        vals['fuel_rate_per_litre'] = round(vals['fuel_price_total'] / vals['fuel_quantity_litres'], 2)

    # starting_odometer_km
    try:
        start_odo = float(form.get('starting_odometer_km', '').strip() or 0)
        if start_odo < 0:
            errors.append("Starting odometer cannot be negative.")
        else:
            vals['starting_odometer_km'] = start_odo
    except (ValueError, TypeError):
        errors.append("Starting odometer must be a valid number.")

    # ending_odometer_km
    try:
        end_odo = float(form.get('ending_odometer_km', '').strip() or 0)
        if end_odo < 0:
            errors.append("Ending odometer cannot be negative.")
        else:
            vals['ending_odometer_km'] = end_odo
    except (ValueError, TypeError):
        errors.append("Ending odometer must be a valid number.")

    # cross-field: ending > starting ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ calculate distance + mileage
    if 'starting_odometer_km' in vals and 'ending_odometer_km' in vals:
        if vals['ending_odometer_km'] <= vals['starting_odometer_km']:
            errors.append("Ending odometer must be greater than starting odometer.")
        else:
            dist = round(vals['ending_odometer_km'] - vals['starting_odometer_km'], 2)
            if dist <= 0:
                errors.append("Distance travelled must be greater than zero.")
            else:
                vals['distance_km'] = dist
                if 'fuel_quantity_litres' in vals and vals['fuel_quantity_litres'] > 0:
                    vals['mileage_km_per_litre'] = round(dist / vals['fuel_quantity_litres'], 3)

    fuel_pump = (form.get('fuel_pump') or '').strip()
    if fuel_pump:
        vals['fuel_pump'] = fuel_pump

    p_status = (form.get('payment_status') or 'unpaid').strip().lower()
    vals['payment_status'] = 'paid' if p_status == 'paid' else 'unpaid'
    vals['paid_date'] = (form.get('paid_date') or '').strip() or None
    vals['payment_ref'] = (form.get('payment_ref') or '').strip() or None

    return errors, vals


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: Vehicle List ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles')
@admin_required
def admin_vehicles_list():
    vehicles = Vehicle.query.order_by(Vehicle.status.asc(), Vehicle.vehicle_number.asc()).all()
    total_vehicles = len(vehicles)
    active_vehicles = sum(1 for v in vehicles if v.status == 'active')

    now = datetime.utcnow()
    curr_month_str = now.strftime('%m-%Y')
    month_entries = VehicleRefuelling.query.filter(
        VehicleRefuelling.fuel_date.like(f"%{curr_month_str}")
    ).count()

    vehicle_data = []
    for v in vehicles:
        latest = VehicleRefuelling.query.filter_by(vehicle_id=v.id)\
                    .order_by(VehicleRefuelling.id.desc()).first()
        days_since = None
        if latest and latest.fuel_date:
            try:
                from datetime import date as _date
                fd = datetime.strptime(latest.fuel_date, '%d-%m-%Y').date()
                days_since = (_date.today() - fd).days
            except Exception:
                days_since = None
        vehicle_data.append({
            'vehicle': v,
            'latest_odometer':    float(latest.ending_odometer_km) if latest else None,
            'latest_mileage':     float(latest.mileage_km_per_litre) if latest else None,
            'total_entries':      VehicleRefuelling.query.filter_by(vehicle_id=v.id).count(),
            'days_since_refuel':  days_since,
            'latest_fuel_date':   latest.fuel_date if latest else None,
        })

    # Sort: 1. Active vehicles first, Inactive bottom
    #       2. Never refuelled or longest time since refuel at the top (Option A)
    #       3. Plate number tie-breaker
    def get_vehicle_sort_key(item):
        is_active = 0 if item['vehicle'].status == 'active' else 1
        days = item['days_since_refuel']
        days_priority = 999999 if days is None else days
        return (is_active, -days_priority, item['vehicle'].vehicle_number or '')

    vehicle_data.sort(key=get_vehicle_sort_key)

    summary_stats = {
        'total_vehicles': total_vehicles,
        'active_vehicles': active_vehicles,
        'month_entries': month_entries
    }

    return render_template('vehicles_list.html',
        user=session['user'],
        vehicle_data=vehicle_data,
        summary_stats=summary_stats
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: New Vehicle ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/new', methods=['GET', 'POST'])
@admin_required
def admin_vehicles_new():
    errors = []
    form_data = {}
    is_ajax = (request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json)
    if request.method == 'POST':
        form_data = request.form.to_dict()
        vehicle_number = (form_data.get('vehicle_number') or '').strip().upper()
        if not vehicle_number:
            errors.append("Vehicle number is required.")
        elif Vehicle.query.filter(db.func.upper(Vehicle.vehicle_number) == vehicle_number).first():
            errors.append(f"Vehicle '{vehicle_number}' already exists.")
        if not errors:
            try:
                v = Vehicle(
                    vehicle_number=vehicle_number,
                    registration_number=(form_data.get('registration_number') or '').strip(),
                    vehicle_type=(form_data.get('vehicle_type') or '').strip(),
                    fuel_type=(form_data.get('fuel_type') or '').strip(),
                    status='active',
                    notes=(form_data.get('notes') or '').strip(),
                )
                db.session.add(v)
                db.session.commit()
                clear_cache()
                if is_ajax:
                    return jsonify({
                        'success': True,
                        'vehicle': {
                            'id': v.id,
                            'vehicle_number': v.vehicle_number,
                            'registration_number': v.registration_number or '',
                            'vehicle_type': v.vehicle_type or 'Truck',
                            'fuel_type': v.fuel_type or 'Diesel',
                            'status': v.status,
                        }
                    })
                return redirect(f'/admin/vehicles/{v.id}')
            except Exception as e:
                db.session.rollback()
                errors.append("Database error: Failed, please try again.")
                if is_ajax:
                    return jsonify({'success': False, 'errors': errors}), 400
        else:
            if is_ajax:
                return jsonify({'success': False, 'errors': errors}), 400
    return render_template('vehicle_form.html',
        user=session['user'], mode='add', errors=errors, form_data=form_data
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: Reports (must be before <int:vehicle_id>) ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/toggle_status', methods=['POST'])
@admin_required
def admin_vehicle_toggle_status(vehicle_id):
    v = Vehicle.query.get_or_404(vehicle_id)
    v.status = 'inactive' if v.status == 'active' else 'active'
    v.updated_at = datetime.utcnow()
    try:
        db.session.commit()
        clear_cache()
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'success': True, 'status': v.status})
    except Exception as e:
        db.session.rollback()
        if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
            return jsonify({'error': 'Failed, please try again.'}), 500
    return redirect('/admin/vehicles')


@app.route('/admin/vehicles/reports')
@admin_required
def admin_vehicles_reports():
    vehicles = Vehicle.query.order_by(Vehicle.vehicle_number).all()

    # Filters
    sel_vehicle_id = request.args.get('vehicle_id', '', type=int) or None
    start_date_str = request.args.get('start_date', '').strip()
    end_date_str   = request.args.get('end_date', '').strip()

    # Parse filter bounds as real date objects
    start_date = None
    end_date   = None
    if start_date_str:
        try:
            start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass
    if end_date_str:
        try:
            end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
        except ValueError:
            pass

    # Fetch all refuellings (optionally filtered by vehicle) — NO date filter in SQL
    # because DD-MM-YYYY string comparison in SQL gives wrong lexicographic ordering
    q = db.session.query(VehicleRefuelling, Vehicle)\
        .join(Vehicle, VehicleRefuelling.vehicle_id == Vehicle.id)
    if sel_vehicle_id:
        q = q.filter(VehicleRefuelling.vehicle_id == sel_vehicle_id)
    raw_records = q.all()

    # Filter by date in Python using proper date parsing (read-only, no DB writes)
    vehicle_buckets = {}   # vehicle_number -> aggregation dict
    for ref, veh in raw_records:
        r_date = None
        if ref.fuel_date:
            try:
                r_date = datetime.strptime(ref.fuel_date, '%d-%m-%Y').date()
            except ValueError:
                try:
                    r_date = datetime.strptime(ref.fuel_date, '%Y-%m-%d').date()
                except ValueError:
                    pass
        # Apply date bounds — skip records outside range
        if start_date and (r_date is None or r_date < start_date):
            continue
        if end_date and (r_date is None or r_date > end_date):
            continue

        vnum = veh.vehicle_number
        if vnum not in vehicle_buckets:
            vehicle_buckets[vnum] = {
                'vehicle_number': vnum,
                'vehicle_id':     veh.id,
                'entries':        0,
                'total_litres':   0.0,
                'total_cost':     0.0,
                'total_distance': 0.0,
                'mileage_sum':    0.0,   # for avg calculation
            }
        b = vehicle_buckets[vnum]
        b['entries']        += 1
        b['total_litres']   += float(ref.fuel_quantity_litres or 0)
        b['total_cost']     += float(ref.fuel_price_total or 0)
        b['total_distance'] += float(ref.distance_km or 0)
        b['mileage_sum']    += float(ref.mileage_km_per_litre or 0)

    report_rows = []
    for b in sorted(vehicle_buckets.values(), key=lambda x: x['vehicle_number']):
        avg_mileage = round(b['mileage_sum'] / b['entries'], 2) if b['entries'] > 0 else 0.0
        report_rows.append({
            'vehicle_number': b['vehicle_number'],
            'vehicle_id':     b['vehicle_id'],
            'entries':        b['entries'],
            'total_litres':   round(b['total_litres'], 2),
            'total_cost':     round(b['total_cost'], 2),
            'total_distance': round(b['total_distance'], 2),
            'avg_mileage':    avg_mileage,
        })

    totals = {
        'entries':        sum(r['entries'] for r in report_rows),
        'total_litres':   round(sum(r['total_litres'] for r in report_rows), 2),
        'total_cost':     round(sum(r['total_cost'] for r in report_rows), 2),
        'total_distance': round(sum(r['total_distance'] for r in report_rows), 2),
        'avg_mileage':    round(
            sum(r['avg_mileage'] for r in report_rows) / len(report_rows), 2
        ) if report_rows else 0,
    }

    return render_template('vehicles_reports.html',
        user=session['user'],
        vehicles=vehicles,
        report_rows=report_rows,
        totals=totals,
        sel_vehicle_id=sel_vehicle_id,
        start_date_str=start_date_str,
        end_date_str=end_date_str,
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: Vehicle Detail ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>')
@admin_required
def admin_vehicle_detail(vehicle_id):
    from sqlalchemy import func as sqfunc
    v = Vehicle.query.get_or_404(vehicle_id)
    records = VehicleRefuelling.query.filter_by(vehicle_id=vehicle_id).all()

    def parse_rec_date(r):
        try:
            return datetime.strptime(r.fuel_date, '%d-%m-%Y')
        except Exception:
            return datetime.min

    records.sort(key=lambda r: (parse_rec_date(r), float(r.starting_odometer_km or 0), r.id or 0))

    # ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Summary stats ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
    total_entries   = len(records)
    total_litres    = round(sum(float(r.fuel_quantity_litres) for r in records), 2)
    total_cost      = round(sum(float(r.fuel_price_total) for r in records), 2)
    total_distance  = round(sum(float(r.distance_km) for r in records), 2)
    avg_mileage     = round(total_distance / total_litres, 2) if total_litres > 0 else 0
    latest_mileage  = round(float(records[-1].mileage_km_per_litre), 2) if records else 0
    latest_odometer = round(float(records[-1].ending_odometer_km), 2) if records else 0

    # Current month cost
    now = datetime.utcnow()
    curr_month_str = now.strftime('%m-%Y')
    month_cost = round(sum(
        float(r.fuel_price_total) for r in records
        if r.fuel_date and r.fuel_date[3:] == curr_month_str
    ), 2)

    # ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Recent Performance ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â  last 2 entries ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
    # ── Recent Performance: 2, 3, 4 entries ───────────────────────
    recent_perf_options = {}
    for n in [2, 3, 4]:
        if len(records) >= n:
            slice_n = records[-n:]
            s_litres = round(sum(float(r.fuel_quantity_litres) for r in slice_n), 3)
            s_cost = round(sum(float(r.fuel_price_total) for r in slice_n), 2)
            s_dist = round(sum(float(r.distance_km) for r in slice_n), 2)
            s_start_km = float(slice_n[0].starting_odometer_km)
            s_end_km = float(slice_n[-1].ending_odometer_km)
            s_mileage = round(s_dist / s_litres, 2) if s_litres > 0 else 0
            
            entries_list = []
            for idx, r in enumerate(slice_n, start=1):
                entries_list.append({
                    'sr': idx,
                    'fuel_date': r.fuel_date,
                    'fuel_quantity_litres': float(r.fuel_quantity_litres),
                    'fuel_price_total': float(r.fuel_price_total),
                    'starting_odometer_km': float(r.starting_odometer_km),
                    'ending_odometer_km': float(r.ending_odometer_km),
                    'distance_km': float(r.distance_km),
                    'mileage_km_per_litre': float(r.mileage_km_per_litre),
                })

            recent_perf_options[n] = {
                'count': n,
                'entries': entries_list,
                'comb_litres': s_litres,
                'comb_cost': s_cost,
                'comb_distance': s_dist,
                'start_km': s_start_km,
                'end_km': s_end_km,
                'comb_mileage': s_mileage,
            }

    default_n = 3 if 3 in recent_perf_options else (4 if 4 in recent_perf_options else (2 if 2 in recent_perf_options else None))
    recent_perf = recent_perf_options.get(default_n) or recent_perf_options.get(2)

    # ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Last 5 avg mileage ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
    last5 = records[-5:] if len(records) >= 5 else records
    last5_litres   = sum(float(r.fuel_quantity_litres) for r in last5)
    last5_distance = sum(float(r.distance_km) for r in last5)
    last5_avg_mileage = round(last5_distance / last5_litres, 2) if last5_litres > 0 else 0

    # ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Current month avg mileage ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
    month_records = [r for r in records if r.fuel_date and r.fuel_date[3:] == curr_month_str]
    month_litres   = sum(float(r.fuel_quantity_litres) for r in month_records)
    month_distance = sum(float(r.distance_km) for r in month_records)
    month_avg_mileage = round(month_distance / month_litres, 2) if month_litres > 0 else 0

    stats = {
        'total_entries':     total_entries,
        'total_litres':      total_litres,
        'total_cost':        total_cost,
        'total_distance':    total_distance,
        'avg_mileage':       avg_mileage,
        'latest_mileage':    latest_mileage,
        'latest_odometer':   latest_odometer,
        'month_cost':        month_cost,
        'last5_avg_mileage': last5_avg_mileage,
        'month_avg_mileage': month_avg_mileage,
        'curr_month_label':  now.strftime('%B %Y'),
    }

    return render_template('vehicle_detail.html',
        user=session['user'],
        vehicle=v,
        records=records,
        display_records=list(reversed(records)),
        stats=stats,
        recent_perf=recent_perf,
        recent_perf_options=recent_perf_options,
        default_n=default_n,
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: Edit Vehicle ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/edit', methods=['GET', 'POST'])
@admin_required
def admin_vehicle_edit(vehicle_id):
    v = Vehicle.query.get_or_404(vehicle_id)
    errors = []
    form_data = {}
    if request.method == 'POST':
        form_data = request.form.to_dict()
        vehicle_number = (form_data.get('vehicle_number') or '').strip().upper()
        if not vehicle_number:
            errors.append("Vehicle number is required.")
        else:
            conflict = Vehicle.query.filter(
                db.func.upper(Vehicle.vehicle_number) == vehicle_number,
                Vehicle.id != vehicle_id
            ).first()
            if conflict:
                errors.append(f"Another vehicle with number '{vehicle_number}' already exists.")
        if not errors:
            try:
                v.vehicle_number      = vehicle_number
                v.registration_number = (form_data.get('registration_number') or '').strip()
                v.vehicle_type        = (form_data.get('vehicle_type') or '').strip()
                v.fuel_type           = (form_data.get('fuel_type') or '').strip()
                v.status              = form_data.get('status', 'active')
                v.notes               = (form_data.get('notes') or '').strip()
                v.updated_at          = datetime.utcnow()
                db.session.commit()
                clear_cache()
                return redirect(f'/admin/vehicles/{vehicle_id}')
            except Exception as e:
                db.session.rollback()
                errors.append("Database error: Failed, please try again.")
    else:
        form_data = v.to_dict()
    return render_template('vehicle_form.html',
        user=session['user'], mode='edit', vehicle=v, errors=errors, form_data=form_data
    )


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: Delete / Deactivate Vehicle ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/delete', methods=['POST'])
@admin_required
def admin_vehicle_delete(vehicle_id):
    v = Vehicle.query.get_or_404(vehicle_id)
    action = request.form.get('action', 'deactivate')
    is_ajax = (request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json)
    try:
        if action == 'delete':
            db.session.delete(v)  # cascade deletes refuellings
            db.session.commit()
            clear_cache()
            if is_ajax:
                return jsonify({'success': True, 'action': 'delete', 'vehicle_id': vehicle_id, 'redirect': '/admin/vehicles'})
            return redirect('/admin/vehicles')
        else:
            v.status = 'inactive'
            v.updated_at = datetime.utcnow()
            db.session.commit()
            clear_cache()
            if is_ajax:
                return jsonify({'success': True, 'action': 'deactivate', 'status': 'inactive'})
            return redirect(f'/admin/vehicles/{vehicle_id}')
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
        return redirect(f'/admin/vehicles/{vehicle_id}')


# ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ Route: New Refuelling ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/refuellings/new', methods=['GET', 'POST'])
@admin_required
def admin_refuelling_new(vehicle_id):
    v = Vehicle.query.get_or_404(vehicle_id)
    errors = []
    form_data = {}

    fuel_pumps = ['ATC', 'Other']

    if request.method == 'POST':
        form_data = request.form.to_dict()
        errors, vals = _validate_refuelling_form(form_data)
        if not errors and 'distance_km' in vals and 'mileage_km_per_litre' in vals:
            try:
                ref = VehicleRefuelling(
                    vehicle_id           = vehicle_id,
                    fuel_date            = vals['fuel_date'],
                    fuel_quantity_litres = vals['fuel_quantity_litres'],
                    fuel_price_total     = vals['fuel_price_total'],
                    fuel_rate_per_litre  = vals.get('fuel_rate_per_litre'),
                    starting_odometer_km = vals['starting_odometer_km'],
                    ending_odometer_km   = vals['ending_odometer_km'],
                    distance_km          = vals['distance_km'],
                    mileage_km_per_litre = vals['mileage_km_per_litre'],
                    driver_name          = (form_data.get('driver_name') or '').strip() or None,
                    fuel_pump            = (form_data.get('fuel_pump') or '').strip() or 'ATC',
                    receipt_number       = (form_data.get('receipt_number') or '').strip() or None,
                    payment_status       = vals.get('payment_status', 'unpaid'),
                    paid_date            = vals.get('paid_date'),
                    payment_ref          = vals.get('payment_ref'),
                    notes                = (form_data.get('notes') or '').strip() or None,
                )
                db.session.add(ref)
                db.session.commit()
                clear_cache()
                # Sheets sync (best-effort, non-blocking)
                async_sheets_write(_sync_refuelling_to_sheets, v.vehicle_number, ref.to_dict())
                return redirect(f'/admin/vehicles/{vehicle_id}')
            except Exception as e:
                db.session.rollback()
                errors.append("Database error: Failed, please try again.")
        elif not errors:
            errors.append("Could not calculate distance and mileage. Please check odometer values.")
    else:
        # Pre-fill starting odometer, pump, and fuel rate from last record (only rate, not price)
        last = VehicleRefuelling.query.filter_by(vehicle_id=vehicle_id)\
                .order_by(VehicleRefuelling.id.desc()).first()
        if last:
            form_data['starting_odometer_km'] = float(last.ending_odometer_km)
            form_data['fuel_pump'] = last.fuel_pump if last.fuel_pump in ['ATC', 'Other'] else 'ATC'
            if last.fuel_rate_per_litre and float(last.fuel_rate_per_litre) > 0:
                form_data['fuel_rate_per_litre'] = f"{float(last.fuel_rate_per_litre):.2f}"
            elif last.fuel_price_total and last.fuel_quantity_litres and float(last.fuel_quantity_litres) > 0:
                form_data['fuel_rate_per_litre'] = f"{float(last.fuel_price_total) / float(last.fuel_quantity_litres):.2f}"
        else:
            form_data['fuel_pump'] = 'ATC'

        if not form_data.get('fuel_rate_per_litre') and v.fuel_type:
            fleet_last = VehicleRefuelling.query.join(Vehicle).filter(
                VehicleRefuelling.fuel_rate_per_litre.isnot(None),
                VehicleRefuelling.fuel_rate_per_litre > 0,
                Vehicle.fuel_type == v.fuel_type
            ).order_by(VehicleRefuelling.id.desc()).first()
            if fleet_last and fleet_last.fuel_rate_per_litre:
                form_data['fuel_rate_per_litre'] = f"{float(fleet_last.fuel_rate_per_litre):.2f}"

        from datetime import date
        form_data['fuel_date'] = date.today().strftime('%Y-%m-%d')
    return render_template('refuelling_form.html',
        user=session['user'], mode='add', vehicle=v, errors=errors, form_data=form_data, fuel_pumps=fuel_pumps
    )


# ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Route: Edit Refuelling ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/refuellings/<int:refuelling_id>/edit',
           methods=['GET', 'POST'])
@admin_required
def admin_refuelling_edit(vehicle_id, refuelling_id):
    v   = Vehicle.query.get_or_404(vehicle_id)
    ref = VehicleRefuelling.query.filter_by(id=refuelling_id, vehicle_id=vehicle_id).first_or_404()
    errors = []
    form_data = {}

    pumps_q = db.session.query(VehicleRefuelling.fuel_pump).filter(
        VehicleRefuelling.fuel_pump.isnot(None),
        VehicleRefuelling.fuel_pump != ''
    ).distinct().all()
    fuel_pumps = sorted([p[0] for p in pumps_q if p[0]])

    if request.method == 'POST':
        form_data = request.form.to_dict()
        errors, vals = _validate_refuelling_form(form_data)
        if not errors and 'distance_km' in vals and 'mileage_km_per_litre' in vals:
            try:
                ref.fuel_date            = vals['fuel_date']
                ref.fuel_quantity_litres = vals['fuel_quantity_litres']
                ref.fuel_price_total     = vals['fuel_price_total']
                ref.fuel_rate_per_litre  = vals.get('fuel_rate_per_litre')
                ref.starting_odometer_km = vals['starting_odometer_km']
                ref.ending_odometer_km   = vals['ending_odometer_km']
                ref.distance_km          = vals['distance_km']
                ref.mileage_km_per_litre = vals['mileage_km_per_litre']
                ref.driver_name          = (form_data.get('driver_name') or '').strip() or None
                ref.fuel_pump            = (form_data.get('fuel_pump') or '').strip() or None
                ref.receipt_number       = (form_data.get('receipt_number') or '').strip() or None
                ref.payment_status       = vals.get('payment_status', 'unpaid')
                ref.paid_date            = vals.get('paid_date')
                ref.payment_ref          = vals.get('payment_ref')
                ref.notes                = (form_data.get('notes') or '').strip() or None
                db.session.commit()
                clear_cache()
                return redirect(f'/admin/vehicles/{vehicle_id}')
            except Exception as e:
                db.session.rollback()
                errors.append("Database error: Failed, please try again.")
        elif not errors:
            errors.append("Could not calculate distance and mileage. Please check odometer values.")
    else:
        form_data = ref.to_dict()
        # Convert DD-MM-YYYY to YYYY-MM-DD for <input type="date">
        if form_data.get('fuel_date'):
            try:
                parsed = datetime.strptime(form_data['fuel_date'], '%d-%m-%Y')
                form_data['fuel_date'] = parsed.strftime('%Y-%m-%d')
            except ValueError:
                pass
        if form_data.get('paid_date'):
            try:
                parsed_p = datetime.strptime(form_data['paid_date'], '%d-%m-%Y')
                form_data['paid_date'] = parsed_p.strftime('%Y-%m-%d')
            except ValueError:
                pass
    return render_template('refuelling_form.html',
        user=session['user'], mode='edit', vehicle=v, refuelling=ref,
        errors=errors, form_data=form_data, fuel_pumps=fuel_pumps
    )


# ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ Route: Delete Refuelling ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬Â Ã¢â€šÂ¬
@app.route('/admin/vehicles/<int:vehicle_id>/refuellings/<int:refuelling_id>/delete',
           methods=['POST'])
@admin_required
def admin_refuelling_delete(vehicle_id, refuelling_id):
    ref = VehicleRefuelling.query.filter_by(id=refuelling_id, vehicle_id=vehicle_id).first_or_404()
    is_ajax = (request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json)
    try:
        db.session.delete(ref)
        db.session.commit()
        clear_cache()
        if is_ajax:
            return jsonify({'success': True})
    except Exception as e:
        db.session.rollback()
        if is_ajax:
            return jsonify({'success': False, 'error': 'Failed, please try again.'}), 500
    return redirect(f'/admin/vehicles/{vehicle_id}')


# ── Route: Fuel Pumps & 10-Day Bill Reconciliation ───────────────────
@app.route('/admin/vehicles/pumps')
@admin_required
def admin_vehicles_pumps():
    import calendar
    from datetime import date, datetime, timedelta

    today = date.today()
    month_str = request.args.get('month', today.strftime('%Y-%m')).strip()
    try:
        y, m = map(int, month_str.split('-'))
    except Exception:
        y, m = today.year, today.month
        month_str = today.strftime('%Y-%m')

    _, last_day = calendar.monthrange(y, m)

    cycle = request.args.get('cycle', '').strip()
    start_date_str = request.args.get('start_date', '').strip()
    end_date_str = request.args.get('end_date', '').strip()

    start_date = None
    end_date = None

    if cycle == '1-10':
        start_date = date(y, m, 1)
        end_date = date(y, m, 10)
        start_date_str = start_date.strftime('%Y-%m-%d')
        end_date_str = end_date.strftime('%Y-%m-%d')
    elif cycle == '11-20':
        start_date = date(y, m, 11)
        end_date = date(y, m, 20)
        start_date_str = start_date.strftime('%Y-%m-%d')
        end_date_str = end_date.strftime('%Y-%m-%d')
    elif cycle == '21-end':
        start_date = date(y, m, 21)
        end_date = date(y, m, last_day)
        start_date_str = start_date.strftime('%Y-%m-%d')
        end_date_str = end_date.strftime('%Y-%m-%d')
    elif cycle == 'last10':
        start_date = today - timedelta(days=9)
        end_date = today
        start_date_str = start_date.strftime('%Y-%m-%d')
        end_date_str = end_date.strftime('%Y-%m-%d')
    elif cycle == 'this_month':
        start_date = date(y, m, 1)
        end_date = date(y, m, last_day)
        start_date_str = start_date.strftime('%Y-%m-%d')
        end_date_str = end_date.strftime('%Y-%m-%d')
    elif cycle == 'all':
        start_date = None
        end_date = None
        start_date_str = ''
        end_date_str = ''
    else:
        if start_date_str:
            try:
                start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
            except ValueError:
                pass
        if end_date_str:
            try:
                end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
            except ValueError:
                pass
        if not cycle and not start_date and not end_date:
            # Default to current 10-day cycle of this month
            if today.day <= 10:
                cycle = '1-10'
                start_date = date(y, m, 1)
                end_date = date(y, m, 10)
            elif today.day <= 20:
                cycle = '11-20'
                start_date = date(y, m, 11)
                end_date = date(y, m, 20)
            else:
                cycle = '21-end'
                start_date = date(y, m, 21)
                end_date = date(y, m, last_day)
            start_date_str = start_date.strftime('%Y-%m-%d')
            end_date_str = end_date.strftime('%Y-%m-%d')
        elif start_date or end_date:
            cycle = 'custom'
    all_pumps = ['ATC', 'Other']

    selected_pump = request.args.get('pump', '').strip()
    if not selected_pump and request.args.get('filter') != '1':
        selected_pump = 'ATC'

    vehicle_id = request.args.get('vehicle_id', type=int)
    all_vehicles = Vehicle.query.order_by(Vehicle.vehicle_number).all()

    # Query refuellings
    q = db.session.query(VehicleRefuelling, Vehicle).join(Vehicle, VehicleRefuelling.vehicle_id == Vehicle.id)
    if selected_pump and selected_pump != 'all':
        if selected_pump == 'ATC':
            q = q.filter(VehicleRefuelling.fuel_pump == 'ATC')
        elif selected_pump == 'Other':
            q = q.filter((VehicleRefuelling.fuel_pump == 'Other') | (VehicleRefuelling.fuel_pump != 'ATC') | (VehicleRefuelling.fuel_pump.is_(None)) | (VehicleRefuelling.fuel_pump == ''))
        else:
            q = q.filter(VehicleRefuelling.fuel_pump == selected_pump)
    if vehicle_id:
        q = q.filter(VehicleRefuelling.vehicle_id == vehicle_id)

    raw_records = q.all()

    # Filter in Python for robust date comparisons
    filtered_records = []
    for ref, veh in raw_records:
        r_date = None
        if ref.fuel_date:
            try:
                r_date = datetime.strptime(ref.fuel_date, '%d-%m-%Y').date()
            except ValueError:
                try:
                    r_date = datetime.strptime(ref.fuel_date, '%Y-%m-%d').date()
                except ValueError:
                    pass
        if start_date and r_date and r_date < start_date:
            continue
        if end_date and r_date and r_date > end_date:
            continue
        filtered_records.append((ref, veh, r_date or date.min))

    # Newest on top
    filtered_records.sort(key=lambda x: (x[2], x[0].id), reverse=True)

    pay_status = request.args.get('pay_status', 'all').strip().lower()

    # Compute KPI totals
    total_amount = sum(float(ref.fuel_price_total or 0) for ref, veh, dt in filtered_records)
    total_litres = sum(float(ref.fuel_quantity_litres or 0) for ref, veh, dt in filtered_records)
    total_distance = sum(float(ref.distance_km or 0) for ref, veh, dt in filtered_records)
    total_fills = len(filtered_records)
    avg_rate = (total_amount / total_litres) if total_litres > 0 else 0.0
    avg_mileage = (total_distance / total_litres) if total_litres > 0 else 0.0

    paid_amount = sum(float(ref.fuel_price_total or 0) for ref, veh, dt in filtered_records if (ref.payment_status or 'unpaid') == 'paid')
    unpaid_amount = sum(float(ref.fuel_price_total or 0) for ref, veh, dt in filtered_records if (ref.payment_status or 'unpaid') != 'paid')
    paid_count = sum(1 for ref, veh, dt in filtered_records if (ref.payment_status or 'unpaid') == 'paid')
    unpaid_count = sum(1 for ref, veh, dt in filtered_records if (ref.payment_status or 'unpaid') != 'paid')

    # Apply pay_status filter to table records
    if pay_status == 'unpaid':
        display_records = [r for r in filtered_records if (r[0].payment_status or 'unpaid') != 'paid']
    elif pay_status == 'paid':
        display_records = [r for r in filtered_records if (r[0].payment_status or 'unpaid') == 'paid']
    else:
        display_records = filtered_records

    kpis = {
        'total_amount': total_amount,
        'total_litres': round(total_litres, 3),
        'total_fills': total_fills,
        'avg_rate': round(avg_rate, 2),
        'total_distance': round(total_distance, 1),
        'avg_mileage': round(avg_mileage, 2),
        'paid_amount': paid_amount,
        'unpaid_amount': unpaid_amount,
        'paid_count': paid_count,
        'unpaid_count': unpaid_count,
    }

    return render_template('vehicle_pumps.html',
        user=session['user'],
        records=display_records,
        all_records=filtered_records,
        kpis=kpis,
        all_pumps=all_pumps,
        selected_pump=selected_pump,
        all_vehicles=all_vehicles,
        selected_vehicle_id=vehicle_id,
        cycle=cycle,
        month_str=month_str,
        start_date_str=start_date_str,
        end_date_str=end_date_str,
        pay_status=pay_status,
    )


# ── Route: Export Fuel Pump Reconciliation to CSV ────────────────────
@app.route('/admin/vehicles/pumps/export')
@admin_required
def admin_vehicles_pumps_export():
    import io, csv, calendar
    from datetime import date, datetime, timedelta
    from flask import Response

    today = date.today()
    month_str = request.args.get('month', today.strftime('%Y-%m')).strip()
    try:
        y, m = map(int, month_str.split('-'))
    except Exception:
        y, m = today.year, today.month
        month_str = today.strftime('%Y-%m')

    _, last_day = calendar.monthrange(y, m)

    cycle = request.args.get('cycle', '').strip()
    start_date_str = request.args.get('start_date', '').strip()
    end_date_str = request.args.get('end_date', '').strip()

    start_date = None
    end_date = None

    if cycle == '1-10':
        start_date = date(y, m, 1)
        end_date = date(y, m, 10)
    elif cycle == '11-20':
        start_date = date(y, m, 11)
        end_date = date(y, m, 20)
    elif cycle == '21-end':
        start_date = date(y, m, 21)
        end_date = date(y, m, last_day)
    elif cycle == 'last10':
        start_date = today - timedelta(days=9)
        end_date = today
    elif cycle == 'this_month':
        start_date = date(y, m, 1)
        end_date = date(y, m, last_day)
    else:
        if start_date_str:
            try:
                start_date = datetime.strptime(start_date_str, '%Y-%m-%d').date()
            except ValueError:
                pass
        if end_date_str:
            try:
                end_date = datetime.strptime(end_date_str, '%Y-%m-%d').date()
            except ValueError:
                pass

    selected_pump = request.args.get('pump', '').strip()
    if not selected_pump:
        selected_pump = 'ATC'
    vehicle_id = request.args.get('vehicle_id', type=int)
    pay_status = request.args.get('pay_status', 'all').strip().lower()

    q = db.session.query(VehicleRefuelling, Vehicle).join(Vehicle, VehicleRefuelling.vehicle_id == Vehicle.id)
    if selected_pump and selected_pump != 'all':
        if selected_pump == 'ATC':
            q = q.filter(VehicleRefuelling.fuel_pump == 'ATC')
        elif selected_pump == 'Other':
            q = q.filter((VehicleRefuelling.fuel_pump == 'Other') | (VehicleRefuelling.fuel_pump != 'ATC') | (VehicleRefuelling.fuel_pump.is_(None)) | (VehicleRefuelling.fuel_pump == ''))
        else:
            q = q.filter(VehicleRefuelling.fuel_pump == selected_pump)
    if vehicle_id:
        q = q.filter(VehicleRefuelling.vehicle_id == vehicle_id)

    raw_records = q.all()
    filtered_records = []
    for ref, veh in raw_records:
        r_date = None
        if ref.fuel_date:
            try:
                r_date = datetime.strptime(ref.fuel_date, '%d-%m-%Y').date()
            except ValueError:
                try:
                    r_date = datetime.strptime(ref.fuel_date, '%Y-%m-%d').date()
                except ValueError:
                    pass
        if start_date and r_date and r_date < start_date:
            continue
        if end_date and r_date and r_date > end_date:
            continue
        if pay_status == 'unpaid' and (ref.payment_status or 'unpaid') == 'paid':
            continue
        if pay_status == 'paid' and (ref.payment_status or 'unpaid') != 'paid':
            continue
        filtered_records.append((ref, veh, r_date or date.min))

    # Oldest to newest for billing sequence
    filtered_records.sort(key=lambda x: (x[2], x[0].id))

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow([
        'Sr No', 'Fuel Date', 'Fuel Pump / Dealer', 'Vehicle Number', 'Registration No',
        'Slip / Receipt No', 'Quantity (Litres)', 'Rate (Rs/L)',
        'Total Amount (Rs)', 'Starting KM', 'Ending KM', 'Distance (km)', 'Mileage (km/L)',
        'Payment Status', 'Paid Date', 'Payment Ref', 'Notes'
    ])

    for idx, (ref, veh, dt) in enumerate(filtered_records, start=1):
        writer.writerow([
            idx,
            ref.fuel_date,
            ref.fuel_pump or '',
            veh.vehicle_number,
            veh.registration_number or '',
            ref.receipt_number or '',
            float(ref.fuel_quantity_litres or 0),
            float(ref.fuel_rate_per_litre or 0),
            float(ref.fuel_price_total or 0),
            float(ref.starting_odometer_km or 0),
            float(ref.ending_odometer_km or 0),
            float(ref.distance_km or 0),
            float(ref.mileage_km_per_litre or 0),
            (ref.payment_status or 'unpaid').upper(),
            ref.paid_date or '',
            ref.payment_ref or '',
            ref.notes or ''
        ])

    tot_litres = sum(float(ref.fuel_quantity_litres or 0) for ref, veh, dt in filtered_records)
    tot_amt = sum(float(ref.fuel_price_total or 0) for ref, veh, dt in filtered_records)
    writer.writerow([])
    writer.writerow(['TOTAL', '', '', '', '', '', tot_litres, '', tot_amt, '', '', '', '', '', '', '', ''])

    filename_pump = selected_pump.replace(' ', '_') if selected_pump and selected_pump != 'all' else 'All_Pumps'
    filename = f"Fuel_Bills_{filename_pump}_{cycle or 'custom'}_{month_str}.csv"

    return Response(
        output.getvalue(),
        mimetype='text/csv',
        headers={'Content-Disposition': f'attachment; filename={filename}'}
    )


# ── Route: Toggle or Mark Single Refuelling as Paid ──────────────────
@app.route('/admin/vehicles/refuellings/<int:refuelling_id>/toggle_paid', methods=['POST'])
@admin_required
def admin_refuelling_toggle_paid(refuelling_id):
    from datetime import date, datetime
    ref = VehicleRefuelling.query.get_or_404(refuelling_id)
    data = (request.get_json(silent=True) or {}) if request.is_json else request.form.to_dict()

    curr_status = ref.payment_status or 'unpaid'
    explicit_status = (data.get('status') or '').strip().lower()
    if explicit_status in ('paid', 'unpaid'):
        new_status = explicit_status
    else:
        new_status = 'unpaid' if curr_status == 'paid' else 'paid'

    ref.payment_status = new_status
    if new_status == 'paid':
        req_date = data.get('paid_date')
        if req_date:
            try:
                # If HTML5 date input format YYYY-MM-DD, convert to DD-MM-YYYY
                if '-' in req_date and len(req_date.split('-')[0]) == 4:
                    req_date = datetime.strptime(req_date, '%Y-%m-%d').strftime('%d-%m-%Y')
            except Exception:
                pass
        ref.paid_date = req_date or date.today().strftime('%d-%m-%Y')
        p_ref = data.get('payment_ref') or ''
        ref.payment_ref = p_ref.strip() or None
    else:
        ref.paid_date = None
        ref.payment_ref = None
    db.session.commit()
    clear_cache()

    if request.is_json or request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return jsonify({
            'success': True,
            'refuelling_id': ref.id,
            'payment_status': ref.payment_status,
            'paid_date': ref.paid_date or '',
            'payment_ref': ref.payment_ref or '',
            'amount': float(ref.fuel_price_total or 0),
            'receipt_number': ref.receipt_number or ''
        })

    flash(f"Refuelling #{ref.id} marked as {new_status.upper()}.", "success")
    return redirect(request.referrer or '/admin/vehicles/pumps')


# ── Route: Batch Mark Fuel Slips as Paid ─────────────────────────────
@app.route('/admin/vehicles/pumps/mark_paid', methods=['POST'])
@admin_required
def admin_vehicles_pumps_mark_paid():
    from datetime import date, datetime
    data = (request.get_json(silent=True) or {}) if request.is_json else request.form.to_dict()
    ref_ids_raw = data.get('ref_ids', '')
    if isinstance(ref_ids_raw, str):
        ref_ids = [int(i.strip()) for i in ref_ids_raw.split(',') if i.strip().isdigit()]
    elif isinstance(ref_ids_raw, list):
        ref_ids = [int(i) for i in ref_ids_raw if str(i).isdigit()]
    else:
        ref_ids = []

    req_date = data.get('paid_date')
    if req_date:
        try:
            if '-' in req_date and len(req_date.split('-')[0]) == 4:
                req_date = datetime.strptime(req_date, '%Y-%m-%d').strftime('%d-%m-%Y')
        except Exception:
            pass
    paid_date = req_date or date.today().strftime('%d-%m-%Y')
    payment_ref = (data.get('payment_ref') or '').strip() or None
    mark_as = data.get('status', 'paid')

    updated_ids = []
    total_amount = 0.0
    if ref_ids:
        refs = VehicleRefuelling.query.filter(VehicleRefuelling.id.in_(ref_ids)).all()
        for r in refs:
            r.payment_status = mark_as
            if mark_as == 'paid':
                r.paid_date = paid_date
                r.payment_ref = payment_ref
            else:
                r.paid_date = None
                r.payment_ref = None
            updated_ids.append(r.id)
            total_amount += float(r.fuel_price_total or 0)
        db.session.commit()
        clear_cache()

    if request.is_json or request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return jsonify({
            'success': True,
            'count': len(updated_ids),
            'ref_ids': updated_ids,
            'status': mark_as,
            'paid_date': paid_date,
            'payment_ref': payment_ref or '',
            'total_amount': total_amount
        })

    flash(f"Successfully marked {len(ref_ids)} fuel slip(s) as {mark_as.upper()}.", "success")
    return redirect(request.referrer or '/admin/vehicles/pumps')


# ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢ÃƒÂ¢Ã¢â‚¬Â¢







def process_cylinder_action(parsed_scans, driver_username, source='qr', scan_dt=None):
    from datetime import datetime
    now = scan_dt or datetime.now()
    driver = driver_username or 'Admin'
    rows_to_append = []
    # Resolve gas types for all scanned UIDs in a single batch lookup
    uids_to_lookup = list(set(
        normalize_gas_bank_uid(s['uid']) if is_gas_bank(s['uid']) else s['uid'].strip().upper()
        for s in parsed_scans
    ))
    cyl_gas_map = {}
    if uids_to_lookup:
        try:
            if os.environ.get('DATABASE_URL'):
                cyls = Cylinder.query.filter(Cylinder.uid.in_(uids_to_lookup)).all()
                for c in cyls:
                    cyl_gas_map[c.uid.strip().upper()] = c.gas_type or ''
            # Fallback to Sheets for missing UIDs
            missing_uids = [u for u in uids_to_lookup if u not in cyl_gas_map]
            if missing_uids:
                sheet_cyls = get_all_cylinders()
                for c in sheet_cyls:
                    uid_up = c['uid'].strip().upper()
                    if uid_up in missing_uids:
                        cyl_gas_map[uid_up] = c.get('gas_type', '')
        except Exception as ge:
            print("[scan] Error looking up gas types for submit scan batch:", ge)
    
    # Format rows for Sheets append
    for s in parsed_scans:
        uid = s['uid']
        if is_gas_bank(uid):
            uid = normalize_gas_bank_uid(uid)
        uid_norm = uid.strip().upper()
        gas_val = s.get('override_gas') or cyl_gas_map.get(uid_norm, '')
        
        # Source fix: auto-fill collection scans with blank gas from registry, then from last known scan gas
        if not gas_val and s.get('action') == 'Collection':
            if os.environ.get('DATABASE_URL'):
                alias_rec = CylinderAlias.query.filter_by(alias_name=uid_norm).first()
                if alias_rec:
                    c_alias = Cylinder.query.get(alias_rec.cylinder_id)
                    if c_alias and (c_alias.gas_type or '').strip():
                        gas_val = c_alias.gas_type.strip().upper()
            if not gas_val and os.environ.get('DATABASE_URL'):
                last_s = Scan.query.filter(
                    Scan.cylinder_uid.ilike(uid_norm),
                    Scan.gas_type.isnot(None),
                    Scan.gas_type != ''
                ).order_by(Scan.id.desc()).first()
                if last_s and (last_s.gas_type or '').strip():
                    gas_val = last_s.gas_type.strip().upper()

        rows_to_append.append([
            now.strftime('%d-%m-%Y'),
            now.strftime('%H:%M:%S'),
            driver,
            s['action'],
            uid,
            s['cust_val'],
            gas_val
        ])
    
    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ VALIDATE SCANS ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
    if os.environ.get('DATABASE_URL'):
        # Database-first validation: Check if collecting already in depot or delivering already delivered
        for row_data in rows_to_append:
            scan_action = row_data[3]
            scan_uid    = row_data[4]
            if scan_action == 'Collection':
                c_db = Cylinder.query.filter(Cylinder.uid.ilike(scan_uid)).first()
                if c_db:
                    if c_db.status in ['Empty', 'Filled'] or c_db.location == 'Depot':
                        return f"Validation Error: Cylinder '{scan_uid}' is already at the Depot (status: {c_db.status or 'Empty'}). Cannot collect twice.", 400
                else:
                    latest_scan = Scan.query.filter(Scan.cylinder_uid.ilike(scan_uid)).order_by(Scan.id.desc()).first()
                    if latest_scan and latest_scan.action == 'Collection':
                        return f"Validation Error: Cylinder '{scan_uid}' is already at the Depot according to scan logs. Cannot collect twice.", 400
            elif scan_action == 'Delivery':
                c_db = Cylinder.query.filter(Cylinder.uid.ilike(scan_uid)).first()
                if not c_db:
                    alias_obj = CylinderAlias.query.filter_by(alias_name=scan_uid.upper()).first()
                    if alias_obj:
                        c_db = Cylinder.query.get(alias_obj.cylinder_id)
                if c_db and c_db.status == 'Delivered':
                    return f"Validation Error: Cylinder '{scan_uid}' is already delivered to {c_db.location or 'Customer'}. Cannot deliver twice.", 400
                elif not c_db:
                    latest_scan = Scan.query.filter(Scan.cylinder_uid.ilike(scan_uid)).order_by(Scan.id.desc()).first()
                    if latest_scan and latest_scan.action == 'Delivery':
                        owner_msg = f" to {latest_scan.customer}" if latest_scan.customer else ""
                        date_msg = f" on {latest_scan.scan_date}" if latest_scan.scan_date else ""
                        return f"Validation Error: Cylinder '{scan_uid}' is already delivered{owner_msg}{date_msg} according to scan logs. Cannot deliver twice.", 400
    else:
        # Fallback validation using Google Sheets
        if cyl_ws is None and doc:
            try:
                cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
            except Exception:
                cyl_ws = None
        if cyl_ws:
            try:
                cyl_rows = cyl_ws.get_all_values()
                cyl_status_map = {}
                for idx, r in enumerate(cyl_rows):
                    if idx == 0:
                        continue
                    if r and r[0].strip():
                        # Col E = status (index 4), Col F = location (index 5)
                        status   = r[4].strip() if len(r) > 4 else 'Active'
                        location = r[5].strip() if len(r) > 5 else 'Depot'
                        cyl_status_map[r[0].strip().upper()] = (status, location)
                
                for row_data in rows_to_append:
                    scan_action = row_data[3]
                    scan_uid    = row_data[4].strip().upper()
                    if scan_action == 'Collection' and scan_uid in cyl_status_map:
                        status, location = cyl_status_map[scan_uid]
                        if status in ['Empty', 'Filled'] or location == 'Depot':
                            return f"Validation Error: Cylinder '{row_data[4]}' is already at the Depot (status: {status}). Cannot collect twice.", 400
                    elif scan_action == 'Delivery' and scan_uid in cyl_status_map:
                        status, location = cyl_status_map[scan_uid]
                        if status == 'Delivered':
                            return f"Validation Error: Cylinder '{row_data[4]}' is already delivered to {location}. Cannot deliver twice.", 400
                    elif scan_action == 'Delivery' and scan_uid not in cyl_status_map:
                        status_info = get_cylinder_status(scan_uid)
                        if status_info.get('status') == 'Delivered':
                            owner_msg = f" to {status_info.get('owner')}" if status_info.get('owner') else ""
                            date_msg = f" on {status_info.get('date')}" if status_info.get('date') else ""
                            return f"Validation Error: Cylinder '{row_data[4]}' is already delivered{owner_msg}{date_msg} according to scan logs. Cannot deliver twice.", 400
            except Exception as se:
                print("[validation] Error validating against Google Sheets registry:", se)
    # ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬ÃƒÂ¢Ã¢â‚¬ÂÃ¢â€šÂ¬
    
    db_written = False
    # Write to database (PostgreSQL) first
    if os.environ.get('DATABASE_URL'):
        try:
            with db.session.no_autoflush:
                for idx_row, row_data in enumerate(rows_to_append):
                    s_date = row_data[0]
                    s_time = row_data[1]
                    scan_driver = row_data[2]
                    scan_action = row_data[3]
                    scan_uid = row_data[4]
                    scan_cust = row_data[5] if len(row_data) > 5 else ''
                    scan_gas = row_data[6] if len(row_data) > 6 else ''
                    s_orig = parsed_scans[idx_row] if idx_row < len(parsed_scans) else {}
                    scan_cyl_type = s_orig.get('cylinder_type') or 'Standard'

                    scan_db = Scan(
                        scan_date=s_date,
                        scan_time=s_time,
                        driver=scan_driver,
                        action=scan_action,
                        cylinder_uid=scan_uid,
                        customer=scan_cust,
                        gas_type=scan_gas,
                        cylinder_type=scan_cyl_type,
                        entry_source=source
                    )
                    db.session.add(scan_db)
                    
                    c_db = Cylinder.query.filter(Cylinder.uid.ilike(scan_uid)).first()
                    if c_db:
                        if scan_action == 'Delivery':
                            c_db.status = 'Delivered'
                            c_db.location = scan_cust or 'Customer'
                        elif scan_action == 'Collection':
                            c_db.status = 'Empty'
                            c_db.location = 'Depot'
                        elif scan_action == 'Filling':
                            c_db.status = 'Filled'
                            c_db.location = 'Depot'
                        elif scan_action == 'Party Refill':
                            c_db.status = 'Party'
                            c_db.location = scan_cust or 'Customer'
                            if scan_cust:
                                c_db.owner = scan_cust
                        c_db.last_activity_date = s_date
                    else:
                        # Check if mapped via alias
                        alias_obj = None
                        try:
                            alias_obj = CylinderAlias.query.filter_by(alias_name=scan_uid.upper()).first()
                        except Exception:
                            pass
                        if not alias_obj and scan_action != 'Party Refill':
                            try:
                                existing_p = PendingCylinderReview.query.filter_by(
                                    entered_id=scan_uid.upper(), status='pending'
                                ).first()
                                if not existing_p:
                                    p_item = PendingCylinderReview(
                                        entered_id=scan_uid.upper(),
                                        scan_date=s_date,
                                        scan_time=s_time,
                                        staff_member=scan_driver,
                                        customer=scan_cust,
                                        action=scan_action,
                                        gas_type=scan_gas,
                                        status='pending'
                                    )
                                    db.session.add(p_item)
                            except Exception as pe:
                                print("[review_queue] Error adding pending review item:", pe)
            db.session.commit()
            clear_cache()
            db_written = True
            print(f"[db] Logged {len(rows_to_append)} scans and updated cylinder registries in DB.")
        except Exception as dbe:
            db.session.rollback()
            print("[db] Error writing scans to DB:", dbe)
            # Self-healing: if entry_source column is missing in DB, add it immediately and retry
            if "entry_source" in str(dbe).lower():
                try:
                    from sqlalchemy import text
                    db.session.execute(text("ALTER TABLE scans ADD COLUMN IF NOT EXISTS entry_source VARCHAR(50) DEFAULT 'qr';"))
                    db.session.commit()
                    clear_cache()
                    print("[db] Added missing entry_source column to scans table. Retrying insert...")
                    with db.session.no_autoflush:
                        for idx_row, row_data in enumerate(rows_to_append):
                            s_date = row_data[0]
                            s_time = row_data[1]
                            scan_driver = row_data[2]
                            scan_action = row_data[3]
                            scan_uid = row_data[4]
                            scan_cust = row_data[5] if len(row_data) > 5 else ''
                            scan_gas = row_data[6] if len(row_data) > 6 else ''
                            s_orig = parsed_scans[idx_row] if idx_row < len(parsed_scans) else {}
                            scan_cyl_type = s_orig.get('cylinder_type') or 'Standard'
                            scan_db = Scan(
                                scan_date=s_date,
                                scan_time=s_time,
                                driver=scan_driver,
                                action=scan_action,
                                cylinder_uid=scan_uid,
                                customer=scan_cust,
                                gas_type=scan_gas,
                                cylinder_type=scan_cyl_type,
                                entry_source=source
                            )
                            db.session.add(scan_db)
                            c_db = Cylinder.query.filter(Cylinder.uid.ilike(scan_uid)).first()
                            if c_db:
                                if scan_action == 'Delivery':
                                    c_db.status = 'Delivered'
                                    c_db.location = scan_cust or 'Customer'
                                elif scan_action == 'Collection':
                                    c_db.status = 'Empty'
                                    c_db.location = 'Depot'
                                elif scan_action == 'Filling':
                                    c_db.status = 'Filled'
                                    c_db.location = 'Depot'
                                c_db.last_activity_date = s_date
                    db.session.commit()
                    clear_cache()
                    db_written = True
                    print("[db] Retry successful after adding entry_source column.")
                except Exception as retry_err:
                    db.session.rollback()
                    return f"Database error logging scans: {str(retry_err)}", 500
            else:
                from sqlalchemy.exc import OperationalError, InterfaceError
                is_connection_error = isinstance(dbe, (OperationalError, InterfaceError)) or "connection" in str(dbe).lower()
                if not is_connection_error:
                    return f"Database error logging scans: {str(dbe)}", 500
    
    # Mirror to Sheets in background
    def background_mirror_scans():
        try:
            global sheet, cyl_ws, doc
            if sheet is None and doc:
                try:
                    sheet = doc.worksheet(SCAN_SHEET_NAME)
                except Exception:
                    pass
            if cyl_ws is None and doc:
                try:
                    cyl_ws = doc.worksheet(CYLINDER_SHEET_NAME)
                except Exception:
                    pass
    
            if sheet and rows_to_append:
                sheets_write_with_retry(sheet.append_rows, rows_to_append)
    
            if cyl_ws and rows_to_append:
                cyl_rows = cyl_ws.get_all_values()
                # Build UID ÃƒÂ¢Ã¢â‚¬Â Ã¢â‚¬â„¢ row index map
                uid_row_map = {}
                for idx, r in enumerate(cyl_rows):
                    if idx == 0:
                        continue
                    if r and r[0].strip():
                        uid_row_map[r[0].strip().upper()] = idx + 1
    
                today_str = datetime.now().strftime('%d-%m-%Y')
                batch_data = []
                for row_data in rows_to_append:
                    scan_uid    = row_data[4].strip().upper()
                    scan_action = row_data[3].strip()
                    scan_cust   = row_data[5].strip() if len(row_data) > 5 else ''
                    row_num = uid_row_map.get(scan_uid)
                    if not row_num:
                        continue  # UID not in registry ÃƒÂ¢Ã¢â€šÂ¬Ã¢â‚¬Â skip silently
                    if scan_action == 'Delivery':
                        new_status   = 'Delivered'
                        new_location = scan_cust or 'Customer'
                    elif scan_action == 'Collection':
                        new_status   = 'Empty'
                        new_location = 'Depot'
                    elif scan_action == 'Filling':
                        new_status   = 'Filled'
                        new_location = 'Depot'
                    else:
                        continue
                    batch_data.append({
                        'range': f'E{row_num}:G{row_num}',
                        'values': [[new_status, new_location, today_str]]
                    })
                if batch_data:
                    sheets_write_with_retry(cyl_ws.batch_update, batch_data)
        except Exception as se:
            print("[sheets] Error mirroring scans to Google Sheets in background:", se)
    
    async_sheets_write(background_mirror_scans)
    
    # Mark driver's active job as Completed (purely internal, no registry change)
    if os.environ.get('DATABASE_URL'):
        try:
            driver_username = session.get('user', {}).get('username', '')
            if not driver_username and driver:
                try:
                    user_obj = User.query.filter((User.name == driver) | (User.username == driver)).first()
                    if user_obj:
                        driver_username = user_obj.username
                except Exception:
                    pass
            if not driver_username:
                driver_username = driver
    
            active_job = DriverJob.query.filter_by(
                driver_username=driver_username, status='Pending'
            ).order_by(DriverJob.queue_position).first()
            if active_job:
                active_job.status = 'Completed'
                active_job.completed_at = datetime.now()
                # Shift remaining queue positions down
                DriverJob.query.filter(
                    DriverJob.driver_username == driver_username,
                    DriverJob.status == 'Pending'
                ).update({'queue_position': DriverJob.queue_position - 1})
                db.session.commit()
                clear_cache()
        except Exception as je:
            db.session.rollback()
            print('[job] Error completing job:', je)
    
    clear_cache()
    return f"{len(parsed_scans)} cylinders saved successfully"

# ================================================================
#  ADMIN MANUAL CYLINDER ENTRY ROUTES
# ================================================================

@app.route('/api/admin/scan/verify', methods=['POST'])
@login_required
def api_admin_scan_verify():
    """Verify a batch of cylinder IDs before manual admin submission."""
    try:
        data = request.json or {}
        raw_uids = data.get('uids', '')
        action = data.get('action', '').strip()

        if not raw_uids or not action:
            return jsonify({'error': 'Missing required fields: enter cylinder IDs and select an action.'}), 400

        # Parse and normalise UIDs
        uid_list = [normalize_gas_bank_uid(u) if is_gas_bank(u) else u.strip().upper()
                    for u in re.split(r'[\r\n,]+', raw_uids) if u.strip()]

        # Detect duplicates within this submission
        seen = set()
        duplicate_ids = set()
        unique_uids = []
        for u in uid_list:
            if u in seen:
                duplicate_ids.add(u)
            else:
                seen.add(u)
                unique_uids.append(u)

        # Batch-fetch cylinder registry safely
        cylinders_db = {}
        if unique_uids:
            try:
                cyls = Cylinder.query.filter(Cylinder.uid.in_(unique_uids)).all()
                for c in cyls:
                    if c and c.uid:
                        cylinders_db[c.uid.strip().upper()] = c
            except Exception as e_cyl:
                print("[verify] Warning querying Cylinder table:", e_cyl)
                try:
                    for c in get_all_cylinders():
                        uid_val = (c.get('uid') or '').strip().upper()
                        if uid_val in unique_uids:
                            cylinders_db[uid_val] = type('CylShim', (), {
                                'uid': uid_val,
                                'gas_type': c.get('gas_type', ''),
                                'status': c.get('status', ''),
                                'location': c.get('location', '')
                            })()
                except Exception as e_c2:
                    print("[verify] get_all_cylinders fallback error:", e_c2)

        selected_customer = data.get('customer', '').strip()

        # Batch-fetch cylinder aliases safely
        aliases_db = {}
        master_cyls = {}
        if unique_uids:
            try:
                aliases_raw = CylinderAlias.query.filter(
                    CylinderAlias.alias_name.in_(unique_uids)).all()
                for a in aliases_raw:
                    if a and a.alias_name and a.cylinder_id:
                        aliases_db[a.alias_name.strip().upper()] = a.cylinder_id
                if aliases_db:
                    m_list = list(set(aliases_db.values()))
                    m_cyls = Cylinder.query.filter(Cylinder.id.in_(m_list)).all()
                    for mc in m_cyls:
                        if mc:
                            master_cyls[mc.id] = mc
            except Exception as e_alias:
                print("[verify] Warning checking CylinderAlias:", e_alias)

        # Batch-query latest transaction scans for all entered UIDs & resolved master IDs
        recent_scans_by_uid = {}
        recent_gas_by_uid = {}
        lookup_uids = set(u.upper() for u in unique_uids)
        for c_item in cylinders_db.values():
            if getattr(c_item, 'uid', None):
                lookup_uids.add(c_item.uid.strip().upper())
        for mc in master_cyls.values():
            if getattr(mc, 'uid', None):
                lookup_uids.add(mc.uid.strip().upper())

        lookup_variants = set()
        for u in lookup_uids:
            lookup_variants.add(u)
            lookup_variants.add(u.upper())
            lookup_variants.add(u.lower())

        if lookup_variants and os.environ.get('DATABASE_URL'):
            try:
                all_scans = Scan.query.filter(
                    Scan.cylinder_uid.in_(list(lookup_variants))
                ).order_by(Scan.id.asc()).all()
                for s in all_scans:
                    u_key = s.cylinder_uid.strip().upper()
                    recent_scans_by_uid[u_key] = s
                    if (s.gas_type or '').strip():
                        recent_gas_by_uid[u_key] = s.gas_type.strip().upper()
            except Exception as e_scans:
                print("[verify] Warning checking historical scans:", e_scans)

        today_str = datetime.now().strftime('%d-%m-%Y')
        results = []

        for entered_id in unique_uids:
            # Duplicate within same submission
            if entered_id in duplicate_ids:
                results.append({
                    'entered_id': entered_id,
                    'master_id': entered_id,
                    'status': 'Duplicate',
                    'registry_gas': '',
                    'resolved_gas': '',
                    'cyl_status': '',
                    'cyl_location': '',
                    'result_msg': 'Duplicate — will not be submitted twice.',
                    'error': True,
                    'is_duplicate': True,
                    'is_gas_bank': is_gas_bank(entered_id),
                })
                continue

            c = cylinders_db.get(entered_id)
            master_id = entered_id
            via_alias = False

            if not c and entered_id in aliases_db:
                c = master_cyls.get(aliases_db[entered_id])
                if c:
                    master_id = (getattr(c, 'uid', '') or '').strip().upper() or entered_id
                    via_alias = True

            # Check historical scan for this UID (critical for unregistered and registered cylinders)
            hist_scan = recent_scans_by_uid.get(master_id) or recent_scans_by_uid.get(entered_id)
            last_customer = None
            last_date = None
            last_gas = ''
            last_cyl_type = 'Standard'
            cyl_status = ''
            cyl_location = ''

            if hist_scan:
                last_date = hist_scan.scan_date
                last_gas = (hist_scan.gas_type or '').strip().upper()
                last_cyl_type = hist_scan.cylinder_type or 'Standard'
                if hist_scan.action == 'Delivery':
                    last_customer = (hist_scan.customer or '').strip()
                    cyl_status = 'Delivered'
                    cyl_location = last_customer
                elif hist_scan.action == 'Collection':
                    last_customer = ''
                    cyl_status = 'Empty'
                    cyl_location = 'Depot'
                elif hist_scan.action == 'Filling':
                    last_customer = ''
                    cyl_status = 'Filled'
                    cyl_location = 'Depot'
            elif c:
                cyl_status = getattr(c, 'status', '') or ''
                cyl_location = getattr(c, 'location', '') or ''
                last_cyl_type = getattr(c, 'cylinder_type', '') or 'Standard'
                if cyl_status == 'Delivered' and cyl_location and cyl_location != 'Depot':
                    last_customer = cyl_location
            else:
                status_info = get_cylinder_status(entered_id)
                cyl_status = status_info.get('status', 'Empty')
                owner = status_info.get('owner')
                if status_info.get('date'):
                    last_date = status_info.get('date')
                if cyl_status == 'Delivered' and owner and owner != 'Depot':
                    last_customer = owner
                    cyl_location = owner
                else:
                    cyl_location = 'Depot'
                status_gas = (status_info.get('gas_type') or '').strip().upper()
                if status_gas and not last_gas:
                    last_gas = status_gas

            latest_scan_gas = recent_gas_by_uid.get(master_id) or recent_gas_by_uid.get(entered_id) or last_gas or ''
            reg_gas = (getattr(c, 'gas_type', '') or '').strip() if c else ''
            resolved_gas = (latest_scan_gas or reg_gas or '') if action == 'Collection' else (reg_gas or latest_scan_gas or '')
            registry_gas = reg_gas or last_gas or ''

            error = False
            is_warning = False
            status_label = ('Registered (via alias)' if via_alias else 'Registered') if c else 'Unregistered'
            result_msg = ''

            if action == 'Collection':
                if (hist_scan and hist_scan.action == 'Delivery') or (cyl_status == 'Delivered' and last_customer):
                    # Currently delivered to customer — valid collection!
                    result_msg = f"Ready to collect from {last_customer}."
                elif hist_scan and hist_scan.action == 'Collection':
                    error = True
                    status_label = 'Error'
                    if hist_scan.scan_date == today_str:
                        prev_info = f" from {hist_scan.customer}" if hist_scan.customer else ""
                        result_msg = f"Already collected today{prev_info}. Cannot collect twice."
                    else:
                        prev_info = f" from {hist_scan.customer} on {hist_scan.scan_date}" if hist_scan.customer else ""
                        result_msg = f"Already at Depot (collected{prev_info}). Cannot collect twice."
                elif (hist_scan and hist_scan.action == 'Filling') or (c and (cyl_status in ('Empty', 'Filled') or cyl_location == 'Depot')):
                    error = True
                    status_label = 'Error'
                    result_msg = f"Already at Depot (status: {cyl_status or 'Empty'}). Cannot collect twice."
                else:
                    # Unregistered cylinder with 0 past record
                    status_label = 'Unregistered'
                    result_msg = "Unregistered cylinder (No delivery history)."

            elif action == 'Delivery':
                if (hist_scan and hist_scan.action == 'Delivery') or (cyl_status == 'Delivered' and last_customer):
                    error = True
                    status_label = 'Error'
                    target_cust = last_customer or (cyl_location if cyl_location != 'Depot' else 'customer')
                    date_info = f" on {last_date}" if last_date else ""
                    result_msg = f"Already delivered to {target_cust}{date_info}. Must collect first."
                else:
                    result_msg = "Ready to submit."

            else:
                # Other actions (Filling, Party Refill, etc.)
                result_msg = "Ready to submit."

            results.append({
                'entered_id': entered_id,
                'master_id': master_id,
                'status': status_label,
                'registry_gas': registry_gas,
                'resolved_gas': resolved_gas,
                'cylinder_type': last_cyl_type,
                'cyl_status': cyl_status,
                'cyl_location': cyl_location,
                'last_customer': last_customer or '',
                'last_delivery_date': last_date or '',
                'customer_mismatch': False,
                'result_msg': result_msg,
                'error': error,
                'is_warning': is_warning,
                'is_duplicate': False,
                'is_gas_bank': is_gas_bank(entered_id),
            })

        # Add duplicate entries at the end
        for dup_id in duplicate_ids:
            results.append({
                'entered_id': dup_id, 'master_id': dup_id,
                'status': 'Duplicate', 'registry_gas': '', 'resolved_gas': '',
                'cyl_status': '', 'cyl_location': '',
                'last_customer': '', 'last_delivery_date': '',
                'customer_mismatch': False,
                'result_msg': 'Duplicate — will not be submitted twice.',
                'error': True, 'is_duplicate': True,
                'is_gas_bank': is_gas_bank(dup_id),
            })

        # Calculate customer detection & cross-check for Collection
        suggested_customer = ''
        has_customer_conflict = False
        detected_customers = {}
        no_history_count = 0

        if action == 'Collection':
            for res in results:
                if res.get('error') or res.get('is_duplicate'):
                    continue
                cust = (res.get('last_customer') or '').strip()
                if cust and cust.lower() not in ('depot', 'unknown', '—', ''):
                    if cust not in detected_customers:
                        detected_customers[cust] = []
                    detected_customers[cust].append(res['entered_id'])
                else:
                    no_history_count += 1

            if detected_customers:
                suggested_customer = max(detected_customers.keys(), key=lambda k: len(detected_customers[k]))
                if len(detected_customers) > 1:
                    has_customer_conflict = True

            effective_target = selected_customer or suggested_customer
            if effective_target:
                for res in results:
                    if res.get('error') or res.get('is_duplicate'):
                        continue
                    cust = (res.get('last_customer') or '').strip()
                    if cust and cust.lower() not in ('depot', 'unknown', '—', '') and cust.lower() != effective_target.lower():
                        res['customer_mismatch'] = True
                        res['mismatch_msg'] = f"Belongs to {cust}, not {effective_target}"

        return jsonify({
            'results': results,
            'suggested_customer': suggested_customer if action == 'Collection' else '',
            'has_customer_conflict': has_customer_conflict if action == 'Collection' else False,
            'customer_groups': detected_customers if action == 'Collection' else {},
            'no_history_count': no_history_count if action == 'Collection' else 0
        })
    except Exception as e:
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Verification failed: {str(e)}'}), 500



@app.route('/api/admin/scan/search_cylinder', methods=['POST'])
@login_required
def api_admin_scan_search_cylinder():
    """Search cylinder registry by partial UID for the inline mapping panel."""
    data = request.json or {}
    query = data.get('query', '').strip()
    if len(query) < 2:
        return jsonify({'results': []})
    cyls = Cylinder.query.filter(
        Cylinder.uid.ilike(f'%{query}%')
    ).limit(20).all()
    return jsonify({'results': [{
        'uid': c.uid,
        'gas_type': c.gas_type or '',
        'status': c.status or '',
        'location': c.location or '',
    } for c in cyls]})


@app.route('/api/admin/scan/submit_manual', methods=['POST'])
@login_required
def api_admin_scan_submit_manual():
    """Submit a verified batch of cylinder IDs entered manually by an admin."""
    data = request.json or {}
    action          = data.get('action', '').strip()
    customer        = data.get('customer', '').strip()
    items           = data.get('items', [])
    driver_username = session.get('user', {}).get('username', '')
    admin_name      = session.get('user', {}).get('name', 'Admin')

    if not items or not action:
        return jsonify({'error': 'Missing required fields'}), 400

    parsed_scans = []
    counts = {'registered': 0, 'unregistered': 0, 'mapped': 0, 'failed': 0}

    try:
        for item in items:
            entered_id      = item.get('entered_id', '').strip().upper()
            entered_id      = normalize_gas_bank_uid(entered_id) if is_gas_bank(entered_id) else entered_id
            master_id       = item.get('master_id', '').strip().upper() or entered_id
            master_id       = normalize_gas_bank_uid(master_id) if is_gas_bank(master_id) else master_id
            transaction_gas = item.get('transaction_gas', '').strip()
            item_cyl_type   = (item.get('cylinder_type') or 'Standard').strip()
            registry_status = item.get('registry_status', 'unregistered')
            save_alias      = item.get('save_alias', False)

            c = Cylinder.query.filter(Cylinder.uid.ilike(master_id)).first()

            if c:
                # ── Registered or Mapped ─────────────────────────────────────
                if save_alias and entered_id and entered_id != master_id:
                    conflict = CylinderAlias.query.filter_by(
                        alias_name=entered_id).first()
                    if not conflict:
                        db.session.add(CylinderAlias(
                            cylinder_id=c.id,
                            alias_name=entered_id,
                            created_by=admin_name
                        ))
                if registry_status == 'mapped':
                    counts['mapped'] += 1
                else:
                    counts['registered'] += 1
            else:
                # ── Unregistered — NO Cylinder master record created ──────────
                counts['unregistered'] += 1

            uid_for_scan = master_id if c else entered_id
            parsed_scans.append({
                'uid':           uid_for_scan,
                'action':        action,
                'cust_val':      customer if action in ('Delivery', 'Collection', 'Party Refill') else '',
                'override_gas':  transaction_gas,
                'cylinder_type': item_cyl_type or 'Standard',
            })

        db.session.commit()

        clear_cache()

    except Exception as e:
        db.session.rollback()
        return jsonify({'error': 'Failed, please try again.'}), 500

    # Run through existing permanent transaction + Accounts logic
    try:
        now = datetime.now()
        d_str = now.strftime('%d-%m-%Y')
        t_str = now.strftime('%H:%M:%S')
        today_compact = now.strftime('%Y%m%d')
        driver = driver_username or admin_name or 'Admin'

        msg = process_cylinder_action(
            parsed_scans, driver, source='admin_manual', scan_dt=now)
        if isinstance(msg, tuple):
            return jsonify({'error': msg[0]}), msg[1]

        submitted = len(parsed_scans)

        # ── Create CustomerMap Batch for Receipts Section (/admin/receipts) ──
        if os.environ.get('DATABASE_URL') and parsed_scans:
            try:
                all_uids_str = ', '.join(s['uid'] for s in parsed_scans)
                cmap_record = CustomerMap(
                    scan_date=d_str,
                    scan_time=t_str,
                    driver=driver,
                    action=action,
                    count=len(parsed_scans),
                    uids=all_uids_str,
                    customer=customer if action in ('Delivery', 'Collection', 'Party Refill') else ('Depot' if action == 'Filling' else ''),
                    send_receipt=False,
                    receipt_status=''
                )
                db.session.add(cmap_record)
                db.session.commit()
                clear_cache()
                print(f"[receipts] Created CustomerMap record for manual batch ({len(parsed_scans)} items).")

                # Background mirror to Customer Map Sheet
                def background_mirror_cmap():
                    try:
                        global map_ws, doc
                        if map_ws is None and doc:
                            try:
                                map_ws = doc.worksheet('Customer Map')
                            except Exception:
                                pass
                        if map_ws:
                            map_row = [
                                d_str,
                                t_str,
                                driver,
                                action,
                                str(len(parsed_scans)),
                                all_uids_str,
                                customer if action in ('Delivery', 'Collection', 'Party Refill') else ('Depot' if action == 'Filling' else ''),
                                'FALSE',
                                ''
                            ]
                            sheets_write_with_retry(map_ws.append_rows, [map_row])
                    except Exception as s_err:
                        print("[sheets] Error mirroring CustomerMap to Sheets:", s_err)

                async_sheets_write(background_mirror_cmap)
            except Exception as cmap_err:
                db.session.rollback()
                print(f"[receipts] Error creating CustomerMap record: {cmap_err}")

        # ── Create Accounts Batch for billable dispatches only (Delivery & Party Refill) ───
        batch_ref = ''
        accounts_count = 0
        if os.environ.get('DATABASE_URL') and parsed_scans and action in ('Delivery', 'Party Refill'):
            try:
                batch_ref = generate_accounts_batch_ref(d_str, now)

                acct_batch = AccountsBatch(
                    batch_ref=batch_ref,
                    batch_date=d_str,
                    batch_time=t_str,
                    customer=customer or ('Depot' if action == 'Filling' else 'Direct'),
                    admin_name=admin_name,
                    status='Pending',
                    notes=f"Admin manual entry ({action})"
                )
                db.session.add(acct_batch)
                db.session.flush()  # get acct_batch.id

                for item in items:
                    master_id = item.get('master_id', '').strip().upper() or item.get('entered_id', '').strip().upper()
                    t_gas = item.get('transaction_gas', '').strip()
                    t_cyl_type = (item.get('cylinder_type') or 'Standard').strip()
                    r_status = item.get('registry_status', 'unregistered')

                    if r_status == 'mapped':
                        item_status = 'Mapped'
                    elif r_status == 'unregistered':
                        item_status = 'Unregistered'
                    else:
                        item_status = 'Registered'

                    db.session.add(AccountsBatchItem(
                        batch_id=acct_batch.id,
                        cylinder_uid=master_id,
                        gas_type=t_gas,
                        cylinder_type=t_cyl_type or 'Standard',
                        status=item_status
                    ))
                    accounts_count += 1

                db.session.commit()

                clear_cache()
                print(f"[accounts] Created manual batch {batch_ref} with {accounts_count} items.")
            except Exception as acct_err:
                db.session.rollback()
                print(f"[accounts] Error creating accounts batch: {acct_err}")

        return jsonify({
            'success':    True,
            'message':    msg,
            'submitted':  submitted,
            'registered': counts['registered'],
            'mapped':     counts['mapped'],
            'unregistered': counts['unregistered'],
            'failed':     counts['failed'],
            'accounts_created': accounts_count,
            'batch_ref':  batch_ref,
        })
    except Exception as e:
        return jsonify({'error': 'Failed, please try again.'}), 500


# ── Route: Full Data Backup Export (ZIP of CSVs) ─────────────────────
@app.route('/admin/backup/export')
@admin_required
def admin_backup_export():
    """Export all key tables as CSV files bundled in a single ZIP download."""
    import io, csv, zipfile
    from datetime import date
    from flask import Response

    today = date.today().strftime('%Y-%m-%d')
    zip_buffer = io.BytesIO()

    def rows_to_csv(headers, rows):
        buf = io.StringIO()
        w = csv.writer(buf)
        w.writerow(headers)
        for row in rows:
            w.writerow(row)
        return buf.getvalue().encode('utf-8-sig')  # BOM for Excel compatibility

    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zf:

        # 1. Vehicles
        vehicles = Vehicle.query.order_by(Vehicle.vehicle_number).all()
        zf.writestr(f'vehicles_{today}.csv', rows_to_csv(
            ['ID', 'Vehicle Number', 'Registration', 'Type', 'Fuel Type', 'Status', 'Notes'],
            [(v.id, v.vehicle_number, v.registration_number or '', v.vehicle_type or '',
              v.fuel_type or '', v.status or '', v.notes or '') for v in vehicles]
        ))

        # 2. Vehicle Refuellings
        refuellings = VehicleRefuelling.query.order_by(
            VehicleRefuelling.vehicle_id, VehicleRefuelling.fuel_date
        ).all()
        zf.writestr(f'vehicle_refuellings_{today}.csv', rows_to_csv(
            ['ID', 'Vehicle ID', 'Date', 'Qty (L)', 'Total Price', 'Rate/L',
             'Start KM', 'End KM', 'Distance KM', 'KMPL', 'Pump', 'Driver',
             'Receipt', 'Payment Status', 'Paid Date', 'Payment Ref', 'Notes'],
            [(r.id, r.vehicle_id, r.fuel_date,
              float(r.fuel_quantity_litres or 0),
              float(r.fuel_price_total or 0),
              float(r.fuel_rate_per_litre or 0),
              float(r.starting_odometer_km or 0),
              float(r.ending_odometer_km or 0),
              float(r.distance_km or 0),
              float(r.mileage_km_per_litre or 0),
              r.fuel_pump or '', r.driver_name or '', r.receipt_number or '',
              r.payment_status or 'unpaid', r.paid_date or '', r.payment_ref or '',
              r.notes or '') for r in refuellings]
        ))

        # 3. Customers
        customers = Customer.query.order_by(Customer.name).all()
        cust_fields = [c for c in dir(customers[0]) if not c.startswith('_')] if customers else []
        zf.writestr(f'customers_{today}.csv', rows_to_csv(
            ['ID', 'Name', 'Phone', 'Address', 'Area', 'Status', 'Cylinder Type',
             'Outstanding', 'Total Delivered', 'Total Collected', 'Created At'],
            [(c.id,
              getattr(c, 'name', ''),
              getattr(c, 'phone', '') or '',
              getattr(c, 'address', '') or '',
              getattr(c, 'area', '') or '',
              getattr(c, 'status', '') or '',
              getattr(c, 'cylinder_type', '') or '',
              getattr(c, 'outstanding_cylinders', 0) or 0,
              getattr(c, 'total_delivered', 0) or 0,
              getattr(c, 'total_collected', 0) or 0,
              str(getattr(c, 'created_at', '') or '')) for c in customers]
        ))

        # 4. Cylinders
        cylinders = Cylinder.query.order_by(Cylinder.uid).all()
        zf.writestr(f'cylinders_{today}.csv', rows_to_csv(
            ['ID', 'UID', 'Status', 'Customer ID', 'Gas Type', 'Capacity', 'Notes'],
            [(c.id,
              getattr(c, 'uid', ''),
              getattr(c, 'status', '') or '',
              getattr(c, 'customer_id', '') or '',
              getattr(c, 'gas_type', '') or '',
              getattr(c, 'capacity', '') or '',
              getattr(c, 'notes', '') or '') for c in cylinders]
        ))

        # 5. Scans
        scans = Scan.query.order_by(Scan.id.desc()).limit(10000).all()
        zf.writestr(f'scans_{today}.csv', rows_to_csv(
            ['ID', 'Cylinder UID', 'Customer ID', 'Action', 'Driver', 'Scanned At', 'Notes'],
            [(s.id,
              getattr(s, 'cylinder_uid', ''),
              getattr(s, 'customer_id', '') or '',
              getattr(s, 'action', '') or '',
              getattr(s, 'driver', '') or '',
              str(getattr(s, 'scanned_at', '') or ''),
              getattr(s, 'notes', '') or '') for s in scans]
        ))

        # 6. Spare Items
        spares = SpareItem.query.order_by(SpareItem.id).all()
        zf.writestr(f'spare_items_{today}.csv', rows_to_csv(
            ['ID', 'Name', 'Category', 'Quantity', 'Unit', 'Min Stock', 'Notes'],
            [(s.id,
              getattr(s, 'name', ''),
              getattr(s, 'category', '') or '',
              getattr(s, 'quantity', 0) or 0,
              getattr(s, 'unit', '') or '',
              getattr(s, 'min_stock', 0) or 0,
              getattr(s, 'notes', '') or '') for s in spares]
        ))

        # 7. Spare Transactions
        spare_txns = SpareTransaction.query.order_by(SpareTransaction.id.desc()).limit(10000).all()
        zf.writestr(f'spare_transactions_{today}.csv', rows_to_csv(
            ['ID', 'Item ID', 'Type', 'Quantity', 'Date', 'Notes'],
            [(t.id,
              getattr(t, 'spare_item_id', '') or '',
              getattr(t, 'transaction_type', '') or '',
              getattr(t, 'quantity', 0) or 0,
              str(getattr(t, 'transaction_date', '') or ''),
              getattr(t, 'notes', '') or '') for t in spare_txns]
        ))

    zip_buffer.seek(0)
    filename = f'cylinder_backup_{today}.zip'
    return Response(
        zip_buffer.getvalue(),
        mimetype='application/zip',
        headers={'Content-Disposition': f'attachment; filename="{filename}"'}
    )


# ================================================================
#  PENDING CYLINDER REVIEWS (UNMAPPED SCANS WORKFLOW)
# ================================================================

@app.route('/admin/pending_cylinders')
@admin_required
def admin_pending_cylinders():
    status_filter = request.args.get('status', 'pending').strip().lower()
    
    all_items = PendingCylinderReview.query.order_by(PendingCylinderReview.id.desc()).all()
    
    total_pending = sum(1 for i in all_items if i.status == 'pending')
    total_mapped = sum(1 for i in all_items if i.status == 'mapped')
    total_registered = sum(1 for i in all_items if i.status == 'registered')
    total_rejected = sum(1 for i in all_items if i.status == 'rejected')
    
    # Group items into distinct scan batches/logs
    batches_map = {}
    batch_order = []
    
    for item in all_items:
        # Group by scan date, time, staff, customer, action
        b_key = f"{item.scan_date}_{item.scan_time or ''}_{item.staff_member or ''}_{item.customer or ''}_{item.action or ''}"
        if b_key not in batches_map:
            batches_map[b_key] = {
                'key': b_key,
                'scan_date': item.scan_date,
                'scan_time': item.scan_time or '',
                'staff_member': item.staff_member or 'Staff',
                'customer': item.customer or ('Depot' if item.action == 'Filling' else 'Customer'),
                'action': item.action or 'Scan',
                'cylinders': [],
                'pending_ids': [],
                'total_count': 0,
                'pending_count': 0,
                'mapped_count': 0,
                'registered_count': 0,
                'rejected_count': 0,
                'is_all_resolved': False
            }
            batch_order.append(b_key)
        
        batches_map[b_key]['cylinders'].append(item)
        batches_map[b_key]['total_count'] += 1
        if item.status == 'pending':
            batches_map[b_key]['pending_count'] += 1
            batches_map[b_key]['pending_ids'].append(item.id)
        elif item.status == 'mapped':
            batches_map[b_key]['mapped_count'] += 1
        elif item.status == 'registered':
            batches_map[b_key]['registered_count'] += 1
        elif item.status == 'rejected':
            batches_map[b_key]['rejected_count'] += 1

    all_batches = []
    for b_key in batch_order:
        b = batches_map[b_key]
        b['is_all_resolved'] = (b['pending_count'] == 0)
        all_batches.append(b)
        
    total_batches = len(all_batches)
    total_pending_batches = sum(1 for b in all_batches if b['pending_count'] > 0)
    
    # Filter batches based on status_filter
    filtered_batches = []
    for b in all_batches:
        if status_filter == 'pending':
            if b['pending_count'] > 0:
                filtered_batches.append(b)
        elif status_filter == 'mapped':
            if b['mapped_count'] > 0:
                filtered_batches.append(b)
        elif status_filter == 'registered':
            if b['registered_count'] > 0:
                filtered_batches.append(b)
        elif status_filter == 'rejected':
            if b['rejected_count'] > 0:
                filtered_batches.append(b)
        else:
            filtered_batches.append(b)

    products = get_products_config()
    product_options = []
    seen_keys = set()
    for p in products:
        g = (p.get('gas_type') or '').strip().upper()
        c_type = (p.get('cylinder_type') or 'Standard').strip().capitalize()
        name = p.get('name') or g
        key = (g, c_type)
        if g and key not in seen_keys:
            seen_keys.add(key)
            product_options.append({
                'value': g,
                'gas_type': g,
                'cylinder_type': c_type,
                'label': f"{name} ({c_type})" if c_type == 'Dura' or 'dura' in name.lower() else (f"{name} ({c_type})" if 'standard' not in name.lower() and c_type else name)
            })

    return render_template(
        'admin_pending_cylinders.html',
        user=session.get('user'),
        batches=filtered_batches,
        status_filter=status_filter,
        total_pending=total_pending,
        total_mapped=total_mapped,
        total_registered=total_registered,
        total_rejected=total_rejected,
        total_batches=total_batches,
        total_pending_batches=total_pending_batches,
        gas_types=product_options
    )


@app.route('/admin/api/pending_cylinders/search_existing', methods=['POST'])
@admin_required
def admin_api_search_existing_cylinders():
    data = request.json or {}
    q = data.get('query', '').strip()
    if len(q) < 1:
        return jsonify({'results': []})
    
    cyls = Cylinder.query.filter(Cylinder.uid.ilike(f'%{q}%')).limit(15).all()
    return jsonify({'results': [{
        'uid': c.uid,
        'gas_type': c.gas_type or '',
        'status': c.status or '',
        'location': c.location or '',
        'id_history': getattr(c, 'id_history', '') or ''
    } for c in cyls]})


@app.route('/admin/api/pending_cylinders/<int:review_id>/map', methods=['POST'])
@admin_required
def admin_api_pending_cylinder_map(review_id):
    review = PendingCylinderReview.query.get(review_id)
    if not review:
        return jsonify({'error': 'Review entry not found'}), 404
        
    data = request.json or {}
    target_uid = data.get('target_uid', '').strip().upper()
    notes = data.get('notes', '').strip()
    
    if not target_uid:
        return jsonify({'error': 'Please provide an existing cylinder ID to map to.'}), 400
        
    target_c = Cylinder.query.filter(Cylinder.uid.ilike(target_uid)).first()
    if not target_c:
        return jsonify({'error': f'Target cylinder "{target_uid}" not found in registry.'}), 404
        
    admin_name = session.get('user', {}).get('name') or session.get('user', {}).get('username', 'Admin')
    entered_id = review.entered_id.strip().upper()
    
    try:
        # 1. Add alias record if not already present
        conflict = CylinderAlias.query.filter_by(alias_name=entered_id).first()
        if not conflict:
            db.session.add(CylinderAlias(
                cylinder_id=target_c.id,
                alias_name=entered_id,
                created_by=admin_name
            ))
            
        # 2. Update target cylinder's id_history
        hist = (getattr(target_c, 'id_history', '') or '').strip()
        hist_parts = [p.strip() for p in hist.split(',') if p.strip()]
        if entered_id not in hist_parts:
            hist_parts.append(entered_id)
            target_c.id_history = ', '.join(hist_parts)
            
        # 3. Mark review queue entry as mapped
        review.status = 'mapped'
        review.mapped_to_uid = target_c.uid
        review.resolved_by = admin_name
        review.resolved_at = datetime.utcnow()
        if notes:
            review.notes = (review.notes + ' | ' if review.notes else '') + notes
            
        db.session.commit()
        clear_cache()
        return jsonify({
            'success': True,
            'message': f'Successfully mapped "{entered_id}" to "{target_c.uid}". Historical records will now resolve correctly.'
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'Failed to map cylinder: {str(e)}'}), 500


@app.route('/admin/api/pending_cylinders/<int:review_id>/register', methods=['POST'])
@admin_required
def admin_api_pending_cylinder_register(review_id):
    review = PendingCylinderReview.query.get(review_id)
    if not review:
        return jsonify({'error': 'Review entry not found'}), 404
        
    data = request.json or {}
    gas_type = data.get('gas_type', '').strip() or (review.gas_type or 'Unknown')
    cylinder_type = data.get('cylinder_type', 'Standard').strip()
    admin_name = session.get('user', {}).get('name') or session.get('user', {}).get('username', 'Admin')
    entered_id = review.entered_id.strip().upper()
    
    try:
        existing_c = Cylinder.query.filter(Cylinder.uid.ilike(entered_id)).first()
        if existing_c:
            return jsonify({'error': f'Cylinder "{entered_id}" is already registered in the master list.'}), 400
            
        action_status = 'Delivered' if review.action == 'Delivery' else ('Empty' if review.action == 'Collection' else 'Filled')
        location = review.customer if review.action == 'Delivery' else 'Depot'
        
        new_cyl = Cylinder(
            uid=entered_id,
            gas_type=gas_type,
            cylinder_type=cylinder_type,
            owner='Depot',
            status=action_status,
            location=location or 'Depot',
            last_activity_date=review.scan_date,
            id_history=entered_id
        )
        db.session.add(new_cyl)
        
        review.status = 'registered'
        review.resolved_by = admin_name
        review.resolved_at = datetime.utcnow()
        if gas_type:
            review.gas_type = gas_type
            
        db.session.commit()
        clear_cache()
        
        # Mirror to Cylinders Google Sheet in background
        def mirror_new_cyl_sheet():
            try:
                global cyl_ws, doc
                if cyl_ws is None and doc:
                    try:
                        cyl_ws = doc.worksheet('Cylinders')
                    except Exception:
                        pass
                if cyl_ws:
                    sheets_write_with_retry(cyl_ws.append_rows, [[
                        entered_id, gas_type, cylinder_type, 'Depot', action_status, location or 'Depot', review.scan_date
                    ]])
            except Exception as se:
                print("[sheets] Error mirroring registered cylinder:", se)
        async_sheets_write(mirror_new_cyl_sheet)
        
        return jsonify({
            'success': True,
            'message': f'Successfully registered cylinder "{entered_id}" as a new master record.'
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'Failed to register cylinder: {str(e)}'}), 500


@app.route('/admin/api/pending_cylinders/<int:review_id>/reject', methods=['POST'])
@admin_required
def admin_api_pending_cylinder_reject(review_id):
    review = PendingCylinderReview.query.get(review_id)
    if not review:
        return jsonify({'error': 'Review entry not found'}), 404
        
    data = request.json or {}
    reason = data.get('reason', 'Mis-scan / duplicate').strip()
    admin_name = session.get('user', {}).get('name') or session.get('user', {}).get('username', 'Admin')
    
    try:
        review.status = 'rejected'
        review.resolved_by = admin_name
        review.resolved_at = datetime.utcnow()
        review.notes = reason
        
        db.session.commit()
        clear_cache()
        return jsonify({
            'success': True,
            'message': f'Ignored/rejected review entry for "{review.entered_id}".'
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'Failed to reject review entry: {str(e)}'}), 500


@app.route('/admin/api/pending_cylinders/batch_register', methods=['POST'])
@admin_required
def admin_api_pending_cylinder_batch_register():
    data = request.json or {}
    review_ids = data.get('review_ids', [])
    if not review_ids:
        return jsonify({'error': 'No review items provided for batch registration.'}), 400
        
    admin_name = session.get('user', {}).get('name') or session.get('user', {}).get('username', 'Admin')
    registered_count = 0
    
    try:
        reviews = PendingCylinderReview.query.filter(
            PendingCylinderReview.id.in_(review_ids),
            PendingCylinderReview.status == 'pending'
        ).all()
        
        sheet_rows = []
        for r in reviews:
            entered_id = r.entered_id.strip().upper()
            gas_type = r.gas_type or 'Unknown'
            cylinder_type = 'Standard'
            
            existing_c = Cylinder.query.filter(Cylinder.uid.ilike(entered_id)).first()
            if existing_c:
                r.status = 'registered'
                r.resolved_by = admin_name
                r.resolved_at = datetime.utcnow()
                registered_count += 1
                continue
                
            action_status = 'Delivered' if r.action == 'Delivery' else ('Empty' if r.action == 'Collection' else 'Filled')
            location = r.customer if r.action == 'Delivery' else 'Depot'
            
            new_cyl = Cylinder(
                uid=entered_id,
                gas_type=gas_type,
                cylinder_type=cylinder_type,
                owner='Depot',
                status=action_status,
                location=location or 'Depot',
                last_activity_date=r.scan_date,
                id_history=entered_id
            )
            db.session.add(new_cyl)
            
            r.status = 'registered'
            r.resolved_by = admin_name
            r.resolved_at = datetime.utcnow()
            registered_count += 1
            sheet_rows.append([
                entered_id, gas_type, cylinder_type, 'Depot', action_status, location or 'Depot', r.scan_date
            ])
            
        db.session.commit()
        clear_cache()
        
        if sheet_rows:
            def mirror_batch_cyl_sheet():
                try:
                    global cyl_ws, doc
                    if cyl_ws is None and doc:
                        try:
                            cyl_ws = doc.worksheet('Cylinders')
                        except Exception:
                            pass
                    if cyl_ws:
                        sheets_write_with_retry(cyl_ws.append_rows, sheet_rows)
                except Exception as se:
                    print("[sheets] Error mirroring batch registered cylinders:", se)
            async_sheets_write(mirror_batch_cyl_sheet)
            
        return jsonify({
            'success': True,
            'message': f'Successfully registered {registered_count} cylinders into master registry.'
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'error': f'Failed to batch register cylinders: {str(e)}'}), 500


# ====================================================================
#  DAILY TANK READING SYSTEM ROUTES (Phase 2 Rebuild)
#  Note: Never auto-creates/alters DB tables at startup.
#        /admin/tanks/update (BulkTank) remains completely untouched.
# ====================================================================

from models import (
    TankLevelModel,
    TankLevelChartRow,
    TankLevelFactor,
    TankLevelTank,
    TankLevelReading,
)
from services.tank_level_service import (
    VALID_GASES as TANK_VALID_GASES,
    VALID_GAUGE_TYPES as TANK_VALID_GAUGE_TYPES,
    VALID_PRESSURE_UNITS as TANK_VALID_PRESSURE_UNITS,
    GAUGE_PLATE as TANK_GAUGE_PLATE,
    GAUGE_DIRECT as TANK_GAUGE_DIRECT,
    GAUGE_LABELS as TANK_GAUGE_LABELS,
    DEFAULT_FACTORS as TANK_DEFAULT_FACTORS,
    get_ist_now,
    get_ist_today,
    tank_tables_installed,
    normalize_gas_name as normalize_tank_gas,
    normalize_pressure_unit as normalize_tank_pressure_unit,
    convert_tank_reading,
    to_public_conversion_payload,
    format_net_change,
    format_date_display,
    format_reading_display,
    get_tank_full_kg,
    get_previous_valid_reading,
    get_previous_valid_summary,
    get_tank_meta,
    clear_tank_level_cache,
    enrich_readings_with_net_change,
    parse_chart_csv,
)


def _tank_missing_response(is_api=False):
    if is_api:
        return jsonify({
            'success': False,
            'error': 'Tank tables not installed',
            'tables_installed': False,
        }), 503
    html_inner = """
      <div style="padding:32px; background:#fff; border:1px solid #e5e7eb; border-radius:12px; text-align:center; margin:20px auto; max-width:520px; font-family:system-ui,sans-serif;">
        <h2 style="margin:0 0 8px 0; color:#991b1b;">Tank tables not installed</h2>
        <p style="margin:0; color:#4b5563;">Run <code>migrations/007_tank_levels.sql</code> to install the tank level tables.</p>
      </div>
    """
    if isinstance(session.get('user'), dict) and session['user'].get('role') in ('manager', 'owner'):
        return render_template_string("{% extends 'admin_base.html' %}{% block title %}Tanks{% endblock %}{% block content %}" + html_inner + "{% endblock %}"), 200
    return html_inner, 200


@app.route('/tanks/entry', methods=['GET'])
@app.route('/tanks', methods=['GET'])
@login_required
def tank_entry_page():
    """Dedicated mobile & PC Tank Reading Entry screen for all logged-in users."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=False)
    tanks = (
        TankLevelTank.query
        .filter_by(is_active=True)
        .order_by(TankLevelTank.display_order.asc(), TankLevelTank.id.asc())
        .all()
    )
    ist_today = get_ist_today()
    yesterday = ist_today - timedelta(days=1)
    try:
        return render_template(
            'tank_entry.html',
            user=session.get('user'),
            tanks=tanks,
            today_str=ist_today.strftime('%Y-%m-%d'),
            yesterday_str=yesterday.strftime('%Y-%m-%d'),
            gauge_labels=TANK_GAUGE_LABELS,
            embedded_in_admin=False,
        )
    except Exception:
        return render_template_string(
            "<h2>Tank Reading Entry</h2><p>{{ count }} active tank(s) ready for {{ today }}.</p>",
            count=len(tanks),
            today=ist_today.strftime('%Y-%m-%d'),
        )


@app.route('/api/tanks/calculate', methods=['POST'])
@login_required
def api_tank_calculate():
    """Live calculation preview API. Never returns litres."""
    data = request.get_json(silent=True) or {}
    tank_id = data.get('tank_id')
    reading_raw = data.get('reading') if data.get('reading') is not None else data.get('mmwc')
    pressure_raw = data.get('pressure')
    pressure_unit = data.get('pressure_unit', 'kg/cm2')
    gas = data.get('gas', 'Oxygen')
    gauge_type = data.get('gauge_type', TANK_GAUGE_PLATE)
    chart_model = data.get('chart_model') or data.get('model_name') or '13K17VEN'
    full_level_litres = data.get('full_level_litres')
    reading_date_str = data.get('reading_date')

    tank_meta = None
    tables_ok = tank_tables_installed() if tank_id else False
    if tank_id and tables_ok:
        try:
            tank_meta = get_tank_meta(int(tank_id))
        except (ValueError, TypeError):
            tank_meta = None
        if not tank_meta:
            return jsonify({'status': 'error', 'error': 'Tank not found.'}), 404
        gas = tank_meta['gas']
        gauge_type = tank_meta['gauge_type']
        chart_model = tank_meta['chart_model'] or '13K17VEN'
        full_level_litres = tank_meta['full_level_litres']
        if not data.get('pressure_unit'):
            pressure_unit = tank_meta['default_pressure_unit']

    calc = convert_tank_reading(
        gas=gas,
        gauge_type=gauge_type,
        reading_raw=reading_raw,
        pressure_raw=pressure_raw,
        pressure_unit=pressure_unit,
        chart_model=chart_model,
        full_level_litres=full_level_litres,
    )
    payload = to_public_conversion_payload(calc)
    if tank_meta and calc.get('status') not in ('error', 'below chart range') and tables_ok:
        try:
            ref_date = datetime.strptime(reading_date_str, '%Y-%m-%d').date() if reading_date_str else get_ist_today()
        except ValueError:
            ref_date = get_ist_today()
        prev_r = get_previous_valid_summary(tank_meta['id'], ref_date)
        payload['net_change'] = format_net_change(calc.get('kg_raw'), ref_date, prev_r, is_test=False)
    status_code = 400 if calc.get('status') == 'error' else 200
    return jsonify(payload), status_code


@app.route('/api/tanks/active_list', methods=['GET'])
@login_required
def api_tanks_active_list():
    """Return active tanks, target date readings, and last valid reading summary (no litres)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)

    ist_today = get_ist_today()
    date_str = (request.args.get('date') or ist_today.strftime('%Y-%m-%d')).strip()
    try:
        target_date = datetime.strptime(date_str, '%Y-%m-%d').date()
    except ValueError:
        target_date = ist_today

    tanks = (
        TankLevelTank.query
        .filter_by(is_active=True)
        .order_by(TankLevelTank.display_order.asc(), TankLevelTank.id.asc())
        .all()
    )
    tank_ids = [t.id for t in tanks]
    readings_map = {}
    last_valid_map = {}

    if tank_ids:
        for r in TankLevelReading.query.filter(
            TankLevelReading.tank_id.in_(tank_ids),
            TankLevelReading.reading_date == target_date,
        ).all():
            readings_map[r.tank_id] = r

        prior_valid = (
            TankLevelReading.query
            .filter(
                TankLevelReading.tank_id.in_(tank_ids),
                TankLevelReading.reading_date < target_date,
                TankLevelReading.is_test.is_(False),
                TankLevelReading.kg.isnot(None),
            )
            .order_by(TankLevelReading.tank_id.asc(), TankLevelReading.reading_date.desc(), TankLevelReading.id.desc())
            .all()
        )
        for pr in prior_valid:
            if pr.tank_id not in last_valid_map:
                last_valid_map[pr.tank_id] = pr

    out_tanks = []
    not_reported = []
    completed = 0
    for t in tanks:
        cur_r = readings_map.get(t.id)
        prev_r = last_valid_map.get(t.id)
        full_kg = get_tank_full_kg(
            t.gas,
            t.gauge_type,
            chart_model=t.chart_model or '13K17VEN',
            full_level_litres=float(t.full_level_litres) if t.full_level_litres is not None else None,
        )
        if cur_r:
            completed += 1
            cur_dict = cur_r.to_public_dict()
            cur_dict.update(format_net_change(
                float(cur_r.kg) if cur_r.kg is not None else None,
                cur_r.reading_date,
                prev_r,
                is_test=bool(cur_r.is_test),
            ))
            cur_dict['pct_full'] = (
                round((float(cur_r.kg) / full_kg) * 100.0, 1)
                if (cur_r.kg is not None and full_kg and full_kg > 0)
                else None
            )
            cur_dict['reading_display'] = format_reading_display(
                cur_dict['gauge_reading'], cur_dict['gauge_unit'], cur_dict['gauge_type_used']
            )
        else:
            cur_dict = None
            not_reported.append({'id': t.id, 'name': t.name, 'gas': t.gas})

        prev_summary = None
        if prev_r:
            days_ago = max(1, (target_date - prev_r.reading_date).days)
            prev_summary = {
                'kg': round(float(prev_r.kg), 1),
                'reading_date': prev_r.reading_date.strftime('%Y-%m-%d'),
                'reading_date_short': prev_r.reading_date.strftime('%d %b'),
                'reading_date_fmt': format_date_display(prev_r.reading_date),
                'days_ago': days_ago,
            }

        t_dict = t.to_dict()
        t_dict['full_kg'] = full_kg
        t_dict['reported_today'] = cur_r is not None
        t_dict['reading'] = cur_dict
        t_dict['last_valid'] = prev_summary
        t_dict['hint'] = f"Read the {t.gas} scale" if t.gauge_type == TANK_GAUGE_DIRECT else ''
        out_tanks.append(t_dict)

    return jsonify({
        'tables_installed': True,
        'date': target_date.strftime('%Y-%m-%d'),
        'today_ist': ist_today.strftime('%Y-%m-%d'),
        'total': len(out_tanks),
        'completed': completed,
        'not_reported': not_reported,
        'tanks': out_tanks,
    })


def _save_single_reading_internal(tank, reading_date: date, reading_raw, pressure_raw, pressure_unit, notes: str, allow_update: bool, recorded_by: str):
    """Shared server save helper used by single save & batch save."""
    p_unit = pressure_unit or tank.default_pressure_unit or 'kg/cm2'
    calc = convert_tank_reading(
        gas=tank.gas,
        gauge_type=tank.gauge_type,
        reading_raw=reading_raw,
        pressure_raw=pressure_raw,
        pressure_unit=p_unit,
        chart_model=tank.chart_model or '13K17VEN',
        full_level_litres=float(tank.full_level_litres) if tank.full_level_litres is not None else None,
    )
    if calc.get('status') == 'error':
        return None, calc.get('error', 'Invalid reading'), 400, False

    existing = TankLevelReading.query.filter_by(tank_id=tank.id, reading_date=reading_date).first()
    if existing and not allow_update:
        return existing.to_public_dict(), f"A reading for {tank.name} on {reading_date.strftime('%d-%m-%Y')} already exists.", 200, True

    now_ist = get_ist_now()
    now_time = now_ist.time().replace(microsecond=0)

    if existing and allow_update:
        row = existing
        row.reading_time = now_time
        row.gauge_reading = calc['gauge_reading']
        row.gauge_unit = calc['gauge_unit']
        row.pressure_value = calc['pressure_value']
        row.pressure_unit = calc['pressure_unit']
        row.kg = calc['kg_raw']
        row.sm3 = calc['sm3_raw']
        row.chart_model_used = calc['chart_model_used']
        row.gauge_type_used = calc['gauge_type']
        row.kg_per_litre_used = calc['kg_per_litre_used']
        row.sm3_per_kg_used = calc['sm3_per_kg_used']
        row.status = calc['status']
        row.is_test = False
        row.recorded_by = recorded_by or row.recorded_by
        if notes is not None and str(notes).strip() != '':
            row.notes = str(notes).strip()
        row.updated_at = datetime.utcnow()
    else:
        row = TankLevelReading(
            tank_id=tank.id,
            reading_date=reading_date,
            reading_time=now_time,
            gauge_reading=calc['gauge_reading'],
            gauge_unit=calc['gauge_unit'],
            pressure_value=calc['pressure_value'],
            pressure_unit=calc['pressure_unit'],
            kg=calc['kg_raw'],
            sm3=calc['sm3_raw'],
            chart_model_used=calc['chart_model_used'],
            gauge_type_used=calc['gauge_type'],
            kg_per_litre_used=calc['kg_per_litre_used'],
            sm3_per_kg_used=calc['sm3_per_kg_used'],
            status=calc['status'],
            is_test=False,
            recorded_by=recorded_by or None,
            notes=str(notes).strip() if notes else None,
        )
        db.session.add(row)

    db.session.flush()
    prev_r = get_previous_valid_reading(tank.id, reading_date)
    net_info = format_net_change(
        float(row.kg) if row.kg is not None else None,
        row.reading_date,
        prev_r,
        is_test=bool(row.is_test),
    )
    out = row.to_public_dict()
    out.update(net_info)
    out['warnings'] = calc.get('warnings', [])
    return out, None, 200, False


@app.route('/api/tanks/reading/save', methods=['POST'])
@login_required
def api_tank_reading_save():
    """Save or update one tank reading per tank per day. Never returns litres."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)

    data = request.get_json(silent=True) or {}
    tank_id = data.get('tank_id')
    reading_date_str = (data.get('reading_date') or get_ist_today().strftime('%Y-%m-%d')).strip()
    reading_raw = data.get('reading') if data.get('reading') is not None else data.get('mmwc')
    pressure_raw = data.get('pressure')
    pressure_unit = data.get('pressure_unit')
    notes = data.get('notes', '')
    allow_update = bool(data.get('allow_update', False))

    if not tank_id:
        return jsonify({'success': False, 'error': 'Tank selection is required.'}), 400

    try:
        tank = TankLevelTank.query.get(int(tank_id))
    except (ValueError, TypeError):
        tank = None
    if not tank or not tank.is_active:
        return jsonify({'success': False, 'error': 'Selected tank not found or inactive.'}), 404

    try:
        reading_date = datetime.strptime(reading_date_str, '%Y-%m-%d').date()
    except ValueError:
        return jsonify({'success': False, 'error': 'Invalid reading_date (must be YYYY-MM-DD).'}), 400

    ist_today = get_ist_today()
    if reading_date > ist_today:
        return jsonify({'success': False, 'error': f'Reading date cannot be in the future (IST today is {ist_today.strftime("%d-%m-%Y")}).'}), 400

    user_info = session.get('user') if isinstance(session.get('user'), dict) else {}
    recorded_by = user_info.get('username') or user_info.get('name') or ''

    try:
        out, err_msg, code, needs_confirm = _save_single_reading_internal(
            tank, reading_date, reading_raw, pressure_raw, pressure_unit, notes, allow_update, recorded_by
        )
        if needs_confirm:
            db.session.rollback()
            return jsonify({
                'success': False,
                'requires_update_confirmation': True,
                'message': err_msg,
                'existing': out,
            }), 200
        if err_msg:
            db.session.rollback()
            return jsonify({'success': False, 'error': err_msg}), code
        db.session.commit()
        clear_tank_level_cache('readings')
        return jsonify({
            'success': True,
            'reading': out,
            'warnings': out.get('warnings', []),
        })
    except Exception as e:
        db.session.rollback()
        return jsonify({'success': False, 'error': f'Database save error: {str(e)}'}), 500


@app.route('/api/tanks/readings/batch-save', methods=['POST'])
@login_required
def api_tank_readings_batch_save():
    """Batch save with independent per-row validation (a bad row never blocks good rows)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)

    data = request.get_json(silent=True) or {}
    readings_list = data.get('readings') or []
    reading_date_str = (data.get('reading_date') or get_ist_today().strftime('%Y-%m-%d')).strip()
    batch_allow_update = bool(data.get('allow_update', False))

    try:
        reading_date = datetime.strptime(reading_date_str, '%Y-%m-%d').date()
    except ValueError:
        return jsonify({'success': False, 'error': 'Invalid reading_date (must be YYYY-MM-DD).'}), 400

    ist_today = get_ist_today()
    if reading_date > ist_today:
        return jsonify({'success': False, 'error': f'Reading date cannot be in the future (IST today is {ist_today.strftime("%d-%m-%Y")}).'}), 400

    user_info = session.get('user') if isinstance(session.get('user'), dict) else {}
    recorded_by = user_info.get('username') or user_info.get('name') or ''

    results = []
    saved_count = 0
    failed_count = 0

    for item in readings_list:
        tank_id = item.get('tank_id')
        reading_raw = item.get('reading') if item.get('reading') is not None else item.get('mmwc')
        pressure_raw = item.get('pressure')
        pressure_unit = item.get('pressure_unit')
        notes = item.get('notes', '')
        allow_update = bool(item.get('allow_update', batch_allow_update))

        # Skip blank rows
        if reading_raw is None or str(reading_raw).strip() == '':
            continue

        try:
            tank = TankLevelTank.query.get(int(tank_id))
        except (ValueError, TypeError):
            tank = None

        if not tank or not tank.is_active:
            failed_count += 1
            results.append({'tank_id': tank_id, 'success': False, 'error': 'Tank not found or inactive.'})
            continue

        try:
            out, err_msg, code, needs_confirm = _save_single_reading_internal(
                tank, reading_date, reading_raw, pressure_raw, pressure_unit, notes, allow_update, recorded_by
            )
            if needs_confirm:
                db.session.rollback()
                failed_count += 1
                results.append({
                    'tank_id': tank.id,
                    'tank_name': tank.name,
                    'success': False,
                    'requires_update_confirmation': True,
                    'error': err_msg,
                    'existing': out,
                })
                continue
            if err_msg:
                db.session.rollback()
                failed_count += 1
                results.append({'tank_id': tank.id, 'tank_name': tank.name, 'success': False, 'error': err_msg})
                continue
            db.session.commit()
            clear_tank_level_cache('readings')
            saved_count += 1
            results.append({
                'tank_id': tank.id,
                'tank_name': tank.name,
                'success': True,
                'reading': out,
                'warnings': out.get('warnings', []),
            })
        except Exception as e:
            db.session.rollback()
            failed_count += 1
            results.append({'tank_id': tank.id, 'tank_name': tank.name, 'success': False, 'error': str(e)})

    return jsonify({
        'success': saved_count > 0 and failed_count == 0,
        'saved_count': saved_count,
        'failed_count': failed_count,
        'total_attempted': len(results),
        'results': results,
    })


def _query_filtered_reports(from_date_str: str = '', to_date_str: str = '', filter_tank_id: str = '', filter_gas: str = ''):
    """Shared fresh query builder for both Reports JSON API and Excel export (never returns litres)."""
    ist_today = get_ist_today()
    try:
        from_date = datetime.strptime((from_date_str or '').strip(), '%Y-%m-%d').date() if from_date_str else (ist_today - timedelta(days=30))
    except ValueError:
        from_date = ist_today - timedelta(days=30)
    try:
        to_date = datetime.strptime((to_date_str or '').strip(), '%Y-%m-%d').date() if to_date_str else ist_today
    except ValueError:
        to_date = ist_today

    filter_tank_id = (filter_tank_id or '').strip()
    filter_gas_norm = normalize_tank_gas(filter_gas) if (filter_gas or '').strip() else ''

    all_tanks = TankLevelTank.query.order_by(TankLevelTank.display_order.asc(), TankLevelTank.id.asc()).all()
    tanks_by_id = {t.id: t for t in all_tanks}
    full_kg_by_tank = {
        t.id: get_tank_full_kg(
            t.gas,
            t.gauge_type,
            chart_model=t.chart_model or '13K17VEN',
            full_level_litres=float(t.full_level_litres) if t.full_level_litres is not None else None,
        )
        for t in all_tanks
    }

    q = TankLevelReading.query.filter(
        TankLevelReading.reading_date >= from_date,
        TankLevelReading.reading_date <= to_date,
    )
    if filter_tank_id.isdigit():
        q = q.filter(TankLevelReading.tank_id == int(filter_tank_id))
    if filter_gas_norm in TANK_VALID_GASES:
        gas_match_ids = [t.id for t in all_tanks if t.gas == filter_gas_norm]
        q = q.filter(TankLevelReading.tank_id.in_(gas_match_ids or [-1]))

    readings_desc = q.order_by(TankLevelReading.reading_date.desc(), TankLevelReading.id.desc()).all()
    enriched_readings = enrich_readings_with_net_change(readings_desc)
    for item in enriched_readings:
        t = tanks_by_id.get(item['tank_id'])
        full_kg = full_kg_by_tank.get(item['tank_id'])
        item['tank_name'] = t.name if t else f"Tank #{item['tank_id']}"
        item['tank_gas'] = t.gas if t else ''
        item['tank_is_active'] = bool(t.is_active) if t else False
        item['reading_date_fmt'] = format_date_display(item['reading_date'])
        item['reading_display'] = format_reading_display(
            item['gauge_reading'], item['gauge_unit'], item['gauge_type_used']
        )
        item['pressure_display'] = (
            f"{item['pressure_value']:g} {item['pressure_unit']}"
            if item['pressure_value'] is not None
            else '—'
        )
        item['sort_reading_val'] = (
            float(item['gauge_reading']) * 1000.0
            if (item['gauge_type_used'] == TANK_GAUGE_DIRECT or item['gauge_unit'] == 'L x 1000')
            else float(item['gauge_reading'])
        )
        item['pct_full'] = (
            round((float(item['kg_raw']) / full_kg) * 100.0, 1)
            if (item.get('kg_raw') is not None and full_kg and full_kg > 0)
            else None
        )

    total_decrease_kg = 0.0
    total_increase_kg = 0.0
    has_period_changes = False
    for item in enriched_readings:
        if item.get('is_test') or item.get('kg_raw') is None:
            continue
        chg = item.get('change_kg')
        if chg is not None:
            has_period_changes = True
            if chg < 0:
                total_decrease_kg += abs(chg)
            elif chg > 0:
                total_increase_kg += chg

    # Latest valid (non-test) stock per tank (following tank/gas filters, independent of range)
    filtered_tanks = all_tanks
    if filter_tank_id.isdigit():
        filtered_tanks = [t for t in filtered_tanks if t.id == int(filter_tank_id)]
    if filter_gas_norm in TANK_VALID_GASES:
        filtered_tanks = [t for t in filtered_tanks if t.gas == filter_gas_norm]

    latest_by_tank = {}
    if filtered_tanks:
        ft_ids = [t.id for t in filtered_tanks]
        latest_rows = (
            TankLevelReading.query
            .filter(
                TankLevelReading.tank_id.in_(ft_ids),
                TankLevelReading.is_test.is_(False),
                TankLevelReading.kg.isnot(None),
            )
            .order_by(TankLevelReading.tank_id.asc(), TankLevelReading.reading_date.desc(), TankLevelReading.id.desc())
            .all()
        )
        for lr in latest_rows:
            if lr.tank_id not in latest_by_tank:
                latest_by_tank[lr.tank_id] = lr

    per_tank_stock = []
    for t in filtered_tanks:
        lr = latest_by_tank.get(t.id)
        full_kg = full_kg_by_tank.get(t.id)
        latest_kg = round(float(lr.kg), 1) if (lr and lr.kg is not None) else None
        latest_litres = (
            round(float(lr.kg) / float(lr.kg_per_litre_used), 1)
            if (lr and lr.kg is not None and lr.kg_per_litre_used and float(lr.kg_per_litre_used) > 0)
            else None
        )
        pct_full = (
            round((float(lr.kg) / full_kg) * 100.0, 1)
            if (lr and lr.kg is not None and full_kg and full_kg > 0)
            else None
        )
        per_tank_stock.append({
            'tank_id': t.id,
            'tank_name': t.name,
            'gas': t.gas,
            'is_active': bool(t.is_active),
            'latest_litres': latest_litres,
            'latest_kg': latest_kg,
            'full_kg': full_kg,
            'pct_full': pct_full,
            'last_read_date': lr.reading_date.strftime('%Y-%m-%d') if lr else None,
            'last_read_date_fmt': format_date_display(lr.reading_date) if lr else None,
        })

    chart_readings = [
        {
            'reading_date': item['reading_date'],
            'reading_date_fmt': item['reading_date_fmt'],
            'tank_id': item['tank_id'],
            'tank_name': item['tank_name'],
            'tank_gas': item['tank_gas'],
            'kg': item['kg'],
        }
        for item in reversed(enriched_readings)
        if not item.get('is_test') and item.get('kg_raw') is not None
    ]

    return {
        'from_date_str': from_date.strftime('%Y-%m-%d'),
        'to_date_str': to_date.strftime('%Y-%m-%d'),
        'from_date_fmt': format_date_display(from_date),
        'to_date_fmt': format_date_display(to_date),
        'filter_tank_id': filter_tank_id,
        'filter_gas': filter_gas_norm if filter_gas_norm in TANK_VALID_GASES else '',
        'tanks_options': [
            {'id': t.id, 'name': t.name, 'gas': t.gas, 'is_active': bool(t.is_active)}
            for t in all_tanks
        ],
        'has_tanks': len(all_tanks) > 0,
        'per_tank_stock': per_tank_stock,
        'has_period_changes': has_period_changes,
        'kpi_decrease_kg': round(total_decrease_kg, 1),
        'kpi_increase_kg': round(total_increase_kg, 1),
        'readings': enriched_readings,
        'chart_readings': chart_readings,
    }


def _setup_action_response(message: str, category: str = 'success', ok: bool = True, status_code: int = 200):
    """Return JSON for SPA Setup requests, or flash + redirect for standard HTML form posts."""
    if request.headers.get('X-Requested-With') == 'XMLHttpRequest' or request.is_json:
        return jsonify({'success': ok, 'message': message, 'category': category}), status_code
    flash(message, category)
    return redirect('/admin/tanks?tab=setup')


@app.route('/api/admin/tanks/reports', methods=['GET'])
@admin_required
def api_admin_tanks_reports():
    """Fresh Reports JSON endpoint (lazy-loaded and refetched on Reports tab open; omits litres)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    payload = _query_filtered_reports(
        from_date_str=request.args.get('from_date') or '',
        to_date_str=request.args.get('to_date') or '',
        filter_tank_id=request.args.get('tank_id') or '',
        filter_gas=request.args.get('gas') or '',
    )
    payload['success'] = True
    return jsonify(payload)


@app.route('/api/admin/tanks/setup_data', methods=['GET'])
@admin_required
def api_admin_tanks_setup_data():
    """Lazy-loaded Setup data (tanks, factors, chart models) for the Setup tab."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    all_tanks = TankLevelTank.query.order_by(TankLevelTank.display_order.asc(), TankLevelTank.id.asc()).all()
    try:
        counts_by_tank = dict(
            db.session.query(TankLevelReading.tank_id, sa.func.count(TankLevelReading.id))
            .group_by(TankLevelReading.tank_id)
            .all()
        )
    except Exception:
        counts_by_tank = {}

    tanks_setup = [
        {
            **t.to_dict(),
            'full_level_litres': float(t.full_level_litres) if t.full_level_litres is not None else None,
            'readings_count': counts_by_tank.get(t.id, 0),
            'locked': counts_by_tank.get(t.id, 0) > 0,
            'gauge_label': TANK_GAUGE_LABELS.get(t.gauge_type, t.gauge_type),
        }
        for t in all_tanks
    ]
    factors_rows = TankLevelFactor.query.order_by(TankLevelFactor.gas.asc()).all()
    if factors_rows:
        factors_out = [f.to_dict() for f in factors_rows]
    else:
        factors_out = [
            {'gas': g, 'kg_per_litre': v['kg_per_litre'], 'sm3_per_kg': v['sm3_per_kg']}
            for g, v in TANK_DEFAULT_FACTORS.items()
        ]
    models_list = TankLevelModel.query.order_by(TankLevelModel.id.asc()).all()
    try:
        chart_counts = dict(
            db.session.query(TankLevelChartRow.model_id, sa.func.count(TankLevelChartRow.id))
            .group_by(TankLevelChartRow.model_id)
            .all()
        )
    except Exception:
        chart_counts = {}
    models_out = [
        {**m.to_dict(), 'row_count': chart_counts.get(m.id, 0)}
        for m in models_list
    ]
    return jsonify({
        'success': True,
        'tanks_setup': tanks_setup,
        'factors_rows': factors_out,
        'models_info': models_out,
        'gauge_labels': TANK_GAUGE_LABELS,
    })


@app.route('/admin/tanks', methods=['GET'])
@admin_required
def admin_tanks_hub():
    """Single-page Admin hub for Daily Entry (default), Reports, and Setup (BulkTank untouched)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=False)

    active_tab = request.args.get('tab', 'entry').strip().lower()
    if active_tab not in ('entry', 'report', 'setup'):
        active_tab = 'entry'

    ist_today = get_ist_today()
    yesterday = ist_today - timedelta(days=1)
    from_date_str = (request.args.get('from_date') or (ist_today - timedelta(days=30)).strftime('%Y-%m-%d')).strip()
    to_date_str = (request.args.get('to_date') or ist_today.strftime('%Y-%m-%d')).strip()
    filter_tank_id = (request.args.get('tank_id') or '').strip()
    filter_gas = (request.args.get('gas') or '').strip()

    try:
        return render_template(
            'tanks_admin.html',
            user=session.get('user'),
            active_tab=active_tab,
            today_str=ist_today.strftime('%Y-%m-%d'),
            yesterday_str=yesterday.strftime('%Y-%m-%d'),
            embedded_in_admin=True,
            from_date_str=from_date_str,
            to_date_str=to_date_str,
            filter_tank_id=filter_tank_id,
            filter_gas=filter_gas,
            gauge_labels=TANK_GAUGE_LABELS,
        )
    except Exception:
        return render_template_string(
            "<h2>Admin Tanks ({{ tab }})</h2>",
            tab=active_tab,
        )


@app.route('/admin/tanks/report')
@admin_required
def admin_tanks_report_alias():
    return redirect('/admin/tanks?tab=report')


@app.route('/admin/tanks/setup')
@app.route('/admin/tanks/manage')
@admin_required
def admin_tanks_setup_alias():
    return redirect('/admin/tanks?tab=setup')


@app.route('/admin/tanks/daily')
@admin_required
def admin_tanks_daily_alias():
    return redirect('/admin/tanks?tab=entry')


@app.route('/admin/tank_levels/tanks/create', methods=['POST'])
@admin_required
def admin_tank_level_tank_create():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)

    name = (request.form.get('name') or '').strip()
    gas = normalize_tank_gas(request.form.get('gas') or '')
    gauge_type = (request.form.get('gauge_type') or TANK_GAUGE_PLATE).strip()
    chart_model = (request.form.get('chart_model') or '').strip()
    full_level_raw = (request.form.get('full_level_litres') or '').strip()
    default_pressure_unit = normalize_tank_pressure_unit(request.form.get('default_pressure_unit') or 'kg/cm2')
    location_notes = (request.form.get('location_notes') or '').strip()
    display_order_raw = request.form.get('display_order', '0')

    if not name:
        return _setup_action_response("Tank name is required.", "danger", ok=False, status_code=400)
    if gas not in TANK_VALID_GASES:
        return _setup_action_response("Gas must be Oxygen, Nitrogen, or Argon.", "danger", ok=False, status_code=400)
    if gauge_type not in TANK_VALID_GAUGE_TYPES:
        return _setup_action_response("Invalid gauge type.", "danger", ok=False, status_code=400)

    existing = TankLevelTank.query.filter(sa.func.lower(TankLevelTank.name) == name.lower()).first()
    if existing:
        return _setup_action_response(f"A tank named '{name}' already exists.", "danger", ok=False, status_code=400)

    full_level = None
    if gauge_type == TANK_GAUGE_DIRECT:
        try:
            full_level = float(full_level_raw)
            if full_level <= 0:
                raise ValueError()
        except Exception:
            return _setup_action_response("Full level litres (> 0) is required for Direct litres tanks.", "danger", ok=False, status_code=400)
        chart_model = None
    else:
        chart_model = chart_model or '13K17VEN'
        if full_level_raw:
            try:
                full_level = float(full_level_raw)
                if full_level <= 0:
                    raise ValueError()
            except Exception:
                return _setup_action_response("Full level must be a positive number.", "danger", ok=False, status_code=400)

    try:
        disp_order = int(display_order_raw or 0)
    except ValueError:
        disp_order = 0

    t = TankLevelTank(
        name=name,
        gas=gas,
        gauge_type=gauge_type,
        chart_model=chart_model,
        full_level_litres=full_level,
        default_pressure_unit=default_pressure_unit,
        location_notes=location_notes or None,
        display_order=disp_order,
        is_active=True,
    )
    db.session.add(t)
    db.session.commit()
    clear_tank_level_cache('tanks')
    return _setup_action_response(f"Tank '{name}' created.", "success")


@app.route('/admin/tank_levels/tanks/edit', methods=['POST'])
@admin_required
def admin_tank_level_tank_edit():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)

    tank_id = request.form.get('tank_id')
    tank = TankLevelTank.query.get(tank_id) if (tank_id and str(tank_id).isdigit()) else None
    if not tank:
        return _setup_action_response("Tank not found.", "danger", ok=False, status_code=404)

    name = (request.form.get('name') or '').strip()
    gas = normalize_tank_gas(request.form.get('gas') or tank.gas)
    gauge_type = (request.form.get('gauge_type') or tank.gauge_type).strip()
    chart_model = (request.form.get('chart_model') or '').strip()
    full_level_raw = (request.form.get('full_level_litres') or '').strip()
    default_pressure_unit = normalize_tank_pressure_unit(request.form.get('default_pressure_unit') or tank.default_pressure_unit)
    location_notes = (request.form.get('location_notes') or '').strip()
    display_order_raw = request.form.get('display_order', str(tank.display_order or 0))
    is_active = request.form.get('is_active') in ('1', 'true', 'True', 'on')

    if not name:
        return _setup_action_response("Tank name cannot be blank.", "danger", ok=False, status_code=400)

    dup = TankLevelTank.query.filter(
        sa.func.lower(TankLevelTank.name) == name.lower(),
        TankLevelTank.id != tank.id,
    ).first()
    if dup:
        return _setup_action_response(f"Another tank named '{name}' already exists.", "danger", ok=False, status_code=400)

    readings_count = TankLevelReading.query.filter_by(tank_id=tank.id).count()
    locked_warn = False
    if readings_count == 0:
        if gas in TANK_VALID_GASES:
            tank.gas = gas
        if gauge_type == TANK_GAUGE_PLATE:
            tank.chart_model = chart_model or tank.chart_model or '13K17VEN'
        elif chart_model:
            tank.chart_model = chart_model
    else:
        if gas != tank.gas or (chart_model and chart_model != (tank.chart_model or '')):
            locked_warn = True

    if gauge_type in TANK_VALID_GAUGE_TYPES:
        tank.gauge_type = gauge_type
    if full_level_raw:
        try:
            fl = float(full_level_raw)
            if fl <= 0:
                raise ValueError()
            tank.full_level_litres = fl
        except ValueError:
            return _setup_action_response("Full level must be a positive number.", "danger", ok=False, status_code=400)
    elif tank.gauge_type == TANK_GAUGE_DIRECT and tank.full_level_litres is None:
        return _setup_action_response("Full level (> 0) is required for Direct litres tanks.", "danger", ok=False, status_code=400)

    try:
        tank.display_order = int(display_order_raw or 0)
    except ValueError:
        pass
    tank.name = name
    tank.default_pressure_unit = default_pressure_unit
    tank.location_notes = location_notes or None
    tank.is_active = is_active
    tank.updated_at = datetime.utcnow()
    db.session.commit()
    clear_tank_level_cache('tanks')
    msg = (
        f"Tank '{tank.name}' updated. Gas and chart model are locked because this tank already has readings."
        if locked_warn else f"Tank '{tank.name}' updated."
    )
    return _setup_action_response(msg, "warning" if locked_warn else "success")


@app.route('/admin/tank_levels/tanks/toggle_status', methods=['POST'])
@admin_required
def admin_tank_level_tank_toggle():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    tank_id = request.form.get('tank_id')
    tank = TankLevelTank.query.get(tank_id) if (tank_id and str(tank_id).isdigit()) else None
    if not tank:
        return _setup_action_response("Tank not found.", "danger", ok=False, status_code=404)
    tank.is_active = not bool(tank.is_active)
    tank.updated_at = datetime.utcnow()
    db.session.commit()
    clear_tank_level_cache('tanks')
    return _setup_action_response(f"Tank '{tank.name}' {'activated' if tank.is_active else 'deactivated'}.", "info")


@app.route('/admin/tank_levels/tanks/delete', methods=['POST'])
@admin_required
def admin_tank_level_tank_delete():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    tank_id = request.form.get('tank_id')
    tank = TankLevelTank.query.get(tank_id) if (tank_id and str(tank_id).isdigit()) else None
    if not tank:
        return _setup_action_response("Tank not found.", "danger", ok=False, status_code=404)
    cnt = TankLevelReading.query.filter_by(tank_id=tank.id).count()
    if cnt > 0:
        return _setup_action_response(f"Cannot delete '{tank.name}' because it has {cnt} reading(s). Deactivate it instead.", "danger", ok=False, status_code=400)
    db.session.delete(tank)
    db.session.commit()
    clear_tank_level_cache('tanks')
    return _setup_action_response(f"Tank '{tank.name}' deleted.", "success")


@app.route('/admin/tank_levels/factors/update', methods=['POST'])
@admin_required
def admin_tank_level_factors_update():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    gas = normalize_tank_gas(request.form.get('gas') or '')
    if gas not in TANK_VALID_GASES:
        return _setup_action_response("Gas must be Oxygen, Nitrogen, or Argon.", "danger", ok=False, status_code=400)
    try:
        kg_val = float(request.form.get('kg_per_litre'))
        sm3_val = float(request.form.get('sm3_per_kg'))
        if kg_val <= 0 or sm3_val <= 0:
            raise ValueError()
    except Exception:
        return _setup_action_response("Conversion factors must be positive numbers.", "danger", ok=False, status_code=400)

    row = TankLevelFactor.query.filter(sa.func.lower(TankLevelFactor.gas) == gas.lower()).first()
    if row:
        row.kg_per_litre = kg_val
        row.sm3_per_kg = sm3_val
        row.updated_at = datetime.utcnow()
    else:
        db.session.add(TankLevelFactor(gas=gas, kg_per_litre=kg_val, sm3_per_kg=sm3_val))
    db.session.commit()
    clear_tank_level_cache('factors')
    return _setup_action_response(f"Updated factors for {gas}.", "success")


@app.route('/admin/tank_levels/charts/preview', methods=['POST'])
@admin_required
def admin_tank_level_charts_preview():
    data = request.get_json(silent=True) or {}
    csv_text = data.get('csv_text') or ''
    by_gas, err = parse_chart_csv(csv_text)
    if err:
        return jsonify({'success': False, 'error': err}), 400
    groups = []
    for g, pts in by_gas.items():
        groups.append({
            'gas': g or 'Selected Gas',
            'count': len(pts),
            'min_mmwc': pts[0][0],
            'max_mmwc': pts[-1][0],
            'samples': [{'mmwc': m, 'cal_value': l} for m, l in pts[:5]],
        })
    return jsonify({
        'success': True,
        'row_count': sum(len(pts) for pts in by_gas.values()),
        'groups': groups,
    })


@app.route('/admin/tank_levels/charts/upload', methods=['POST'])
@admin_required
def admin_tank_level_charts_upload():
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    model_name = (request.form.get('model_name') or '').strip().upper()
    gas_default = normalize_tank_gas(request.form.get('gas') or '')
    description = (request.form.get('description') or '').strip()
    csv_text = (request.form.get('csv_text') or '').strip()

    if not model_name or not csv_text:
        return _setup_action_response("Model name and CSV rows are required.", "danger", ok=False, status_code=400)

    by_gas, err = parse_chart_csv(csv_text)
    if err:
        return _setup_action_response(err, "danger", ok=False, status_code=400)

    resolved = {}
    for g, pts in by_gas.items():
        gas_name = g or gas_default
        if gas_name not in TANK_VALID_GASES:
            return _setup_action_response("Specify a valid gas (Oxygen, Nitrogen, or Argon) for mmwc,litres CSV rows.", "danger", ok=False, status_code=400)
        resolved[gas_name] = pts

    existing_model = TankLevelModel.query.filter(sa.func.upper(TankLevelModel.model_name) == model_name).first()
    if existing_model:
        used_readings = TankLevelReading.query.filter_by(chart_model_used=existing_model.model_name).count()
        if used_readings > 0:
            return _setup_action_response(f"Model '{model_name}' already has recorded readings; create a new model name instead.", "danger", ok=False, status_code=400)
        model_obj = existing_model
        if description:
            model_obj.description = description
        for g_name in resolved:
            TankLevelChartRow.query.filter_by(model_id=model_obj.id, gas=g_name).delete()
    else:
        model_obj = TankLevelModel(model_name=model_name, description=description or None)
        db.session.add(model_obj)
        db.session.flush()

    for g_name, pts in resolved.items():
        for m_val, l_val in pts:
            db.session.add(TankLevelChartRow(model_id=model_obj.id, gas=g_name, mmwc=m_val, litres=l_val))
    db.session.commit()
    clear_tank_level_cache('charts')
    return _setup_action_response(f"Saved chart model '{model_name}' ({sum(len(v) for v in resolved.values())} rows).", "success")


@app.route('/admin/tanks/reading/<int:reading_id>/toggle-test', methods=['POST'])
@admin_required
def admin_tank_reading_toggle_test(reading_id):
    """Mark or unmark a reading as test (excluded from KPIs, chart, and net change; never deleted)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=True)
    r = TankLevelReading.query.get(reading_id)
    if not r:
        return jsonify({'success': False, 'error': 'Reading not found.'}), 404
    data = request.get_json(silent=True) or {}
    if 'is_test' in data and isinstance(data['is_test'], bool):
        r.is_test = data['is_test']
    else:
        r.is_test = not bool(r.is_test)
    r.updated_at = datetime.utcnow()
    db.session.commit()
    clear_tank_level_cache('readings')
    if request.is_json or 'application/json' in (request.headers.get('Accept') or '') or request.headers.get('X-Requested-With') == 'XMLHttpRequest':
        return jsonify({
            'success': True,
            'id': r.id,
            'is_test': bool(r.is_test),
            'reading_date_fmt': format_date_display(r.reading_date),
        })
    return redirect('/admin/tanks?tab=report')


@app.route('/admin/tanks/export', methods=['GET'])
@admin_required
def admin_tanks_export_excel():
    """Excel export of tank readings matching on-screen filters (From, To, Tank, Gas)."""
    if not tank_tables_installed():
        return _tank_missing_response(is_api=False)

    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from io import BytesIO
    from flask import send_file

    ist_today = get_ist_today()
    report_data = _query_filtered_reports(
        from_date_str=request.args.get('from_date') or '1900-01-01',
        to_date_str=request.args.get('to_date') or ist_today.strftime('%Y-%m-%d'),
        filter_tank_id=request.args.get('tank_id') or '',
        filter_gas=request.args.get('gas') or '',
    )
    enriched = report_data['readings']

    wb = Workbook()
    ws = wb.active
    ws.title = "Tank Readings"

    headers = [
        "Date", "Tank", "Gas", "Reading", "Pressure",
        "Quantity (L)", "Quantity (kg)", "Quantity (SM3)", "Net Change (kg)",
        "Days Since Prev", "Status", "Test Flag", "Recorded By", "Notes"
    ]
    ws.append(headers)
    header_fill = PatternFill(start_color="0F6E56", end_color="0F6E56", fill_type="solid")
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    for idx in range(1, len(headers) + 1):
        c = ws.cell(row=1, column=idx)
        c.fill = header_fill
        c.font = header_font
        c.alignment = Alignment(horizontal="center", vertical="center")

    for r in enriched:
        ws.append([
            r['reading_date_fmt'],
            r['tank_name'],
            r['tank_gas'],
            r['reading_display'],
            r['pressure_display'] if r['pressure_value'] is not None else '',
            r['litres'] if r.get('litres') is not None else '',
            r['kg'] if r['kg'] is not None else '',
            r['sm3'] if r['sm3'] is not None else '',
            r['change_kg'] if r['change_kg'] is not None else '',
            r['days_since'] if r['days_since'] is not None else '',
            r['status'],
            'Test' if r['is_test'] else '',
            r['recorded_by'],
            r['notes'],
        ])

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Tank_Readings_{ist_today.strftime('%Y%m%d')}.xlsx"
    return send_file(
        buf,
        download_name=filename,
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )


