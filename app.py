import os
import re
import io
import csv
import json
import time
import sqlite3
import secrets
import random
import urllib.request
from datetime import datetime, timedelta
from functools import wraps

from flask import (
    Flask, request, redirect, url_for, session,
    flash, render_template, abort, g, Response, make_response, jsonify
)
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from docx import Document
import openpyxl


# ============================================================
# CONFIGURATION
# ============================================================

BASE_DIR = os.path.abspath(os.path.dirname(__file__))
if os.path.exists("/data"):
    DATABASE = os.path.join("/data", "portal.db")
    UPLOAD_FOLDER = os.path.join("/data", "uploads")
else:
    DATABASE = os.path.join(BASE_DIR, "portal.db")
    UPLOAD_FOLDER = os.path.join(BASE_DIR, "uploads")

os.makedirs(UPLOAD_FOLDER, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "CHANGE-THIS-TO-A-LONG-RANDOM-SECRET-KEY-12345")
app.config["MAX_CONTENT_LENGTH"] = 25 * 1024 * 1024  # 25MB max file upload

SESSIONS = [
    ("8:00 AM", 1),
    ("11:00 AM", 2),
    ("2:00 PM", 3),
]

REPORT_REASONS = [
    "Course not registered",
    "Invalid matriculation number",
    "System malfunctioning",
]

MAT_PATTERN = re.compile(r"\bnou\d{9}\b", re.I)
COURSE_PATTERN = re.compile(r"\b[A-Z]{3}\s*\d{3}\b|\b[A-Z]{3}\s*[0-9OISL]{3}\b", re.I)
TIME_PATTERN = re.compile(r"\b(?:\d{4}-\d{2}-\d{2}\s+)?\d{1,2}(?::\d{2})?\s*[AP]M\b|\b\d{1,2}:\d{2}(?:\s*[AP]M)?\b", re.I)

MAT_HEAL_PATTERN = re.compile(r"\bnou[A-Z0-9]{9}\b", re.I)
COURSE_HEAL_PATTERN = re.compile(r"\b[A-Z]{3}\s*\d{3}\b|\b[A-Z]{3}\s*[0-9OISL]{3}\b", re.I)


def intelligent_cleanse_mat(raw):
    raw_lower = raw.strip().lower()
    if not raw_lower.startswith("nou"):
        m = MAT_HEAL_PATTERN.search(raw_lower)
        if m:
            raw_lower = m.group(0).lower()

    if raw_lower.startswith("nou"):
        prefix = "nou"
        digits_part = raw_lower[3:].upper()
        digits_cleaned = (
            digits_part
            .replace("O", "0")
            .replace("I", "1")
            .replace("L", "1")
            .replace("S", "5")
        )
        healed = prefix + digits_cleaned
        if re.fullmatch(r"nou\d{9}", healed):
            return healed, True, (healed != raw_lower)
    return raw_lower, False, False


def intelligent_cleanse_course(raw):
    raw = raw.strip().upper().replace(" ", "")
    m = re.search(r"([A-Z]{3})([A-Z0-9]{3})", raw)
    if m:
        letters = m.group(1)
        digits = m.group(2).replace("O", "0").replace("I", "1").replace("L", "1").replace("S", "5")
        healed = letters + digits
        if re.fullmatch(r"[A-Z]{3}\d{3}", healed):
            return healed, True, (healed != raw)
    return raw, False, False


def intelligent_session_bucket(time_str):
    """
    Intelligently maps any time string or header to one of the 3 canonical work sessions:
    - 8:00 AM
    - 11:00 AM
    - 2:00 PM
    """
    if not time_str:
        return "8:00 AM"

    ts = time_str.strip().upper().replace(" ", "")
    m = re.search(r"(\d{1,2})(?::(\d{2}))?(AM|PM)?", ts)
    if not m:
        return "8:00 AM"

    h = int(m.group(1))
    is_pm = m.group(3) == "PM"
    if is_pm and h < 12:
        h += 12
    if not is_pm and h == 12 and "AM" in ts:
        h = 0

    if h < 11:
        return "8:00 AM"
    elif 11 <= h < 14:
        return "11:00 AM"
    else:
        return "2:00 PM"


def normalize_time_key(time_str):
    if not time_str:
        return "99:99"
    ts = time_str.strip().upper().replace(" ", "")
    m_ampm = re.match(r"^(\d{1,2})(?::(\d{2}))?(AM|PM)$", ts)
    if m_ampm:
        h = int(m_ampm.group(1))
        m = m_ampm.group(2) if m_ampm.group(2) else "00"
        is_pm = m_ampm.group(3) == "PM"
        if is_pm and h < 12:
            h += 12
        if not is_pm and h == 12:
            h = 0
        return f"{h:02d}:{m}"

    m_24 = re.match(r"^(\d{1,2}):(\d{2})$", ts)
    if m_24:
        h = int(m_24.group(1))
        m = m_24.group(2)
        return f"{h:02d}:{m}"

    return ts



# ============================================================
# DATABASE MANAGEMENT (Per-request lifecycle via Flask `g`)
# ============================================================

def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DATABASE, check_same_thread=False, timeout=30.0)
        g.db.row_factory = sqlite3.Row
        g.db.execute("PRAGMA foreign_keys = ON")
        g.db.execute("PRAGMA journal_mode = WAL")
        g.db.execute("PRAGMA busy_timeout = 30000")
    return g.db


@app.teardown_appcontext
def close_db(exception=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def standalone_db():
    connection = sqlite3.connect(DATABASE, check_same_thread=False, timeout=30.0)
    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")
    connection.execute("PRAGMA journal_mode = WAL")
    connection.execute("PRAGMA busy_timeout = 30000")
    return connection


@app.after_request
def add_header(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["Expires"] = "0"
    return response


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def init_db():
    con = standalone_db()
    con.executescript("""
    CREATE TABLE IF NOT EXISTS users (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        username TEXT UNIQUE NOT NULL,
        email TEXT UNIQUE NOT NULL,
        password_hash TEXT NOT NULL,
        role TEXT NOT NULL DEFAULT 'user',
        approved INTEGER NOT NULL DEFAULT 0,
        active INTEGER NOT NULL DEFAULT 1,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS work_sessions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT UNIQUE NOT NULL,
        sequence INTEGER UNIQUE NOT NULL,
        opened_once INTEGER NOT NULL DEFAULT 0,
        is_open INTEGER NOT NULL DEFAULT 0,
        is_current INTEGER NOT NULL DEFAULT 0,
        opened_at TEXT,
        closed_at TEXT
    );

    CREATE TABLE IF NOT EXISTS jobs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        session_id INTEGER NOT NULL,
        mat_no TEXT NOT NULL,
        course_code TEXT NOT NULL,
        student_name TEXT DEFAULT '',
        signature_id TEXT DEFAULT '',
        department TEXT DEFAULT '',
        source TEXT DEFAULT '',
        status TEXT NOT NULL DEFAULT 'available',
        is_priority INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL,
        UNIQUE(session_id, mat_no, course_code),
        FOREIGN KEY(session_id) REFERENCES work_sessions(id)
    );

    CREATE TABLE IF NOT EXISTS allocations (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        job_id INTEGER NOT NULL,
        user_id INTEGER NOT NULL,
        status TEXT NOT NULL DEFAULT 'allocated',
        score REAL,
        ip_address TEXT DEFAULT '',
        timer_started_at TEXT,
        submitted_at TEXT,
        created_at TEXT NOT NULL,
        shown_at TEXT,
        started_at TEXT,
        finished_at TEXT,
        manual INTEGER NOT NULL DEFAULT 0,
        admin_id INTEGER,
        replacement_for INTEGER,
        FOREIGN KEY(job_id) REFERENCES jobs(id),
        FOREIGN KEY(user_id) REFERENCES users(id),
        FOREIGN KEY(admin_id) REFERENCES users(id),
        FOREIGN KEY(replacement_for) REFERENCES allocations(id)
    );

    CREATE TABLE IF NOT EXISTS reports (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        allocation_id INTEGER NOT NULL,
        job_id INTEGER NOT NULL,
        user_id INTEGER NOT NULL,
        reason TEXT NOT NULL,
        explanation TEXT NOT NULL,
        status TEXT NOT NULL DEFAULT 'open',
        replacement_allocation_id INTEGER,
        created_at TEXT NOT NULL,
        resolved_at TEXT,
        FOREIGN KEY(allocation_id) REFERENCES allocations(id),
        FOREIGN KEY(job_id) REFERENCES jobs(id),
        FOREIGN KEY(user_id) REFERENCES users(id)
    );

    CREATE TABLE IF NOT EXISTS notifications (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        message TEXT NOT NULL,
        is_read INTEGER NOT NULL DEFAULT 0,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS audit_log (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        admin_id INTEGER,
        action TEXT NOT NULL,
        details TEXT NOT NULL,
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS system_settings (
        key TEXT PRIMARY KEY,
        value TEXT NOT NULL
    );
    """)

    for col, col_def in [
        ("ip_address", "TEXT DEFAULT ''"),
        ("timer_started_at", "TEXT"),
        ("submitted_at", "TEXT"),
        ("done_btn_unlock_at", "TEXT"),
        ("done_btn_override", "INTEGER NOT NULL DEFAULT 0"),
        ("is_new_upload", "INTEGER NOT NULL DEFAULT 0"),
    ]:
        try:
            con.execute(f"ALTER TABLE allocations ADD COLUMN {col} {col_def}")
            con.commit()
        except sqlite3.OperationalError:
            pass

    for col, col_def in [
        ("allocations_blocked", "INTEGER NOT NULL DEFAULT 0"),
        ("max_job_limit", "INTEGER NOT NULL DEFAULT 8"),
    ]:
        try:
            con.execute(f"ALTER TABLE users ADD COLUMN {col} {col_def}")
            con.commit()
        except sqlite3.OperationalError:
            pass

    try:
        con.execute("ALTER TABLE jobs ADD COLUMN is_priority INTEGER NOT NULL DEFAULT 0")
        con.commit()
    except sqlite3.OperationalError:
        pass

    for name, sequence in SESSIONS:
        con.execute("""
            INSERT OR IGNORE INTO work_sessions(name, sequence)
            VALUES (?, ?)
        """, (name, sequence))

    try:
        con.execute("""
            UPDATE jobs SET status='available'
            WHERE status='assigned' AND id NOT IN (
                SELECT job_id FROM allocations WHERE status IN ('allocated', 'shown', 'started', 'finished', 'scored')
            )
        """)
        legacy_rows = con.execute("""
            SELECT id, timer_started_at FROM allocations
            WHERE timer_started_at IS NOT NULL AND timer_started_at LIKE '%-%'
        """).fetchall()
        for r in legacy_rows:
            try:
                dt = datetime.strptime(r["timer_started_at"], "%Y-%m-%d %H:%M:%S")
                epoch_val = str(int(dt.timestamp()))
                con.execute("UPDATE allocations SET timer_started_at=? WHERE id=?", (epoch_val, r["id"]))
            except ValueError:
                pass
        legacy_done_rows = con.execute("""
            SELECT id, done_btn_unlock_at FROM allocations
            WHERE done_btn_unlock_at IS NOT NULL AND done_btn_unlock_at LIKE '%-%'
        """).fetchall()
        for r in legacy_done_rows:
            try:
                dt = datetime.strptime(r["done_btn_unlock_at"], "%Y-%m-%d %H:%M:%S")
                epoch_val = str(int(dt.timestamp()))
                con.execute("UPDATE allocations SET done_btn_unlock_at=? WHERE id=?", (epoch_val, r["id"]))
            except ValueError:
                pass
        con.commit()
    except Exception:
        pass

    con.commit()
    con.close()


def audit(admin_id, action, details):
    con = get_db()
    con.execute("""
        INSERT INTO audit_log(admin_id, action, details, created_at)
        VALUES (?, ?, ?, ?)
    """, (admin_id, action, details, now()))
    con.commit()


def notify_admin(message):
    con = get_db()
    con.execute("""
        INSERT INTO notifications(message, created_at)
        VALUES (?, ?)
    """, (message, now()))
    con.commit()


# ============================================================
# SECURITY & AUTHENTICATION HELPERS
# ============================================================

def get_notification_action(message):
    msg_lower = message.lower()
    if "registration" in msg_lower or "awaiting approval" in msg_lower:
        return {"url": url_for("admin_users"), "label": "Review & Approve Users", "icon": "bi-people", "btn": "btn-success"}
    elif "report" in msg_lower or "malfunction" in msg_lower:
        return {"url": url_for("admin_reports"), "label": "View & Resolve Reports", "icon": "bi-flag", "btn": "btn-danger"}
    elif "upload" in msg_lower or "record" in msg_lower:
        return {"url": url_for("admin_jobs"), "label": "View Uploaded Jobs", "icon": "bi-table", "btn": "btn-primary"}
    elif "session" in msg_lower:
        return {"url": url_for("admin_dashboard"), "label": "Manage Sessions", "icon": "bi-sliders", "btn": "btn-warning text-dark"}
    elif "allocation" in msg_lower:
        return {"url": url_for("admin_allocations"), "label": "View Allocations", "icon": "bi-list-task", "btn": "btn-info text-dark"}
    else:
        return {"url": url_for("admin_dashboard"), "label": "Admin Panel", "icon": "bi-arrow-right", "btn": "btn-outline-secondary"}


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_hex(32)
    return session["csrf"]


def check_csrf():
    supplied = request.form.get("csrf_token", "")
    current_csrf = session.get("csrf")
    if not supplied or not current_csrf or supplied != current_csrf:
        session["csrf"] = secrets.token_hex(32)
        return False
    return True


@app.before_request
def protect_post_requests():
    if request.method == "POST":
        if not check_csrf():
            flash("Security session token updated. Please submit your request again.", "warning")
            return redirect(request.referrer or url_for("dashboard"))


def is_global_allocation_paused(con=None):
    if con is None:
        con = get_db()
    try:
        row = con.execute("SELECT value FROM system_settings WHERE key='global_allocation_paused'").fetchone()
        return row is not None and row["value"] == "1"
    except Exception:
        return False


def set_global_allocation_paused(con, paused=True):
    val = "1" if paused else "0"
    con.execute("""
        INSERT INTO system_settings(key, value) VALUES('global_allocation_paused', ?)
        ON CONFLICT(key) DO UPDATE SET value=?
    """, (val, val))
    con.commit()


@app.context_processor
def inject_globals():
    return {
        "csrf_token": csrf_token,
        "current_user": current_user,
        "current_year": datetime.now().year,
        "server_now_epoch": int(time.time()),
        "get_notification_action": get_notification_action,
        "is_global_allocation_paused": is_global_allocation_paused,
        "REPORT_REASONS": REPORT_REASONS,
    }


def current_user():
    user_id = session.get("user_id")
    if not user_id:
        return None
    try:
        con = get_db()
        user = con.execute(
            "SELECT * FROM users WHERE id=? AND active=1", (user_id,)
        ).fetchone()
        if not user:
            session.clear()
            return None
        return user
    except Exception:
        return None


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user = current_user()
        if not user:
            return redirect(url_for("login"))
        if not user["active"]:
            session.clear()
            flash("Your account has been suspended.", "danger")
            return redirect(url_for("login"))
        if user["role"] == "user" and not user["approved"]:
            session.clear()
            flash("Your account is awaiting administrator approval.", "warning")
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapper


def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        user = current_user()
        if not user or user["role"] != "admin":
            abort(403)
        if not user["active"]:
            abort(403)
        return fn(*args, **kwargs)
    return wrapper


# ============================================================
# GENERAL DATABASE HELPERS
# ============================================================

def run_persistent_continuity_scan(con):
    """
    Persistent Background Continuity & Auto-Attachment Scanner:
    Scans for any active allocation OR recent completed allocation (<10 mins ago)
    where available/unassigned jobs exist for the same student (mat_no) in ANY open session table.
    Automatically links & attaches new jobs to that user's active table row, inheriting Station IP!
    """
    try:
        ten_mins_ago = (datetime.now() - timedelta(minutes=10)).strftime("%Y-%m-%d %H:%M:%S")

        active_students = con.execute("""
            SELECT DISTINCT a.user_id, j.mat_no, a.ip_address, a.timer_started_at
            FROM allocations a
            JOIN jobs j ON j.id = a.job_id
            JOIN users u ON u.id = a.user_id
            WHERE u.active=1 AND u.approved=1 AND u.allocations_blocked=0
              AND (a.status IN ('allocated', 'shown', 'started')
                   OR (a.status = 'finished' AND a.finished_at >= ?))
            ORDER BY a.id DESC
        """, (ten_mins_ago,)).fetchall()

        linked_count = 0
        now_epoch = int(time.time())
        now_str = now()

        for s in active_students:
            user_id = s["user_id"]
            u_check = con.execute("SELECT active, approved, allocations_blocked FROM users WHERE id=?", (user_id,)).fetchone()
            if not u_check or not u_check["active"] or not u_check["approved"] or u_check["allocations_blocked"]:
                continue

            mat_no = s["mat_no"]
            ip_val = s["ip_address"] or ''
            timer_start = s["timer_started_at"] or str(now_epoch)

            unassigned_jobs = con.execute("""
                SELECT j.id FROM jobs j
                JOIN work_sessions ws ON ws.id = j.session_id
                WHERE j.mat_no = ? AND ws.is_open = 1 AND j.status = 'available'
                  AND j.id NOT IN (SELECT job_id FROM allocations WHERE status != 'reported')
            """, (mat_no,)).fetchall()

            if unassigned_jobs:
                con.execute("""
                    UPDATE allocations SET status='started', finished_at=NULL
                    WHERE user_id=? AND status='finished' AND job_id IN (
                        SELECT id FROM jobs WHERE mat_no=?
                    )
                """, (user_id, mat_no))
                con.execute("""
                    UPDATE jobs SET status='assigned' WHERE mat_no=? AND status='finished'
                """, (mat_no,))

                for uj in unassigned_jobs:
                    create_allocation(con, uj["id"], user_id, manual=False)
                    con.execute("UPDATE allocations SET is_new_upload=1 WHERE job_id=? AND user_id=?", (uj["id"], user_id))
                    linked_count += 1

        if linked_count > 0:
            con.commit()
        return linked_count
    except Exception as e:
        print("Persistent continuity scan error:", e)
        return 0


def get_session_by_id(con, session_id):
    return con.execute(
        "SELECT * FROM work_sessions WHERE id=?", (session_id,)
    ).fetchone()


def current_allocation_session(con):
    return con.execute("""
        SELECT * FROM work_sessions
        WHERE is_current=1 AND is_open=1
        LIMIT 1
    """).fetchone()


def available_job(con, session_id, user_id=None):
    if user_id:
        return con.execute("""
            SELECT j.* FROM jobs j
            JOIN work_sessions s ON s.id = j.session_id
            WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
              AND j.id NOT IN (
                  SELECT job_id FROM allocations WHERE status != 'reported'
              )
              AND j.mat_no NOT IN (
                  SELECT j2.mat_no FROM allocations a2
                  JOIN jobs j2 ON j2.id = a2.job_id
                  WHERE j2.session_id = ? AND a2.user_id != ? AND a2.status != 'reported'
              )
            ORDER BY j.is_priority DESC, RANDOM()
            LIMIT 1
        """, (session_id, session_id, user_id)).fetchone()
    else:
        return con.execute("""
            SELECT j.* FROM jobs j
            JOIN work_sessions s ON s.id = j.session_id
            WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
              AND j.id NOT IN (
                  SELECT job_id FROM allocations WHERE status != 'reported'
              )
            ORDER BY j.is_priority DESC, RANDOM()
            LIMIT 1
        """, (session_id,)).fetchone()


def create_allocation(con, job_id, user_id, manual=False,
                      admin_id=None, replacement_for=None):
    job = con.execute(
        "SELECT * FROM jobs WHERE id=?", (job_id,)
    ).fetchone()
    if not job or job["status"] != "available":
        raise ValueError("This job is not available.")

    # Double check no active allocation exists for this job
    existing = con.execute("SELECT 1 FROM allocations WHERE job_id=? AND status != 'reported'", (job_id,)).fetchone()
    if existing:
        con.execute("UPDATE jobs SET status='assigned' WHERE id=?", (job_id,))
        raise ValueError("This job has already been allocated.")

    default_unlock_epoch = int(time.time()) + 900
    done_unlock_str = str(default_unlock_epoch)

    con.execute("""
        INSERT INTO allocations(
            job_id,user_id,status,created_at,manual,admin_id,replacement_for,done_btn_unlock_at,done_btn_override
        ) VALUES(?,?,'allocated',?,?,?,?,?,0)
    """, (
        job_id, user_id, now(), int(manual), admin_id, replacement_for, done_unlock_str
    ))
    allocation_id = con.execute(
        "SELECT last_insert_rowid()"
    ).fetchone()[0]
    con.execute(
        "UPDATE jobs SET status='assigned' WHERE id=?", (job_id,)
    )
    return allocation_id


def allocate_jobs_to_user(con, session_id, user_id, requested_count, manual=False, admin_id=None, max_multi_mats_allowed=2):
    if is_global_allocation_paused(con) and not manual:
        raise ValueError("Job allocations are currently paused globally by the administrator.")

    u_row = con.execute("SELECT active, approved, allocations_blocked FROM users WHERE id=?", (user_id,)).fetchone()
    if not u_row or not u_row["active"] or not u_row["approved"]:
        return 0, 0
    if u_row["allocations_blocked"] and not manual:
        return 0, 0

    session_row = con.execute("SELECT is_open FROM work_sessions WHERE id=?", (session_id,)).fetchone()
    if not session_row or not session_row["is_open"]:
        raise ValueError("This session table is closed. Allocations have stopped.")

    total_units_allocated = 0
    total_jobs_allocated = 0
    multi_course_mats_allocated = 0

    while total_units_allocated < requested_count:
        mat_no = None

        # 1. First Priority: Check if user already owns any students with remaining unallocated courses in THIS session
        own_mat_job = con.execute("""
            SELECT j.mat_no FROM jobs j
            JOIN work_sessions s ON s.id = j.session_id
            WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
              AND j.id NOT IN (
                  SELECT job_id FROM allocations WHERE status != 'reported'
              )
              AND j.mat_no IN (
                  SELECT j2.mat_no FROM allocations a2
                  JOIN jobs j2 ON j2.id = a2.job_id
                  WHERE j2.session_id = ? AND a2.user_id = ? AND a2.status != 'reported'
              )
            GROUP BY j.mat_no
            ORDER BY MAX(j.is_priority) DESC, RANDOM()
            LIMIT 1
        """, (session_id, session_id, user_id)).fetchone()

        if own_mat_job:
            mat_no = own_mat_job["mat_no"]
        else:
            # 2. Second Priority (Multi-Course Scan): Scan for students with 2+ courses ONLY IF max_multi_mats_allowed > 0
            if multi_course_mats_allocated < max_multi_mats_allowed:
                multi_mat_row = con.execute("""
                    SELECT j.mat_no FROM jobs j
                    JOIN work_sessions s ON s.id = j.session_id
                    WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
                      AND j.id NOT IN (
                          SELECT job_id FROM allocations WHERE status != 'reported'
                      )
                      AND j.mat_no NOT IN (
                          SELECT j2.mat_no FROM allocations a2
                          JOIN jobs j2 ON j2.id = a2.job_id
                          WHERE j2.session_id = ? AND a2.user_id != ? AND a2.status != 'reported'
                      )
                    GROUP BY j.mat_no
                    HAVING COUNT(*) > 1
                    ORDER BY MAX(j.is_priority) DESC, RANDOM()
                    LIMIT 1
                """, (session_id, session_id, user_id)).fetchone()

                if multi_mat_row:
                    mat_no = multi_mat_row["mat_no"]

            # 3. Third Priority (or if max_multi_mats_allowed limit reached): Strictly scan for single-course students (COUNT(*) == 1)
            if not mat_no:
                single_mat_row = con.execute("""
                    SELECT j.mat_no FROM jobs j
                    JOIN work_sessions s ON s.id = j.session_id
                    WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
                      AND j.id NOT IN (
                          SELECT job_id FROM allocations WHERE status != 'reported'
                      )
                      AND j.mat_no NOT IN (
                          SELECT j2.mat_no FROM allocations a2
                          JOIN jobs j2 ON j2.id = a2.job_id
                          WHERE j2.session_id = ? AND a2.user_id != ? AND a2.status != 'reported'
                      )
                    GROUP BY j.mat_no
                    HAVING COUNT(*) = 1
                    ORDER BY MAX(j.is_priority) DESC, RANDOM()
                    LIMIT 1
                """, (session_id, session_id, user_id)).fetchone()

                if single_mat_row:
                    mat_no = single_mat_row["mat_no"]

            # 4. Fallback: Pick any available student not owned by another user
            if not mat_no:
                mat_row = con.execute("""
                    SELECT j.mat_no FROM jobs j
                    JOIN work_sessions s ON s.id = j.session_id
                    WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
                      AND j.id NOT IN (
                          SELECT job_id FROM allocations WHERE status != 'reported'
                      )
                      AND j.mat_no NOT IN (
                          SELECT j2.mat_no FROM allocations a2
                          JOIN jobs j2 ON j2.id = a2.job_id
                          WHERE j2.session_id = ? AND a2.user_id != ? AND a2.status != 'reported'
                      )
                    GROUP BY j.mat_no
                    ORDER BY MAX(j.is_priority) DESC, RANDOM()
                    LIMIT 1
                """, (session_id, session_id, user_id)).fetchone()

                if mat_row:
                    mat_no = mat_row["mat_no"]

            # 5. Final Fallback Pool Sweep: Pick ANY remaining available job in this session table to guarantee ZERO unallocated leftovers!
            if not mat_no:
                sweep_row = con.execute("""
                    SELECT j.mat_no FROM jobs j
                    JOIN work_sessions s ON s.id = j.session_id
                    WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
                      AND j.id NOT IN (
                          SELECT job_id FROM allocations WHERE status != 'reported'
                      )
                    ORDER BY j.is_priority DESC, RANDOM()
                    LIMIT 1
                """, (session_id,)).fetchone()

                if sweep_row:
                    mat_no = sweep_row["mat_no"]

            if not mat_no:
                break

        mat_jobs = con.execute("""
            SELECT j.* FROM jobs j
            JOIN work_sessions s ON s.id = j.session_id
            WHERE j.session_id=? AND s.is_open=1 AND j.mat_no=? AND j.status='available'
              AND j.id NOT IN (
                  SELECT job_id FROM allocations WHERE status != 'reported'
              )
            ORDER BY j.id
        """, (session_id, mat_no)).fetchall()

        if not mat_jobs:
            continue

        is_multi_course = len(mat_jobs) > 1

        allocated_in_round = 0
        for mj in mat_jobs:
            existing = con.execute("""
                SELECT 1 FROM allocations WHERE job_id = ? AND status != 'reported'
            """, (mj["id"],)).fetchone()
            if existing:
                continue

            create_allocation(con, mj["id"], user_id, manual=manual, admin_id=admin_id)
            total_jobs_allocated += 1
            allocated_in_round += 1

            if requested_count == 1:
                break

        if allocated_in_round > 0:
            total_units_allocated += 1
            if is_multi_course:
                multi_course_mats_allocated += 1

        remaining_mats = con.execute("""
            SELECT COUNT(DISTINCT j.mat_no) AS n FROM jobs j
            JOIN work_sessions s ON s.id = j.session_id
            WHERE j.session_id=? AND s.is_open=1 AND j.status='available'
              AND j.id NOT IN (SELECT job_id FROM allocations WHERE status != 'reported')
        """, (session_id,)).fetchone()["n"]

        if remaining_mats == 0 or total_units_allocated >= requested_count:
            break

    return total_units_allocated, multi_course_mats_allocated

    return total_jobs_allocated

    return total_jobs_allocated

    return total_jobs_allocated


@app.route("/admin/job/<int:job_id>/toggle-priority", methods=["POST"])
@login_required
@admin_required
def admin_toggle_priority(job_id):
    con = get_db()
    job = con.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
    if not job:
        abort(404)

    new_val = 0 if job["is_priority"] else 1
    con.execute("UPDATE jobs SET is_priority=? WHERE id=?", (new_val, job_id))
    con.commit()

    status_label = "Priority" if new_val else "Standard"
    audit(current_user()["id"], "TOGGLE_PRIORITY", f"Job #{job_id} ({job['mat_no']} / {job['course_code']}) set to {status_label}")
    flash(f"Job successfully set to {status_label}.", "success")
    return redirect(request.referrer or url_for("admin_jobs"))


def scored_job_count(con, user_id):
    row = con.execute("""
        SELECT COUNT(*) AS total FROM allocations
        WHERE user_id=? AND score IS NOT NULL
    """, (user_id,)).fetchone()
    return row["total"]


def user_allocation_rows(con, user_id):
    rows = con.execute("""
        SELECT
            MIN(a.id) AS id,
            a.user_id,
            j.session_id,
            GROUP_CONCAT(DISTINCT s.name) AS session_name,
            j.mat_no,
            GROUP_CONCAT(DISTINCT j.course_code) AS course_code,
            j.student_name,
            j.signature_id,
            j.department,
            j.source,
            CASE
                WHEN SUM(CASE WHEN a.status IN ('shown', 'started') THEN 1 ELSE 0 END) > 0 THEN 'started'
                WHEN SUM(CASE WHEN a.status = 'allocated' THEN 1 ELSE 0 END) > 0 THEN 'allocated'
                ELSE MAX(a.status)
            END AS status,
            COUNT(DISTINCT j.course_code) AS multi_count,
            GROUP_CONCAT(DISTINCT j.course_code) AS all_student_courses,
            MAX(a.score) AS score,
            MAX(a.ip_address) AS ip_address,
            MAX(a.timer_started_at) AS timer_started_at,
            MAX(a.done_btn_unlock_at) AS done_btn_unlock_at,
            MAX(a.done_btn_override) AS done_btn_override,
            MAX(a.is_new_upload) AS is_new_upload,
            MAX(a.created_at) AS created_at,
            MAX(a.started_at) AS started_at,
            MAX(a.finished_at) AS finished_at
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE a.user_id = ? AND j.mat_no IN (
            SELECT j_sub.mat_no FROM allocations a_sub
            JOIN jobs j_sub ON j_sub.id = a_sub.job_id
            WHERE a_sub.user_id = ? AND a_sub.status IN ('allocated', 'shown', 'started')
        ) AND a.status IN ('allocated', 'shown', 'started', 'finished', 'scored')
        GROUP BY j.mat_no
        ORDER BY MIN(a.id) DESC
    """, (user_id, user_id)).fetchall()

    result = []
    for r in rows:
        r_dict = dict(r)
        courses = con.execute("""
            SELECT j.course_code, MAX(a.id) AS allocation_id, MAX(a.status) AS status, MAX(s.name) AS session_name
            FROM allocations a
            JOIN jobs j ON j.id = a.job_id
            JOIN work_sessions s ON s.id = j.session_id
            WHERE a.user_id = ? AND j.mat_no = ? AND a.status IN ('allocated', 'shown', 'started', 'finished', 'scored')
            GROUP BY j.course_code
            ORDER BY MIN(a.id)
        """, (user_id, r["mat_no"])).fetchall()
        r_dict["course_list"] = [dict(c) for c in courses]
        result.append(r_dict)

    return result


def user_completed_allocation_rows(con, user_id):
    return con.execute("""
        SELECT
            MIN(a.id) AS id,
            a.user_id,
            j.session_id,
            GROUP_CONCAT(DISTINCT s.name) AS session_name,
            j.mat_no,
            GROUP_CONCAT(DISTINCT j.course_code) AS course_code,
            j.student_name,
            j.signature_id,
            j.department,
            j.source,
            MIN(a.status) AS status,
            COUNT(DISTINCT j.course_code) AS multi_count,
            GROUP_CONCAT(DISTINCT j.course_code) AS all_student_courses,
            MAX(a.score) AS score,
            MAX(a.ip_address) AS ip_address,
            MAX(a.timer_started_at) AS timer_started_at,
            MAX(a.created_at) AS created_at,
            MAX(a.started_at) AS started_at,
            MAX(a.submitted_at) AS submitted_at,
            MAX(a.finished_at) AS finished_at
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE a.user_id = ? AND a.status IN ('finished', 'scored')
          AND j.mat_no NOT IN (
              SELECT j_active.mat_no FROM allocations a_active
              JOIN jobs j_active ON j_active.id = a_active.job_id
              WHERE a_active.user_id = ? AND a_active.status IN ('allocated', 'shown', 'started')
          )
        GROUP BY j.mat_no
        ORDER BY MIN(a.id) DESC
    """, (user_id, user_id)).fetchall()


def user_report_rows(con, user_id):
    return con.execute("""
        SELECT r.*, j.mat_no, j.course_code, s.name AS session_name
        FROM reports r
        JOIN jobs j ON j.id = r.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE r.user_id = ?
        ORDER BY r.id DESC
    """, (user_id,)).fetchall()


# ============================================================
# MULTI-FORMAT RECORD IMPORT PARSER (.txt, .docx, .csv, .xlsx)
# ============================================================

def parse_records_with_gemini(raw_text):
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key or not raw_text.strip():
        return None

    prompt = f"""
You are an AI data extraction assistant for an examination marking portal.
Extract all exam job records from the following text and organize them into structured JSON.

Rules:
1. Matriculation Number must start with lowercase "nou" followed by 9 digits (e.g. nou261113275). Heal any OCR mistakes (e.g. letter O -> digit 0).
2. Course Code must be 3 letters followed by 3 digits (e.g. PCR111, GST101, NSC209).
3. Assign each record to one of the 3 work session times: "8:00 AM", "11:00 AM", or "2:00 PM".
4. Extract Student Name, Department, and Signature ID if present.

Return ONLY a raw valid JSON array of objects with keys:
"mat_no", "course_code", "student_name", "department", "signature_id", "session_time".

Text to parse:
{raw_text}
"""
    try:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key={api_key}"
        headers = {"Content-Type": "application/json"}
        payload = json.dumps({"contents": [{"parts": [{"text": prompt}]}]}).encode("utf-8")

        req = urllib.request.Request(url, data=payload, headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=15) as response:
            res_json = json.loads(response.read().decode())
            text = res_json['candidates'][0]['content']['parts'][0]['text']
            text = re.sub(r"^```(?:json)?\s*", "", text.strip(), flags=re.I)
            text = re.sub(r"\s*```$", "", text.strip())
            dict_items = json.loads(text)
            if isinstance(dict_items, list):
                return dict_items
    except Exception as e:
        print("Gemini API call warning:", e)
    return None


def parse_records_from_rows(rows_data, raw_text=""):
    """
    Ultra-Robust AI & Heuristic Multi-Column Record Parser:
    - Tracks active Session Time headers (e.g. 8:30AM, 11:00AM, 2:00PM).
    - Tracks active Course Section headers (e.g. BED111, BUA107, GST204).
    - Parses tab-separated (\t) and column-structured tables.
    - Generates clean unique identifiers if matriculation numbers are missing so ZERO rows are ever skipped.
    """
    if raw_text:
        gemini_items = parse_records_with_gemini(raw_text)
        if gemini_items:
            records = []
            corrected_count = 0
            for idx, item in enumerate(gemini_items):
                mat, mat_valid, mat_corrected = intelligent_cleanse_mat(str(item.get("mat_no", "")))
                course, course_valid, course_corrected = intelligent_cleanse_course(str(item.get("course_code", "")))
                if not mat_valid:
                    sig = str(item.get("signature_id", "")).strip()
                    mat = f"nou{sig.replace('-', '').lower()[:9]}" if sig else f"nou0000{idx+1:05d}"
                    mat_valid = True
                if mat_valid and course_valid:
                    if mat_corrected or course_corrected:
                        corrected_count += 1
                    session_bucket = intelligent_session_bucket(str(item.get("session_time", "")))
                    records.append({
                        "mat_no": mat,
                        "course_code": course,
                        "student_name": str(item.get("student_name", "")).strip(),
                        "signature_id": str(item.get("signature_id", "")).strip(),
                        "department": str(item.get("department", "")).strip(),
                        "time_str": str(item.get("session_time", "")).strip(),
                        "session_bucket": session_bucket,
                        "source": f"{mat} {course}",
                    })
            if records:
                return records, corrected_count

    # Built-in AI Heuristic State Machine Parser
    records = []
    current_time_str = ""
    current_course_header = ""
    corrected_count = 0
    generated_counter = 100000000

    for idx, item in enumerate(rows_data):
        if isinstance(item, dict):
            raw_mat = str(item.get("mat_no", ""))
            raw_course = str(item.get("course_code", ""))
            student_name = str(item.get("student_name", "")).strip()
            department = str(item.get("department", "")).strip()
            signature_id = str(item.get("signature_id", "")).strip()
            time_str = str(item.get("time_str", "")).strip()
            source = str(item.get("source", ""))
        else:
            line = str(item).strip()
            if not line:
                continue

            # Skip table header title row (e.g. S/N SIGNATURE ID NAME MAT. NO...)
            if "MAT." in line.upper() and "COURSE" in line.upper():
                continue

            times = TIME_PATTERN.findall(line)
            mats = MAT_HEAL_PATTERN.findall(line)
            courses = COURSE_HEAL_PATTERN.findall(line.upper())

            # 1. Session Time Header detection (e.g. "8:30AM", "11AM", "2PM")
            if times and not mats and not courses:
                current_time_str = times[0].strip()
                continue

            parts = [p.strip() for p in line.split("\t")] if "\t" in line else [p.strip() for p in line.split("  ") if p.strip()]
            non_empty_parts = [p for p in parts if p]

            # 2. Course Section Header detection (e.g. "BED111", "BUA107", "GST204" on header line)
            if courses and not mats and len(non_empty_parts) <= 1:
                current_course_header = courses[0]
                continue

            raw_mat = mats[0] if mats else ""
            raw_course = courses[0] if courses else current_course_header
            time_str = times[0].strip() if times else current_time_str

            signature_id = ""
            student_name = ""
            department = ""
            source = line

            if len(parts) >= 3:
                for p in parts:
                    if p.startswith("SIG-") or "SIG" in p:
                        signature_id = p
                    elif MAT_HEAL_PATTERN.search(p):
                        raw_mat = MAT_HEAL_PATTERN.search(p).group(0)
                    elif COURSE_HEAL_PATTERN.search(p.upper()) and not raw_course:
                        raw_course = COURSE_HEAL_PATTERN.search(p.upper()).group(0)

            if not raw_mat:
                if signature_id:
                    clean_sig = re.sub(r"[^a-zA-Z0-9]", "", signature_id).lower()
                    raw_mat = f"nou{clean_sig[:9].ljust(9, '0')}"
                else:
                    generated_counter += 1
                    raw_mat = f"nou{generated_counter}"

            if not raw_course and current_course_header:
                raw_course = current_course_header

        # AI Smart Healing & Validation
        mat, mat_valid, mat_corrected = intelligent_cleanse_mat(raw_mat)
        course, course_valid, course_corrected = intelligent_cleanse_course(raw_course)

        if not mat_valid or not course_valid:
            continue

        if mat_corrected or course_corrected:
            corrected_count += 1

        session_bucket = intelligent_session_bucket(time_str)

        records.append({
            "mat_no": mat,
            "course_code": course,
            "student_name": student_name,
            "signature_id": signature_id,
            "department": department,
            "time_str": time_str,
            "session_bucket": session_bucket,
            "allocated_user": str(item.get("allocated_user", "")).strip() if isinstance(item, dict) else "",
            "station_ip": str(item.get("station_ip", "")).strip() if isinstance(item, dict) else "",
            "status": str(item.get("status", "")).strip().lower() if isinstance(item, dict) else "",
            "source": source,
        })

    return records, corrected_count


def extract_upload(file):
    filename = secure_filename(file.filename or "")
    extension = os.path.splitext(filename)[1].lower()

    if extension == ".txt":
        content = file.read().decode("utf-8-sig", errors="replace")
        return parse_records_from_rows(content.splitlines())

    if extension == ".docx":
        document = Document(io.BytesIO(file.read()))
        lines = [p.text for p in document.paragraphs if p.text.strip()]
        for table in document.tables:
            for row in table.rows:
                lines.append(" | ".join(cell.text for cell in row.cells))
        return parse_records_from_rows(lines)

    if extension == ".csv":
        content = file.read().decode("utf-8-sig", errors="replace")
        reader = csv.reader(io.StringIO(content))
        rows = list(reader)
        if not rows:
            return []

        header = [c.strip().lower() for c in rows[0]]
        mat_idx = -1
        course_idx = -1
        name_idx = -1
        dept_idx = -1
        sig_idx = -1
        user_idx = -1
        ip_idx = -1
        status_idx = -1

        for idx, col in enumerate(header):
            if "mat" in col or "matric" in col:
                mat_idx = idx
            elif "course" in col or "code" in col:
                course_idx = idx
            elif "name" in col or "student" in col:
                name_idx = idx
            elif "dept" in col or "department" in col:
                dept_idx = idx
            elif "sig" in col or "signature" in col:
                sig_idx = idx
            elif ("user" in col or "allocated" in col or "username" in col) and not col.endswith(" at") and not col.endswith("_at") and "date" not in col and "time" not in col:
                user_idx = idx
            elif "ip" in col or "station" in col:
                ip_idx = idx
            elif "status" in col:
                status_idx = idx

        if mat_idx != -1 and course_idx != -1:
            dict_records = []
            for row in rows[1:]:
                if not row or len(row) <= max(mat_idx, course_idx):
                    continue
                dict_records.append({
                    "mat_no": row[mat_idx],
                    "course_code": row[course_idx],
                    "student_name": row[name_idx] if name_idx != -1 and name_idx < len(row) else "",
                    "department": row[dept_idx] if dept_idx != -1 and dept_idx < len(row) else "",
                    "signature_id": row[sig_idx] if sig_idx != -1 and sig_idx < len(row) else "",
                    "allocated_user": row[user_idx] if user_idx != -1 and user_idx < len(row) else "",
                    "station_ip": row[ip_idx] if ip_idx != -1 and ip_idx < len(row) else "",
                    "status": row[status_idx] if status_idx != -1 and status_idx < len(row) else "",
                    "source": " | ".join(row),
                })
            return parse_records_from_rows(dict_records)
        else:
            lines = [" | ".join(r) for r in rows]
            return parse_records_from_rows(lines)

    if extension == ".xlsx":
        workbook = openpyxl.load_workbook(io.BytesIO(file.read()), data_only=True)
        sheet = workbook.active
        rows = []
        for row in sheet.iter_rows(values_only=True):
            if any(row):
                rows.append([str(c) if c is not None else "" for c in row])

        if not rows:
            return []

        header = [c.strip().lower() for c in rows[0]]
        mat_idx = -1
        course_idx = -1
        name_idx = -1
        dept_idx = -1
        sig_idx = -1
        user_idx = -1
        ip_idx = -1
        status_idx = -1

        for idx, col in enumerate(header):
            if "mat" in col or "matric" in col:
                mat_idx = idx
            elif "course" in col or "code" in col:
                course_idx = idx
            elif "name" in col or "student" in col:
                name_idx = idx
            elif "dept" in col or "department" in col:
                dept_idx = idx
            elif "sig" in col or "signature" in col:
                sig_idx = idx
            elif ("user" in col or "allocated" in col or "username" in col) and not col.endswith(" at") and not col.endswith("_at") and "date" not in col and "time" not in col:
                user_idx = idx
            elif "ip" in col or "station" in col:
                ip_idx = idx
            elif "status" in col:
                status_idx = idx

        if mat_idx != -1 and course_idx != -1:
            dict_records = []
            for row in rows[1:]:
                if not row or len(row) <= max(mat_idx, course_idx):
                    continue
                dict_records.append({
                    "mat_no": row[mat_idx],
                    "course_code": row[course_idx],
                    "student_name": row[name_idx] if name_idx != -1 and name_idx < len(row) else "",
                    "department": row[dept_idx] if dept_idx != -1 and dept_idx < len(row) else "",
                    "signature_id": row[sig_idx] if sig_idx != -1 and sig_idx < len(row) else "",
                    "allocated_user": row[user_idx] if user_idx != -1 and user_idx < len(row) else "",
                    "station_ip": row[ip_idx] if ip_idx != -1 and ip_idx < len(row) else "",
                    "status": row[status_idx] if status_idx != -1 and status_idx < len(row) else "",
                    "source": " | ".join(row),
                })
            return parse_records_from_rows(dict_records)
        else:
            lines = [" | ".join(r) for r in rows]
            return parse_records_from_rows(lines)

    raise ValueError("Only .docx, .txt, .csv, and .xlsx files are supported.")


# ============================================================
# PUBLIC ROUTES (Setup, Auth, Landing)
# ============================================================

@app.route("/")
def index():
    if current_user():
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))


@app.route("/setup", methods=["GET", "POST"])
def setup():
    con = get_db()
    count = con.execute(
        "SELECT COUNT(*) AS n FROM users WHERE role='admin'"
    ).fetchone()["n"]

    if count > 0 and request.method == "GET":
        return render_template("setup.html", disabled=True, user=current_user())

    if request.method == "POST":
        if count > 0:
            flash("Initial admin account already exists. Setup is disabled.", "danger")
            return redirect(url_for("login"))

        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if len(password) < 12:
            flash("Use a password with at least 12 characters.", "warning")
            return redirect(url_for("setup"))

        try:
            con.execute("""
                INSERT INTO users(username,email,password_hash,role,approved,created_at)
                VALUES(?,?,?,'admin',1,?)
            """, (username, email, generate_password_hash(password), now()))
            con.commit()
            flash("Administrator created successfully. Please log in.", "success")
        except sqlite3.IntegrityError:
            flash("Username or email already exists.", "danger")

        return redirect(url_for("login"))

    return render_template("setup.html", disabled=False, user=current_user())


@app.route("/register", methods=["GET", "POST"])
def register():
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        email = request.form.get("email", "").strip().lower()
        password = request.form.get("password", "")

        if len(username) < 3 or len(password) < 12:
            flash("Username must be at least 3 characters and password at least 12.", "danger")
            return redirect(url_for("register"))

        con = get_db()
        try:
            con.execute("""
                INSERT INTO users(username,email,password_hash,created_at)
                VALUES(?,?,?,?)
            """, (username, email, generate_password_hash(password), now()))
            con.commit()
            notify_admin("New user registration awaiting approval: " + username)
            flash("Registration received. Please wait for administrator approval.", "success")
            return redirect(url_for("login"))
        except sqlite3.IntegrityError:
            flash("That username or email is already registered.", "danger")

    return render_template("register.html", user=current_user())


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        identity = request.form.get("identity", "").strip()
        password = request.form.get("password", "")

        con = get_db()
        user = con.execute("""
            SELECT * FROM users
            WHERE username=? OR email=?
        """, (identity, identity.lower())).fetchone()

        if not user or not check_password_hash(user["password_hash"], password):
            flash("Incorrect login credentials.", "danger")
            return redirect(url_for("login"))

        if not user["active"]:
            flash("Your account has been suspended.", "danger")
            return redirect(url_for("login"))

        if user["role"] == "user" and not user["approved"]:
            flash("Your account is awaiting administrator approval.", "warning")
            return redirect(url_for("login"))

        session.clear()
        session["user_id"] = user["id"]
        session["csrf"] = secrets.token_hex(32)
        flash(f"Welcome back, {user['username']}!", "success")
        return redirect(url_for("dashboard"))

    return render_template("login.html", user=current_user())


@app.route("/logout")
def logout():
    session.clear()
    flash("You have logged out.", "info")
    return redirect(url_for("login"))


# ============================================================
# USER DASHBOARD & WORKFLOW
# ============================================================

@app.route("/dashboard")
@login_required
def dashboard():
    user = current_user()

    if user["role"] == "admin":
        return redirect(url_for("admin_dashboard"))

    con = get_db()
    run_persistent_continuity_scan(con)
    allocations = user_allocation_rows(con, user["id"])
    completed_allocations_raw = user_completed_allocation_rows(con, user["id"])
    completed_allocations = []
    for r in completed_allocations_raw:
        r_dict = dict(r)
        finish_str = r_dict.get("finished_at")
        finish_epoch = 0
        if finish_str:
            try:
                dt = datetime.strptime(finish_str, "%Y-%m-%d %H:%M:%S")
                finish_epoch = int(dt.timestamp())
            except ValueError:
                finish_epoch = int(time.time())
        r_dict["finished_epoch"] = finish_epoch
        completed_allocations.append(r_dict)

    user_reports = user_report_rows(con, user["id"])
    open_sessions = con.execute("SELECT * FROM work_sessions WHERE is_open=1 ORDER BY sequence").fetchall()
    scored = scored_job_count(con, user["id"])

    return render_template(
        "dashboard.html",
        user=user,
        allocations=allocations,
        completed_allocations=completed_allocations,
        user_reports=user_reports,
        open_sessions=open_sessions,
        scored=scored
    )


def allocate_jobs_mixed_sessions(con, user_id, requested_count, manual=False, admin_id=None):
    u_row = con.execute("SELECT active, approved, allocations_blocked FROM users WHERE id=?", (user_id,)).fetchone()
    if not u_row or not u_row["active"] or not u_row["approved"]:
        return 0
    if u_row["allocations_blocked"] and not manual:
        return 0

    open_sessions = con.execute("""
        SELECT * FROM work_sessions WHERE is_open=1 ORDER BY sequence
    """).fetchall()

    if not open_sessions:
        raise ValueError("There are no open allocation sessions.")

    # Single session direct allocation
    if len(open_sessions) == 1:
        u_alloc, _ = allocate_jobs_to_user(con, open_sessions[0]["id"], user_id, requested_count, manual=manual, admin_id=admin_id, max_multi_mats_allowed=2)
        return u_alloc

    total_units_allocated = 0
    multi_mats_total = 0
    attempts = 0

    while total_units_allocated < requested_count and attempts < (requested_count * 5):
        attempts += 1
        rem_multi = max(0, 2 - multi_mats_total)

        available_sessions = []
        for s in open_sessions:
            cnt = con.execute("""
                SELECT COUNT(DISTINCT j.mat_no) AS n FROM jobs j
                WHERE j.session_id=? AND j.status='available'
                  AND j.id NOT IN (SELECT job_id FROM allocations WHERE status != 'reported')
            """, (s["id"],)).fetchone()["n"]

            if cnt > 0:
                available_sessions.append(s)

        if not available_sessions:
            break

        target_session = random.choice(available_sessions)
        u_alloc, m_alloc = allocate_jobs_to_user(
            con, target_session["id"], user_id, 1,
            manual=manual, admin_id=admin_id,
            max_multi_mats_allowed=rem_multi
        )
        if u_alloc > 0:
            total_units_allocated += u_alloc
            multi_mats_total += m_alloc

    return total_units_allocated


@app.route("/request-jobs", methods=["POST"])
@login_required
def request_jobs():
    user = current_user()
    if user["role"] != "user":
        abort(403)

    con = get_db()
    if is_global_allocation_paused(con):
        flash("Job allocations are currently paused globally by the administrator.", "danger")
        return redirect(url_for("dashboard"))

    user_dict = dict(user) if user else {}

    if user_dict.get("allocations_blocked"):
        flash("Your account has been temporarily blocked from receiving new job allocations by the administrator.", "danger")
        return redirect(url_for("dashboard"))

    user_max_limit = user_dict.get("max_job_limit") or 8

    con = get_db()
    open_sessions = con.execute("SELECT * FROM work_sessions WHERE is_open=1").fetchall()

    if not open_sessions:
        flash("There are no open allocation sessions.", "danger")
        return redirect(url_for("dashboard"))

    active_unsubmitted = con.execute("""
        SELECT COUNT(*) AS n FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        WHERE a.user_id = ? AND a.status IN ('allocated', 'shown', 'started')
    """, (user["id"],)).fetchone()["n"]

    if active_unsubmitted >= user_max_limit:
        flash(f"You have reached your limit of {user_max_limit} active unsubmitted jobs. Please submit some before requesting new ones.", "warning")
        return redirect(url_for("dashboard"))

    try:
        quantity = int(request.form.get("quantity", "0"))
    except ValueError:
        quantity = 0

    if quantity < 1 or quantity > 6:
        flash("You cannot request more than 6 jobs at a time (maximum 6 jobs per request).", "warning")
        return redirect(url_for("dashboard"))

    twenty_mins_ago = datetime.now() - timedelta(minutes=20)
    twenty_mins_ago_str = twenty_mins_ago.strftime("%Y-%m-%d %H:%M:%S")

    recent_allocated_count = con.execute("""
        SELECT COUNT(*) AS n FROM allocations
        WHERE user_id = ? AND created_at >= ? AND status != 'reported'
    """, (user["id"], twenty_mins_ago_str)).fetchone()["n"]

    if recent_allocated_count + quantity > 6:
        max_allowed = max(0, 6 - recent_allocated_count)
        flash(f"Rate limit: You have received {recent_allocated_count} job(s) in the last 20 minutes. You can request at most {max_allowed} more job(s) right now.", "warning")
        return redirect(url_for("dashboard"))

    if active_unsubmitted + quantity > user_max_limit:
        flash(f"You currently have {active_unsubmitted} active job(s). You can request at most {user_max_limit - active_unsubmitted} more job(s) (your limit is {user_max_limit} active).", "warning")
        return redirect(url_for("dashboard"))

    allocated = 0
    try:
        con.execute("BEGIN IMMEDIATE")
        allocated = allocate_jobs_mixed_sessions(con, user["id"], quantity, manual=False)
        con.commit()
    except Exception as e:
        con.rollback()
        flash(f"Error allocating jobs: {e}", "danger")
        return redirect(url_for("dashboard"))

    if allocated > 0:
        if allocated < quantity:
            flash(f"Partial allocation: Only {allocated} job(s) were available and allocated (that is all that remains across open sessions).", "warning")
        else:
            flash(f"Successfully allocated {allocated} job(s) mixed across open session tables.", "success")
    else:
        flash("No available jobs remain in the open sessions.", "warning")

    return redirect(url_for("dashboard"))


def get_owned_allocation(con, allocation_id, user_id):
    row = con.execute("""
        SELECT a.*, j.session_id, j.mat_no, j.course_code
        FROM allocations a JOIN jobs j ON j.id=a.job_id
        WHERE a.id=? AND a.user_id=?
    """, (allocation_id, user_id)).fetchone()
    if not row:
        abort(404)
    return row


@app.route("/allocation/<int:allocation_id>/show", methods=["POST"])
@login_required
def show_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] not in ("allocated", "shown", "started"):
        flash("This job cannot be opened in its current state.", "warning")
        return redirect(url_for("dashboard"))

    ip_address = request.form.get("ip_address", "").strip()
    if not ip_address:
        flash("Please enter an IP number or station identifier to open this job.", "danger")
        return redirect(url_for("dashboard"))

    now_epoch = int(time.time())
    now_str = now()

    con.execute("""
        UPDATE allocations
        SET status='started',
            shown_at = COALESCE(shown_at, ?),
            started_at = COALESCE(started_at, ?),
            timer_started_at = COALESCE(timer_started_at, ?),
            ip_address = ?
        WHERE user_id=? AND job_id IN (
            SELECT id FROM jobs WHERE mat_no=?
        ) AND status IN ('allocated', 'shown', 'started')
    """, (now_str, now_str, str(now_epoch), ip_address, user["id"], row["mat_no"]))
    con.commit()
    flash(f"Job opened with IP/Station '{ip_address}' and 45-minute timer started!", "success")
    return redirect(url_for("dashboard"))


@app.route("/allocation/<int:allocation_id>/submit", methods=["POST"])
@login_required
def submit_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] not in ("started", "finished", "shown", "allocated"):
        flash("This job cannot be submitted in its current state.", "warning")
        return redirect(url_for("dashboard"))

    # Only enforce 45-min timer check if job is still in active state ('started'/'shown'/'allocated')
    # If job is already in Completed Folder ('finished'), allow INSTANT submission!
    if row["status"] in ("started", "shown", "allocated") and row["timer_started_at"]:
        start_val = str(row["timer_started_at"])
        if start_val.isdigit():
            elapsed_secs = int(time.time()) - int(start_val)
        else:
            try:
                start_dt = datetime.strptime(start_val, "%Y-%m-%d %H:%M:%S")
                elapsed_secs = (datetime.now() - start_dt).total_seconds()
            except ValueError:
                elapsed_secs = 2700

        if elapsed_secs < 2700:
            flash("Submit button is unlocked only when the 45-minute job timer has expired.", "warning")
            return redirect(url_for("dashboard"))

    try:
        score = float(request.form.get("score", "100"))
    except (ValueError, TypeError):
        score = 100.0

    if not 0 <= score <= 100:
        flash("Score must be between 0 and 100.", "danger")
        return redirect(url_for("dashboard"))

    con.execute("""
        UPDATE allocations SET status='scored', submitted_at=?, score=?
        WHERE user_id=? AND job_id IN (
            SELECT id FROM jobs WHERE session_id=? AND mat_no=?
        )
    """, (now(), score, user["id"], row["session_id"], row["mat_no"]))
    con.commit()
    flash("Job submitted successfully! Completed in full.", "success")
    return redirect(url_for("dashboard"))


@app.route("/allocation/<int:allocation_id>/replace-done", methods=["POST"])
@login_required
def replace_done_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] not in ("allocated", "shown", "started"):
        flash("You can request a replacement for an active or started job.", "warning")
        return redirect(url_for("dashboard"))

    try:
        con.execute("BEGIN IMMEDIATE")

        con.execute("""
            UPDATE allocations SET status='finished', finished_at=?
            WHERE id=?
        """, (now(), allocation_id))

        con.execute("""
            UPDATE jobs SET status='finished' WHERE id=?
        """, (row["job_id"],))

        # Check if student (mat_no) has other active courses remaining on this user's workstation
        other_active_courses = con.execute("""
            SELECT COUNT(*) AS n FROM allocations a
            JOIN jobs j ON j.id = a.job_id
            WHERE a.user_id = ? AND j.mat_no = ? AND a.status IN ('allocated', 'shown', 'started')
              AND a.id != ?
        """, (user["id"], row["mat_no"], allocation_id)).fetchone()["n"]

        replacement_units = 0
        if other_active_courses == 0:
            # ONLY trigger replacement if ALL courses for this student are decided on!
            try:
                replacement_units = allocate_jobs_mixed_sessions(con, user["id"], 1, manual=False)
            except ValueError:
                pass

        if other_active_courses > 0:
            flash(f"Course '{row['course_code']}' for student {row['mat_no']} moved to Completed Folder. Student still has active courses remaining on your workstation.", "success")
        elif replacement_units > 0:
            flash(f"All courses for student {row['mat_no']} completed! Replacement student unit assigned from an open session.", "success")
        else:
            flash(f"All courses for student {row['mat_no']} completed. Session tables are currently closed or empty, so no replacement was allocated.", "info")

        con.commit()
    except Exception as e:
        con.rollback()
        flash(f"Error processing replacement: {e}", "danger")

    return redirect(url_for("dashboard"))


@app.route("/allocation/<int:allocation_id>/finish", methods=["POST"])
@login_required
def finish_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] != "started":
        flash("Only a started job can be marked finished.", "warning")
        return redirect(url_for("dashboard"))

    con.execute("""
        UPDATE allocations SET status='finished', finished_at=?
        WHERE id=? AND user_id=? AND status='started'
    """, (now(), allocation_id, user["id"]))
    con.commit()
    flash("Work marked as finished. Please enter your score.", "success")
    return redirect(url_for("dashboard"))


@app.route("/allocation/<int:allocation_id>/score", methods=["POST"])
@login_required
def score_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] != "finished":
        flash("Only finished jobs can be scored.", "warning")
        return redirect(url_for("dashboard"))

    try:
        score = float(request.form["score"])
    except (ValueError, KeyError):
        score = -1

    if not 0 <= score <= 100:
        flash("Score must be between 0 and 100.", "danger")
        return redirect(url_for("dashboard"))

    con.execute("""
        UPDATE allocations SET score=?
        WHERE id=? AND user_id=? AND status='finished'
    """, (score, allocation_id, user["id"]))
    con.commit()
    flash("Score saved successfully.", "success")
    return redirect(url_for("dashboard"))


@app.route("/allocation/<int:allocation_id>/report", methods=["POST"])
@login_required
def report_allocation(allocation_id):
    user = current_user()
    con = get_db()
    row = get_owned_allocation(con, allocation_id, user["id"])

    if row["status"] not in ("allocated", "shown", "started"):
        flash("You can report an active allocation.", "warning")
        return redirect(url_for("dashboard"))

    reason = request.form.get("reason", "").strip()
    explanation = request.form.get("explanation", "").strip()
    target_course = request.form.get("target_course", "all").strip()

    if reason not in REPORT_REASONS or not explanation:
        flash("Please choose a valid report reason and provide an explanation.", "danger")
        return redirect(url_for("dashboard"))

    if target_course != "all":
        target_allocs = con.execute("""
            SELECT a.id AS alloc_id, a.job_id, j.course_code, j.mat_no, j.session_id
            FROM allocations a JOIN jobs j ON j.id = a.job_id
            WHERE a.user_id = ? AND j.session_id = ? AND j.mat_no = ? AND j.course_code = ? AND a.status IN ('allocated', 'shown', 'started')
        """, (user["id"], row["session_id"], row["mat_no"], target_course)).fetchall()
    else:
        target_allocs = con.execute("""
            SELECT a.id AS alloc_id, a.job_id, j.course_code, j.mat_no, j.session_id
            FROM allocations a JOIN jobs j ON j.id = a.job_id
            WHERE a.user_id = ? AND j.session_id = ? AND j.mat_no = ? AND a.status IN ('allocated', 'shown', 'started')
        """, (user["id"], row["session_id"], row["mat_no"])).fetchall()

    if not target_allocs:
        target_allocs = [{"alloc_id": allocation_id, "job_id": row["job_id"], "course_code": row["course_code"], "mat_no": row["mat_no"], "session_id": row["session_id"]}]

    try:
        con.execute("BEGIN IMMEDIATE")
        reported_courses = []

        for ta in target_allocs:
            curr_alloc_id = ta["alloc_id"]
            curr_job_id = ta["job_id"]
            curr_course = ta["course_code"]

            con.execute("""
                INSERT INTO reports(
                    allocation_id,job_id,user_id,reason,explanation,created_at
                ) VALUES(?,?,?,?,?,?)
            """, (
                curr_alloc_id, curr_job_id, user["id"],
                reason, explanation, now()
            ))
            report_id = con.execute("SELECT last_insert_rowid()").fetchone()[0]

            if reason == "System malfunctioning":
                con.execute("UPDATE jobs SET status='available' WHERE id=?", (curr_job_id,))
                con.execute("UPDATE allocations SET status='paused', finished_at=? WHERE id=?", (now(), curr_alloc_id))
                message = (
                    f"SYSTEM MALFUNCTION report #{report_id}: "
                    f"{user['username']} | {ta['mat_no']} | "
                    f"{curr_course} | {explanation}. "
                    "Affected job released for reassignment."
                )
            else:
                con.execute("UPDATE jobs SET status='review' WHERE id=?", (curr_job_id,))
                con.execute("UPDATE allocations SET status='reported', finished_at=? WHERE id=?", (now(), curr_alloc_id))

                other_active_courses = con.execute("""
                    SELECT COUNT(*) AS n FROM allocations a
                    JOIN jobs j ON j.id = a.job_id
                    WHERE a.user_id = ? AND j.mat_no = ? AND a.status IN ('allocated', 'shown', 'started')
                      AND a.id != ?
                """, (user["id"], ta["mat_no"], curr_alloc_id)).fetchone()["n"]

                replacement_id = None
                if other_active_courses == 0:
                    try:
                        allocate_jobs_mixed_sessions(con, user["id"], 1, manual=False)
                    except ValueError:
                        pass

                message = f"Report #{report_id}: {user['username']} reported {ta['mat_no']} / {curr_course} ({reason})."
                con.execute("INSERT INTO notifications(message,created_at) VALUES(?,?)", (message, now()))
                reported_courses.append(curr_course)

        con.commit()
        flash(f"Report submitted for course(s): {', '.join(reported_courses)}. Sent to administrator.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error submitting report: {e}", "danger")

    return redirect(url_for("dashboard"))


# ============================================================
# ADMIN DASHBOARD & CONTROLS
# ============================================================

@app.route("/admin")
@login_required
@admin_required
def admin_dashboard():
    con = get_db()

    users_count = con.execute("SELECT COUNT(*) AS n FROM users WHERE role='user'").fetchone()["n"]
    pending_count = con.execute("SELECT COUNT(*) AS n FROM users WHERE role='user' AND approved=0").fetchone()["n"]
    jobs_count = con.execute("SELECT COUNT(*) AS n FROM jobs").fetchone()["n"]
    open_reports_count = con.execute("SELECT COUNT(*) AS n FROM reports WHERE status='open'").fetchone()["n"]
    notifications = con.execute("SELECT * FROM notifications ORDER BY id DESC LIMIT 20").fetchall()
    sessions = con.execute("SELECT * FROM work_sessions ORDER BY sequence").fetchall()
    approved_users = con.execute("""
        SELECT id, username, email FROM users WHERE role='user' AND approved=1 AND active=1 ORDER BY username
    """).fetchall()

    session_summary = []
    for s in sessions:
        count = con.execute("SELECT COUNT(*) AS n FROM jobs WHERE session_id=?", (s["id"],)).fetchone()["n"]
        session_summary.append({"session": s, "count": count})

    return render_template(
        "admin/dashboard.html",
        user=current_user(),
        users_count=users_count,
        pending_count=pending_count,
        jobs_count=jobs_count,
        open_reports_count=open_reports_count,
        notifications=notifications,
        sessions=sessions,
        session_summary=session_summary,
        approved_users=approved_users
    )


@app.route("/admin/session/<int:sid>/open", methods=["POST"])
@login_required
@admin_required
def open_session(sid):
    admin = current_user()
    con = get_db()
    target = get_session_by_id(con, sid)

    if not target:
        abort(404)

    earlier = con.execute("""
        SELECT COUNT(*) AS n FROM work_sessions
        WHERE sequence < ? AND opened_once=0
    """, (target["sequence"],)).fetchone()["n"]

    if earlier:
        flash("You must open earlier sessions first in sequence.", "warning")
        return redirect(url_for("admin_dashboard"))

    con.execute("""
        UPDATE work_sessions SET is_open=1, opened_once=1,
        is_current=0, opened_at=?
        WHERE id=?
    """, (now(), sid))
    con.execute("UPDATE work_sessions SET is_current=1 WHERE id=?", (sid,))
    con.commit()

    run_persistent_continuity_scan(con)

    audit(admin["id"], "OPEN_SESSION", target["name"])
    notify_admin(f"{target['name']} session opened by {admin['username']}.")
    flash(f"{target['name']} session is now open and set as current target.", "success")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/session/<int:sid>/close", methods=["POST"])
@login_required
@admin_required
def close_session(sid):
    admin = current_user()
    con = get_db()
    target = get_session_by_id(con, sid)

    if not target:
        abort(404)

    con.execute("""
        UPDATE work_sessions
        SET is_open=0, is_current=0, closed_at=?
        WHERE id=?
    """, (now(), sid))

    remaining = con.execute("""
        SELECT id FROM work_sessions
        WHERE is_open=1
        ORDER BY sequence DESC LIMIT 1
    """).fetchone()

    if remaining:
        con.execute("UPDATE work_sessions SET is_current=1 WHERE id=?", (remaining["id"],))

    con.commit()

    audit(admin["id"], "CLOSE_SESSION", target["name"])
    notify_admin(f"{target['name']} session closed by {admin['username']}.")
    flash(f"{target['name']} session closed.", "info")
    return redirect(url_for("admin_dashboard"))


@app.route("/admin/users")
@login_required
@admin_required
def admin_users():
    con = get_db()
    users = con.execute("SELECT * FROM users ORDER BY role DESC, created_at DESC").fetchall()

    users_with_work = []
    for u in users:
        active_allocations = con.execute("""
            SELECT a.*, j.mat_no, j.course_code, s.name AS session_name
            FROM allocations a
            JOIN jobs j ON j.id = a.job_id
            JOIN work_sessions s ON s.id = j.session_id
            WHERE a.user_id = ? AND a.status IN ('allocated', 'shown', 'started')
            ORDER BY a.id DESC
        """, (u["id"],)).fetchall()

        users_with_work.append({
            "user": u,
            "active_allocations": active_allocations
        })

    return render_template("admin/users.html", user=current_user(), users_with_work=users_with_work)


@app.route("/admin/user/<int:uid>/allocations")
@login_required
@admin_required
def admin_user_allocations(uid):
    con = get_db()
    user_target = con.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not user_target:
        abort(404)

    rows = con.execute("""
        SELECT a.*, j.mat_no, j.course_code, j.student_name,
               j.signature_id, j.department, j.source,
               s.name AS session_name
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE a.user_id = ?
        ORDER BY a.id DESC
    """, (uid,)).fetchall()

    return render_template("admin/user_allocations.html", user=current_user(), user_target=user_target, rows=rows)


@app.route("/admin/toggle-global-allocation", methods=["POST"])
@login_required
@admin_required
def admin_toggle_global_allocation():
    con = get_db()
    current_paused = is_global_allocation_paused(con)
    new_paused = not current_paused
    set_global_allocation_paused(con, new_paused)
    status_label = "PAUSED globally" if new_paused else "RESUMED globally"
    audit(current_user()["id"], "TOGGLE_GLOBAL_ALLOCATION", f"Global job allocation set to {status_label}")
    flash(f"Global job allocations have been {status_label} for all users.", "warning" if new_paused else "success")
    return redirect(request.referrer or url_for("admin_dashboard"))


@app.route("/admin/adjust-global-timer", methods=["POST"])
@login_required
@admin_required
def admin_adjust_global_timer():
    con = get_db()
    try:
        exact_mins_val = request.form.get("exact_minutes")
        rel_mins_val = request.form.get("minutes")

        con.execute("BEGIN IMMEDIATE")

        active_allocs = con.execute("""
            SELECT id, done_btn_unlock_at FROM allocations
            WHERE status IN ('allocated', 'shown', 'started')
        """).fetchall()

        if exact_mins_val is not None and exact_mins_val.strip() != "":
            exact_mins = int(exact_mins_val.strip())
            if exact_mins == 0:
                con.execute("""
                    UPDATE allocations SET done_btn_override=1
                    WHERE status IN ('allocated', 'shown', 'started')
                """)
                msg = "Timer hold deactivated totally! 'Already Done' button is now instantly clickable without delay for all users."
            else:
                new_epoch = int(time.time()) + (exact_mins * 60)
                con.execute("""
                    UPDATE allocations SET done_btn_unlock_at=?, done_btn_override=0
                    WHERE status IN ('allocated', 'shown', 'started')
                """, (str(new_epoch),))
                msg = f"Global 'Done' button timer set to exactly {exact_mins} minutes from now."
        elif rel_mins_val is not None:
            rel_mins = int(rel_mins_val)
            for a in active_allocs:
                curr_str = str(a["done_btn_unlock_at"] or "")
                if curr_str.isdigit():
                    curr_epoch = int(curr_str)
                else:
                    curr_epoch = int(time.time())

                new_epoch = curr_epoch + (rel_mins * 60)
                con.execute("UPDATE allocations SET done_btn_unlock_at=?, done_btn_override=0 WHERE id=?", (str(new_epoch), a["id"]))
            direction = f"increased by {rel_mins} mins" if rel_mins > 0 else f"reduced by {abs(rel_mins)} mins"
            msg = f"Timers for all active allocations {direction}."
        else:
            msg = "No timer change specified."

        con.commit()
        audit(current_user()["id"], "ADJUST_GLOBAL_TIMER", msg)
        flash(msg, "success")
    except Exception as e:
        con.rollback()
        flash(f"Error adjusting global timers: {e}", "danger")

    return redirect(request.referrer or url_for("admin_dashboard"))


@app.route("/admin/set-global-done-override", methods=["POST"])
@login_required
@admin_required
def admin_set_global_done_override():
    con = get_db()
    try:
        state = int(request.form.get("override_state", "0"))
        con.execute("BEGIN IMMEDIATE")
        con.execute("""
            UPDATE allocations SET done_btn_override=?
            WHERE status IN ('allocated', 'shown', 'started')
        """, (state,))
        con.commit()
        state_label = "Force Unlocked (Instant Clickable)" if state == 1 else ("Force Locked (Deactivated)" if state == -1 else "Timer Controlled")
        audit(current_user()["id"], "SET_GLOBAL_DONE_OVERRIDE", f"Global 'Done' button set to {state_label}")
        flash(f"Job 'Done' buttons for all active allocations set to: {state_label}.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error setting global button override: {e}", "danger")

    return redirect(request.referrer or url_for("admin_dashboard"))


@app.route("/admin/allocation/<int:allocation_id>/adjust-timer", methods=["POST"])
@login_required
@admin_required
def admin_adjust_allocation_timer(allocation_id):
    con = get_db()
    alloc = con.execute("SELECT * FROM allocations WHERE id=?", (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    try:
        exact_mins_val = request.form.get("exact_minutes")
        rel_mins_val = request.form.get("minutes")

        if exact_mins_val is not None and exact_mins_val.strip() != "":
            exact_mins = int(exact_mins_val.strip())
            if exact_mins == 0:
                con.execute("UPDATE allocations SET done_btn_override=1 WHERE id=?", (allocation_id,))
                msg = f"Timer hold deactivated for allocation #{allocation_id}! Button is now instantly clickable."
            else:
                new_epoch = int(time.time()) + (exact_mins * 60)
                con.execute("UPDATE allocations SET done_btn_unlock_at=?, done_btn_override=0 WHERE id=?", (str(new_epoch), allocation_id))
                msg = f"Timer for allocation #{allocation_id} set to exactly {exact_mins} minutes."
        elif rel_mins_val is not None:
            rel_mins = int(rel_mins_val)
            curr_str = str(alloc["done_btn_unlock_at"] or "")
            if curr_str.isdigit():
                curr_epoch = int(curr_str)
            else:
                curr_epoch = int(time.time())

            new_epoch = curr_epoch + (rel_mins * 60)
            con.execute("UPDATE allocations SET done_btn_unlock_at=?, done_btn_override=0 WHERE id=?", (str(new_epoch), allocation_id))
            direction = f"increased by {rel_mins} mins" if rel_mins > 0 else f"reduced by {abs(rel_mins)} mins"
            msg = f"Timer for allocation #{allocation_id} {direction}."
        else:
            msg = "No timer change specified."

        con.commit()
        audit(current_user()["id"], "ADJUST_ALLOCATION_TIMER", msg)
        flash(msg, "success")
    except Exception as e:
        flash(f"Error adjusting timer: {e}", "danger")

    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/allocation/<int:allocation_id>/set-done-override", methods=["POST"])
@login_required
@admin_required
def admin_set_allocation_done_override(allocation_id):
    con = get_db()
    alloc = con.execute("SELECT * FROM allocations WHERE id=?", (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    try:
        state = int(request.form.get("override_state", "0"))
        con.execute("UPDATE allocations SET done_btn_override=? WHERE id=?", (state, allocation_id))
        con.commit()
        state_label = "Force Unlocked (Active)" if state == 1 else ("Force Locked (Disabled)" if state == -1 else "Timer Controlled")
        audit(current_user()["id"], "SET_ALLOCATION_DONE_OVERRIDE", f"Allocation #{allocation_id} 'Done' button set to {state_label}")
        flash(f"'Done' button for allocation #{allocation_id} set to: {state_label}.", "success")
    except Exception as e:
        flash(f"Error setting button override: {e}", "danger")

    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/user/<int:uid>/approve", methods=["POST"])
@login_required
@admin_required
def approve_user(uid):
    con = get_db()
    con.execute("UPDATE users SET approved=1 WHERE id=? AND role='user'", (uid,))
    con.commit()
    audit(current_user()["id"], "APPROVE_USER", f"User ID: {uid}")
    flash("User account approved.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/approve-all", methods=["POST"])
@login_required
@admin_required
def admin_approve_all_users():
    con = get_db()
    try:
        con.execute("UPDATE users SET approved=1 WHERE role='user' AND approved=0")
        con.commit()
        audit(current_user()["id"], "APPROVE_ALL_USERS", "Approved all pending user sign-ups.")
        flash("All pending user accounts have been successfully approved.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error approving all users: {e}", "danger")

    return redirect(url_for("admin_users"))


@app.route("/admin/user/<int:uid>/toggle", methods=["POST"])
@login_required
@admin_required
def toggle_user(uid):
    con = get_db()
    u = con.execute("SELECT * FROM users WHERE id=? AND role='user'", (uid,)).fetchone()
    if not u:
        abort(404)

    new_active = 0 if u["active"] else 1
    con.execute("UPDATE users SET active=? WHERE id=?", (new_active, uid))
    con.commit()

    action_label = "suspended" if new_active == 0 else "reactivated"
    audit(current_user()["id"], "TOGGLE_USER_ACTIVE", f"User '{u['username']}' (ID: {uid}) account set to {action_label}.")
    flash(f"User '{u['username']}' account {action_label} successfully.", "warning" if new_active == 0 else "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/user/<int:uid>/delete", methods=["POST"])
@login_required
@admin_required
def admin_delete_user(uid):
    con = get_db()
    admin = current_user()
    u = con.execute("SELECT * FROM users WHERE id=? AND role='user'", (uid,)).fetchone()
    if not u:
        abort(404)

    try:
        con.execute("BEGIN IMMEDIATE")

        # Release any active unsubmitted jobs for this user back to available pool
        con.execute("""
            UPDATE jobs SET status='available'
            WHERE id IN (
                SELECT job_id FROM allocations
                WHERE user_id=? AND status IN ('allocated', 'shown', 'started')
            )
        """, (uid,))

        # Delete user reports and allocations
        con.execute("DELETE FROM reports WHERE user_id=?", (uid,))
        con.execute("DELETE FROM allocations WHERE user_id=?", (uid,))

        # Delete user account
        con.execute("DELETE FROM users WHERE id=? AND role='user'", (uid,))
        con.commit()

        audit(admin["id"], "DELETE_USER", f"Admin deleted user '{u['username']}' (ID: {uid}) and released active jobs back to pool.")
        flash(f"User account '{u['username']}' deleted permanently and active jobs released back to unallocated pool.", "danger")
    except Exception as e:
        con.rollback()
        flash(f"Error deleting user account: {e}", "danger")

    return redirect(url_for("admin_users"))


@app.route("/admin/user/<int:uid>/toggle-allocation-block", methods=["POST"])
@login_required
@admin_required
def admin_toggle_allocation_block(uid):
    con = get_db()
    u = con.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not u:
        abort(404)
    new_val = 0 if u["allocations_blocked"] else 1
    con.execute("UPDATE users SET allocations_blocked=? WHERE id=?", (new_val, uid))
    con.commit()
    status_label = "Blocked" if new_val else "Allowed"
    audit(current_user()["id"], "TOGGLE_ALLOCATION_BLOCK", f"User {u['username']} job allocation set to {status_label}")
    flash(f"Job allocations for user '{u['username']}' are now {status_label}.", "info")
    return redirect(request.referrer or url_for("admin_users"))


@app.route("/admin/user/<int:uid>/set-job-limit", methods=["POST"])
@login_required
@admin_required
def admin_set_user_job_limit(uid):
    con = get_db()
    u = con.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not u:
        abort(404)
    try:
        limit = int(request.form.get("max_job_limit", "8"))
        if limit < 1 or limit > 100:
            raise ValueError("Job limit must be between 1 and 100.")
        con.execute("UPDATE users SET max_job_limit=? WHERE id=?", (limit, uid))
        con.commit()
        audit(current_user()["id"], "SET_USER_JOB_LIMIT", f"User {u['username']} max job limit set to {limit}")
        flash(f"Max active job limit for user '{u['username']}' set to {limit}.", "success")
    except Exception as e:
        flash(f"Error setting job limit: {e}", "danger")
    return redirect(request.referrer or url_for("admin_users"))


@app.route("/admin/allocation/<int:allocation_id>/mark-done", methods=["POST"])
@login_required
@admin_required
def admin_mark_allocation_done(allocation_id):
    con = get_db()
    alloc = con.execute("""
        SELECT a.*, j.id AS job_id, u.username
        FROM allocations a JOIN jobs j ON j.id = a.job_id JOIN users u ON u.id = a.user_id
        WHERE a.id=?
    """, (allocation_id,)).fetchone()
    if not alloc:
        abort(404)
    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("""
            UPDATE allocations SET status='finished', finished_at=?, score=100
            WHERE id=?
        """, (now(), allocation_id))
        con.execute("UPDATE jobs SET status='finished' WHERE id=?", (alloc["job_id"],))
        con.commit()
        audit(current_user()["id"], "MARK_JOB_DONE", f"Admin marked allocation #{allocation_id} for user {alloc['username']} as done.")
        flash(f"Job allocation #{allocation_id} for user '{alloc['username']}' marked as done.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error marking job as done: {e}", "danger")
    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/upload", methods=["GET", "POST"])
@login_required
@admin_required
def upload_records():
    con = get_db()
    sessions = con.execute("SELECT * FROM work_sessions ORDER BY sequence").fetchall()
    session_map = {s["name"]: s["id"] for s in sessions}
    has_gemini_key = bool(os.environ.get("GEMINI_API_KEY"))

    if request.method == "POST":
        file = request.files.get("file")
        pasted_text = request.form.get("pasted_text", "").strip()
        already_done_text = request.form.get("already_done_text", "").strip()
        auto_allocate = request.form.get("auto_allocate") == "1"
        selected_session_val = request.form.get("session_id", "auto")

        try:
            if pasted_text:
                records, corrections = parse_records_from_rows(pasted_text.splitlines(), raw_text=pasted_text)
            elif file and file.filename:
                records, corrections = extract_upload(file)
            else:
                raise ValueError("Please paste job records into the chat box or select a file to upload.")

            if not records:
                raise ValueError(
                    "No valid matriculation/course pairs were found. "
                    "Ensure records contain matriculation numbers (e.g. nou123456789) and course codes (e.g. GST101)."
                )

            done_set = set()
            if already_done_text:
                try:
                    done_records, _ = parse_records_from_rows(already_done_text.splitlines(), raw_text=already_done_text)
                    for dr in done_records:
                        done_set.add((dr["mat_no"], dr["course_code"]))
                except Exception:
                    pass

                for line in already_done_text.splitlines():
                    line_lower = line.strip().lower()
                    if not line_lower:
                        continue
                    mats = re.findall(r'nou\d{9}', line_lower)
                    courses = re.findall(r'[a-z]{3}\d{3}', line_lower)
                    if mats and courses:
                        for m in mats:
                            for c in courses:
                                done_set.add((m, c.upper()))

            added = 0
            duplicates = 0
            bucket_counts = {"8:00 AM": 0, "11:00 AM": 0, "2:00 PM": 0}

            forced_sid = None
            if selected_session_val != "auto" and str(selected_session_val).isdigit():
                forced_sid = int(selected_session_val)

            valid_sids = [s["id"] for s in sessions]
            default_sid = sessions[0]["id"] if sessions else 1

            con.execute("BEGIN IMMEDIATE")
            for r in records:
                bucket = r["session_bucket"]
                bucket_counts[bucket] = bucket_counts.get(bucket, 0) + 1

                if forced_sid is not None and forced_sid in valid_sids:
                    target_sid = forced_sid
                else:
                    target_sid = session_map.get(bucket)
                    if not target_sid or target_sid not in valid_sids:
                        target_sid = default_sid

                is_done = (r["mat_no"], r["course_code"]) in done_set or r.get("status") in ("finished", "scored")
                allocated_username = r.get("allocated_user", "").strip()
                station_ip = r.get("station_ip", "").strip()

                ten_mins_ago = (datetime.now() - timedelta(minutes=10)).strftime("%Y-%m-%d %H:%M:%S")

                active_alloc = con.execute("""
                    SELECT a.*, j.session_id FROM allocations a JOIN jobs j ON j.id = a.job_id
                    WHERE j.mat_no=? AND a.status IN ('allocated', 'shown', 'started')
                    ORDER BY a.id DESC LIMIT 1
                """, (r["mat_no"],)).fetchone()

                recent_done_alloc = con.execute("""
                    SELECT a.*, j.session_id FROM allocations a JOIN jobs j ON j.id = a.job_id
                    WHERE j.mat_no=? AND a.status = 'finished' AND a.finished_at >= ?
                    ORDER BY a.id DESC LIMIT 1
                """, (r["mat_no"], ten_mins_ago)).fetchone()

                target_user = None
                if allocated_username and allocated_username.lower() not in ("unassigned", "n/a", "none", ""):
                    target_user = con.execute("""
                        SELECT * FROM users
                        WHERE (LOWER(username)=? OR LOWER(email)=?) AND role='user' AND approved=1 AND active=1
                        ORDER BY id DESC LIMIT 1
                    """, (allocated_username.lower(), allocated_username.lower())).fetchone()
                elif active_alloc:
                    target_user = con.execute("SELECT * FROM users WHERE id=?", (active_alloc["user_id"],)).fetchone()
                    if not station_ip:
                        station_ip = active_alloc["ip_address"]
                elif recent_done_alloc:
                    target_user = con.execute("SELECT * FROM users WHERE id=?", (recent_done_alloc["user_id"],)).fetchone()
                    if not station_ip:
                        station_ip = recent_done_alloc["ip_address"]

                if recent_done_alloc and target_user:
                    con.execute("""
                        UPDATE allocations SET status='started'
                        WHERE user_id=? AND status='finished' AND job_id IN (
                            SELECT id FROM jobs WHERE mat_no=?
                        )
                    """, (target_user["id"], r["mat_no"]))
                    con.execute("""
                        UPDATE jobs SET status='assigned' WHERE mat_no=? AND status='finished'
                    """, (r["mat_no"],))

                if is_done:
                    job_status = 'finished'
                elif target_user:
                    job_status = 'assigned'
                else:
                    job_status = 'available'

                existing_job = con.execute("""
                    SELECT id FROM jobs WHERE session_id=? AND mat_no=? AND course_code=?
                """, (target_sid, r["mat_no"], r["course_code"])).fetchone()

                if existing_job:
                    duplicates += 1
                    job_id = existing_job["id"]
                    if is_done:
                        con.execute("UPDATE jobs SET status='finished' WHERE id=?", (job_id,))
                        existing_alloc = con.execute("SELECT 1 FROM allocations WHERE job_id=?", (job_id,)).fetchone()
                        if not existing_alloc:
                            admin_uid = current_user()["id"]
                            con.execute("""
                                INSERT INTO allocations(job_id, user_id, status, created_at, finished_at, score, manual, admin_id)
                                VALUES(?, ?, 'finished', ?, ?, 100, 1, ?)
                            """, (job_id, admin_uid, now(), now(), admin_uid))
                    elif target_user:
                        con.execute("UPDATE jobs SET status='assigned' WHERE id=?", (job_id,))
                        existing_alloc = con.execute("SELECT 1 FROM allocations WHERE job_id=? AND status != 'reported'", (job_id,)).fetchone()
                        if not existing_alloc:
                            now_epoch = int(time.time())
                            now_str = now()
                            ip_val = station_ip if station_ip and station_ip.lower() != 'n/a' else ''
                            alloc_status = 'started' if ip_val else 'allocated'
                            con.execute("""
                                INSERT INTO allocations(job_id, user_id, status, ip_address, created_at, shown_at, started_at, timer_started_at, manual, admin_id)
                                VALUES(?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                            """, (job_id, target_user["id"], alloc_status, ip_val, now_str, now_str if ip_val else None, now_str if ip_val else None, str(now_epoch) if ip_val else None, current_user()["id"]))
                else:
                    con.execute("""
                        INSERT INTO jobs(
                            session_id,mat_no,course_code,student_name,
                            signature_id,department,source,status,created_at
                        ) VALUES(?,?,?,?,?,?,?,?,?)
                    """, (
                        target_sid, r["mat_no"], r["course_code"],
                        r["student_name"], r["signature_id"],
                        r["department"], r["source"], job_status, now()
                    ))
                    added += 1
                    job_id = con.execute("SELECT last_insert_rowid()").fetchone()[0]

                    if is_done:
                        admin_uid = current_user()["id"]
                        con.execute("""
                            INSERT INTO allocations(job_id, user_id, status, created_at, finished_at, score, manual, admin_id)
                            VALUES(?, ?, 'finished', ?, ?, 100, 1, ?)
                        """, (job_id, admin_uid, now(), now(), admin_uid))
                    elif target_user:
                        now_epoch = int(time.time())
                        now_str = now()
                        ip_val = station_ip if station_ip and station_ip.lower() != 'n/a' else ''
                        alloc_status = 'started' if ip_val else 'allocated'
                        con.execute("""
                            INSERT INTO allocations(job_id, user_id, status, ip_address, created_at, shown_at, started_at, timer_started_at, manual, admin_id)
                            VALUES(?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                        """, (job_id, target_user["id"], alloc_status, ip_val, now_str, now_str if ip_val else None, now_str if ip_val else None, str(now_epoch) if ip_val else None, current_user()["id"]))

            con.commit()

            if auto_allocate and added > 0:
                try:
                    approved_users = con.execute("""
                        SELECT id FROM users WHERE role='user' AND approved=1 AND active=1
                    """).fetchall()
                    for u in approved_users:
                        active_cnt = con.execute("""
                            SELECT COUNT(*) AS n FROM allocations
                            WHERE user_id=? AND status IN ('allocated', 'shown', 'started')
                        """, (u["id"],)).fetchone()["n"]
                        if active_cnt == 0:
                            try:
                                allocate_jobs_mixed_sessions(con, u["id"], 1, manual=False)
                            except Exception:
                                pass
                except Exception:
                    pass

            audit(current_user()["id"], "UPLOAD_RECORDS",
                  f"Added {added}, duplicates {duplicates}, corrections {corrections}")
            notify_admin(f"Record upload: {added} added, {duplicates} duplicates skipped.")

            engine_label = "Gemini AI" if has_gemini_key else "Smart AI Engine"
            breakdown_msg = (
                f"✨ {engine_label} organized {added} records into 8:00 AM ({bucket_counts.get('8:00 AM', 0)}), "
                f"11:00 AM ({bucket_counts.get('11:00 AM', 0)}), and 2:00 PM ({bucket_counts.get('2:00 PM', 0)}). "
            )
            if auto_allocate and added > 0:
                breakdown_msg += "Jobs were also automatically allocated to available users! "
            if corrections > 0:
                breakdown_msg += f"Healed & fixed {corrections} OCR typos/formatting errors! "
            if duplicates > 0:
                breakdown_msg += f"Skipped {duplicates} duplicate entries."

            flash(breakdown_msg, "success")
        except Exception as error:
            flash(str(error), "danger")

        return redirect(url_for("upload_records"))

    session_data = []
    for s in sessions:
        rows = con.execute("""
            SELECT j.*, a.id AS allocation_id, a.status AS allocation_status,
                   a.score, a.manual, a.created_at AS allocated_at,
                   a.started_at, a.finished_at,
                   u.username AS assigned_user,
                   (SELECT COUNT(DISTINCT j2.course_code)
                    FROM allocations a2 JOIN jobs j2 ON j2.id = a2.job_id
                    WHERE j2.session_id = j.session_id AND j2.mat_no = j.mat_no
                      AND a2.user_id = a.user_id AND a2.status != 'reported') AS multi_count
            FROM jobs j
            LEFT JOIN allocations a ON a.id = (
                SELECT MAX(id) FROM allocations WHERE job_id = j.id AND status != 'reported'
            )
            LEFT JOIN users u ON u.id = a.user_id
            WHERE j.session_id = ?
            ORDER BY j.id DESC
        """, (s["id"],)).fetchall()
        session_data.append({"session": s, "rows": rows})

    return render_template("admin/upload.html", user=current_user(), sessions=sessions, has_gemini_key=has_gemini_key, session_data=session_data)


@app.route("/admin/upload-assigned", methods=["GET", "POST"])
@login_required
@admin_required
def upload_assigned_jobs():
    con = get_db()
    sessions = con.execute("SELECT * FROM work_sessions ORDER BY sequence").fetchall()
    session_map = {s["name"]: s["id"] for s in sessions}
    approved_users = con.execute("SELECT id, username, email FROM users WHERE role='user' AND approved=1 AND active=1 ORDER BY username").fetchall()

    if request.method == "POST":
        file = request.files.get("file")
        pasted_text = request.form.get("pasted_text", "").strip()
        selected_session_val = request.form.get("session_id", "auto")

        try:
            if pasted_text:
                records, corrections = parse_records_from_rows(pasted_text.splitlines(), raw_text=pasted_text)
            elif file and file.filename:
                records, corrections = extract_upload(file)
            else:
                raise ValueError("Please paste assigned job records into the text area or select a CSV/Excel file to upload.")

            if not records:
                raise ValueError("No valid records were found. Ensure records contain matriculation numbers (nou...) and course codes.")

            added = 0
            linked_users_count = 0
            unmatched_records = []
            forced_sid = int(selected_session_val) if selected_session_val != "auto" and str(selected_session_val).isdigit() else None

            valid_sids = [s["id"] for s in sessions]
            default_sid = sessions[0]["id"] if sessions else 1

            con.execute("BEGIN IMMEDIATE")
            for r in records:
                bucket = r["session_bucket"]
                if forced_sid is not None and forced_sid in valid_sids:
                    target_sid = forced_sid
                else:
                    target_sid = session_map.get(bucket)
                    if not target_sid or target_sid not in valid_sids:
                        target_sid = default_sid

                allocated_username = r.get("allocated_user", "").strip()
                station_ip = r.get("station_ip", "").strip()
                is_done = r.get("status") in ("finished", "scored")

                ten_mins_ago = (datetime.now() - timedelta(minutes=10)).strftime("%Y-%m-%d %H:%M:%S")

                active_alloc = con.execute("""
                    SELECT a.*, j.session_id FROM allocations a JOIN jobs j ON j.id = a.job_id
                    WHERE j.mat_no=? AND a.status IN ('allocated', 'shown', 'started')
                    ORDER BY a.id DESC LIMIT 1
                """, (r["mat_no"],)).fetchone()

                recent_done_alloc = con.execute("""
                    SELECT a.*, j.session_id FROM allocations a JOIN jobs j ON j.id = a.job_id
                    WHERE j.mat_no=? AND a.status = 'finished' AND a.finished_at >= ?
                    ORDER BY a.id DESC LIMIT 1
                """, (r["mat_no"], ten_mins_ago)).fetchone()

                target_user = None
                if allocated_username and allocated_username.lower() not in ("unassigned", "n/a", "none", ""):
                    target_user = con.execute("""
                        SELECT * FROM users
                        WHERE (LOWER(username)=? OR LOWER(email)=?) AND role='user' AND approved=1 AND active=1
                        ORDER BY id DESC LIMIT 1
                    """, (allocated_username.lower(), allocated_username.lower())).fetchone()
                elif active_alloc:
                    target_user = con.execute("SELECT * FROM users WHERE id=?", (active_alloc["user_id"],)).fetchone()
                    if not station_ip:
                        station_ip = active_alloc["ip_address"]
                elif recent_done_alloc:
                    target_user = con.execute("SELECT * FROM users WHERE id=?", (recent_done_alloc["user_id"],)).fetchone()
                    if not station_ip:
                        station_ip = recent_done_alloc["ip_address"]

                if recent_done_alloc and target_user:
                    con.execute("""
                        UPDATE allocations SET status='started'
                        WHERE user_id=? AND status='finished' AND job_id IN (
                            SELECT id FROM jobs WHERE mat_no=?
                        )
                    """, (target_user["id"], r["mat_no"]))
                    con.execute("""
                        UPDATE jobs SET status='assigned' WHERE mat_no=? AND status='finished'
                    """, (r["mat_no"],))

                job_status = 'finished' if is_done else ('assigned' if target_user else 'available')

                existing_job = con.execute("""
                    SELECT id FROM jobs WHERE session_id=? AND mat_no=? AND course_code=?
                """, (target_sid, r["mat_no"], r["course_code"])).fetchone()

                if existing_job:
                    job_id = existing_job["id"]
                    if is_done:
                        con.execute("UPDATE jobs SET status='finished' WHERE id=?", (job_id,))
                        existing_alloc = con.execute("SELECT 1 FROM allocations WHERE job_id=?", (job_id,)).fetchone()
                        if not existing_alloc:
                            admin_uid = current_user()["id"]
                            con.execute("""
                                INSERT INTO allocations(job_id, user_id, status, created_at, finished_at, score, manual, admin_id)
                                VALUES(?, ?, 'finished', ?, ?, 100, 1, ?)
                            """, (job_id, admin_uid, now(), now(), admin_uid))
                    elif target_user:
                        con.execute("UPDATE jobs SET status='assigned' WHERE id=?", (job_id,))
                        existing_alloc = con.execute("SELECT 1 FROM allocations WHERE job_id=? AND status != 'reported'", (job_id,)).fetchone()
                        if not existing_alloc:
                            linked_users_count += 1
                            now_epoch = int(time.time())
                            now_str = now()
                            ip_val = station_ip if station_ip and station_ip.lower() != 'n/a' else ''
                            alloc_status = 'started' if ip_val else 'allocated'
                            con.execute("""
                                INSERT INTO allocations(job_id, user_id, status, ip_address, created_at, shown_at, started_at, timer_started_at, manual, admin_id)
                                VALUES(?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                            """, (job_id, target_user["id"], alloc_status, ip_val, now_str, now_str if ip_val else None, now_str if ip_val else None, str(now_epoch) if ip_val else None, current_user()["id"]))
                else:
                    con.execute("""
                        INSERT INTO jobs(
                            session_id,mat_no,course_code,student_name,
                            signature_id,department,source,status,created_at
                        ) VALUES(?,?,?,?,?,?,?,?,?)
                    """, (
                        target_sid, r["mat_no"], r["course_code"],
                        r["student_name"], r["signature_id"],
                        r["department"], r["source"], job_status, now()
                    ))
                    added += 1
                    job_id = con.execute("SELECT last_insert_rowid()").fetchone()[0]

                    if is_done:
                        admin_uid = current_user()["id"]
                        con.execute("""
                            INSERT INTO allocations(job_id, user_id, status, created_at, finished_at, score, manual, admin_id)
                            VALUES(?, ?, 'finished', ?, ?, 100, 1, ?)
                        """, (job_id, admin_uid, now(), now(), admin_uid))
                    elif target_user:
                        linked_users_count += 1
                        now_epoch = int(time.time())
                        now_str = now()
                        ip_val = station_ip if station_ip and station_ip.lower() != 'n/a' else ''
                        alloc_status = 'started' if ip_val else 'allocated'
                        con.execute("""
                            INSERT INTO allocations(job_id, user_id, status, ip_address, created_at, shown_at, started_at, timer_started_at, manual, admin_id)
                            VALUES(?, ?, ?, ?, ?, ?, ?, ?, 1, ?)
                        """, (job_id, target_user["id"], alloc_status, ip_val, now_str, now_str if ip_val else None, now_str if ip_val else None, str(now_epoch) if ip_val else None, current_user()["id"]))
                    else:
                        unmatched_records.append(r)

            con.commit()

            audit(current_user()["id"], "UPLOAD_ASSIGNED_JOBS", f"Uploaded {added} assigned jobs, linked {linked_users_count} directly to user accounts.")
            msg = f"Successfully processed {added} assigned job records! Re-linked {linked_users_count} jobs directly to active user accounts."
            if len(unmatched_records) > 0:
                msg += f" Note: {len(unmatched_records)} records could not be automatically matched to an active username. You can assign them manually on Session Tables."
            flash(msg, "success")
            return redirect(url_for("admin_session_tables"))

        except Exception as error:
            con.rollback()
            flash(str(error), "danger")
            return redirect(url_for("upload_assigned_jobs"))

    return render_template("admin/upload_assigned.html", user=current_user(), sessions=sessions, approved_users=approved_users)


@app.route("/admin/jobs")
@login_required
@admin_required
def admin_jobs():
    con = get_db()
    rows = con.execute("""
        SELECT j.*, s.name AS session_name,
               a.id AS allocation_id, a.status AS allocation_status,
               a.score, a.manual, a.created_at AS allocated_at,
               a.started_at, a.finished_at,
               u.username AS assigned_user,
               (SELECT COUNT(DISTINCT j2.course_code)
                FROM allocations a2 JOIN jobs j2 ON j2.id = a2.job_id
                WHERE j2.session_id = j.session_id AND j2.mat_no = j.mat_no
                  AND a2.user_id = a.user_id AND a2.status != 'reported') AS multi_count
        FROM jobs j
        JOIN work_sessions s ON s.id = j.session_id
        LEFT JOIN allocations a ON a.id = (
            SELECT MAX(id) FROM allocations WHERE job_id = j.id AND status != 'reported'
        )
        LEFT JOIN users u ON u.id = a.user_id
        ORDER BY j.id DESC
    """).fetchall()
    return render_template("admin/jobs.html", user=current_user(), rows=rows)


@app.route("/admin/session-tables")
@login_required
@admin_required
def admin_session_tables():
    con = get_db()
    sessions = con.execute("SELECT * FROM work_sessions ORDER BY sequence").fetchall()
    approved_users = con.execute("""
        SELECT id, username FROM users WHERE role='user' AND approved=1 AND active=1 ORDER BY username
    """).fetchall()

    session_data = []
    for s in sessions:
        rows = con.execute("""
            SELECT j.*, a.id AS allocation_id, a.status AS allocation_status,
                   a.score, a.manual, a.created_at AS allocated_at,
                   a.started_at, a.finished_at, a.ip_address AS allocation_ip,
                   u.username AS assigned_user
            FROM jobs j
            LEFT JOIN allocations a ON a.id = (
                SELECT MAX(id) FROM allocations WHERE job_id = j.id
            )
            LEFT JOIN users u ON u.id = a.user_id
            WHERE j.session_id = ?
            ORDER BY j.id DESC
        """, (s["id"],)).fetchall()

        total_jobs = len(rows)
        finished_jobs = sum(1 for r in rows if r["status"] == 'finished' or r["allocation_status"] in ['finished', 'scored'] or r["score"] is not None)
        assigned_jobs = sum(1 for r in rows if r["allocation_status"] in ['allocated', 'shown', 'started'])
        available_jobs = sum(1 for r in rows if r["status"] == 'available' and r["allocation_status"] not in ['finished', 'scored', 'allocated', 'shown', 'started'])

        session_data.append({
            "session": s,
            "rows": rows,
            "total_jobs": total_jobs,
            "finished_jobs": finished_jobs,
            "assigned_jobs": assigned_jobs,
            "available_jobs": available_jobs
        })

    return render_template("admin/session_tables.html", user=current_user(), session_data=session_data, approved_users=approved_users)


@app.route("/admin/api/user/<int:uid>/active-jobs")
@login_required
@admin_required
def api_user_active_jobs(uid):
    con = get_db()
    allocs = con.execute("""
        SELECT a.id AS allocation_id, a.job_id, j.mat_no, j.course_code,
               s.name AS session_name, j.student_name, a.ip_address, a.status
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE a.user_id = ? AND a.status IN ('allocated', 'shown', 'started')
        ORDER BY a.id DESC
    """, (uid,)).fetchall()

    return jsonify([
        {
            "allocation_id": row["allocation_id"],
            "job_id": row["job_id"],
            "mat_no": row["mat_no"],
            "course_code": row["course_code"],
            "session_name": row["session_name"],
            "student_name": row["student_name"] or "",
            "ip_address": row["ip_address"] or "N/A",
            "status": row["status"]
        } for row in allocs
    ])


@app.route("/admin/bulk-mark-done", methods=["POST"])
@login_required
@admin_required
def admin_bulk_mark_done():
    con = get_db()
    try:
        allocation_ids = request.form.getlist("allocation_ids")
        if not allocation_ids:
            flash("Please select at least one job to mark as done.", "warning")
            return redirect(request.referrer or url_for("admin_dashboard"))

        default_score_val = request.form.get("bulk_score", "100").strip()
        try:
            default_score = float(default_score_val)
        except ValueError:
            default_score = 100.0

        con.execute("BEGIN IMMEDIATE")
        placeholders = ",".join(["?"] * len(allocation_ids))

        alloc_rows = con.execute(f"""
            SELECT a.id, a.job_id, u.username
            FROM allocations a
            JOIN users u ON u.id = a.user_id
            WHERE a.id IN ({placeholders})
        """, allocation_ids).fetchall()

        if alloc_rows:
            job_ids = [r["job_id"] for r in alloc_rows]
            username = alloc_rows[0]["username"]
            job_placeholders = ",".join(["?"] * len(job_ids))

            for r in alloc_rows:
                alloc_id = str(r["id"])
                ind_score_str = request.form.get(f"score_{alloc_id}", "").strip()
                try:
                    ind_score = float(ind_score_str) if ind_score_str != "" else default_score
                except ValueError:
                    ind_score = default_score

                con.execute("""
                    UPDATE allocations
                    SET status='finished', finished_at=?, score=?
                    WHERE id=?
                """, (now(), ind_score, alloc_id))

            con.execute(f"""
                UPDATE jobs
                SET status='finished'
                WHERE id IN ({job_placeholders})
            """, job_ids)

            con.commit()
            audit(current_user()["id"], "BULK_MARK_DONE", f"Admin bulk marked {len(allocation_ids)} job(s) for user '{username}' as DONE with scores.")
            flash(f"Successfully marked {len(allocation_ids)} job(s) for user '{username}' as DONE with scores!", "success")
        else:
            con.rollback()
            flash("No valid active allocations were selected.", "warning")

    except Exception as e:
        con.rollback()
        flash(f"Error marking jobs as done: {e}", "danger")

    return redirect(request.referrer or url_for("admin_dashboard"))


@app.route("/admin/allocation/<int:allocation_id>/release", methods=["POST"])
@login_required
@admin_required
def admin_release_allocation(allocation_id):
    con = get_db()
    alloc = con.execute("""
        SELECT a.*, j.id AS job_id, j.mat_no, j.course_code
        FROM allocations a JOIN jobs j ON j.id = a.job_id
        WHERE a.id=?
    """, (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    job_id = alloc["job_id"]

    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("UPDATE allocations SET status='reported' WHERE job_id=? AND status IN ('allocated', 'shown', 'started')", (job_id,))
        con.execute("UPDATE jobs SET status='available' WHERE id=?", (job_id,))
        con.commit()
        audit(current_user()["id"], "RELEASE_JOB", f"Released job #{job_id} ({alloc['mat_no']} / {alloc['course_code']}) back to unallocated pool.")
        flash("Job released back to unallocated pool awaiting allocation.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error releasing job: {e}", "danger")

    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/allocation/<int:allocation_id>/reallocate", methods=["POST"])
@login_required
@admin_required
def admin_reallocate_allocation(allocation_id):
    con = get_db()
    alloc = con.execute("""
        SELECT a.*, j.id AS job_id, j.session_id, j.mat_no, j.course_code
        FROM allocations a JOIN jobs j ON j.id = a.job_id
        WHERE a.id=?
    """, (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    new_user_id = request.form.get("new_user_id")
    if not new_user_id:
        flash("Please select a user to reallocate this job to.", "warning")
        return redirect(request.referrer or url_for("admin_session_tables"))

    try:
        new_user_id = int(new_user_id)
        con.execute("BEGIN IMMEDIATE")
        con.execute("UPDATE allocations SET status='reported' WHERE job_id=? AND status IN ('allocated', 'shown', 'started')", (alloc["job_id"],))
        con.execute("UPDATE jobs SET status='available' WHERE id=?", (alloc["job_id"],))
        create_allocation(con, alloc["job_id"], new_user_id, manual=True, admin_id=current_user()["id"])
        con.commit()
        audit(current_user()["id"], "REALLOCATE_JOB", f"Reallocated job #{alloc['job_id']} ({alloc['mat_no']} / {alloc['course_code']}) to user ID {new_user_id}")
        flash("Job successfully reallocated to the selected user.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error reallocating job: {e}", "danger")

    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/job/<int:job_id>/assign-user", methods=["POST"])
@login_required
@admin_required
def admin_assign_job_to_user(job_id):
    con = get_db()
    job = con.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
    if not job:
        abort(404)

    target_user_id = request.form.get("user_id")
    if not target_user_id:
        flash("Please select a user to assign this job to.", "warning")
        return redirect(request.referrer or url_for("admin_session_tables"))

    try:
        target_user_id = int(target_user_id)
        user_target = con.execute("SELECT * FROM users WHERE id=? AND role='user' AND approved=1 AND active=1", (target_user_id,)).fetchone()
        if not user_target:
            raise ValueError("Target user not found or not approved.")

        con.execute("BEGIN IMMEDIATE")

        existing_alloc = con.execute("SELECT id FROM allocations WHERE job_id=? AND status != 'reported'", (job_id,)).fetchone()
        if existing_alloc:
            con.execute("UPDATE allocations SET status='reported' WHERE id=?", (existing_alloc["id"],))

        now_epoch = int(time.time())
        now_str = now()

        con.execute("""
            INSERT INTO allocations(job_id, user_id, status, created_at, shown_at, started_at, timer_started_at, manual, admin_id)
            VALUES(?, ?, 'started', ?, ?, ?, ?, 1, ?)
        """, (job_id, target_user_id, now_str, now_str, now_str, str(now_epoch), current_user()["id"]))

        con.execute("UPDATE jobs SET status='assigned' WHERE id=?", (job_id,))
        con.commit()

        audit(current_user()["id"], "ASSIGN_JOB_TO_USER", f"Admin assigned job #{job_id} ({job['mat_no']} / {job['course_code']}) to user {user_target['username']}")
        flash(f"Job #{job_id} ({job['mat_no']} / {job['course_code']}) successfully assigned to user '{user_target['username']}'!", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error assigning job to user: {e}", "danger")

    return redirect(request.referrer or url_for("admin_session_tables"))


@app.route("/admin/job/<int:job_id>/delete", methods=["POST"])
@login_required
@admin_required
def admin_delete_job(job_id):
    con = get_db()
    job = con.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
    if not job:
        abort(404)

    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("DELETE FROM reports WHERE job_id=?", (job_id,))
        con.execute("DELETE FROM allocations WHERE job_id=?", (job_id,))
        con.execute("DELETE FROM jobs WHERE id=?", (job_id,))
        con.commit()
        audit(current_user()["id"], "DELETE_JOB", f"Deleted job ID {job_id} ({job['mat_no']} / {job['course_code']})")
        flash("Job record and its allocations deleted entirely.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error deleting job: {e}", "danger")

    return redirect(request.referrer or url_for("upload_records"))


@app.route("/admin/job/<int:job_id>/edit", methods=["POST"])
@login_required
@admin_required
def admin_edit_job(job_id):
    con = get_db()
    job = con.execute("SELECT * FROM jobs WHERE id=?", (job_id,)).fetchone()
    if not job:
        abort(404)

    mat_no = request.form.get("mat_no", "").strip().lower()
    course_code = request.form.get("course_code", "").strip().upper()
    student_name = request.form.get("student_name", "").strip()
    department = request.form.get("department", "").strip()

    if not re.fullmatch(r"nou\d{9}", mat_no):
        flash("Matriculation number must be nou followed by 9 digits.", "danger")
        return redirect(request.referrer or url_for("upload_records"))
    if not re.fullmatch(r"[A-Z]{3}\d{3}", course_code):
        flash("Course code must be 3 letters followed by 3 digits.", "danger")
        return redirect(request.referrer or url_for("upload_records"))

    try:
        con.execute("""
            UPDATE jobs
            SET mat_no=?, course_code=?, student_name=?, department=?
            WHERE id=?
        """, (mat_no, course_code, student_name, department, job_id))
        con.commit()
        audit(current_user()["id"], "EDIT_JOB", f"Edited job ID {job_id} ({mat_no} / {course_code})")
        flash("Job record updated successfully.", "success")
    except sqlite3.IntegrityError:
        flash("A job with this matriculation number and course code already exists in this session.", "danger")
    except Exception as e:
        flash(f"Error updating job: {e}", "danger")

    return redirect(request.referrer or url_for("upload_records"))


@app.route("/admin/session/<int:sid>/clear", methods=["POST"])
@login_required
@admin_required
def admin_clear_session(sid):
    con = get_db()
    target = get_session_by_id(con, sid)
    if not target:
        abort(404)

    try:
        con.execute("BEGIN IMMEDIATE")
        job_ids = [row["id"] for row in con.execute("SELECT id FROM jobs WHERE session_id=?", (sid,)).fetchall()]
        if job_ids:
            placeholders = ",".join(["?"] * len(job_ids))
            con.execute(f"DELETE FROM reports WHERE job_id IN ({placeholders})", job_ids)
            con.execute(f"DELETE FROM allocations WHERE job_id IN ({placeholders})", job_ids)
            con.execute("DELETE FROM jobs WHERE session_id=?", (sid,))

        remaining_jobs = con.execute("SELECT COUNT(*) AS n FROM jobs").fetchone()["n"]
        if remaining_jobs == 0:
            try:
                con.execute("DELETE FROM sqlite_sequence WHERE name IN ('jobs', 'allocations', 'reports')")
            except Exception:
                pass

        con.commit()
        audit(current_user()["id"], "CLEAR_SESSION", f"Cleared all jobs in session {target['name']}")
        flash(f"All records in {target['name']} section cleared successfully. You can now re-upload.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error clearing session section: {e}", "danger")

    return redirect(request.referrer or url_for("upload_records"))


@app.route("/admin/clear-all-records", methods=["POST"])
@login_required
@admin_required
def admin_clear_all_records():
    con = get_db()
    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("DELETE FROM reports")
        con.execute("DELETE FROM allocations")
        con.execute("DELETE FROM jobs")
        try:
            con.execute("DELETE FROM sqlite_sequence WHERE name IN ('jobs', 'allocations', 'reports')")
        except Exception:
            pass
        con.commit()
        audit(current_user()["id"], "CLEAR_ALL_RECORDS", "Deleted all uploaded records and allocations across all sessions. Autoincrement sequence reset to #1.")
        flash("All uploaded records, allocations, and ID counters have been completely reset to #1.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error deleting all records: {e}", "danger")

    return redirect(request.referrer or url_for("upload_records"))


@app.route("/admin/end-all-allocations", methods=["POST"])
@login_required
@admin_required
def admin_end_all_allocations():
    con = get_db()
    try:
        con.execute("BEGIN IMMEDIATE")

        active_allocs = con.execute("""
            SELECT a.id, a.job_id FROM allocations a
            WHERE a.status IN ('allocated', 'shown', 'started')
        """).fetchall()

        for a in active_allocs:
            con.execute("""
                UPDATE allocations SET status='finished', finished_at=?, submitted_at=?, score=100
                WHERE id=?
            """, (now(), now(), a["id"]))
            con.execute("UPDATE jobs SET status='finished' WHERE id=?", (a["job_id"],))

        con.commit()
        audit(current_user()["id"], "END_ALL_ALLOCATIONS", f"Force ended {len(active_allocs)} active user allocations.")
        flash(f"Successfully ended and closed {len(active_allocs)} active user allocation(s). Users are now cleared.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error ending all allocations: {e}", "danger")

    return redirect(request.referrer or url_for("admin_dashboard"))


@app.route("/admin/session/<int:sid>/add-job", methods=["POST"])
@login_required
@admin_required
def admin_add_job(sid):
    con = get_db()
    target = get_session_by_id(con, sid)
    if not target:
        abort(404)

    mat_no = request.form.get("mat_no", "").strip().lower()
    course_code = request.form.get("course_code", "").strip().upper()
    student_name = request.form.get("student_name", "").strip()
    department = request.form.get("department", "").strip()

    if not re.fullmatch(r"nou\d{9}", mat_no):
        flash("Matriculation number must be nou followed by 9 digits.", "danger")
        return redirect(request.referrer or url_for("upload_records"))
    if not re.fullmatch(r"[A-Z]{3}\d{3}", course_code):
        flash("Course code must be 3 letters followed by 3 digits.", "danger")
        return redirect(request.referrer or url_for("upload_records"))

    try:
        con.execute("""
            INSERT INTO jobs(session_id, mat_no, course_code, student_name, department, status, created_at)
            VALUES(?, ?, ?, ?, ?, 'available', ?)
        """, (sid, mat_no, course_code, student_name, department, now()))
        con.commit()
        audit(current_user()["id"], "ADD_JOB", f"Added job {mat_no} / {course_code} to session {target['name']}")
        flash("New record added to table successfully.", "success")
    except sqlite3.IntegrityError:
        flash("This matriculation number and course code already exists in this session.", "danger")
    except Exception as e:
        flash(f"Error adding job: {e}", "danger")

    return redirect(request.referrer or url_for("upload_records"))


@app.route("/admin/allocation/<int:allocation_id>/remove-replace", methods=["POST"])
@login_required
@admin_required
def admin_remove_and_replace(allocation_id):
    con = get_db()
    alloc = con.execute("""
        SELECT a.*, j.session_id, j.mat_no, j.course_code
        FROM allocations a JOIN jobs j ON j.id = a.job_id
        WHERE a.id=?
    """, (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    user_id = alloc["user_id"]
    session_id = alloc["session_id"]
    job_id = alloc["job_id"]

    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("UPDATE allocations SET status='reported' WHERE id=?", (allocation_id,))
        con.execute("UPDATE jobs SET status='available' WHERE id=?", (job_id,))

        replacement = available_job(con, session_id)
        replacement_id = None
        if replacement:
            replacement_id = create_allocation(
                con, replacement["id"], user_id, manual=True,
                admin_id=current_user()["id"], replacement_for=allocation_id
            )
            flash(f"Record removed from user and replacement job #{replacement_id} automatically assigned.", "success")
        else:
            flash("Record removed from user, but no other available jobs remain in this session for auto-reassignment.", "warning")

        con.commit()
        audit(current_user()["id"], "REMOVE_AND_REPLACE", f"Allocation #{allocation_id} removed, replacement #{replacement_id} assigned.")
    except Exception as e:
        con.rollback()
        flash(f"Error in reassigning: {e}", "danger")

    return redirect(url_for("admin_jobs"))


@app.route("/admin/allocation/<int:allocation_id>/remove-no-action", methods=["POST"])
@login_required
@admin_required
def admin_remove_no_action(allocation_id):
    con = get_db()
    alloc = con.execute("""
        SELECT a.*, j.id AS job_id, j.mat_no, j.course_code
        FROM allocations a JOIN jobs j ON j.id = a.job_id
        WHERE a.id=?
    """, (allocation_id,)).fetchone()
    if not alloc:
        abort(404)

    job_id = alloc["job_id"]

    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("UPDATE allocations SET status='paused' WHERE id=?", (allocation_id,))
        con.execute("UPDATE jobs SET status='available' WHERE id=?", (job_id,))
        con.commit()
        audit(current_user()["id"], "REMOVE_NO_ACTION", f"Allocation #{allocation_id} unassigned, job released to available.")
        flash("Record unassigned from user and job released back to available with no further action.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error: {e}", "danger")

    return redirect(url_for("admin_jobs"))


@app.route("/admin/bulk-allocate", methods=["POST"])
@login_required
@admin_required
def admin_bulk_allocate():
    con = get_db()
    try:
        user_id = int(request.form["user_id"])
        session_id = int(request.form["session_id"])
        quantity = int(request.form["quantity"])

        if quantity < 1 or quantity > 100:
            raise ValueError("Please specify between 1 and 100 jobs to allocate.")

        target = get_session_by_id(con, session_id)
        if not target or not target["is_open"]:
            raise ValueError("Please select an open session.")

        user = con.execute("""
            SELECT * FROM users WHERE id=? AND role='user'
            AND approved=1 AND active=1
        """, (user_id,)).fetchone()
        if not user:
            raise ValueError("Please select an approved active user.")

        allocated = 0
        con.execute("BEGIN IMMEDIATE")
        allocated, _ = allocate_jobs_to_user(con, session_id, user_id, quantity, manual=True, admin_id=current_user()["id"])
        con.commit()

        audit(current_user()["id"], "BULK_ALLOCATION",
              f"Bulk allocated {allocated} jobs to user {user['username']} for {target['name']}")
        notify_admin(f"Admin bulk allocated {allocated} jobs to {user['username']} for {target['name']}.")
        flash(f"Successfully bulk allocated {allocated} job(s) to {user['username']}.", "success")
    except Exception as error:
        con.rollback()
        flash(str(error), "danger")

    return redirect(url_for("admin_allocations"))


@app.route("/admin/allocations", methods=["GET", "POST"])
@login_required
@admin_required
def admin_allocations():
    con = get_db()
    users = con.execute("""
        SELECT id,username FROM users
        WHERE role='user' AND approved=1 AND active=1
        ORDER BY username
    """).fetchall()
    sessions = con.execute("""
        SELECT * FROM work_sessions WHERE is_open=1 ORDER BY sequence
    """).fetchall()

    if request.method == "POST":
        try:
            user_id = int(request.form["user_id"])
            session_id = int(request.form["session_id"])
            mat_no = request.form["mat_no"].strip().lower()
            course = request.form["course_code"].strip().upper()

            if not re.fullmatch(r"nou\d{9}", mat_no):
                raise ValueError("Matriculation number must be nou followed by 9 digits.")
            if not re.fullmatch(r"[A-Z]{3}\d{3}", course):
                raise ValueError("Course code must be 3 letters followed by 3 digits.")

            target = get_session_by_id(con, session_id)
            if not target or not target["is_open"]:
                raise ValueError("Please select an open session.")

            user = con.execute("""
                SELECT * FROM users WHERE id=? AND role='user'
                AND approved=1 AND active=1
            """, (user_id,)).fetchone()
            if not user:
                raise ValueError("Please select an approved active user.")

            job = con.execute("""
                SELECT * FROM jobs
                WHERE session_id=? AND mat_no=? AND course_code=?
            """, (session_id, mat_no, course)).fetchone()

            if not job:
                con.execute("""
                    INSERT INTO jobs(session_id,mat_no,course_code,status,created_at)
                    VALUES(?,?,?,'available',?)
                """, (session_id, mat_no, course, now()))
                job = con.execute(
                    "SELECT * FROM jobs WHERE id=last_insert_rowid()"
                ).fetchone()

            if job["status"] != "available":
                raise ValueError("This job is already allocated or under review.")

            con.execute("BEGIN IMMEDIATE")
            allocation_id = create_allocation(
                con, job["id"], user_id, manual=True,
                admin_id=current_user()["id"]
            )
            con.commit()

            audit(current_user()["id"], "MANUAL_ALLOCATION",
                  f"Allocation #{allocation_id}: {user['username']} / "
                  f"{target['name']} / {mat_no} / {course}")
            notify_admin(
                f"Manual allocation #{allocation_id}: {mat_no} / {course} "
                f"assigned to {user['username']} for {target['name']}."
            )
            flash("Manual allocation completed successfully.", "success")
            return redirect(url_for("admin_allocations"))

        except Exception as error:
            con.rollback()
            flash(str(error), "danger")

    rows = con.execute("""
        SELECT a.*,u.username,j.mat_no,j.course_code,s.name AS session_name
        FROM allocations a
        JOIN users u ON u.id=a.user_id
        JOIN jobs j ON j.id=a.job_id
        JOIN work_sessions s ON s.id=j.session_id
        ORDER BY a.id DESC LIMIT 300
    """).fetchall()

    unallocated_jobs = con.execute("""
        SELECT j.*, s.name AS session_name
        FROM jobs j
        JOIN work_sessions s ON s.id=j.session_id
        WHERE j.status='available'
        ORDER BY j.id DESC LIMIT 300
    """).fetchall()

    return render_template("admin/allocations.html", user=current_user(), users=users, sessions=sessions, rows=rows, unallocated_jobs=unallocated_jobs)


@app.route("/admin/reports")
@login_required
@admin_required
def admin_reports():
    con = get_db()
    reports = con.execute("""
        SELECT r.*,u.username,j.mat_no,j.course_code,j.student_name,j.department,s.name AS session_name,
               a.status AS allocation_status
        FROM reports r
        JOIN users u ON u.id=r.user_id
        JOIN jobs j ON j.id=r.job_id
        JOIN work_sessions s ON s.id=j.session_id
        JOIN allocations a ON a.id=r.allocation_id
        ORDER BY r.id DESC
    """).fetchall()

    reporting_users = con.execute("""
        SELECT DISTINCT u.id, u.username
        FROM reports r
        JOIN users u ON u.id = r.user_id
        ORDER BY u.username
    """).fetchall()

    approved_users = con.execute("""
        SELECT id, username FROM users WHERE role='user' AND approved=1 AND active=1 ORDER BY username
    """).fetchall()

    return render_template("admin/reports.html", user=current_user(), reports=reports, reporting_users=reporting_users, approved_users=approved_users)


@app.route("/admin/export-reports-csv")
@login_required
@admin_required
def export_reports_csv():
    con = get_db()
    reason_filter = request.args.get("reason", "all").strip()

    if reason_filter != "all" and reason_filter in REPORT_REASONS:
        reports = con.execute("""
            SELECT r.id, u.username, s.name AS session_name, j.mat_no, j.course_code,
                   r.reason, r.explanation, r.status, r.created_at
            FROM reports r
            JOIN users u ON u.id = r.user_id
            JOIN jobs j ON j.id = r.job_id
            JOIN work_sessions s ON s.id = j.session_id
            WHERE r.reason = ?
            ORDER BY r.id DESC
        """, (reason_filter,)).fetchall()
        filename_part = secure_filename(reason_filter)
    else:
        reports = con.execute("""
            SELECT r.id, u.username, s.name AS session_name, j.mat_no, j.course_code,
                   r.reason, r.explanation, r.status, r.created_at
            FROM reports r
            JOIN users u ON u.id = r.user_id
            JOIN jobs j ON j.id = r.job_id
            JOIN work_sessions s ON s.id = j.session_id
            ORDER BY r.id DESC
        """).fetchall()
        filename_part = "all"

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Report ID", "User", "Session", "Matriculation No", "Course Code", "Reason", "Explanation", "Status", "Created At"])
    for r in reports:
        writer.writerow([r["id"], r["username"], r["session_name"], r["mat_no"], r["course_code"], r["reason"], r["explanation"], r["status"], r["created_at"]])

    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename=reported_cases_{filename_part}.csv"}
    )


@app.route("/admin/user/<int:uid>/export-reports-csv")
@login_required
@admin_required
def export_user_reports_csv(uid):
    con = get_db()
    user_target = con.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
    if not user_target:
        abort(404)

    reports = con.execute("""
        SELECT r.id, s.name AS session_name, j.mat_no, j.course_code,
               r.reason, r.explanation, r.status, r.created_at
        FROM reports r
        JOIN jobs j ON j.id = r.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE r.user_id = ?
        ORDER BY r.id DESC
    """, (uid,)).fetchall()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Report ID", "Session", "Matriculation No", "Course Code", "Reason", "Explanation", "Status", "Created At"])
    for r in reports:
        writer.writerow([r["id"], r["session_name"], r["mat_no"], r["course_code"], r["reason"], r["explanation"], r["status"], r["created_at"]])

    safe_username = secure_filename(user_target["username"])
    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename=reports_user_{safe_username}.csv"}
    )


@app.route("/admin/report/<int:rid>/resolve", methods=["POST"])
@login_required
@admin_required
def resolve_report(rid):
    con = get_db()
    con.execute("""
        UPDATE reports SET status='resolved',resolved_at=?
        WHERE id=? AND status='open'
    """, (now(), rid))
    con.commit()
    audit(current_user()["id"], "RESOLVE_REPORT", f"Report ID: {rid}")
    flash("Report marked as resolved.", "success")
    return redirect(url_for("admin_reports"))


@app.route("/admin/report/<int:rid>/reallocate", methods=["POST"])
@login_required
@admin_required
def admin_reallocate_report(rid):
    con = get_db()
    report = con.execute("SELECT * FROM reports WHERE id=?", (rid,)).fetchone()
    if not report:
        abort(404)

    new_user_id = request.form.get("new_user_id")
    if not new_user_id:
        flash("Please select a user to reallocate this reported job to.", "warning")
        return redirect(url_for("admin_reports"))

    try:
        new_user_id = int(new_user_id)
        con.execute("BEGIN IMMEDIATE")

        replacement_id = create_allocation(con, report["job_id"], new_user_id, manual=True, admin_id=current_user()["id"])

        con.execute("""
            UPDATE reports SET status='resolved', replacement_allocation_id=?, resolved_at=?
            WHERE id=?
        """, (replacement_id, now(), rid))

        con.commit()
        audit(current_user()["id"], "REALLOCATE_REPORTED_JOB", f"Report #{rid} reallocated to user ID {new_user_id}")
        flash("Reported job reallocated successfully! Case resolved and removed from open reports.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error reallocating reported job: {e}", "danger")

    return redirect(url_for("admin_reports"))


@app.route("/admin/report/<int:rid>/release", methods=["POST"])
@login_required
@admin_required
def admin_release_report(rid):
    con = get_db()
    report = con.execute("SELECT * FROM reports WHERE id=?", (rid,)).fetchone()
    if not report:
        abort(404)

    try:
        con.execute("BEGIN IMMEDIATE")
        con.execute("UPDATE jobs SET status='available' WHERE id=?", (report["job_id"],))
        con.execute("UPDATE reports SET status='resolved', resolved_at=? WHERE id=?", (now(), rid))
        con.commit()
        audit(current_user()["id"], "RELEASE_REPORTED_JOB", f"Report #{rid} released back to available pool.")
        flash("Reported job released back to available pool. Case resolved and removed from open reports.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error releasing reported job: {e}", "danger")

    return redirect(url_for("admin_reports"))


@app.route("/admin/report/<int:rid>/delete", methods=["POST"])
@login_required
@admin_required
def admin_delete_report(rid):
    con = get_db()
    report = con.execute("SELECT * FROM reports WHERE id=?", (rid,)).fetchone()
    if not report:
        abort(404)

    try:
        con.execute("BEGIN IMMEDIATE")
        job_id = report["job_id"]
        con.execute("DELETE FROM reports WHERE job_id=?", (job_id,))
        con.execute("DELETE FROM allocations WHERE job_id=?", (job_id,))
        con.execute("DELETE FROM jobs WHERE id=?", (job_id,))
        con.commit()
        audit(current_user()["id"], "DELETE_REPORTED_JOB", f"Deleted reported job ID {job_id}")
        flash("Reported job and all history deleted entirely.", "success")
    except Exception as e:
        con.rollback()
        flash(f"Error deleting reported job: {e}", "danger")

    return redirect(url_for("admin_reports"))


@app.route("/admin/audit-log")
@login_required
@admin_required
def admin_audit_log():
    con = get_db()
    logs = con.execute("""
        SELECT l.*, u.username AS admin_username
        FROM audit_log l
        LEFT JOIN users u ON u.id = l.admin_id
        ORDER BY l.id DESC LIMIT 300
    """).fetchall()
    return render_template("admin/audit_log.html", user=current_user(), logs=logs)


@app.route("/admin/export.csv")
@login_required
@admin_required
def export_csv():
    con = get_db()
    status_filter = request.args.get("status", "all").strip().lower()
    sid_filter = request.args.get("session_id")

    query = """
        SELECT
            a.id AS allocation_id,
            s.name AS session_name,
            j.mat_no,
            j.course_code,
            j.student_name,
            j.department,
            j.signature_id,
            COALESCE(u.username, 'Unassigned') AS allocated_user,
            COALESCE(a.ip_address, 'N/A') AS station_ip,
            COALESCE(a.status, j.status) AS current_status,
            a.score,
            CASE WHEN a.manual = 1 THEN 'Yes' ELSE 'No' END AS is_manual,
            a.created_at AS allocated_at,
            a.timer_started_at,
            a.submitted_at,
            a.finished_at
        FROM jobs j
        JOIN work_sessions s ON s.id = j.session_id
        LEFT JOIN allocations a ON a.id = (
            SELECT MAX(id) FROM allocations WHERE job_id = j.id AND status != 'reported'
        )
        LEFT JOIN users u ON u.id = a.user_id
    """
    conditions = []
    params = []

    if sid_filter and str(sid_filter).isdigit():
        conditions.append("j.session_id = ?")
        params.append(int(sid_filter))

    if status_filter == "assigned":
        conditions.append("a.status IN ('allocated', 'shown', 'started')")
    elif status_filter == "finished":
        conditions.append("(j.status = 'finished' OR a.status IN ('finished', 'scored'))")
    elif status_filter == "unassigned":
        conditions.append("a.id IS NULL AND j.status = 'available'")
    elif status_filter == "reported":
        conditions.append("(j.status = 'review' OR a.status = 'reported')")

    if conditions:
        query += " WHERE " + " AND ".join(conditions)

    query += " ORDER BY j.id DESC"

    rows = con.execute(query, params).fetchall()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow([
        "Allocation ID", "Session Name", "Matriculation Number", "Course Code",
        "Student Name", "Department", "Signature ID", "Allocated User",
        "Station IP", "Status", "Score %", "Manual Allocation",
        "Allocated At", "Timer Started At", "Submitted At", "Finished At"
    ])

    for r in rows:
        writer.writerow([
            r["allocation_id"] or "N/A",
            r["session_name"],
            r["mat_no"],
            r["course_code"],
            r["student_name"] or "",
            r["department"] or "",
            r["signature_id"] or "",
            r["allocated_user"],
            r["station_ip"],
            r["current_status"].upper() if r["current_status"] else "UNKNOWN",
            r["score"] if r["score"] is not None else "",
            r["is_manual"],
            r["allocated_at"] or "",
            r["timer_started_at"] or "",
            r["submitted_at"] or "",
            r["finished_at"] or ""
        ])

    filename = f"jobs_export_{status_filter}.csv"
    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename={filename}"}
    )


@app.route("/admin/export-completed-csv")
@login_required
@admin_required
def export_completed_csv():
    con = get_db()
    rows = con.execute("""
        SELECT j.mat_no, j.course_code, j.student_name, s.name AS session_name, a.score, a.finished_at
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN work_sessions s ON s.id = j.session_id
        WHERE a.status IN ('finished', 'scored')
        ORDER BY a.id DESC
    """).fetchall()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Matriculation Number", "Course Code", "Student Name", "Session", "Score", "Finished At"])
    for r in rows:
        writer.writerow([r["mat_no"], r["course_code"], r["student_name"] or "", r["session_name"], r["score"] or "", r["finished_at"] or ""])

    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": "attachment; filename=completed_jobs_export.csv"}
    )


@app.route("/admin/session/<int:sid>/export-completed-csv")
@login_required
@admin_required
def export_session_completed_csv(sid):
    con = get_db()
    target = get_session_by_id(con, sid)
    if not target:
        abort(404)

    rows = con.execute("""
        SELECT j.mat_no, j.course_code, j.student_name, u.username AS completed_by, a.score, a.finished_at
        FROM allocations a
        JOIN jobs j ON j.id = a.job_id
        JOIN users u ON u.id = a.user_id
        WHERE j.session_id = ? AND a.status IN ('finished', 'scored')
        ORDER BY a.id DESC
    """, (sid,)).fetchall()

    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Matriculation Number", "Course Code", "Student Name", "Completed By", "Score", "Finished At"])
    for r in rows:
        writer.writerow([r["mat_no"], r["course_code"], r["student_name"] or "", r["completed_by"], r["score"] or "", r["finished_at"] or ""])

    safe_name = secure_filename(target["name"])
    return Response(
        output.getvalue(),
        mimetype="text/csv",
        headers={"Content-Disposition": f"attachment; filename=completed_jobs_session_{safe_name}.csv"}
    )


# ============================================================
# ERROR HANDLERS & INITIALIZATION
# ============================================================

@app.errorhandler(400)
def bad_request(error):
    msg = getattr(error, 'description', 'Invalid form request.')
    flash(msg, "warning")
    return redirect(request.referrer or url_for("dashboard"))


@app.errorhandler(403)
def forbidden(error):
    return render_template("errors/403.html", user=current_user()), 403


@app.errorhandler(404)
def not_found(error):
    return render_template("errors/404.html", user=current_user()), 404


@app.errorhandler(413)
def file_too_large(error):
    flash("Uploaded file is too large. Maximum size allowed is 25MB.", "danger")
    return redirect(url_for("upload_records"))


@app.errorhandler(500)
@app.errorhandler(Exception)
def handle_500_error(error):
    app.logger.error(f"Unhandled Exception: {error}", exc_info=True)
    msg = str(getattr(error, 'description', error))
    flash(f"An unexpected error occurred: {msg}. Please try again.", "danger")
    return redirect(request.referrer or url_for("dashboard"))


init_db()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=5000, debug=False)
