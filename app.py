import os
import json
import sqlite3
import secrets
import csv
import io
import re
import gzip
from datetime import datetime, date
from functools import wraps
from urllib.parse import quote
from flask import Flask, request, jsonify, render_template, session, make_response, Response
import base64
from flask_cors import CORS
from werkzeug.security import generate_password_hash, check_password_hash

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "focus-institute-secret-key-2026")
CORS(app)


@app.after_request
def compress_response(response):
    """Gzip compresses large JSON payloads for 15x faster network response times."""
    accept_encoding = request.headers.get("Accept-Encoding", "")
    if (
        "gzip" in accept_encoding
        and response.status_code < 300
        and len(response.get_data()) > 500
        and "Content-Encoding" not in response.headers
    ):
        compressed_data = gzip.compress(response.get_data(), compresslevel=5)
        response.set_data(compressed_data)
        response.headers["Content-Encoding"] = "gzip"
        response.headers["Content-Length"] = len(compressed_data)
    return response

DB_PATH = os.path.join(os.path.dirname(__file__), "focus_portal.db")

BATCH_MONTH_MAP = {
    'JAN': 1, 'JANUARY': 1,
    'FEB': 2, 'FEBRUARY': 2,
    'MAR': 3, 'MARCH': 3,
    'APR': 4, 'APRIL': 4,
    'MAY': 5,
    'JUN': 6, 'JUNE': 6,
    'JUL': 7, 'JULY': 7,
    'AUG': 8, 'AUGUST': 8,
    'SEP': 9, 'SEPT': 9, 'SEPTEMBER': 9,
    'OCT': 10, 'OCTOBER': 10,
    'NOV': 11, 'NOVEMBER': 11,
    'DEC': 12, 'DECEMBER': 12
}

def parse_batch_sort_key(batch_str):
    if not batch_str:
        return (0, 0, '')
    s = str(batch_str).strip().upper()
    year_match = re.search(r'\b(20\d\d)\b', s)
    year = int(year_match.group(1)) if year_match else 0
    month = 0
    for m_name, m_val in BATCH_MONTH_MAP.items():
        if re.search(r'\b' + m_name + r'\b', s):
            month = max(month, m_val)
    if month == 0 and year_match:
        m_num = re.search(r'\b(0?[1-9]|1[0-2])\b', s.replace(year_match.group(1), ''))
        if m_num:
            month = int(m_num.group(1))
    return (year, month, s)

def sort_batches(batches):
    """
    Sort batches in reverse chronological order (newest years and latest months on top).
    e.g. 2026 months at the top, then 2025, then 2024 at the bottom.
    """
    return sorted(batches, key=parse_batch_sort_key, reverse=True)


def get_db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with get_db() as conn:
        cursor = conn.cursor()

        # Users table (Manager & Staff)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                username TEXT UNIQUE NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('manager', 'staff')),
                phone TEXT,
                is_active INTEGER DEFAULT 1,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        # Leads table (Shared student directory)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS leads (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                father_name TEXT,
                phone TEXT NOT NULL,
                alt_phone TEXT,
                email TEXT,
                course TEXT,
                batch TEXT,
                learner_code TEXT,
                city TEXT,
                source TEXT DEFAULT 'Main Portal',
                status TEXT DEFAULT 'NEW',
                assigned_to INTEGER,
                next_followup_date TEXT,
                last_call_at TEXT,
                last_caller_id INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (assigned_to) REFERENCES users(id),
                FOREIGN KEY (last_caller_id) REFERENCES users(id)
            )
        """)

        # Auto-migration
        cursor.execute("PRAGMA table_info(leads)")
        columns = [row[1] for row in cursor.fetchall()]
        if "father_name" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN father_name TEXT")
        if "batch" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN batch TEXT")
        if "alt_phone" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN alt_phone TEXT")
        if "learner_code" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN learner_code TEXT")
        if "last_caller_id" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN last_caller_id INTEGER")
        if "record_type" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN record_type TEXT DEFAULT 'admitted'")
        if "notes" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN notes TEXT")
        if "cancellation_reason" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN cancellation_reason TEXT")
        if "conversion_date" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN conversion_date TEXT")
        if "is_deleted" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN is_deleted INTEGER DEFAULT 0")
        if "deleted_at" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN deleted_at TEXT")
        if "is_fee_pending" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN is_fee_pending INTEGER DEFAULT 0")
        if "fee_pending_amount" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN fee_pending_amount TEXT DEFAULT ''")
        if "fee_due_date" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN fee_due_date TEXT DEFAULT ''")
        if "fee_remarks" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN fee_remarks TEXT DEFAULT ''")
        if "photo" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN photo TEXT DEFAULT ''")
        if "approval_status" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN approval_status TEXT DEFAULT 'APPROVED'")
        if "created_by" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN created_by INTEGER")
        if "created_by_name" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN created_by_name TEXT DEFAULT ''")
        if "approved_by" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN approved_by TEXT DEFAULT ''")
        if "approved_at" not in columns:
            cursor.execute("ALTER TABLE leads ADD COLUMN approved_at TEXT DEFAULT ''")
        cursor.execute("UPDATE leads SET approval_status = 'APPROVED' WHERE approval_status IS NULL OR approval_status = ''")

        # Permanent blocklist for deleted students so deleted records never return via imports/webhooks
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS deleted_records_blocklist (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                lead_id INTEGER,
                record_type TEXT DEFAULT 'admitted',
                name TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                alt_phone TEXT DEFAULT '',
                learner_code TEXT DEFAULT '',
                course TEXT DEFAULT '',
                deleted_by TEXT DEFAULT '',
                deleted_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_blocklist_phone ON deleted_records_blocklist(phone);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_blocklist_code ON deleted_records_blocklist(learner_code);")

        # Ensure any pre-existing soft-deleted rows are also represented in blocklist
        cursor.execute("""
            INSERT INTO deleted_records_blocklist (lead_id, record_type, name, phone, alt_phone, learner_code, course, deleted_by, deleted_at)
            SELECT l.id, COALESCE(l.record_type, 'admitted'), COALESCE(l.name, ''), COALESCE(l.phone, ''), COALESCE(l.alt_phone, ''),
                   COALESCE(l.learner_code, ''), COALESCE(l.course, ''), 'system', COALESCE(l.deleted_at, CURRENT_TIMESTAMP)
            FROM leads l
            WHERE l.is_deleted = 1
              AND NOT EXISTS (
                  SELECT 1 FROM deleted_records_blocklist b WHERE b.lead_id = l.id
              )
        """)

        # Monthly Exam Calling Students Table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS exam_students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                month_code TEXT NOT NULL,
                month_name TEXT NOT NULL,
                student_id INTEGER,
                student_name TEXT NOT NULL,
                father_name TEXT,
                phone TEXT NOT NULL,
                alt_phone TEXT,
                course TEXT,
                batch TEXT,
                learner_code TEXT,
                exam_date TEXT,
                exam_start_date TEXT,
                exam_end_date TEXT,
                photo TEXT DEFAULT '',
                call_status TEXT DEFAULT 'NOT_CALLED',
                last_called_by TEXT,
                last_call_at TEXT,
                remarks TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (student_id) REFERENCES leads(id)
            )
        """)

        cursor.execute("PRAGMA table_info(exam_students)")
        exam_cols = [row[1] for row in cursor.fetchall()]
        if "exam_start_date" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN exam_start_date TEXT")
        if "exam_end_date" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN exam_end_date TEXT")
        if "photo" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN photo TEXT DEFAULT ''")
        if "approval_status" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN approval_status TEXT DEFAULT 'APPROVED'")
        if "created_by" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN created_by INTEGER")
        if "created_by_name" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN created_by_name TEXT DEFAULT ''")
        if "approved_by" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN approved_by TEXT DEFAULT ''")
        if "approved_at" not in exam_cols:
            cursor.execute("ALTER TABLE exam_students ADD COLUMN approved_at TEXT DEFAULT ''")
        cursor.execute("UPDATE exam_students SET approval_status = 'APPROVED' WHERE approval_status IS NULL OR approval_status = ''")

        # Student Certificates Tracking & Handover Table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS certificates (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER,
                learner_code TEXT DEFAULT '',
                student_name TEXT NOT NULL,
                father_name TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                course TEXT DEFAULT '',
                course_name TEXT DEFAULT '',
                total_certificates INTEGER DEFAULT 1,
                admission_batch TEXT DEFAULT '',
                sheet_source TEXT DEFAULT '',
                status TEXT DEFAULT 'ARRIVED',
                collected_by_name TEXT DEFAULT '',
                collected_by_phone TEXT DEFAULT '',
                collected_date TEXT DEFAULT '',
                handed_over_by TEXT DEFAULT '',
                remarks TEXT DEFAULT '',
                approval_status TEXT DEFAULT 'APPROVED',
                created_by INTEGER,
                created_by_name TEXT DEFAULT '',
                approved_by TEXT DEFAULT '',
                approved_at TEXT DEFAULT '',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (student_id) REFERENCES leads(id)
            )
        """)

        # Exam Month Settings Table (for admin visibility toggle & monthly archive)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS exam_month_settings (
                month_code TEXT PRIMARY KEY,
                month_name TEXT NOT NULL,
                exam_start_date TEXT,
                exam_end_date TEXT,
                is_visible_to_staff INTEGER DEFAULT 1,
                is_active INTEGER DEFAULT 1,
                updated_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)

        cursor.execute("PRAGMA table_info(exam_month_settings)")
        exam_month_cols = [row[1] for row in cursor.fetchall()]
        if "exam_start_date" not in exam_month_cols:
            cursor.execute("ALTER TABLE exam_month_settings ADD COLUMN exam_start_date TEXT")
        if "exam_end_date" not in exam_month_cols:
            cursor.execute("ALTER TABLE exam_month_settings ADD COLUMN exam_end_date TEXT")

        # Seed current month if not exists (25th to 28th of month)
        curr_code_seed = date.today().strftime("%Y-%m")
        curr_name_seed = date.today().strftime("%B %Y")
        cursor.execute("""
            INSERT OR IGNORE INTO exam_month_settings (month_code, month_name, exam_start_date, exam_end_date, is_visible_to_staff, is_active)
            VALUES (?, ?, ?, ?, 1, 1)
        """, (curr_code_seed, curr_name_seed, f"{curr_code_seed}-25", f"{curr_code_seed}-28"))

        # Ensure any month settings or legacy single-date student records get default 25th -> 28th schedule
        cursor.execute("""
            UPDATE exam_month_settings
            SET exam_start_date = CASE WHEN exam_start_date IS NULL OR exam_start_date = '' THEN month_code || '-25' ELSE exam_start_date END,
                exam_end_date = CASE WHEN exam_end_date IS NULL OR exam_end_date = '' THEN month_code || '-28' ELSE exam_end_date END
            WHERE LENGTH(month_code) = 7
              AND (exam_start_date IS NULL OR exam_start_date = '' OR exam_end_date IS NULL OR exam_end_date = '')
        """)
        cursor.execute("""
            UPDATE exam_students
            SET exam_start_date = month_code || '-25',
                exam_end_date = month_code || '-28',
                exam_date = month_code || '-25 to ' || month_code || '-28'
            WHERE LENGTH(month_code) = 7
              AND (exam_end_date IS NULL OR exam_end_date = '')
        """)

        # Call logs table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS call_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                lead_id INTEGER NOT NULL,
                caller_id INTEGER NOT NULL,
                status TEXT NOT NULL,
                remarks TEXT,
                next_followup_date TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (lead_id) REFERENCES leads(id),
                FOREIGN KEY (caller_id) REFERENCES users(id)
            )
        """)

        # Settings table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            )
        """)

        cursor.execute("SELECT value FROM settings WHERE key = 'webhook_api_key'")
        if not cursor.fetchone():
            default_api_key = "focus_live_" + secrets.token_hex(12)
            cursor.execute("INSERT INTO settings (key, value) VALUES ('webhook_api_key', ?)", (default_api_key,))

        # Pending Edit Requests Table (Staff edits awaiting Admin approval before publishing)
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS pending_edit_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                item_type TEXT NOT NULL,
                target_id INTEGER NOT NULL,
                proposed_data TEXT NOT NULL,
                summary_diff TEXT DEFAULT '',
                status TEXT DEFAULT 'PENDING',
                requested_by INTEGER,
                requested_by_name TEXT DEFAULT '',
                requested_at TEXT DEFAULT CURRENT_TIMESTAMP,
                reviewed_by TEXT DEFAULT '',
                reviewed_at TEXT DEFAULT ''
            )
        """)

        # Auto-migration for users table permissions, staff_type & custom record_access
        cursor.execute("PRAGMA table_info(users)")
        u_columns = [row[1] for row in cursor.fetchall()]
        if "permissions" not in u_columns:
            cursor.execute("ALTER TABLE users ADD COLUMN permissions TEXT DEFAULT ''")
        if "theme_preference" not in u_columns:
            cursor.execute("ALTER TABLE users ADD COLUMN theme_preference TEXT DEFAULT 'light'")
        if "staff_type" not in u_columns:
            cursor.execute("ALTER TABLE users ADD COLUMN staff_type TEXT DEFAULT 'calling'")
        if "record_access" not in u_columns:
            cursor.execute("ALTER TABLE users ADD COLUMN record_access TEXT DEFAULT ''")
        cursor.execute("UPDATE users SET staff_type = 'calling' WHERE staff_type IS NULL OR TRIM(staff_type) = ''")

        # Permanent Core Institute Accounts (guaranteed to persist across updates & deploys; never deleted)
        core_accounts = [
            ("arsh", "arsh", "arsh123", "manager", {
                "can_view": 1, "can_edit": 1, "can_delete": 1, "can_restore": 1,
                "can_import": 1, "can_export": 1, "can_manage_users": 1
            }, "9876500001", "calling"),
            ("Savita", "savita", "savita123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500002", "calling"),
            ("nav", "nav", "nav123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500003", "calling"),
            ("arshdeep", "arshdeep", "arshdeep123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500004", "calling"),
            ("pardeep", "pardeep", "pardeep123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500005", "calling"),
            ("arju", "arju", "arju123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500006", "calling"),
            ("mandeep", "mandeep", "mandeep123", "staff", {
                "can_view": 1, "can_edit": 0, "can_delete": 0, "can_restore": 0,
                "can_import": 0, "can_export": 0, "can_manage_users": 0
            }, "9876500007", "calling"),
        ]
        default_rec_access_json = json.dumps({
            "sections": {"admitted": 1, "enquiries": 1, "fees": 1, "exams": 1, "certificates": 1},
            "courses": [],
            "batches": []
        })
        for c_name, c_uname, c_pwd, c_role, c_perms, c_phone, c_stype in core_accounts:
            cursor.execute("SELECT id FROM users WHERE LOWER(TRIM(username)) = LOWER(?)", (c_uname,))
            existing_u = cursor.fetchone()
            if not existing_u:
                cursor.execute("""
                    INSERT INTO users (name, username, password_hash, role, phone, is_active, permissions, staff_type, record_access)
                    VALUES (?, ?, ?, ?, ?, 1, ?, ?, ?)
                """, (c_name, c_uname, generate_password_hash(c_pwd), c_role, c_phone, json.dumps(c_perms), c_stype, default_rec_access_json))

        # Real-time Auto-Sync Tracking Table
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS app_sync (
                id INTEGER PRIMARY KEY,
                version INTEGER DEFAULT 1,
                last_updated TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        cursor.execute("INSERT OR IGNORE INTO app_sync (id, version, last_updated) VALUES (1, 1, CURRENT_TIMESTAMP)")

        # Performance Indexes for sub-millisecond query execution
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_leads_type_deleted ON leads(record_type, is_deleted);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_leads_status ON leads(status);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_leads_batch ON leads(batch);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_leads_phone ON leads(phone);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_call_logs_lead_id ON call_logs(lead_id);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_call_logs_caller_id ON call_logs(caller_id);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_users_username ON users(username);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_certs_code ON certificates(learner_code);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_certs_approval ON certificates(approval_status);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_certs_status ON certificates(status);")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_edit_req_status ON pending_edit_requests(status);")

        # One-time initial seed of uploaded certificate list (if not already seeded)
        cursor.execute("SELECT value FROM settings WHERE key = 'cert_seed_v1_done'")
        cert_seeded = cursor.fetchone()
        if not cert_seeded:
            cursor.execute("SELECT COUNT(*) FROM certificates")
            if cursor.fetchone()[0] == 0:
                seed_path = os.path.join(os.path.dirname(__file__), "certificates_seed.json")
                if os.path.exists(seed_path):
                    try:
                        with open(seed_path, "r", encoding="utf-8") as sf:
                            cert_rows = json.load(sf)
                        code_map = {}
                        name_map = {}
                        for lr in cursor.execute("SELECT id, name, father_name, phone, learner_code FROM leads"):
                            lc = str(lr["learner_code"] or "").strip()
                            if lc and lc not in code_map:
                                code_map[lc] = (lr["id"], lr["phone"] or "")
                            nk = (str(lr["name"] or "").strip().lower(), str(lr["father_name"] or "").strip().lower())
                            if nk[0] and nk not in name_map:
                                name_map[nk] = (lr["id"], lr["phone"] or "")

                        for cr in cert_rows:
                            lc = str(cr.get("learner_code") or "").strip()
                            sn = str(cr.get("student_name") or "").strip()
                            fn = str(cr.get("father_name") or "").strip()
                            linked_id, linked_phone = code_map.get(lc) or name_map.get((sn.lower(), fn.lower())) or (None, "")
                            cursor.execute("""
                                INSERT INTO certificates (
                                    student_id, learner_code, student_name, father_name, phone,
                                    course, course_name, total_certificates, admission_batch, sheet_source,
                                    status, collected_by_name, collected_by_phone, collected_date,
                                    approval_status, approved_by, created_by_name
                                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'APPROVED', 'Admin Seed', 'Admin')
                            """, (
                                linked_id, lc, sn, fn, linked_phone,
                                cr.get("course", ""), cr.get("course_name", ""),
                                int(cr.get("total_certificates") or 1),
                                cr.get("admission_batch", ""), cr.get("sheet_source", ""),
                                cr.get("status", "ARRIVED"), cr.get("collected_by_name", ""),
                                cr.get("collected_by_phone", ""), cr.get("collected_date", "")
                            ))
                    except Exception as _ce:
                        print(f"Certificate seed warning: {_ce}")
            cursor.execute("INSERT OR REPLACE INTO settings (key, value) VALUES ('cert_seed_v1_done', '1')")

        conn.commit()


# Initialize database automatically on startup
try:
    init_db()
except Exception as _e:
    print(f"Database init warning: {_e}")


def bump_sync_version():
    """Increments the global database state version so all connected clients auto-refresh in real time."""
    try:
        with get_db() as conn:
            cursor = conn.cursor()
            now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            cursor.execute("UPDATE app_sync SET version = version + 1, last_updated = ? WHERE id = 1", (now_str,))
            conn.commit()
    except Exception as e:
        print(f"Error bumping sync version: {e}")


# Permission Constants & RBAC Helpers
PERMANENT_CORE_USERNAMES = {"arsh", "savita", "nav", "arshdeep", "pardeep", "arju", "mandeep"}

ALL_PERMISSIONS = {
    "can_view": 1,
    "can_edit": 1,
    "can_delete": 1,
    "can_restore": 1,
    "can_import": 1,
    "can_export": 1,
    "can_manage_users": 1
}

DEFAULT_STAFF_PERMISSIONS = {
    "can_view": 1,
    "can_edit": 0,
    "can_delete": 0,
    "can_restore": 0,
    "can_import": 0,
    "can_export": 0,
    "can_manage_users": 0
}

VALID_STAFF_TYPES = ("calling", "teacher", "counsellor")
STAFF_TYPE_LABELS = {
    "calling": "Calling Staff",
    "teacher": "Teacher",
    "counsellor": "Counsellor"
}
RECORD_SECTION_KEYS = ("admitted", "enquiries", "fees", "exams", "certificates")
STAFF_TYPE_DEFAULT_SECTIONS = {
    "calling": {"admitted": 1, "enquiries": 1, "fees": 1, "exams": 1, "certificates": 1},
    "teacher": {"admitted": 1, "enquiries": 0, "fees": 0, "exams": 1, "certificates": 1},
    "counsellor": {"admitted": 1, "enquiries": 1, "fees": 1, "exams": 0, "certificates": 1}
}


def normalize_staff_type(raw_val):
    v = str(raw_val or "").strip().lower()
    if v.startswith(("counsl", "counsel")):
        return "counsellor"
    if v in ("teacher", "faculty", "trainer", "instructor"):
        return "teacher"
    return "calling"


def _full_record_access():
    return {
        "sections": {k: 1 for k in RECORD_SECTION_KEYS},
        "courses": [],
        "batches": []
    }


def _clean_str_list(raw):
    if not isinstance(raw, list):
        return []
    out = []
    seen = set()
    for item in raw:
        s = str(item or "").strip()
        if s and s.lower() not in seen:
            seen.add(s.lower())
            out.append(s)
    return out


def normalize_record_access(raw, role="staff", username="", staff_type="calling", use_type_defaults=False):
    """Return normalized record visibility config: sections + optional course/batch filters."""
    uname = (username or "").strip().lower()
    if role == "manager" or uname in ("arsh", "savita"):
        return _full_record_access()

    parsed = None
    if raw:
        if isinstance(raw, str):
            try:
                parsed = json.loads(raw)
            except Exception:
                parsed = None
        elif isinstance(raw, dict):
            parsed = raw

    if not isinstance(parsed, dict):
        st = normalize_staff_type(staff_type)
        base_sec = dict(STAFF_TYPE_DEFAULT_SECTIONS.get(st, STAFF_TYPE_DEFAULT_SECTIONS["calling"])) if use_type_defaults else {k: 1 for k in RECORD_SECTION_KEYS}
        return {"sections": base_sec, "courses": [], "batches": []}

    raw_sec = parsed.get("sections") if isinstance(parsed.get("sections"), dict) else {}
    sections = {
        k: (1 if raw_sec.get(k, 1) in (1, "1", True) else 0)
        for k in RECORD_SECTION_KEYS
    }
    return {
        "sections": sections,
        "courses": _clean_str_list(parsed.get("courses")),
        "batches": _clean_str_list(parsed.get("batches"))
    }


def get_current_staff_scope(cursor=None):
    """Fetch active user's staff_type and record visibility scope; managers/owner are unrestricted."""
    user_id = session.get("user_id")
    username = (session.get("username") or "").strip().lower()
    role = session.get("role") or "staff"

    if username == "arsh" or user_id == 1 or role == "manager" or username == "savita":
        return {
            "is_unrestricted": True,
            "staff_type": "calling",
            "staff_type_label": STAFF_TYPE_LABELS["calling"],
            **_full_record_access()
        }

    def _load(cur):
        cur.execute("SELECT role, username, staff_type, record_access FROM users WHERE id = ?", (user_id,))
        return cur.fetchone()

    row = None
    if cursor is not None:
        row = _load(cursor)
    else:
        with get_db() as conn:
            row = _load(conn.cursor())

    if not row:
        return {"is_unrestricted": False, "staff_type": "calling", "staff_type_label": "Calling Staff", "sections": {k: 0 for k in RECORD_SECTION_KEYS}, "courses": [], "batches": []}

    stype = normalize_staff_type(row["staff_type"])
    acc = normalize_record_access(row["record_access"], role=row["role"], username=row["username"], staff_type=stype)
    is_unr = (row["role"] == "manager" or (row["username"] or "").strip().lower() in ("arsh", "savita"))
    return {
        "is_unrestricted": is_unr,
        "staff_type": stype,
        "staff_type_label": STAFF_TYPE_LABELS.get(stype, "Calling Staff"),
        **acc
    }


def _staff_section_allowed(section_key, cursor=None):
    scope = get_current_staff_scope(cursor)
    if scope["is_unrestricted"]:
        return True, scope
    return bool(scope["sections"].get(section_key, 0)), scope


def _append_scope_filters(where_parts, params, scope, course_cols=("l.course",), batch_col="l.batch"):
    """Append parameterized SQL filters for allowed courses and batches when configured."""
    if not scope or scope.get("is_unrestricted"):
        return
    courses = scope.get("courses") or []
    if courses and course_cols:
        lowers = [c.lower() for c in courses]
        ph = ",".join("?" for _ in lowers)
        or_clauses = []
        for col in course_cols:
            or_clauses.append(f"LOWER(TRIM(COALESCE({col}, ''))) IN ({ph})")
            params.extend(lowers)
        where_parts.append(f"({' OR '.join(or_clauses)})")
    batches = scope.get("batches") or []
    if batches and batch_col:
        lowers = [b.lower() for b in batches]
        ph = ",".join("?" for _ in lowers)
        where_parts.append(f"LOWER(TRIM(COALESCE({batch_col}, ''))) IN ({ph})")
        params.extend(lowers)


def _record_matches_scope(row, scope, course_keys=("course",), batch_key="batch"):
    if not scope or scope.get("is_unrestricted"):
        return True
    courses = scope.get("courses") or []
    if courses:
        allowed_c = {c.lower() for c in courses}
        vals = {str(row.get(k) or "").strip().lower() for k in course_keys}
        if not (vals & allowed_c):
            return False
    batches = scope.get("batches") or []
    if batches and batch_key:
        allowed_b = {b.lower() for b in batches}
        val_b = str(row.get(batch_key) or "").strip().lower()
        if val_b not in allowed_b:
            return False
    return True

def get_user_permissions(user_id, username=None, role=None, perm_raw=None):
    if username == "arsh" or user_id == 1:
        return dict(ALL_PERMISSIONS)
    if perm_raw:
        try:
            p = json.loads(perm_raw) if isinstance(perm_raw, str) else perm_raw
            if isinstance(p, dict):
                return {k: 1 if p.get(k) in (1, "1", True) else 0 for k in ALL_PERMISSIONS}
        except Exception:
            pass
    if role == "manager":
        return dict(ALL_PERMISSIONS)
    return dict(DEFAULT_STAFF_PERMISSIONS)


def user_has_permission(permission_name):
    user_id = session.get("user_id")
    if not user_id:
        return False
    if session.get("username") == "arsh" or user_id == 1:
        return True
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, username, role, permissions FROM users WHERE id = ?", (user_id,))
        row = cursor.fetchone()
        if not row:
            return False
        perms = get_user_permissions(row["id"], row["username"], row["role"], row["permissions"])
        session["permissions"] = perms
        return bool(perms.get(permission_name, 0))


def permission_required(perm_name):
    def decorator(f):
        @wraps(f)
        def decorated_function(*args, **kwargs):
            if "user_id" not in session:
                return jsonify({"error": "Unauthorized. Please log in."}), 401
            if not user_has_permission(perm_name):
                return jsonify({
                    "error": f"Permission Denied: You do not have '{perm_name}' permission to perform this action. Contact Super Admin."
                }), 403
            return f(*args, **kwargs)
        return decorated_function
    return decorator


# Decorators
def login_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "user_id" not in session:
            return jsonify({"error": "Unauthorized. Please log in."}), 401
        return f(*args, **kwargs)
    return decorated_function


def is_real_manager_session():
    """True only for active Admin / Manager accounts (never for Savita owner preview or regular staff)."""
    if not session.get("user_id") or session.get("username") == "savita":
        return False
    return bool(session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)


def manager_required(f):
    @wraps(f)
    def decorated_function(*args, **kwargs):
        if "user_id" not in session:
            return jsonify({"error": "Unauthorized. Please log in."}), 401
        user_id = session.get("user_id")
        if session.get("username") == "arsh" or user_id == 1 or session.get("role") == "manager":
            return f(*args, **kwargs)
        with get_db() as conn:
            cursor = conn.cursor()
            cursor.execute("SELECT role, permissions FROM users WHERE id = ?", (user_id,))
            u = cursor.fetchone()
            if u:
                perms = get_user_permissions(user_id, session.get("username"), u["role"], u["permissions"])
                if u["role"] == "manager" or any(perms.get(k) for k in ["can_edit", "can_delete", "can_restore", "can_import", "can_export", "can_manage_users"]):
                    return f(*args, **kwargs)
        return jsonify({"error": "Forbidden. Manager access required."}), 403
    return decorated_function


# -------------------------------------------------------------
# Web Page Route
# -------------------------------------------------------------
@app.route("/")
def index():
    return render_template("index.html")


# -------------------------------------------------------------
# Auth APIs
# -------------------------------------------------------------
def _serialize_user_payload(user_row):
    u = dict(user_row)
    user_perms = get_user_permissions(u["id"], u["username"], u["role"], u.get("permissions"))
    is_super = (u["username"] == "arsh" or u["id"] == 1)
    theme_pref = u.get("theme_preference") or "light"
    stype = normalize_staff_type(u.get("staff_type"))
    rec_access = normalize_record_access(u.get("record_access"), role=u["role"], username=u["username"], staff_type=stype)
    return {
        "id": u["id"],
        "name": u["name"],
        "username": u["username"],
        "role": u["role"],
        "is_super_admin": is_super,
        "permissions": user_perms,
        "theme_preference": theme_pref,
        "staff_type": stype,
        "staff_type_label": STAFF_TYPE_LABELS.get(stype, "Calling Staff"),
        "record_access": rec_access
    }


@app.route("/api/login", methods=["POST"])
def login():
    data = request.json or {}
    username = data.get("username", "").strip()
    password = data.get("password", "")

    if not username or not password:
        return jsonify({"error": "Username and password required"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM users WHERE username = ? AND is_active = 1", (username,))
        user = cursor.fetchone()

        if not user or not check_password_hash(user["password_hash"], password):
            return jsonify({"error": "Invalid username or password"}), 401

        payload = _serialize_user_payload(user)
        session["user_id"] = payload["id"]
        session["name"] = payload["name"]
        session["username"] = payload["username"]
        session["role"] = payload["role"]
        session["permissions"] = payload["permissions"]
        session["is_super_admin"] = payload["is_super_admin"]
        session["theme_preference"] = payload["theme_preference"]

        return jsonify({"message": "Login successful", "user": payload})


@app.route("/api/logout", methods=["POST"])
def logout():
    session.clear()
    return jsonify({"message": "Logged out successfully"})


@app.route("/api/me", methods=["GET"])
def me():
    if "user_id" not in session:
        return jsonify({"authenticated": False}), 200

    user_id = session.get("user_id")
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info(users)")
        u_cols = [r[1] for r in cursor.fetchall()]
        if "theme_preference" not in u_cols:
            cursor.execute("ALTER TABLE users ADD COLUMN theme_preference TEXT DEFAULT 'light'")
            conn.commit()
        cursor.execute("SELECT id, name, username, role, is_active, permissions, theme_preference, staff_type, record_access FROM users WHERE id = ?", (user_id,))
        u = cursor.fetchone()
        if not u or not u["is_active"]:
            session.clear()
            return jsonify({"authenticated": False}), 200

        payload = _serialize_user_payload(u)
        session["name"] = payload["name"]
        session["username"] = payload["username"]
        session["role"] = payload["role"]
        session["permissions"] = payload["permissions"]
        session["is_super_admin"] = payload["is_super_admin"]
        session["theme_preference"] = payload["theme_preference"]

        return jsonify({"authenticated": True, "user": payload})


@app.route("/api/me/theme", methods=["POST"])
@login_required
def update_user_theme():
    data = request.json or {}
    theme = str(data.get("theme", "light")).strip().lower()
    if theme not in ["light", "dark"]:
        theme = "light"
    user_id = session.get("user_id")
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("PRAGMA table_info(users)")
        u_cols = [r[1] for r in cursor.fetchall()]
        if "theme_preference" not in u_cols:
            cursor.execute("ALTER TABLE users ADD COLUMN theme_preference TEXT DEFAULT 'light'")
        cursor.execute("UPDATE users SET theme_preference = ? WHERE id = ?", (theme, user_id))
        conn.commit()
    session["theme_preference"] = theme
    return jsonify({"success": True, "theme": theme})


@app.route("/api/sync/version", methods=["GET"])
def get_sync_version():
    """Ultra-fast endpoint returning current database version so clients auto-synchronize in real time."""
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT version, last_updated FROM app_sync WHERE id = 1")
        row = cursor.fetchone()
        if not row:
            cursor.execute("INSERT OR IGNORE INTO app_sync (id, version, last_updated) VALUES (1, 1, CURRENT_TIMESTAMP)")
            conn.commit()
            return jsonify({"version": 1, "last_updated": ""})
        return jsonify({
            "version": row["version"],
            "last_updated": row["last_updated"]
        })


# -------------------------------------------------------------
# SHARED PHOTO, BLOCKLIST & BULK DELETE HELPERS
# -------------------------------------------------------------
def normalize_phone_digits(phone):
    digits = "".join(c for c in str(phone or "") if c.isdigit())
    return digits[-10:] if len(digits) >= 10 else digits


def normalize_photo_data_url(raw_photo):
    """Validate optional compressed base64 image data URL or empty clear string."""
    if raw_photo is None:
        return None, None
    val = str(raw_photo).strip()
    if val == "":
        return "", None
    if not re.match(r"^data:image/(jpeg|jpg|png|webp);base64,[A-Za-z0-9+/=\r\n]+$", val, flags=re.IGNORECASE):
        return None, "Invalid student photo format. Please upload a JPG, PNG, or WebP image."
    if len(val) > 450000:
        return None, "Student photo is too large. Please choose a smaller image (under 300 KB)."
    return val, None


def attach_photo_meta(row_dict, is_exam=False):
    """Strip heavy base64 photo string from list rows and expose lightweight has_photo + photo_url."""
    photo_val = row_dict.pop("photo", "") or ""
    version_tag = quote(str(row_dict.get("updated_at") or row_dict.get("last_call_at") or ""))
    if is_exam:
        lead_has_photo = bool(row_dict.pop("lead_has_photo", 0))
        has_p = bool(photo_val) or lead_has_photo
        row_dict["has_photo"] = has_p
        row_dict["photo_url"] = f"/api/exam-photo/{row_dict['id']}?v={version_tag}" if has_p else ""
    else:
        has_p = bool(photo_val)
        row_dict["has_photo"] = has_p
        row_dict["photo_url"] = f"/api/student-photo/{row_dict['id']}?v={version_tag}" if has_p else ""
    return row_dict


def _serve_data_url_image(data_url):
    if not data_url:
        return jsonify({"error": "No photo"}), 404
    m = re.match(r"^data:(image/[a-zA-Z0-9.+-]+);base64,(.+)$", data_url.strip(), flags=re.DOTALL)
    if not m:
        return jsonify({"error": "Invalid photo data"}), 404
    try:
        raw_bytes = base64.b64decode(m.group(2))
    except Exception:
        return jsonify({"error": "Corrupt photo data"}), 404
    resp = make_response(raw_bytes)
    resp.headers["Content-Type"] = m.group(1).lower()
    resp.headers["Cache-Control"] = "private, max-age=300"
    return resp


def add_to_deleted_blocklist(cursor, rows, deleted_by=""):
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for r in rows:
        lid = r["id"]
        rtype = r["record_type"] or "admitted"
        name = (r["name"] or "").strip()
        phone_norm = normalize_phone_digits(r["phone"] or "")
        alt_norm = normalize_phone_digits(r["alt_phone"] or "")
        code = (r["learner_code"] or "").strip()
        course = (r["course"] or "").strip()

        cursor.execute(
            "SELECT id FROM deleted_records_blocklist WHERE (lead_id = ?) OR (phone = ? AND LOWER(name) = LOWER(?)) LIMIT 1",
            (lid, phone_norm, name)
        )
        if not cursor.fetchone():
            cursor.execute("""
                INSERT INTO deleted_records_blocklist (lead_id, record_type, name, phone, alt_phone, learner_code, course, deleted_by, deleted_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (lid, rtype, name, phone_norm, alt_norm, code, course, deleted_by or "", now_str))


def remove_from_deleted_blocklist(cursor, rows):
    for r in rows:
        lid = r["id"]
        name = (r["name"] or "").strip()
        phone_norm = normalize_phone_digits(r["phone"] or "")
        code = (r["learner_code"] or "").strip()
        cursor.execute("DELETE FROM deleted_records_blocklist WHERE lead_id = ?", (lid,))
        if phone_norm and name:
            cursor.execute("DELETE FROM deleted_records_blocklist WHERE phone = ? AND LOWER(name) = LOWER(?)", (phone_norm, name))
        if code:
            cursor.execute("DELETE FROM deleted_records_blocklist WHERE LOWER(TRIM(learner_code)) = LOWER(?)", (code,))


def is_record_in_blocklist(cursor, name="", phone="", learner_code="", course="", record_type=None):
    name_clean = (name or "").strip()
    phone_norm = normalize_phone_digits(phone)
    code_clean = (learner_code or "").strip()
    course_clean = (course or "").strip()
    type_clause = " AND record_type = ?" if record_type else ""
    type_params = [record_type] if record_type else []

    if code_clean:
        cursor.execute(f"""
            SELECT 1 FROM deleted_records_blocklist
            WHERE LOWER(TRIM(learner_code)) = LOWER(?)
              AND (LOWER(TRIM(COALESCE(course, ''))) = LOWER(?) OR TRIM(COALESCE(course, '')) = '' OR ? = '')
              {type_clause}
            LIMIT 1
        """, [code_clean, course_clean, course_clean] + type_params)
        if cursor.fetchone():
            return True
        if record_type != "certificate":
            cursor.execute("""
                SELECT 1 FROM leads
                WHERE is_deleted = 1 AND LOWER(TRIM(COALESCE(learner_code, ''))) = LOWER(?)
                  AND (LOWER(TRIM(COALESCE(course, ''))) = LOWER(?) OR TRIM(COALESCE(course, '')) = '' OR ? = '')
                LIMIT 1
            """, (code_clean, course_clean, course_clean))
            if cursor.fetchone():
                return True

    if phone_norm and name_clean:
        like_suffix = f"%{phone_norm}"
        cursor.execute(f"""
            SELECT 1 FROM deleted_records_blocklist
            WHERE phone = ? AND LOWER(TRIM(name)) = LOWER(?) {type_clause}
            LIMIT 1
        """, [phone_norm, name_clean] + type_params)
        if cursor.fetchone():
            return True
        if record_type != "certificate":
            cursor.execute("""
                SELECT 1 FROM leads
                WHERE is_deleted = 1 AND (phone = ? OR phone LIKE ?) AND LOWER(TRIM(name)) = LOWER(?)
                LIMIT 1
            """, (phone_norm, like_suffix, name_clean))
            if cursor.fetchone():
                return True

    return False


def excel_serial_or_date_str(val):
    """Normalize dates/numbers imported from Excel or CSV without trailing .0."""
    if val is None:
        return ""
    if isinstance(val, (datetime, date)):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    if re.match(r"^\d{5}(\.0+)?$", s):
        days = int(float(s))
        if 30000 <= days <= 60000:
            from datetime import timedelta
            return (date(1899, 12, 30) + timedelta(days=days)).isoformat()
    if s.endswith(".0") and s[:-2].isdigit():
        return s[:-2]
    return s


def parse_spreadsheet_sheets(file_obj, filename, read_all_sheets=True):
    """Parse CSV or multi-sheet XLSX using openpyxl when available or stdlib zipfile XML fallback."""
    lower = (filename or "").lower()
    sheets_out = []

    if lower.endswith(".csv"):
        stream = io.StringIO(file_obj.stream.read().decode("utf-8", errors="ignore"))
        rows = [[excel_serial_or_date_str(c) for c in row] for row in csv.reader(stream) if row and any(row)]
        sheets_out.append(("CSV", rows))
        return sheets_out

    raw_bytes = file_obj.stream.read()
    if HAS_OPENPYXL and (lower.endswith(".xlsx") or lower.endswith(".xlsm")):
        wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), data_only=True)
        target_names = wb.sheetnames if read_all_sheets else [wb.sheetnames[0]]
        for sname in target_names:
            ws = wb[sname]
            rows = []
            for r in ws.iter_rows(values_only=True):
                if r and any(r):
                    rows.append([excel_serial_or_date_str(c) for c in r])
            sheets_out.append((sname, rows))
        return sheets_out

    if lower.endswith(".xlsx") or lower.endswith(".xlsm"):
        import zipfile
        import xml.etree.ElementTree as ET
        with zipfile.ZipFile(io.BytesIO(raw_bytes)) as z:
            shared = []
            if "xl/sharedStrings.xml" in z.namelist():
                for si in ET.fromstring(z.read("xl/sharedStrings.xml")).iter():
                    if si.tag.endswith("si"):
                        shared.append("".join(t.text or "" for t in si.iter() if t.tag.endswith("t")))

            def col_to_idx(ref):
                letters = "".join(ch for ch in ref if ch.isalpha())
                res = 0
                for ch in letters:
                    res = res * 26 + (ord(ch.upper()) - ord("A") + 1)
                return res - 1

            xml_sheets = sorted(n for n in z.namelist() if n.startswith("xl/worksheets/sheet") and n.endswith(".xml"))
            if not read_all_sheets:
                xml_sheets = xml_sheets[:1]
            for idx_s, spath in enumerate(xml_sheets, 1):
                root = ET.fromstring(z.read(spath))
                rows = []
                for row_el in root.iter():
                    if row_el.tag.endswith("}row") or row_el.tag == "row":
                        cells = {}
                        max_c = 0
                        for c in row_el:
                            ref = c.attrib.get("r", "")
                            cidx = col_to_idx(ref) if ref else max_c
                            max_c = max(max_c, cidx + 1)
                            t = c.attrib.get("t")
                            v_el = next((ch for ch in c if ch.tag.endswith("v") or ch.tag.endswith("is")), None)
                            if v_el is None:
                                val = ""
                            elif t == "s":
                                val = shared[int(v_el.text)]
                            elif t == "inlineStr":
                                val = "".join(x.text or "" for x in v_el.iter() if x.tag.endswith("t"))
                            else:
                                val = v_el.text or ""
                            cells[cidx] = excel_serial_or_date_str(val)
                        row_list = [cells.get(i, "") for i in range(max_c)]
                        if any(row_list):
                            rows.append(row_list)
                sheets_out.append((f"Sheet{idx_s}", rows))
        return sheets_out

    raise ValueError("Unsupported file format. Upload .xlsx or .csv")


def _clean_int_ids(raw_ids):
    clean = []
    for x in (raw_ids or []):
        try:
            v = int(x)
            if v > 0:
                clean.append(v)
        except (ValueError, TypeError):
            continue
    return sorted(set(clean))


def _chunked_in_delete(cursor, lead_ids, permanent=True, deleted_by="", record_type=None):
    ids = _clean_int_ids(lead_ids)
    if not ids:
        return 0
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_affected = 0
    for i in range(0, len(ids), 400):
        batch = ids[i:i + 400]
        placeholders = ",".join("?" for _ in batch)
        type_clause = " AND record_type = ?" if record_type else ""
        sel_params = list(batch) + ([record_type] if record_type else [])
        cursor.execute(
            f"SELECT id, record_type, name, phone, alt_phone, learner_code, course FROM leads WHERE id IN ({placeholders}){type_clause}",
            sel_params
        )
        rows = cursor.fetchall()
        if not rows:
            continue
        found_ids = [r["id"] for r in rows]
        f_ph = ",".join("?" for _ in found_ids)
        add_to_deleted_blocklist(cursor, rows, deleted_by=deleted_by)
        if permanent:
            cursor.execute(f"DELETE FROM call_logs WHERE lead_id IN ({f_ph})", found_ids)
            cursor.execute(f"DELETE FROM exam_students WHERE student_id IN ({f_ph})", found_ids)
            cursor.execute(f"DELETE FROM leads WHERE id IN ({f_ph})", found_ids)
        else:
            cursor.execute(
                f"UPDATE leads SET is_deleted = 1, deleted_at = ?, updated_at = ? WHERE id IN ({f_ph})",
                [now_str, now_str] + found_ids
            )
        total_affected += len(found_ids)
    return total_affected


@app.route("/api/student-photo/<int:lead_id>", methods=["GET"])
@login_required
def get_student_photo(lead_id):
    with get_db() as conn:
        cursor = conn.cursor()
        scope = get_current_staff_scope(cursor)
        cursor.execute("SELECT record_type, course, batch, photo FROM leads WHERE id = ?", (lead_id,))
        row = cursor.fetchone()
    if not row or not row["photo"]:
        return jsonify({"error": "Photo not found"}), 404
    if not scope["is_unrestricted"]:
        secs = scope["sections"]
        rec_type = (row["record_type"] or "").strip().lower()
        row_dict = dict(row)
        if rec_type == "enquiry":
            if not secs.get("enquiries") or not _record_matches_scope(row_dict, scope, ("course",), None):
                return jsonify({"error": "Access restricted for this record photo."}), 403
        else:
            if (not secs.get("admitted") and not secs.get("fees")) or not _record_matches_scope(row_dict, scope, ("course",), "batch"):
                return jsonify({"error": "Access restricted for this record photo."}), 403
    return _serve_data_url_image(row["photo"])


@app.route("/api/exam-photo/<int:exam_student_id>", methods=["GET"])
@login_required
def get_exam_student_photo(exam_student_id):
    with get_db() as conn:
        cursor = conn.cursor()
        allowed, scope = _staff_section_allowed("exams", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Call for Exams section is hidden for your account."}), 403
        cursor.execute("""
            SELECT es.course, es.batch, es.photo as exam_photo, l.photo as lead_photo
            FROM exam_students es
            LEFT JOIN leads l ON es.student_id = l.id
            WHERE es.id = ?
        """, (exam_student_id,))
        row = cursor.fetchone()
    if not row:
        return jsonify({"error": "Not found"}), 404
    if not scope["is_unrestricted"] and not _record_matches_scope(dict(row), scope, ("course",), "batch"):
        return jsonify({"error": "Access restricted for this student's course or batch."}), 403
    return _serve_data_url_image(row["exam_photo"] or row["lead_photo"])


# -------------------------------------------------------------
# DIRECT API / WEBHOOK (OPTION B)
# -------------------------------------------------------------
@app.route("/api/webhook/lead", methods=["POST"])
def webhook_lead():
    api_key = request.headers.get("X-API-Key") or request.args.get("api_key")
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT value FROM settings WHERE key = 'webhook_api_key'")
        setting_key = cursor.fetchone()

        if not setting_key or api_key != setting_key["value"]:
            return jsonify({"error": "Unauthorized. Invalid X-API-Key header."}), 401

        data = request.json or {}
        name = data.get("name", "").strip()
        father_name = data.get("father_name", "").strip()
        phone = data.get("phone", "").strip()
        alt_phone = data.get("alt_phone", "").strip()
        email = data.get("email", "").strip()
        course = data.get("course", "General Inquiry").strip()
        batch = data.get("batch", "").strip()
        city = data.get("city", "").strip()
        source = data.get("source", "Main Portal API").strip()

        if not name or not phone:
            return jsonify({"error": "Both 'name' and 'phone' are required fields."}), 400

        if is_record_in_blocklist(cursor, name=name, phone=phone, course=course):
            return jsonify({"success": True, "skipped": True, "message": "Student was previously deleted by Admin and will not be re-added."}), 200

        cursor.execute("""
            INSERT INTO leads (name, father_name, phone, alt_phone, email, course, batch, city, source, status)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'NEW')
        """, (name, father_name, phone, alt_phone, email, course, batch, city, source))
        lead_id = cursor.lastrowid
        conn.commit()

        bump_sync_version()

        return jsonify({
            "success": True,
            "message": "Student lead added to shared caller directory",
            "lead_id": lead_id
        }), 201


# -------------------------------------------------------------
# BULK EXCEL (.XLSX) & CSV IMPORT API
# -------------------------------------------------------------
def clean_col(s):
    if s is None:
        return ""
    return str(s).strip().lower().replace(" ", "").replace("_", "").replace("-", "").replace(".", "").replace("/", "")

def clean_val(v):
    if v is None:
        return ""
    s = str(v).strip().strip("`").strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s

def clean_phone(v):
    raw = clean_val(v)
    digits = "".join([c for c in raw if c.isdigit()])
    return digits


@app.route("/api/manager/leads/import", methods=["POST"])
@manager_required
@permission_required("can_import")
def manager_import_leads():
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded. Please select an Excel (.xlsx) or CSV (.csv) file."}), 400

    file = request.files["file"]
    if not file.filename:
        return jsonify({"error": "No selected file."}), 400

    filename = file.filename.lower()
    records = []

    try:
        raw_rows = []

        if filename.endswith(".csv"):
            content = file.stream.read().decode("utf-8", errors="ignore")
            stream = io.StringIO(content)
            reader = csv.reader(stream)
            raw_rows = [row for row in reader if any(row)]

        elif filename.endswith(".xlsx"):
            if not HAS_OPENPYXL:
                return jsonify({"error": "openpyxl is not installed on server to read .xlsx files."}), 500

            wb = openpyxl.load_workbook(file, data_only=True)
            sheet = wb.active
            for r in sheet.iter_rows(values_only=True):
                if any(r):
                    raw_rows.append([str(c) if c is not None else "" for c in r])
        else:
            return jsonify({"error": "Unsupported file format. Please upload .xlsx (Excel) or .csv file."}), 400

        if not raw_rows:
            return jsonify({"error": "The uploaded file is empty."}), 400

        # Scan for the actual header row
        header_idx = -1
        for i, row in enumerate(raw_rows):
            cleaned_row = [clean_col(c) for c in row if c]
            if any(h in cleaned_row for h in ["mobile1", "mobile", "phone", "learnername", "studentname", "name"]):
                header_idx = i
                break

        if header_idx == -1:
            return jsonify({
                "error": "Could not identify header columns. Ensure the file contains columns like 'LearnerName' / 'Name' and 'Mobile1' / 'Phone'."
            }), 400

        header = [clean_col(c) for c in raw_rows[header_idx]]

        # Column mapping
        name_idx = next((i for i, h in enumerate(header) if h in ["learnername", "name", "studentname", "fullname", "nameoncertificate", "candidate"]), -1)
        father_idx = next((i for i, h in enumerate(header) if h in ["fathername", "fatherfullname", "father", "guardianname", "parentname", "fathersname"]), -1)
        phone1_idx = next((i for i, h in enumerate(header) if h in ["mobile1", "phone", "mobile", "contact", "phonenumber", "mobileno", "contactno"]), -1)
        phone2_idx = next((i for i, h in enumerate(header) if h in ["mobile2", "altphone", "parentmobile", "alternatephone", "phone2"]), -1)
        course_idx = next((i for i, h in enumerate(header) if h in ["course", "program", "inquiry", "stream", "trade"]), -1)
        batch_idx = next((i for i, h in enumerate(header) if h in ["batch", "session", "batchname", "admissionbatch"]), -1)
        city_idx = next((i for i, h in enumerate(header) if h in ["cityvillagetown", "city", "location", "district", "town", "village", "suburb"]), -1)
        email_idx = next((i for i, h in enumerate(header) if h in ["emailid", "email", "emailaddress"]), -1)
        code_idx = next((i for i, h in enumerate(header) if h in ["learnercode", "studentcode", "regno", "formnumber"]), -1)

        if phone1_idx == -1 and phone2_idx == -1:
            return jsonify({"error": "No phone/mobile column found in header row."}), 400

        for row in raw_rows[header_idx + 1:]:
            if not any(row):
                continue

            name = clean_val(row[name_idx]) if name_idx != -1 and name_idx < len(row) else ""
            father_name = clean_val(row[father_idx]) if father_idx != -1 and father_idx < len(row) else ""
            p1 = clean_phone(row[phone1_idx]) if phone1_idx != -1 and phone1_idx < len(row) else ""
            p2 = clean_phone(row[phone2_idx]) if phone2_idx != -1 and phone2_idx < len(row) else ""
            course = clean_val(row[course_idx]) if course_idx != -1 and course_idx < len(row) else "General Course"
            batch = clean_val(row[batch_idx]) if batch_idx != -1 and batch_idx < len(row) else ""
            city = clean_val(row[city_idx]) if city_idx != -1 and city_idx < len(row) else ""
            email = clean_val(row[email_idx]) if email_idx != -1 and email_idx < len(row) else ""
            code = clean_val(row[code_idx]) if code_idx != -1 and code_idx < len(row) else ""

            primary_phone = p1 if p1 else p2
            alt_phone = p2 if p1 and p2 != p1 else ""

            if name and primary_phone:
                records.append({
                    "name": name,
                    "father_name": father_name,
                    "phone": primary_phone,
                    "alt_phone": alt_phone,
                    "course": course,
                    "batch": batch,
                    "city": city,
                    "email": email,
                    "learner_code": code
                })

    except Exception as e:
        return jsonify({"error": f"Failed to parse file: {str(e)}"}), 400

    if not records:
        return jsonify({"error": "No valid student records with phone numbers found in the file."}), 400

    # Insert all records into shared database
    with get_db() as conn:
        cursor = conn.cursor()
        imported_count = 0
        skipped_count = 0
        blocked_deleted_count = 0
        seen_in_upload = set()

        for rec in records:
            name_clean = rec["name"].strip()
            phone_clean = rec["phone"].strip()
            code_clean = rec["learner_code"].strip() if rec["learner_code"] else ""
            course_clean = rec["course"].strip() if rec["course"] else ""

            # 1. File-level de-duplication
            dedup_key = f"code:{code_clean}:{course_clean.lower()}" if code_clean else f"phone:{phone_clean}:{name_clean.lower()}:{course_clean.lower()}"
            if dedup_key in seen_in_upload:
                skipped_count += 1
                continue
            seen_in_upload.add(dedup_key)

            # 1b. Never re-import records previously deleted by Admin
            if is_record_in_blocklist(cursor, name=name_clean, phone=phone_clean, learner_code=code_clean, course=course_clean):
                blocked_deleted_count += 1
                continue

            # 2. Database-level de-duplication (active records only; deleted records checked above)
            existing = None
            if code_clean:
                cursor.execute("""
                    SELECT id, father_name, batch, alt_phone FROM leads
                    WHERE learner_code = ? AND (course = ? OR course IS NULL OR course = '')
                      AND (is_deleted = 0 OR is_deleted IS NULL)
                    LIMIT 1
                """, (code_clean, course_clean))
                existing = cursor.fetchone()

            if not existing:
                phone_norm = normalize_phone_digits(phone_clean)
                cursor.execute("""
                    SELECT id, father_name, batch, alt_phone FROM leads
                    WHERE (phone = ? OR phone LIKE ?) AND LOWER(name) = LOWER(?)
                      AND (course = ? OR course IS NULL OR course = '')
                      AND (is_deleted = 0 OR is_deleted IS NULL)
                    LIMIT 1
                """, (phone_clean, f"%{phone_norm}" if phone_norm else phone_clean, name_clean, course_clean))
                existing = cursor.fetchone()

            if existing:
                # Student already exists! Skip inserting duplicate
                skipped_count += 1
                # Optional: Enrich existing record if it was missing father_name, batch, or alt_phone
                ex_id = existing["id"]
                updates = []
                params = []
                if not existing["father_name"] and rec["father_name"]:
                    updates.append("father_name = ?")
                    params.append(rec["father_name"])
                if not existing["batch"] and rec["batch"]:
                    updates.append("batch = ?")
                    params.append(rec["batch"])
                if not existing["alt_phone"] and rec["alt_phone"]:
                    updates.append("alt_phone = ?")
                    params.append(rec["alt_phone"])

                if updates:
                    params.append(ex_id)
                    cursor.execute(f"UPDATE leads SET {', '.join(updates)} WHERE id = ?", params)
            else:
                cursor.execute("""
                    INSERT INTO leads (name, father_name, phone, alt_phone, email, course, batch, learner_code, city, source, status, record_type)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'SOLAR Export', 'NEW', 'admitted')
                """, (rec["name"], rec["father_name"], rec["phone"], rec["alt_phone"], rec["email"], rec["course"], rec["batch"], rec["learner_code"], rec["city"]))
                imported_count += 1

        conn.commit()
        bump_sync_version()

    if imported_count == 0 and (skipped_count > 0 or blocked_deleted_count > 0):
        msg = f"No new students added ({skipped_count} duplicates skipped, {blocked_deleted_count} previously deleted blocked)."
    elif skipped_count > 0 or blocked_deleted_count > 0:
        msg = f"Import complete! {imported_count} new students added ({skipped_count} duplicates, {blocked_deleted_count} previously deleted skipped)."
    else:
        msg = f"Successfully imported {imported_count} student records from {file.filename}!"

    return jsonify({
        "success": True,
        "message": msg,
        "count": imported_count,
        "duplicates_skipped": skipped_count,
        "deleted_blocked": blocked_deleted_count
    })


# -------------------------------------------------------------
# STAFF CALLING APIS (STRICT PRIVACY: ONLY 6 FIELDS RETURNED)
# -------------------------------------------------------------
@app.route("/api/staff/leads", methods=["GET"])
@login_required
def staff_get_leads():
    filter_type = request.args.get("tab", "all")
    course_filter = request.args.get("course", "").strip()
    batch_filter = request.args.get("batch", "").strip()
    search = request.args.get("search", "").strip()
    today_str = date.today().isoformat()

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, scope = _staff_section_allowed("admitted", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Admitted Students section is hidden for your account."}), 403

        where_parts = [
            "(l.record_type = 'admitted' OR l.record_type IS NULL)",
            "(l.is_deleted = 0 OR l.is_deleted IS NULL)",
            "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"
        ]
        params = []
        _append_scope_filters(where_parts, params, scope, ("l.course",), "l.batch")

        if filter_type == "today_followups":
            where_parts.append("l.status = 'FOLLOW_UP' AND DATE(l.next_followup_date) <= ?")
            params.append(today_str)
        elif filter_type == "new":
            where_parts.append("l.status = 'NEW'")
        elif filter_type == "exam_informed":
            where_parts.append("l.status = 'EXAM_INFORMED'")
        elif filter_type == "fee_reminder":
            where_parts.append("l.status = 'FEE_REMINDER'")
        elif filter_type == "completed":
            where_parts.append("l.status IN ('COMPLETED', 'ADMISSION_DONE')")

        if course_filter:
            where_parts.append("l.course = ?")
            params.append(course_filter)

        if batch_filter:
            where_parts.append("l.batch = ?")
            params.append(batch_filter)

        if search:
            where_parts.append("(l.name LIKE ? OR l.father_name LIKE ? OR l.phone LIKE ? OR l.alt_phone LIKE ? OR l.course LIKE ? OR l.batch LIKE ? OR l.city LIKE ?)")
            wildcard = f"%{search}%"
            params.extend([wildcard] * 7)

        query = f"""
            SELECT l.id, l.name, l.father_name, l.phone, l.alt_phone, l.course, l.batch, l.city, l.status, l.next_followup_date, l.last_call_at, l.updated_at,
                   l.photo,
                   (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks,
                   (SELECT COALESCE(u.name, 'Staff') FROM call_logs cl LEFT JOIN users u ON cl.caller_id = u.id WHERE cl.lead_id = l.id ORDER BY cl.id DESC LIMIT 1) as last_caller_name,
                   (SELECT COUNT(*) FROM call_logs WHERE lead_id = l.id) as total_calls
            FROM leads l
            WHERE {' AND '.join(where_parts)}
            ORDER BY CASE WHEN l.status = 'FOLLOW_UP' AND DATE(l.next_followup_date) <= DATE('now') THEN 0 WHEN l.status = 'NEW' THEN 1 ELSE 2 END, l.id DESC
        """
        cursor.execute(query, params)
        rows = cursor.fetchall()
        leads = [attach_photo_meta(dict(r)) for r in rows]

        cursor.execute("SELECT DISTINCT course FROM leads WHERE course IS NOT NULL AND course != '' ORDER BY course ASC")
        courses = [r[0] for r in cursor.fetchall()]
        if not scope["is_unrestricted"] and scope["courses"]:
            allowed_c = {c.lower() for c in scope["courses"]}
            courses = [c for c in courses if c.strip().lower() in allowed_c]

        cursor.execute("SELECT DISTINCT batch FROM leads WHERE batch IS NOT NULL AND batch != ''")
        raw_batches = [r[0] for r in cursor.fetchall()]
        if not scope["is_unrestricted"] and scope["batches"]:
            allowed_b = {b.lower() for b in scope["batches"]}
            raw_batches = [b for b in raw_batches if b.strip().lower() in allowed_b]
        batches = sort_batches(raw_batches)

    return jsonify({
        "leads": leads,
        "available_courses": courses,
        "available_batches": batches
    })


@app.route("/api/staff/lead/<int:lead_id>", methods=["GET"])
@login_required
def staff_get_lead_detail(lead_id):
    with get_db() as conn:
        cursor = conn.cursor()
        allowed, scope = _staff_section_allowed("admitted", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted for this record section."}), 403
        cursor.execute("""
            SELECT id, name, father_name, phone, alt_phone, course, batch, city, status, next_followup_date, updated_at, photo
            FROM leads WHERE id = ? AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'
        """, (lead_id,))
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Lead not found"}), 404
        lead_dict = dict(lead)
        if not _record_matches_scope(lead_dict, scope):
            return jsonify({"error": "Access restricted for this student's course or batch."}), 403

        cursor.execute("""
            SELECT cl.*, COALESCE(u.name, 'Staff') as caller_name
            FROM call_logs cl
            LEFT JOIN users u ON cl.caller_id = u.id
            WHERE cl.lead_id = ?
            ORDER BY cl.id DESC
        """, (lead_id,))
        logs = [dict(r) for r in cursor.fetchall()]

        return jsonify({
            "lead": attach_photo_meta(lead_dict),
            "logs": logs
        })


@app.route("/api/staff/lead/<int:lead_id>/call", methods=["POST"])
@login_required
def staff_log_call(lead_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    user_id = session["user_id"]
    data = request.json or {}
    status = data.get("status", "").strip()
    remarks = data.get("remarks", "").strip()
    next_followup_date = data.get("next_followup_date", None)

    valid_statuses = [
        "NEW", "EXAM_INFORMED", "FEE_REMINDER", "FOLLOW_UP", "COMPLETED",
        "RINGING", "SWITCHED_OFF", "NOT_INTERESTED", "WRONG_NUMBER", "ADMISSION_DONE", "INTERESTED"
    ]
    if status not in valid_statuses:
        return jsonify({"error": "Invalid status."}), 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, scope = _staff_section_allowed("admitted", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted for Admitted Students."}), 403
        cursor.execute(
            "SELECT id, course, batch FROM leads WHERE id = ? AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'",
            (lead_id,)
        )
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Lead not found or pending Admin approval"}), 404
        if not _record_matches_scope(dict(lead), scope):
            return jsonify({"error": "Access restricted for this student's course or batch."}), 403

        cursor.execute("""
            INSERT INTO call_logs (lead_id, caller_id, status, remarks, next_followup_date, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (lead_id, user_id, status, remarks, next_followup_date if status == "FOLLOW_UP" else None, now_str))

        cursor.execute("""
            UPDATE leads
            SET status = ?,
                next_followup_date = ?,
                last_call_at = ?,
                last_caller_id = ?,
                updated_at = ?
            WHERE id = ?
        """, (status, next_followup_date if status == "FOLLOW_UP" else None, now_str, user_id, now_str, lead_id))

        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "message": "Call logged successfully"})


@app.route("/api/staff/stats", methods=["GET"])
@login_required
def staff_stats():
    user_id = session["user_id"]
    today_str = date.today().isoformat()

    with get_db() as conn:
        cursor = conn.cursor()
        scope = get_current_staff_scope(cursor)
        secs = scope["sections"]

        def _scoped_count(base_where, base_params, course_cols=("l.course",), batch_col="l.batch", table_sql="leads l"):
            wp = list(base_where)
            pr = list(base_params)
            _append_scope_filters(wp, pr, scope, course_cols=course_cols, batch_col=batch_col)
            cursor.execute(f"SELECT COUNT(*) FROM {table_sql} WHERE {' AND '.join(wp)}", pr)
            return cursor.fetchone()[0]

        total_shared_leads = (
            _scoped_count(
                ["(l.record_type = 'admitted' OR l.record_type IS NULL)", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [], ("l.course",), "l.batch"
            )
            if (scope["is_unrestricted"] or secs.get("admitted")) else 0
        )

        if scope["is_unrestricted"] or secs.get("enquiries"):
            my_enquiries_total = _scoped_count(
                ["l.record_type = 'enquiry'", "l.assigned_to = ?", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [user_id], ("l.course",), None
            )
            my_admissions_done = _scoped_count(
                ["l.record_type = 'enquiry'", "l.assigned_to = ?", "l.status = 'ADMISSION_DONE'", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [user_id], ("l.course",), None
            )
            my_cancelled = _scoped_count(
                ["l.record_type = 'enquiry'", "l.assigned_to = ?", "l.status = 'CANCELLED'", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [user_id], ("l.course",), None
            )
            my_enquiries_pending = _scoped_count(
                ["l.record_type = 'enquiry'", "l.assigned_to = ?", "l.status NOT IN ('ADMISSION_DONE', 'CANCELLED')", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [user_id], ("l.course",), None
            )
        else:
            my_enquiries_total = 0
            my_admissions_done = 0
            my_cancelled = 0
            my_enquiries_pending = 0

        cursor.execute("SELECT COUNT(*) FROM call_logs WHERE caller_id = ? AND DATE(created_at) = ?", (user_id, today_str))
        my_calls_today = cursor.fetchone()[0]

        if scope["is_unrestricted"] or secs.get("admitted") or secs.get("enquiries"):
            cursor.execute("""
                SELECT COUNT(*) FROM leads
                WHERE assigned_to = ? AND status = 'FOLLOW_UP' AND DATE(next_followup_date) <= ?
                  AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'
            """, (user_id, today_str))
            followups_due = cursor.fetchone()[0]
        else:
            followups_due = 0

        total_fees_pending = (
            _scoped_count(
                ["(l.record_type = 'admitted' OR l.record_type IS NULL)", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'", "l.is_fee_pending = 1"],
                [], ("l.course",), "l.batch"
            )
            if (scope["is_unrestricted"] or secs.get("fees")) else 0
        )

        total_enquiries = (
            _scoped_count(
                ["l.record_type = 'enquiry'", "(l.is_deleted = 0 OR l.is_deleted IS NULL)", "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"],
                [], ("l.course",), None
            )
            if (scope["is_unrestricted"] or secs.get("enquiries")) else 0
        )

        curr_m_code = date.today().strftime("%Y-%m")
        cursor.execute("SELECT is_visible_to_staff FROM exam_month_settings WHERE month_code = ?", (curr_m_code,))
        exam_vis_row = cursor.fetchone()
        exam_visible_to_staff = exam_vis_row["is_visible_to_staff"] if exam_vis_row else 1

        total_exam_students = (
            _scoped_count(
                ["es.month_code = ?", "COALESCE(es.approval_status, 'APPROVED') = 'APPROVED'"],
                [curr_m_code], ("es.course",), "es.batch", table_sql="exam_students es"
            )
            if (exam_visible_to_staff and (scope["is_unrestricted"] or secs.get("exams"))) else 0
        )

        if scope["is_unrestricted"] or secs.get("certificates"):
            total_certificates = _scoped_count(
                ["COALESCE(c.approval_status, 'APPROVED') = 'APPROVED'"],
                [], ("c.course", "c.course_name"), "c.admission_batch", table_sql="certificates c"
            )
            pending_handover_certificates = _scoped_count(
                ["COALESCE(c.approval_status, 'APPROVED') = 'APPROVED'", "c.status = 'ARRIVED'"],
                [], ("c.course", "c.course_name"), "c.admission_batch", table_sql="certificates c"
            )
        else:
            total_certificates = 0
            pending_handover_certificates = 0

        cursor.execute("SELECT COUNT(*) FROM leads WHERE created_by = ? AND approval_status = 'PENDING' AND (is_deleted = 0 OR is_deleted IS NULL)", (user_id,))
        my_p_leads = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM certificates WHERE created_by = ? AND approval_status = 'PENDING'", (user_id,))
        my_p_certs = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM exam_students WHERE created_by = ? AND approval_status = 'PENDING'", (user_id,))
        my_p_exams = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM pending_edit_requests WHERE requested_by = ? AND status = 'PENDING'", (user_id,))
        my_p_edits = cursor.fetchone()[0]

        return jsonify({
            "total_leads": total_shared_leads,
            "total_admitted_leads": total_shared_leads,
            "total_enquiries": total_enquiries,
            "my_enquiries_total": my_enquiries_total,
            "my_admissions_done": my_admissions_done,
            "my_cancelled": my_cancelled,
            "my_enquiries_pending": my_enquiries_pending,
            "calls_today": my_calls_today,
            "followups_due": followups_due,
            "admissions": my_admissions_done,
            "total_fees_pending": total_fees_pending,
            "total_exam_students": total_exam_students,
            "exam_visible_to_staff": exam_visible_to_staff,
            "current_exam_month": curr_m_code,
            "total_certificates": total_certificates,
            "pending_handover_certificates": pending_handover_certificates,
            "my_pending_submissions": my_p_leads + my_p_certs + my_p_exams + my_p_edits,
            "staff_type": scope["staff_type"],
            "staff_type_label": scope["staff_type_label"],
            "record_access": {"sections": secs, "courses": scope["courses"], "batches": scope["batches"]}
        })


# -------------------------------------------------------------
# MANAGER DASHBOARD & ADMIN APIS
# -------------------------------------------------------------
def compute_staff_performance(cursor, today_str=None):
    """Return staff calling and enquiry metrics excluding owner preview accounts."""
    if today_str is None:
        today_str = date.today().isoformat()

    cursor.execute("""
        SELECT u.id, u.name, u.phone, u.is_active, COALESCE(u.staff_type, 'calling') as staff_type,
               (
                   SELECT COUNT(*) FROM call_logs cl
                   WHERE cl.caller_id = u.id AND DATE(cl.created_at) = ?
               ) as calls_today,
               (
                   SELECT COUNT(*) FROM call_logs cl
                   WHERE cl.caller_id = u.id
               ) as total_calls,
               (
                   SELECT MAX(cl.created_at) FROM call_logs cl
                   WHERE cl.caller_id = u.id
               ) as last_call_at,
               (
                   SELECT COUNT(*) FROM leads l
                   WHERE l.record_type = 'enquiry' AND (l.is_deleted = 0 OR l.is_deleted IS NULL) AND COALESCE(l.approval_status, 'APPROVED') = 'APPROVED' AND l.assigned_to = u.id
               ) as enquiries_assigned,
               (
                   SELECT COUNT(*) FROM leads l
                   WHERE l.record_type = 'enquiry' AND (l.is_deleted = 0 OR l.is_deleted IS NULL) AND COALESCE(l.approval_status, 'APPROVED') = 'APPROVED' AND l.assigned_to = u.id AND l.status = 'ADMISSION_DONE'
               ) as admissions_done,
               (
                   SELECT COUNT(*) FROM leads l
                   WHERE l.record_type = 'enquiry' AND (l.is_deleted = 0 OR l.is_deleted IS NULL) AND COALESCE(l.approval_status, 'APPROVED') = 'APPROVED' AND l.assigned_to = u.id AND l.status = 'CANCELLED'
               ) as cancelled_count
        FROM users u
        WHERE u.role = 'staff' AND LOWER(COALESCE(u.username, '')) != 'savita'
        ORDER BY u.id ASC
    """, (today_str,))

    staff_list = []
    for r in cursor.fetchall():
        s = dict(r)
        st = normalize_staff_type(s.get("staff_type"))
        s["staff_type"] = st
        s["staff_type_label"] = STAFF_TYPE_LABELS.get(st, "Calling Staff")
        assigned = s["enquiries_assigned"] or 0
        adm = s["admissions_done"] or 0
        s["conversion_rate"] = round((adm / assigned * 100), 1) if assigned > 0 else 0
        staff_list.append(s)
    return staff_list


@app.route("/api/owner/staff-activity", methods=["GET"])
@login_required
def owner_staff_activity():
    if session.get("role") != "manager" and session.get("username") != "savita":
        return jsonify({"error": "Owner or Manager access required."}), 403

    today_str = date.today().isoformat()
    with get_db() as conn:
        cursor = conn.cursor()
        staff_list = compute_staff_performance(cursor, today_str)
        cursor.execute("SELECT COUNT(*) FROM call_logs WHERE DATE(created_at) = ?", (today_str,))
        calls_today = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM call_logs")
        total_calls = cursor.fetchone()[0]

    return jsonify({
        "success": True,
        "calls_today": calls_today,
        "total_calls": total_calls,
        "total_staff": len(staff_list),
        "staff_performance": staff_list
    })


@app.route("/api/manager/stats", methods=["GET"])
@manager_required
@permission_required("can_view")
def manager_stats():
    today_str = date.today().isoformat()

    with get_db() as conn:
        cursor = conn.cursor()

        # Admitted students pool (published only)
        cursor.execute("SELECT COUNT(*) FROM leads WHERE (record_type = 'admitted' OR record_type IS NULL) AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        total_admitted_students = cursor.fetchone()[0]

        # Inquiries pool (published only)
        cursor.execute("SELECT COUNT(*) FROM leads WHERE record_type = 'enquiry' AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        total_enquiries = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE record_type = 'enquiry' AND status = 'ADMISSION_DONE' AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        enquiries_converted = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE record_type = 'enquiry' AND status = 'CANCELLED' AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        enquiries_cancelled = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE record_type = 'enquiry' AND status NOT IN ('ADMISSION_DONE', 'CANCELLED') AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        enquiries_pending = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE is_deleted = 1")
        total_trash = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM call_logs WHERE DATE(created_at) = ?", (today_str,))
        calls_today = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE status = 'FOLLOW_UP' AND DATE(next_followup_date) <= ? AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (today_str,))
        pending_followups = cursor.fetchone()[0]

        staff_list = compute_staff_performance(cursor, today_str)

        # Fees Pending count
        cursor.execute("SELECT COUNT(*) FROM leads WHERE (record_type = 'admitted' OR record_type IS NULL) AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED' AND is_fee_pending = 1")
        total_fees_pending = cursor.fetchone()[0]

        # Current Month Exam Calling info
        curr_m_code = date.today().strftime("%Y-%m")
        cursor.execute("SELECT is_visible_to_staff FROM exam_month_settings WHERE month_code = ?", (curr_m_code,))
        exam_vis_row = cursor.fetchone()
        exam_visible_to_staff = exam_vis_row["is_visible_to_staff"] if exam_vis_row else 1

        cursor.execute("SELECT COUNT(*) FROM exam_students WHERE month_code = ? AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (curr_m_code,))
        total_exam_students = cursor.fetchone()[0]

        # Certificates & Pending Admin Approvals counts
        cursor.execute("SELECT COUNT(*) FROM certificates WHERE COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        total_certificates = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM certificates WHERE COALESCE(approval_status, 'APPROVED') = 'APPROVED' AND status = 'ARRIVED'")
        pending_handover_certificates = cursor.fetchone()[0]

        cursor.execute("SELECT COUNT(*) FROM leads WHERE approval_status = 'PENDING' AND (is_deleted = 0 OR is_deleted IS NULL)")
        p_leads = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM certificates WHERE approval_status = 'PENDING'")
        p_certs = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM exam_students WHERE approval_status = 'PENDING'")
        p_exams = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM pending_edit_requests WHERE status = 'PENDING'")
        p_edits = cursor.fetchone()[0]
        pending_approvals_count = p_leads + p_certs + p_exams + p_edits

        return jsonify({
            "total_leads": total_admitted_students,
            "total_admitted_students": total_admitted_students,
            "total_enquiries": total_enquiries,
            "enquiries_converted": enquiries_converted,
            "enquiries_cancelled": enquiries_cancelled,
            "enquiries_pending": enquiries_pending,
            "calls_today": calls_today,
            "pending_followups": pending_followups,
            "total_admissions": enquiries_converted,
            "total_trash": total_trash,
            "total_fees_pending": total_fees_pending,
            "total_exam_students": total_exam_students,
            "exam_visible_to_staff": exam_visible_to_staff,
            "current_exam_month": curr_m_code,
            "total_certificates": total_certificates,
            "pending_handover_certificates": pending_handover_certificates,
            "pending_approvals_count": pending_approvals_count,
            "staff_performance": staff_list
        })


@app.route("/api/manager/leads", methods=["GET"])
@manager_required
@permission_required("can_view")
def manager_get_leads():
    status = request.args.get("status")
    course_filter = request.args.get("course", "").strip()
    batch_filter = request.args.get("batch", "").strip()
    search = request.args.get("search", "").strip()

    query = """
        SELECT l.*,
               u.name as last_caller_name,
               (SELECT COUNT(*) FROM call_logs WHERE lead_id = l.id) as total_calls,
               (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks
        FROM leads l
        LEFT JOIN users u ON l.last_caller_id = u.id
        WHERE (l.record_type = 'admitted' OR l.record_type IS NULL)
          AND (l.is_deleted = 0 OR l.is_deleted IS NULL)
          AND COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'
    """
    params = []

    if status and status != "ALL":
        if status == "COMPLETED":
            query += " AND l.status IN ('COMPLETED', 'ADMISSION_DONE')"
        else:
            query += " AND l.status = ?"
            params.append(status)

    if course_filter:
        query += " AND l.course = ?"
        params.append(course_filter)

    if batch_filter:
        query += " AND l.batch = ?"
        params.append(batch_filter)

    if search:
        query += " AND (l.name LIKE ? OR l.father_name LIKE ? OR l.phone LIKE ? OR l.alt_phone LIKE ? OR l.course LIKE ? OR l.batch LIKE ? OR l.city LIKE ? OR l.learner_code LIKE ?)"
        wildcard = f"%{search}%"
        params.extend([wildcard, wildcard, wildcard, wildcard, wildcard, wildcard, wildcard, wildcard])

    query += " ORDER BY l.id DESC"

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute(query, params)
        leads = [attach_photo_meta(dict(r)) for r in cursor.fetchall()]

        cursor.execute("SELECT DISTINCT course FROM leads WHERE course IS NOT NULL AND course != '' AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED' ORDER BY course ASC")
        courses = [r[0] for r in cursor.fetchall()]

        cursor.execute("SELECT DISTINCT batch FROM leads WHERE batch IS NOT NULL AND batch != '' AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'")
        raw_batches = [r[0] for r in cursor.fetchall()]
        batches = sort_batches(raw_batches)

    return jsonify({
        "leads": leads,
        "available_courses": courses,
        "available_batches": batches
    })


def _insert_student_lead(cursor, data, creator_user_id=None, creator_name="", is_admin_direct=True):
    """Shared student insert helper enforcing Admin approval when submitted by staff."""
    name = (data.get("name") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    alt_phone = (data.get("alt_phone") or "").strip()
    email = (data.get("email") or "").strip()
    course = (data.get("course") or "").strip()
    batch = (data.get("batch") or "").strip()
    city = (data.get("city") or "").strip()
    learner_code = (data.get("learner_code") or "").strip()
    photo_clean, photo_err = normalize_photo_data_url(data.get("photo"))
    if photo_err:
        return None, photo_err, 400
    if not name or not phone:
        return None, "Student Name and Phone Number are required", 400

    cursor.execute(
        "SELECT id, approval_status FROM leads WHERE phone = ? AND LOWER(name) = LOWER(?) AND (is_deleted = 0 OR is_deleted IS NULL)",
        (phone, name)
    )
    dup = cursor.fetchone()
    if dup:
        if dup["approval_status"] == "PENDING":
            return None, f"Student '{name}' ({phone}) is already pending Admin approval!", 400
        return None, f"Student '{name}' with phone {phone} already exists in the portal!", 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    app_status = "APPROVED" if is_admin_direct else "PENDING"
    src = "Manual / Manager" if is_admin_direct else f"Staff Request ({creator_name or 'Staff'})"
    approved_by = (creator_name or "Admin") if is_admin_direct else ""
    approved_at = now_str if is_admin_direct else ""

    cursor.execute("""
        INSERT INTO leads (
            name, father_name, phone, alt_phone, email, course, batch, learner_code, city, photo,
            source, status, record_type, approval_status, created_by, created_by_name, approved_by, approved_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'NEW', 'admitted', ?, ?, ?, ?, ?, ?)
    """, (
        name, father_name, phone, alt_phone, email, course, batch, learner_code, city, photo_clean or "",
        src, app_status, creator_user_id, creator_name or "", approved_by, approved_at, now_str
    ))
    return cursor.lastrowid, None, 200


@app.route("/api/manager/leads/create", methods=["POST"])
@manager_required
@permission_required("can_edit")
def manager_create_lead():
    data = request.json or {}
    is_admin = is_real_manager_session()
    with get_db() as conn:
        cursor = conn.cursor()
        lead_id, err, status_code = _insert_student_lead(
            cursor,
            data,
            creator_user_id=session.get("user_id"),
            creator_name=session.get("name") or session.get("username") or "Admin",
            is_admin_direct=is_admin
        )
        if err:
            return jsonify({"error": err}), status_code
        conn.commit()
    bump_sync_version()
    msg = "Lead added to shared directory successfully" if is_admin else "Student record submitted! Waiting for Admin approval before publishing."
    return jsonify({"success": True, "lead_id": lead_id, "pending_approval": not is_admin, "message": msg})


@app.route("/api/staff/leads/request", methods=["POST"])
@login_required
def staff_request_add_lead():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    data = request.json or {}
    is_admin = is_real_manager_session()
    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("admitted", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Admitted Students section is hidden for your account."}), 403
        lead_id, err, status_code = _insert_student_lead(
            cursor,
            data,
            creator_user_id=session.get("user_id"),
            creator_name=session.get("name") or session.get("username") or "Staff",
            is_admin_direct=is_admin
        )
        if err:
            return jsonify({"error": err}), status_code
        conn.commit()
    bump_sync_version()
    msg = "Student added!" if is_admin else "Student record submitted! Admin approval ke baad directory mein publish hoga."
    return jsonify({"success": True, "lead_id": lead_id, "pending_approval": not is_admin, "message": msg})


@app.route("/api/manager/leads/bulk-delete", methods=["POST"])
@manager_required
@permission_required("can_delete")
def manager_bulk_delete_leads():
    data = request.json or {}
    lead_ids = data.get("ids") or []
    permanent = bool(data.get("permanent", True))
    if permanent and not user_has_permission("can_restore"):
        return jsonify({"error": "Permission Denied: Permanent deletion requires restore/delete clearance."}), 403
    if not lead_ids:
        return jsonify({"error": "Please select at least one student to delete."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        count = _chunked_in_delete(
            cursor,
            lead_ids,
            permanent=permanent,
            deleted_by=session.get("username") or "manager"
        )
        conn.commit()
    if count == 0:
        return jsonify({"error": "No matching student records found."}), 404
    bump_sync_version()
    if permanent:
        return jsonify({
            "success": True,
            "deleted_count": count,
            "message": f"{count} student record(s) permanently deleted and blocked from returning!"
        })
    return jsonify({
        "success": True,
        "deleted_count": count,
        "message": f"{count} student record(s) moved to Recycle Bin!"
    })


@app.route("/api/manager/leads/<int:lead_id>/photo", methods=["POST"])
@manager_required
@permission_required("can_edit")
def manager_update_lead_photo(lead_id):
    data = request.json or {}
    photo_clean, photo_err = normalize_photo_data_url(data.get("photo", ""))
    if photo_err:
        return jsonify({"error": photo_err}), 400
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name FROM leads WHERE id = ?", (lead_id,))
        row = cursor.fetchone()
        if not row:
            return jsonify({"error": "Student not found"}), 404
        cursor.execute("UPDATE leads SET photo = ?, updated_at = ? WHERE id = ?", (photo_clean or "", now_str, lead_id))
        conn.commit()
    bump_sync_version()
    msg = f"Photo updated for '{row['name']}'!" if photo_clean else f"Photo removed for '{row['name']}'."
    return jsonify({
        "success": True,
        "has_photo": bool(photo_clean),
        "photo_url": f"/api/student-photo/{lead_id}?v={quote(now_str)}" if photo_clean else "",
        "message": msg
    })


def _apply_lead_edit(cursor, lead_id, data):
    """Validate and apply profile field updates (and optional photo) to a student or enquiry row."""
    name = (data.get("name") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    alt_phone = (data.get("alt_phone") or "").strip()
    course = (data.get("course") or "").strip()
    batch = (data.get("batch") or "").strip()
    city = (data.get("city") or "").strip()
    if not name or not phone:
        return False, "", "Student Name and Primary Phone are required", 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    photo_sql = ""
    params = [name, father_name, phone, alt_phone, course, batch, city]
    if "source" in data:
        photo_sql += ", source = ?"
        params.append((data.get("source") or "").strip())
    if "notes" in data:
        photo_sql += ", notes = ?"
        params.append((data.get("notes") or "").strip())
    if "photo" in data:
        photo_clean, photo_err = normalize_photo_data_url(data.get("photo"))
        if photo_err:
            return False, "", photo_err, 400
        photo_sql += ", photo = ?"
        params.append(photo_clean or "")

    params.extend([now_str, lead_id])
    cursor.execute(f"""
        UPDATE leads
        SET name = ?, father_name = ?, phone = ?, alt_phone = ?, course = ?, batch = ?, city = ?{photo_sql}, updated_at = ?
        WHERE id = ?
    """, params)
    return True, name, None, 200


@app.route("/api/manager/leads/<int:lead_id>", methods=["GET", "POST", "DELETE"])
@manager_required
def manager_manage_lead(lead_id):
    with get_db() as conn:
        cursor = conn.cursor()

        if request.method == "DELETE":
            if not user_has_permission("can_delete"):
                return jsonify({"error": "Permission Denied: You do not have 'can_delete' permission to delete records."}), 403
            cursor.execute("SELECT id, name FROM leads WHERE id = ?", (lead_id,))
            lead = cursor.fetchone()
            if not lead:
                return jsonify({"error": "Student not found"}), 404
            permanent = (request.args.get("permanent", "0").strip() in ("1", "true", "yes")) or bool((request.json or {}).get("permanent"))
            if permanent and not user_has_permission("can_restore"):
                return jsonify({"error": "Permission Denied: Permanent deletion requires restore/delete clearance."}), 403
            _chunked_in_delete(cursor, [lead_id], permanent=permanent, deleted_by=session.get("username") or "manager")
            conn.commit()
            bump_sync_version()
            if permanent:
                return jsonify({"success": True, "message": f"Student '{lead['name']}' permanently deleted and blocked from returning."})
            return jsonify({"success": True, "message": f"Student '{lead['name']}' moved to Recycle Bin (blocked from re-import)."})

        if request.method == "GET":
            cursor.execute("SELECT * FROM leads WHERE id = ?", (lead_id,))
            lead = cursor.fetchone()
            if not lead:
                return jsonify({"error": "Student not found"}), 404
            return jsonify({"lead": attach_photo_meta(dict(lead))})

        if request.method == "POST":
            if not user_has_permission("can_edit"):
                return jsonify({"error": "Permission Denied: You do not have 'can_edit' permission to edit records."}), 403
            ok, name, err_msg, code = _apply_lead_edit(cursor, lead_id, request.json or {})
            if not ok:
                return jsonify({"error": err_msg}), code
            conn.commit()
            bump_sync_version()
            return jsonify({"success": True, "message": f"Student '{name}' details updated successfully!"})


@app.route("/api/manager/staff", methods=["GET", "POST"])
@manager_required
@permission_required("can_manage_users")
def manager_staff():
    with get_db() as conn:
        cursor = conn.cursor()

        if request.method == "POST":
            data = request.json or {}
            name = data.get("name", "").strip()
            username = data.get("username", "").strip()
            password = data.get("password", "").strip()
            phone = data.get("phone", "").strip()
            role = data.get("role", "staff").strip().lower()
            if role not in ("manager", "staff"):
                role = "staff"
            staff_type = normalize_staff_type(data.get("staff_type"))
            rec_access = normalize_record_access(
                data.get("record_access"),
                role=role,
                username=username,
                staff_type=staff_type,
                use_type_defaults=True
            )

            perms_input = data.get("permissions", {})
            if not isinstance(perms_input, dict):
                perms_input = {}
            perms_clean = {k: 1 if perms_input.get(k) in (1, "1", True) else 0 for k in ALL_PERMISSIONS}

            if not name or not username or not password:
                return jsonify({"error": "Name, username, and password are required"}), 400

            cursor.execute("SELECT id FROM users WHERE username = ?", (username,))
            if cursor.fetchone():
                return jsonify({"error": f"Username '{username}' already exists. Choose another one."}), 400

            cursor.execute("""
                INSERT INTO users (name, username, password_hash, role, phone, is_active, permissions, staff_type, record_access)
                VALUES (?, ?, ?, ?, ?, 1, ?, ?, ?)
            """, (
                name, username, generate_password_hash(password), role, phone,
                json.dumps(perms_clean), staff_type, json.dumps(rec_access)
            ))
            staff_id = cursor.lastrowid
            conn.commit()
            bump_sync_version()

            role_label = "Admin" if role == "manager" else STAFF_TYPE_LABELS.get(staff_type, "Staff")
            return jsonify({
                "success": True,
                "message": f"{role_label} account for '{name}' created successfully!",
                "staff_id": staff_id
            }), 201

        cursor.execute("SELECT id, name, username, role, phone, is_active, permissions, COALESCE(staff_type, 'calling') as staff_type, record_access, created_at FROM users ORDER BY id ASC")
        users_list = []
        for r in cursor.fetchall():
            u = dict(r)
            u["permissions"] = get_user_permissions(u["id"], u["username"], u["role"], u.get("permissions"))
            st = normalize_staff_type(u.get("staff_type"))
            u["staff_type"] = st
            u["staff_type_label"] = STAFF_TYPE_LABELS.get(st, "Calling Staff")
            u["record_access"] = normalize_record_access(u.get("record_access"), role=u["role"], username=u["username"], staff_type=st)
            u["is_super_admin"] = (u["username"] == "arsh" or u["id"] == 1)
            users_list.append(u)

        cursor.execute("SELECT id, name, username, COALESCE(staff_type, 'calling') as staff_type FROM users WHERE role = 'staff' AND LOWER(COALESCE(username, '')) != 'savita' AND is_active = 1 ORDER BY name ASC")
        calling_staff = []
        for r in cursor.fetchall():
            sd = dict(r)
            st = normalize_staff_type(sd.get("staff_type"))
            sd["staff_type"] = st
            sd["staff_type_label"] = STAFF_TYPE_LABELS.get(st, "Calling Staff")
            calling_staff.append(sd)

        cursor.execute("""
            SELECT DISTINCT TRIM(course) as c FROM leads WHERE course IS NOT NULL AND TRIM(course) != ''
            UNION SELECT DISTINCT TRIM(course_name) as c FROM certificates WHERE course_name IS NOT NULL AND TRIM(course_name) != ''
            UNION SELECT DISTINCT TRIM(course) as c FROM certificates WHERE course IS NOT NULL AND TRIM(course) != ''
            UNION SELECT DISTINCT TRIM(course) as c FROM exam_students WHERE course IS NOT NULL AND TRIM(course) != ''
            ORDER BY c ASC
        """)
        avail_courses = [r[0] for r in cursor.fetchall() if r[0]]
        cursor.execute("""
            SELECT DISTINCT TRIM(batch) as b FROM leads WHERE batch IS NOT NULL AND TRIM(batch) != ''
            UNION SELECT DISTINCT TRIM(admission_batch) as b FROM certificates WHERE admission_batch IS NOT NULL AND TRIM(admission_batch) != ''
        """)
        avail_batches = sort_batches([r[0] for r in cursor.fetchall() if r[0]])

        return jsonify({
            "staff": users_list,
            "users": users_list,
            "calling_staff": calling_staff,
            "available_courses": avail_courses,
            "available_batches": avail_batches
        })


@app.route("/api/manager/staff/<int:staff_id>/toggle", methods=["POST"])
@manager_required
@permission_required("can_manage_users")
def manager_staff_toggle(staff_id):
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, username, is_active FROM users WHERE id = ?", (staff_id,))
        row = cursor.fetchone()
        if not row:
            return jsonify({"error": "Account not found"}), 404

        if row["username"] == "arsh" or row["id"] == 1:
            return jsonify({"error": "Super Admin account (Arsh) cannot be deactivated!"}), 403

        new_status = 0 if row["is_active"] == 1 else 1
        cursor.execute("UPDATE users SET is_active = ? WHERE id = ?", (new_status, staff_id))
        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "is_active": new_status})


@app.route("/api/manager/staff/<int:staff_id>", methods=["DELETE"])
@manager_required
@permission_required("can_manage_users")
def manager_delete_staff(staff_id):
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name, username FROM users WHERE id = ?", (staff_id,))
        target = cursor.fetchone()
        if not target:
            return jsonify({"error": "Account not found"}), 404

        if target["username"] == "arsh" or target["id"] == 1:
            return jsonify({"error": "Super Admin account (Arsh) cannot be deleted!"}), 403
        if (target["username"] or "").strip().lower() in PERMANENT_CORE_USERNAMES:
            return jsonify({"error": f"Permanent staff account '{target['username']}' cannot be deleted."}), 403

        cursor.execute("DELETE FROM users WHERE id = ?", (staff_id,))
        cursor.execute("UPDATE leads SET assigned_to = NULL WHERE assigned_to = ?", (staff_id,))
        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "message": f"Account '{target['name']}' deleted successfully!"})


@app.route("/api/manager/staff/<int:staff_id>/update", methods=["POST"])
@manager_required
@permission_required("can_manage_users")
def manager_update_staff(staff_id):
    data = request.json or {}
    name = data.get("name", "").strip()
    username = data.get("username", "").strip()
    phone = data.get("phone", "").strip()
    new_password = data.get("password", "").strip()
    is_active = data.get("is_active", 1)
    role = data.get("role")
    perms_input = data.get("permissions")
    raw_staff_type = data.get("staff_type")
    raw_record_access = data.get("record_access")

    if not name or not username:
        return jsonify({"error": "Name and Username are required."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, username, role, permissions, staff_type, record_access FROM users WHERE id = ?", (staff_id,))
        target_user = cursor.fetchone()
        if not target_user:
            return jsonify({"error": "Account not found."}), 404

        is_target_super = (target_user["username"] == "arsh" or target_user["id"] == 1)
        if is_target_super:
            if session.get("username") != "arsh" and session.get("user_id") != 1:
                return jsonify({"error": "Only Super Admin Arsh can edit the primary admin account."}), 403
            is_active = 1
            role = "manager"

        cursor.execute("SELECT id FROM users WHERE username = ? AND id != ?", (username, staff_id))
        if cursor.fetchone():
            return jsonify({"error": f"Username '{username}' is already taken by another user."}), 400

        if is_target_super:
            perms_json = json.dumps(ALL_PERMISSIONS)
        elif perms_input is not None and isinstance(perms_input, dict):
            perms_clean = {k: 1 if perms_input.get(k) in (1, "1", True) else 0 for k in ALL_PERMISSIONS}
            perms_json = json.dumps(perms_clean)
        else:
            perms_json = None

        if role not in ("manager", "staff"):
            role = target_user["role"]

        stype = normalize_staff_type(raw_staff_type if raw_staff_type is not None else target_user["staff_type"])
        rec_access_obj = normalize_record_access(
            raw_record_access if raw_record_access is not None else target_user["record_access"],
            role=role,
            username=username,
            staff_type=stype
        )
        rec_access_json = json.dumps(rec_access_obj)

        update_cols = [
            "name = ?", "username = ?", "phone = ?", "role = ?",
            "is_active = ?", "staff_type = ?", "record_access = ?"
        ]
        update_params = [name, username, phone, role, int(is_active), stype, rec_access_json]
        if perms_json is not None:
            update_cols.append("permissions = ?")
            update_params.append(perms_json)
        if new_password:
            update_cols.append("password_hash = ?")
            update_params.append(generate_password_hash(new_password))
        update_params.append(staff_id)

        cursor.execute(f"UPDATE users SET {', '.join(update_cols)} WHERE id = ?", update_params)
        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "message": f"Account '{name}' details, staff type and record access updated successfully!"})


@app.route("/api/manager/staff/<int:staff_id>/change-password", methods=["POST"])
@manager_required
@permission_required("can_manage_users")
def manager_change_staff_password(staff_id):
    data = request.json or {}
    new_password = data.get("password", "").strip()
    if not new_password:
        return jsonify({"error": "Password cannot be blank."}), 400
    if len(new_password) < 3:
        return jsonify({"error": "Password must be at least 3 characters long."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name, username FROM users WHERE id = ?", (staff_id,))
        target = cursor.fetchone()
        if not target:
            return jsonify({"error": "Account not found."}), 404

        # If target is Super Admin Arsh, only Arsh can change Arsh's password
        if (target["username"] == "arsh" or target["id"] == 1) and session.get("username") != "arsh":
            return jsonify({"error": "Only Super Admin Arsh can change the primary admin password."}), 403

        cursor.execute("UPDATE users SET password_hash = ? WHERE id = ?", (generate_password_hash(new_password), staff_id))
        conn.commit()
        bump_sync_version()

    return jsonify({
        "success": True,
        "message": f"Password for '{target['name']}' (@{target['username']}) successfully updated to '{new_password}'!"
    })


@app.route("/api/manager/profile", methods=["GET", "POST"])
@manager_required
def manager_profile():
    user_id = session["user_id"]
    with get_db() as conn:
        cursor = conn.cursor()

        if request.method == "GET":
            cursor.execute("SELECT id, name, username, phone, role FROM users WHERE id = ?", (user_id,))
            user = cursor.fetchone()
            return jsonify({"user": dict(user)})

        data = request.json or {}
        name = data.get("name", "").strip()
        username = data.get("username", "").strip()
        phone = data.get("phone", "").strip()
        new_password = data.get("password", "").strip()

        if not name or not username:
            return jsonify({"error": "Name and Username are required."}), 400

        cursor.execute("SELECT id FROM users WHERE username = ? AND id != ?", (username, user_id))
        if cursor.fetchone():
            return jsonify({"error": f"Username '{username}' is already in use."}), 400

        if new_password:
            cursor.execute("""
                UPDATE users SET name = ?, username = ?, phone = ?, password_hash = ?
                WHERE id = ?
            """, (name, username, phone, generate_password_hash(new_password), user_id))
        else:
            cursor.execute("""
                UPDATE users SET name = ?, username = ?, phone = ?
                WHERE id = ?
            """, (name, username, phone, user_id))
        conn.commit()

        session["name"] = name
        session["username"] = username

    return jsonify({"success": True, "message": "Admin profile and password updated successfully!"})


# -------------------------------------------------------------
# ENQUIRIES APIS (FRESH PROSPECTIVE STUDENTS / ADMISSION CALLING)
# -------------------------------------------------------------

@app.route("/api/manager/enquiries", methods=["GET"])
@manager_required
@permission_required("can_view")
def manager_get_enquiries():
    staff_filter = request.args.get("staff_id", "").strip()
    status_filter = request.args.get("status", "").strip()
    course_filter = request.args.get("course", "").strip()
    search = request.args.get("search", "").strip()

    query = """
        SELECT l.*,
               u.name as assigned_to_name,
               u.phone as assigned_to_phone,
               (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks,
               (SELECT COALESCE(u2.name, 'Staff') FROM call_logs cl LEFT JOIN users u2 ON cl.caller_id = u2.id WHERE cl.lead_id = l.id ORDER BY cl.id DESC LIMIT 1) as last_caller_name,
               (SELECT COUNT(*) FROM call_logs WHERE lead_id = l.id) as total_calls
        FROM leads l
        LEFT JOIN users u ON l.assigned_to = u.id
        WHERE l.record_type = 'enquiry' AND (l.is_deleted = 0 OR l.is_deleted IS NULL)
          AND COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'
    """
    params = []

    if staff_filter:
        if staff_filter == "unassigned":
            query += " AND l.assigned_to IS NULL"
        else:
            query += " AND l.assigned_to = ?"
            params.append(int(staff_filter))

    if status_filter and status_filter != "ALL":
        query += " AND l.status = ?"
        params.append(status_filter)

    if course_filter:
        query += " AND l.course = ?"
        params.append(course_filter)

    if search:
        query += " AND (l.name LIKE ? OR l.father_name LIKE ? OR l.phone LIKE ? OR l.alt_phone LIKE ? OR l.city LIKE ? OR l.notes LIKE ?)"
        wildcard = f"%{search}%"
        params.extend([wildcard, wildcard, wildcard, wildcard, wildcard, wildcard])

    query += " ORDER BY CASE WHEN l.status = 'NEW' THEN 0 WHEN l.status = 'FOLLOW_UP' THEN 1 WHEN l.status = 'ADMISSION_DONE' THEN 2 ELSE 3 END, l.id DESC"

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute(query, params)
        enquiries = [attach_photo_meta(dict(r)) for r in cursor.fetchall()]

    return jsonify({"enquiries": enquiries})


def _insert_enquiry_record(cursor, data, assigned_to=None, creator_user_id=None, creator_name="", is_admin_direct=True):
    """Shared enquiry creation helper enforcing Admin approval when submitted by staff."""
    name = (data.get("name") or "").strip()
    phone = (data.get("phone") or "").strip()
    alt_phone = (data.get("alt_phone") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    city = (data.get("city") or "").strip()
    course = (data.get("course") or "").strip()
    source = (data.get("source") or "Walk-in Center").strip()
    notes = (data.get("notes") or "").strip()
    photo_clean, photo_err = normalize_photo_data_url(data.get("photo"))
    if photo_err:
        return None, photo_err, 400
    if not name or not phone:
        return None, "Candidate Name and Phone Number are required", 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    app_status = "APPROVED" if is_admin_direct else "PENDING"
    approved_by = (creator_name or "Admin") if is_admin_direct else ""
    approved_at = now_str if is_admin_direct else ""

    cursor.execute("""
        INSERT INTO leads (
            name, father_name, phone, alt_phone, city, course, source, notes, photo,
            status, assigned_to, record_type, approval_status, created_by, created_by_name, approved_by, approved_at, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'NEW', ?, 'enquiry', ?, ?, ?, ?, ?, ?, ?)
    """, (
        name, father_name, phone, alt_phone, city, course, source, notes, photo_clean or "",
        assigned_to, app_status, creator_user_id, creator_name or "", approved_by, approved_at, now_str, now_str
    ))
    return cursor.lastrowid, None, 200


@app.route("/api/manager/enquiries", methods=["POST"])
@manager_required
@permission_required("can_edit")
def manager_create_enquiry():
    data = request.json or {}
    assigned_to = data.get("assigned_to", None)
    if assigned_to == "" or assigned_to is None:
        assigned_to = None
    else:
        try:
            assigned_to = int(assigned_to)
        except (ValueError, TypeError):
            assigned_to = None

    is_admin = is_real_manager_session()
    with get_db() as conn:
        cursor = conn.cursor()
        enquiry_id, err, status_code = _insert_enquiry_record(
            cursor,
            data,
            assigned_to=assigned_to,
            creator_user_id=session.get("user_id"),
            creator_name=session.get("name") or session.get("username") or "Admin",
            is_admin_direct=is_admin
        )
        if err:
            return jsonify({"error": err}), status_code
        conn.commit()
    bump_sync_version()
    msg = "New Admission Inquiry added successfully!" if is_admin else "Inquiry submitted! Waiting for Admin approval before publishing."
    return jsonify({"success": True, "enquiry_id": enquiry_id, "pending_approval": not is_admin, "message": msg})


@app.route("/api/manager/enquiries/bulk-delete", methods=["POST"])
@manager_required
@permission_required("can_delete")
def manager_bulk_delete_enquiries():
    data = request.json or {}
    ids = data.get("ids") or []
    permanent = bool(data.get("permanent", True))
    if permanent and not user_has_permission("can_restore"):
        return jsonify({"error": "Permission Denied: Permanent deletion requires restore/delete clearance."}), 403
    if not ids:
        return jsonify({"error": "Please select at least one inquiry to delete."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        count = _chunked_in_delete(
            cursor,
            ids,
            permanent=permanent,
            deleted_by=session.get("username") or "manager",
            record_type="enquiry"
        )
        conn.commit()
    if count == 0:
        return jsonify({"error": "No matching inquiries found."}), 404
    bump_sync_version()
    return jsonify({
        "success": True,
        "deleted_count": count,
        "message": f"{count} inquiry record(s) {'permanently deleted and blocked from returning' if permanent else 'moved to Recycle Bin'}!"
    })


@app.route("/api/manager/enquiries/<int:enquiry_id>/assign", methods=["POST"])
@manager_required
@permission_required("can_edit")
def manager_assign_enquiry(enquiry_id):
    data = request.json or {}
    assigned_to = data.get("assigned_to")
    if assigned_to == "" or assigned_to is None:
        assigned_to = None
    else:
        try:
            assigned_to = int(assigned_to)
        except (ValueError, TypeError):
            assigned_to = None

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("UPDATE leads SET assigned_to = ?, updated_at = ? WHERE id = ? AND record_type = 'enquiry'",
                       (assigned_to, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), enquiry_id))
        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "message": "Staff assignment updated successfully!"})


@app.route("/api/manager/enquiries/<int:enquiry_id>", methods=["DELETE"])
@manager_required
@permission_required("can_delete")
def manager_delete_enquiry(enquiry_id):
    permanent = (request.args.get("permanent", "0").strip() in ("1", "true", "yes")) or bool((request.json or {}).get("permanent"))
    if permanent and not user_has_permission("can_restore"):
        return jsonify({"error": "Permission Denied: Permanent deletion requires restore/delete clearance."}), 403
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name FROM leads WHERE id = ? AND record_type = 'enquiry'", (enquiry_id,))
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Inquiry not found"}), 404
        _chunked_in_delete(cursor, [enquiry_id], permanent=permanent, deleted_by=session.get("username") or "manager", record_type="enquiry")
        conn.commit()
        bump_sync_version()

    if permanent:
        return jsonify({"success": True, "message": f"Inquiry for '{lead['name']}' permanently deleted and blocked from returning."})
    return jsonify({"success": True, "message": f"Inquiry for '{lead['name']}' moved to Recycle Bin!"})


# -------------------------------------------------------------
# STAFF ENQUIRY APIS (SHARED VISIBILITY: ALL STAFF SEE INQUIRIES)
# -------------------------------------------------------------

@app.route("/api/staff/enquiries", methods=["GET"])
@login_required
def staff_get_enquiries():
    user_id = session["user_id"]
    tab = request.args.get("tab", "all")
    course_filter = request.args.get("course", "").strip()
    search = request.args.get("search", "").strip()
    scope = request.args.get("scope", "all")
    today_str = date.today().isoformat()

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("enquiries", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Enquiries section is hidden for your account."}), 403

        where_parts = [
            "l.record_type = 'enquiry'",
            "(l.is_deleted = 0 OR l.is_deleted IS NULL)",
            "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'"
        ]
        params = []
        _append_scope_filters(where_parts, params, u_scope, ("l.course",), None)

        if scope == "my":
            where_parts.append("l.assigned_to = ?")
            params.append(user_id)

        if tab == "new":
            where_parts.append("l.status = 'NEW'")
        elif tab == "today_followups":
            where_parts.append("l.status = 'FOLLOW_UP' AND DATE(l.next_followup_date) <= ?")
            params.append(today_str)
        elif tab == "admission_done":
            where_parts.append("l.status = 'ADMISSION_DONE'")
        elif tab == "cancelled":
            where_parts.append("l.status = 'CANCELLED'")

        if course_filter:
            where_parts.append("l.course = ?")
            params.append(course_filter)

        if search:
            where_parts.append("(l.name LIKE ? OR l.father_name LIKE ? OR l.phone LIKE ? OR l.alt_phone LIKE ? OR l.city LIKE ? OR l.notes LIKE ?)")
            wildcard = f"%{search}%"
            params.extend([wildcard, wildcard, wildcard, wildcard, wildcard, wildcard])

        query = f"""
            SELECT l.*,
                   u.name as assigned_staff_name,
                   (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks,
                   (SELECT COUNT(*) FROM call_logs WHERE lead_id = l.id) as total_calls
            FROM leads l
            LEFT JOIN users u ON l.assigned_to = u.id
            WHERE {' AND '.join(where_parts)}
            ORDER BY CASE WHEN l.status = 'NEW' THEN 0 WHEN l.status = 'FOLLOW_UP' AND DATE(l.next_followup_date) <= DATE('now') THEN 1 WHEN l.status = 'FOLLOW_UP' THEN 2 ELSE 3 END, l.id DESC
        """
        cursor.execute(query, params)
        enquiries = [attach_photo_meta(dict(r)) for r in cursor.fetchall()]

    return jsonify({"enquiries": enquiries})


@app.route("/api/staff/enquiries", methods=["POST"])
@login_required
def staff_create_enquiry():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    user_id = session["user_id"]
    data = request.json or {}
    is_admin = is_real_manager_session()

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("enquiries", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Enquiries section is hidden for your account."}), 403
        enquiry_id, err, status_code = _insert_enquiry_record(
            cursor,
            data,
            assigned_to=user_id,
            creator_user_id=user_id,
            creator_name=session.get("name") or session.get("username") or "Staff",
            is_admin_direct=is_admin
        )
        if err:
            return jsonify({"error": err}), status_code
        conn.commit()
    bump_sync_version()
    msg = "Inquiry added to pipeline!" if is_admin else "Inquiry submitted! Waiting for Admin approval before publishing."
    return jsonify({"success": True, "enquiry_id": enquiry_id, "pending_approval": not is_admin, "message": msg})


@app.route("/api/enquiries/<int:enquiry_id>/status", methods=["POST"])
@login_required
def update_enquiry_status(enquiry_id):
    user_id = session["user_id"]
    is_manager = session.get("role") == "manager"
    data = request.json or {}
    status = data.get("status", "").strip().upper()
    remarks = data.get("remarks", "").strip()
    next_followup_date = data.get("next_followup_date", None)
    cancellation_reason = data.get("cancellation_reason", "").strip()

    valid_statuses = ["NEW", "FOLLOW_UP", "ADMISSION_DONE", "CANCELLED", "RINGING", "VISIT_SCHEDULED"]
    if status not in valid_statuses:
        return jsonify({"error": "Invalid enquiry status"}), 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("enquiries", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Enquiries section is hidden for your account."}), 403
        # Verify ownership: manager can edit any; staff can edit their own or unassigned
        if is_manager:
            cursor.execute("SELECT id, name, course FROM leads WHERE id = ? AND record_type = 'enquiry' AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (enquiry_id,))
        else:
            cursor.execute("SELECT id, name, course FROM leads WHERE id = ? AND record_type = 'enquiry' AND COALESCE(approval_status, 'APPROVED') = 'APPROVED' AND (assigned_to = ? OR assigned_to IS NULL)", (enquiry_id, user_id))
        enquiry = cursor.fetchone()
        if not enquiry:
            return jsonify({"error": "Inquiry not found or access denied"}), 404
        if not _record_matches_scope(dict(enquiry), u_scope, course_keys=("course",), batch_key=None):
            return jsonify({"error": "Access restricted for this enquiry course."}), 403

        # Log call
        cursor.execute("""
            INSERT INTO call_logs (lead_id, caller_id, status, remarks, next_followup_date, created_at)
            VALUES (?, ?, ?, ?, ?, ?)
        """, (enquiry_id, user_id, status, remarks or f"Status updated to {status}", next_followup_date if status == "FOLLOW_UP" else None, now_str))

        conversion_date = now_str if status == "ADMISSION_DONE" else None

        cursor.execute("""
            UPDATE leads
            SET status = ?,
                assigned_to = COALESCE(assigned_to, ?),
                cancellation_reason = CASE WHEN ? = 'CANCELLED' THEN ? ELSE cancellation_reason END,
                conversion_date = CASE WHEN ? = 'ADMISSION_DONE' THEN ? ELSE conversion_date END,
                next_followup_date = ?,
                last_call_at = ?,
                last_caller_id = ?,
                updated_at = ?
            WHERE id = ?
        """, (status, user_id, status, cancellation_reason, status, conversion_date,
              next_followup_date if status == "FOLLOW_UP" else None, now_str, user_id, now_str, enquiry_id))
        conn.commit()
        bump_sync_version()

    return jsonify({"success": True, "message": f"Inquiry status updated to {status}!"})


# -------------------------------------------------------------
# RECYCLE BIN / TRASH / RESTORE APIS
# -------------------------------------------------------------

@app.route("/api/manager/trash", methods=["GET"])
@manager_required
@permission_required("can_restore")
def manager_get_trash():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT l.*,
                   u.name as last_caller_name
            FROM leads l
            LEFT JOIN users u ON l.last_caller_id = u.id
            WHERE l.is_deleted = 1
            ORDER BY l.deleted_at DESC, l.id DESC
        """)
        trash_items = [attach_photo_meta(dict(r)) for r in cursor.fetchall()]
        return jsonify({"trash": trash_items, "total_deleted": len(trash_items)})


@app.route("/api/manager/trash/<int:lead_id>/restore", methods=["POST"])
@manager_required
@permission_required("can_restore")
def manager_restore_lead(lead_id):
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name, phone, learner_code, record_type FROM leads WHERE id = ? AND is_deleted = 1", (lead_id,))
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Record not found in Recycle Bin"}), 404

        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute("UPDATE leads SET is_deleted = 0, deleted_at = NULL, updated_at = ? WHERE id = ?", (now_str, lead_id))
        remove_from_deleted_blocklist(cursor, [lead])
        conn.commit()
        bump_sync_version()
        item_type = "Admitted student" if lead["record_type"] == "admitted" else "Inquiry"
        return jsonify({"success": True, "message": f"{item_type} '{lead['name']}' restored successfully!"})


@app.route("/api/manager/trash/restore-all", methods=["POST"])
@manager_required
@permission_required("can_restore")
def manager_restore_all_trash():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name, phone, learner_code FROM leads WHERE is_deleted = 1")
        rows = cursor.fetchall()
        now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute("UPDATE leads SET is_deleted = 0, deleted_at = NULL, updated_at = ? WHERE is_deleted = 1", (now_str,))
        count = cursor.rowcount
        remove_from_deleted_blocklist(cursor, rows)
        conn.commit()
        bump_sync_version()
        return jsonify({"success": True, "message": f"Successfully restored {count} records from Recycle Bin!"})


@app.route("/api/manager/trash/bulk-permanent", methods=["POST"])
@manager_required
@permission_required("can_restore")
def manager_bulk_permanent_delete_trash():
    data = request.json or {}
    ids = _clean_int_ids(data.get("ids") or [])
    if not ids:
        return jsonify({"error": "Select at least one record to permanently delete."}), 400
    with get_db() as conn:
        cursor = conn.cursor()
        placeholders = ",".join("?" for _ in ids)
        cursor.execute(f"SELECT id FROM leads WHERE is_deleted = 1 AND id IN ({placeholders})", ids)
        valid_ids = [r["id"] for r in cursor.fetchall()]
        count = _chunked_in_delete(cursor, valid_ids, permanent=True, deleted_by=session.get("username") or "manager")
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "deleted_count": count, "message": f"{count} record(s) permanently deleted and blocked from returning!"})


@app.route("/api/manager/trash/empty", methods=["DELETE", "POST"])
@manager_required
@permission_required("can_restore")
def manager_empty_trash():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id FROM leads WHERE is_deleted = 1")
        ids = [r["id"] for r in cursor.fetchall()]
        count = _chunked_in_delete(cursor, ids, permanent=True, deleted_by=session.get("username") or "manager")
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "deleted_count": count, "message": f"Recycle Bin emptied! {count} record(s) permanently deleted and blocked from returning."})


@app.route("/api/manager/trash/<int:lead_id>/permanent", methods=["DELETE"])
@manager_required
@permission_required("can_restore")
def manager_permanent_delete_lead(lead_id):
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT id, name FROM leads WHERE id = ? AND is_deleted = 1", (lead_id,))
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Record not found in Recycle Bin"}), 404

        _chunked_in_delete(cursor, [lead_id], permanent=True, deleted_by=session.get("username") or "manager")
        conn.commit()
        bump_sync_version()
        return jsonify({"success": True, "message": f"Record '{lead['name']}' permanently deleted and blocked from returning."})


@app.route("/api/manager/settings", methods=["GET", "POST"])
@manager_required
def manager_settings():
    with get_db() as conn:
        cursor = conn.cursor()

        if request.method == "POST":
            data = request.json or {}
            if "regenerate_key" in data and data["regenerate_key"]:
                new_key = "focus_live_" + secrets.token_hex(12)
                cursor.execute("UPDATE settings SET value = ? WHERE key = 'webhook_api_key'", (new_key,))
            conn.commit()

        cursor.execute("SELECT key, value FROM settings")
        settings_dict = {r["key"]: r["value"] for r in cursor.fetchall()}

        return jsonify({
            "webhook_api_key": settings_dict.get("webhook_api_key"),
            "webhook_url": request.host_url.rstrip("/") + "/api/webhook/lead"
        })


@app.route("/api/manager/export", methods=["GET"])
@manager_required
@permission_required("can_export")
def manager_export_leads():
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT l.id, l.name, l.father_name, l.phone, l.alt_phone, l.course, l.batch, l.learner_code, l.city, l.source,
                   l.status, u.name as last_called_by, l.next_followup_date, l.last_call_at, l.created_at,
                   (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks
            FROM leads l
            LEFT JOIN users u ON l.last_caller_id = u.id
            WHERE (l.is_deleted = 0 OR l.is_deleted IS NULL)
            ORDER BY l.id DESC
        """)
        rows = cursor.fetchall()

    si = io.StringIO()
    cw = csv.writer(si)
    cw.writerow([
        "Lead ID", "Student Name", "Father Name", "Mobile 1", "Mobile 2", "Course", "Batch", "Learner Code", "Address / City",
        "Source", "Status", "Last Called By", "Next Follow-up", "Last Call At", "Created At", "Latest Remarks"
    ])

    for r in rows:
        cw.writerow([
            r["id"], r["name"], r["father_name"] or "", r["phone"], r["alt_phone"] or "", r["course"] or "", r["batch"] or "", r["learner_code"] or "", r["city"] or "",
            r["source"] or "", r["status"], r["last_called_by"] or "Not Called",
            r["next_followup_date"] or "", r["last_call_at"] or "", r["created_at"], r["last_remarks"] or ""
        ])

    output = make_response(si.getvalue())
    output.headers["Content-Disposition"] = f"attachment; filename=focus_institute_students_{date.today().isoformat()}.csv"
    output.headers["Content-type"] = "text/csv"
    return output



# -------------------------------------------------------------
# FEES PENDING CALLING SYSTEM APIS
# -------------------------------------------------------------

@app.route("/api/fees/students", methods=["GET"])
@login_required
def get_fees_students():
    search = request.args.get("search", "").strip()
    is_real_manager = (
        (session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)
        and session.get("username") != "savita"
    )

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("fees", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Fees Pending section is hidden for your account."}), 403

        where_parts = [
            "(l.record_type = 'admitted' OR l.record_type IS NULL)",
            "(l.is_deleted = 0 OR l.is_deleted IS NULL)",
            "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'",
            "l.is_fee_pending = 1"
        ]
        params = []
        _append_scope_filters(where_parts, params, u_scope, ("l.course",), "l.batch")

        if search:
            where_parts.append("""(
                l.name LIKE ? OR l.father_name LIKE ? OR l.phone LIKE ? OR
                l.alt_phone LIKE ? OR l.course LIKE ? OR l.batch LIKE ? OR l.city LIKE ? OR l.learner_code LIKE ?
            )""")
            w = f"%{search}%"
            params.extend([w, w, w, w, w, w, w, w])

        query = f"""
            SELECT l.id, l.name, l.father_name, l.phone, l.alt_phone, l.course, l.batch, l.learner_code, l.city,
                   l.fee_pending_amount, l.fee_due_date, l.fee_remarks, l.is_fee_pending, l.last_call_at, l.updated_at, l.photo,
                   u.name as last_caller_name,
                   (SELECT remarks FROM call_logs WHERE lead_id = l.id ORDER BY id DESC LIMIT 1) as last_remarks,
                   (SELECT COUNT(*) FROM call_logs WHERE lead_id = l.id) as total_calls
            FROM leads l
            LEFT JOIN users u ON l.last_caller_id = u.id
            WHERE {' AND '.join(where_parts)}
            ORDER BY l.updated_at DESC, l.name ASC
        """
        cursor.execute(query, params)
        fetched = cursor.fetchall()

        if is_real_manager:
            rows = [attach_photo_meta(dict(r)) for r in fetched]
        else:
            # Staff gets ONLY Student Name, Phone No, Address, and Course — nothing else
            rows = [
                {
                    "id": r["id"],
                    "name": r["name"],
                    "phone": r["phone"],
                    "alt_phone": r["alt_phone"],
                    "city": r["city"],
                    "course": r["course"],
                }
                for r in fetched
            ]

        cnt_where = [
            "(l.record_type = 'admitted' OR l.record_type IS NULL)",
            "(l.is_deleted = 0 OR l.is_deleted IS NULL)",
            "COALESCE(l.approval_status, 'APPROVED') = 'APPROVED'",
            "l.is_fee_pending = 1"
        ]
        cnt_params = []
        _append_scope_filters(cnt_where, cnt_params, u_scope, ("l.course",), "l.batch")
        cursor.execute(f"SELECT COUNT(*) as cnt FROM leads l WHERE {' AND '.join(cnt_where)}", cnt_params)
        total_pending = cursor.fetchone()["cnt"]

    return jsonify({
        "success": True,
        "students": rows,
        "total_pending": total_pending
    })


@app.route("/api/fees/mark-pending", methods=["POST"])
@login_required
def mark_fee_pending():
    is_real_manager = (
        (session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)
        and session.get("username") != "savita"
    )
    if not is_real_manager:
        return jsonify({"error": "Only Manager can assign or edit pending fees."}), 403

    data = request.json or {}
    lead_id = data.get("lead_id")
    amount = str(data.get("amount", "")).strip()
    due_date = str(data.get("due_date", "")).strip()
    remarks = str(data.get("remarks", "")).strip()

    if not lead_id:
        return jsonify({"error": "Lead ID is required"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE leads
            SET is_fee_pending = 1,
                fee_pending_amount = ?,
                fee_due_date = ?,
                fee_remarks = ?,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (amount, due_date, remarks, lead_id))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": "Student added to Fees Pending list!"})


@app.route("/api/fees/mark-paid", methods=["POST"])
@login_required
def mark_fee_paid():
    is_real_manager = (
        (session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)
        and session.get("username") != "savita"
    )
    if not is_real_manager:
        return jsonify({"error": "Only Manager can mark fees clear."}), 403

    data = request.json or {}
    lead_id = data.get("lead_id")
    remarks = str(data.get("remarks", "Fees Clear")).strip()
    user_id = session.get("user_id")

    if not lead_id:
        return jsonify({"error": "Lead ID is required"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE leads
            SET is_fee_pending = 0,
                fee_remarks = ?,
                last_caller_id = ?,
                last_call_at = CURRENT_TIMESTAMP,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (f"Fees Clear: {remarks}", user_id, lead_id))

        cursor.execute("""
            INSERT INTO call_logs (lead_id, caller_id, status, remarks)
            VALUES (?, ?, 'COMPLETED', ?)
        """, (lead_id, user_id, f"Fees Clear marked: {remarks}"))
        conn.commit()

    bump_sync_version()
    return jsonify({"success": True, "message": "Fees cleared successfully!"})


@app.route("/api/fees/remove", methods=["POST"])
@login_required
def remove_fee_pending():
    is_real_manager = (
        (session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)
        and session.get("username") != "savita"
    )
    if not is_real_manager:
        return jsonify({"error": "Only Manager can delete students from the Fees Pending list."}), 403

    data = request.json or {}
    lead_id = data.get("lead_id")
    if not lead_id:
        return jsonify({"error": "Lead ID is required"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE leads
            SET is_fee_pending = 0,
                fee_pending_amount = '',
                fee_due_date = '',
                fee_remarks = '',
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (lead_id,))
        conn.commit()

    bump_sync_version()
    return jsonify({"success": True, "message": "Student removed from Fees Pending list!"})


@app.route("/api/fees/bulk-remove", methods=["POST"])
@login_required
def bulk_remove_fee_pending():
    is_real_manager = (
        (session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1)
        and session.get("username") != "savita"
    )
    if not is_real_manager:
        return jsonify({"error": "Only Manager can remove students from the Fees Pending list."}), 403

    data = request.json or {}
    ids = _clean_int_ids(data.get("ids") or [])
    if not ids:
        return jsonify({"error": "Please select at least one student."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        count = 0
        for i in range(0, len(ids), 400):
            batch = ids[i:i + 400]
            ph = ",".join("?" for _ in batch)
            cursor.execute(f"""
                UPDATE leads
                SET is_fee_pending = 0,
                    fee_pending_amount = '',
                    fee_due_date = '',
                    fee_remarks = '',
                    updated_at = CURRENT_TIMESTAMP
                WHERE id IN ({ph})
            """, batch)
            count += cursor.rowcount
        conn.commit()

    bump_sync_version()
    return jsonify({"success": True, "removed_count": count, "message": f"Removed {count} student(s) from Fees Pending list!"})


@app.route("/api/fees/log-call", methods=["POST"])
@login_required
def log_fee_call():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    data = request.json or {}
    lead_id = data.get("lead_id")
    status = data.get("status", "FEE_REMINDER").strip()
    remarks = data.get("remarks", "").strip()
    next_followup = data.get("next_followup_date", "")
    user_id = session.get("user_id")

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("fees", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Fees Pending section is hidden for your account."}), 403
        if not lead_id:
            return jsonify({"error": "Lead ID is required"}), 400
        cursor.execute("""
            INSERT INTO call_logs (lead_id, caller_id, status, remarks, next_followup_date)
            VALUES (?, ?, ?, ?, ?)
        """, (lead_id, user_id, status, remarks, next_followup or None))

        cursor.execute("""
            UPDATE leads
            SET last_caller_id = ?,
                last_call_at = CURRENT_TIMESTAMP,
                fee_remarks = ?,
                next_followup_date = ?,
                updated_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (user_id, remarks, next_followup or None, lead_id))
        conn.commit()

    bump_sync_version()
    return jsonify({"success": True, "message": "Fee call remarks saved!"})


# -------------------------------------------------------------
# CALL FOR EXAM (MONTHLY CALLING SYSTEM) APIS
# -------------------------------------------------------------

def get_current_exam_month():
    today = date.today()
    return today.strftime("%Y-%m"), today.strftime("%B %Y")


def format_exam_month_name(month_code, fallback=""):
    try:
        return datetime.strptime(str(month_code).strip(), "%Y-%m").strftime("%B %Y")
    except Exception:
        return fallback or str(month_code)


def default_exam_range_for_month(month_code):
    """Return default 25th-to-28th date range (YYYY-MM-25, YYYY-MM-28) for any YYYY-MM month."""
    mc = str(month_code or "").strip()
    if re.match(r"^\d{4}-\d{2}$", mc):
        return f"{mc}-25", f"{mc}-28"
    curr_mc = date.today().strftime("%Y-%m")
    return f"{curr_mc}-25", f"{curr_mc}-28"


def ensure_exam_month_row(cursor, month_code, month_name=None):
    """Ensure month row exists in exam_month_settings with default 25th-to-28th dates."""
    def_start, def_end = default_exam_range_for_month(month_code)
    m_name = (month_name or format_exam_month_name(month_code)).strip()
    cursor.execute("""
        INSERT INTO exam_month_settings (month_code, month_name, exam_start_date, exam_end_date, is_visible_to_staff, is_active)
        VALUES (?, ?, ?, ?, 1, 1)
        ON CONFLICT(month_code) DO UPDATE SET
            exam_start_date = CASE WHEN exam_month_settings.exam_start_date IS NULL OR exam_month_settings.exam_start_date = '' THEN excluded.exam_start_date ELSE exam_month_settings.exam_start_date END,
            exam_end_date = CASE WHEN exam_month_settings.exam_end_date IS NULL OR exam_month_settings.exam_end_date = '' THEN excluded.exam_end_date ELSE exam_month_settings.exam_end_date END
    """, (month_code, m_name, def_start, def_end))
    return def_start, def_end


def resolve_exam_dates(start_val, end_val, legacy_date="", cursor=None, month_code=None):
    """Normalize start/end exam dates, defaulting each month to 25th -> 28th, and validate end >= start."""
    start_date = (start_val or "").strip()
    end_date = (end_val or "").strip()
    legacy = (legacy_date or "").strip()

    if not start_date and legacy:
        if " to " in legacy:
            parts = [p.strip() for p in legacy.split(" to ", 1)]
            start_date = parts[0]
            if not end_date and len(parts) > 1:
                end_date = parts[1]
        else:
            start_date = legacy

    m_start, m_end = default_exam_range_for_month(month_code)
    if cursor and month_code:
        cursor.execute(
            "SELECT exam_start_date, exam_end_date FROM exam_month_settings WHERE month_code = ?",
            (month_code,)
        )
        mrow = cursor.fetchone()
        if mrow:
            if mrow["exam_start_date"]:
                m_start = mrow["exam_start_date"]
            if mrow["exam_end_date"]:
                m_end = mrow["exam_end_date"]

    if not start_date and not end_date:
        start_date = m_start
        end_date = m_end
    elif not start_date:
        start_date = m_start
    elif not end_date and m_end >= start_date:
        end_date = m_end

    if start_date and end_date and end_date < start_date:
        return None, None, None, "Exam End Date cannot be earlier than Exam Start Date."

    if start_date and end_date and end_date != start_date:
        combined_display = f"{start_date} to {end_date}"
    else:
        combined_display = start_date or end_date or ""

    return start_date, end_date, combined_display, None


@app.route("/api/exams/months", methods=["GET"])
@login_required
def get_exam_months():
    is_admin = session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1
    current_code, current_name = get_current_exam_month()

    with get_db() as conn:
        cursor = conn.cursor()
        if not is_admin:
            allowed, _ = _staff_section_allowed("exams", cursor)
            if not allowed:
                return jsonify({"error": "Access restricted: Call for Exams section is hidden for your account."}), 403

        ensure_exam_month_row(cursor, current_code, current_name)
        conn.commit()

        if is_admin:
            # Admin sees all months ever recorded (current & archive)
            cursor.execute("""
                SELECT s.month_code, s.month_name, s.exam_start_date, s.exam_end_date,
                       s.is_visible_to_staff, s.is_active,
                       (SELECT COUNT(*) FROM exam_students WHERE month_code = s.month_code AND COALESCE(approval_status, 'APPROVED') = 'APPROVED') as total_students,
                       (SELECT COUNT(*) FROM exam_students WHERE month_code = s.month_code AND COALESCE(approval_status, 'APPROVED') = 'APPROVED' AND call_status = 'CONFIRMED') as confirmed_count,
                       (SELECT COUNT(*) FROM exam_students WHERE month_code = s.month_code AND COALESCE(approval_status, 'APPROVED') = 'APPROVED' AND call_status = 'NOT_CALLED') as not_called_count
                FROM exam_month_settings s
                ORDER BY s.month_code DESC
            """)
            months = []
            for r in cursor.fetchall():
                m = dict(r)
                def_s, def_e = default_exam_range_for_month(m["month_code"])
                if not m.get("exam_start_date"):
                    m["exam_start_date"] = def_s
                if not m.get("exam_end_date"):
                    m["exam_end_date"] = def_e
                months.append(m)
            return jsonify({
                "success": True,
                "is_admin": True,
                "current_month": current_code,
                "months": months
            })
        else:
            # Staff ONLY sees current month until the month ends, and only if visible
            cursor.execute("""
                SELECT month_code, month_name, exam_start_date, exam_end_date, is_visible_to_staff
                FROM exam_month_settings
                WHERE month_code = ?
            """, (current_code,))
            row = cursor.fetchone()
            if not row or row["is_visible_to_staff"] == 0:
                return jsonify({
                    "success": True,
                    "is_admin": False,
                    "current_month": current_code,
                    "visible": False,
                    "message": "Exam calling list is currently hidden by Admin or not published."
                })

            def_s, def_e = default_exam_range_for_month(current_code)
            cursor.execute("SELECT COUNT(*) as cnt FROM exam_students WHERE month_code = ? AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (current_code,))
            total = cursor.fetchone()["cnt"]
            return jsonify({
                "success": True,
                "is_admin": False,
                "current_month": current_code,
                "visible": True,
                "months": [{
                    "month_code": current_code,
                    "month_name": row["month_name"] or current_name,
                    "exam_start_date": row["exam_start_date"] or def_s,
                    "exam_end_date": row["exam_end_date"] or def_e,
                    "is_visible_to_staff": 1,
                    "total_students": total
                }]
            })


@app.route("/api/exams/settings/dates", methods=["POST"])
@manager_required
def update_exam_month_dates():
    data = request.json or {}
    curr_code, curr_name = get_current_exam_month()
    month_code = (data.get("month_code") or curr_code).strip()
    month_name = (data.get("month_name") or format_exam_month_name(month_code, curr_name)).strip()

    start_date, end_date, combined_display, err = resolve_exam_dates(
        data.get("exam_start_date"),
        data.get("exam_end_date"),
        data.get("exam_date", "")
    )
    if err:
        return jsonify({"error": err}), 400
    if not start_date:
        return jsonify({"error": "Exam Start Date is required."}), 400

    apply_to_students = bool(data.get("apply_to_students", True))

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO exam_month_settings (month_code, month_name, exam_start_date, exam_end_date)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(month_code) DO UPDATE SET
                exam_start_date = ?,
                exam_end_date = ?,
                updated_at = CURRENT_TIMESTAMP
        """, (month_code, month_name, start_date, end_date, start_date, end_date))

        updated_students = 0
        if apply_to_students:
            cursor.execute("""
                UPDATE exam_students
                SET exam_start_date = ?, exam_end_date = ?, exam_date = ?
                WHERE month_code = ?
            """, (start_date, end_date, combined_display, month_code))
            updated_students = cursor.rowcount

        conn.commit()
    bump_sync_version()
    msg = f"Exam dates saved for {month_name}!"
    if apply_to_students and updated_students > 0:
        msg += f" Updated {updated_students} student records."
    return jsonify({"success": True, "message": msg, "exam_start_date": start_date, "exam_end_date": end_date})


@app.route("/api/exams/settings/visibility", methods=["POST"])
@manager_required
def toggle_exam_visibility():
    data = request.json or {}
    month_code = data.get("month_code", get_current_exam_month()[0])
    is_visible = 1 if data.get("is_visible") else 0

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            INSERT INTO exam_month_settings (month_code, month_name, is_visible_to_staff)
            VALUES (?, ?, ?)
            ON CONFLICT(month_code) DO UPDATE SET is_visible_to_staff = ?, updated_at = CURRENT_TIMESTAMP
        """, (month_code, data.get("month_name", format_exam_month_name(month_code)), is_visible, is_visible))
        conn.commit()
    bump_sync_version()
    status_text = "Visible to Staff" if is_visible else "Hidden from Staff"
    return jsonify({"success": True, "is_visible": is_visible, "message": f"Exam calling list is now {status_text}!"})


@app.route("/api/exams/students", methods=["GET"])
@login_required
def get_exam_students():
    is_admin = session.get("role") == "manager" or session.get("username") == "arsh" or session.get("user_id") == 1
    current_code, current_name = get_current_exam_month()

    requested_month = request.args.get("month", current_code).strip()
    status_filter = request.args.get("status", "").strip()
    search = request.args.get("search", "").strip()

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("exams", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Call for Exam section is hidden for your account."}), 403

        # Permission Enforcement: Staff can ONLY access current active month
        if not is_admin:
            if requested_month != current_code:
                return jsonify({"error": "Staff can only view current month exams. Past exam archives are Admin-only."}), 403

            cursor.execute("SELECT is_visible_to_staff FROM exam_month_settings WHERE month_code = ?", (current_code,))
            st = cursor.fetchone()
            if not st or st["is_visible_to_staff"] == 0:
                return jsonify({
                    "success": True,
                    "visible": False,
                    "students": [],
                    "message": "Exam calling list is currently hidden by Admin."
                })

        where_parts = [
            "es.month_code = ?",
            "COALESCE(es.approval_status, 'APPROVED') = 'APPROVED'"
        ]
        params = [requested_month]
        _append_scope_filters(where_parts, params, u_scope, ("es.course",), "es.batch")

        if status_filter and status_filter != "ALL":
            where_parts.append("es.call_status = ?")
            params.append(status_filter)

        if search:
            where_parts.append("""(
                es.student_name LIKE ? OR es.father_name LIKE ? OR es.phone LIKE ? OR 
                es.alt_phone LIKE ? OR es.course LIKE ? OR es.batch LIKE ? OR es.learner_code LIKE ?
            )""")
            w = f"%{search}%"
            params.extend([w, w, w, w, w, w, w])

        query = f"""
            SELECT es.*,
                   CASE WHEN l.photo IS NOT NULL AND l.photo != '' THEN 1 ELSE 0 END as lead_has_photo
            FROM exam_students es
            LEFT JOIN leads l ON es.student_id = l.id
            WHERE {' AND '.join(where_parts)}
            ORDER BY 
                CASE es.call_status 
                    WHEN 'NOT_CALLED' THEN 0 
                    WHEN 'CALL_BACK' THEN 1 
                    WHEN 'CONFIRMED' THEN 2
                    ELSE 3 
                END ASC, es.student_name ASC
        """
        cursor.execute(query, params)
        students = []
        for r in cursor.fetchall():
            sd = attach_photo_meta(dict(r), is_exam=True)
            if not sd.get("exam_start_date") and sd.get("exam_date"):
                s_dt, e_dt, _, err = resolve_exam_dates("", "", sd.get("exam_date"))
                if not err:
                    sd["exam_start_date"] = s_dt
                    if not sd.get("exam_end_date"):
                        sd["exam_end_date"] = e_dt
            students.append(sd)

        cnt_where = [
            "es.month_code = ?",
            "COALESCE(es.approval_status, 'APPROVED') = 'APPROVED'"
        ]
        cnt_params = [requested_month]
        _append_scope_filters(cnt_where, cnt_params, u_scope, ("es.course",), "es.batch")
        cursor.execute(f"""
            SELECT 
                COUNT(*) as total,
                SUM(CASE WHEN es.call_status = 'NOT_CALLED' THEN 1 ELSE 0 END) as not_called,
                SUM(CASE WHEN es.call_status = 'CONFIRMED' THEN 1 ELSE 0 END) as confirmed,
                SUM(CASE WHEN es.call_status = 'ABSENT' THEN 1 ELSE 0 END) as absent,
                SUM(CASE WHEN es.call_status = 'CALL_BACK' THEN 1 ELSE 0 END) as call_back,
                SUM(CASE WHEN es.call_status = 'FEE_ISSUE' THEN 1 ELSE 0 END) as fee_issue
            FROM exam_students es
            WHERE {' AND '.join(cnt_where)}
        """, cnt_params)
        stats_row = cursor.fetchone()
        stats = {
            "total": stats_row["total"] or 0,
            "not_called": stats_row["not_called"] or 0,
            "confirmed": stats_row["confirmed"] or 0,
            "absent": stats_row["absent"] or 0,
            "call_back": stats_row["call_back"] or 0,
            "fee_issue": stats_row["fee_issue"] or 0
        }

        cursor.execute(
            "SELECT month_name, exam_start_date, exam_end_date, is_visible_to_staff FROM exam_month_settings WHERE month_code = ?",
            (requested_month,)
        )
        vis_row = cursor.fetchone()
        def_start, def_end = default_exam_range_for_month(requested_month)
        is_visible_to_staff = vis_row["is_visible_to_staff"] if vis_row else 1
        month_name = vis_row["month_name"] if vis_row and vis_row["month_name"] else format_exam_month_name(requested_month, current_name)
        month_start = vis_row["exam_start_date"] if vis_row and vis_row["exam_start_date"] else def_start
        month_end = vis_row["exam_end_date"] if vis_row and vis_row["exam_end_date"] else def_end

        for sd in students:
            if not sd.get("exam_start_date"):
                sd["exam_start_date"] = month_start
            if not sd.get("exam_end_date"):
                sd["exam_end_date"] = month_end if month_end >= sd["exam_start_date"] else sd["exam_start_date"]

    return jsonify({
        "success": True,
        "visible": True,
        "month_code": requested_month,
        "month_name": month_name,
        "exam_start_date": month_start,
        "exam_end_date": month_end,
        "is_visible_to_staff": is_visible_to_staff,
        "stats": stats,
        "students": students
    })


@app.route("/api/exams/students/add", methods=["POST"])
@manager_required
def add_exam_student():
    data = request.json or {}
    curr_code, curr_name = get_current_exam_month()
    month_code = (data.get("month_code") or curr_code).strip()
    month_name = (data.get("month_name") or format_exam_month_name(month_code, curr_name)).strip()
    student_name = data.get("student_name", "").strip()
    father_name = data.get("father_name", "").strip()
    phone = data.get("phone", "").strip()
    alt_phone = data.get("alt_phone", "").strip()
    course = data.get("course", "").strip()
    batch = data.get("batch", "").strip()
    learner_code = data.get("learner_code", "").strip()
    student_id = data.get("student_id")
    remarks = data.get("remarks", "").strip()

    if not student_name or not phone:
        return jsonify({"error": "Student Name and Phone Number are required."}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("exams", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Exam Calling section is hidden for your account."}), 403
        ensure_exam_month_row(cursor, month_code, month_name)
        start_date, end_date, combined_display, err = resolve_exam_dates(
            data.get("exam_start_date"),
            data.get("exam_end_date"),
            data.get("exam_date", ""),
            cursor=cursor,
            month_code=month_code
        )
        if err:
            return jsonify({"error": err}), 400

        cursor.execute("""
            INSERT INTO exam_students 
            (month_code, month_name, student_id, student_name, father_name, phone, alt_phone, course, batch, learner_code, exam_date, exam_start_date, exam_end_date, remarks)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (month_code, month_name, student_id, student_name, father_name, phone, alt_phone, course, batch, learner_code, combined_display, start_date, end_date, remarks))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": f"Student '{student_name}' added to {month_name} exam list!"})


def _apply_exam_student_edit(cursor, student_id, data):
    """Validate and apply updates to an existing exam_students row."""
    student_name = (data.get("student_name") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    alt_phone = (data.get("alt_phone") or "").strip()
    course = (data.get("course") or "").strip()
    batch = (data.get("batch") or "").strip()
    learner_code = (data.get("learner_code") or "").strip()
    remarks = (data.get("remarks") or "").strip()

    if not student_name or not phone:
        return False, "", "Student Name and Phone Number are required.", 400

    cursor.execute("SELECT id, month_code FROM exam_students WHERE id = ?", (student_id,))
    row = cursor.fetchone()
    if not row:
        return False, "", "Exam student record not found.", 404

    start_date, end_date, combined_display, err = resolve_exam_dates(
        data.get("exam_start_date"),
        data.get("exam_end_date"),
        data.get("exam_date", ""),
        cursor=cursor,
        month_code=row["month_code"]
    )
    if err:
        return False, "", err, 400

    cursor.execute("""
        UPDATE exam_students
        SET student_name = ?,
            father_name = ?,
            phone = ?,
            alt_phone = ?,
            course = ?,
            batch = ?,
            learner_code = ?,
            exam_date = ?,
            exam_start_date = ?,
            exam_end_date = ?,
            remarks = ?
        WHERE id = ?
    """, (student_name, father_name, phone, alt_phone, course, batch, learner_code, combined_display, start_date, end_date, remarks, student_id))
    return True, student_name, None, 200


@app.route("/api/exams/students/<int:student_id>/update", methods=["POST", "PUT"])
@login_required
def update_exam_student(student_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    data = request.json or {}
    if session.get("role") == "manager" and not user_has_permission("can_edit"):
        return jsonify({"error": "Permission Denied: View-only manager cannot edit records."}), 403

    is_admin = is_real_manager_session()
    with get_db() as conn:
        cursor = conn.cursor()
        if not is_admin:
            allowed, u_scope = _staff_section_allowed("exams", cursor)
            if not allowed:
                return jsonify({"error": "Access restricted: Exam Calling section is hidden for your account."}), 403
            cursor.execute("SELECT course, batch FROM exam_students WHERE id = ?", (student_id,))
            ex_row = cursor.fetchone()
            if ex_row and not _record_matches_scope(dict(ex_row), u_scope):
                return jsonify({"error": "Access restricted for this exam student's course or batch."}), 403
            req_id, err_msg, code = _submit_staff_edit_request(
                cursor, "exam", student_id, data,
                session.get("user_id"), session.get("name") or session.get("username") or "Staff"
            )
            if err_msg:
                return jsonify({"error": err_msg}), code
            conn.commit()
            bump_sync_version()
            return jsonify({
                "success": True,
                "pending_approval": True,
                "request_id": req_id,
                "message": "Exam edit submitted! Changes will apply after Admin approves."
            })

        ok, student_name, err_msg, code = _apply_exam_student_edit(cursor, student_id, data)
        if not ok:
            return jsonify({"error": err_msg}), code
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "pending_approval": False, "message": f"Exam details updated for '{student_name}'!"})


@app.route("/api/exams/students/add-from-leads", methods=["POST"])
@manager_required
def add_exam_student_from_leads():
    data = request.json or {}
    lead_id = data.get("lead_id")
    curr_code, curr_name = get_current_exam_month()
    month_code = (data.get("month_code") or curr_code).strip()
    month_name = (data.get("month_name") or format_exam_month_name(month_code, curr_name)).strip()

    if not lead_id:
        return jsonify({"error": "Lead ID required"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM leads WHERE id = ?", (lead_id,))
        lead = cursor.fetchone()
        if not lead:
            return jsonify({"error": "Student not found"}), 404

        start_date, end_date, combined_display, err = resolve_exam_dates(
            data.get("exam_start_date"),
            data.get("exam_end_date"),
            data.get("exam_date", ""),
            cursor=cursor,
            month_code=month_code
        )
        if err:
            return jsonify({"error": err}), 400

        cursor.execute("SELECT id FROM exam_students WHERE month_code = ? AND (student_id = ? OR phone = ?)", (month_code, lead_id, lead["phone"]))
        if cursor.fetchone():
            return jsonify({"error": f"Student '{lead['name']}' is already in {month_name} exam list!"}), 400

        cursor.execute("""
            INSERT INTO exam_students 
            (month_code, month_name, student_id, student_name, father_name, phone, alt_phone, course, batch, learner_code, exam_date, exam_start_date, exam_end_date)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (month_code, month_name, lead_id, lead["name"], lead["father_name"], lead["phone"], lead["alt_phone"], lead["course"], lead["batch"], lead["learner_code"], combined_display, start_date, end_date))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": f"'{lead['name']}' added to {month_name} exam list!"})


@app.route("/api/exams/students/<int:student_id>/call", methods=["POST"])
@login_required
def log_exam_student_call(student_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    data = request.json or {}
    call_status = data.get("call_status", "").strip()
    remarks = data.get("remarks", "").strip()
    caller_name = session.get("name") or session.get("username") or "Staff"

    valid_statuses = ["NOT_CALLED", "CONFIRMED", "ABSENT", "CALL_BACK", "FEE_ISSUE", "WRONG_NUMBER"]
    if call_status not in valid_statuses:
        return jsonify({"error": "Invalid call status"}), 400

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("exams", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Exam Calling section is hidden for your account."}), 403
        cursor.execute("""
            UPDATE exam_students
            SET call_status = ?,
                remarks = ?,
                last_called_by = ?,
                last_call_at = CURRENT_TIMESTAMP
            WHERE id = ?
        """, (call_status, remarks, caller_name, student_id))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": "Exam call status updated!"})


@app.route("/api/exams/students/<int:student_id>", methods=["DELETE"])
@manager_required
def delete_exam_student(student_id):
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("DELETE FROM exam_students WHERE id = ?", (student_id,))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": "Student removed from exam list."})


@app.route("/api/exams/students/bulk-delete", methods=["POST"])
@manager_required
def bulk_delete_exam_students():
    data = request.json or {}
    ids = _clean_int_ids(data.get("ids") or [])
    if not ids:
        return jsonify({"error": "Please select at least one exam student to delete."}), 400
    with get_db() as conn:
        cursor = conn.cursor()
        count = 0
        for i in range(0, len(ids), 400):
            batch = ids[i:i + 400]
            ph = ",".join("?" for _ in batch)
            cursor.execute(f"DELETE FROM exam_students WHERE id IN ({ph})", batch)
            count += cursor.rowcount
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "deleted_count": count, "message": f"{count} student(s) removed from exam list."})


@app.route("/api/exams/students/import", methods=["POST"])
@manager_required
def import_exam_students():
    curr_code, curr_name = get_current_exam_month()
    month_code = (request.form.get("month_code") or curr_code).strip()
    month_name = (request.form.get("month_name") or format_exam_month_name(month_code, curr_name)).strip()
    default_start = (request.form.get("exam_start_date") or "").strip()
    default_end = (request.form.get("exam_end_date") or "").strip()

    _, _, _, def_err = resolve_exam_dates(default_start, default_end)
    if def_err:
        return jsonify({"error": def_err}), 400

    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400

    file = request.files["file"]
    if not file or file.filename == "":
        return jsonify({"error": "Empty file uploaded"}), 400

    filename = file.filename.lower()
    imported_count = 0
    records = []

    try:
        if filename.endswith(".csv"):
            stream = io.StringIO(file.stream.read().decode("utf-8", errors="ignore"))
            reader = csv.reader(stream)
            headers = [h.strip().lower() for h in next(reader, [])]
            for row in reader:
                if not row or not any(row):
                    continue
                row_dict = {headers[i]: row[i].strip() if i < len(row) else "" for i in range(len(headers))}
                records.append(row_dict)
        elif filename.endswith(".xlsx") or filename.endswith(".xls"):
            import openpyxl
            wb = openpyxl.load_workbook(file.stream, data_only=True)
            sheet = wb.active
            rows = list(sheet.iter_rows(values_only=True))
            if rows:
                headers = [str(h).strip().lower() if h is not None else "" for h in rows[0]]
                for r in rows[1:]:
                    if not r or not any(r):
                        continue
                    row_dict = {headers[i]: str(r[i]).strip() if i < len(r) and r[i] is not None else "" for i in range(len(headers))}
                    records.append(row_dict)

        with get_db() as conn:
            cursor = conn.cursor()
            ensure_exam_month_row(cursor, month_code, month_name)

            for r in records:
                sname = r.get("name") or r.get("student name") or r.get("student") or r.get("learner name") or ""
                fname = r.get("father name") or r.get("father's name") or r.get("father") or ""
                phone = r.get("mobile") or r.get("phone") or r.get("contact") or r.get("mobile 1") or ""
                alt = r.get("alt mobile") or r.get("alt phone") or r.get("mobile 2") or ""
                course = r.get("course") or r.get("course name") or ""
                batch = r.get("batch") or r.get("year") or ""
                lcode = r.get("learner code") or r.get("roll no") or r.get("code") or ""
                row_start = r.get("exam start date") or r.get("start date") or r.get("from date") or default_start
                row_end = r.get("exam end date") or r.get("end date") or r.get("to date") or default_end
                ex_date = r.get("exam date") or r.get("date") or ""

                s_dt, e_dt, comb_dt, row_err = resolve_exam_dates(row_start, row_end, ex_date, cursor=cursor, month_code=month_code)
                if row_err:
                    continue

                phone_clean = re.sub(r"[^0-9]", "", phone)[-10:]
                if not sname or len(phone_clean) < 10:
                    continue

                if is_record_in_blocklist(cursor, name=sname, phone=phone_clean, learner_code=lcode, course=course):
                    continue

                cursor.execute("""
                    INSERT INTO exam_students 
                    (month_code, month_name, student_name, father_name, phone, alt_phone, course, batch, learner_code, exam_date, exam_start_date, exam_end_date)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (month_code, month_name, sname, fname, phone_clean, alt, course, batch, lcode, comb_dt, s_dt, e_dt))
                imported_count += 1
            conn.commit()

        bump_sync_version()
        return jsonify({"success": True, "message": f"Successfully imported {imported_count} exam students for {month_name}!"})
    except Exception as e:
        return jsonify({"error": f"Import failed: {str(e)}"}), 500


@app.route("/api/staff/exams/request", methods=["POST"])
@login_required
def staff_request_exam_student():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    data = request.json or {}
    curr_code, curr_name = get_current_exam_month()
    month_code = (data.get("month_code") or curr_code).strip()
    month_name = (data.get("month_name") or format_exam_month_name(month_code, curr_name)).strip()
    student_name = (data.get("student_name") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    course = (data.get("course") or "").strip()
    learner_code = (data.get("learner_code") or "").strip()
    remarks = (data.get("remarks") or "").strip()
    if not student_name or not phone:
        return jsonify({"error": "Student Name and Phone Number are required."}), 400

    is_admin = is_real_manager_session()
    user_id = session.get("user_id")
    user_name = session.get("name") or session.get("username") or "Staff"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    app_status = "APPROVED" if is_admin else "PENDING"

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("exams", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Exam Calling section is hidden for your account."}), 403
        ensure_exam_month_row(cursor, month_code, month_name)
        s_dt, e_dt, comb_dt, err = resolve_exam_dates(
            data.get("exam_start_date"), data.get("exam_end_date"), data.get("exam_date", ""),
            cursor=cursor, month_code=month_code
        )
        if err:
            return jsonify({"error": err}), 400
        cursor.execute("""
            INSERT INTO exam_students (
                month_code, month_name, student_name, father_name, phone, course, learner_code,
                exam_date, exam_start_date, exam_end_date, remarks,
                approval_status, created_by, created_by_name, approved_by, approved_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            month_code, month_name, student_name, father_name, phone, course, learner_code,
            comb_dt, s_dt, e_dt, remarks,
            app_status, user_id, user_name, user_name if is_admin else "", now_str if is_admin else ""
        ))
        conn.commit()
    bump_sync_version()
    msg = f"Student '{student_name}' added to exam list!" if is_admin else f"Exam request for '{student_name}' submitted! Waiting for Admin approval."
    return jsonify({"success": True, "pending_approval": not is_admin, "message": msg})


# -------------------------------------------------------------
# CERTIFICATES TRACKING & HANDOVER SYSTEM APIS
# -------------------------------------------------------------
def _link_lead_for_cert(cursor, learner_code, student_name, father_name, explicit_student_id=None):
    if explicit_student_id:
        cursor.execute("SELECT id, phone FROM leads WHERE id = ?", (explicit_student_id,))
        row = cursor.fetchone()
        if row:
            return row["id"], row["phone"] or ""
    lc = (learner_code or "").strip()
    if lc:
        cursor.execute("SELECT id, phone FROM leads WHERE LOWER(TRIM(COALESCE(learner_code, ''))) = LOWER(?) LIMIT 1", (lc,))
        row = cursor.fetchone()
        if row:
            return row["id"], row["phone"] or ""
    sn = (student_name or "").strip()
    fn = (father_name or "").strip()
    if sn and fn:
        cursor.execute("SELECT id, phone FROM leads WHERE LOWER(TRIM(name)) = LOWER(?) AND LOWER(TRIM(COALESCE(father_name, ''))) = LOWER(?) LIMIT 1", (sn, fn))
        row = cursor.fetchone()
        if row:
            return row["id"], row["phone"] or ""
    return None, ""


@app.route("/api/certificates", methods=["GET"])
@login_required
def get_certificates():
    status_filter = request.args.get("status", "ALL").strip().upper()
    search = request.args.get("search", "").strip()

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("certificates", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Certificates section is hidden for your account."}), 403

        where_parts = ["COALESCE(c.approval_status, 'APPROVED') = 'APPROVED'"]
        params = []
        _append_scope_filters(where_parts, params, u_scope, ("c.course", "c.course_name"), "c.admission_batch")

        if status_filter in ("ARRIVED", "COLLECTED"):
            where_parts.append("c.status = ?")
            params.append(status_filter)

        if search:
            where_parts.append("""(
                c.student_name LIKE ? OR c.father_name LIKE ? OR c.learner_code LIKE ? OR
                c.course LIKE ? OR c.course_name LIKE ? OR c.admission_batch LIKE ? OR
                c.phone LIKE ? OR l.phone LIKE ? OR c.collected_by_name LIKE ? OR c.collected_by_phone LIKE ?
            )""")
            w = f"%{search}%"
            params.extend([w] * 10)

        query = f"""
            SELECT c.*,
                   COALESCE(NULLIF(c.phone, ''), l.phone, '') as resolved_phone,
                   l.photo as photo,
                   l.updated_at as lead_updated_at
            FROM certificates c
            LEFT JOIN leads l ON c.student_id = l.id
            WHERE {' AND '.join(where_parts)}
            ORDER BY CASE c.status WHEN 'ARRIVED' THEN 0 ELSE 1 END, c.id DESC
        """
        cursor.execute(query, params)
        rows = []
        for r in cursor.fetchall():
            d = dict(r)
            d["phone"] = d.pop("resolved_phone", "") or d.get("phone", "")
            lead_upd = d.pop("lead_updated_at", "")
            raw_photo = d.pop("photo", "") or ""
            d["has_photo"] = bool(raw_photo and d.get("student_id"))
            d["photo_url"] = f"/api/student-photo/{d['student_id']}?v={quote(str(lead_upd or ''))}" if d["has_photo"] else ""
            rows.append(d)

        cnt_where = ["COALESCE(c.approval_status, 'APPROVED') = 'APPROVED'"]
        cnt_params = []
        _append_scope_filters(cnt_where, cnt_params, u_scope, ("c.course", "c.course_name"), "c.admission_batch")
        cursor.execute(f"""
            SELECT COUNT(*) as total,
                   SUM(CASE WHEN c.status = 'ARRIVED' THEN 1 ELSE 0 END) as arrived_count,
                   SUM(CASE WHEN c.status = 'COLLECTED' THEN 1 ELSE 0 END) as collected_count,
                   COALESCE(SUM(CASE WHEN c.status = 'ARRIVED' THEN c.total_certificates ELSE 0 END), 0) as pending_cert_docs
            FROM certificates c
            WHERE {' AND '.join(cnt_where)}
        """, cnt_params)
        st = cursor.fetchone()
        stats = {
            "total": st["total"] or 0,
            "arrived": st["arrived_count"] or 0,
            "collected": st["collected_count"] or 0,
            "pending_cert_docs": st["pending_cert_docs"] or 0
        }

    return jsonify({"success": True, "stats": stats, "certificates": rows})


@app.route("/api/certificates/add", methods=["POST"])
@login_required
def add_certificate():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403

    data = request.json or {}
    learner_code = (data.get("learner_code") or "").strip()
    student_name = (data.get("student_name") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    course = (data.get("course") or "").strip()
    course_name = (data.get("course_name") or "").strip()
    admission_batch = (data.get("admission_batch") or "").strip()
    remarks = (data.get("remarks") or "").strip()
    explicit_student_id = data.get("student_id")
    try:
        total_certs = max(1, int(data.get("total_certificates") or 1))
    except (ValueError, TypeError):
        total_certs = 1

    if not student_name:
        return jsonify({"error": "Student Name is required."}), 400

    is_admin = is_real_manager_session()
    user_id = session.get("user_id")
    user_name = session.get("name") or session.get("username") or "Staff"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    app_status = "APPROVED" if is_admin else "PENDING"

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, _ = _staff_section_allowed("certificates", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Certificates section is hidden for your account."}), 403
        linked_id, linked_phone = _link_lead_for_cert(cursor, learner_code, student_name, father_name, explicit_student_id)
        final_phone = phone or linked_phone

        cursor.execute("""
            INSERT INTO certificates (
                student_id, learner_code, student_name, father_name, phone,
                course, course_name, total_certificates, admission_batch, sheet_source,
                status, remarks, approval_status, created_by, created_by_name, approved_by, approved_at, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'Manual', 'ARRIVED', ?, ?, ?, ?, ?, ?, ?)
        """, (
            linked_id, learner_code, student_name, father_name, final_phone,
            course, course_name, total_certs, admission_batch, remarks,
            app_status, user_id, user_name, user_name if is_admin else "", now_str if is_admin else "", now_str
        ))
        cert_id = cursor.lastrowid
        conn.commit()
    bump_sync_version()
    msg = (
        f"Certificate added for '{student_name}'!"
        if is_admin
        else f"Certificate for '{student_name}' submitted! It will show in the record list after Admin approves it."
    )
    return jsonify({"success": True, "id": cert_id, "pending_approval": not is_admin, "message": msg})


@app.route("/api/certificates/<int:cert_id>/collect", methods=["POST"])
@login_required
def collect_certificate(cert_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403

    data = request.json or {}
    collector_name = (data.get("collected_by_name") or "").strip()
    collector_phone = (data.get("collected_by_phone") or "").strip()
    collected_date = (data.get("collected_date") or date.today().isoformat()).strip()
    remarks = (data.get("remarks") or "").strip()

    if not collector_name:
        return jsonify({"error": "Collector Name (who came to pick up the certificate) is required."}), 400
    digits_only = "".join(c for c in collector_phone if c.isdigit())
    if len(digits_only) < 10:
        return jsonify({"error": "Please enter a valid 10-digit Phone Number of the collector."}), 400

    staff_name = session.get("name") or session.get("username") or "Staff"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    with get_db() as conn:
        cursor = conn.cursor()
        allowed, u_scope = _staff_section_allowed("certificates", cursor)
        if not allowed:
            return jsonify({"error": "Access restricted: Certificates section is hidden for your account."}), 403
        cursor.execute("SELECT id, student_name, approval_status, course, course_name, admission_batch FROM certificates WHERE id = ?", (cert_id,))
        row = cursor.fetchone()
        if not row:
            return jsonify({"error": "Certificate record not found."}), 404
        if not _record_matches_scope(dict(row), u_scope, course_keys=("course", "course_name"), batch_key="admission_batch"):
            return jsonify({"error": "Access restricted for this certificate's course or batch."}), 403
        if (row["approval_status"] or "APPROVED") != "APPROVED":
            return jsonify({"error": "This certificate is pending Admin approval before handover can be logged."}), 400

        cursor.execute("""
            UPDATE certificates
            SET status = 'COLLECTED',
                collected_by_name = ?,
                collected_by_phone = ?,
                collected_date = ?,
                handed_over_by = ?,
                remarks = CASE WHEN ? != '' THEN ? ELSE remarks END,
                updated_at = ?
            WHERE id = ?
        """, (collector_name, collector_phone, collected_date, staff_name, remarks, remarks, now_str, cert_id))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": f"Certificate handover saved for '{row['student_name']}' (Collected by {collector_name})!"})


@app.route("/api/certificates/<int:cert_id>/reset-status", methods=["POST"])
@manager_required
def reset_certificate_status(cert_id):
    if not is_real_manager_session():
        return jsonify({"error": "Only Admin can reset certificate handover status."}), 403
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            UPDATE certificates
            SET status = 'ARRIVED',
                collected_by_name = '',
                collected_by_phone = '',
                collected_date = '',
                handed_over_by = '',
                updated_at = ?
            WHERE id = ?
        """, (now_str, cert_id))
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": "Certificate status reset to Arrived (Pending Collection)."})


def _apply_certificate_edit(cursor, cert_id, data):
    """Validate and apply updates to an existing certificate record."""
    student_name = (data.get("student_name") or "").strip()
    if not student_name:
        return False, "", "Student Name is required.", 400
    cursor.execute("SELECT id FROM certificates WHERE id = ?", (cert_id,))
    if not cursor.fetchone():
        return False, "", "Certificate record not found.", 404
    try:
        total_certs = max(1, int(data.get("total_certificates") or 1))
    except (ValueError, TypeError):
        total_certs = 1
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    learner_code = (data.get("learner_code") or "").strip()
    father_name = (data.get("father_name") or "").strip()
    phone = (data.get("phone") or "").strip()
    course = (data.get("course") or "").strip()
    course_name = (data.get("course_name") or "").strip()
    admission_batch = (data.get("admission_batch") or "").strip()
    remarks = (data.get("remarks") or "").strip()

    linked_id, linked_phone = _link_lead_for_cert(cursor, learner_code, student_name, father_name)
    cursor.execute("""
        UPDATE certificates
        SET student_id = COALESCE(?, student_id),
            learner_code = ?,
            student_name = ?,
            father_name = ?,
            phone = ?,
            course = ?,
            course_name = ?,
            total_certificates = ?,
            admission_batch = ?,
            remarks = ?,
            updated_at = ?
        WHERE id = ?
    """, (
        linked_id, learner_code, student_name, father_name, phone or linked_phone,
        course, course_name, total_certs, admission_batch, remarks, now_str, cert_id
    ))
    return True, student_name, None, 200


@app.route("/api/certificates/<int:cert_id>/update", methods=["POST", "PUT"])
@login_required
def update_certificate(cert_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    if session.get("role") == "manager" and not user_has_permission("can_edit"):
        return jsonify({"error": "Permission Denied: View-only manager cannot edit certificate records."}), 403
    data = request.json or {}
    is_admin = is_real_manager_session()

    with get_db() as conn:
        cursor = conn.cursor()
        if not is_admin:
            req_id, err_msg, code = _submit_staff_edit_request(
                cursor, "certificate", cert_id, data,
                session.get("user_id"), session.get("name") or session.get("username") or "Staff"
            )
            if err_msg:
                return jsonify({"error": err_msg}), code
            conn.commit()
            bump_sync_version()
            return jsonify({
                "success": True,
                "pending_approval": True,
                "request_id": req_id,
                "message": "Certificate edit submitted! Changes will publish after Admin approves."
            })

        ok, student_name, err_msg, code = _apply_certificate_edit(cursor, cert_id, data)
        if not ok:
            return jsonify({"error": err_msg}), code
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "pending_approval": False, "message": f"Certificate updated for '{student_name}'!"})


def _delete_certificates_by_ids(cursor, raw_ids, deleted_by=""):
    ids = _clean_int_ids(raw_ids)
    if not ids:
        return 0
    total = 0
    for i in range(0, len(ids), 400):
        batch = ids[i:i + 400]
        ph = ",".join("?" for _ in batch)
        cursor.execute(f"SELECT id, student_name, phone, learner_code, course_name, course FROM certificates WHERE id IN ({ph})", batch)
        rows = cursor.fetchall()
        if not rows:
            continue
        block_rows = [
            {
                "id": -r["id"],
                "record_type": "certificate",
                "name": r["student_name"] or "",
                "phone": r["phone"] or "",
                "alt_phone": "",
                "learner_code": r["learner_code"] or "",
                "course": r["course_name"] or r["course"] or ""
            }
            for r in rows
        ]
        add_to_deleted_blocklist(cursor, block_rows, deleted_by=deleted_by)
        f_ids = [r["id"] for r in rows]
        f_ph = ",".join("?" for _ in f_ids)
        cursor.execute(f"DELETE FROM certificates WHERE id IN ({f_ph})", f_ids)
        total += len(f_ids)
    return total


@app.route("/api/certificates/<int:cert_id>", methods=["DELETE"])
@manager_required
def delete_certificate(cert_id):
    if not is_real_manager_session():
        return jsonify({"error": "Only Admin can delete certificate records."}), 403
    with get_db() as conn:
        cursor = conn.cursor()
        cnt = _delete_certificates_by_ids(cursor, [cert_id], deleted_by=session.get("username") or "admin")
        if cnt == 0:
            return jsonify({"error": "Certificate record not found."}), 404
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "message": "Certificate deleted permanently (blocked from re-import)."})


@app.route("/api/certificates/bulk-delete", methods=["POST"])
@manager_required
def bulk_delete_certificates():
    if not is_real_manager_session():
        return jsonify({"error": "Only Admin can delete certificate records."}), 403
    ids = (request.json or {}).get("ids") or []
    with get_db() as conn:
        cursor = conn.cursor()
        cnt = _delete_certificates_by_ids(cursor, ids, deleted_by=session.get("username") or "admin")
        if cnt == 0:
            return jsonify({"error": "No certificate records selected."}), 400
        conn.commit()
    bump_sync_version()
    return jsonify({"success": True, "deleted_count": cnt, "message": f"{cnt} certificate record(s) deleted permanently!"})


@app.route("/api/certificates/import", methods=["POST"])
@app.route("/api/manager/certificates/import", methods=["POST"])
@login_required
def import_certificates():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    if session.get("role") == "manager" and not user_has_permission("can_edit"):
        return jsonify({"error": "Permission Denied: View-only manager cannot import certificates."}), 403
    if "file" not in request.files:
        return jsonify({"error": "Please select an Excel (.xlsx) or CSV file."}), 400
    f = request.files["file"]
    if not f or not f.filename:
        return jsonify({"error": "No file selected."}), 400

    is_admin = is_real_manager_session()
    user_id = session.get("user_id")
    user_name = session.get("name") or session.get("username") or "Staff"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    app_status = "APPROVED" if is_admin else "PENDING"

    try:
        sheets = parse_spreadsheet_sheets(f, f.filename, read_all_sheets=True)
        imported = 0
        skipped_dup = 0
        skipped_deleted = 0

        with get_db() as conn:
            cursor = conn.cursor()
            allowed, _ = _staff_section_allowed("certificates", cursor)
            if not allowed:
                return jsonify({"error": "Access restricted: Certificates section is hidden for your account."}), 403
            for sheet_name, rows in sheets:
                if not rows or len(rows) < 2:
                    continue
                header = [clean_col(h) for h in rows[0]]
                code_i = next((i for i, h in enumerate(header) if h in ["learnercode", "rollno", "code", "studentcode"]), 1 if len(header) > 1 else -1)
                name_i = next((i for i, h in enumerate(header) if h in ["studentname", "name", "learnername"]), 2 if len(header) > 2 else -1)
                father_i = next((i for i, h in enumerate(header) if h in ["fathername", "father", "fathersname"]), 3 if len(header) > 3 else -1)
                course_i = next((i for i, h in enumerate(header) if h in ["course", "program"]), 4 if len(header) > 4 else -1)
                cname_i = next((i for i, h in enumerate(header) if h in ["coursename", "certificate", "certificates", "certificatename"]), 5 if len(header) > 5 else -1)
                cnt_i = next((i for i, h in enumerate(header) if "total" in h or "pending" in h or "qty" in h), 6 if len(header) > 6 else -1)
                batch_i = next((i for i, h in enumerate(header) if "batch" in h or "admission" in h), 7 if len(header) > 7 else -1)

                for r in rows[1:]:
                    if not r or not any(r):
                        continue
                    lcode = (r[code_i] if 0 <= code_i < len(r) else "").strip()
                    sname = (r[name_i] if 0 <= name_i < len(r) else "").strip()
                    if not sname:
                        continue
                    fname = (r[father_i] if 0 <= father_i < len(r) else "").strip()
                    course = (r[course_i] if 0 <= course_i < len(r) else "").strip()
                    cname = (r[cname_i] if 0 <= cname_i < len(r) else "").strip()
                    raw_cnt = (r[cnt_i] if 0 <= cnt_i < len(r) else "1").strip()
                    try:
                        total_c = max(1, int(float(raw_cnt))) if raw_cnt else 1
                    except Exception:
                        total_c = 1
                    adm_batch = (r[batch_i] if 0 <= batch_i < len(r) else "").strip()
                    col_by = (r[8] if len(r) > 8 else "").strip()
                    col_dt = (r[9] if len(r) > 9 else "").strip()

                    linked_id, linked_phone = _link_lead_for_cert(cursor, lcode, sname, fname)
                    if is_record_in_blocklist(cursor, name=sname, phone=linked_phone, learner_code=lcode, course=cname or course, record_type="certificate"):
                        skipped_deleted += 1
                        continue

                    # Avoid duplicate insert for same learner_code + student_name + course_name + admission_batch
                    cursor.execute("""
                        SELECT id FROM certificates
                        WHERE LOWER(TRIM(COALESCE(learner_code, ''))) = LOWER(?)
                          AND LOWER(TRIM(student_name)) = LOWER(?)
                          AND LOWER(TRIM(COALESCE(course_name, ''))) = LOWER(?)
                          AND LOWER(TRIM(COALESCE(admission_batch, ''))) = LOWER(?)
                        LIMIT 1
                    """, (lcode, sname, cname, adm_batch))
                    if cursor.fetchone():
                        skipped_dup += 1
                        continue

                    status_val = "COLLECTED" if (col_by or col_dt) else "ARRIVED"
                    cursor.execute("""
                        INSERT INTO certificates (
                            student_id, learner_code, student_name, father_name, phone,
                            course, course_name, total_certificates, admission_batch, sheet_source,
                            status, collected_by_name, collected_date,
                            approval_status, created_by, created_by_name, approved_by, approved_at, updated_at
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        linked_id, lcode, sname, fname, linked_phone,
                        course, cname, total_c, adm_batch, sheet_name,
                        status_val, col_by, col_dt,
                        app_status, user_id, user_name, user_name if is_admin else "", now_str if is_admin else "", now_str
                    ))
                    imported += 1
            conn.commit()
        bump_sync_version()
        msg = (
            f"Imported {imported} certificate record(s)! ({skipped_dup} duplicates, {skipped_deleted} previously deleted skipped)."
            if is_admin
            else f"Uploaded {imported} certificate record(s) for Admin approval! ({skipped_dup} duplicates, {skipped_deleted} deleted skipped)."
        )
        return jsonify({
            "success": True,
            "count": imported,
            "pending_approval": not is_admin,
            "duplicates_skipped": skipped_dup,
            "deleted_blocked": skipped_deleted,
            "message": msg
        })
    except Exception as e:
        return jsonify({"error": f"Certificate import failed: {str(e)}"}), 500


_EDIT_DIFF_FIELDS = {
    "lead": [
        ("name", "Name"), ("father_name", "Father"), ("phone", "Phone"),
        ("alt_phone", "Alt Phone"), ("course", "Course"), ("batch", "Batch"), ("city", "City")
    ],
    "enquiry": [
        ("name", "Name"), ("father_name", "Father"), ("phone", "Phone"),
        ("alt_phone", "Alt Phone"), ("course", "Course"), ("city", "City"),
        ("source", "Source"), ("notes", "Notes")
    ],
    "certificate": [
        ("student_name", "Student"), ("father_name", "Father"), ("learner_code", "Code"),
        ("phone", "Phone"), ("course", "Course"), ("course_name", "Certificate"),
        ("total_certificates", "Qty"), ("admission_batch", "Batch"), ("remarks", "Remarks")
    ],
    "exam": [
        ("student_name", "Student"), ("father_name", "Father"), ("phone", "Phone"),
        ("learner_code", "Code"), ("course", "Course"), ("exam_start_date", "Start"),
        ("exam_end_date", "End"), ("remarks", "Remarks")
    ],
}

_EDIT_LABEL_MAP = {
    "lead": "Student Record",
    "enquiry": "Enquiry",
    "certificate": "Certificate",
    "exam": "Exam Student",
}


def _fetch_target_for_edit(cursor, item_type, target_id):
    if item_type in ("lead", "enquiry"):
        cursor.execute("""
            SELECT * FROM leads
            WHERE id = ? AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'
        """, (target_id,))
        row = cursor.fetchone()
        if not row:
            return None, item_type
        actual_type = "enquiry" if (row["record_type"] or "").lower() == "enquiry" else "lead"
        return dict(row), actual_type
    if item_type == "certificate":
        cursor.execute("SELECT * FROM certificates WHERE id = ? AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (target_id,))
        r = cursor.fetchone()
        return (dict(r) if r else None), "certificate"
    if item_type == "exam":
        cursor.execute("SELECT * FROM exam_students WHERE id = ? AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'", (target_id,))
        r = cursor.fetchone()
        return (dict(r) if r else None), "exam"
    return None, item_type


def _apply_edit_by_type(cursor, item_type, target_id, data):
    if item_type in ("lead", "enquiry"):
        return _apply_lead_edit(cursor, target_id, data)
    if item_type == "certificate":
        return _apply_certificate_edit(cursor, target_id, data)
    if item_type == "exam":
        return _apply_exam_student_edit(cursor, target_id, data)
    return False, "", "Unknown edit type.", 400


def _submit_staff_edit_request(cursor, item_type, target_id, data, user_id, user_name):
    """Validate proposed edits from staff, build field diff, and queue in pending_edit_requests."""
    itype = (item_type or "").strip().lower()
    if itype not in _EDIT_DIFF_FIELDS:
        return None, "Invalid record type for edit.", 400

    existing, itype = _fetch_target_for_edit(cursor, itype, target_id)
    if not existing:
        return None, "Published record not found or already deleted.", 404

    sec_map = {"lead": "admitted", "enquiry": "enquiries", "certificate": "certificates", "exam": "exams"}
    allowed, u_scope = _staff_section_allowed(sec_map[itype], cursor)
    if not allowed:
        return None, f"Access restricted: {_EDIT_LABEL_MAP.get(itype, itype)} section is hidden for your account.", 403
    if itype == "lead" and not _record_matches_scope(existing, u_scope):
        return None, "Access restricted for this student's course or batch.", 403
    if itype == "enquiry" and not _record_matches_scope(existing, u_scope, course_keys=("course",), batch_key=None):
        return None, "Access restricted for this enquiry's course.", 403
    if itype == "certificate" and not _record_matches_scope(existing, u_scope, course_keys=("course", "course_name"), batch_key="admission_batch"):
        return None, "Access restricted for this certificate's course or batch.", 403
    if itype == "exam" and not _record_matches_scope(existing, u_scope):
        return None, "Access restricted for this exam student's course or batch.", 403

    proposed = {}
    changes = []

    if itype in ("lead", "enquiry"):
        if not (data.get("name") or "").strip() or not (data.get("phone") or "").strip():
            return None, "Student Name and Primary Phone are required.", 400
    elif itype == "certificate":
        if not (data.get("student_name") or "").strip():
            return None, "Student Name is required.", 400
    elif itype == "exam":
        if not (data.get("student_name") or "").strip() or not (data.get("phone") or "").strip():
            return None, "Student Name and Phone Number are required.", 400
        _, _, _, err = resolve_exam_dates(
            data.get("exam_start_date"),
            data.get("exam_end_date"),
            data.get("exam_date", ""),
            cursor=cursor,
            month_code=existing.get("month_code")
        )
        if err:
            return None, err, 400

    for key, label in _EDIT_DIFF_FIELDS[itype]:
        raw_new = data[key] if key in data else existing.get(key, "")
        if key == "total_certificates":
            try:
                new_val = max(1, int(raw_new or 1))
            except (ValueError, TypeError):
                new_val = 1
            old_val = int(existing.get(key) or 1)
            proposed[key] = new_val
            if new_val != old_val:
                changes.append(f"{label}: {old_val} -> {new_val}")
        else:
            new_str = str(raw_new or "").strip()
            old_str = str(existing.get(key) or "").strip()
            proposed[key] = new_str
            if new_str != old_str:
                changes.append(f"{label}: {old_str or 'Empty'} -> {new_str or 'Empty'}")

    if itype in ("lead", "enquiry") and "photo" in data:
        photo_clean, photo_err = normalize_photo_data_url(data.get("photo"))
        if photo_err:
            return None, photo_err, 400
        old_photo = existing.get("photo") or ""
        if (photo_clean or "") != old_photo:
            proposed["photo"] = photo_clean or ""
            changes.append("Photo Updated" if photo_clean else "Photo Removed")

    if not changes:
        return None, "No changes detected to submit.", 400

    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    diff_text = " | ".join(changes[:6])
    if len(changes) > 6:
        diff_text += f" (+{len(changes) - 6} more)"

    cursor.execute("""
        INSERT INTO pending_edit_requests (
            item_type, target_id, proposed_data, summary_diff, status,
            requested_by, requested_by_name, requested_at
        ) VALUES (?, ?, ?, ?, 'PENDING', ?, ?, ?)
    """, (itype, target_id, json.dumps(proposed), diff_text, user_id, user_name, now_str))
    return cursor.lastrowid, None, 200


@app.route("/api/staff/records/lead/<int:lead_id>", methods=["GET"])
@login_required
def staff_get_editable_lead(lead_id):
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, record_type, name, father_name, phone, alt_phone, course, batch, city, source, notes, photo, updated_at
            FROM leads
            WHERE id = ? AND (is_deleted = 0 OR is_deleted IS NULL) AND COALESCE(approval_status, 'APPROVED') = 'APPROVED'
        """, (lead_id,))
        row = cursor.fetchone()
        if not row:
            return jsonify({"error": "Record not found"}), 404
        row_dict = dict(row)
        is_enq = (row_dict.get("record_type") or "").lower() == "enquiry"
        sec = "enquiries" if is_enq else "admitted"
        allowed, u_scope = _staff_section_allowed(sec, cursor)
        if not allowed:
            return jsonify({"error": "Access restricted for this record section."}), 403
        if not _record_matches_scope(row_dict, u_scope, course_keys=("course",), batch_key=(None if is_enq else "batch")):
            return jsonify({"error": "Access restricted for this record's course or batch."}), 403
    return jsonify({"lead": attach_photo_meta(row_dict)})


@app.route("/api/staff/records/edit", methods=["POST"])
@login_required
def submit_record_edit():
    if session.get("username") == "savita":
        return jsonify({"error": "Owner preview account is view-only."}), 403
    if session.get("role") == "manager" and not user_has_permission("can_edit"):
        return jsonify({"error": "Permission Denied: View-only manager cannot edit records."}), 403

    data = request.json or {}
    item_type = (data.get("item_type") or "").strip().lower()
    try:
        target_id = int(data.get("target_id"))
    except (ValueError, TypeError):
        return jsonify({"error": "Valid record ID is required."}), 400

    is_admin = is_real_manager_session()
    with get_db() as conn:
        cursor = conn.cursor()
        if is_admin:
            ok, label_name, err_msg, code = _apply_edit_by_type(cursor, item_type, target_id, data)
            if not ok:
                return jsonify({"error": err_msg}), code
            conn.commit()
            bump_sync_version()
            return jsonify({"success": True, "pending_approval": False, "message": f"Updated '{label_name}' successfully!"})

        req_id, err_msg, code = _submit_staff_edit_request(
            cursor, item_type, target_id, data,
            session.get("user_id"), session.get("name") or session.get("username") or "Staff"
        )
        if err_msg:
            return jsonify({"error": err_msg}), code
        conn.commit()
    bump_sync_version()
    return jsonify({
        "success": True,
        "pending_approval": True,
        "request_id": req_id,
        "message": "Edit submitted! Changes will be published once approved by Admin."
    })


@app.route("/api/manager/approvals/edit-photo/<int:req_id>", methods=["GET"])
@manager_required
def get_pending_edit_photo(req_id):
    if not is_real_manager_session():
        return jsonify({"error": "Admin access required."}), 403
    with get_db() as conn:
        cursor = conn.cursor()
        cursor.execute("SELECT proposed_data FROM pending_edit_requests WHERE id = ?", (req_id,))
        row = cursor.fetchone()
    if not row:
        return jsonify({"error": "Edit request not found"}), 404
    try:
        proposed = json.loads(row["proposed_data"] or "{}")
    except Exception:
        proposed = {}
    return _serve_data_url_image(proposed.get("photo", ""))


# -------------------------------------------------------------
# UNIVERSAL ADMIN APPROVAL QUEUE & STAFF SUBMISSIONS APIS
# -------------------------------------------------------------
@app.route("/api/manager/approvals", methods=["GET"])
@manager_required
def get_pending_approvals():
    if not is_real_manager_session():
        return jsonify({"error": "Only Admin can access Pending Approvals."}), 403

    items = []
    with get_db() as conn:
        cursor = conn.cursor()

        # 1. Pending Student Records & Enquiries
        cursor.execute("""
            SELECT id, record_type, name, father_name, phone, alt_phone, course, batch, city, source, notes,
                   photo, updated_at, created_by_name, created_at
            FROM leads
            WHERE approval_status = 'PENDING' AND (is_deleted = 0 OR is_deleted IS NULL)
            ORDER BY id DESC
        """)
        for r in cursor.fetchall():
            d = attach_photo_meta(dict(r))
            is_enq = (d.get("record_type") == "enquiry")
            items.append({
                "item_type": "enquiry" if is_enq else "lead",
                "type_label": "New Enquiry" if is_enq else "New Student",
                "id": d["id"],
                "title": d["name"],
                "subtitle": f"Father: {d.get('father_name') or '--'} | Phone: {d.get('phone') or '--'}",
                "details": " • ".join(x for x in [d.get("course"), d.get("batch"), d.get("city"), d.get("notes")] if x),
                "created_by_name": d.get("created_by_name") or "Staff",
                "created_at": d.get("created_at") or "",
                "has_photo": d.get("has_photo", False),
                "photo_url": d.get("photo_url", "")
            })

        # 2. Pending Certificates
        cursor.execute("""
            SELECT id, learner_code, student_name, father_name, phone, course, course_name,
                   total_certificates, admission_batch, created_by_name, created_at
            FROM certificates
            WHERE approval_status = 'PENDING'
            ORDER BY id DESC
        """)
        for r in cursor.fetchall():
            d = dict(r)
            items.append({
                "item_type": "certificate",
                "type_label": "New Certificate",
                "id": d["id"],
                "title": d["student_name"],
                "subtitle": f"Father: {d.get('father_name') or '--'} | Code: {d.get('learner_code') or '--'}",
                "details": f"{d.get('course') or ''} ({d.get('course_name') or ''}) • {d.get('total_certificates') or 1} Cert(s) • Batch: {d.get('admission_batch') or '--'}",
                "created_by_name": d.get("created_by_name") or "Staff",
                "created_at": d.get("created_at") or "",
                "has_photo": False,
                "photo_url": ""
            })

        # 3. Pending Exam Students
        cursor.execute("""
            SELECT id, month_name, student_name, father_name, phone, course, learner_code,
                   exam_start_date, exam_end_date, created_by_name, created_at
            FROM exam_students
            WHERE approval_status = 'PENDING'
            ORDER BY id DESC
        """)
        for r in cursor.fetchall():
            d = dict(r)
            items.append({
                "item_type": "exam",
                "type_label": "New Exam Student",
                "id": d["id"],
                "title": d["student_name"],
                "subtitle": f"Father: {d.get('father_name') or '--'} | Phone: {d.get('phone') or '--'}",
                "details": f"{d.get('month_name') or ''} • {d.get('course') or ''} • {d.get('exam_start_date') or ''} to {d.get('exam_end_date') or ''}",
                "created_by_name": d.get("created_by_name") or "Staff",
                "created_at": d.get("created_at") or "",
                "has_photo": False,
                "photo_url": ""
            })

        # 4. Pending Edit Requests (from Staff edits to existing records)
        cursor.execute("""
            SELECT id, item_type, target_id, proposed_data, summary_diff, requested_by_name, requested_at
            FROM pending_edit_requests
            WHERE status = 'PENDING'
            ORDER BY id DESC
        """)
        for r in cursor.fetchall():
            d = dict(r)
            try:
                prop = json.loads(d.get("proposed_data") or "{}")
            except Exception:
                prop = {}
            base_t = d["item_type"]
            rec_title = prop.get("name") or prop.get("student_name") or f"Record #{d['target_id']}"
            rec_phone = prop.get("phone") or prop.get("learner_code") or "--"
            has_new_photo = bool(prop.get("photo"))
            items.append({
                "item_type": f"edit_{base_t}",
                "type_label": f"Edit • {_EDIT_LABEL_MAP.get(base_t, base_t.title())}",
                "id": d["id"],
                "target_id": d["target_id"],
                "title": rec_title,
                "subtitle": f"Existing #{d['target_id']} • Phone/Code: {rec_phone}",
                "details": d.get("summary_diff") or "Requested edits",
                "created_by_name": d.get("requested_by_name") or "Staff",
                "created_at": d.get("requested_at") or "",
                "has_photo": has_new_photo,
                "photo_url": f"/api/manager/approvals/edit-photo/{d['id']}" if has_new_photo else ""
            })

    return jsonify({"success": True, "total": len(items), "approvals": items})


@app.route("/api/manager/approvals/action", methods=["POST"])
@manager_required
def action_pending_approvals():
    if not is_real_manager_session():
        return jsonify({"error": "Only Admin can approve or reject submitted records."}), 403

    data = request.json or {}
    action = (data.get("action") or "").strip().lower()
    items = data.get("items") or []
    if action not in ("approve", "reject"):
        return jsonify({"error": "Action must be 'approve' or 'reject'."}), 400
    if not items:
        return jsonify({"error": "No pending items selected."}), 400

    admin_name = session.get("name") or session.get("username") or "Admin"
    now_str = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    processed = 0

    table_map = {
        "lead": "leads",
        "enquiry": "leads",
        "certificate": "certificates",
        "exam": "exam_students"
    }

    with get_db() as conn:
        cursor = conn.cursor()
        for it in items:
            itype = (it.get("item_type") or "").strip().lower()
            try:
                rec_id = int(it.get("id"))
            except (ValueError, TypeError):
                continue

            if itype.startswith("edit_"):
                base_type = itype[5:]
                cursor.execute(
                    "SELECT id, item_type, target_id, proposed_data FROM pending_edit_requests WHERE id = ? AND item_type = ? AND status = 'PENDING'",
                    (rec_id, base_type)
                )
                req_row = cursor.fetchone()
                if not req_row:
                    continue
                if action == "approve":
                    try:
                        prop_data = json.loads(req_row["proposed_data"] or "{}")
                    except Exception:
                        prop_data = {}
                    ok, _, err_msg, _ = _apply_edit_by_type(cursor, base_type, req_row["target_id"], prop_data)
                    if not ok:
                        cursor.execute(
                            "UPDATE pending_edit_requests SET status = 'REJECTED', reviewed_by = ?, reviewed_at = ? WHERE id = ?",
                            (admin_name, now_str, rec_id)
                        )
                        continue
                    cursor.execute(
                        "UPDATE pending_edit_requests SET status = 'APPROVED', reviewed_by = ?, reviewed_at = ? WHERE id = ?",
                        (admin_name, now_str, rec_id)
                    )
                    processed += 1
                else:
                    cursor.execute(
                        "UPDATE pending_edit_requests SET status = 'REJECTED', reviewed_by = ?, reviewed_at = ? WHERE id = ?",
                        (admin_name, now_str, rec_id)
                    )
                    processed += cursor.rowcount
                continue

            tbl = table_map.get(itype)
            if not tbl:
                continue
            if action == "approve":
                cursor.execute(
                    f"UPDATE {tbl} SET approval_status = 'APPROVED', approved_by = ?, approved_at = ? WHERE id = ? AND approval_status = 'PENDING'",
                    (admin_name, now_str, rec_id)
                )
            else:
                cursor.execute(f"DELETE FROM {tbl} WHERE id = ? AND approval_status = 'PENDING'", (rec_id,))
            processed += cursor.rowcount
        conn.commit()

    bump_sync_version()
    verb = "approved & published" if action == "approve" else "rejected & removed"
    return jsonify({"success": True, "processed": processed, "message": f"{processed} item(s) {verb}!"})


@app.route("/api/staff/my-submissions", methods=["GET"])
@login_required
def get_staff_my_submissions():
    user_id = session.get("user_id")
    items = []
    with get_db() as conn:
        cursor = conn.cursor()
        for r in cursor.execute(
            "SELECT id, record_type, name, phone, course, created_at FROM leads WHERE created_by = ? AND approval_status = 'PENDING' AND (is_deleted = 0 OR is_deleted IS NULL) ORDER BY id DESC",
            (user_id,)
        ):
            d = dict(r)
            items.append({
                "type_label": "New Enquiry" if d["record_type"] == "enquiry" else "New Student",
                "title": d["name"],
                "details": f"{d.get('phone') or ''} • {d.get('course') or ''}",
                "created_at": d.get("created_at") or ""
            })
        for r in cursor.execute(
            "SELECT id, student_name, learner_code, course_name, created_at FROM certificates WHERE created_by = ? AND approval_status = 'PENDING' ORDER BY id DESC",
            (user_id,)
        ):
            d = dict(r)
            items.append({
                "type_label": "New Certificate",
                "title": d["student_name"],
                "details": f"{d.get('learner_code') or ''} • {d.get('course_name') or ''}",
                "created_at": d.get("created_at") or ""
            })
        for r in cursor.execute(
            "SELECT id, student_name, phone, course, month_name, created_at FROM exam_students WHERE created_by = ? AND approval_status = 'PENDING' ORDER BY id DESC",
            (user_id,)
        ):
            d = dict(r)
            items.append({
                "type_label": "New Exam Student",
                "title": d["student_name"],
                "details": f"{d.get('month_name') or ''} • {d.get('course') or ''}",
                "created_at": d.get("created_at") or ""
            })
        for r in cursor.execute(
            "SELECT id, item_type, target_id, proposed_data, summary_diff, requested_at FROM pending_edit_requests WHERE requested_by = ? AND status = 'PENDING' ORDER BY id DESC",
            (user_id,)
        ):
            d = dict(r)
            try:
                prop = json.loads(d.get("proposed_data") or "{}")
            except Exception:
                prop = {}
            base_t = d["item_type"]
            items.append({
                "type_label": f"Edit • {_EDIT_LABEL_MAP.get(base_t, base_t.title())}",
                "title": prop.get("name") or prop.get("student_name") or f"Record #{d['target_id']}",
                "details": d.get("summary_diff") or "Pending edits",
                "created_at": d.get("requested_at") or ""
            })
    return jsonify({"success": True, "total": len(items), "submissions": items})


if __name__ == "__main__":
    init_db()
    port = int(os.environ.get("PORT", 5500))
    print("================================================================")
    print(" FOCUS INSTITUTE - STUDENT CALLING & CRM PORTAL")
    print(f" Server running at: http://127.0.0.1:{port}")
    print(" Admin Login:   arsh / arsh123")
    print(" Owner Preview: savita / savita123")
    print(" Staff Logins:  nav / arshdeep / pardeep / arju / mandeep")
    print("================================================================")
    app.run(host="0.0.0.0", port=port, debug=False)
