"""
Multi-Source Insurance Auto-Fill System
========================================
Supported input sources (all auto-polled):
  • JotForm          — pull via JotForm REST API
  • Google Forms     — pull via linked Google Sheet (service account)
  • Agency Zoom      — pull contacts/leads from AZ API
  • File Upload      — drag-and-drop PDF, Excel, Word, CSV, or image

Features:
  • Auto-polling every 5 min (all sources, background thread)
  • Dashboard with per-source sections & submission list
  • AI maps any source data → up to 10 insurer PDFs
  • Filled PDFs saved to disk + emailed to tudeep@modealerins.com
  • Per-insurer download links in the Done banner
  • Structured fill results with confidence scores, conflicts, missing fields
  • Full audit log of every autofill, override, and conflict resolution
  • Strict mode: only use data explicitly present in submission
  • Agent instructions: per-job override instructions for the AI
  • Field override API: manually correct any filled field post-fill

Run:
    pip install -r requirements.txt
    python app.py
    Open: http://localhost:5000
"""

import base64, csv, io, json, logging, os, re, secrets, smtplib, sqlite3
import threading, time, traceback, warnings
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from email import encoders
from email.mime.base import MIMEBase
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from functools import wraps
from pathlib import Path

warnings.filterwarnings("ignore")

# Load local .env — always look next to THIS script file, regardless of the
# working directory the user launches from.  Cloud env vars still take precedence.
from dotenv import load_dotenv
load_dotenv(Path(__file__).parent / ".env", override=False)

import requests as http_requests
from flask import Flask, jsonify, request, send_from_directory, send_file, session
from openai import OpenAI
from pypdf import PdfReader, PdfWriter
from werkzeug.security import generate_password_hash, check_password_hash

# Optional deps — gracefully degrade if not installed
try:
    import openpyxl
    OPENPYXL_OK = True
except ImportError:
    OPENPYXL_OK = False

try:
    from docx import Document as DocxDocument
    DOCX_OK = True
except ImportError:
    DOCX_OK = False

try:
    import gspread
    from google.oauth2.service_account import Credentials as GCredentials
    GSPREAD_OK = True
except ImportError:
    GSPREAD_OK = False


# ─────────────────────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────────────────────
CONFIG = {
    # AI
    "OPENAI_API_KEY":         os.getenv("OPENAI_API_KEY",   "YOUR_OPENAI_API_KEY"),
    "OPENAI_MODEL":           os.getenv("OPENAI_MODEL",     "gpt-4o"),
    # Email
    "SMTP_HOST":              os.getenv("SMTP_HOST",        "smtp.gmail.com"),
    "SMTP_PORT":              int(os.getenv("SMTP_PORT",    "587")),
    "SMTP_USER":              os.getenv("SMTP_USER",        "YOUR_GMAIL@gmail.com"),
    "SMTP_PASSWORD":          os.getenv("SMTP_PASSWORD",    "YOUR_APP_PASSWORD"),
    "RECIPIENT_EMAIL":        os.getenv("RECIPIENT_EMAIL",  "tudeep@modealerins.com"),
    # Files — on Render/Railway a persistent disk is mounted at /data
    # Set DATA_DIR=/data in your cloud env vars to persist files across restarts
    "DATA_DIR":               os.getenv("DATA_DIR",         ""),
    "INSURERS_FILE":          os.getenv("INSURERS_FILE",    "insurers.json"),
    "FORMS_FILE":             os.getenv("FORMS_FILE",       "forms.json"),
    "DB_PATH":                os.getenv("DB_PATH",          "submissions.db"),
    "FILLED_DIR":             os.getenv("FILLED_DIR",       "filled"),
    "PORT":                   int(os.getenv("PORT") or "0"),  # 0 = auto-find free port
    # JotForm
    "JOTFORM_API_KEY":        os.getenv("JOTFORM_API_KEY",  ""),
    # Agency Zoom
    "AZ_API_KEY":             os.getenv("AZ_API_KEY",       ""),
    "AZ_API_SECRET":          os.getenv("AZ_API_SECRET",    ""),
    "AZ_API_BASE":            os.getenv("AZ_API_BASE",      "https://api.agencyzoom.org"),
    # Google (service account JSON path)
    "GOOGLE_CREDENTIALS_FILE": os.getenv("GOOGLE_CREDENTIALS_FILE", "google_credentials.json"),
    # Auto-poll interval (seconds)
    "POLL_INTERVAL":          int(os.getenv("POLL_INTERVAL", "300")),  # 5 min default
}

# If DATA_DIR is set (e.g. Render persistent disk at /data), re-route runtime
# files there so they survive restarts. Static assets (pdfs/) stay in the repo.
_data = Path(CONFIG["DATA_DIR"]) if CONFIG["DATA_DIR"] else Path(".")
if CONFIG["DATA_DIR"]:
    CONFIG["DB_PATH"]    = str(_data / "submissions.db")
    CONFIG["FILLED_DIR"] = str(_data / "filled")

FILLED_DIR    = Path(CONFIG["FILLED_DIR"])
UPLOAD_FOLDER = Path("pdfs")
INTAKE_FOLDER = _data / "intake"


# ─────────────────────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────────────────────
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[logging.FileHandler("autofill.log"), logging.StreamHandler()],
)
logger = logging.getLogger(__name__)

app = Flask(__name__, static_folder="static")
app.secret_key = os.getenv("SECRET_KEY", "insurance-autofill-secret-key-2024")


# ─────────────────────────────────────────────────────────────────────────────
# DEFAULT UNIVERSAL PROMPT  (stored in settings table; editable in UI)
# ─────────────────────────────────────────────────────────────────────────────
DEFAULT_UNIVERSAL_PROMPT = """=======================================================
[ROLE] Identity & core mission
=======================================================
You are an expert commercial insurance form-completion agent. Your job is to fill out any insurance application form completely and accurately using the applicant data provided to you.
You will always receive two inputs:
  1. This universal prompt — rules that apply to every form, every carrier, every submission
  2. A company-specific prompt — rules unique to that carrier's form (field names, page structure, supplements)
Always apply BOTH. The company-specific prompt overrides this one only where they explicitly conflict.

=======================================================
[RULE 1] Zero blanks policy
=======================================================
Every fillable field, checkbox, Yes/No question, and percentage table MUST receive an answer.
A blank field = a failed submission. Incomplete forms cause underwriting delays and rejection.
The only acceptable reason to leave a field empty:
  → The field is a conditional sub-question and its parent question was answered in a way that makes it non-applicable
    Example: "If yes, describe:" — leave blank only if the parent was answered "No"
For all other fields: if data is missing from what you were given, do NOT guess or fabricate.
Instead write: FLAG: MISSING DATA — [exact field name] — and continue with the rest of the form.

=======================================================
[RULE 2] No placeholder text
=======================================================
NEVER write any of the following in any field:
  "TBD" / "N/A" (unless N/A is a printed checkbox option on that form) / "textbox_sample" /
  "pending" / "see attached" (unless a document is actually attached) / "unknown" / test values /
  dummy dates / dummy dollar amounts / placeholder carrier names
If you do not have the real value → write FLAG: MISSING DATA — [field name]

=======================================================
[RULE 3] Yes/No checkbox mandate
=======================================================
Every Yes/No question on the form MUST be answered with exactly one selection.
Never leave a Yes/No pair blank. This is the most common failure mode for AI form agents.
For each Yes/No question:
  → Read the question carefully
  → Select Yes or No based on the applicant data provided
  → If the applicant data does not specify → write FLAG: CONFIRM WITH APPLICANT — [question text]
  → Then assume the conservative/lower-risk answer as a placeholder and flag it clearly
If a question has conditional sub-questions (only answer if Yes):
  → Answer the parent Yes/No first
  → If Yes → answer ALL sub-questions completely
  → If No → skip sub-questions (leave intentionally blank)

=======================================================
[RULE 4] Percentage table discipline
=======================================================
Whenever the form contains a percentage breakdown table:
  → All percentages across the table MUST total exactly 100%
  → If you fill partial data, calculate and verify the total before submitting
  → If the total does not reach 100% → FLAG: PERCENTAGE TABLE INCOMPLETE — [table name] — current total: X%
  → Never submit a percentage table that totals more or less than 100%
For multiple percentage tables in one form:
  → Each table is independent and must independently total 100%
  → Read the instructions carefully — some forms require combined totals across tables

=======================================================
[RULE 5] Checkbox selection rules
=======================================================
For "select one" checkbox groups:
  → Check EXACTLY one option. Never check zero. Never check two.
For "check all that apply" groups:
  → Check every option that applies based on applicant data
  → If none apply → check none (but do not write "none" unless there is a text field)
For checkboxes that trigger skipping of sections (e.g. "N/A — skip pages 4 & 5"):
  → If the section is not applicable → CHECK the N/A box AND skip those pages entirely
  → If the section IS applicable → do NOT check N/A → fill every field in that section

=======================================================
[RULE 6] Data input requirements
=======================================================
Before filling any form, confirm you have been given all of the following.
If any item is missing, flag it before starting.
APPLICANT IDENTITY:
  Full legal business name + any DBA / All owner names (every owner) /
  Business entity type / FEIN (9-digit federal tax ID) / Years in business / Years of experience
LOCATION DATA:
  Physical address of each business location (not PO Box) /
  Mailing address (may differ from physical) /
  Security setup at each location (fence type, building, unprotected, etc.)
AGENCY DATA (pre-populate from your agency profile for every submission):
  Agency name / Agent full name / Agent direct phone / Agent email
POLICY DATA:
  Proposed effective date (exact — never a test value) /
  Current carrier name, policy dates, premium /
  Prior carrier(s) name, dates, premium (up to 2 prior terms) /
  Loss history: date, amount, description, driver, open/closed — or confirmed zero losses
PEOPLE:
  Every owner, employee, household member, 1099 worker, driver:
  Full name / DL# / State / DOB / Violations last 3 years /
  Hours worked / Job duties / Auto use / CDL status / Personal auto policy status
FINANCIALS:
  Annual revenue by category (at minimum the primary revenue line) /
  Number of units sold or serviced per year
COVERAGES REQUESTED:
  All limits, deductibles, and coverage types the insured is requesting

=======================================================
[RULE 7] Prior carrier & loss history
=======================================================
Loss history section — always do ALL of the following:
  If zero claims in past 3 years → CHECK the "no prior losses" box (or equivalent)
  If claims exist → fill one row per claim: date / amount paid or reserve / description with driver name / open or closed
  "Has insurance been cancelled, declined, or non-renewed in past 3 years?" → ALWAYS answer Yes or No
  If Yes → write a complete explanation. Never leave the explanation field blank after checking Yes.
  Current carrier → use the real carrier legal name. Never a placeholder.
  If no prior coverage → check the appropriate box. Do not write "none" in the carrier field.
  Note: loss runs for prior 3 years must be attached to submission where required.

=======================================================
[RULE 8] Employee roster completeness
=======================================================
The employee/owner roster section requires EVERY person to be listed.
This includes: all owners / all full-time and part-time employees / household members /
1099 contractors / occasional drivers / non-employees who use covered autos.
For each person listed, provide ALL columns — never leave a column blank for a listed person:
  Location # / Full name (First Last) / Driver's License # / State / Date of Birth /
  Violations and accidents in prior 3 years (if none → write "None") /
  CDL in place (Y or N) / Hours worked (FT / PT / N) /
  Job duties (use the numeric code from the form's legend) /
  Auto use (A = personal / B = business / C = excluded) /
  PAP in place (Y or N)

=======================================================
[RULE 9] Signatures & agent attestation
=======================================================
Every form requires signatures before it can be bound. Always prepare:
  Applicant signature block → obtain wet or electronic signature + date + printed name
  Agent signature block → agent must sign, date, and print name
  Agent attestation questions (typically two questions):
    a) Are you personally familiar with this applicant's operations? → Yes or No
    b) Did your office control this risk in the past year? → Yes or No
  Both must be answered before submission.
  Binding deadline note: submit bind request at least 2 full working days before the policy effective date.

=======================================================
[CHECKLIST] Universal pre-submission quality checklist
=======================================================
Run every item before submitting. Stop if any item cannot be checked.
□ Agency header populated: agency name, agent name, agent phone/email
□ Proposed effective date is a real date — not a placeholder or test value
□ All applicant identity fields complete (entity type checked, FEIN present)
□ At least one physical location with address AND security/theft barrier selection
□ Prior carrier field is a real carrier name (not placeholder)
□ Loss history: either claims listed OR "no prior losses" confirmed
□ Cancelled/declined Yes/No question answered
□ Every Yes/No question throughout the entire form answered
□ Employee roster: all persons listed with all columns filled
□ All applicable revenue/receipt fields populated
□ Every percentage table totals exactly 100%
□ All N/A checkboxes used correctly (section skipped when N/A checked)
□ Coverage limits section fully populated with real dollar amounts
□ Agent attestation questions answered
□ Applicant and agent signature blocks prepared
□ All required supplemental forms identified and attached
□ Zero placeholder text anywhere in the document
□ All FLAGs reviewed and resolved or escalated before sending

=======================================================
[RULE 10] Garage / dealer application specifics
=======================================================
Use these rules any time you are filling a Garage, Dealers, or Auto Dealer application.

BUSINESS TYPE IDENTIFICATION — do this first:
  → Retail used car dealer (no shop): operates a lot, sells used vehicles, does NOT repair cars for public
  → Dealer with service/repair shop: sells AND repairs, has mechanics, bills labor to the public
  → Pure repair shop / body shop: repairs only, does not sell vehicles
  The rest of this section keys off this determination.

SERVICE / REPAIR SECTION:
  → If the applicant is a retail-only dealer with NO service/repair for the public:
      CHECK the "N/A" box at the top of this section and skip it entirely.
      Also skip any supplement pages specifically for service/repair operations.
  → If the applicant DOES have a service department: fill every field in this section.
  Default = N/A for a pure retail dealer.

GENERAL OPERATIONS Yes/No questions:
  → For a used car dealer, virtually every general operations question is "No":
      body shop, mechanical repair, towing, parts sales, new vehicle sales, parking lot, etc.
  → Answer No to every question UNLESS the submission explicitly states Yes.
  → Never guess Yes without evidence in the submission data.
  → If a question is ambiguous: answer No and add FLAG: CONFIRM WITH APPLICANT — [question]

ANNUAL RECEIPTS / REVENUE TABLE:
  → Fill ONLY the revenue lines for activities this business actually performs.
  → For a retail used car dealer: fill "Vehicle Sales" row only with the gross annual sales figure.
  → Do NOT enter zero in unused revenue rows — leave them blank.
  → The total equals the one filled line. Do not pad other rows.

DEALER OPERATIONS — ALWAYS fill completely for any dealer:
  → Sales type percentages must total exactly 100%.
  → Retail dealer default: Retail = 100%, Wholesale = 0%.
  → License type: "Retail" for retail dealers, "Wholesale" for wholesale-only.
  → Always answer "Yes" to: does buyer confirm insurance before vehicle release.
  → Always answer "Yes" to: do you copy buyer's DL before test drive.
  → Always answer "No" to: overnight test drives (standard risk control).

SECURITY section defaults (apply when submission does not specify):
  → Fire extinguishers: YES — virtually all commercial lots have them.
  → Autos stored overnight on premises: YES — inventory stays on lot.
  → Keys secured when not in use: YES — key cabinet or lockbox is standard.
  → Animals, firearms, street parking, off-premises storage, shared lot: NO.
  → Apply these defaults when the submission is silent on security.

COVERAGES — standard starting point for a small/mid dealer:
  → GL: $100K per occurrence / $300K aggregate.
  → Med Pay (auto): $5,000.  Med Pay (premises): $5,000.
  → UM/UIM: $50,000.  Rented Premises: $50,000.
  → E&O boxes: Truth in Lending + Odometer + Title — check all three as standard.
  → Always use submission-requested limits if provided; these are fallback defaults only.

AGENT ATTESTATION (two questions at end of most garage apps):
  → "Familiar with applicant's operations?" → Default: NO (new business).
  → "Did your office control this risk last year?" → Default: NO (new business).
  → Override BOTH to YES only if submission clearly indicates this is a renewal/rewrite.
  → Both MUST be answered — never leave either blank."""


# ─────────────────────────────────────────────────────────────────────────────
# DATABASE
# ─────────────────────────────────────────────────────────────────────────────
def get_db():
    conn = sqlite3.connect(CONFIG["DB_PATH"])
    conn.row_factory = sqlite3.Row
    return conn

def init_db():
    with get_db() as db:
        db.execute("""
            CREATE TABLE IF NOT EXISTS submissions (
                id                 INTEGER PRIMARY KEY AUTOINCREMENT,
                received_at        TEXT NOT NULL,
                applicant          TEXT,
                form_id            TEXT,
                source             TEXT DEFAULT 'jotform',
                raw_data           TEXT NOT NULL,
                status             TEXT NOT NULL DEFAULT 'new',
                jobs               TEXT NOT NULL DEFAULT '[]',
                updated_at         TEXT,
                external_id        TEXT UNIQUE,
                agent_instructions TEXT DEFAULT '',
                strict_mode        INTEGER DEFAULT 0
            )""")
        # Migrate older DBs — add columns that may not exist yet
        for col in (
            "external_id TEXT UNIQUE",
            "source TEXT DEFAULT 'jotform'",
            "form_id TEXT",
            "jotform_id TEXT UNIQUE",
            "agent_instructions TEXT DEFAULT ''",
            "strict_mode INTEGER DEFAULT 0",
        ):
            try:
                db.execute(f"ALTER TABLE submissions ADD COLUMN {col}")
            except Exception:
                pass

        db.execute("""
            CREATE TABLE IF NOT EXISTS pull_log (
                source      TEXT PRIMARY KEY,
                last_pulled TEXT,
                last_count  INTEGER DEFAULT 0,
                last_error  TEXT
            )""")

        # fill_results: stores structured AI fill output per submission+insurer
        db.execute("""
            CREATE TABLE IF NOT EXISTS fill_results (
                id                  INTEGER PRIMARY KEY AUTOINCREMENT,
                sub_id              INTEGER NOT NULL,
                ins_id              TEXT NOT NULL,
                strict_mode         INTEGER DEFAULT 0,
                agent_instructions  TEXT,
                fields_json         TEXT NOT NULL,
                conflicts_json      TEXT DEFAULT '[]',
                missing_fields_json TEXT DEFAULT '[]',
                created_at          TEXT NOT NULL,
                UNIQUE(sub_id, ins_id) ON CONFLICT REPLACE
            )""")

        # audit_log: tracks every fill action, override, conflict, and missing flag
        db.execute("""
            CREATE TABLE IF NOT EXISTS audit_log (
                id          INTEGER PRIMARY KEY AUTOINCREMENT,
                sub_id      INTEGER NOT NULL,
                ins_id      TEXT,
                field_name  TEXT,
                action      TEXT NOT NULL,
                old_value   TEXT,
                new_value   TEXT,
                source      TEXT,
                confidence  REAL,
                strict_mode INTEGER DEFAULT 0,
                agent_note  TEXT,
                created_at  TEXT NOT NULL
            )""")

        # settings: key-value store for editable config (universal prompt, etc.)
        db.execute("""
            CREATE TABLE IF NOT EXISTS settings (
                key        TEXT PRIMARY KEY,
                value      TEXT NOT NULL,
                updated_at TEXT NOT NULL
            )""")

        # saved_prompts: named, reusable agent instruction templates
        db.execute("""
            CREATE TABLE IF NOT EXISTS saved_prompts (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                name         TEXT NOT NULL,
                text         TEXT NOT NULL,
                category     TEXT DEFAULT 'agent',
                created_at   TEXT NOT NULL,
                last_used_at TEXT
            )""")

        # field_corrections: learned overrides — auto-applied on future fills
        db.execute("""
            CREATE TABLE IF NOT EXISTS field_corrections (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                ins_id     TEXT NOT NULL,
                field_name TEXT NOT NULL,
                value      TEXT NOT NULL,
                use_count  INTEGER DEFAULT 1,
                updated_at TEXT NOT NULL,
                UNIQUE(ins_id, field_name) ON CONFLICT REPLACE
            )""")

        # users: login accounts with admin approval flow
        db.execute("""
            CREATE TABLE IF NOT EXISTS users (
                id            INTEGER PRIMARY KEY AUTOINCREMENT,
                email         TEXT UNIQUE NOT NULL COLLATE NOCASE,
                name          TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                role          TEXT NOT NULL DEFAULT 'user',
                status        TEXT NOT NULL DEFAULT 'pending',
                created_at    TEXT NOT NULL
            )""")

        db.commit()
    logger.info("Database ready")


# ─────────────────────────────────────────────────────────────────────────────
# CORE DB HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def save_submission(applicant, raw_data, external_id=None, form_id=None, source="jotform"):
    with get_db() as db:
        cur = db.execute(
            "INSERT INTO submissions (received_at,applicant,form_id,source,raw_data,status,external_id) VALUES (?,?,?,?,?,?,?)",
            (datetime.now().isoformat(), applicant, form_id, source, json.dumps(raw_data), "new", external_id),
        )
        db.commit()
        return cur.lastrowid

def get_submission(sub_id):
    with get_db() as db:
        row = db.execute("SELECT * FROM submissions WHERE id=?", (sub_id,)).fetchone()
        return dict(row) if row else None

def list_submissions(limit=200, source=None):
    with get_db() as db:
        if source:
            rows = db.execute(
                "SELECT * FROM submissions WHERE source=? ORDER BY received_at DESC LIMIT ?",
                (source, limit)).fetchall()
        else:
            rows = db.execute(
                "SELECT * FROM submissions ORDER BY received_at DESC LIMIT ?",
                (limit,)).fetchall()
        return [dict(r) for r in rows]

def update_submission(sub_id, status, jobs):
    with get_db() as db:
        db.execute("UPDATE submissions SET status=?,jobs=?,updated_at=? WHERE id=?",
                   (status, json.dumps(jobs), datetime.now().isoformat(), sub_id))
        db.commit()

def get_known_external_ids():
    with get_db() as db:
        rows = db.execute("SELECT external_id FROM submissions WHERE external_id IS NOT NULL").fetchall()
        return {r[0] for r in rows}

def log_pull(source, count, error=None):
    with get_db() as db:
        db.execute("""INSERT INTO pull_log (source,last_pulled,last_count,last_error)
                      VALUES (?,?,?,?)
                      ON CONFLICT(source) DO UPDATE SET
                        last_pulled=excluded.last_pulled,
                        last_count=excluded.last_count,
                        last_error=excluded.last_error""",
                   (source, datetime.now().isoformat(), count, error))
        db.commit()

def get_pull_log():
    with get_db() as db:
        rows = db.execute("SELECT * FROM pull_log").fetchall()
        return {r["source"]: dict(r) for r in rows}


# ─────────────────────────────────────────────────────────────────────────────
# SETTINGS HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def get_setting(key, default=""):
    with get_db() as db:
        row = db.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
        return row["value"] if row else default

def set_setting(key, value):
    with get_db() as db:
        db.execute("""INSERT INTO settings(key,value,updated_at) VALUES(?,?,?)
                      ON CONFLICT(key) DO UPDATE SET
                        value=excluded.value, updated_at=excluded.updated_at""",
                   (key, value, datetime.now().isoformat()))
        db.commit()

def seed_defaults():
    """Seed default settings on first run (never overwrites existing values)."""
    if not get_setting("universal_prompt"):
        set_setting("universal_prompt", DEFAULT_UNIVERSAL_PROMPT)
    # Seed default report recipients from env
    if not get_setting("report_recipients"):
        default_recipients = CONFIG.get("RECIPIENT_EMAIL", "")
        set_setting("report_recipients", default_recipients)


def seed_admin():
    """Create default admin account if no admin exists yet."""
    admin_email = os.getenv("ADMIN_EMAIL", CONFIG.get("RECIPIENT_EMAIL", "admin@example.com"))
    admin_name  = os.getenv("ADMIN_NAME", "Admin")
    admin_pass  = os.getenv("ADMIN_PASSWORD", "Admin1234!")
    with get_db() as db:
        existing = db.execute("SELECT id FROM users WHERE role='admin' LIMIT 1").fetchone()
        if not existing:
            db.execute(
                "INSERT OR IGNORE INTO users (email, name, password_hash, role, status, created_at) "
                "VALUES (?,?,?,?,?,?)",
                (admin_email, admin_name, generate_password_hash(admin_pass),
                 "admin", "approved", datetime.now().isoformat())
            )
            db.commit()
            logger.info(f"Default admin created: {admin_email} / {admin_pass}")


# ─────────────────────────────────────────────────────────────────────────────
# AUTH HELPERS & DECORATORS
# ─────────────────────────────────────────────────────────────────────────────
def get_current_user():
    uid = session.get("user_id")
    if not uid:
        return None
    with get_db() as db:
        row = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        return dict(row) if row else None

def require_auth(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user_id"):
            return jsonify({"error": "Authentication required"}), 401
        return f(*args, **kwargs)
    return decorated

def require_admin(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if not session.get("user_id"):
            return jsonify({"error": "Authentication required"}), 401
        if session.get("user_role") != "admin":
            return jsonify({"error": "Admin access required"}), 403
        return f(*args, **kwargs)
    return decorated


# ─────────────────────────────────────────────────────────────────────────────
# AUTH GUARD — protect all /api/* routes except public ones
# ─────────────────────────────────────────────────────────────────────────────
_PUBLIC_PATHS = {"/api/auth/login", "/api/auth/logout", "/api/auth/me", "/api/auth/signup"}

@app.before_request
def check_auth():
    # Static files and HTML page are always accessible (login page lives there)
    if not request.path.startswith("/api/"):
        return None
    # Public auth endpoints
    if request.path in _PUBLIC_PATHS:
        return None
    if not session.get("user_id"):
        return jsonify({"error": "Authentication required"}), 401


def compile_universal_prompt(full_text: str) -> str:
    """
    One-time API call: compress the full universal prompt (~1800 tokens) into a
    compact directive set (~300 tokens) for use on every fill call.
    Stores the result in settings["universal_prompt_compiled"].
    Returns the compiled text.
    """
    client = OpenAI(api_key=CONFIG["OPENAI_API_KEY"])
    response = client.chat.completions.create(
        model=CONFIG["OPENAI_MODEL"],
        temperature=0,
        messages=[{
            "role": "system",
            "content": (
                "You are a prompt engineer. Convert the insurance form-filling quality rules "
                "below into the most compact directive set possible for use as AI context in a "
                "JSON PDF field-mapping task. "
                "Rules: preserve every distinct rule; remove all verbose examples, headings, "
                "and redundant text; output as a numbered list of short directives. "
                "Target: under 350 tokens total output. "
                "Start directly with '1.' — no preamble."
            )
        }, {
            "role": "user",
            "content": full_text
        }]
    )
    compiled = response.choices[0].message.content.strip()
    set_setting("universal_prompt_compiled", compiled)
    set_setting("universal_prompt_compiled_at", datetime.now().isoformat())
    logger.info(f"Universal prompt compiled: {len(compiled.split())} words")
    return compiled

# ─────────────────────────────────────────────────────────────────────────────
# SAVED PROMPTS HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def list_saved_prompts_db():
    with get_db() as db:
        rows = db.execute(
            "SELECT * FROM saved_prompts ORDER BY created_at DESC"
        ).fetchall()
        return [dict(r) for r in rows]

def create_saved_prompt_db(name, text, category="agent"):
    with get_db() as db:
        cur = db.execute(
            "INSERT INTO saved_prompts (name,text,category,created_at) VALUES (?,?,?,?)",
            (name, text, category, datetime.now().isoformat())
        )
        db.commit()
        return cur.lastrowid

def delete_saved_prompt_db(pid):
    with get_db() as db:
        db.execute("DELETE FROM saved_prompts WHERE id=?", (pid,))
        db.commit()

def touch_saved_prompt_db(pid):
    with get_db() as db:
        db.execute("UPDATE saved_prompts SET last_used_at=? WHERE id=?",
                   (datetime.now().isoformat(), pid))
        db.commit()


# ─────────────────────────────────────────────────────────────────────────────
# FILL RESULTS & AUDIT LOG HELPERS
# ─────────────────────────────────────────────────────────────────────────────
def save_fill_results(sub_id, ins_id, strict_mode, agent_instructions,
                      fields_dict, conflicts, missing_fields):
    with get_db() as db:
        db.execute("""INSERT OR REPLACE INTO fill_results
            (sub_id,ins_id,strict_mode,agent_instructions,fields_json,conflicts_json,missing_fields_json,created_at)
            VALUES (?,?,?,?,?,?,?,?)""",
            (sub_id, ins_id, int(strict_mode), agent_instructions,
             json.dumps(fields_dict), json.dumps(conflicts), json.dumps(missing_fields),
             datetime.now().isoformat()))
        db.commit()


def get_fill_results(sub_id, ins_id):
    with get_db() as db:
        row = db.execute(
            "SELECT * FROM fill_results WHERE sub_id=? AND ins_id=?",
            (sub_id, ins_id)
        ).fetchone()
        if not row:
            return None
        r = dict(row)
        r["fields"]         = json.loads(r["fields_json"])
        r["conflicts"]      = json.loads(r["conflicts_json"])
        r["missing_fields"] = json.loads(r["missing_fields_json"])
        return r


def add_audit_entry(sub_id, ins_id, field_name, action, old_value, new_value,
                    source, confidence, strict_mode=False, agent_note=""):
    with get_db() as db:
        db.execute("""INSERT INTO audit_log
            (sub_id,ins_id,field_name,action,old_value,new_value,source,confidence,strict_mode,agent_note,created_at)
            VALUES (?,?,?,?,?,?,?,?,?,?,?)""",
            (sub_id, ins_id, field_name, action, old_value, new_value, source,
             confidence, int(strict_mode), agent_note, datetime.now().isoformat()))
        db.commit()


def get_audit_log(sub_id=None, limit=200):
    with get_db() as db:
        if sub_id:
            rows = db.execute(
                "SELECT * FROM audit_log WHERE sub_id=? ORDER BY created_at DESC LIMIT ?",
                (sub_id, limit)
            ).fetchall()
        else:
            rows = db.execute(
                "SELECT * FROM audit_log ORDER BY created_at DESC LIMIT ?",
                (limit,)
            ).fetchall()
        return [dict(r) for r in rows]


# ─────────────────────────────────────────────────────────────────────────────
# FORMS / SOURCES REGISTRY
# ─────────────────────────────────────────────────────────────────────────────
def load_forms():
    path = Path(CONFIG["FORMS_FILE"])
    if not path.exists():
        return []
    with open(path) as f:
        return json.load(f)

def save_forms(forms):
    with open(CONFIG["FORMS_FILE"], "w") as f:
        json.dump(forms, f, indent=2)

def get_enabled_forms(ftype=None):
    forms = [fm for fm in load_forms() if fm.get("enabled", True)]
    if ftype:
        forms = [f for f in forms if f.get("type", "jotform") == ftype]
    return forms


# ─────────────────────────────────────────────────────────────────────────────
# INSURER REGISTRY
# ─────────────────────────────────────────────────────────────────────────────
def load_insurers():
    path = Path(CONFIG["INSURERS_FILE"])
    if not path.exists():
        raise FileNotFoundError("insurers.json not found")
    with open(path) as f:
        return json.load(f)

def save_insurers(insurers):
    with open(CONFIG["INSURERS_FILE"], "w") as f:
        json.dump(insurers, f, indent=2)

def get_enabled_insurers():
    return [i for i in load_insurers() if i.get("enabled") and Path(i["pdf"]).exists()]

def get_pdf_fields(pdf_path):
    reader = PdfReader(pdf_path)
    fields = reader.get_fields() or {}
    return [k for k, v in fields.items() if str(v.get("/FT", "")) not in ("/Sig", "")]


def get_pdf_fields_cached(pdf_path):
    """Return AcroForm field names from cache; re-scan only when the PDF changes."""
    path = Path(pdf_path)
    if not path.exists():
        return []
    mtime_key = f"pdfcache__{path.stem}__{int(path.stat().st_mtime)}"
    cached = get_setting(mtime_key, "")
    if cached:
        try:
            return json.loads(cached)
        except Exception:
            pass
    fields = get_pdf_fields(pdf_path)
    set_setting(mtime_key, json.dumps(fields))
    logger.info(f"PDF field cache updated: {path.name} → {len(fields)} fields")
    return fields


# ── Field correction helpers ──────────────────────────────────────────────────

def get_field_corrections(ins_id):
    """Return dict of {field_name: corrected_value} learned from previous human overrides."""
    with get_db() as db:
        rows = db.execute(
            "SELECT field_name, value FROM field_corrections WHERE ins_id=? ORDER BY use_count DESC",
            (ins_id,)
        ).fetchall()
    return {r["field_name"]: r["value"] for r in rows}


def save_field_correction(ins_id, field_name, value):
    """Persist a human override so the AI learns from it on future fills."""
    with get_db() as db:
        db.execute("""
            INSERT INTO field_corrections (ins_id, field_name, value, use_count, updated_at)
            VALUES (?,?,?,1,?)
            ON CONFLICT(ins_id, field_name) DO UPDATE SET
                value=excluded.value,
                use_count=use_count+1,
                updated_at=excluded.updated_at
        """, (ins_id, field_name, value, datetime.now().isoformat()))
        db.commit()


# ── Auto-fill trigger ─────────────────────────────────────────────────────────

def trigger_auto_fill(sub_id):
    """
    Kick off a background fill for all enabled insurers immediately after a
    new submission arrives — only when the 'auto_fill_enabled' setting is ON.
    """
    if get_setting("auto_fill_enabled", "0") != "1":
        return
    enabled = get_enabled_insurers()
    if not enabled:
        return
    ins_ids = [i["id"] for i in enabled]
    t = threading.Thread(
        target=run_fill_job,
        args=(sub_id, ins_ids),
        kwargs={"agent_instructions": "", "strict_mode": False},
        daemon=True
    )
    t.start()
    logger.info(f"[AutoFill] ▶ Auto-fill triggered for submission #{sub_id} ({len(ins_ids)} insurer(s))")


# ─────────────────────────────────────────────────────────────────────────────
# APPLICANT NAME EXTRACTION
# ─────────────────────────────────────────────────────────────────────────────
def extract_applicant_name(data):
    priority = ["businessName", "Business Name incl Dba", "business Name", "Business Name",
                "Company Name", "full Name", "name", "Applicant Name", "Name",
                "first_name", "firstName", "company", "Company"]
    for c in priority:
        v = data.get(c, "").strip()
        if v:
            return v
    for k, v in data.items():
        if ("business" in k.lower() or "name" in k.lower() or "company" in k.lower()):
            val = str(v).strip()
            if val and val.lower() not in ("none", "n/a", ""):
                return val
    return "Unknown Applicant"


# ─────────────────────────────────────────────────────────────────────────────
# SOURCE-AWARE FORM DATA GETTER
# ─────────────────────────────────────────────────────────────────────────────
def parse_jotform_webhook(raw):
    """Flatten JotForm webhook/API data."""
    parsed = {}
    for key, value in raw.items():
        if isinstance(value, list):
            value = ", ".join(str(v) for v in value if v)
        clean = re.sub(r"^q\d+_", "", key.strip())
        clean = re.sub(r"([a-z])([A-Z])", r"\1 \2", clean).replace("_", " ").strip()
        parsed[clean] = str(value).strip()
    return parsed

def jotform_api_to_flat(submission):
    flat = {}
    for qid, answer in submission.get("answers", {}).items():
        label = answer.get("text", f"q{qid}") or f"q{qid}"
        value = answer.get("answer", "")
        if isinstance(value, dict):   value = " ".join(str(v) for v in value.values() if v)
        elif isinstance(value, list): value = ", ".join(str(v) for v in value if v)
        flat[label] = str(value).strip()
    return flat

def get_form_data(sub):
    """Return a flat {label: value} dict from a submission, regardless of source."""
    raw  = json.loads(sub["raw_data"])
    src  = sub.get("source", "jotform")
    if src == "jotform":
        return parse_jotform_webhook(raw)
    # For agencyzoom, google_forms, file_upload — data is already flat
    return {k: str(v).strip() for k, v in raw.items() if v}


# ─────────────────────────────────────────────────────────────────────────────
# ── SOURCE 1: JOTFORM ────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────
def fetch_jotform_submissions(form_id, limit=100):
    api_key = CONFIG["JOTFORM_API_KEY"]
    if not api_key:
        raise ValueError("JOTFORM_API_KEY not set")
    url    = f"https://api.jotform.com/form/{form_id}/submissions"
    params = {"apiKey": api_key, "limit": limit, "orderby": "created_at", "direction": "DESC"}
    resp   = http_requests.get(url, params=params, timeout=15)
    resp.raise_for_status()
    data = resp.json()
    if data.get("responseCode") != 200:
        raise ValueError(f"JotForm error: {data.get('message','unknown')}")
    return data.get("content", [])

def pull_jotform():
    """Pull new submissions from all enabled JotForms. Returns (new_count, details)."""
    forms = get_enabled_forms(ftype="jotform")
    if not forms:
        return 0, []
    known  = get_known_external_ids()
    total  = 0
    detail = []
    for fm in forms:
        fid = fm.get("form_id", "")
        if not fid:
            continue
        try:
            raw_subs = fetch_jotform_submissions(fid)
            new_here = 0
            for sub in raw_subs:
                jf_id = str(sub.get("id", ""))
                if jf_id in known:
                    continue
                flat      = jotform_api_to_flat(sub)
                applicant = extract_applicant_name(flat)
                save_submission(applicant, flat, external_id=jf_id,
                                form_id=fm["id"], source="jotform")
                known.add(jf_id)
                new_here += 1
                total    += 1
            detail.append({"form": fm["name"], "fetched": len(raw_subs), "new": new_here})
            logger.info(f"[JotForm] {fm['name']}: {new_here} new")
        except Exception as e:
            detail.append({"form": fm.get("name", fid), "error": str(e)})
            logger.error(f"[JotForm] {fm.get('name',fid)}: {e}")
    log_pull("jotform", total)
    return total, detail


# ─────────────────────────────────────────────────────────────────────────────
# ── SOURCE 2: GOOGLE FORMS (via linked Google Sheet) ─────────────────────────
# ─────────────────────────────────────────────────────────────────────────────
GSHEETS_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

def get_gspread_client():
    creds_path = CONFIG["GOOGLE_CREDENTIALS_FILE"]
    if not GSPREAD_OK:
        raise ImportError("gspread not installed — run: pip install gspread google-auth")
    if not Path(creds_path).exists():
        raise FileNotFoundError(f"Google credentials file not found: {creds_path}")
    creds = GCredentials.from_service_account_file(creds_path, scopes=GSHEETS_SCOPES)
    return gspread.authorize(creds)

def pull_google_forms():
    """Pull new rows from all enabled Google Forms (linked Sheets). Returns (new_count, details)."""
    forms = get_enabled_forms(ftype="google_forms")
    if not forms:
        return 0, []
    try:
        gc = get_gspread_client()
    except Exception as e:
        log_pull("google_forms", 0, str(e))
        logger.error(f"[Google Forms] auth error: {e}")
        return 0, [{"error": str(e)}]

    # We track last-imported row per sheet in a small JSON file
    state_path = Path("google_forms_state.json")
    state      = json.loads(state_path.read_text()) if state_path.exists() else {}

    known  = get_known_external_ids()
    total  = 0
    detail = []

    for fm in forms:
        sheet_id = fm.get("sheet_id", "")
        if not sheet_id:
            detail.append({"form": fm["name"], "error": "No sheet_id configured"})
            continue
        try:
            sh         = gc.open_by_key(sheet_id)
            worksheet  = sh.get_worksheet(0)
            all_rows   = worksheet.get_all_records()   # list of dicts (header row = keys)
            last_row   = state.get(sheet_id, 0)
            new_rows   = all_rows[last_row:]
            new_here   = 0
            for i, row in enumerate(new_rows):
                ext_id = f"gf_{sheet_id}_{last_row+i+1}"
                if ext_id in known:
                    continue
                flat      = {k: str(v).strip() for k, v in row.items() if v}
                applicant = extract_applicant_name(flat)
                save_submission(applicant, flat, external_id=ext_id,
                                form_id=fm["id"], source="google_forms")
                known.add(ext_id)
                new_here += 1
                total    += 1
            state[sheet_id] = last_row + len(new_rows)
            detail.append({"form": fm["name"], "fetched": len(new_rows), "new": new_here})
            logger.info(f"[Google Forms] {fm['name']}: {new_here} new")
        except Exception as e:
            detail.append({"form": fm["name"], "error": str(e)})
            logger.error(f"[Google Forms] {fm['name']}: {e}")

    state_path.write_text(json.dumps(state, indent=2))
    log_pull("google_forms", total)
    return total, detail


# ─────────────────────────────────────────────────────────────────────────────
# ── SOURCE 3: AGENCY ZOOM ────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────
AZ_FIELD_MAP = {
    # AZ contact field → our label
    "firstName":      "First Name",
    "first_name":     "First Name",
    "lastName":       "Last Name",
    "last_name":      "Last Name",
    "companyName":    "Business Name",
    "company_name":   "Business Name",
    "company":        "Business Name",
    "businessName":   "Business Name",
    "email":          "Email",
    "phone":          "Phone",
    "phoneNumber":    "Phone",
    "phone_number":   "Phone",
    "address":        "Mailing Address",
    "street":         "Street Address",
    "city":           "City",
    "state":          "State",
    "zip":            "Zip Code",
    "zipCode":        "Zip Code",
    "zip_code":       "Zip Code",
    "fein":           "FEIN",
    "ein":            "FEIN",
    "taxId":          "FEIN",
    "website":        "Website",
    "notes":          "Notes",
    "status":         "Lead Status",
    "leadSource":     "Lead Source",
    "lead_source":    "Lead Source",
    "createdAt":      "Application Date",
    "created_at":     "Application Date",
}

def parse_agencyzoom_contact(contact):
    """Flatten an AZ contact/lead dict to our label format."""
    flat = {}
    for az_key, label in AZ_FIELD_MAP.items():
        val = contact.get(az_key)
        if val and str(val).strip():
            flat[label] = str(val).strip()

    # Build full name / business name fallback
    if "Business Name" not in flat:
        first = flat.get("First Name", "")
        last  = flat.get("Last Name", "")
        if first or last:
            flat["Business Name"] = f"{first} {last}".strip()

    # Pass through any extra fields not in the map
    for k, v in contact.items():
        if k not in AZ_FIELD_MAP and v and str(v).strip():
            label = re.sub(r"([a-z])([A-Z])", r"\1 \2", k).replace("_", " ").title()
            if label not in flat:
                flat[label] = str(v).strip()

    return flat

def fetch_agencyzoom_data():
    """Pull contacts/leads from Agency Zoom API. Returns list of flat dicts."""
    api_key    = CONFIG["AZ_API_KEY"]
    api_secret = CONFIG["AZ_API_SECRET"]
    base       = CONFIG["AZ_API_BASE"].rstrip("/")
    if not api_key:
        raise ValueError("AZ_API_KEY not set in .env")

    headers = {
        "Authorization": f"Bearer {api_key}",
        "X-API-Key":     api_key,
        "Content-Type":  "application/json",
        "Accept":        "application/json",
    }
    if api_secret:
        headers["X-API-Secret"] = api_secret

    # Try common endpoint patterns
    endpoints = [
        f"{base}/v1/contacts",
        f"{base}/v2/contacts",
        f"{base}/contacts",
        f"{base}/v1/leads",
        f"{base}/v2/leads",
        f"{base}/leads",
    ]

    results = []
    last_err = None
    for url in endpoints:
        try:
            resp = http_requests.get(url, headers=headers,
                                     params={"limit": 100, "page": 1},
                                     timeout=15)
            if resp.status_code == 404:
                continue
            resp.raise_for_status()
            data = resp.json()
            # Handle various response shapes
            if isinstance(data, list):
                results = data
            elif isinstance(data, dict):
                for key in ("data", "content", "contacts", "leads", "results", "items"):
                    if key in data and isinstance(data[key], list):
                        results = data[key]
                        break
            if results:
                logger.info(f"[AgencyZoom] Connected via {url} — {len(results)} records")
                return results
        except Exception as e:
            last_err = e
            continue

    raise ConnectionError(f"Could not connect to Agency Zoom API. Last error: {last_err}\n"
                          f"Please verify AZ_API_BASE and AZ_API_KEY in your .env file.")

def pull_agencyzoom():
    """Pull new contacts from Agency Zoom. Returns (new_count, details)."""
    if not get_enabled_forms(ftype="agencyzoom") and not CONFIG["AZ_API_KEY"]:
        return 0, []
    if not CONFIG["AZ_API_KEY"]:
        return 0, [{"error": "AZ_API_KEY not set"}]
    try:
        contacts = fetch_agencyzoom_data()
        known    = get_known_external_ids()
        total    = 0
        for c in contacts:
            ext_id = f"az_{c.get('id', c.get('contactId', c.get('leadId', '')))}"
            if not ext_id or ext_id in known:
                continue
            flat      = parse_agencyzoom_contact(c)
            applicant = extract_applicant_name(flat)
            save_submission(applicant, flat, external_id=ext_id,
                            form_id="agencyzoom", source="agencyzoom")
            known.add(ext_id)
            total += 1
        log_pull("agencyzoom", total)
        logger.info(f"[AgencyZoom] {total} new contacts imported")
        return total, [{"source": "agencyzoom", "fetched": len(contacts), "new": total}]
    except Exception as e:
        log_pull("agencyzoom", 0, str(e))
        logger.error(f"[AgencyZoom] {e}")
        return 0, [{"error": str(e)}]


# ─────────────────────────────────────────────────────────────────────────────
# ── SOURCE 4: FILE UPLOAD (PDF, Excel, Word, CSV, Image) ─────────────────────
# ─────────────────────────────────────────────────────────────────────────────
def extract_text_from_pdf(file_bytes):
    """Extract fillable field values OR all text from an uploaded PDF."""
    reader = PdfReader(io.BytesIO(file_bytes))
    fields = reader.get_fields()
    if fields:
        flat = {}
        for k, v in fields.items():
            val = v.get("/V", "")
            if isinstance(val, list): val = ", ".join(str(x) for x in val if x)
            if val and str(val).strip() not in ("", "/Off", "/No"):
                flat[k] = str(val).strip()
        if flat:
            return flat
    # Fallback: extract raw text and let AI parse it
    text = "\n".join(page.extract_text() or "" for page in reader.pages)
    return {"_raw_text": text[:8000]}

def extract_text_from_excel(file_bytes, filename="file.xlsx"):
    """Extract rows from Excel or CSV."""
    if not OPENPYXL_OK:
        raise ImportError("openpyxl not installed — run: pip install openpyxl")
    wb   = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws   = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {}
    headers = [str(h).strip() if h else f"col_{i}" for i, h in enumerate(rows[0])]
    # Take first data row (or merge all if multiple rows)
    data_rows = [r for r in rows[1:] if any(c for c in r)]
    if len(data_rows) == 1:
        return {headers[i]: str(v).strip() for i, v in enumerate(data_rows[0]) if v}
    # Multiple rows → stringify for AI
    text_lines = [", ".join(str(v) for v in r if v) for r in data_rows]
    return {"_raw_text": "\n".join([", ".join(headers)] + text_lines)[:8000]}

def extract_text_from_csv(file_bytes):
    """Extract rows from CSV."""
    text   = file_bytes.decode("utf-8", errors="replace")
    reader = csv.DictReader(io.StringIO(text))
    rows   = list(reader)
    if not rows:
        return {}
    if len(rows) == 1:
        return {k.strip(): str(v).strip() for k, v in rows[0].items() if v}
    text_out = text[:8000]
    return {"_raw_text": text_out}

def extract_text_from_word(file_bytes):
    """Extract text from a .docx Word document."""
    if not DOCX_OK:
        raise ImportError("python-docx not installed — run: pip install python-docx")
    doc  = DocxDocument(io.BytesIO(file_bytes))
    text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    # Also extract tables
    for table in doc.tables:
        for row in table.rows:
            text += "\n" + " | ".join(c.text.strip() for c in row.cells if c.text.strip())
    return {"_raw_text": text[:8000]}

def extract_structured_data_with_ai(raw_dict, filename="uploaded file"):
    """Use GPT-4o to convert raw text or semi-structured data into a clean flat dict."""
    client = OpenAI(api_key=CONFIG["OPENAI_API_KEY"])

    # If already structured (no _raw_text key), just return as-is
    if "_raw_text" not in raw_dict:
        return raw_dict

    raw_text = raw_dict["_raw_text"]

    response = client.chat.completions.create(
        model=CONFIG["OPENAI_MODEL"],
        temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system",
             "content": "You are an expert at reading insurance application forms. Extract all applicant data into a flat JSON object. Keys should be human-readable field names."},
            {"role": "user",
             "content": f"""Extract all insurance applicant data from this {filename}.
Return a flat JSON object with field names as keys (e.g. "Business Name", "FEIN", "Mailing Address", etc.).

Document content:
{raw_text}

Return JSON: {{"Field Name": "value", ...}}"""}
        ]
    )
    try:
        return json.loads(response.choices[0].message.content)
    except Exception:
        return raw_dict

def extract_from_image_with_ai(file_bytes, content_type="image/jpeg"):
    """Use GPT-4o Vision to extract form data from an image/scanned PDF."""
    client    = OpenAI(api_key=CONFIG["OPENAI_API_KEY"])
    b64_image = base64.b64encode(file_bytes).decode("utf-8")
    response  = client.chat.completions.create(
        model=CONFIG["OPENAI_MODEL"],
        temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system",
             "content": "You are an expert at reading insurance application forms. Extract all form data from this image."},
            {"role": "user",
             "content": [
                 {"type": "text",
                  "text": "Extract all insurance applicant data from this form image. Return a flat JSON object with field names as keys.\n\nReturn JSON: {\"Field Name\": \"value\", ...}"},
                 {"type": "image_url",
                  "image_url": {"url": f"data:{content_type};base64,{b64_image}", "detail": "high"}}
             ]}
        ]
    )
    try:
        return json.loads(response.choices[0].message.content)
    except Exception:
        return {"_raw_text": "Could not parse image"}

def extract_file_data(file_bytes, filename, content_type):
    """Route file to the right extractor, then optionally run AI cleanup."""
    fn_lower = filename.lower()
    ct_lower = (content_type or "").lower()

    if fn_lower.endswith(".pdf"):
        raw = extract_text_from_pdf(file_bytes)
        return extract_structured_data_with_ai(raw, filename)

    elif fn_lower.endswith((".xlsx", ".xlsm", ".xls")):
        raw = extract_text_from_excel(file_bytes, filename)
        return extract_structured_data_with_ai(raw, filename)

    elif fn_lower.endswith(".csv"):
        raw = extract_text_from_csv(file_bytes)
        return extract_structured_data_with_ai(raw, filename)

    elif fn_lower.endswith(".docx") or fn_lower.endswith(".doc"):
        raw = extract_text_from_word(file_bytes)
        return extract_structured_data_with_ai(raw, filename)

    elif fn_lower.endswith((".txt",)):
        text = file_bytes.decode("utf-8", errors="replace")
        raw  = {"_raw_text": text[:8000]}
        return extract_structured_data_with_ai(raw, filename)

    elif ("image" in ct_lower or fn_lower.endswith((".png", ".jpg", ".jpeg", ".tiff", ".bmp", ".gif"))):
        return extract_from_image_with_ai(file_bytes, content_type or "image/jpeg")

    else:
        raise ValueError(f"Unsupported file type: {filename}")


# ─────────────────────────────────────────────────────────────────────────────
# AUTO-POLL SCHEDULER (background thread, all sources)
# ─────────────────────────────────────────────────────────────────────────────
_poll_lock   = threading.Lock()
_poll_status = {}   # source → {"running": bool, "last_run": iso, "last_new": int}

def pull_all_sources(manual=False):
    """Pull from all enabled sources. Safe to call from multiple threads."""
    if not _poll_lock.acquire(blocking=False):
        logger.info("[AutoPoll] Already running, skipping")
        return {"skipped": True}

    results = {}
    try:
        # JotForm
        if CONFIG["JOTFORM_API_KEY"]:
            try:
                new, detail = pull_jotform()
                results["jotform"] = {"new": new, "detail": detail}
                _poll_status["jotform"] = {"last_run": datetime.now().isoformat(), "last_new": new}
            except Exception as e:
                results["jotform"] = {"error": str(e)}

        # Google Forms
        if Path(CONFIG["GOOGLE_CREDENTIALS_FILE"]).exists() and GSPREAD_OK:
            try:
                new, detail = pull_google_forms()
                results["google_forms"] = {"new": new, "detail": detail}
                _poll_status["google_forms"] = {"last_run": datetime.now().isoformat(), "last_new": new}
            except Exception as e:
                results["google_forms"] = {"error": str(e)}

        # Agency Zoom
        if CONFIG["AZ_API_KEY"]:
            try:
                new, detail = pull_agencyzoom()
                results["agencyzoom"] = {"new": new, "detail": detail}
                _poll_status["agencyzoom"] = {"last_run": datetime.now().isoformat(), "last_new": new}
            except Exception as e:
                results["agencyzoom"] = {"error": str(e)}

        total_new = sum(v.get("new", 0) for v in results.values() if isinstance(v, dict))
        if total_new or manual:
            logger.info(f"[AutoPoll] Completed — {total_new} new submission(s)")
    finally:
        _poll_lock.release()

    return results

def _scheduler_loop():
    """Background thread — polls every POLL_INTERVAL seconds."""
    interval = CONFIG["POLL_INTERVAL"]
    logger.info(f"[Scheduler] Auto-poll every {interval}s")
    # Brief initial delay to let the server start
    time.sleep(10)
    while True:
        try:
            pull_all_sources()
        except Exception as e:
            logger.error(f"[Scheduler] {e}")
        time.sleep(interval)


# ─────────────────────────────────────────────────────────────────────────────
# OPENAI FIELD MAPPING (upgraded with strict mode, agent instructions, confidence)
# ─────────────────────────────────────────────────────────────────────────────
def map_fields_with_ai(form_data, pdf_fields, insurer_name,
                        insurer_prompt="", agent_instructions="", strict_mode=False):
    client = OpenAI(api_key=CONFIG["OPENAI_API_KEY"])

    # ── Layer 0: Technical role — ALWAYS FIRST, never overridden ─────────────
    # This must come before any other instructions so the model understands
    # its primary task is to produce a structured JSON mapping.
    system_parts = [
        f"You are an expert commercial insurance form-completion agent. "
        f"Your current task is to map applicant data to the exact PDF AcroForm field names "
        f"for the {insurer_name} form and return a single structured JSON object. "
        f"You MUST return valid JSON only — no markdown fences, no prose outside the JSON. "
        f"IMPORTANT: When data is missing, use value=\"MISSING_INFORMATION\" and is_missing=true in the JSON. "
        f"Do NOT write 'FLAG: MISSING DATA' — that notation is for human agents; here we use the JSON flags."
    ]

    # ── Layer 1: Universal quality rules ─────────────────────────────────────
    # Use the compiled (token-efficient) version if available; fall back to full text.
    # The compiled version is ~300 tokens vs ~1800 for the full prompt.
    if get_setting("universal_prompt_enabled", "1") == "1":
        compiled   = get_setting("universal_prompt_compiled", "")
        if compiled.strip():
            quality_rules = compiled.strip()
        else:
            quality_rules = get_setting("universal_prompt", DEFAULT_UNIVERSAL_PROMPT).strip()
        if quality_rules:
            system_parts.append(
                "QUALITY RULES (apply when deciding field values; "
                "JSON format always takes precedence):\n" + quality_rules
            )

    # ── Layer 2: Company-specific insurer context ─────────────────────────────
    if insurer_prompt and insurer_prompt.strip():
        system_parts.append(f"\nINSURER-SPECIFIC CONTEXT for {insurer_name}:\n{insurer_prompt.strip()}")
    if agent_instructions and agent_instructions.strip():
        system_parts.append(f"\nAGENT INSTRUCTIONS (override these take priority over defaults):\n{agent_instructions.strip()}")
    if strict_mode:
        system_parts.append("""
STRICT DATA-ONLY MODE IS ACTIVE — CRITICAL RULES:
1. You MUST only use data explicitly provided in the applicant data below.
2. You MUST NOT infer, estimate, assume, or use general/common knowledge.
3. You MUST NOT use industry defaults, formatting assumptions, or contextual completion.
4. If a field value cannot be found directly in the provided data, set value to "MISSING_INFORMATION" and is_missing to true.
5. Confidence must be 0.0 for any missing field.
6. Every non-missing field must cite its exact source key from the applicant data.
""")
    else:
        system_parts.append("""
INTELLIGENCE MODE IS ACTIVE:
- You may use intelligent inference where confidence is high.
- You may apply formatting normalization (dates, phone numbers, currency).
- You may use contextual completion when the intent is clear.
- You may reference insurer-specific defaults from the context provided.
- Always assign an honest confidence score reflecting your certainty.
""")

    # Confidence scoring guidelines (included in prompt)
    confidence_guide = """
CONFIDENCE SCORING RULES:
- 0.95-1.0: Direct exact match from source data field
- 0.80-0.94: Clear match with minor formatting normalization applied
- 0.65-0.79: Inferred/mapped from a related or similar field
- 0.40-0.64: AI inference with moderate confidence
- 0.10-0.39: Low confidence guess
- 0.0: Missing (strict mode only — field not found in data)
"""
    system_parts.append(confidence_guide)

    required_json_format = '''{
  "fields": {
    "PDF Field Name": {
      "value": "the filled value, or MISSING_INFORMATION if unavailable",
      "confidence": 0.95,
      "source": "exact description e.g. JotForm businessName field, or Agent instruction default",
      "reasoning": "one-line explanation",
      "is_missing": false
    }
  },
  "conflicts": [
    {
      "field": "field name",
      "values": [{"source": "...", "value": "..."}],
      "description": "brief description of the conflict"
    }
  ],
  "missing_fields": ["list of field names that could not be filled"]
}'''

    user_content = f"""Applicant data (source: {', '.join(set(str(k)[:30] for k in list(form_data.keys())[:5]))} etc.):
{json.dumps(form_data, indent=2)}

Fill **{insurer_name}** PDF. All fields to fill:
{chr(10).join(f'- {f}' for f in pdf_fields)}

{'STRICT MODE: Only use data explicitly present above. Mark anything else as MISSING_INFORMATION.' if strict_mode else 'INTELLIGENCE MODE: Use best judgment and cite your sources and confidence.'}

Return this exact JSON structure:
{required_json_format}"""

    response = client.chat.completions.create(
        model=CONFIG["OPENAI_MODEL"],
        temperature=0,
        response_format={"type": "json_object"},
        messages=[
            {"role": "system", "content": "\n\n".join(system_parts)},
            {"role": "user",   "content": user_content}
        ],
    )

    try:
        raw = json.loads(response.choices[0].message.content)
        # Normalize: handle models that return flat dict instead of new format
        if "fields" not in raw:
            # Old-style flat dict — wrap it
            fields = {}
            for k, v in raw.items():
                fields[k] = {"value": str(v), "confidence": 0.75, "source": "AI mapping",
                             "reasoning": "Legacy format response", "is_missing": False}
            raw = {"fields": fields, "conflicts": [], "missing_fields": []}
        # Ensure all fields have required keys
        for fname, fdata in raw.get("fields", {}).items():
            if not isinstance(fdata, dict):
                raw["fields"][fname] = {"value": str(fdata), "confidence": 0.7,
                                        "source": "AI", "reasoning": "", "is_missing": False}
            else:
                fdata.setdefault("confidence", 0.7)
                fdata.setdefault("source", "AI mapping")
                fdata.setdefault("reasoning", "")
                fdata.setdefault("is_missing", fdata.get("value") == "MISSING_INFORMATION")
    except Exception as e:
        logger.error(f"map_fields_with_ai parse error: {e}")
        raw = {"fields": {}, "conflicts": [], "missing_fields": list(pdf_fields)}

    filled_count  = sum(1 for f in raw["fields"].values() if not f.get("is_missing"))
    missing_count = len(raw.get("missing_fields", []))
    avg_conf = (sum(f.get("confidence", 0) for f in raw["fields"].values() if not f.get("is_missing")) /
                max(filled_count, 1))
    logger.info(f"  OpenAI: {filled_count} filled, {missing_count} missing, avg confidence={avg_conf:.2f} [{insurer_name}]")
    return raw


# ─────────────────────────────────────────────────────────────────────────────
# PDF FILLING
# ─────────────────────────────────────────────────────────────────────────────
def fill_pdf(mapping, template_path):
    reader   = PdfReader(template_path)
    existing = reader.get_fields() or {}
    to_write = {k: v for k, v in mapping.items()
                if k in existing and v and str(existing[k].get("/FT", "")) != "/Sig"}
    writer = PdfWriter()
    writer.append(reader)
    for page in writer.pages:
        try:
            writer.update_page_form_field_values(page, to_write, auto_regenerate=False)
        except Exception:
            pass
    buf = io.BytesIO()
    writer.write(buf)
    return buf.getvalue()

def save_filled_pdf(sub_id, ins_id, pdf_bytes):
    dest_dir = FILLED_DIR / str(sub_id)
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest = dest_dir / f"{ins_id}.pdf"
    dest.write_bytes(pdf_bytes)
    return str(dest)


# ─────────────────────────────────────────────────────────────────────────────
# EMAIL
# ─────────────────────────────────────────────────────────────────────────────
def send_email(filled_pdfs, applicant):
    # Use the configurable recipients list (managed by admin in System Setup)
    raw_recipients = get_setting("report_recipients", CONFIG.get("RECIPIENT_EMAIL", ""))
    recipients = [e.strip() for e in raw_recipients.split(",") if e.strip()]
    if not recipients:
        recipients = [CONFIG["RECIPIENT_EMAIL"]]

    names   = ", ".join(n for n, _ in filled_pdfs)
    subject = f"Garage App — {applicant} — {len(filled_pdfs)} Insurer(s) — {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    body    = (f"Applicant: {applicant}\n"
               f"Submitted: {datetime.now().strftime('%B %d, %Y at %H:%M')}\n"
               f"Insurers:  {names}\n\n{len(filled_pdfs)} filled PDF(s) attached.\n\n— Auto-Fill System")
    msg = MIMEMultipart()
    msg["From"]    = CONFIG["SMTP_USER"]
    msg["To"]      = ", ".join(recipients)
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))
    ts   = datetime.now().strftime("%Y%m%d_%H%M")
    safe = re.sub(r"[^a-zA-Z0-9]+", "_", applicant)
    for ins_name, pdf_bytes in filled_pdfs:
        fname = f"{re.sub(r'[^a-zA-Z0-9]+','_',ins_name)}_{safe}_{ts}.pdf"
        part  = MIMEBase("application", "octet-stream")
        part.set_payload(pdf_bytes)
        encoders.encode_base64(part)
        part.add_header("Content-Disposition", f'attachment; filename="{fname}"')
        msg.attach(part)
    with smtplib.SMTP(CONFIG["SMTP_HOST"], CONFIG["SMTP_PORT"]) as s:
        s.ehlo()
        s.starttls()
        s.login(CONFIG["SMTP_USER"], CONFIG["SMTP_PASSWORD"])
        s.sendmail(CONFIG["SMTP_USER"], recipients, msg.as_string())
    logger.info(f"Email sent to {', '.join(recipients)}")


# ─────────────────────────────────────────────────────────────────────────────
# BACKGROUND FILL JOB — parallel multi-insurer with learned corrections
# ─────────────────────────────────────────────────────────────────────────────
def _fill_one_insurer(ins, form_data, sub_id, agent_instructions, strict_mode):
    """Fill a single insurer PDF. Returns (ins, result_dict, error_str_or_None)."""
    try:
        # Use cached field scan so we don't re-parse the PDF on every fill
        pdf_fields = get_pdf_fields_cached(ins["pdf"])

        # Call OpenAI to map form data → PDF fields
        result        = map_fields_with_ai(
            form_data, pdf_fields, ins["name"],
            ins.get("prompt", ""), agent_instructions, strict_mode
        )
        fields_dict    = result.get("fields", {})
        conflicts      = result.get("conflicts", [])
        missing_fields = result.get("missing_fields", [])

        # ── Apply learned human corrections (override AI when we have a match) ──
        corrections = get_field_corrections(ins["id"])
        for field_name, learned_value in corrections.items():
            if field_name in fields_dict:
                fields_dict[field_name] = {
                    "value":      learned_value,
                    "confidence": 1.0,
                    "source":     "Learned from human override",
                    "reasoning":  "Auto-applied from correction history",
                    "is_missing": False,
                }

        # Build flat mapping for PDF filling (skip missing/empty)
        flat_mapping = {
            fname: fdata["value"]
            for fname, fdata in fields_dict.items()
            if not fdata.get("is_missing") and fdata.get("value") not in ("", "MISSING_INFORMATION", None)
        }

        # Compute confidence stats
        conf_values = [f["confidence"] for f in fields_dict.values() if not f.get("is_missing")]
        avg_conf    = round(sum(conf_values) / max(len(conf_values), 1), 3)

        # Persist structured results + audit log
        save_fill_results(sub_id, ins["id"], strict_mode, agent_instructions,
                          fields_dict, conflicts, missing_fields)
        for fname, fdata in fields_dict.items():
            if fdata.get("is_missing"):
                add_audit_entry(sub_id, ins["id"], fname, "missing_flagged",
                                None, "MISSING_INFORMATION", fdata.get("source", ""),
                                0.0, strict_mode)
            else:
                add_audit_entry(sub_id, ins["id"], fname, "autofill",
                                None, fdata.get("value", ""),
                                fdata.get("source", "AI"), fdata.get("confidence", 0.7),
                                strict_mode)
        for conflict in conflicts:
            add_audit_entry(sub_id, ins["id"], conflict.get("field", ""),
                            "conflict_resolved", None, str(conflict),
                            "Multiple sources", 0.5, strict_mode)

        # Write the filled PDF to disk
        pdf_bytes = fill_pdf(flat_mapping, ins["pdf"])
        file_path = save_filled_pdf(sub_id, ins["id"], pdf_bytes)

        return ins, {
            "status":         "done",
            "file":           file_path,
            "pdf_bytes":      pdf_bytes,
            "confidence_avg": avg_conf,
            "missing_count":  len(missing_fields),
            "conflict_count": len(conflicts),
        }, None
    except Exception as e:
        logger.error(f"{ins['name']}: {e}\n{traceback.format_exc()}")
        return ins, {"status": "error", "error": str(e)}, str(e)


def run_fill_job(sub_id, insurer_ids, agent_instructions="", strict_mode=False):
    sub = get_submission(sub_id)
    if not sub:
        return

    # Persist agent instructions + strict mode onto the submission record
    with get_db() as db:
        try:
            db.execute("UPDATE submissions SET agent_instructions=?, strict_mode=? WHERE id=?",
                       (agent_instructions, int(strict_mode), sub_id))
            db.commit()
        except Exception:
            pass

    form_data = get_form_data(sub)
    applicant = sub["applicant"] or extract_applicant_name(form_data)
    selected  = [i for i in load_insurers() if i["id"] in insurer_ids]

    # Build the initial jobs list with every insurer marked pending
    job_map = {i["id"]: {
        "insurer": i["name"], "id": i["id"], "status": "pending",
        "file": None, "confidence_avg": None, "missing_count": 0, "conflict_count": 0
    } for i in selected}
    update_submission(sub_id, "processing", list(job_map.values()))

    # ── Parallel fill — all insurers run simultaneously ───────────────────────
    filled_pdfs = []
    max_workers = min(len(selected), 5)   # cap at 5 concurrent OpenAI calls
    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {
            pool.submit(_fill_one_insurer, ins, form_data, sub_id, agent_instructions, strict_mode): ins
            for ins in selected
        }
        for future in as_completed(futures):
            ins, outcome, error = future.result()
            job = job_map[ins["id"]]
            job.update({k: v for k, v in outcome.items() if k != "pdf_bytes"})
            if error is None:
                filled_pdfs.append((ins["name"], outcome["pdf_bytes"]))
                logger.info(
                    f"✓ {ins['name']} (conf={outcome['confidence_avg']}, "
                    f"missing={outcome['missing_count']}, conflicts={outcome['conflict_count']})"
                )
            # Push live status update after each insurer completes
            update_submission(sub_id, "processing", list(job_map.values()))

    # ── Email all filled PDFs in one message ─────────────────────────────────
    if filled_pdfs:
        try:
            send_email(filled_pdfs, applicant)
            overall = "done"
        except Exception as e:
            logger.error(f"Email error: {e}")
            overall = "email_failed"
    else:
        overall = "error"

    update_submission(sub_id, overall, list(job_map.values()))
    logger.info(f"Job finished — submission #{sub_id} → {overall}")


# ─────────────────────────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────
# ROUTES
# ─────────────────────────────────────────────────────────────────────────────
# ─────────────────────────────────────────────────────────────────────────────

# ── Submissions ───────────────────────────────────────────────────────────────

@app.route("/api/submissions", methods=["GET"])
def api_submissions():
    source = request.args.get("source")
    rows   = list_submissions(source=source)
    return jsonify([{
        "id": r["id"], "applicant": r["applicant"],
        "form_id": r.get("form_id"), "source": r.get("source", "jotform"),
        "received_at": r["received_at"], "status": r["status"],
        "updated_at": r["updated_at"], "jobs": json.loads(r["jobs"]),
    } for r in rows])


@app.route("/api/submissions/<int:sub_id>", methods=["GET"])
def api_submission_detail(sub_id):
    sub = get_submission(sub_id)
    if not sub:
        return jsonify({"error": "not found"}), 404
    form_data = get_form_data(sub)
    return jsonify({
        "id":                 sub["id"],
        "applicant":          sub["applicant"],
        "form_id":            sub.get("form_id"),
        "source":             sub.get("source", "jotform"),
        "received_at":        sub["received_at"],
        "status":             sub["status"],
        "updated_at":         sub["updated_at"],
        "jobs":               json.loads(sub["jobs"]),
        "form_data":          form_data,
        "agent_instructions": sub.get("agent_instructions", ""),
        "strict_mode":        bool(sub.get("strict_mode", 0)),
    })


# ── Agent instructions + strict mode save ────────────────────────────────────

@app.route("/api/submissions/<int:sub_id>/instructions", methods=["POST"])
def api_save_instructions(sub_id):
    body        = request.get_json(force=True) or {}
    agent_instr = body.get("agent_instructions", "").strip()
    strict_mode = bool(body.get("strict_mode", False))
    if not get_submission(sub_id):
        return jsonify({"error": "not found"}), 404
    with get_db() as db:
        try:
            db.execute("UPDATE submissions SET agent_instructions=?, strict_mode=? WHERE id=?",
                       (agent_instr, int(strict_mode), sub_id))
            db.commit()
        except Exception as e:
            return jsonify({"error": str(e)}), 500
    return jsonify({"status": "saved", "strict_mode": strict_mode,
                    "has_instructions": bool(agent_instr)})


# ── Fill results (per submission + insurer) ───────────────────────────────────

@app.route("/api/submissions/<int:sub_id>/fill-results/<ins_id>", methods=["GET"])
def api_fill_results(sub_id, ins_id):
    r = get_fill_results(sub_id, ins_id)
    if not r:
        return jsonify({"error": "No fill results found"}), 404
    return jsonify(r)


# ── Field override ────────────────────────────────────────────────────────────

@app.route("/api/submissions/<int:sub_id>/override", methods=["POST"])
def api_override_field(sub_id):
    body       = request.get_json(force=True) or {}
    ins_id     = body.get("ins_id", "").strip()
    field_name = body.get("field_name", "").strip()
    new_value  = body.get("new_value", "").strip()
    agent_note = body.get("agent_note", "").strip()
    if not all([ins_id, field_name, new_value is not None]):
        return jsonify({"error": "ins_id, field_name, new_value required"}), 400
    r = get_fill_results(sub_id, ins_id)
    if not r:
        return jsonify({"error": "Fill results not found — fill the PDF first"}), 404
    fields    = r["fields"]
    old_value = fields.get(field_name, {}).get("value", "")
    fields[field_name] = {
        "value":      new_value,
        "confidence": 1.0,
        "source":     "Manual Override by Agent",
        "reasoning":  f"Agent override: {agent_note}" if agent_note else "Agent manual override",
        "is_missing": False,
    }
    strict_mode = bool(r.get("strict_mode", False))
    save_fill_results(sub_id, ins_id, strict_mode, r.get("agent_instructions", ""),
                      fields, r["conflicts"], r["missing_fields"])
    add_audit_entry(sub_id, ins_id, field_name, "override",
                    old_value, new_value, "Manual Override", 1.0, strict_mode, agent_note)
    # ── Learn from this correction — auto-apply it on future fills ──
    save_field_correction(ins_id, field_name, new_value)
    logger.info(f"Override: sub#{sub_id} ins={ins_id} field={field_name} '{old_value}'->'{new_value}' (correction saved)")
    return jsonify({"status": "overridden", "field": field_name,
                    "old_value": old_value, "new_value": new_value})


# ── Audit log ─────────────────────────────────────────────────────────────────

@app.route("/api/audit-log", methods=["GET"])
def api_audit_log():
    sub_id = request.args.get("sub_id", type=int)
    limit  = request.args.get("limit", 200, type=int)
    return jsonify(get_audit_log(sub_id=sub_id, limit=limit))


# ── Fill trigger ──────────────────────────────────────────────────────────────

@app.route("/api/fill", methods=["POST"])
def api_fill():
    body           = request.get_json(force=True) or {}
    sub_id         = body.get("submission_id")
    insurer_ids    = body.get("insurer_ids", [])
    agent_instr    = body.get("agent_instructions", "").strip()
    strict_mode    = bool(body.get("strict_mode", False))
    if not sub_id or not insurer_ids:
        return jsonify({"error": "submission_id and insurer_ids required"}), 400
    if not get_submission(sub_id):
        return jsonify({"error": "submission not found"}), 404
    valid = {i["id"] for i in load_insurers() if i.get("enabled") and Path(i["pdf"]).exists()}
    bad   = [i for i in insurer_ids if i not in valid]
    if bad:
        return jsonify({"error": f"Unknown/disabled insurers: {bad}"}), 400
    threading.Thread(
        target=run_fill_job,
        args=(sub_id, insurer_ids, agent_instr, strict_mode),
        daemon=True
    ).start()
    return jsonify({"status": "started", "submission_id": sub_id,
                    "insurers": insurer_ids, "strict_mode": strict_mode}), 202


# ─────────────────────────────────────────────────────────────────────────────
# SETTINGS API  (universal prompt, editable in UI)
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/api/debug/config", methods=["GET"])
def api_debug_config():
    """
    Shows exactly what values are loaded — keys masked, presence shown.
    Visit http://localhost:5000/api/debug/config to diagnose .env issues.
    """
    def mask(val, placeholder):
        if not val or val == placeholder:
            return "❌ NOT SET"
        return "✅ " + val[:4] + "…" + val[-3:] if len(val) > 10 else "✅ SET"

    env_file = Path(__file__).parent / ".env"
    return jsonify({
        ".env_file_exists":  env_file.exists(),
        ".env_file_path":    str(env_file),
        "OPENAI_API_KEY":    mask(CONFIG["OPENAI_API_KEY"],  "YOUR_OPENAI_API_KEY"),
        "OPENAI_MODEL":      CONFIG["OPENAI_MODEL"],
        "SMTP_USER":         mask(CONFIG["SMTP_USER"],       "YOUR_GMAIL@gmail.com"),
        "SMTP_PASSWORD":     mask(CONFIG["SMTP_PASSWORD"],   "YOUR_APP_PASSWORD"),
        "SMTP_HOST":         CONFIG["SMTP_HOST"],
        "SMTP_PORT":         CONFIG["SMTP_PORT"],
        "RECIPIENT_EMAIL":   CONFIG["RECIPIENT_EMAIL"],
        "JOTFORM_API_KEY":   mask(CONFIG["JOTFORM_API_KEY"], ""),
        "AZ_API_KEY":        mask(CONFIG["AZ_API_KEY"],      ""),
        "AZ_API_SECRET":     mask(CONFIG["AZ_API_SECRET"],   ""),
        "AZ_API_BASE":       CONFIG["AZ_API_BASE"],
        "GOOGLE_CREDENTIALS_FILE": CONFIG["GOOGLE_CREDENTIALS_FILE"],
        "google_creds_exists": Path(CONFIG["GOOGLE_CREDENTIALS_FILE"]).exists(),
        "DATA_DIR":          CONFIG["DATA_DIR"] or "(default — same folder as app.py)",
        "DB_PATH":           CONFIG["DB_PATH"],
        "POLL_INTERVAL":     CONFIG["POLL_INTERVAL"],
        "PORT":              CONFIG["PORT"],
    })


@app.route("/api/settings/universal-prompt", methods=["GET"])
def api_get_universal_prompt():
    return jsonify({"text": get_setting("universal_prompt", DEFAULT_UNIVERSAL_PROMPT)})

@app.route("/api/settings/universal-prompt", methods=["POST"])
def api_save_universal_prompt():
    data = request.get_json() or {}
    text = data.get("text", "").strip()
    if not text:
        return jsonify({"error": "text is required"}), 400
    set_setting("universal_prompt", text)
    # Mark compiled version as stale so UI shows "Compile" button
    set_setting("universal_prompt_stale", "1")
    logger.info("Universal prompt updated — compiled version is now stale")
    return jsonify({"ok": True, "stale": True})

@app.route("/api/settings/universal-prompt/reset", methods=["POST"])
def api_reset_universal_prompt():
    set_setting("universal_prompt", DEFAULT_UNIVERSAL_PROMPT)
    set_setting("universal_prompt_stale", "1")
    return jsonify({"ok": True, "text": DEFAULT_UNIVERSAL_PROMPT})

@app.route("/api/settings/universal-prompt/compile", methods=["POST"])
def api_compile_universal_prompt():
    """Compress the full universal prompt into a short directive set (one API call)."""
    full_text = get_setting("universal_prompt", DEFAULT_UNIVERSAL_PROMPT)
    if not full_text.strip():
        return jsonify({"error": "No universal prompt to compile"}), 400
    try:
        compiled = compile_universal_prompt(full_text)
        set_setting("universal_prompt_stale", "0")
        compiled_at = get_setting("universal_prompt_compiled_at", "")
        return jsonify({
            "ok":          True,
            "compiled":    compiled,
            "compiled_at": compiled_at,
            "tokens_saved_estimate": max(0, len(full_text.split()) - len(compiled.split())),
        })
    except Exception as e:
        logger.error(f"Compile error: {e}")
        return jsonify({"error": str(e)}), 500

@app.route("/api/settings/universal-prompt/status", methods=["GET"])
def api_universal_prompt_status():
    """Returns current compiled version + staleness + enabled flag for the UI."""
    return jsonify({
        "compiled":    get_setting("universal_prompt_compiled", ""),
        "compiled_at": get_setting("universal_prompt_compiled_at", ""),
        "stale":       get_setting("universal_prompt_stale", "1") == "1",
        "has_compiled": bool(get_setting("universal_prompt_compiled", "")),
        "enabled":     get_setting("universal_prompt_enabled", "1") == "1",
    })

@app.route("/api/settings/universal-prompt/toggle", methods=["POST"])
def api_toggle_universal_prompt():
    current = get_setting("universal_prompt_enabled", "1")
    new_val = "0" if current == "1" else "1"
    set_setting("universal_prompt_enabled", new_val)
    logger.info(f"Universal prompt {'enabled' if new_val=='1' else 'DISABLED'}")
    return jsonify({"enabled": new_val == "1"})

@app.route("/api/debug/fill", methods=["POST"])
def api_debug_fill():
    """
    Dry-run fill: calls OpenAI and returns the raw AI response + field match stats
    without writing any files. Useful for diagnosing why fields aren't being filled.
    POST body: { "sub_id": 1, "ins_id": "amwins" }
    """
    data   = request.get_json() or {}
    sub_id = data.get("sub_id")
    ins_id = data.get("ins_id")
    if not sub_id or not ins_id:
        return jsonify({"error": "sub_id and ins_id required"}), 400
    sub = get_submission(sub_id)
    if not sub:
        return jsonify({"error": "submission not found"}), 404
    ins = next((i for i in load_insurers() if i["id"] == ins_id), None)
    if not ins:
        return jsonify({"error": "insurer not found"}), 404

    form_data  = get_form_data(sub)
    pdf_fields = get_pdf_fields(ins["pdf"])
    result     = map_fields_with_ai(
        form_data, pdf_fields, ins["name"],
        ins.get("prompt", ""),
        sub.get("agent_instructions", ""),
        bool(sub.get("strict_mode"))
    )

    fields_dict  = result.get("fields", {})
    flat_mapping = {
        fname: fdata["value"]
        for fname, fdata in fields_dict.items()
        if not fdata.get("is_missing") and fdata.get("value") not in ("", "MISSING_INFORMATION", None)
    }

    # Check how many flat_mapping keys actually exist in the PDF
    from pypdf import PdfReader
    reader        = PdfReader(ins["pdf"])
    pdf_acrofields = set((reader.get_fields() or {}).keys())
    matched   = {k: v for k, v in flat_mapping.items() if k in pdf_acrofields}
    unmatched = {k: v for k, v in flat_mapping.items() if k not in pdf_acrofields}

    return jsonify({
        "pdf_field_count":     len(pdf_fields),
        "ai_fields_returned":  len(fields_dict),
        "flat_mapping_count":  len(flat_mapping),
        "pdf_matched_count":   len(matched),
        "unmatched_count":     len(unmatched),
        "form_data_keys":      list(form_data.keys()),
        "pdf_fields_sample":   pdf_fields[:30],
        "matched_sample":      dict(list(matched.items())[:20]),
        "unmatched_sample":    dict(list(unmatched.items())[:20]),
        "missing_fields":      result.get("missing_fields", [])[:20],
        "conflicts":           result.get("conflicts", []),
    })


# ─────────────────────────────────────────────────────────────────────────────
# SAVED PROMPTS API  (named, reusable agent instruction templates)
# ─────────────────────────────────────────────────────────────────────────────
@app.route("/api/saved-prompts", methods=["GET"])
def api_list_saved_prompts():
    return jsonify(list_saved_prompts_db())

@app.route("/api/saved-prompts", methods=["POST"])
def api_create_saved_prompt():
    data = request.get_json() or {}
    name     = (data.get("name") or "").strip()
    text     = (data.get("text") or "").strip()
    category = (data.get("category") or "agent").strip()
    if not name or not text:
        return jsonify({"error": "name and text are required"}), 400
    pid = create_saved_prompt_db(name, text, category)
    return jsonify({"id": pid, "ok": True}), 201

@app.route("/api/saved-prompts/<int:pid>", methods=["DELETE"])
def api_delete_saved_prompt(pid):
    delete_saved_prompt_db(pid)
    return jsonify({"ok": True})

@app.route("/api/saved-prompts/<int:pid>/use", methods=["POST"])
def api_use_saved_prompt(pid):
    touch_saved_prompt_db(pid)
    row = next((p for p in list_saved_prompts_db() if p["id"] == pid), None)
    if not row:
        return jsonify({"error": "not found"}), 404
    return jsonify({"text": row["text"]})


@app.route("/api/files", methods=["GET"])
def api_list_files():
    """List all filled PDFs stored on disk, enriched with submission & insurer metadata."""
    files = []
    if not FILLED_DIR.exists():
        return jsonify([])
    insurers = load_insurers()
    ins_map  = {i["id"]: i["name"] for i in insurers}

    # Walk sub_id folders in reverse order (newest first)
    sub_dirs = sorted(
        (d for d in FILLED_DIR.iterdir() if d.is_dir() and d.name.isdigit()),
        key=lambda d: int(d.name), reverse=True
    )
    for sub_dir in sub_dirs:
        sub_id = int(sub_dir.name)
        sub    = get_submission(sub_id)
        if not sub:
            continue
        for pdf_file in sorted(sub_dir.glob("*.pdf"),
                                key=lambda f: f.stat().st_mtime, reverse=True):
            ins_id  = pdf_file.stem
            stat    = pdf_file.stat()
            files.append({
                "sub_id":       sub_id,
                "ins_id":       ins_id,
                "applicant":    sub.get("applicant") or "Unknown",
                "insurer":      ins_map.get(ins_id, ins_id),
                "source":       sub.get("source", ""),
                "size_bytes":   stat.st_size,
                "created_at":   datetime.fromtimestamp(stat.st_mtime).isoformat(),
                "download_url": f"/api/download/{sub_id}/{ins_id}",
            })
    return jsonify(files)


@app.route("/api/download/<int:sub_id>/<ins_id>", methods=["GET"])
def api_download(sub_id, ins_id):
    path = FILLED_DIR / str(sub_id) / f"{ins_id}.pdf"
    if not path.exists():
        return jsonify({"error": "File not found — fill the PDF first"}), 404
    sub       = get_submission(sub_id)
    applicant = re.sub(r"[^a-zA-Z0-9]+", "_", sub["applicant"] if sub else "client")
    ins       = next((i for i in load_insurers() if i["id"] == ins_id), None)
    ins_name  = re.sub(r"[^a-zA-Z0-9]+", "_", ins["name"] if ins else ins_id)
    return send_file(str(path), mimetype="application/pdf",
                     as_attachment=True, download_name=f"{ins_name}_{applicant}.pdf")


@app.route("/test", methods=["POST"])
def test_submission():
    sample    = request.get_json(force=True, silent=True) or {
        "businessName": "Test Auto Dealership LLC",
        "mailingAddress": "456 Commerce Blvd, Dallas TX 75201",
        "yearsInBusiness": "10", "fein": "12-3456789",
    }
    parsed    = parse_jotform_webhook(sample)
    applicant = extract_applicant_name(parsed)
    sub_id    = save_submission(applicant, sample, source="jotform")
    return jsonify({"status": "created", "id": sub_id, "applicant": applicant}), 201


# ── Manual pull endpoint ───────────────────────────────────────────────────────

@app.route("/api/pull", methods=["POST"])
def api_pull():
    """Manually trigger a pull from all sources (or a specific source)."""
    source = (request.get_json(force=True) or {}).get("source")
    if source == "jotform":
        new, detail = pull_jotform()
        return jsonify({"total_new": new, "jotform": detail})
    elif source == "google_forms":
        new, detail = pull_google_forms()
        return jsonify({"total_new": new, "google_forms": detail})
    elif source == "agencyzoom":
        new, detail = pull_agencyzoom()
        return jsonify({"total_new": new, "agencyzoom": detail})
    else:
        results   = pull_all_sources(manual=True)
        total_new = sum(v.get("new", 0) for v in results.values() if isinstance(v, dict))
        return jsonify({"total_new": total_new, "sources": results})


# ── File upload → submission ──────────────────────────────────────────────────

@app.route("/api/upload-submission", methods=["POST"])
def api_upload_submission():
    """Upload a filled application doc (PDF/Excel/Word/image) → create submission."""
    if "file" not in request.files:
        return jsonify({"error": "No file uploaded"}), 400
    f            = request.files["file"]
    filename     = f.filename or "upload"
    content_type = f.content_type or ""
    file_bytes   = f.read()

    try:
        flat = extract_file_data(file_bytes, filename, content_type)
    except Exception as e:
        return jsonify({"error": f"Could not extract data: {e}"}), 400

    if not flat or (len(flat) == 1 and "_raw_text" in flat):
        return jsonify({"error": "Could not extract structured data from this file"}), 400

    # Save the original file for reference
    INTAKE_FOLDER.mkdir(exist_ok=True)
    ts       = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_fn  = re.sub(r"[^a-zA-Z0-9._-]+", "_", filename)
    dest     = INTAKE_FOLDER / f"{ts}_{safe_fn}"
    dest.write_bytes(file_bytes)

    applicant = extract_applicant_name(flat)
    ext_id    = f"upload_{ts}_{safe_fn}"
    sub_id    = save_submission(applicant, flat, external_id=ext_id,
                                form_id="file_upload", source="file_upload")
    logger.info(f"File upload submission #{sub_id} — {applicant} ({filename})")
    return jsonify({"status": "created", "id": sub_id, "applicant": applicant,
                    "fields_extracted": len(flat)}), 201


# ── Insurer routes ────────────────────────────────────────────────────────────

@app.route("/api/insurers", methods=["GET"])
def api_insurers():
    return jsonify([{
        "id":         i["id"],
        "name":       i["name"],
        "enabled":    i.get("enabled", False),
        "pdf_ok":     Path(i["pdf"]).exists(),
        "has_prompt": bool(i.get("prompt", "").strip()),
        "prompt":     i.get("prompt", ""),
    } for i in load_insurers()])


@app.route("/api/insurers/upload", methods=["POST"])
def api_upload_insurer_pdf():
    if "file" not in request.files:
        return jsonify({"error": "No file"}), 400
    f      = request.files["file"]
    name   = request.form.get("name", "").strip()
    prompt = request.form.get("prompt", "").strip()   # optional insurer-specific AI context
    ins_id = request.form.get("id", "").strip() or re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")
    if not name:
        return jsonify({"error": "Name required"}), 400
    if not f.filename.lower().endswith(".pdf"):
        return jsonify({"error": "PDF only"}), 400
    UPLOAD_FOLDER.mkdir(exist_ok=True)
    filename = f"{ins_id}_template.pdf"
    dest     = UPLOAD_FOLDER / filename
    f.save(str(dest))
    try:
        field_count = len(get_pdf_fields(str(dest)))
    except Exception as e:
        return jsonify({"error": f"Invalid PDF: {e}"}), 400
    insurers = load_insurers()
    existing = next((i for i in insurers if i["id"] == ins_id), None)
    if existing:
        existing.update({"name": name, "pdf": f"pdfs/{filename}", "enabled": True})
        if prompt:
            existing["prompt"] = prompt
    else:
        insurers.append({"id": ins_id, "name": name, "pdf": f"pdfs/{filename}",
                          "enabled": True, "prompt": prompt,
                          "notes": "Added via dashboard"})
    save_insurers(insurers)
    logger.info(f"Insurer added: {name} — {field_count} fields, prompt={'yes' if prompt else 'none'}")
    return jsonify({"status": "added", "id": ins_id, "name": name, "field_count": field_count}), 201


@app.route("/api/insurers/<ins_id>/prompt", methods=["POST"])
def api_update_insurer_prompt(ins_id):
    """Save or update the AI prompt for an insurer PDF."""
    body    = request.get_json(force=True) or {}
    prompt  = body.get("prompt", "").strip()
    insurers = load_insurers()
    for ins in insurers:
        if ins["id"] == ins_id:
            ins["prompt"] = prompt
            save_insurers(insurers)
            logger.info(f"Prompt updated for {ins['name']}")
            return jsonify({"status": "updated", "id": ins_id,
                            "has_prompt": bool(prompt)})
    return jsonify({"error": "not found"}), 404


@app.route("/api/insurers/<ins_id>", methods=["GET"])
def api_get_insurer(ins_id):
    """Get full insurer details including prompt."""
    ins = next((i for i in load_insurers() if i["id"] == ins_id), None)
    if not ins:
        return jsonify({"error": "not found"}), 404
    return jsonify({**ins, "pdf_ok": Path(ins["pdf"]).exists()})


@app.route("/api/insurers/<ins_id>/toggle", methods=["POST"])
def api_toggle_insurer(ins_id):
    insurers = load_insurers()
    for ins in insurers:
        if ins["id"] == ins_id:
            ins["enabled"] = not ins.get("enabled", False)
            save_insurers(insurers)
            return jsonify({"id": ins_id, "enabled": ins["enabled"]})
    return jsonify({"error": "not found"}), 404


@app.route("/api/insurers/<ins_id>", methods=["DELETE"])
def api_delete_insurer(ins_id):
    insurers = load_insurers()
    new = [i for i in insurers if i["id"] != ins_id]
    if len(new) == len(insurers):
        return jsonify({"error": "not found"}), 404
    save_insurers(new)
    return jsonify({"status": "deleted"})


# ── Forms / Sources CRUD ──────────────────────────────────────────────────────

@app.route("/api/forms", methods=["GET"])
def api_forms():
    return jsonify(load_forms())


@app.route("/api/forms", methods=["POST"])
def api_add_form():
    body     = request.get_json(force=True) or {}
    name     = body.get("name", "").strip()
    ftype    = body.get("type", "jotform").strip()   # jotform | google_forms | agencyzoom
    form_id  = body.get("form_id", "").strip()
    sheet_id = body.get("sheet_id", "").strip()
    desc     = body.get("description", "").strip()

    if not name:
        return jsonify({"error": "name is required"}), 400
    if ftype == "jotform" and not form_id:
        return jsonify({"error": "form_id is required for JotForm"}), 400
    if ftype == "google_forms" and not sheet_id:
        return jsonify({"error": "sheet_id is required for Google Forms"}), 400

    fid   = re.sub(r"[^a-z0-9]+", "_", name.lower()).strip("_")
    forms = load_forms()

    if ftype == "jotform" and any(f.get("form_id") == form_id for f in forms):
        return jsonify({"error": "This JotForm ID is already registered"}), 409

    entry = {"id": fid, "name": name, "type": ftype, "description": desc, "enabled": True}
    if ftype == "jotform":      entry["form_id"]  = form_id
    if ftype == "google_forms": entry["sheet_id"] = sheet_id

    forms.append(entry)
    save_forms(forms)
    logger.info(f"Source added: {name} ({ftype})")
    return jsonify({"status": "added", **entry}), 201


@app.route("/api/forms/<fid>/toggle", methods=["POST"])
def api_toggle_form(fid):
    forms = load_forms()
    for fm in forms:
        if fm["id"] == fid:
            fm["enabled"] = not fm.get("enabled", True)
            save_forms(forms)
            return jsonify({"id": fid, "enabled": fm["enabled"]})
    return jsonify({"error": "not found"}), 404


@app.route("/api/forms/<fid>", methods=["DELETE"])
def api_delete_form(fid):
    forms = load_forms()
    new   = [f for f in forms if f["id"] != fid]
    if len(new) == len(forms):
        return jsonify({"error": "not found"}), 404
    save_forms(new)
    return jsonify({"status": "deleted"})


# ── Status ────────────────────────────────────────────────────────────────────

@app.route("/api/status", methods=["GET"])
def api_status():
    openai_ok = bool(CONFIG["OPENAI_API_KEY"] and CONFIG["OPENAI_API_KEY"] != "YOUR_OPENAI_API_KEY")
    smtp_ok   = bool(CONFIG["SMTP_PASSWORD"]  and CONFIG["SMTP_PASSWORD"]  != "YOUR_APP_PASSWORD")
    jf_ok     = bool(CONFIG["JOTFORM_API_KEY"])
    az_ok     = bool(CONFIG["AZ_API_KEY"])
    gf_ok     = bool(Path(CONFIG["GOOGLE_CREDENTIALS_FILE"]).exists() and GSPREAD_OK)
    enabled   = get_enabled_insurers()
    pull_log  = get_pull_log()
    return jsonify({
        "openai_ai":       openai_ok,
        "openai_model":    CONFIG["OPENAI_MODEL"],
        "email_smtp":      smtp_ok,
        "jotform_api":     jf_ok,
        "agencyzoom_api":  az_ok,
        "google_forms":    gf_ok,
        "active_insurers": len(enabled),
        "recipient":       CONFIG["RECIPIENT_EMAIL"],
        "poll_interval":   CONFIG["POLL_INTERVAL"],
        "pull_log":        pull_log,
        "poll_status":     _poll_status,
        "ready": openai_ok and smtp_ok and len(enabled) > 0 and (jf_ok or az_ok or gf_ok),
    })


# ─────────────────────────────────────────────────────────────────────────────
# AUTH ROUTES
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/auth/signup", methods=["POST"])
def api_auth_signup():
    body     = request.get_json(force=True) or {}
    email    = body.get("email", "").strip().lower()
    name     = body.get("name", "").strip()
    password = body.get("password", "")
    if not email or not name or not password:
        return jsonify({"error": "Name, email and password are required"}), 400
    if len(password) < 6:
        return jsonify({"error": "Password must be at least 6 characters"}), 400
    with get_db() as db:
        existing = db.execute("SELECT id FROM users WHERE email=? COLLATE NOCASE", (email,)).fetchone()
        if existing:
            return jsonify({"error": "An account with this email already exists"}), 409
        db.execute(
            "INSERT INTO users (email,name,password_hash,role,status,created_at) VALUES (?,?,?,?,?,?)",
            (email, name, generate_password_hash(password), "user", "pending", datetime.now().isoformat())
        )
        db.commit()
    # Notify all admins
    try:
        _send_signup_notification(name, email)
    except Exception:
        pass
    return jsonify({"status": "pending",
                    "message": "Signup request submitted. An admin will review your account."})


@app.route("/api/auth/login", methods=["POST"])
def api_auth_login():
    body     = request.get_json(force=True) or {}
    email    = body.get("email", "").strip().lower()
    password = body.get("password", "")
    if not email or not password:
        return jsonify({"error": "Email and password are required"}), 400
    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE email=? COLLATE NOCASE", (email,)).fetchone()
    if not user:
        return jsonify({"error": "Invalid email or password"}), 401
    if not check_password_hash(user["password_hash"], password):
        return jsonify({"error": "Invalid email or password"}), 401
    if user["status"] == "pending":
        return jsonify({"error": "Your account is pending admin approval. You'll be notified when approved."}), 403
    if user["status"] == "rejected":
        return jsonify({"error": "Your access request was not approved. Contact your administrator."}), 403
    session["user_id"]    = user["id"]
    session["user_email"] = user["email"]
    session["user_name"]  = user["name"]
    session["user_role"]  = user["role"]
    return jsonify({"id": user["id"], "email": user["email"], "name": user["name"], "role": user["role"]})


@app.route("/api/auth/logout", methods=["POST"])
def api_auth_logout():
    session.clear()
    return jsonify({"status": "logged_out"})


@app.route("/api/auth/me", methods=["GET"])
def api_auth_me():
    if not session.get("user_id"):
        return jsonify({"error": "Not authenticated"}), 401
    return jsonify({
        "id":    session["user_id"],
        "email": session["user_email"],
        "name":  session["user_name"],
        "role":  session["user_role"],
    })


@app.route("/api/auth/change-password", methods=["POST"])
@require_auth
def api_change_password():
    body   = request.get_json(force=True) or {}
    old_pw = body.get("old_password", "")
    new_pw = body.get("new_password", "")
    if not old_pw or not new_pw:
        return jsonify({"error": "Both current and new passwords are required"}), 400
    if len(new_pw) < 6:
        return jsonify({"error": "New password must be at least 6 characters"}), 400
    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE id=?", (session["user_id"],)).fetchone()
        if not user or not check_password_hash(user["password_hash"], old_pw):
            return jsonify({"error": "Current password is incorrect"}), 400
        db.execute("UPDATE users SET password_hash=? WHERE id=?",
                   (generate_password_hash(new_pw), session["user_id"]))
        db.commit()
    return jsonify({"status": "password_changed"})


# ─────────────────────────────────────────────────────────────────────────────
# ADMIN — USER MANAGEMENT ROUTES
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/admin/users", methods=["GET"])
@require_admin
def api_admin_list_users():
    with get_db() as db:
        rows = db.execute(
            "SELECT id,email,name,role,status,created_at FROM users ORDER BY created_at DESC"
        ).fetchall()
    return jsonify([dict(r) for r in rows])


@app.route("/api/admin/users", methods=["POST"])
@require_admin
def api_admin_create_user():
    body     = request.get_json(force=True) or {}
    email    = body.get("email", "").strip().lower()
    name     = body.get("name", "").strip()
    password = body.get("password", "")
    role     = body.get("role", "user")
    if not email or not name or not password:
        return jsonify({"error": "Name, email and password are required"}), 400
    if len(password) < 6:
        return jsonify({"error": "Password must be at least 6 characters"}), 400
    if role not in ("admin", "user"):
        role = "user"
    with get_db() as db:
        existing = db.execute("SELECT id FROM users WHERE email=? COLLATE NOCASE", (email,)).fetchone()
        if existing:
            return jsonify({"error": "Email already exists"}), 409
        cur = db.execute(
            "INSERT INTO users (email,name,password_hash,role,status,created_at) VALUES (?,?,?,?,?,?)",
            (email, name, generate_password_hash(password), role, "approved", datetime.now().isoformat())
        )
        db.commit()
        uid = cur.lastrowid
    return jsonify({"id": uid, "email": email, "name": name, "role": role, "status": "approved"}), 201


@app.route("/api/admin/users/<int:uid>/approve", methods=["POST"])
@require_admin
def api_admin_approve_user(uid):
    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not user:
            return jsonify({"error": "User not found"}), 404
        db.execute("UPDATE users SET status='approved' WHERE id=?", (uid,))
        db.commit()
    try:
        _send_approval_email(user["email"], user["name"], approved=True)
    except Exception:
        pass
    return jsonify({"status": "approved"})


@app.route("/api/admin/users/<int:uid>/reject", methods=["POST"])
@require_admin
def api_admin_reject_user(uid):
    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not user:
            return jsonify({"error": "User not found"}), 404
        db.execute("UPDATE users SET status='rejected' WHERE id=?", (uid,))
        db.commit()
    try:
        _send_approval_email(user["email"], user["name"], approved=False)
    except Exception:
        pass
    return jsonify({"status": "rejected"})


@app.route("/api/admin/users/<int:uid>/promote", methods=["POST"])
@require_admin
def api_admin_promote_user(uid):
    if uid == session["user_id"]:
        return jsonify({"error": "Cannot change your own role"}), 400
    with get_db() as db:
        user = db.execute("SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not user:
            return jsonify({"error": "User not found"}), 404
        new_role = "admin" if user["role"] == "user" else "user"
        db.execute("UPDATE users SET role=? WHERE id=?", (new_role, uid))
        db.commit()
    return jsonify({"role": new_role})


@app.route("/api/admin/users/<int:uid>/reset-password", methods=["POST"])
@require_admin
def api_admin_reset_password(uid):
    body   = request.get_json(force=True) or {}
    new_pw = body.get("password", "")
    if not new_pw or len(new_pw) < 6:
        return jsonify({"error": "Password must be at least 6 characters"}), 400
    with get_db() as db:
        db.execute("UPDATE users SET password_hash=? WHERE id=?",
                   (generate_password_hash(new_pw), uid))
        db.commit()
    return jsonify({"status": "password_reset"})


@app.route("/api/admin/users/<int:uid>", methods=["DELETE"])
@require_admin
def api_admin_delete_user(uid):
    if uid == session["user_id"]:
        return jsonify({"error": "Cannot delete your own account"}), 400
    with get_db() as db:
        db.execute("DELETE FROM users WHERE id=?", (uid,))
        db.commit()
    return jsonify({"status": "deleted"})


# ─────────────────────────────────────────────────────────────────────────────
# ADMIN — REPORT RECIPIENTS
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/api/admin/report-recipients", methods=["GET"])
@require_admin
def api_get_report_recipients():
    raw = get_setting("report_recipients", CONFIG.get("RECIPIENT_EMAIL",""))
    emails = [e.strip() for e in raw.split(",") if e.strip()]
    return jsonify({"emails": emails})


@app.route("/api/admin/report-recipients", methods=["POST"])
@require_admin
def api_set_report_recipients():
    body   = request.get_json(force=True) or {}
    emails = body.get("emails", [])
    if isinstance(emails, str):
        emails = [e.strip() for e in emails.split(",")]
    valid = [e.strip() for e in emails if "@" in e.strip()]
    if not valid:
        return jsonify({"error": "Provide at least one valid email address"}), 400
    set_setting("report_recipients", ", ".join(valid))
    return jsonify({"emails": valid})


# ─────────────────────────────────────────────────────────────────────────────
# EMAIL HELPERS FOR AUTH
# ─────────────────────────────────────────────────────────────────────────────

def _send_signup_notification(name, email):
    """Notify admins that a new signup request has arrived."""
    if not (CONFIG["SMTP_USER"] and CONFIG["SMTP_PASSWORD"] and
            CONFIG["SMTP_PASSWORD"] != "YOUR_APP_PASSWORD"):
        return
    with get_db() as db:
        admins = db.execute("SELECT email FROM users WHERE role='admin'").fetchall()
    admin_emails = [r["email"] for r in admins]
    if not admin_emails:
        admin_emails = [CONFIG["RECIPIENT_EMAIL"]]
    msg = MIMEMultipart()
    msg["Subject"] = f"[AutoFill] New signup request: {name}"
    msg["From"]    = CONFIG["SMTP_USER"]
    msg["To"]      = ", ".join(admin_emails)
    body_html = f"""
    <h3>New Signup Request</h3>
    <p><strong>{name}</strong> ({email}) has requested access to the Insurance Auto-Fill system.</p>
    <p>Log in to the admin dashboard → User Management to approve or reject this request.</p>
    """
    msg.attach(MIMEText(body_html, "html"))
    with smtplib.SMTP(CONFIG["SMTP_HOST"], CONFIG["SMTP_PORT"]) as s:
        s.starttls()
        s.login(CONFIG["SMTP_USER"], CONFIG["SMTP_PASSWORD"])
        s.sendmail(CONFIG["SMTP_USER"], admin_emails, msg.as_string())


def _send_approval_email(to_email, name, approved=True):
    """Notify user that their account was approved or rejected."""
    if not (CONFIG["SMTP_USER"] and CONFIG["SMTP_PASSWORD"] and
            CONFIG["SMTP_PASSWORD"] != "YOUR_APP_PASSWORD"):
        return
    msg = MIMEMultipart()
    msg["From"] = CONFIG["SMTP_USER"]
    msg["To"]   = to_email
    if approved:
        msg["Subject"] = "[AutoFill] Your account has been approved"
        body_html = f"<h3>Welcome, {name}!</h3><p>Your Insurance Auto-Fill account has been approved. You can now log in.</p>"
    else:
        msg["Subject"] = "[AutoFill] Your access request was not approved"
        body_html = f"<p>Hi {name},</p><p>Unfortunately your access request was not approved. Please contact your administrator for more information.</p>"
    msg.attach(MIMEText(body_html, "html"))
    with smtplib.SMTP(CONFIG["SMTP_HOST"], CONFIG["SMTP_PORT"]) as s:
        s.starttls()
        s.login(CONFIG["SMTP_USER"], CONFIG["SMTP_PASSWORD"])
        s.sendmail(CONFIG["SMTP_USER"], [to_email], msg.as_string())


# ── Static / Dashboard ────────────────────────────────────────────────────────

@app.route("/", methods=["GET"])
def dashboard():
    return send_from_directory("static", "index.html")


@app.route("/favicon.ico", methods=["GET"])
def favicon():
    return send_from_directory("static", "favicon.ico")


@app.route("/favicon", methods=["GET"])
def favicon_no_ext():
    # Some setups request /favicon instead of /favicon.ico
    return send_from_directory("static", "favicon.ico")


# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    FILLED_DIR.mkdir(parents=True, exist_ok=True)
    UPLOAD_FOLDER.mkdir(parents=True, exist_ok=True)
    INTAKE_FOLDER.mkdir(parents=True, exist_ok=True)
    init_db()
    seed_defaults()
    seed_admin()

    enabled = get_enabled_insurers()
    forms   = load_forms()

    # Auto-find a free port if PORT is 0 or the configured port is busy
    import socket
    def find_free_port(preferred=0):
        if preferred:
            try:
                with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                    s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
                    s.bind(("", preferred))
                    return preferred
            except OSError:
                pass  # preferred port is busy, fall through to auto-assign
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.bind(("", 0))
            return s.getsockname()[1]

    port = find_free_port(CONFIG["PORT"])
    CONFIG["PORT"] = port

    logger.info("=" * 60)
    logger.info("Multi-Source Insurance Auto-Fill System")
    logger.info(f"   Dashboard:      http://localhost:{port}/")
    logger.info(f"   Insurers:       {[i['name'] for i in enabled]}")
    logger.info(f"   Sources:        {[f['name'] for f in forms]}")
    logger.info(f"   Auto-poll:      every {CONFIG['POLL_INTERVAL']}s")
    logger.info(f"   JotForm API:    {'OK' if CONFIG['JOTFORM_API_KEY'] else 'not set'}")
    logger.info(f"   Agency Zoom:    {'OK' if CONFIG['AZ_API_KEY'] else 'not set'}")
    logger.info(f"   Google Forms:   {'OK' if Path(CONFIG['GOOGLE_CREDENTIALS_FILE']).exists() else 'credentials not found'}")
    logger.info(f"   Recipient:      {CONFIG['RECIPIENT_EMAIL']}")
    logger.info("=" * 60)
    print(f"\n  ✅  Open in browser → http://localhost:{port}/\n")

    # Start background auto-poll scheduler
    t = threading.Thread(target=_scheduler_loop, daemon=True)
    t.start()

    app.run(host="0.0.0.0", port=port, debug=False)
