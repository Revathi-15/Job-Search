"""common.py - settings, database, audit log, contact loader, Excel tracker."""
import csv
import datetime as dt
import os
import re
import sqlite3
import time
from collections import Counter
from pathlib import Path
from zoneinfo import ZoneInfo

from dotenv import load_dotenv

BASE = Path(os.environ.get("OUTREACH_HOME") or Path(__file__).resolve().parent)
load_dotenv(BASE / ".env")
IST = ZoneInfo("Asia/Kolkata")


def _work_mode(loc):
    loc = (loc or "").lower()
    if any(x in loc for x in ("remote", "work from home", "wfh", "anywhere")):
        return "Remote"
    if "hybrid" in loc:
        return "Hybrid"
    return "Onsite"


def _salary_hint(title, notes=""):
    """Return a formatted salary hint string from job title + notes, or 'Not specified'."""
    text = (title or "") + " " + (notes or "")
    if not text.strip():
        return "Not specified"
    m = re.search(r"(\d+(?:\.\d+)?)\s*(?:[-\u2013]\s*\d+(?:\.\d+)?)?\s*(?:lpa|l\.p\.a|lakhs?/yr|lac)", text, re.I)
    if m:
        return f"~{m.group(1)} LPA"
    m = re.search(r"(?:inr|\u20b9|rs\.?)\s*(\d[\d,]*)", text, re.I)
    if m:
        v = round(float(m.group(1).replace(",", "")) / 100000, 1)
        return f"~{v} LPA"
    return "Not specified"


def env(key, default=""):
    return (os.environ.get(key) or default).strip()


# ------------------------------------------------------------------ settings
SENDER_NAME = "Revathi Sangam"
PHONE = "+91 8866004418"
GMAIL_USER = env("GMAIL_USER", "revathisangam2005@gmail.com")
GMAIL_APP_PASSWORD = env("GMAIL_APP_PASSWORD").replace(" ", "")
LINKEDIN = "https://www.linkedin.com/in/revathi-s-066727261/"
GITHUB = "https://github.com/Revathi-15"
RESUME = BASE / "REVATHI_SANGAM.pdf"

DAILY_LIMIT = int(env("DAILY_LIMIT", "60"))
PER_COMPANY_DAILY = int(env("PER_COMPANY_DAILY", "5"))
GAP_MIN = int(env("GAP_MIN", "60"))
GAP_MAX = int(env("GAP_MAX", "120"))
NOTIFY_EMAIL = env("NOTIFY_EMAIL", "true").lower() == "true"

DB_PATH    = BASE / "tracker.db"
AUDIT_CSV  = BASE / "Output" / "audit_log.csv"   # kept for legacy; primary record is tracker.db
EXCEL_OUT  = BASE / "Output" / "Job_Outreach_Tracker.xlsx"
TRACKER_PREFIX = "Job_Outreach_Tracker"
DBS_DIR    = BASE / "DBs"       # source contact Excel files live here


# ------------------------------------------------------------------ time
def now():
    return dt.datetime.now(IST)


def iso(t=None):
    return (t or now()).isoformat(timespec="seconds")


def parse_iso(s):
    return dt.datetime.fromisoformat(s)


# ------------------------------------------------------------------ database
SCHEMA = """
CREATE TABLE IF NOT EXISTS contacts(
  email TEXT PRIMARY KEY, company TEXT, first_name TEXT, source TEXT,
  status TEXT DEFAULT 'pending', note TEXT,
  subject TEXT, message_id TEXT, sent_at TEXT,
  followup_at TEXT, followup_message_id TEXT,
  replied INTEGER DEFAULT 0, reply_at TEXT, reply_type TEXT, reply_snippet TEXT,
  my_notes TEXT, added_at TEXT);
CREATE TABLE IF NOT EXISTS jobs(
  job_id TEXT PRIMARY KEY, company TEXT, title TEXT, location TEXT, url TEXT,
  url_status TEXT, fit TEXT, source TEXT, found_at TEXT, posted_at TEXT,
  notified INTEGER DEFAULT 0, referrals TEXT, alumni_link TEXT, recruiter_link TEXT,
  applied TEXT, notes TEXT);
CREATE TABLE IF NOT EXISTS audit(
  id INTEGER PRIMARY KEY AUTOINCREMENT, ts TEXT, action TEXT, target TEXT,
  details TEXT, user_action TEXT);
CREATE TABLE IF NOT EXISTS meta(k TEXT PRIMARY KEY, v TEXT);
"""
_conn = None


def db():
    global _conn
    if _conn is None:
        _conn = sqlite3.connect(DB_PATH, timeout=30)
        _conn.row_factory = sqlite3.Row
        _conn.executescript(SCHEMA)
    return _conn


def meta_get(k):
    r = db().execute("SELECT v FROM meta WHERE k=?", (k,)).fetchone()
    return r["v"] if r else None


def meta_set(k, v):
    db().execute("INSERT OR REPLACE INTO meta(k,v) VALUES(?,?)", (k, v))
    db().commit()


# ------------------------------------------------------------------ audit log
def _safe(v):
    """Stop spreadsheet formula injection (cells starting with = + - @)."""
    if isinstance(v, str) and v and v[0] in "=+-@":
        return " " + v
    return v


def audit(action, target="", details="", user_action=""):
    ts = now().strftime("%Y-%m-%d %H:%M:%S")
    c = db()
    c.execute("INSERT INTO audit(ts,action,target,details,user_action) VALUES(?,?,?,?,?)",
              (ts, action, target, details, user_action))
    c.commit()
    new = not AUDIT_CSV.exists()
    try:
        with open(AUDIT_CSV, "w" if new else "a", newline="", encoding="utf-8-sig" if new else "utf-8") as f:
            w = csv.writer(f)
            if new:
                w.writerow(["Timestamp (IST)", "Action", "Target", "Details", "Action needed from you"])
            w.writerow([_safe(x) for x in (ts, action, target, details, user_action)])
    except OSError:
        pass  # csv is open in Excel; the same entry is safely stored in tracker.db and the Audit Log sheet
    line = f"[{ts}] {action:<20} {target} {details}"
    if user_action:
        line += f"  --> YOU: {user_action}"
    print(line)


def audit_once_today(action, target="", details="", user_action=""):
    today = now().strftime("%Y-%m-%d")
    r = db().execute("SELECT 1 FROM audit WHERE action=? AND substr(ts,1,10)=?", (action, today)).fetchone()
    if not r:
        audit(action, target, details, user_action)


# ------------------------------------------------------------------ contacts from Excel
EMAIL_RX = re.compile(r"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(?:\.[A-Za-z0-9\-]+)*\.[A-Za-z]{2,}")
PERSONAL = {"gmail.com", "googlemail.com", "yahoo.com", "yahoo.in", "yahoo.co.in", "ymail.com", "icloud.com",
            "me.com", "hotmail.com", "outlook.com", "live.com", "msn.com", "rediffmail.com", "aol.com",
            "protonmail.com", "proton.me"}
ROLE_LOCAL = re.compile(r"^(no-?reply|do-?not-?reply|mailer-daemon|postmaster|abuse|privacy|unsubscribe)", re.I)
HEADER_STOP = {"hr", "researcher", "researchers", "talent", "email", "emails", "employee", "employees"}
NOT_NAMES = {"info", "hr", "careers", "career", "jobs", "contact", "support", "admin", "sales", "team", "hello",
             "talent", "recruiting", "recruitment", "recruiter", "mail", "help", "office", "press"}


def _norm(s):
    return re.sub(r"[^a-z0-9]", "", (s or "").lower())


def domain_root(email):
    parts = email.split("@")[1].lower().split(".")
    if len(parts) >= 3 and parts[-2] in ("co", "com", "org", "net", "ac", "gov"):
        return parts[-3]
    return parts[-2] if len(parts) >= 2 else parts[0]


def pick_company(header, email):
    root = domain_root(email)
    h = _norm(header)
    if h and (root in h or (len(h) >= 3 and h in root)):
        return header.strip()
    if h:
        toks = re.findall(r"[a-z]+", header.lower())
        if not any(t in HEADER_STOP or t.startswith("recruit") for t in toks):
            return header.strip()
    return root.title()


def first_name(email):
    m = re.match(r"^([a-z]{3,})\.[a-z]+$", email.split("@")[0].lower())
    if m and m.group(1) not in NOT_NAMES:
        return m.group(1).title()
    return ""


def skip_reason(email):
    local, host = email.split("@")
    if host in PERSONAL:
        return "personal email domain (probably not a recruiter/employee)"
    if ROLE_LOCAL.match(local):
        return "no-reply / system mailbox"
    # never mail your own addresses
    if email.lower() in ("revathisangam2005@gmail.com", "sangamrevathi05@gmail.com"):
        return "own email address - skipped"
    return None


def _find_header(rows):
    for row in rows[:3]:
        low = [str(x).strip().lower() if x is not None else "" for x in row]
        if "company" in low:
            ci = low.index("company")
            if any("email" in x for x in low):
                return ci
    return None


def _header_above(rows, i, j):
    for k in range(i - 1, -1, -1):
        row = rows[k]
        v = row[j] if j < len(row) else None
        if isinstance(v, str) and v.strip() and not EMAIL_RX.search(v):
            return v.strip()
    return None


NAME_FIX = {"wellsfargo": "Wells Fargo", "brightmoney": "Bright Money", "angleone": "Angel One",
            "pinelabs": "Pine Labs", "moneyview": "Money View", "unacadamy": "Unacademy", "mykaarma": "myKaarma",
            "kukufm": "Kuku FM", "coinswitch": "CoinSwitch", "infoedge": "Info Edge", "bnymellon": "BNY Mellon"}


def clean_company(name):
    name = re.sub(r"\(.*?\)?$", "", name or "")  # "Clear( Fromarly ClearTax)" -> "Clear"
    name = re.sub(r"\s+[-\u2013]\s+.*$", "", name)  # "Amazon -  London" -> "Amazon"
    name = re.sub(r"\s+", " ", name).strip()
    return NAME_FIX.get(_norm(name), name)


def _canonicalize(out):
    """One clean company name per email domain (merges 'Fi'/'FI Money', 'Amazon - London' ...)."""
    for d in out.values():
        d["company"] = clean_company(d["company"])
    by_root = {}
    for em, d in out.items():
        if em.split("@")[1] not in PERSONAL:
            by_root.setdefault(domain_root(em), Counter())[d["company"]] += 1
    for em, d in out.items():
        root = domain_root(em)
        if root in by_root and em.split("@")[1] not in PERSONAL:
            best = by_root[root].most_common(1)[0][0]
            d["company"] = clean_company(best)


def load_contacts():
    """Scan every .xlsx in the DBs/ folder for email addresses."""
    from openpyxl import load_workbook
    import zipfile
    out = {}
    scan_dir = DBS_DIR if DBS_DIR.exists() else BASE
    for f in sorted(scan_dir.glob("*.xlsx")):
        if f.name.startswith(("~$", TRACKER_PREFIX)):
            continue
        # Skip corrupted / non-xlsx files that have an .xlsx extension
        try:
            with zipfile.ZipFile(f, 'r'):
                pass
        except zipfile.BadZipFile:
            print(f"  WARNING: {f.name} is not a valid xlsx file (skipped)")
            continue
        try:
            wb = load_workbook(f, read_only=True, data_only=True)
        except Exception as e:
            print(f"  WARNING: could not open {f.name}: {e} (skipped)")
            continue
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            company_col = _find_header(rows)
            for i, row in enumerate(rows):
                for j, cell in enumerate(row):
                    if not isinstance(cell, str):
                        continue
                    for em in EMAIL_RX.findall(cell):
                        em = em.lower().strip(".")
                        if em in out:
                            continue
                        if company_col is not None:
                            raw = row[company_col] if company_col < len(row) else None
                            raw = raw if isinstance(raw, str) and not EMAIL_RX.search(raw) else None
                        else:
                            raw = _header_above(rows, i, j)
                        out[em] = dict(email=em, company=pick_company(raw, em), source=f"{f.name}:{ws.title}")
    _canonicalize(out)
    return out


def sync_contacts():
    """Add never-seen emails to the DB. Existing rows are never touched (no duplicates, ever)."""
    c = db()
    found = load_contacts()
    new = skipped = 0
    for em, d in found.items():
        if c.execute("SELECT 1 FROM contacts WHERE email=?", (em,)).fetchone():
            continue
        reason = skip_reason(em)
        c.execute("INSERT INTO contacts(email,company,first_name,source,status,note,added_at) VALUES(?,?,?,?,?,?,?)",
                  (em, d["company"], first_name(em), d["source"],
                   "skipped" if reason else "pending", reason, iso()))
        new += 1
        skipped += 1 if reason else 0
    c.commit()
    return len(found), new, skipped


# ------------------------------------------------------------------ Excel tracker
def pull_manual_edits():
    """Keep what the user typed in Excel (Applied?, Notes, My Notes) before we regenerate the file."""
    from openpyxl import load_workbook
    if not EXCEL_OUT.exists():
        return
    try:
        wb = load_workbook(EXCEL_OUT, data_only=True)
    except Exception:
        return
    c = db()
    plan = (("Jobs (Fresher)", "Job ID", "jobs", "job_id", {"Applied?": "applied", "Notes": "notes"}),
            ("Contacts & Mails", "Email", "contacts", "email", {"My Notes": "my_notes"}))
    for sheet, keyname, table, keycol, cols in plan:
        if sheet not in wb.sheetnames:
            continue
        ws = wb[sheet]
        hdr = [x.value for x in ws[1]]
        if keyname not in hdr:
            continue
        ki = hdr.index(keyname)
        for row in ws.iter_rows(min_row=2, values_only=True):
            key = row[ki]
            if not key:
                continue
            for col, field in cols.items():
                if col in hdr:
                    val = row[hdr.index(col)]
                    c.execute(f"UPDATE {table} SET {field}=? WHERE {keycol}=?", (val, key))
    c.commit()

    # Sync Watchlist sheet -> Output/watchlist.csv
    WATCHLIST = BASE / "Output" / "watchlist.csv"
    if "Watchlist" in wb.sheetnames:
        ws_wl = wb["Watchlist"]
        hdr = [x.value for x in ws_wl[1]]
        if hdr and "company" in [str(h).lower() for h in hdr if h]:
            with open(WATCHLIST, "w", newline="", encoding="utf-8") as f:
                import csv as _csv
                w = _csv.writer(f)
                w.writerow(["company", "ats", "slug"])
                for row in ws_wl.iter_rows(min_row=2, values_only=True):
                    co = str(row[0]).strip() if row[0] else ""
                    ats = str(row[1]).strip() if len(row) > 1 and row[1] else ""
                    slug = str(row[2]).strip() if len(row) > 2 and row[2] else ""
                    if co and not co.startswith("#") and ats and slug:
                        w.writerow([co, ats, slug])


def _delta(a, b):
    s = int((b - a).total_seconds())
    if s < 0:
        return ""
    d, s = divmod(s, 86400)
    h, s = divmod(s, 3600)
    m = s // 60
    if d:
        return f"{d}d {h}h"
    if h:
        return f"{h}h {m}m"
    return f"{m}m"


def _fmt(s):
    if not s:
        return ""
    try:
        return parse_iso(s).strftime("%Y-%m-%d %H:%M")
    except ValueError:
        return s


def build_excel():
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.datavalidation import DataValidation

    pull_manual_edits()
    c = db()
    q = lambda sql, *a: c.execute(sql, a).fetchone()[0]
    today = now().strftime("%Y-%m-%d")
    head_fill = PatternFill("solid", fgColor="1F4E78")
    green = PatternFill("solid", fgColor="E2EFDA")
    red = PatternFill("solid", fgColor="FCE4D6")
    yellow = PatternFill("solid", fgColor="FFF2CC")
    link_font = Font(color="0563C1", underline="single")
    orange = PatternFill("solid", fgColor="F4B942")
    WRAP = Alignment(wrap_text=True, vertical="top")

    def style_header(ws, row=1):
        for cell in ws[row]:
            if cell.value is not None:
                cell.fill = head_fill
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    def wrap_all(ws, start_row=2):
        """Apply wrap_text to every data cell so long values are fully visible."""
        for row in ws.iter_rows(min_row=start_row):
            for cell in row:
                if cell.alignment:
                    cell.alignment = Alignment(
                        wrap_text=True,
                        vertical=cell.alignment.vertical or "top",
                        horizontal=cell.alignment.horizontal,
                    )
                else:
                    cell.alignment = WRAP

    def row_height(ws, start_row=2, default=45):
        for rd in range(start_row, ws.max_row + 1):
            ws.row_dimensions[rd].height = default

    def widths(ws, ws_widths):
        for i, w in enumerate(ws_widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

    def make_links(ws, col_idx, text, first_row=2):
        for row in ws.iter_rows(min_row=first_row):
            cell = row[col_idx]
            if isinstance(cell.value, str) and cell.value.startswith("http"):
                cell.hyperlink = cell.value
                cell.value = text
                cell.font = link_font

    wb = Workbook()

    # ---------------- Summary
    ws = wb.active
    ws.title = "Summary"
    sent_total = q("SELECT COUNT(*) FROM contacts WHERE sent_at IS NOT NULL")
    replied = q("SELECT COUNT(*) FROM contacts WHERE replied=1")
    metrics = [
        ("Last updated (IST)", now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Unique contacts loaded", q("SELECT COUNT(*) FROM contacts")),
        ("Mails sent (first mail)", sent_total),
        ("Mails sent today (incl. follow-ups)",
         q("SELECT COUNT(*) FROM contacts WHERE substr(sent_at,1,10)=?", today)
         + q("SELECT COUNT(*) FROM contacts WHERE substr(followup_at,1,10)=?", today)),
        ("Still pending (not mailed yet)", q("SELECT COUNT(*) FROM contacts WHERE status='pending'")),
        ("Follow-ups sent", q("SELECT COUNT(*) FROM contacts WHERE followup_at IS NOT NULL")),
        ("Replies received", replied),
        ("Reply rate", f"{(100 * replied / sent_total):.1f}%" if sent_total else "-"),
        ("Bounced (server rejected - bad address)", q("SELECT COUNT(*) FROM contacts WHERE status='bounced'")),
        ("Invalid (person left / email defunct)", q("SELECT COUNT(*) FROM contacts WHERE status='invalid'")),
        ("Failed", q("SELECT COUNT(*) FROM contacts WHERE status='failed'")),
        ("Uncertain (check Gmail Sent folder)", q("SELECT COUNT(*) FROM contacts WHERE status='uncertain'")),
        ("Skipped (personal / no-reply emails)", q("SELECT COUNT(*) FROM contacts WHERE status='skipped'")),
        ("Fresher jobs tracked", q("SELECT COUNT(*) FROM jobs")),
        ("Jobs not yet marked applied", q("SELECT COUNT(*) FROM jobs WHERE (applied IS NULL OR applied='')")),
    ]
    ws.append(["Metric", "Value"])
    for m in metrics:
        ws.append(list(m))
    style_header(ws)
    for r in range(2, ws.max_row + 1):
        ws.cell(r, 1).font = Font(bold=True)
    wrap_all(ws)

    ws.append([])
    ws.append(["REPLIES THAT NEED YOUR ACTION"])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=12)
    ws.append(["Company", "Email", "Reply type (auto-guess)", "Received (IST)", "What they wrote"])
    style_header(ws, ws.max_row)
    rows = c.execute("SELECT company,email,reply_type,reply_at,reply_snippet FROM contacts WHERE replied=1 "
                     "AND reply_type IN ('Positive - action needed','Reply - please read') "
                     "ORDER BY reply_at DESC").fetchall()
    for r in rows:
        ws.append([_safe(r[0]), r[1], r[2], _fmt(r[3]), _safe(r[4])])
        for cell in ws[ws.max_row]:
            cell.fill = green
    if not rows:
        ws.append(["(none yet)"])

    ws.append([])
    ws.append(["FRESHER JOBS TO APPLY (not marked applied yet, working links only)"])
    ws.cell(ws.max_row, 1).font = Font(bold=True, size=12)
    ws.append(["Company", "Role", "Location", "Apply link", "Job ID", "Fit"])
    style_header(ws, ws.max_row)
    jrows = c.execute("SELECT company,title,location,url,job_id,fit FROM jobs WHERE (applied IS NULL OR applied='') "
                      "AND url_status NOT LIKE 'Closed%' AND url_status NOT LIKE 'BROKEN%' "
                      "ORDER BY CASE WHEN fit LIKE 'Strong%' THEN 0 ELSE 1 END, found_at DESC LIMIT 25").fetchall()
    first_job_row = ws.max_row + 1
    for r in jrows:
        ws.append([_safe(r[0]), _safe(r[1]), r[2], r[3], r[4], r[5]])
    for row in ws.iter_rows(min_row=first_job_row):
        cell = row[3]
        if isinstance(cell.value, str) and cell.value.startswith("http"):
            cell.hyperlink = cell.value
            cell.value = "Open job"
            cell.font = link_font
    if not jrows:
        ws.append(["(none yet - run: python outreach.py jobs)"])
    widths(ws, [38, 34, 26, 22, 36, 70])

    # ---------------- Contacts & Mails
    ws = wb.create_sheet("Contacts & Mails")
    ws.append(["Company", "Email", "Name", "Status", "Subject", "Mail sent (IST)", "Follow-up sent (IST)",
               "Replied?", "Reply received (IST)", "Reply delay", "Reply type (auto-guess)",
               "What they wrote", "System note", "My Notes"])
    fills = []
    for r in c.execute("SELECT * FROM contacts ORDER BY (sent_at IS NULL), sent_at DESC, company, email"):
        delay = ""
        if r["replied"] and r["sent_at"] and r["reply_at"]:
            delay = _delta(parse_iso(r["sent_at"]), parse_iso(r["reply_at"]))
        ws.append([_safe(r["company"]), r["email"], r["first_name"], r["status"], _safe(r["subject"]),
                   _fmt(r["sent_at"]), _fmt(r["followup_at"]), "Yes" if r["replied"] else "No",
                   _fmt(r["reply_at"]), delay, r["reply_type"], _safe(r["reply_snippet"]),
                   _safe(r["note"]), r["my_notes"]])
        fills.append(green if r["replied"] else
                     red if r["status"] in ("bounced", "failed") else
                     orange if r["status"] == "invalid" else
                     yellow if r["status"] == "uncertain" else None)
    style_header(ws)
    for i, f in enumerate(fills, 2):
        if f:
            for cell in ws[i]:
                cell.fill = f
    wrap_all(ws)
    row_height(ws)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    widths(ws, [26, 36, 14, 11, 40, 20, 20, 9, 20, 11, 24, 60, 30, 30])

    # ---------------- Jobs Applied (tracks every job you apply to)
    ws = wb.create_sheet("Jobs Applied")
    ws.append(["Timestamp Applied (IST)", "Company", "Role", "Location", "Job Link (Apply URL)",
               "Job ID", "Source (ATS)", "Fit", "Link Status", "Notes", "Status"])
    for r in c.execute("SELECT * FROM jobs WHERE applied IS NOT NULL AND applied != '' "
                       "ORDER BY applied DESC"):
        ws.append([
            _fmt(r["applied"]) if r["applied"] not in ("Yes", "No", "Referral asked", "Skip") else _fmt(r["found_at"]),
            _safe(r["company"]),
            _safe(r["title"]),
            r["location"],
            r["url"],
            r["job_id"],
            r["source"],
            r["fit"],
            r["url_status"],
            r["notes"],
            r["applied"],
        ])
    style_header(ws)
    # make job link column clickable
    for row in ws.iter_rows(min_row=2):
        cell = row[4]
        if isinstance(cell.value, str) and cell.value.startswith("http"):
            cell.hyperlink = cell.value
            cell.value = cell.value  # keep full URL visible
            cell.font = link_font
    wrap_all(ws)
    row_height(ws)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    widths(ws, [22, 24, 44, 24, 60, 38, 20, 20, 18, 30, 14])

    # ---------------- Jobs
    ws = wb.create_sheet("Jobs (Fresher)")
    ws.append(["Company", "Role", "Location", "Job Link (Full URL)", "Link check", "Fit",
               "Job ID", "Found (IST)", "Posted",
               "People at this company from YOUR email list",
               "LinkedIn: NIT Durgapur alumni there",
               "LinkedIn: recruiters there", "Applied?", "Notes"])
    for r in c.execute("SELECT * FROM jobs ORDER BY CASE WHEN fit LIKE 'Strong%' THEN 0 ELSE 1 END, found_at DESC"):
        ws.append([_safe(r["company"]), _safe(r["title"]), r["location"], r["url"], r["url_status"], r["fit"],
                   r["job_id"], _fmt(r["found_at"]), r["posted_at"] or "",
                   r["referrals"], r["alumni_link"], r["recruiter_link"],
                   r["applied"], r["notes"]])
    style_header(ws)
    # col 3 (index 3) = Job Link
    for row in ws.iter_rows(min_row=2):
        cell = row[3]
        if isinstance(cell.value, str) and cell.value.startswith("http"):
            cell.hyperlink = cell.value
            cell.value = cell.value  # keep full URL so Job ID matching works
            cell.font = link_font
    make_links(ws, 10, "Search alumni")
    make_links(ws, 11, "Search recruiters")
    wrap_all(ws)
    row_height(ws)
    ws.freeze_panes = "C2"
    ws.auto_filter.ref = ws.dimensions
    dv = DataValidation(type="list", formula1='"Yes,No,Referral asked,Skip"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"M2:M{max(ws.max_row, 2) + 500}")
    widths(ws, [24, 44, 24, 60, 16, 20, 36, 20, 12, 46, 22, 22, 14, 30])

    # ---------------- Job Links Tracker
    ws = wb.create_sheet("Job Links Tracker")
    ws.append(["Company", "Role", "Location", "Work Mode (Remote/Hybrid/Onsite)",
               "Job Link", "Link Status (CRC)", "ATS Source", "Found (IST)", "Posted Date",
               "Fit", "Compensation / Salary Hint",
               "LinkedIn: Alumni", "LinkedIn: Recruiters",
               "Applied?", "Job ID"])
    jlt_rows = c.execute(
        "SELECT company, title, location, url, url_status, fit, source, found_at, posted_at, "
        "alumni_link, recruiter_link, applied, job_id, notes FROM jobs "
        "ORDER BY CASE WHEN fit LIKE 'Strong%' THEN 0 ELSE 1 END, found_at DESC"
    ).fetchall()
    for r in jlt_rows:
        loc = r["location"] or ""
        loc_lower = loc.lower()
        if any(x in loc_lower for x in ("remote", "work from home", "wfh", "anywhere")):
            wmode = "Remote"
        elif "hybrid" in loc_lower:
            wmode = "Hybrid"
        else:
            wmode = "Onsite"
        salary = _salary_hint(r["title"], r["notes"])
        ws.append([
            _safe(r["company"]),
            _safe(r["title"]),
            loc,
            wmode,
            r["url"],
            r["url_status"],
            r["source"],
            _fmt(r["found_at"]),
            r["posted_at"] or "",
            r["fit"],
            salary,
            r["alumni_link"],
            r["recruiter_link"],
            r["applied"] or "",
            r["job_id"],
        ])
    style_header(ws)
    # Job Link column (index 4) — clickable
    for row in ws.iter_rows(min_row=2):
        url_cell = row[4]
        if isinstance(url_cell.value, str) and url_cell.value.startswith("http"):
            url_cell.hyperlink = url_cell.value
            url_cell.font = link_font
        al_cell = row[11]
        if isinstance(al_cell.value, str) and al_cell.value.startswith("http"):
            al_cell.hyperlink = al_cell.value
            al_cell.value = "NIT DGP alumni"
            al_cell.font = link_font
        rr_cell = row[12]
        if isinstance(rr_cell.value, str) and rr_cell.value.startswith("http"):
            rr_cell.hyperlink = rr_cell.value
            rr_cell.value = "Recruiters"
            rr_cell.font = link_font
    wrap_all(ws)
    row_height(ws)
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = ws.dimensions
    widths(ws, [24, 44, 24, 18, 60, 18, 18, 20, 12, 20, 18, 22, 22, 14, 36])

    # ---------------- Watchlist (companies to track on job boards)
    import csv as _csv
    WATCHLIST = BASE / "Output" / "watchlist.csv"
    ws = wb.create_sheet("Watchlist")
    ws.append(["company", "ats", "slug"])
    style_header(ws)
    ws.append(["# Example: Razorpay,greenhouse,razorpaysoftwareprivatelimited", "", ""])
    ws.cell(ws.max_row, 1).font = Font(italic=True, color="808080")
    if WATCHLIST.exists():
        with open(WATCHLIST, newline="", encoding="utf-8-sig") as f:
            for row in _csv.DictReader(f):
                co = (row.get("company") or "").strip()
                ats = (row.get("ats") or "").strip()
                slug = (row.get("slug") or "").strip()
                if co and not co.startswith("#") and ats and slug:
                    ws.append([co, ats, slug])
    wrap_all(ws)
    widths(ws, [30, 16, 50])

    # ---------------- Audit log
    ws = wb.create_sheet("Audit Log")
    ws.append(["Timestamp (IST)", "Action", "Target", "Details", "Action needed from you"])
    for r in c.execute("SELECT ts,action,target,details,user_action FROM audit ORDER BY id DESC LIMIT 5000"):
        ws.append([_safe(x) for x in tuple(r)])
        if r["user_action"]:
            for cell in ws[ws.max_row]:
                cell.fill = yellow
    style_header(ws)
    wrap_all(ws)
    row_height(ws, default=35)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    widths(ws, [22, 22, 40, 80, 60])

    # ---------------- All Tracking (master consolidated sheet)
    ws_at = wb.create_sheet("All Tracking")

    # Styles for this sheet
    section_fill = PatternFill("solid", fgColor="BDD7EE")
    title_fill = PatternFill("solid", fgColor="1F4E78")
    action_fill = PatternFill("solid", fgColor="FFF2CC")  # yellow for action-needed rows

    def _at_section_header(label):
        """Append a big section-label row (light blue, bold size 13)."""
        ws_at.append([label])
        r = ws_at.max_row
        cell = ws_at.cell(r, 1)
        cell.fill = section_fill
        cell.font = Font(bold=True, size=13)
        cell.alignment = Alignment(vertical="center", wrap_text=False)
        ws_at.row_dimensions[r].height = 25

    def _at_col_header(cols):
        """Append a column-header row (dark blue, white bold font)."""
        ws_at.append(cols)
        r = ws_at.max_row
        for cell in ws_at[r]:
            if cell.value is not None:
                cell.fill = head_fill
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(vertical="center", wrap_text=True)

    def _at_blank(n=2):
        for _ in range(n):
            ws_at.append([])

    def _at_data_row(values, fill=None, links=None):
        """Append a data row with optional fill and hyperlinks.
        links = list of (col_idx_0based, url, label) tuples
        """
        ws_at.append(values)
        r = ws_at.max_row
        ws_at.row_dimensions[r].height = 40
        if fill:
            for cell in ws_at[r]:
                cell.fill = fill
        for cell in ws_at[r]:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
        if links:
            for ci, url, label in links:
                if url and isinstance(url, str) and url.startswith("http"):
                    c2 = ws_at.cell(r, ci + 1)
                    c2.hyperlink = url
                    c2.value = label
                    c2.font = link_font

    # --- Row 1: title bar (merged across 15 columns)
    ts_now = now().strftime("%Y-%m-%d %H:%M:%S")
    ws_at.append([f"ALL TRACKING — Job_Outreach_Tracker — Last updated: {ts_now}"])
    title_cell = ws_at.cell(1, 1)
    title_cell.font = Font(bold=True, size=14, color="FFFFFF")
    title_cell.fill = title_fill
    title_cell.alignment = Alignment(vertical="center", wrap_text=False)
    ws_at.merge_cells("A1:O1")
    ws_at.row_dimensions[1].height = 30
    ws_at.freeze_panes = "A2"

    # =========================================================
    # SECTION 1: SUMMARY
    # =========================================================
    _at_blank(1)
    _at_section_header("SUMMARY")
    _at_col_header(["Metric", "Value"])
    sent_total_at = q("SELECT COUNT(*) FROM contacts WHERE sent_at IS NOT NULL")
    replied_at = q("SELECT COUNT(*) FROM contacts WHERE replied=1")
    today_at = now().strftime("%Y-%m-%d")
    summary_metrics = [
        ("Last updated (IST)", now().strftime("%Y-%m-%d %H:%M:%S")),
        ("Unique contacts loaded", q("SELECT COUNT(*) FROM contacts")),
        ("Mails sent (first mail)", sent_total_at),
        ("Mails sent today (incl. follow-ups)",
         q("SELECT COUNT(*) FROM contacts WHERE substr(sent_at,1,10)=?", today_at)
         + q("SELECT COUNT(*) FROM contacts WHERE substr(followup_at,1,10)=?", today_at)),
        ("Still pending (not mailed yet)", q("SELECT COUNT(*) FROM contacts WHERE status='pending'")),
        ("Follow-ups sent", q("SELECT COUNT(*) FROM contacts WHERE followup_at IS NOT NULL")),
        ("Replies received", replied_at),
        ("Reply rate", f"{(100 * replied_at / sent_total_at):.1f}%" if sent_total_at else "-"),
        ("Bounced (server rejected)", q("SELECT COUNT(*) FROM contacts WHERE status='bounced'")),
        ("Invalid (person left / defunct)", q("SELECT COUNT(*) FROM contacts WHERE status='invalid'")),
        ("Failed", q("SELECT COUNT(*) FROM contacts WHERE status='failed'")),
        ("Uncertain (check Gmail Sent)", q("SELECT COUNT(*) FROM contacts WHERE status='uncertain'")),
        ("Skipped (personal / no-reply)", q("SELECT COUNT(*) FROM contacts WHERE status='skipped'")),
        ("Fresher jobs tracked", q("SELECT COUNT(*) FROM jobs")),
        ("Jobs not yet applied", q("SELECT COUNT(*) FROM jobs WHERE (applied IS NULL OR applied='')")),
    ]
    for metric, value in summary_metrics:
        ws_at.append([metric, value])
        r = ws_at.max_row
        ws_at.cell(r, 1).font = Font(bold=True)
        ws_at.row_dimensions[r].height = 20

    # =========================================================
    # SECTION 2: REPLIES NEEDING YOUR ACTION
    # =========================================================
    _at_blank()
    _at_section_header("REPLIES NEEDING YOUR ACTION")
    _at_col_header(["Company", "Email", "Reply Type", "Received (IST)", "What They Wrote"])
    action_rows = c.execute(
        "SELECT company, email, reply_type, reply_at, reply_snippet FROM contacts "
        "WHERE replied=1 AND reply_type IN ('Positive - action needed','Reply - please read') "
        "ORDER BY reply_at DESC"
    ).fetchall()
    for r in action_rows:
        _at_data_row([_safe(r[0]), r[1], r[2], _fmt(r[3]), _safe(r[4])], fill=green)
    if not action_rows:
        ws_at.append(["(none yet)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20

    # =========================================================
    # SECTION 3: JOBS TO APPLY (not yet applied, working links)
    # =========================================================
    _at_blank()
    _at_section_header("JOBS TO APPLY — OPEN THESE FIRST")
    jobs_apply_header_row = ws_at.max_row + 1
    _at_col_header(["Company", "Role", "Location", "Work Mode", "Apply Link", "Fit", "Compensation", "Job ID"])
    jobs_to_apply = c.execute(
        "SELECT company, title, location, url, url_status, fit, job_id, notes FROM jobs "
        "WHERE (applied IS NULL OR applied='') "
        "AND url_status NOT LIKE 'Closed%' AND url_status NOT LIKE 'BROKEN%' "
        "ORDER BY CASE WHEN fit LIKE 'Strong%' THEN 0 ELSE 1 END, found_at DESC LIMIT 50"
    ).fetchall()
    for r in jobs_to_apply:
        wmode = _work_mode(r["location"])
        salary = _salary_hint(r["title"], r["notes"])
        row_fill = green if "Strong" in (r["fit"] or "") else None
        url_val = r["url"]
        _at_data_row(
            [_safe(r["company"]), _safe(r["title"]), r["location"], wmode, url_val, r["fit"], salary, r["job_id"]],
            fill=row_fill,
            links=[(4, url_val, url_val)] if url_val else None,
        )
    if not jobs_to_apply:
        ws_at.append(["(none yet — run: python outreach.py jobs)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20
    # Set auto_filter on the Jobs to Apply column-header row
    ws_at.auto_filter.ref = (
        f"A{jobs_apply_header_row}:H{ws_at.max_row}"
    )

    # =========================================================
    # SECTION 4: ALL JOBS FOUND — JOB LINKS TRACKER
    # =========================================================
    _at_blank()
    _at_section_header("ALL JOBS FOUND — JOB LINKS TRACKER")
    _at_col_header(["Company", "Role", "Location", "Work Mode", "Job Link", "Link Status (CRC)",
                    "ATS Source", "Found (IST)", "Posted", "Fit", "Compensation",
                    "Alumni", "Recruiters", "Applied?", "Job ID"])
    all_jobs = c.execute(
        "SELECT company, title, location, url, url_status, fit, source, found_at, posted_at, "
        "alumni_link, recruiter_link, applied, job_id, notes FROM jobs "
        "ORDER BY CASE WHEN fit LIKE 'Strong%' THEN 0 ELSE 1 END, found_at DESC"
    ).fetchall()
    for r in all_jobs:
        wmode = _work_mode(r["location"])
        salary = _salary_hint(r["title"], r["notes"])
        row_fill = green if "Strong" in (r["fit"] or "") else None
        url_val = r["url"]
        al_val = r["alumni_link"]
        rr_val = r["recruiter_link"]
        _at_data_row(
            [_safe(r["company"]), _safe(r["title"]), r["location"], wmode,
             url_val, r["url_status"], r["source"], _fmt(r["found_at"]),
             r["posted_at"] or "", r["fit"], salary,
             al_val, rr_val, r["applied"] or "", r["job_id"]],
            fill=row_fill,
            links=(
                ([(4, url_val, url_val)] if url_val and url_val.startswith("http") else []) +
                ([(11, al_val, "NIT DGP alumni")] if al_val and al_val.startswith("http") else []) +
                ([(12, rr_val, "Recruiters")] if rr_val and rr_val.startswith("http") else [])
            ),
        )
    if not all_jobs:
        ws_at.append(["(none yet — run: python outreach.py jobs)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20

    # =========================================================
    # SECTION 5: JOBS APPLIED
    # =========================================================
    _at_blank()
    _at_section_header("JOBS APPLIED")
    _at_col_header(["Applied (IST)", "Company", "Role", "Location", "Job Link",
                    "Job ID", "ATS Source", "Fit", "Link Status", "Notes", "Status"])
    applied_jobs = c.execute(
        "SELECT * FROM jobs WHERE applied IS NOT NULL AND applied != '' ORDER BY applied DESC"
    ).fetchall()
    for r in applied_jobs:
        applied_ts = (_fmt(r["applied"])
                      if r["applied"] not in ("Yes", "No", "Referral asked", "Skip")
                      else _fmt(r["found_at"]))
        url_val = r["url"]
        _at_data_row(
            [applied_ts, _safe(r["company"]), _safe(r["title"]), r["location"],
             url_val, r["job_id"], r["source"], r["fit"],
             r["url_status"], r["notes"], r["applied"]],
            fill=green,
            links=[(4, url_val, url_val)] if url_val and url_val.startswith("http") else None,
        )
    if not applied_jobs:
        ws_at.append(["(none yet)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20

    # =========================================================
    # SECTION 6: CONTACTS & MAILS
    # =========================================================
    _at_blank()
    _at_section_header("CONTACTS & MAILS")
    contacts_header_row = ws_at.max_row + 1
    _at_col_header(["Company", "Email", "Name", "Status", "Subject", "Sent (IST)",
                    "Follow-up (IST)", "Replied?", "Reply (IST)", "Delay",
                    "Reply Type", "What They Wrote", "Note", "My Notes"])
    contacts_all = c.execute(
        "SELECT * FROM contacts ORDER BY (sent_at IS NULL), sent_at DESC, company, email"
    ).fetchall()
    for r in contacts_all:
        delay = ""
        if r["replied"] and r["sent_at"] and r["reply_at"]:
            delay = _delta(parse_iso(r["sent_at"]), parse_iso(r["reply_at"]))
        cfill = (green if r["replied"] else
                 red if r["status"] in ("bounced", "failed") else
                 orange if r["status"] == "invalid" else
                 yellow if r["status"] == "uncertain" else None)
        _at_data_row(
            [_safe(r["company"]), r["email"], r["first_name"], r["status"], _safe(r["subject"]),
             _fmt(r["sent_at"]), _fmt(r["followup_at"]), "Yes" if r["replied"] else "No",
             _fmt(r["reply_at"]), delay, r["reply_type"], _safe(r["reply_snippet"]),
             _safe(r["note"]), r["my_notes"]],
            fill=cfill,
        )
    if not contacts_all:
        ws_at.append(["(no contacts loaded yet)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20

    # =========================================================
    # SECTION 7: AUDIT LOG (last 2000)
    # =========================================================
    _at_blank()
    _at_section_header("AUDIT LOG")
    _at_col_header(["Timestamp (IST)", "Action", "Target", "Details", "Action Needed From You"])
    audit_rows = c.execute(
        "SELECT ts, action, target, details, user_action FROM audit ORDER BY id DESC LIMIT 2000"
    ).fetchall()
    for r in audit_rows:
        afill = yellow if r["user_action"] else None
        _at_data_row([_safe(x) for x in (r["ts"], r["action"], r["target"], r["details"], r["user_action"])],
                     fill=afill)
    if not audit_rows:
        ws_at.append(["(no audit entries yet)"])
        ws_at.row_dimensions[ws_at.max_row].height = 20

    # --- Column widths for All Tracking sheet
    at_widths = {
        1: 24,   # Company
        2: 44,   # Role/Title
        3: 24,   # Location
        4: 20,   # Work Mode / short status
        5: 60,   # Apply Link / Job Link (URL)
        6: 20,   # Fit / Link Status
        7: 24,   # ATS Source / Reply Type
        8: 20,   # Found (IST) / dates
        9: 14,   # Posted / short status
        10: 20,  # Fit / Replied?
        11: 30,  # Compensation / Reply (IST)
        12: 22,  # Alumni / Delay
        13: 22,  # Recruiters / Reply Type
        14: 14,  # Applied? / What They Wrote
        15: 36,  # Job ID / Note
    }
    for col_i, w in at_widths.items():
        ws_at.column_dimensions[get_column_letter(col_i)].width = w

    # Move All Tracking to position 0 (first sheet)
    wb.move_sheet("All Tracking", offset=-len(wb.sheetnames) + 1)

    tmp = EXCEL_OUT.with_name("_tracker_tmp.xlsx")
    wb.save(tmp)
    try:
        os.replace(tmp, EXCEL_OUT)
        return EXCEL_OUT
    except PermissionError:
        alt = EXCEL_OUT.with_name(f"{TRACKER_PREFIX}_{now():%Y%m%d_%H%M}.xlsx")
        os.replace(tmp, alt)
        print(f"NOTE: {EXCEL_OUT.name} is open in Excel, saved as {alt.name} instead. Close Excel to avoid this.")
        return alt
