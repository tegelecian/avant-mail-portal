"""
Avant Mail Portal
-----------------------
Internal tool: upload a contact list (CSV/XLSX), compose one email with merge
fields, attach files, and send an individual personalized email to each
contact through Microsoft 365 (Microsoft Graph API).

Each message is sent one-at-a-time from the configured mailbox, so every
recipient gets a normal personal email, replies land in the sender's inbox,
and copies appear in the sender's Sent Items.

Run:  python app.py     (see README.md for Azure / Microsoft 365 setup)
"""

import base64
import csv
import html
import io
import json
import mimetypes
import os
import re
import secrets
import shutil
import signal
import sqlite3
import sys
import threading
import time
import uuid
from datetime import datetime, date, timedelta, timezone

from flask import (Flask, request, redirect, url_for, render_template,
                   flash, session, jsonify, send_file, abort)

# ---------------------------------------------------------------------------
# Configuration (environment variables; see .env.example)
# ---------------------------------------------------------------------------

def _load_dotenv(path=".env"):
    """Tiny .env loader so no extra dependency is needed."""
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                key, _, value = line.partition("=")
                os.environ.setdefault(key.strip(), value.strip())

_load_dotenv()

BASE_DIR      = os.path.dirname(os.path.abspath(__file__))
DATA_DIR      = os.path.join(BASE_DIR, "data")
UPLOAD_DIR    = os.path.join(DATA_DIR, "attachments")
DB_PATH       = os.path.join(DATA_DIR, "portal.db")

TENANT_ID       = os.environ.get("TENANT_ID", "")
CLIENT_ID       = os.environ.get("CLIENT_ID", "")
CLIENT_SECRET   = os.environ.get("CLIENT_SECRET", "")
SENDER_EMAIL    = os.environ.get("SENDER_EMAIL", "")
SENDER_NAME     = os.environ.get("SENDER_NAME", "")
PORTAL_PASSWORD = os.environ.get("PORTAL_PASSWORD", "changeme")

def _parse_users(raw):
    """PORTAL_USERS="Denise Berdin|dberdin@x.com|pw;Gill Berdin|gill@x.com|pw2"
    Each person logs in with their own password and sends from their own
    mailbox; everyone sees all campaigns."""
    users = []
    for part in (raw or "").split(";"):
        bits = [b.strip() for b in part.split("|")]
        if len(bits) == 3 and all(bits):
            users.append({"name": bits[0], "email": bits[1], "password": bits[2]})
    return users

USERS = _parse_users(os.environ.get("PORTAL_USERS", ""))
MULTI_USER = bool(USERS)
if not USERS:  # classic single shared-password setup
    USERS = [{"name": SENDER_NAME or "Team", "email": SENDER_EMAIL,
              "password": PORTAL_PASSWORD}]
DRY_RUN         = os.environ.get("DRY_RUN", "true").lower() in ("1", "true", "yes")
# Let "Send yourself a test" deliver a real email even while DRY_RUN is on
# (campaign sends stay simulated). Needs the Graph credentials filled in.
TEST_SEND_REAL  = os.environ.get("TEST_SEND_REAL", "false").lower() in ("1", "true", "yes")

# Exchange Online allows ~30 messages/minute and 10,000 recipients/day per
# mailbox. Defaults stay safely under both.
RATE_PER_MINUTE   = int(os.environ.get("RATE_PER_MINUTE", "20"))
DAILY_SEND_CAP    = int(os.environ.get("DAILY_SEND_CAP", "8000"))
MAX_ATTACH_BYTES  = 15 * 1024 * 1024  # per-email total; big messages go via upload sessions
MAX_LINK_BYTES    = 100 * 1024 * 1024  # "send as download links" mode — nothing rides in the email
GRAPH_SIMPLE_MAX  = int(2.5 * 1024 * 1024)  # above this, Graph's 4 MB sendMail cap looms
GRAPH_CHUNK       = 3_276_800         # upload-session chunk: multiple of 320 KiB

# Open/click tracking only works if recipients' mail apps can reach the portal.
# Set PUBLIC_URL to the portal's internet-reachable address (e.g. through a
# Cloudflare Tunnel) to enable it. Leave blank = tracking off, sending still works.
PUBLIC_URL         = os.environ.get("PUBLIC_URL", "").rstrip("/")
TRACK_OPENS        = os.environ.get("TRACK_OPENS", "true").lower() in ("1", "true", "yes")
REPLY_SCAN_MINUTES = int(os.environ.get("REPLY_SCAN_MINUTES", "15"))

def tracking_active():
    return bool(PUBLIC_URL) and TRACK_OPENS

# Azure client secrets expire (TJ's tenant sets the date). Fill in
# SECRET_EXPIRES=YYYY-MM-DD and the portal warns for 30 days beforehand,
# instead of sending suddenly failing with an auth error months from now.
SECRET_EXPIRES = os.environ.get("SECRET_EXPIRES", "")

def secret_days_left():
    if not SECRET_EXPIRES:
        return None
    try:
        return (date.fromisoformat(SECRET_EXPIRES) - date.today()).days
    except ValueError:
        return None

DEFAULT_FOOTER = os.environ.get(
    "DEFAULT_FOOTER",
    "Avant Real Estate | 2875 Pomona Blvd, Pomona, CA 91768\n"
    "You are receiving this because you have worked with or inquired with Avant Real Estate. "
    "If you would prefer not to receive these emails, simply reply with \"Unsubscribe\".")

os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET", secrets.token_hex(32))
# Whole-request ceiling: link-mode files (100 MB) + body/contacts headroom.
# Caddy's request_body max_size (deploy/Caddyfile) must be at least this.
app.config["MAX_CONTENT_LENGTH"] = 110 * 1024 * 1024
# Pasted images ride inside the "body" form field as base64 data: URIs, and
# Werkzeug caps non-file multipart fields at 500 KB by default — raise it or
# one pasted photo 413s the whole compose form. (Files don't count here.)
app.config["MAX_FORM_MEMORY_SIZE"] = 32 * 1024 * 1024


# Session cookie hardening. Secure only on Render — local dev is plain http
# and a Secure cookie there would make login silently fail.
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
if os.environ.get("RENDER"):
    app.config["SESSION_COOKIE_SECURE"] = True


@app.errorhandler(413)
def too_large(_e):
    flash("That upload is too large. Files may total up to "
          f"{MAX_ATTACH_BYTES/1024/1024:.0f} MB as attachments, or "
          f"{MAX_LINK_BYTES/1024/1024:.0f} MB when sent as download links.", "error")
    ref = request.referrer or ""
    if ref.startswith(request.host_url):
        return redirect(ref)
    return redirect(url_for("dashboard"))

@app.errorhandler(404)
def not_found(_e):
    return render_template("error.html", code="404", title="Page not found",
                           message="That page doesn't exist — it may have been "
                                   "deleted, or the link is out of date."), 404

@app.errorhandler(500)
def server_error(_e):
    # The traceback has already been logged by log_exception below (or Flask).
    try:
        return render_template("error.html", code="500", title="Something went wrong",
                               message="The portal hit an unexpected error. Nothing "
                                       "was sent that shouldn't have been, and your "
                                       "saved campaigns, contacts and templates are "
                                       "safe."), 500
    except Exception:
        return "Something went wrong. Please go back and try again.", 500

@app.errorhandler(Exception)
def log_exception(e):
    """Log the full traceback (visible in Render logs), then show the friendly
    500 page instead of Werkzeug's bare 'Internal Server Error'."""
    from werkzeug.exceptions import HTTPException
    if isinstance(e, HTTPException):
        return e  # already handled (404/413/... keep their own handlers)
    import traceback
    print(f"[error] unhandled exception on {request.method} {request.path}:")
    traceback.print_exc()
    return server_error(e)

# ---------------------------------------------------------------------------
# Database
# ---------------------------------------------------------------------------

from contextlib import contextmanager

@contextmanager
def db():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA busy_timeout=15000")
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise
    finally:
        conn.close()

def _init_wal():
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.execute("PRAGMA journal_mode=WAL")
    conn.close()

_init_wal()

ADDRESS_RE = re.compile(r"[a-z0-9._%+'-]+@[a-z0-9-]+(?:\.[a-z0-9-]+)*\.[a-z]{2,}")

def extract_addresses(text):
    """Bare lower-case addresses found anywhere in text: 'Bill <b@x.com>;' -> ['b@x.com']."""
    return [a.strip(".'-") for a in ADDRESS_RE.findall((text or "").lower())]

def init_db():
    with db() as conn:
        conn.executescript("""
        CREATE TABLE IF NOT EXISTS campaigns(
            id TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            subject TEXT NOT NULL,
            body TEXT NOT NULL,
            is_html INTEGER DEFAULT 0,
            footer TEXT DEFAULT '',
            status TEXT DEFAULT 'draft',          -- draft/sending/paused/completed/cancelled
            created_at TEXT,
            launched_at TEXT,
            parse_stats TEXT DEFAULT '{}'
        );
        CREATE TABLE IF NOT EXISTS recipients(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            campaign_id TEXT NOT NULL,
            email TEXT NOT NULL,
            name TEXT DEFAULT '',
            first_name TEXT DEFAULT '',
            company TEXT DEFAULT '',
            status TEXT DEFAULT 'pending',        -- pending/sent/failed/skipped
            error TEXT DEFAULT '',
            sent_at TEXT
        );
        CREATE INDEX IF NOT EXISTS idx_recip_campaign ON recipients(campaign_id, status);
        CREATE INDEX IF NOT EXISTS idx_recip_sent ON recipients(sent_at);
        CREATE TABLE IF NOT EXISTS attachments(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            campaign_id TEXT NOT NULL,
            filename TEXT NOT NULL,
            stored_path TEXT NOT NULL,
            size INTEGER
        );
        CREATE TABLE IF NOT EXISTS suppression(
            email TEXT PRIMARY KEY,
            reason TEXT DEFAULT '',
            added_at TEXT
        );
        CREATE TABLE IF NOT EXISTS contact_groups(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            created_at TEXT
        );
        CREATE TABLE IF NOT EXISTS contacts(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            group_id INTEGER NOT NULL,
            email TEXT NOT NULL,
            name TEXT DEFAULT '',
            first_name TEXT DEFAULT '',
            company TEXT DEFAULT '',
            added_at TEXT,
            UNIQUE(group_id, email)
        );
        CREATE TABLE IF NOT EXISTS templates(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE,
            subject TEXT DEFAULT '',
            body TEXT DEFAULT '',
            is_html INTEGER DEFAULT 0,
            created_at TEXT
        );
        CREATE TABLE IF NOT EXISTS scan_state(
            mailbox TEXT PRIMARY KEY,             -- inbox scan cursor, one per sending mailbox
            scanned_to TEXT,                      -- UTC receivedDateTime reached so far
            behind INTEGER DEFAULT 0,             -- 1 = stopped mid-backlog, resume exactly here
            updated_at TEXT
        );
        """)
        # Safe migrations for databases created by earlier versions.
        for table, col, decl in [
            ("recipients", "token",      "TEXT"),
            ("recipients", "opened_at",  "TEXT"),
            ("recipients", "clicked_at", "TEXT"),
            ("recipients", "replied_at", "TEXT"),
            ("recipients", "bounced",    "INTEGER DEFAULT 0"),
            ("campaigns",  "parent_id",  "TEXT"),
            ("campaigns",  "audience",   "TEXT DEFAULT ''"),
            ("campaigns",  "scheduled_at", "TEXT"),
            ("campaigns",  "track",      "INTEGER DEFAULT 1"),
            ("campaigns",  "last_scan",  "TEXT"),
            ("campaigns",  "sender_email", "TEXT DEFAULT ''"),
            ("campaigns",  "sender_name",  "TEXT DEFAULT ''"),
            ("campaigns",  "files_as_links", "INTEGER DEFAULT 0"),
            ("campaigns",  "updated_at",   "TEXT"),
            ("campaigns",  "archived_at",  "TEXT"),
            ("attachments", "public_token", "TEXT"),
            ("scan_state", "behind", "INTEGER DEFAULT 0"),
        ]:
            try:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {col} {decl}")
            except sqlite3.OperationalError:
                pass
        # Unsubscribes pasted from Outlook were stored as "<a@b.com>", "a@b.com." etc. and never
        # matched at send time (Nov 2026). Add the clean address next to every such entry.
        for s in conn.execute("SELECT email, reason, added_at FROM suppression").fetchall():
            for clean in extract_addresses(s["email"]):
                if clean != s["email"]:
                    conn.execute("INSERT OR IGNORE INTO suppression(email,reason,added_at) "
                                 "VALUES(?,?,?)", (clean, s["reason"], s["added_at"]))
        # Every file gets an unguessable download token for "send as link" mode.
        for a in conn.execute("SELECT id FROM attachments WHERE public_token IS NULL").fetchall():
            conn.execute("UPDATE attachments SET public_token=? WHERE id=?",
                         (secrets.token_hex(16), a["id"]))

init_db()

# ---------------------------------------------------------------------------
# Backups + integrity (the database is the whole product — treat it that way)
# ---------------------------------------------------------------------------

BACKUP_DIR  = os.path.join(DATA_DIR, "backups")
BACKUP_KEEP = 7

# Result of the last PRAGMA quick_check; non-empty = corruption found.
# Single-process app (1 gunicorn worker), so a module global is fine.
_integrity_error = ""

# The nightly job (worker thread) and /backup.zip (request thread) can both
# call make_backup — serialize them or the same zip gets written twice at once.
_backup_lock = threading.Lock()

def make_backup():
    """Zip a consistent DB snapshot (sqlite backup API, safe under WAL)
    together with the uploaded attachments. Returns the zip path."""
    import shutil
    import zipfile
    with _backup_lock:
        os.makedirs(BACKUP_DIR, exist_ok=True)
        # Prune oldest first so peak disk usage stays at BACKUP_KEEP zips.
        old = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("portal-backup-"))
        for f in old[:-(BACKUP_KEEP - 1) or None]:
            os.remove(os.path.join(BACKUP_DIR, f))
        # A full disk would take SQLite down with it — refuse loudly instead.
        free = shutil.disk_usage(DATA_DIR).free
        need = os.path.getsize(DB_PATH) + sum(
            os.path.getsize(os.path.join(r, fn))
            for r, _d, fs in os.walk(UPLOAD_DIR) for fn in fs)
        if free < need + 100 * 1024 * 1024:  # keep 100 MB headroom for the DB
            raise RuntimeError(
                f"Not enough disk space for a backup ({free/1e6:.0f} MB free, "
                f"~{need/1e6:.0f} MB needed). Delete old campaigns' attachments "
                "or increase the disk size.")
        stamp = date.today().isoformat()
        path   = os.path.join(BACKUP_DIR, f"portal-backup-{stamp}.zip")
        tmp_db = os.path.join(BACKUP_DIR, f".snapshot-{stamp}.db")
        src = sqlite3.connect(DB_PATH, timeout=15)
        try:
            dst = sqlite3.connect(tmp_db)
            with dst:
                src.backup(dst)
            dst.close()
        finally:
            src.close()
        try:
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                z.write(tmp_db, "portal.db")
                for root, _dirs, files in os.walk(UPLOAD_DIR):
                    for fn in files:
                        full = os.path.join(root, fn)
                        z.write(full, os.path.relpath(full, DATA_DIR))
        finally:
            os.remove(tmp_db)
        return path

def check_integrity():
    """Run SQLite's quick_check; surface any problem on every page (banner)
    so corruption is caught the day it happens, not when a page 500s."""
    global _integrity_error
    try:
        with db() as conn:
            row = conn.execute("PRAGMA quick_check").fetchone()
        _integrity_error = "" if (row and row[0] == "ok") else (row[0] if row else "no result")
    except Exception as e:
        _integrity_error = str(e)
    if _integrity_error:
        print(f"[maintenance] DATABASE INTEGRITY PROBLEM: {_integrity_error}")

_last_maintenance_day = ""
_backup_error = ""

def _daily_maintenance():
    """Once a day, from the worker thread while it's idle."""
    global _last_maintenance_day, _backup_error
    today = date.today().isoformat()
    if _last_maintenance_day == today:
        return
    _last_maintenance_day = today
    try:
        path = make_backup()
        _backup_error = ""
        print(f"[maintenance] nightly backup written: {path}")
    except Exception as e:
        _backup_error = str(e)
        print(f"[maintenance] BACKUP FAILED: {e}")
    check_integrity()

# ---------------------------------------------------------------------------
# Microsoft Graph
# ---------------------------------------------------------------------------

_token_cache = {"token": None, "expires": 0}
_token_lock = threading.Lock()

def graph_configured():
    return all([TENANT_ID, CLIENT_ID, CLIENT_SECRET, SENDER_EMAIL])

def get_graph_token():
    """Client-credentials token for Microsoft Graph, cached until near expiry."""
    import msal
    with _token_lock:
        if _token_cache["token"] and time.time() < _token_cache["expires"] - 120:
            return _token_cache["token"]
        authority = f"https://login.microsoftonline.com/{TENANT_ID}"
        client = msal.ConfidentialClientApplication(
            CLIENT_ID, authority=authority, client_credential=CLIENT_SECRET)
        result = client.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"])
        if "access_token" not in result:
            raise RuntimeError(result.get("error_description", "Could not get Graph token"))
        _token_cache["token"] = result["access_token"]
        _token_cache["expires"] = time.time() + int(result.get("expires_in", 3600))
        return _token_cache["token"]

def _graph_error(resp):
    """(handled, err) for a non-success Graph response; sleeps on throttle."""
    if resp.status_code == 429:  # throttled — wait and signal retry
        wait = int(resp.headers.get("Retry-After", "60"))
        time.sleep(min(wait, 300))
        return "RETRY"
    try:
        detail = resp.json().get("error", {}).get("message", resp.text[:200])
    except Exception:
        detail = resp.text[:200]
    return f"HTTP {resp.status_code}: {detail}"

def send_via_graph(to_email, to_name, subject, html_body, attachments,
                   force_real=False, sender_email="", sender_name=""):
    """Send one message as the given sender mailbox (defaults to the
    configured SENDER_EMAIL). Returns (ok, error_message)."""
    import requests as rq
    sender_email = sender_email or SENDER_EMAIL
    sender_name = sender_name or SENDER_NAME
    if DRY_RUN and not force_real:
        time.sleep(0.05)  # simulate latency so progress is visible in tests
        return True, ""
    try:
        token = get_graph_token()
    except Exception as e:
        return False, f"Auth error: {e}"

    message = {
        "subject": subject,
        "body": {"contentType": "HTML", "content": html_body},
        "toRecipients": [{"emailAddress": {"address": to_email, "name": to_name or to_email}}],
    }
    if sender_name:
        message["from"] = {"emailAddress": {"address": sender_email, "name": sender_name}}

    attachments = attachments or []
    approx = len(html_body) + sum(len(a.get("contentBytes", "")) for a in attachments)
    if approx > GRAPH_SIMPLE_MAX:
        return _send_via_graph_large(rq, token, message, attachments, sender_email)
    if attachments:
        message["attachments"] = attachments

    url = f"https://graph.microsoft.com/v1.0/users/{sender_email}/sendMail"
    try:
        resp = rq.post(url,
                       headers={"Authorization": f"Bearer {token}",
                                "Content-Type": "application/json"},
                       json={"message": message, "saveToSentItems": True},
                       timeout=60)
    except Exception as e:
        return False, f"Network error: {e}"

    if resp.status_code == 202:
        return True, ""
    return False, _graph_error(resp)

def _send_via_graph_large(rq, token, message, attachments, sender_email):
    """Messages over the sendMail request cap: create a draft, add each
    attachment (chunked upload session when the file itself is big), send.
    On failure the leftover draft is deleted so it doesn't litter the mailbox."""
    base = f"https://graph.microsoft.com/v1.0/users/{sender_email}"
    headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
    msg_id = None

    def fail(err):
        if msg_id is not None:
            try:
                rq.delete(f"{base}/messages/{msg_id}", headers=headers, timeout=30)
            except Exception:
                pass
        return False, err

    try:
        resp = rq.post(base + "/messages", headers=headers, json=message, timeout=60)
        if resp.status_code == 403:
            # Mail.Send alone covers sendMail; creating a draft needs Mail.ReadWrite.
            return False, ("Attachments this large are sent as a draft message, which needs "
                           "the Mail.ReadWrite (Application) permission on the Microsoft 365 "
                           "app — ask IT to add it in Azure and grant admin consent, use a "
                           f"flyer under {GRAPH_SIMPLE_MAX // 1024 // 1024} MB, or switch the "
                           "campaign to send files as download links.")
        if resp.status_code not in (200, 201):
            return False, _graph_error(resp)
        msg_id = resp.json()["id"]

        for a in attachments:
            raw = base64.b64decode(a.get("contentBytes", ""))
            if len(raw) <= GRAPH_SIMPLE_MAX:
                resp = rq.post(f"{base}/messages/{msg_id}/attachments",
                               headers=headers, json=a, timeout=120)
                if resp.status_code not in (200, 201):
                    return fail(_graph_error(resp))
                continue
            item = {"attachmentType": "file", "name": a["name"], "size": len(raw)}
            if a.get("contentId"):
                item["contentId"], item["isInline"] = a["contentId"], True
            resp = rq.post(f"{base}/messages/{msg_id}/attachments/createUploadSession",
                           headers=headers, json={"AttachmentItem": item}, timeout=60)
            if resp.status_code not in (200, 201):
                return fail(_graph_error(resp))
            upload_url = resp.json()["uploadUrl"]  # pre-authenticated: no auth header
            for start in range(0, len(raw), GRAPH_CHUNK):
                chunk = raw[start:start + GRAPH_CHUNK]
                resp = rq.put(upload_url, data=chunk, timeout=300, headers={
                    "Content-Length": str(len(chunk)),
                    "Content-Range": f"bytes {start}-{start + len(chunk) - 1}/{len(raw)}"})
                if resp.status_code not in (200, 201, 202):
                    return fail(_graph_error(resp))

        resp = rq.post(f"{base}/messages/{msg_id}/send", headers=headers, timeout=60)
        if resp.status_code == 202:
            return True, ""
        return fail(_graph_error(resp))
    except Exception as e:
        return fail(f"Network error: {e}")

# ---------------------------------------------------------------------------
# Personalization + body rendering
# ---------------------------------------------------------------------------

TOKEN_RE = re.compile(r"\{\{\s*([a-zA-Z _-]+?)\s*\}\}")

def personalize(text, r):
    """Replace {{FirstName}} / {{Name}} / {{Company}} / {{Email}} tokens."""
    values = {
        "firstname": r["first_name"] or r["name"] or "there",
        "first name": r["first_name"] or r["name"] or "there",
        "first_name": r["first_name"] or r["name"] or "there",
        "name": r["name"] or r["first_name"] or "there",
        "fullname": r["name"] or r["first_name"] or "there",
        "full name": r["name"] or r["first_name"] or "there",
        "company": r["company"] or "",
        "email": r["email"],
    }
    def sub(m):
        return values.get(m.group(1).strip().lower(), m.group(0))
    return TOKEN_RE.sub(sub, text or "")

URL_IN_TEXT_RE = re.compile(r"(https?://[^\s<]+)")

def _autolink(escaped_text):
    return URL_IN_TEXT_RE.sub(r'<a href="\1">\1</a>', escaped_text)

def plain_to_html(text):
    """Escape plain text; convert paragraphs, line breaks, *,- bullets, and links."""
    lines = (text or "").replace("\r\n", "\n").split("\n")
    out, in_list = [], False
    for raw in lines:
        line = raw.rstrip()
        bullet = re.match(r"^\s*[\*\-\u2022]\s+(.*)$", line)
        if bullet:
            if not in_list:
                out.append("<ul style='margin:0 0 12px 22px;padding:0;'>")
                in_list = True
            out.append(f"<li>{_autolink(html.escape(bullet.group(1)))}</li>")
            continue
        if in_list:
            out.append("</ul>")
            in_list = False
        if line == "":
            out.append("<br>")
        else:
            out.append(_autolink(html.escape(line)) + "<br>")
    if in_list:
        out.append("</ul>")
    return "\n".join(out)

DATA_URI_IMG_RE = re.compile(r'src="data:(image/[a-zA-Z+.-]+);base64,([^"]+)"')

def extract_inline_images(html_body):
    """Pull pasted images (data: URIs) out of the body and turn them into
    Graph inline attachments referenced by cid: — most mail clients (Outlook
    especially) refuse to display data: URIs, so this is how pasted pictures
    actually show up for recipients. Returns (html, inline_attachments)."""
    inline = []
    def repl(m):
        cid = f"inline{len(inline) + 1}"
        ext = mimetypes.guess_extension(m.group(1)) or ".png"
        inline.append({
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": f"image{len(inline) + 1}{ext}",
            "contentType": m.group(1),
            "contentBytes": m.group(2),
            "contentId": cid,
            "isInline": True,
        })
        return f'src="cid:{cid}"'
    return DATA_URI_IMG_RE.sub(repl, html_body), inline

HREF_RE = re.compile(r'href="(https?://[^"]+)"')

def add_tracking(html_body, token):
    """Rewrite links through the click tracker and append the open pixel."""
    if not (tracking_active() and token):
        return html_body
    def rewrite(m):
        from urllib.parse import quote
        return f'href="{PUBLIC_URL}/c/{token}?u={quote(m.group(1), safe="")}"'
    tracked = HREF_RE.sub(rewrite, html_body)
    tracked += (f'<img src="{PUBLIC_URL}/t/{token}.gif" width="1" height="1" '
                'alt="" style="display:none;">')
    return tracked

def file_link_url(a):
    from urllib.parse import quote
    return f"{PUBLIC_URL}/f/{a['public_token']}/{quote(a['filename'])}"

def file_links_html(campaign_id):
    """"Send as link" mode: the campaign's files as download links instead of
    attachments — keeps every message small enough for plain sendMail, which
    needs only Mail.Send (big attachments need Mail.ReadWrite)."""
    with db() as conn:
        files = conn.execute("SELECT * FROM attachments WHERE campaign_id=? ORDER BY id",
                             (campaign_id,)).fetchall()
    if not files:
        return ""
    items = "".join(
        f"<li><a href=\"{html.escape(file_link_url(a))}\">{html.escape(a['filename'])}</a>"
        f" <span style='color:#6b6b6b;'>({(a['size'] or 0) / 1024 / 1024:.1f} MB)</span></li>"
        for a in files)
    return ("<div style='margin:14px 0 4px;'><strong>Download:</strong>"
            "<ul style='margin:4px 0 0;padding-left:20px;'>" + items + "</ul></div>")

def build_email_html(campaign, recipient, with_tracking=False):
    """Final HTML for one recipient — styled like a normal Outlook message."""
    body_src = personalize(campaign["body"], recipient)
    body_html = body_src if campaign["is_html"] else plain_to_html(body_src)
    if campaign["files_as_links"]:
        body_html += file_links_html(campaign["id"])
    footer_html = ""
    if campaign["footer"]:
        footer_html = ("<br><div style='font-size:9pt;color:#6b6b6b;"
                       "border-top:1px solid #dddddd;padding-top:8px;'>"
                       + plain_to_html(personalize(campaign["footer"], recipient))
                       + "</div>")
    out = ("<div style=\"font-family:Calibri,Arial,sans-serif;"
           "font-size:11pt;color:#1a1a1a;line-height:1.45;\">"
           + body_html + footer_html + "</div>")
    if with_tracking and campaign["track"]:
        out = add_tracking(out, recipient["token"])
    return out

def first_name_of(full):
    full = (full or "").strip()
    if not full:
        return ""
    return full.split()[0].strip(",").title() if full else ""

# ---------------------------------------------------------------------------
# Reply / bounce / unsubscribe detection (Microsoft Graph, Mail.Read)
# ---------------------------------------------------------------------------

BOUNCE_SENDERS = ("mailer-daemon", "postmaster", "microsoftexchange")
BOUNCE_SUBJECTS = ("undeliverable", "delivery has failed", "returned mail",
                   "delivery status notification", "mail delivery failed")

# People rarely write "unsubscribe": Nov 2026 a recipient replied "Please remove me/us from your
# email list", wasn't suppressed, and got the next campaign. Match the common ways of saying it.
OPT_OUT_PHRASES = ("unsubscribe", "remove me", "remove us", "take me off", "take us off",
                   "opt out", "opt-out", "stop emailing", "stop sending", "do not email",
                   "don't email", "no more email", "off your list", "off your email list",
                   "off your mailing list", "from your list", "from your email list",
                   "from your mailing list")

def apply_inbox_messages(conn, campaign_id, messages):
    """Match inbox messages to a campaign's recipients.
    Marks replies, auto-suppresses 'unsubscribe' replies, flags bounces.
    Pure function over message dicts so it can be tested without Graph."""
    recips = {r["email"]: dict(r) for r in conn.execute(
        "SELECT * FROM recipients WHERE campaign_id=? AND status='sent'",
        (campaign_id,))}
    if not recips:
        return {"replied": 0, "unsubscribed": 0, "bounced": 0}
    now = datetime.now().isoformat(timespec="seconds")
    result = {"replied": 0, "unsubscribed": 0, "bounced": 0}
    for m in messages:
        sender = ((m.get("from") or {}).get("emailAddress") or {}).get("address", "").lower()
        subject = (m.get("subject") or "").lower()
        preview = (m.get("bodyPreview") or "").lower()
        received = (m.get("receivedDateTime") or now)[:19]

        if any(b in sender for b in BOUNCE_SENDERS) or \
           any(subject.startswith(b) or b in subject for b in BOUNCE_SUBJECTS):
            # bodyPreview is truncated (~255 chars) and NDRs often bury the
            # failed address deeper, so search the full body too when present.
            body = (((m.get("body") or {}).get("content")) or "").lower()
            blob = subject + " " + preview + " " + body
            for email, r in recips.items():
                if email in blob and not r.get("bounced"):
                    conn.execute("UPDATE recipients SET bounced=1 WHERE id=?", (r["id"],))
                    conn.execute("INSERT OR IGNORE INTO suppression(email,reason,added_at) "
                                 "VALUES(?,?,?)", (email, "bounced", now))
                    r["bounced"] = 1
                    result["bounced"] += 1
            continue

        opt_out = any(p in subject or p in preview for p in OPT_OUT_PHRASES)
        r = recips.get(sender)
        if not r:
            # Asked to be removed, but from a different address than the one we mailed
            # (alias, assistant, forwarded). The quoted "To:" line still names the address
            # on our list — suppress that one, and the address they wrote from.
            if opt_out and sender:
                body = (((m.get("body") or {}).get("content")) or "").lower()
                quoted = [e for e in dict.fromkeys(extract_addresses(body)) if e in recips]
                if 1 <= len(quoted) <= 3:
                    for email in quoted + [sender]:
                        cur = conn.execute(
                            "INSERT OR IGNORE INTO suppression(email,reason,added_at) "
                            "VALUES(?,?,?)", (email, "asked by reply", now))
                        if cur.rowcount and email != sender:
                            result["unsubscribed"] += 1
            continue
        if not r.get("replied_at"):
            conn.execute("UPDATE recipients SET replied_at=? WHERE id=?",
                         (received, r["id"]))
            r["replied_at"] = received
            result["replied"] += 1
        if opt_out:
            cur = conn.execute("INSERT OR IGNORE INTO suppression(email,reason,added_at) "
                               "VALUES(?,?,?)", (sender, "asked by reply", now))
            if cur.rowcount:
                result["unsubscribed"] += 1
    return result

def _utc_z(local_iso):
    """Portal timestamps are naive server-local time; Graph filters want UTC."""
    return (datetime.fromisoformat(local_iso[:19]).astimezone(timezone.utc)
            .strftime("%Y-%m-%dT%H:%M:%SZ"))

def _mailbox_of(camp):
    return (camp["sender_email"] or SENDER_EMAIL or "").strip().lower()

_scan_lock = threading.Lock()

def scan_mailbox(mailbox, max_pages=40):
    """Read a mailbox's mail forward from where the last scan stopped and apply it to every
    campaign sent from that mailbox. Returns (ok, info, per_campaign_totals, caught_up).

    The old scan asked Graph for the newest 300 messages since a campaign's launch. That
    list spans ALL folders, and every campaign email leaves a copy in Sent Items — so a
    "please remove me" that arrived while a campaign was still sending sat underneath
    hundreds of sent copies and was never read (Dec 2026: people who had asked to be
    removed kept getting emails). Now we walk oldest -> newest with a saved cursor
    (scan_state), so nothing is skipped however much mail there is. With no cursor yet the
    walk starts at the mailbox's first campaign, which re-reads the whole history once and
    picks up every request the old scan missed."""
    mailbox = (mailbox or "").strip().lower()
    if not mailbox:
        return False, "No mailbox to scan.", {}, True
    if not _scan_lock.acquire(blocking=False):
        return False, "An inbox check is already running — try again in a minute.", {}, False
    try:
        import requests as rq
        with db() as conn:
            camps = [(c["id"], _utc_z(c["launched_at"])[:19]) for c in conn.execute(
                "SELECT id, launched_at, sender_email FROM campaigns "
                "WHERE launched_at IS NOT NULL ORDER BY launched_at")
                if _mailbox_of(c) == mailbox]
            state = conn.execute("SELECT scanned_to, behind FROM scan_state WHERE mailbox=?",
                                 (mailbox,)).fetchone()
        if not camps:
            return True, "Nothing has been sent from this mailbox yet.", {}, True
        if state and state["scanned_to"] and state["behind"]:
            # Mid-backlog: carry on exactly where we stopped. (Backing up here would
            # re-read the same stretch forever when it holds more mail than one run reads.)
            since = state["scanned_to"][:19] + "Z"
        elif state and state["scanned_to"]:
            # Up to date last time. Small overlap for mail that showed up late:
            # re-reading a message is harmless, missing one is not.
            since = (datetime.strptime(state["scanned_to"][:19], "%Y-%m-%dT%H:%M:%S")
                     - timedelta(minutes=10)).strftime("%Y-%m-%dT%H:%M:%SZ")
        else:
            since = camps[0][1] + "Z"
        try:
            token = get_graph_token()
        except Exception as e:
            return False, f"Auth error: {e}", {}, False
        headers = {"Authorization": f"Bearer {token}",
                   "Prefer": 'outlook.body-content-type="text"'}
        url = (f"https://graph.microsoft.com/v1.0/users/{mailbox}/messages"
               f"?$filter=receivedDateTime ge {since}"
               "&$select=from,subject,bodyPreview,body,receivedDateTime"
               "&$orderby=receivedDateTime asc&$top=50")
        totals = {cid: {"replied": 0, "unsubscribed": 0, "bounced": 0} for cid, _ in camps}
        checked, pages = 0, 0
        while url and pages < max_pages:
            try:
                resp = rq.get(url, headers=headers, timeout=60)
            except Exception as e:
                return False, f"Network error: {e}", totals, False
            if resp.status_code == 403:
                return False, ("The app can send mail but can't read the inbox yet. In the "
                               "Azure app registration, add the Microsoft Graph application "
                               "permission Mail.Read and grant admin consent (README step 4)."
                               ), totals, False
            if resp.status_code == 429:
                time.sleep(min(int(resp.headers.get("Retry-After", "30") or 30), 120))
                return False, "Microsoft 365 is busy — the check will continue shortly.", \
                    totals, False
            if resp.status_code != 200:
                return False, f"Graph error HTTP {resp.status_code}", totals, False
            data = resp.json()
            page = data.get("value", [])
            url = data.get("@odata.nextLink")
            pages += 1
            checked += len(page)
            # Sent Items copies of our own campaigns are in this list too — not replies.
            msgs = [m for m in page if ((m.get("from") or {}).get("emailAddress") or {})
                    .get("address", "").lower() != mailbox]
            with db() as conn:
                for cid, launched in camps:
                    mine = [m for m in msgs
                            if (m.get("receivedDateTime") or "9")[:19] >= launched]
                    if mine:
                        res = apply_inbox_messages(conn, cid, mine)
                        for k in res:
                            totals[cid][k] += res[k]
                if page and page[-1].get("receivedDateTime"):
                    conn.execute(
                        "INSERT INTO scan_state(mailbox,scanned_to,behind,updated_at) "
                        "VALUES(?,?,?,?) "
                        "ON CONFLICT(mailbox) DO UPDATE SET scanned_to=excluded.scanned_to, "
                        "behind=excluded.behind, updated_at=excluded.updated_at",
                        (mailbox, page[-1]["receivedDateTime"], 1 if url else 0,
                         datetime.now().isoformat(timespec="seconds")))
        caught_up = not url
        if caught_up:
            now = datetime.now().isoformat(timespec="seconds")
            with db() as conn:
                conn.executemany("UPDATE campaigns SET last_scan=? WHERE id=?",
                                 [(now, cid) for cid, _ in camps])
        return True, f"Checked {checked} messages", totals, caught_up
    finally:
        _scan_lock.release()

def scan_replies(campaign_id):
    """"Check inbox now" for one campaign. Returns (ok, info)."""
    if DRY_RUN:
        return False, ("Dry run — the portal isn't connected to the mailbox, so there "
                       "are no replies to scan.")
    if not graph_configured():
        return False, "Microsoft 365 is not connected yet."
    with db() as conn:
        camp = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
    if not camp or not camp["launched_at"]:
        return False, "This campaign hasn't been launched yet."
    # replies land with whoever sent it
    ok, info, totals, caught_up = scan_mailbox(_mailbox_of(camp), max_pages=20)
    if not ok:
        return False, info
    result = totals.get(campaign_id, {"replied": 0, "unsubscribed": 0, "bounced": 0})
    return True, (f"{info} — "
                  f"{result['replied']} new repl{'y' if result['replied']==1 else 'ies'}, "
                  f"{result['unsubscribed']} unsubscribe request(s), "
                  f"{result['bounced']} bounce(s)."
                  + ("" if caught_up else " Still reading older mail — the portal keeps "
                     "going in the background; check again in a few minutes."))

# ---------------------------------------------------------------------------
# Contact list parsing (CSV or XLSX)
# ---------------------------------------------------------------------------

EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s]{2,}$")

def _rows_from_upload(file_storage):
    filename = (file_storage.filename or "").lower()
    data = file_storage.read()
    if filename.endswith((".xlsx", ".xlsm", ".xltx")):
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(data), read_only=True, data_only=True)
        ws = wb.active
        for row in ws.iter_rows(values_only=True):
            yield ["" if c is None else str(c) for c in row]
    else:  # CSV / TSV / TXT
        text = data.decode("utf-8-sig", errors="replace")
        delimiter = "\t" if ("\t" in text.splitlines()[0] if text.splitlines() else False) else ","
        for row in csv.reader(io.StringIO(text), delimiter=delimiter):
            yield row

def parse_contacts(file_storage, suppressed):
    """Return (recipients, stats). Flexible header detection, dedupe, validate."""
    if (file_storage.filename or "").lower().endswith(".xls"):
        return [], {"error": "That's an old-format Excel file (.xls). Open it in Excel "
                             "and save it as .xlsx or CSV, then upload again."}
    rows = list(_rows_from_upload(file_storage))
    if not rows:
        return [], {"error": "The file is empty."}

    header = [str(h or "").strip().lower() for h in rows[0]]

    def find(*keys, exclude=()):
        for i, h in enumerate(header):
            if any(x in h for x in exclude):
                continue
            if any(k == h or k in h for k in keys):
                return i
        return None

    email_i   = find("email", "e-mail", "mail")
    name_i    = find("full name", "customer name", "contact name", "name",
                     "customer", "contact", exclude=("first", "last", "email", "mail"))
    first_i   = find("first name", "firstname", "first")
    last_i    = find("last name", "lastname", "last", "surname")
    company_i = find("company", "organization", "organisation", "business", "firm")

    data_rows = rows[1:]
    if email_i is None:
        # No header row? Try to detect an email column from the data itself.
        for i, cell in enumerate(rows[0]):
            if EMAIL_RE.match(str(cell).strip()):
                email_i, data_rows = i, rows
                name_i = 0 if i != 0 else (1 if len(rows[0]) > 1 else None)
                break
    if email_i is None:
        return [], {"error": "Could not find an Email column. "
                             "Use headers like: Name, Email (Company optional)."}

    seen, recipients = set(), []
    stats = {"total_rows": len(data_rows), "valid": 0, "invalid": 0,
             "duplicates": 0, "suppressed": 0}

    for row in data_rows:
        def cell(i):
            return str(row[i]).strip() if (i is not None and i < len(row)) else ""
        email = cell(email_i).lower()
        if not email:
            continue
        if not EMAIL_RE.match(email):
            stats["invalid"] += 1
            continue
        if email in seen:
            stats["duplicates"] += 1
            continue
        seen.add(email)
        if email in suppressed:
            stats["suppressed"] += 1
            continue
        name = cell(name_i)
        first = cell(first_i) or first_name_of(name)
        if not name and (first or cell(last_i)):
            name = (first + " " + cell(last_i)).strip()
        recipients.append({"email": email, "name": name.title() if name.isupper() or name.islower() else name,
                           "first_name": first.title() if first else "",
                           "company": cell(company_i)})
        stats["valid"] += 1
    return recipients, stats

# ---------------------------------------------------------------------------
# Send worker (background thread)
# ---------------------------------------------------------------------------

def sent_today(conn):
    today = date.today().isoformat()
    row = conn.execute("SELECT COUNT(*) c FROM recipients WHERE status='sent' "
                       "AND sent_at LIKE ?", (today + "%",)).fetchone()
    return row["c"]

def attachment_file_path(a):
    """Where an attachment row's file lives on THIS machine.

    New rows store a path relative to DATA_DIR ("attachments/<id>/<name>").
    Older rows (and any backup restored onto a different host) hold the
    absolute path of the machine they were uploaded on — e.g. Render's
    /opt/render/project/src/data/... — which is meaningless after a
    migration even though the file itself was restored fine. So: use the
    stored path if it exists, otherwise fall back to the canonical location
    data/attachments/<campaign_id>/<filename>."""
    p = a["stored_path"] or ""
    if p and not os.path.isabs(p):
        p = os.path.join(DATA_DIR, p)
    if p and os.path.exists(p):
        return p
    return os.path.join(UPLOAD_DIR, a["campaign_id"], a["filename"])

def load_attachment_payloads(conn, campaign_id):
    """Returns (payloads, missing_filenames). A missing file must be treated
    as an error by callers — never send the email without its attachment."""
    payloads, missing = [], []
    for a in conn.execute("SELECT * FROM attachments WHERE campaign_id=?", (campaign_id,)):
        try:
            with open(attachment_file_path(a), "rb") as f:
                content = f.read()
        except OSError:
            missing.append(a["filename"])
            continue
        ctype = mimetypes.guess_type(a["filename"])[0] or "application/octet-stream"
        payloads.append({
            "@odata.type": "#microsoft.graph.fileAttachment",
            "name": a["filename"],
            "contentType": ctype,
            "contentBytes": base64.b64encode(content).decode(),
        })
    return payloads, missing

_last_auto_scan = 0.0

def _promote_scheduled(conn):
    now = datetime.now().isoformat(timespec="seconds")
    due = conn.execute("SELECT 1 FROM campaigns WHERE status='scheduled' "
                       "AND scheduled_at <= ? LIMIT 1", (now,)).fetchone()
    if due:
        conn.execute("UPDATE campaigns SET status='sending', launched_at=? "
                     "WHERE status='scheduled' AND scheduled_at <= ?", (now, now))

def _auto_scan_replies():
    """Every REPLY_SCAN_MINUTES, read new mail in each mailbox that has sent a campaign.
    Called on every worker pass — also mid-send and while the daily cap is hit, so someone
    who asks to be removed today is off the list before the next batch goes out."""
    global _last_auto_scan
    if DRY_RUN or not graph_configured():
        return
    if time.time() - _last_auto_scan < REPLY_SCAN_MINUTES * 60:
        return
    _last_auto_scan = time.time()
    with db() as conn:
        mailboxes = sorted({_mailbox_of(c) for c in conn.execute(
            "SELECT sender_email FROM campaigns WHERE launched_at IS NOT NULL")} - {""})
    behind = False
    for mailbox in mailboxes:
        ok, info, totals, caught_up = scan_mailbox(mailbox)
        found = {k: sum(t[k] for t in totals.values())
                 for k in ("replied", "unsubscribed", "bounced")}
        if not ok or any(found.values()):
            print(f"[scan] {mailbox}: {info} {found}", flush=True)
        if ok and not caught_up:
            behind = True
    if behind:  # still working through the backlog — carry on in ~20 s, not 15 min
        _last_auto_scan = time.time() - REPLY_SCAN_MINUTES * 60 + 20

def worker_loop():
    interval = max(60.0 / max(RATE_PER_MINUTE, 1), 0.2)
    attach_cache = {}
    while True:
        try:
            with db() as conn:
                _promote_scheduled(conn)
                camp = conn.execute("SELECT * FROM campaigns WHERE status='sending' "
                                    "ORDER BY launched_at LIMIT 1").fetchone()
                cap_hit = camp and sent_today(conn) >= DAILY_SEND_CAP
                recip = None
                # Keyed on the files mode and last edit too: a paused campaign
                # can switch attachments/links or have its files changed.
                ckey = ((camp["id"], camp["files_as_links"], camp["updated_at"])
                        if camp else None)
                if camp and not cap_hit:
                    recip = conn.execute("SELECT * FROM recipients WHERE campaign_id=? "
                                         "AND status='pending' LIMIT 1",
                                         (camp["id"],)).fetchone()
                    if not recip:
                        conn.execute("UPDATE campaigns SET status='completed' WHERE id=?",
                                     (camp["id"],))
                        attach_cache.pop(ckey, None)
                    else:
                        # Suppression may have grown since the campaign was created.
                        sup = conn.execute("SELECT 1 FROM suppression WHERE email=?",
                                           (recip["email"],)).fetchone()
                        if sup:
                            conn.execute("UPDATE recipients SET status='skipped', "
                                         "error='On unsubscribe list' WHERE id=?",
                                         (recip["id"],))
                            recip = None
                        elif ckey not in attach_cache:
                            payloads, missing = load_attachment_payloads(conn, camp["id"])
                            if missing:
                                # Pause rather than quietly send without the flyer
                                # (e.g. after a restart wiped the upload folder).
                                conn.execute("UPDATE campaigns SET status='paused' "
                                             "WHERE id=?", (camp["id"],))
                                print(f"[worker] paused campaign {camp['id']}: "
                                      f"attachment file(s) missing: {missing}")
                                recip = None
                            else:
                                # Link mode still checks the files exist (a dead
                                # download link is as bad as a missing flyer).
                                attach_cache[ckey] = [] if camp["files_as_links"] else payloads
            _auto_scan_replies()
            if not camp:
                _daily_maintenance()
                time.sleep(2)
                continue
            if cap_hit:
                time.sleep(60)   # daily cap reached — resume after midnight
                continue
            if not recip:
                continue

            subject = personalize(camp["subject"], recip)
            body = build_email_html(camp, recip, with_tracking=True)
            body, inline = extract_inline_images(body)
            ok, err = send_via_graph(recip["email"], recip["name"], subject,
                                     body, inline + attach_cache.get(ckey, []),
                                     sender_email=camp["sender_email"],
                                     sender_name=camp["sender_name"])
            with db() as conn:
                if ok:
                    conn.execute("UPDATE recipients SET status='sent', sent_at=? WHERE id=?",
                                 (datetime.now().isoformat(timespec="seconds"), recip["id"]))
                elif err == "RETRY":
                    pass  # stay pending; Retry-After sleep already applied
                else:
                    conn.execute("UPDATE recipients SET status='failed', error=? WHERE id=?",
                                 (err[:300], recip["id"]))
                    print(f"[worker] send to {recip['email']} failed: {err[:200]}", flush=True)
            time.sleep(interval)
        except Exception as e:
            print("[worker] error:", e)
            time.sleep(5)

# ---------------------------------------------------------------------------
# Auth
# ---------------------------------------------------------------------------

@app.context_processor
def inject_globals():
    return {"g_dry_run": DRY_RUN, "g_sender": current_user()["email"],
            "g_user_name": current_user()["name"], "g_multi_user": MULTI_USER,
            "g_configured": graph_configured(),
            "g_test_real": TEST_SEND_REAL and graph_configured(),
            "g_secret_days_left": secret_days_left(),
            "g_integrity_error": _integrity_error,
            "g_backup_error": _backup_error}

@app.before_request
def require_login():
    open_paths = {"/login", "/healthz"}
    open_prefixes = ("/static/", "/t/", "/c/", "/f/")
    if request.path in open_paths or any(request.path.startswith(p) for p in open_prefixes):
        return
    if not session.get("auth"):
        return redirect(url_for("login", next=request.path))

# 1x1 transparent GIF for open tracking
_PIXEL = base64.b64decode("R0lGODlhAQABAIAAAAAAAP///yH5BAEAAAAALAAAAAABAAEAAAIBRAA7")

@app.route("/t/<token>.gif")
def track_open(token):
    with db() as conn:
        conn.execute("UPDATE recipients SET opened_at=COALESCE(opened_at, ?) "
                     "WHERE token=?", (datetime.now().isoformat(timespec="seconds"),
                                       re.sub(r"[^a-f0-9]", "", token)))
    resp = app.response_class(_PIXEL, mimetype="image/gif")
    resp.headers["Cache-Control"] = "no-store, private"
    return resp

@app.route("/c/<token>")
def track_click(token):
    target = request.args.get("u", "")
    if not target.startswith(("http://", "https://")):
        abort(400)
    now = datetime.now().isoformat(timespec="seconds")
    with db() as conn:
        cur = conn.execute("UPDATE recipients SET clicked_at=COALESCE(clicked_at, ?), "
                           "opened_at=COALESCE(opened_at, ?) WHERE token=?",
                           (now, now, re.sub(r"[^a-f0-9]", "", token)))
        if cur.rowcount == 0:
            abort(404)  # unknown token — refuse to act as an open redirector
    return redirect(target)

@app.route("/f/<token>/<path:_name>")
def public_file(token, _name):
    """Download link for a campaign file sent in "as link" mode. Public on
    purpose (recipients aren't logged in); the 32-hex token is the key, the
    filename in the URL is cosmetic. Opens PDFs/images in the browser."""
    if not re.fullmatch(r"[0-9a-f]{32}", token):
        abort(404)
    with db() as conn:
        a = conn.execute("SELECT * FROM attachments WHERE public_token=?", (token,)).fetchone()
    path = attachment_file_path(a) if a else ""
    if not path or not os.path.exists(path):
        abort(404)
    return send_file(path, download_name=a["filename"], as_attachment=False, max_age=3600)

@app.route("/backup.zip")
def backup_download():
    """Fresh backup of everything (database + attachments) as one zip.
    Download one now and then whenever a big list has been uploaded —
    it's the off-site copy if the hosting disk is ever lost."""
    try:
        path = make_backup()
    except Exception as e:
        flash(f"Backup failed: {e}", "error")
        return redirect(url_for("dashboard"))
    return send_file(path, as_attachment=True,
                     download_name=f"avant-portal-backup-{date.today().isoformat()}.zip")

@app.route("/healthz")
def healthz():
    # Touch the tables the first page-loads need, so a damaged database makes
    # the service report unhealthy (Render alerts/restarts) instead of "live
    # but every real page crashes" — which is what a corrupt portal.db did.
    try:
        with db() as conn:
            conn.execute("SELECT count(*) FROM campaigns").fetchone()
            conn.execute("SELECT count(*) FROM contact_groups").fetchone()
    except Exception as e:
        return f"unhealthy: {e}", 500
    return "ok"

def current_user():
    """The logged-in user (name + sender mailbox). Falls back to the first
    configured user so single-password setups behave exactly as before."""
    u = session.get("user") or {}
    return {"name": u.get("name") or USERS[0]["name"],
            "email": u.get("email") or USERS[0]["email"]}

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        supplied = request.form.get("password") or ""
        who = request.form.get("who", "")
        candidates = [u for u in USERS if u["name"] == who] if MULTI_USER else USERS
        matched = None
        for u in candidates:
            if secrets.compare_digest(supplied, u["password"]):
                matched = u
        if matched:
            session["auth"] = True
            session["user"] = {"name": matched["name"], "email": matched["email"]}
            # Only redirect within the portal — never to another site.
            nxt = request.args.get("next") or ""
            if not nxt.startswith("/") or nxt.startswith("//"):
                nxt = url_for("dashboard")
            return redirect(nxt)
        time.sleep(1.5)  # slow down password guessing
        flash("That password is not correct.", "error")
    return render_template("login.html", users=USERS if MULTI_USER else [])

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

# ---------------------------------------------------------------------------
# Views
# ---------------------------------------------------------------------------

def campaign_counts(conn, campaign_id):
    counts = {"pending": 0, "sent": 0, "failed": 0, "skipped": 0, "total": 0}
    for row in conn.execute("SELECT status, COUNT(*) c FROM recipients "
                            "WHERE campaign_id=? GROUP BY status", (campaign_id,)):
        counts[row["status"]] = row["c"]
        counts["total"] += row["c"]
    eng = conn.execute(
        "SELECT SUM(opened_at IS NOT NULL) o, SUM(clicked_at IS NOT NULL) c, "
        "SUM(replied_at IS NOT NULL) r, SUM(bounced=1) b "
        "FROM recipients WHERE campaign_id=?", (campaign_id,)).fetchone()
    counts.update({"opened": eng["o"] or 0, "clicked": eng["c"] or 0,
                   "replied": eng["r"] or 0, "bounced": eng["b"] or 0})
    return counts

@app.route("/")
def dashboard():
    with db() as conn:
        show_archived = request.args.get("archived") == "1"
        campaigns = []
        for c in conn.execute("SELECT * FROM campaigns WHERE (archived_at IS NOT NULL)=? "
                              "ORDER BY created_at DESC", (int(show_archived),)):
            item = dict(c)
            item["counts"] = campaign_counts(conn, c["id"])
            campaigns.append(item)
        archived_count = conn.execute("SELECT COUNT(*) c FROM campaigns "
                                      "WHERE archived_at IS NOT NULL").fetchone()["c"]
        today_count = sent_today(conn)
        sup_count = conn.execute("SELECT COUNT(*) c FROM suppression").fetchone()["c"]
    return render_template("dashboard.html", campaigns=campaigns,
                           show_archived=show_archived, archived_count=archived_count,
                           today_count=today_count, sup_count=sup_count,
                           daily_cap=DAILY_SEND_CAP, rate=RATE_PER_MINUTE,
                           configured=graph_configured(), dry_run=DRY_RUN,
                           sender=SENDER_EMAIL)

def _list_groups(conn):
    return [dict(g) for g in conn.execute(
        "SELECT g.*, (SELECT COUNT(*) FROM contacts WHERE group_id=g.id) AS n "
        "FROM contact_groups g ORDER BY g.name")]

def _list_templates(conn):
    return [dict(t) for t in conn.execute(
        "SELECT id,name,subject,body,is_html FROM templates ORDER BY name")]

def _too_big_message(total_bytes, as_links):
    """Error text if these files are over the per-email limit, else ""."""
    limit = MAX_LINK_BYTES if as_links else MAX_ATTACH_BYTES
    if total_bytes <= limit:
        return ""
    mb = total_bytes / 1024 / 1024
    if not as_links and PUBLIC_URL and total_bytes <= MAX_LINK_BYTES:
        return (f"Your files total {mb:.1f} MB — too big to attach (limit "
                f"{MAX_ATTACH_BYTES/1024/1024:.0f} MB). Choose \"Send as download links\" "
                "and they can go up to "
                f"{MAX_LINK_BYTES/1024/1024:.0f} MB.")
    return f"Your files total {mb:.1f} MB — the limit is {limit/1024/1024:.0f} MB per email."

def _write_attachments(campaign_id, blobs):
    """Save uploaded (FileStorage, bytes) pairs; returns attachment rows.
    Never overwrites an existing file — a flyer already linked from sent
    emails must keep serving what those recipients were sent."""
    rows = []
    camp_dir = os.path.join(UPLOAD_DIR, campaign_id)
    os.makedirs(camp_dir, exist_ok=True)
    for f, blob in blobs:
        safe = re.sub(r"[^A-Za-z0-9. _()-]", "_", os.path.basename(f.filename))
        stem, ext = os.path.splitext(safe)
        n = 2
        while os.path.exists(os.path.join(camp_dir, safe)):
            safe = f"{stem} ({n}){ext}"
            n += 1
        path = os.path.join(camp_dir, safe)
        with open(path, "wb") as out:
            out.write(blob)
        # Store relative to DATA_DIR so a backup restored on another host
        # still resolves (see attachment_file_path).
        rows.append((campaign_id, safe, os.path.relpath(path, DATA_DIR), len(blob),
                     secrets.token_hex(16)))
    return rows

def _maybe_save_template(conn, fallback_name, subject, body, is_html):
    if not request.form.get("save_template"):
        return ""
    tpl_name = request.form.get("template_name", "").strip() or fallback_name
    conn.execute("INSERT INTO templates(name,subject,body,is_html,created_at) "
                 "VALUES(?,?,?,?,?) ON CONFLICT(name) DO UPDATE SET "
                 "subject=excluded.subject, body=excluded.body, "
                 "is_html=excluded.is_html",
                 (tpl_name, subject, body, is_html,
                  datetime.now().isoformat(timespec="seconds")))
    return f' Saved as template "{tpl_name}" for next time.'

@app.route("/campaigns/new", methods=["GET", "POST"])
def new_campaign():
    with db() as conn:
        groups = _list_groups(conn)
        tpls = _list_templates(conn)
    if request.method == "GET":
        return render_template("new_campaign.html", default_footer=DEFAULT_FOOTER,
                               groups=groups, templates=tpls,
                               links_available=bool(PUBLIC_URL),
                               max_attach=MAX_ATTACH_BYTES, max_link=MAX_LINK_BYTES)

    def back():
        return render_template("new_campaign.html", default_footer=DEFAULT_FOOTER,
                               groups=groups, templates=tpls,
                               links_available=bool(PUBLIC_URL),
                               max_attach=MAX_ATTACH_BYTES, max_link=MAX_LINK_BYTES)

    name    = request.form.get("name", "").strip() or "Untitled campaign"
    subject = request.form.get("subject", "").strip()
    body    = request.form.get("body", "")
    is_html = 1 if request.form.get("is_html") else 0
    footer  = request.form.get("footer", "").strip() if request.form.get("include_footer") else ""
    as_links = 1 if request.form.get("files_mode") == "links" else 0

    if as_links and not PUBLIC_URL:
        flash("Download links need the portal's public address (PUBLIC_URL) to be set — "
              "choose \"Attach to the email\" instead.", "error")
        return back()
    if not subject or not body.strip():
        flash("A subject line and an email body are both required.", "error")
        return back()

    with db() as conn:
        suppressed = {r["email"] for r in conn.execute("SELECT email FROM suppression")}

    audience = ""
    if request.form.get("audience_source") == "group":
        gid = request.form.get("group_id", "")
        with db() as conn:
            grp = conn.execute("SELECT * FROM contact_groups WHERE id=?", (gid,)).fetchone()
            rows = conn.execute("SELECT email,name,first_name,company FROM contacts "
                                "WHERE group_id=? ORDER BY id", (gid,)).fetchall() if grp else []
        if not grp:
            flash("Choose one of your saved contact groups.", "error")
            return back()
        recipients, sup = [], 0
        for r in rows:
            if r["email"] in suppressed:
                sup += 1
                continue
            recipients.append(dict(r))
        stats = {"total_rows": len(rows), "valid": len(recipients), "invalid": 0,
                 "duplicates": 0, "suppressed": sup}
        audience = f"Group: {grp['name']}"
    else:
        contacts_file = request.files.get("contacts")
        if not contacts_file or not contacts_file.filename:
            flash("Choose a contact list file (CSV or Excel), or pick a saved group.", "error")
            return back()
        recipients, stats = parse_contacts(contacts_file, suppressed)
        if "error" in stats:
            flash(stats["error"], "error")
            return back()
        audience = f"File: {contacts_file.filename}"
    if not recipients:
        flash("No valid email addresses were found.", "error")
        return back()

    campaign_id = uuid.uuid4().hex[:12]

    # Store attachments, enforcing the Graph size ceiling (check before writing
    # anything to disk so a rejected upload leaves no orphan files behind).
    files = [f for f in request.files.getlist("attachments") if f and f.filename]
    blobs = [(f, f.read()) for f in files]
    too_big = _too_big_message(sum(len(b) for _, b in blobs), as_links)
    if too_big:
        flash(too_big, "error")
        return back()
    attach_rows = _write_attachments(campaign_id, blobs)

    user = current_user()
    with db() as conn:
        conn.execute("INSERT INTO campaigns(id,name,subject,body,is_html,footer,status,"
                     "created_at,parse_stats,audience,sender_email,sender_name,files_as_links) "
                     "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                     (campaign_id, name, subject, body, is_html, footer, "draft",
                      datetime.now().isoformat(timespec="seconds"), json.dumps(stats),
                      audience, user["email"], user["name"], as_links))
        conn.executemany("INSERT INTO recipients(campaign_id,email,name,first_name,"
                         "company,token) VALUES(?,?,?,?,?,?)",
                         [(campaign_id, r["email"], r["name"], r["first_name"],
                           r["company"], uuid.uuid4().hex)
                          for r in recipients])
        conn.executemany("INSERT INTO attachments(campaign_id,filename,stored_path,size,"
                         "public_token) VALUES(?,?,?,?,?)", attach_rows)
        tpl_note = _maybe_save_template(conn, name, subject, body, is_html)

    flash(f"Campaign created — {stats['valid']} contacts loaded. Review it, send yourself "
          "a test, then launch." + tpl_note, "ok")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>")
def campaign_detail(campaign_id):
    with db() as conn:
        camp = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        if not camp:
            abort(404)
        counts = campaign_counts(conn, campaign_id)
        stats = json.loads(camp["parse_stats"] or "{}")
        attachments = [dict(a) for a in conn.execute(
            "SELECT * FROM attachments WHERE campaign_id=?", (campaign_id,))]
        sample = conn.execute("SELECT * FROM recipients WHERE campaign_id=? LIMIT 1",
                              (campaign_id,)).fetchone()
        recips = [dict(r) for r in conn.execute(
            "SELECT * FROM recipients WHERE campaign_id=? ORDER BY id LIMIT 200",
            (campaign_id,))]
    preview_html = build_email_html(camp, sample) if sample else ""
    preview_subject = personalize(camp["subject"], sample) if sample else camp["subject"]
    return render_template("campaign_detail.html", c=camp, counts=counts, stats=stats,
                           attachments=attachments, recipients=recips,
                           preview_html=preview_html, preview_subject=preview_subject,
                           configured=graph_configured(), dry_run=DRY_RUN,
                           sender=SENDER_EMAIL, rate=RATE_PER_MINUTE,
                           tracking=tracking_active(),
                           links_available=bool(PUBLIC_URL),
                           max_attach=MAX_ATTACH_BYTES)

def _set_status(campaign_id, from_statuses, to_status, extra_sql=""):
    with db() as conn:
        camp = conn.execute("SELECT status FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        if not camp or camp["status"] not in from_statuses:
            return False
        conn.execute(f"UPDATE campaigns SET status=? {extra_sql} WHERE id=?",
                     (to_status, campaign_id))
    return True

# Content can change until the campaign is sending; a paused one can be
# edited too (only the contacts not yet emailed get the new version).
EDITABLE_STATUSES = ("draft", "scheduled", "paused")

@app.route("/campaigns/<campaign_id>/edit", methods=["GET", "POST"])
def edit_campaign(campaign_id):
    with db() as conn:
        camp = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        if not camp:
            abort(404)
        counts = campaign_counts(conn, campaign_id)
        attachments = [dict(a) for a in conn.execute(
            "SELECT * FROM attachments WHERE campaign_id=? ORDER BY id", (campaign_id,))]
        tpls = _list_templates(conn)
    if camp["status"] not in EDITABLE_STATUSES:
        flash("Pause the campaign before editing it." if camp["status"] == "sending" else
              "This campaign has finished, so it can't be edited — its emails are already "
              "out.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))

    # Follow-ups are stored as plain text; the editor works in HTML, so
    # convert once here and save back as HTML.
    body_html = camp["body"] if camp["is_html"] else plain_to_html(camp["body"])
    prefill = {"name": camp["name"], "subject": camp["subject"], "body": body_html,
               "include_footer": "1" if camp["footer"] else "",
               "footer": camp["footer"] or DEFAULT_FOOTER,
               "files_mode": "links" if camp["files_as_links"] else "attach"}
    # Files already linked from sent emails must stay put (see public_file).
    can_remove_files = counts["sent"] == 0

    def page():
        return render_template("new_campaign.html", default_footer=DEFAULT_FOOTER,
                               groups=[], templates=tpls, editing=camp, counts=counts,
                               attachments=attachments, prefill=prefill,
                               can_remove_files=can_remove_files,
                               links_available=bool(PUBLIC_URL),
                               max_attach=MAX_ATTACH_BYTES, max_link=MAX_LINK_BYTES)
    if request.method == "GET":
        return page()

    name    = request.form.get("name", "").strip() or camp["name"]
    subject = request.form.get("subject", "").strip()
    body    = request.form.get("body", "")
    is_html = 1 if request.form.get("is_html") else 0
    footer  = request.form.get("footer", "").strip() if request.form.get("include_footer") else ""
    as_links = 1 if request.form.get("files_mode") == "links" else 0

    if as_links and not PUBLIC_URL:
        flash("Download links need the portal's public address (PUBLIC_URL) to be set — "
              "choose \"Attach to the email\" instead.", "error")
        return page()
    if not subject or not body.strip():
        flash("A subject line and an email body are both required.", "error")
        return page()

    remove_ids = set()
    if can_remove_files:
        own = {a["id"] for a in attachments}
        remove_ids = {int(x) for x in request.form.getlist("remove_attachment")
                      if x.isdigit() and int(x) in own}
    kept_bytes = sum(a["size"] or 0 for a in attachments if a["id"] not in remove_ids)
    files = [f for f in request.files.getlist("attachments") if f and f.filename]
    blobs = [(f, f.read()) for f in files]
    too_big = _too_big_message(kept_bytes + sum(len(b) for _, b in blobs), as_links)
    if too_big:
        flash(too_big, "error")
        return page()

    new_rows = _write_attachments(campaign_id, blobs)
    removed = [a for a in attachments if a["id"] in remove_ids]
    tpl_note = ""
    with db() as conn:
        # Status guard: if it was launched meanwhile, don't touch it.
        n = conn.execute("UPDATE campaigns SET name=?, subject=?, body=?, is_html=?, "
                         "footer=?, files_as_links=?, updated_at=? "
                         "WHERE id=? AND status IN ('draft','scheduled','paused')",
                         (name, subject, body, is_html, footer, as_links,
                          datetime.now().isoformat(timespec="microseconds"),
                          campaign_id)).rowcount
        if n:
            conn.executemany("DELETE FROM attachments WHERE id=?",
                             [(a["id"],) for a in removed])
            conn.executemany("INSERT INTO attachments(campaign_id,filename,stored_path,"
                             "size,public_token) VALUES(?,?,?,?,?)", new_rows)
            tpl_note = _maybe_save_template(conn, name, subject, body, is_html)
    if not n:
        for row in new_rows:
            _remove_file(os.path.join(DATA_DIR, row[2]))
        flash("This campaign started sending before your changes were saved — pause it, "
              "then edit again.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    for a in removed:
        _remove_file(attachment_file_path(a))

    msg = "Changes saved."
    if counts["sent"]:
        msg += (f" The {counts['sent']} contact{'s' if counts['sent'] != 1 else ''} already "
                "emailed got the earlier version; everyone else gets this one.")
    flash(msg + " Send yourself a test to check it." + tpl_note, "ok")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

def _remove_file(path):
    try:
        os.remove(path)
    except OSError:
        pass

@app.route("/campaigns/<campaign_id>/delete", methods=["POST"])
def delete_campaign(campaign_id):
    """Clean up the dashboard. A campaign that never emailed anyone is
    deleted outright. One that did is only archived (hidden): its recipients
    still hold click/download links and may still reply "unsubscribe", so
    its tracking rows, files and reply scanning have to keep working."""
    with db() as conn:
        camp = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        if not camp:
            abort(404)
        counts = campaign_counts(conn, campaign_id)
        if camp["status"] == "sending":
            flash("Pause or cancel this campaign before removing it.", "error")
            return redirect(url_for("campaign_detail", campaign_id=campaign_id))
        if counts["sent"] == 0:
            # Guarded delete: never remove a campaign the worker just started.
            deleted = conn.execute("DELETE FROM campaigns WHERE id=? AND status!='sending'",
                                   (campaign_id,)).rowcount
            if not deleted:
                flash("This campaign started sending — pause or cancel it first.", "error")
                return redirect(url_for("campaign_detail", campaign_id=campaign_id))
            conn.execute("DELETE FROM recipients WHERE campaign_id=?", (campaign_id,))
            conn.execute("DELETE FROM attachments WHERE campaign_id=?", (campaign_id,))
        elif camp["status"] == "scheduled":
            flash("This campaign is scheduled to send to more contacts — cancel it first, "
                  "then archive it.", "error")
            return redirect(url_for("campaign_detail", campaign_id=campaign_id))
        else:
            conn.execute("UPDATE campaigns SET archived_at=? WHERE id=?",
                         (datetime.now().isoformat(timespec="seconds"), campaign_id))
    if counts["sent"] == 0:
        shutil.rmtree(os.path.join(UPLOAD_DIR, campaign_id), ignore_errors=True)
        flash(f"Deleted \"{camp['name']}\".", "ok")
    else:
        flash(f"Archived \"{camp['name']}\" — it's off the dashboard. Its emails already "
              "went out, so it's kept (replies and unsubscribes are still tracked) under "
              "\"Show archived\".", "ok")
    return redirect(url_for("dashboard"))

@app.route("/campaigns/<campaign_id>/restore", methods=["POST"])
def restore_campaign(campaign_id):
    with db() as conn:
        conn.execute("UPDATE campaigns SET archived_at=NULL WHERE id=?", (campaign_id,))
    flash("Back on the dashboard.", "ok")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/launch", methods=["POST"])
def launch(campaign_id):
    if not graph_configured() and not DRY_RUN:
        flash("Microsoft 365 is not connected yet — fill in TENANT_ID, CLIENT_ID, "
              "CLIENT_SECRET and SENDER_EMAIL in .env (see README), or set DRY_RUN=true "
              "to practice.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    with db() as conn:
        conn.execute("UPDATE campaigns SET status='sending', launched_at=? "
                     "WHERE id=? AND status IN ('draft','paused','scheduled')",
                     (datetime.now().isoformat(timespec="seconds"), campaign_id))
    flash("Sending started. You can leave this page — progress continues in the background.", "ok")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/pause", methods=["POST"])
def pause(campaign_id):
    if _set_status(campaign_id, ("sending",), "paused"):
        flash("Paused. Nothing more will send until you resume.", "ok")
    else:
        flash("This campaign isn't sending, so there's nothing to pause.", "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/retry_failed", methods=["POST"])
def retry_failed(campaign_id):
    """Put failed recipients back to pending and resume — e.g. after IT fixes
    a permission. Send-time suppression still applies to each one."""
    with db() as conn:
        camp = conn.execute("SELECT status FROM campaigns WHERE id=?",
                            (campaign_id,)).fetchone()
        if not camp:
            abort(404)
        if camp["status"] not in ("completed", "paused"):
            flash("Retry is only available once a campaign has finished or is paused.", "error")
            return redirect(url_for("campaign_detail", campaign_id=campaign_id))
        n = conn.execute("UPDATE recipients SET status='pending', error=NULL "
                         "WHERE campaign_id=? AND status='failed'", (campaign_id,)).rowcount
        if n:
            conn.execute("UPDATE campaigns SET status='sending' WHERE id=?", (campaign_id,))
    if n:
        flash(f"Retrying {n} contact{'s' if n != 1 else ''} that failed. Progress continues "
              "in the background.", "ok")
    else:
        flash("No failed contacts to retry.", "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/files_mode", methods=["POST"])
def files_mode(campaign_id):
    """Switch between attaching the files and sending download links —
    e.g. to get a big flyer out when Mail.ReadWrite isn't granted."""
    as_links = 1 if request.form.get("mode") == "links" else 0
    if as_links and not PUBLIC_URL:
        flash("Download links need the portal's public address (PUBLIC_URL) to be set.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    with db() as conn:
        total = conn.execute("SELECT COALESCE(SUM(size),0) FROM attachments WHERE "
                             "campaign_id=?", (campaign_id,)).fetchone()[0]
        if not as_links and total > MAX_ATTACH_BYTES:
            flash(f"These files total {total/1024/1024:.1f} MB — too big to attach (limit "
                  f"{MAX_ATTACH_BYTES/1024/1024:.0f} MB), so they have to go as links.", "error")
            return redirect(url_for("campaign_detail", campaign_id=campaign_id))
        n = conn.execute("UPDATE campaigns SET files_as_links=? WHERE id=? AND status "
                         "IN ('draft','paused','completed','scheduled')",
                         (as_links, campaign_id)).rowcount
    if n:
        flash("Files will now go out as download links in the email." if as_links else
              "Files will now be attached to the email.", "ok")
    else:
        flash("Pause the campaign before changing how files are sent.", "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/cancel", methods=["POST"])
def cancel(campaign_id):
    if _set_status(campaign_id, ("draft", "sending", "paused", "scheduled"), "cancelled"):
        flash("Campaign cancelled.", "ok")
    else:
        flash("This campaign is already finished or cancelled.", "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/test", methods=["POST"])
def send_test(campaign_id):
    test_email = (request.form.get("test_email") or "").strip()
    if not EMAIL_RE.match(test_email):
        flash("Enter a valid email address for the test.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    with db() as conn:
        camp = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        sample = conn.execute("SELECT * FROM recipients WHERE campaign_id=? LIMIT 1",
                              (campaign_id,)).fetchone()
        payloads, missing = load_attachment_payloads(conn, campaign_id)
    if not camp or not sample:
        abort(404)
    if missing:
        flash("Attachment file(s) missing on the server: " + ", ".join(missing)
              + ". Re-create the campaign and upload them again.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    subject = "[TEST] " + personalize(camp["subject"], sample)
    if camp["files_as_links"]:
        payloads = []
    body, inline = extract_inline_images(build_email_html(camp, sample))
    force_real = TEST_SEND_REAL and graph_configured()
    ok, err = send_via_graph(test_email, "Test recipient", subject,
                             body, inline + payloads, force_real=force_real,
                             sender_email=camp["sender_email"],
                             sender_name=camp["sender_name"])
    if ok:
        if DRY_RUN and not force_real:
            flash(f"Test sent to {test_email} (dry run — nothing actually sent).", "ok")
        else:
            flash(f"Test sent to {test_email} — check the inbox to see exactly how it "
                  "looks, including the attachments.", "ok")
    else:
        flash(f"Test failed: {err}", "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/status.json")
def status_json(campaign_id):
    with db() as conn:
        camp = conn.execute("SELECT status FROM campaigns WHERE id=?",
                            (campaign_id,)).fetchone()
        if not camp:
            abort(404)
        counts = campaign_counts(conn, campaign_id)
        today = sent_today(conn)
    remaining = counts["pending"]
    eta_min = round(remaining / max(RATE_PER_MINUTE, 1)) if remaining else 0
    return jsonify({"status": camp["status"], "counts": counts,
                    "sent_today": today, "daily_cap": DAILY_SEND_CAP,
                    "cap_reached": today >= DAILY_SEND_CAP, "eta_minutes": eta_min,
                    "tracking": tracking_active()})

@app.route("/campaigns/<campaign_id>/results.csv")
def results_csv(campaign_id):
    with db() as conn:
        rows = conn.execute("SELECT * FROM recipients "
                            "WHERE campaign_id=? ORDER BY id", (campaign_id,)).fetchall()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["Email", "Name", "Company", "Status", "Error", "Sent at",
                "Opened at", "Clicked at", "Replied at", "Bounced"])
    for r in rows:
        w.writerow([r["email"], r["name"], r["company"], r["status"], r["error"],
                    r["sent_at"] or "", r["opened_at"] or "", r["clicked_at"] or "",
                    r["replied_at"] or "", "yes" if r["bounced"] else ""])
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")),
                     as_attachment=True, download_name="campaign_results.csv",
                     mimetype="text/csv")

# ------------------------------- Contacts ---------------------------------

@app.route("/contacts", methods=["GET", "POST"])
def contacts_page():
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename:
            flash("Choose a CSV or Excel file to upload.", "error")
            return redirect(url_for("contacts_page"))
        with db() as conn:
            rows, stats = parse_contacts(f, suppressed=set())  # stored; campaigns filter later
            if "error" in stats:
                flash(stats["error"], "error")
                return redirect(url_for("contacts_page"))
            gid = request.form.get("group_id", "")
            new_name = request.form.get("new_group", "").strip()
            if new_name:
                existing = conn.execute("SELECT id FROM contact_groups WHERE name=? "
                                        "COLLATE NOCASE", (new_name,)).fetchone()
                if existing:  # same name = same group; merge rather than duplicate
                    gid = existing["id"]
                else:
                    cur = conn.execute("INSERT INTO contact_groups(name,created_at) VALUES(?,?)",
                                       (new_name, datetime.now().isoformat(timespec="seconds")))
                    gid = cur.lastrowid
            elif not conn.execute("SELECT 1 FROM contact_groups WHERE id=?", (gid,)).fetchone():
                flash("Pick an existing group or give the new one a name.", "error")
                return redirect(url_for("contacts_page"))
            added = 0
            now = datetime.now().isoformat(timespec="seconds")
            for r in rows:
                cur = conn.execute(
                    "INSERT OR IGNORE INTO contacts(group_id,email,name,first_name,"
                    "company,added_at) VALUES(?,?,?,?,?,?)",
                    (gid, r["email"], r["name"], r["first_name"], r["company"], now))
                added += cur.rowcount
            merged = stats["valid"] - added
        flash(f"{added} new contact(s) added"
              + (f", {merged} already in the group (merged)" if merged else "")
              + (f", {stats['duplicates']} duplicate row(s) in the file" if stats['duplicates'] else "")
              + (f", {stats['invalid']} invalid address(es) skipped" if stats['invalid'] else "")
              + ".", "ok")
        return redirect(url_for("contacts_page"))
    with db() as conn:
        groups = _list_groups(conn)
    return render_template("contacts.html", groups=groups)

@app.route("/contacts/<int:gid>/delete", methods=["POST"])
def contacts_delete(gid):
    with db() as conn:
        conn.execute("DELETE FROM contacts WHERE group_id=?", (gid,))
        conn.execute("DELETE FROM contact_groups WHERE id=?", (gid,))
    flash("Group deleted. Past campaigns are unaffected.", "ok")
    return redirect(url_for("contacts_page"))

@app.route("/contacts/<int:gid>.csv")
def contacts_csv(gid):
    with db() as conn:
        rows = conn.execute("SELECT name,email,company FROM contacts WHERE group_id=? "
                            "ORDER BY name", (gid,)).fetchall()
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["Name", "Email", "Company"])
    for r in rows:
        w.writerow([r["name"], r["email"], r["company"]])
    return send_file(io.BytesIO(buf.getvalue().encode("utf-8-sig")),
                     as_attachment=True, download_name="contacts.csv", mimetype="text/csv")

# ------------------------------- Templates ---------------------------------

@app.route("/templates")
def templates_page():
    with db() as conn:
        tpls = [dict(t) for t in conn.execute(
            "SELECT * FROM templates ORDER BY name")]
    return render_template("templates.html", templates=tpls)

@app.route("/templates/<int:tid>/delete", methods=["POST"])
def template_delete(tid):
    with db() as conn:
        conn.execute("DELETE FROM templates WHERE id=?", (tid,))
    flash("Template deleted. Campaigns already created from it are unaffected.", "ok")
    return redirect(url_for("templates_page"))

# ------------------------- Follow-ups / schedule / scan --------------------

@app.route("/campaigns/<campaign_id>/followup", methods=["POST"])
def create_followup(campaign_id):
    with db() as conn:
        parent = conn.execute("SELECT * FROM campaigns WHERE id=?", (campaign_id,)).fetchone()
        if not parent:
            abort(404)
        conds, labels = ["status='sent'", "bounced=0", "replied_at IS NULL"], ["didn't reply"]
        if request.form.get("only_unopened"):
            conds.append("opened_at IS NULL")
            labels.append("didn't open")
        if request.form.get("only_unclicked"):
            conds.append("clicked_at IS NULL")
            labels.append("didn't click")
        suppressed = {r["email"] for r in conn.execute("SELECT email FROM suppression")}
        rows = [r for r in conn.execute(
            f"SELECT email,name,first_name,company FROM recipients "
            f"WHERE campaign_id=? AND {' AND '.join(conds)}", (campaign_id,))
            if r["email"] not in suppressed]
    if not rows:
        flash("No one matches that follow-up filter (everyone replied, bounced, or "
              "unsubscribed).", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))

    subject = request.form.get("subject", "").strip() or ("Following up: " + parent["subject"])
    body = request.form.get("body", "")
    if not body.strip():
        flash("Write the follow-up email body first.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    footer = parent["footer"]
    new_id = uuid.uuid4().hex[:12]
    stats = {"total_rows": len(rows), "valid": len(rows), "invalid": 0,
             "duplicates": 0, "suppressed": 0}
    with db() as conn:
        conn.execute("INSERT INTO campaigns(id,name,subject,body,is_html,footer,status,"
                     "created_at,parse_stats,audience,parent_id,sender_email,sender_name) "
                     "VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                     (new_id, "Follow-up: " + parent["name"], subject, body, 0, footer,
                      "draft", datetime.now().isoformat(timespec="seconds"),
                      json.dumps(stats), "Follow-up (" + ", ".join(labels) + ")",
                      campaign_id,
                      # replies must keep landing in the same person's inbox
                      parent["sender_email"], parent["sender_name"]))
        conn.executemany("INSERT INTO recipients(campaign_id,email,name,first_name,"
                         "company,token) VALUES(?,?,?,?,?,?)",
                         [(new_id, r["email"], r["name"], r["first_name"], r["company"],
                           uuid.uuid4().hex) for r in rows])
    flash(f"Follow-up drafted for {len(rows)} contact(s) who {' and '.join(labels)}. "
          "Review, test, then launch.", "ok")
    return redirect(url_for("campaign_detail", campaign_id=new_id))

@app.route("/campaigns/<campaign_id>/schedule", methods=["POST"])
def schedule(campaign_id):
    when = request.form.get("scheduled_at", "").strip()
    try:
        dt = datetime.fromisoformat(when)
    except ValueError:
        flash("Pick a valid date and time.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    if dt <= datetime.now():
        flash("That time is in the past — pick a future time, or just launch now.", "error")
        return redirect(url_for("campaign_detail", campaign_id=campaign_id))
    with db() as conn:
        conn.execute("UPDATE campaigns SET status='scheduled', scheduled_at=? "
                     "WHERE id=? AND status IN ('draft','paused','scheduled')",
                     (dt.isoformat(timespec="seconds"), campaign_id))
    flash(f"Scheduled for {dt.strftime('%b %d, %Y at %I:%M %p')}. The portal must be "
          "running at that time.", "ok")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

@app.route("/campaigns/<campaign_id>/scan", methods=["POST"])
def scan_now(campaign_id):
    ok, info = scan_replies(campaign_id)
    flash(info, "ok" if ok else "error")
    return redirect(url_for("campaign_detail", campaign_id=campaign_id))

# ------------------------------- Unsubscribes ------------------------------

@app.route("/unsubscribes", methods=["GET", "POST"])
def unsubscribes():
    if request.method == "POST":
        raw = request.form.get("emails", "")
        added = 0
        with db() as conn:
            # Pull bare addresses out of whatever was pasted ("Name <a@b.com>; ...", mailto:, quotes).
            for email in dict.fromkeys(extract_addresses(raw)):
                if EMAIL_RE.match(email):
                    conn.execute("INSERT OR IGNORE INTO suppression(email,reason,added_at) "
                                 "VALUES(?,?,?)", (email, "manual",
                                 datetime.now().isoformat(timespec="seconds")))
                    added += 1
        flash(f"Added {added} address(es). They will be skipped in every future campaign.", "ok")
        return redirect(url_for("unsubscribes"))
    with db() as conn:
        entries = [dict(r) for r in conn.execute(
            "SELECT * FROM suppression ORDER BY added_at DESC")]
    return render_template("suppression.html", entries=entries)

@app.route("/unsubscribes/remove", methods=["POST"])
def unsubscribe_remove():
    with db() as conn:
        conn.execute("DELETE FROM suppression WHERE email=?",
                     ((request.form.get("email") or "").lower(),))
    return redirect(url_for("unsubscribes"))

# ---------------------------------------------------------------------------
# DB watchdog — Render's persistent disk occasionally goes bad at runtime
# (every SQLite call then hangs or raises "disk I/O error") and only a full
# container restart clears it. Render restarts a service whose process exits,
# so after several consecutive failed probes the whole process exits on
# purpose. A gunicorn worker respawn is NOT enough — the fresh worker
# inherits the same bad mount — so the gunicorn master is terminated too.
# ---------------------------------------------------------------------------

WATCHDOG_INTERVAL = 30    # seconds between DB probes
WATCHDOG_PROBE_TIMEOUT = 20   # probe slower than this counts as wedged
WATCHDOG_MAX_FAILS = 3    # consecutive failures before exiting

_UNDER_GUNICORN = "gunicorn" in sys.modules

def _watchdog_probe():
    """One DB health probe, run in a throwaway thread so a disk-level hang
    can't block the watchdog itself. Returns an error string or None."""
    result = {"err": "probe thread never finished (DB call hung)"}
    def attempt():
        try:
            with db() as conn:
                conn.execute("SELECT count(*) FROM campaigns").fetchone()
            result["err"] = None
        except Exception as e:
            result["err"] = str(e)
    t = threading.Thread(target=attempt, daemon=True)
    t.start()
    t.join(WATCHDOG_PROBE_TIMEOUT)
    return result["err"]

def _exit_for_restart():
    print("[watchdog] database unrecoverable — exiting so the host restarts "
          "the service", flush=True)
    if _UNDER_GUNICORN:
        try:
            os.kill(os.getppid(), signal.SIGTERM)  # gunicorn master
            time.sleep(40)  # let the master's graceful shutdown window pass
        except Exception:
            pass
    os._exit(1)

def watchdog_loop():
    fails = 0
    while True:
        time.sleep(WATCHDOG_INTERVAL)
        err = _watchdog_probe()
        if err is None:
            fails = 0
            continue
        fails += 1
        print(f"[watchdog] DB probe failed ({fails}/{WATCHDOG_MAX_FAILS}): {err}",
              flush=True)
        if fails >= WATCHDOG_MAX_FAILS:
            _exit_for_restart()

# ---------------------------------------------------------------------------

def start_worker():
    t = threading.Thread(target=worker_loop, daemon=True)
    t.start()
    w = threading.Thread(target=watchdog_loop, daemon=True)
    w.start()
    print(f"[watchdog] DB watchdog armed (probe every {WATCHDOG_INTERVAL}s, "
          f"exit after {WATCHDOG_MAX_FAILS} consecutive failures)", flush=True)

start_worker()

if __name__ == "__main__":
    port = int(os.environ.get("PORT", "8080"))
    print(f"\n  Avant Mail Portal  ->  http://localhost:{port}")
    print(f"  Mode: {'DRY RUN (no real email is sent)' if DRY_RUN else 'LIVE via Microsoft 365'}"
          f"   Sender: {SENDER_EMAIL or '(not set)'}\n")
    app.run(host="0.0.0.0", port=port, debug=False, use_reloader=False, threaded=True)
