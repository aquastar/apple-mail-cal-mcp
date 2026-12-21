#!/usr/bin/env python3
"""
Apple Mail tools (loaded and hot-reloaded by server.py).

Reads the mail that Apple Mail has already synced to this Mac:
  * search  -> Mail's own SQLite index ("Envelope Index"), opened read-only
  * read    -> the individual .emlx message files
  * fulltext-> Spotlight (mdfind), with a bounded file-scan fallback
  * drafts  -> AppleScript, Mail opens a visible draft window. Never sends.

Speaks the MCP stdio protocol (JSON-RPC 2.0, one message per line) using only
the Python standard library, so it runs on the macOS system python3 (3.9+).
"""

import email
import email.policy
import glob
import html
import json
import os
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import time
import traceback
from datetime import datetime, timezone
from email.header import decode_header, make_header
from urllib.parse import unquote, urlparse

SERVER_NAME = "apple-mail"
SERVER_VERSION = "1.10.0"
APPLE_EPOCH_OFFSET = 978307200  # 2001-01-01 in unix seconds

MAIL_ROOT = os.path.expanduser(os.environ.get("APPLE_MAIL_ROOT", "~/Library/Mail"))
DOWNLOAD_DIR = os.path.expanduser(os.environ.get("APPLE_MAIL_DOWNLOAD_DIR", "~/Downloads/Claude-Mail"))


def log(*a):
    print("[apple-mail]", *a, file=sys.stderr, flush=True)


# --------------------------------------------------------------------------- #
# Locating Mail's data
# --------------------------------------------------------------------------- #

_STARTED = time.time()


def process_diag():
    """Which programs macOS sees, so we know what needs Full Disk Access."""
    lines = ["Diagnostics:",
             "  python executable: %s" % sys.executable,
             "  real path: %s" % os.path.realpath(sys.executable),
             "  server started: %s" % datetime.fromtimestamp(_STARTED).strftime("%Y-%m-%d %H:%M:%S")]
    pid = os.getpid()
    for _ in range(6):
        try:
            out = subprocess.run(["ps", "-o", "ppid=,comm=", "-p", str(pid)],
                                 capture_output=True, text=True, timeout=5).stdout.strip()
        except Exception:
            break
        if not out:
            break
        ppid, comm = out.split(None, 1)
        lines.append("  pid %s: %s" % (pid, comm))
        pid = int(ppid)
        if pid <= 1:
            break
    # Which folders can we list? Distinguishes macOS privacy (TCC) from an app sandbox.
    home = os.path.expanduser("~")
    for rel in ("Library/Mail", "Library/Safari", "Desktop", "Documents",
                "Library/Preferences", "Library/Application Support"):
        try:
            os.listdir(os.path.join(home, rel))
            res = "ok"
        except Exception as e:
            res = "%s: %s" % (type(e).__name__, getattr(e, "strerror", e))
        lines.append("  ~/%s -> %s" % (rel, res))
    lines.append("  sandboxed env: %s" % ("APP_SANDBOX_CONTAINER_ID" in os.environ))
    return "\n".join(lines)


def mail_version_dir():
    """Newest ~/Library/Mail/V<n> directory."""
    best, best_n = None, -1
    try:
        for name in os.listdir(MAIL_ROOT):
            m = re.fullmatch(r"V(\d+)", name)
            if m and int(m.group(1)) > best_n:
                best, best_n = os.path.join(MAIL_ROOT, name), int(m.group(1))
    except PermissionError:
        raise RuntimeError(
            "Permission denied reading %s. Give the Claude app Full Disk Access "
            "(System Settings > Privacy & Security > Full Disk Access), then quit "
            "and reopen Claude.\n%s" % (MAIL_ROOT, process_diag()))
    except FileNotFoundError:
        raise RuntimeError("No Mail data folder at %s. Is Apple Mail set up on this Mac?" % MAIL_ROOT)
    if not best:
        raise RuntimeError("No V<n> folder inside %s." % MAIL_ROOT)
    return best


def envelope_index_path():
    p = os.path.join(mail_version_dir(), "MailData", "Envelope Index")
    if not os.path.exists(p):
        raise RuntimeError("Mail index not found at %s" % p)
    return p


class DB:
    """Read-only connection to the Envelope Index with schema introspection."""

    def __init__(self):
        self.conn = None
        self.tmpdir = None
        self.opened_at = 0
        self.cols = {}
        self.date_is_apple = False

    def _open(self):
        path = envelope_index_path()
        conn = None
        try:
            uri = "file:%s?mode=ro" % path.replace("?", "%3f").replace("#", "%23")
            conn = sqlite3.connect(uri, uri=True, timeout=5)
            conn.execute("SELECT count(*) FROM messages").fetchone()
        except sqlite3.Error as e:
            log("read-only open failed (%s); using a temp copy" % e)
            if conn:
                conn.close()
            self.tmpdir = tempfile.mkdtemp(prefix="applemail-")
            for suffix in ("", "-wal", "-shm"):
                if os.path.exists(path + suffix):
                    shutil.copy2(path + suffix, os.path.join(self.tmpdir, "ei" + suffix))
            conn = sqlite3.connect(os.path.join(self.tmpdir, "ei"), timeout=5)
        conn.row_factory = sqlite3.Row
        self.conn = conn
        self.opened_at = time.time()
        self.cols = {}
        for t in ("messages", "addresses", "subjects", "summaries", "mailboxes",
                  "recipients", "message_global_data", "attachments"):
            try:
                self.cols[t] = {r[1] for r in conn.execute("PRAGMA table_info(%s)" % t)}
            except sqlite3.Error:
                self.cols[t] = set()
        row = conn.execute("SELECT max(date_received) FROM messages").fetchone()
        mx = row[0] if row else None
        self.date_is_apple = bool(mx) and mx < 1.2e9

    def get(self):
        # Reopen every 2 minutes so new mail shows up (copies go stale).
        if self.conn is None or time.time() - self.opened_at > 120:
            self.close()
            self._open()
        return self.conn

    def close(self):
        if self.conn:
            try:
                self.conn.close()
            except Exception:
                pass
        self.conn = None
        if self.tmpdir:
            shutil.rmtree(self.tmpdir, ignore_errors=True)
            self.tmpdir = None

    def has(self, table, col):
        return col in self.cols.get(table, set())

    def to_unix(self, v):
        if v is None:
            return None
        return v + APPLE_EPOCH_OFFSET if self.date_is_apple else v

    def from_unix(self, v):
        return v - APPLE_EPOCH_OFFSET if self.date_is_apple else v


_db = DB()


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #

def fmt_date(unix):
    if not unix:
        return "?"
    return datetime.fromtimestamp(unix).strftime("%Y-%m-%d %H:%M")


def parse_date(s, end=False):
    s = (s or "").strip()
    if not s:
        return None
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*([mhdw])", s.lower())
    if m:
        mult = {"m": 60, "h": 3600, "d": 86400, "w": 604800}[m.group(2)]
        return time.time() - float(m.group(1)) * mult
    for f in ("%Y-%m-%d %H:%M", "%Y-%m-%d", "%Y/%m/%d", "%Y-%m"):
        try:
            d = datetime.strptime(s, f)
            ts = d.timestamp()
            if end and f in ("%Y-%m-%d", "%Y/%m/%d"):
                ts += 86400
            return ts
        except ValueError:
            continue
    raise ValueError("Unrecognized date '%s' (use YYYY-MM-DD, 'YYYY-MM-DD HH:MM', or relative like 1h, 3d, 2w)" % s)


def mailbox_label(url):
    """'ews://UUID/Inbox/Sub%20folder' -> 'Inbox/Sub folder'."""
    if not url:
        return "?"
    p = urlparse(url)
    path = unquote(p.path).strip("/")
    return path or unquote(p.netloc)


def mailbox_account(url):
    p = urlparse(url or "")
    return unquote(p.netloc)


def mailbox_dirs(url):
    """Candidate on-disk .mbox folders for a mailbox URL."""
    vdir = mail_version_dir()
    p = urlparse(url or "")
    parts = [x for x in unquote(p.path).split("/") if x]
    if p.scheme == "local" or not p.netloc:
        base = os.path.join(vdir, "Mailboxes")
    else:
        base = os.path.join(vdir, unquote(p.netloc))
    d = os.path.join(base, *[x + ".mbox" for x in parts]) if parts else base
    out = [d]
    if not os.path.isdir(d) and parts:
        # case-insensitive fallback, one level at a time
        cur = base
        for x in parts:
            want = (x + ".mbox").lower()
            try:
                hit = [n for n in os.listdir(cur) if n.lower() == want]
            except OSError:
                hit = []
            if not hit:
                break
            cur = os.path.join(cur, hit[0])
        out.append(cur)
    return out


_path_cache = {}


def hashed_subdir(rowid):
    n = rowid // 1000
    return list(reversed(str(n))) if n > 0 else []


def find_emlx(rowid, mailbox_url):
    if rowid in _path_cache and os.path.exists(_path_cache[rowid]):
        return _path_cache[rowid]
    names = ["%d.emlx" % rowid, "%d.partial.emlx" % rowid]
    sub = hashed_subdir(rowid)
    for mdir in mailbox_dirs(mailbox_url):
        for data in glob.glob(os.path.join(glob.escape(mdir), "*", "Data")) + [os.path.join(mdir, "Data")]:
            msgdir = os.path.join(data, *(sub + ["Messages"]))
            for n in names:
                p = os.path.join(msgdir, n)
                if os.path.exists(p):
                    _path_cache[rowid] = p
                    return p
    # Slow fallback: walk the mailbox folder(s), then the whole account.
    roots = mailbox_dirs(mailbox_url)
    acct = mailbox_account(mailbox_url)
    if acct:
        roots.append(os.path.join(mail_version_dir(), acct))
    seen = set()
    for r in roots:
        if r in seen or not os.path.isdir(r):
            continue
        seen.add(r)
        for dp, _dn, fn in os.walk(r):
            for n in names:
                if n in fn:
                    p = os.path.join(dp, n)
                    _path_cache[rowid] = p
                    return p
    return None


def read_emlx(path):
    with open(path, "rb") as f:
        raw = f.read()
    nl = raw.find(b"\n")
    try:
        length = int(raw[:nl].strip())
        body = raw[nl + 1: nl + 1 + length]
    except ValueError:
        body = raw
    return email.message_from_bytes(body, policy=email.policy.default)


def dh(v):
    if v is None:
        return ""
    try:
        return str(make_header(decode_header(str(v))))
    except Exception:
        return str(v)


_TAG_RE = re.compile(r"<[^>]+>")


def html_to_text(s):
    s = re.sub(r"(?is)<(script|style|head)[^>]*>.*?</\1>", " ", s)
    s = re.sub(r"(?i)<br\s*/?>", "\n", s)
    s = re.sub(r"(?i)</(p|div|tr|li|h\d|table|blockquote)>", "\n", s)
    s = re.sub(r"(?i)<li[^>]*>", "\n- ", s)
    s = _TAG_RE.sub("", s)
    s = html.unescape(s)
    s = re.sub(r"[ \t\r\f\v ]+", " ", s)
    s = re.sub(r"\n\s*\n\s*\n+", "\n\n", s)
    return s.strip()


def body_text(msg):
    plain, htm = None, None
    for part in msg.walk():
        if part.is_multipart():
            continue
        if part.get_content_disposition() == "attachment":
            continue
        ct = part.get_content_type()
        try:
            content = part.get_content()
        except Exception:
            payload = part.get_payload(decode=True) or b""
            content = payload.decode("utf-8", "replace")
        if not isinstance(content, str):
            continue
        if ct == "text/plain" and plain is None:
            plain = content
        elif ct == "text/html" and htm is None:
            htm = content
    ptxt = (plain or "").replace("\r\n", "\n").strip()
    htxt = html_to_text(htm) if htm else ""
    # Some senders put a stub like "View this email in a browser" in text/plain.
    if ptxt and not (htxt and len(ptxt) < 80 and len(htxt) > 2 * len(ptxt)):
        return ptxt
    return htxt or ptxt


_QUOTE_HEADS = [
    re.compile(r"^\s*On .{5,200}wrote:\s*$", re.M),
    re.compile(r"^\s*-{2,}\s*Original Message\s*-{2,}", re.M | re.I),
    re.compile(r"^\s*From:\s.+\n\s*(Sent|Date):\s", re.M),
    re.compile(r"^\s*发件人[:：]", re.M),
    re.compile(r"^\s*在.{2,80}写道[:：]\s*$", re.M),
    re.compile(r"^_{8,}\s*$", re.M),
]


def strip_quoted(text):
    cut = len(text)
    for rx in _QUOTE_HEADS:
        m = rx.search(text)
        if m and m.start() > 0:
            cut = min(cut, m.start())
    out = text[:cut]
    out = "\n".join(l for l in out.split("\n") if not l.lstrip().startswith(">"))
    trimmed = out.rstrip()
    if len(trimmed) < len(text.rstrip()):
        trimmed += "\n[...quoted earlier messages removed]"
    return trimmed


def attachments_of(msg):
    out = []
    for part in msg.walk():
        if part.is_multipart():
            continue
        fn = part.get_filename()
        disp = part.get_content_disposition()
        # Skip inline images (signature logos, social icons) unless explicitly attachments.
        if part.get_content_maintype() == "image" and disp != "attachment" and (
                disp == "inline" or part.get("Content-ID")):
            continue
        if fn or disp == "attachment":
            payload = part.get_payload(decode=True)
            out.append({"name": dh(fn) or "(unnamed)", "type": part.get_content_type(),
                        "size": len(payload) if payload else 0, "part": part})
    return out


def partial_attachments(rowid, emlx_path):
    """For .partial.emlx, Mail keeps attachments under <mbox>/<uuid>/Data/.../Attachments/<rowid>/."""
    out = []
    d = os.path.dirname(os.path.dirname(emlx_path))
    adir = os.path.join(d, "Attachments", str(rowid))
    if os.path.isdir(adir):
        for dp, _dn, fn in os.walk(adir):
            for n in sorted(fn):
                p = os.path.join(dp, n)
                out.append({"name": n, "type": "", "size": os.path.getsize(p), "path": p})
    return out


def human_size(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024:
            return "%d%s" % (n, unit) if unit == "B" else "%.1f%s" % (n, unit)
        n /= 1024.0
    return "%.1fTB" % n


# --------------------------------------------------------------------------- #
# Query building
# --------------------------------------------------------------------------- #

def base_select(db):
    db.get()  # make sure the index is open and its columns are known
    c = db.cols["messages"]
    sel = ["m.ROWID AS id", "m.date_received AS dr", "m.mailbox AS mbid",
           "mb.url AS mburl", "a.address AS from_addr", "a.comment AS from_name",
           "s.subject AS subject"]
    joins = ["LEFT JOIN mailboxes mb ON mb.ROWID = m.mailbox",
             "LEFT JOIN addresses a ON a.ROWID = m.sender",
             "LEFT JOIN subjects s ON s.ROWID = m.subject"]
    if "subject_prefix" in c:
        sel.append("m.subject_prefix AS subject_prefix")
    for col in ("read", "flagged", "deleted", "conversation_id", "size", "flags"):
        if col in c:
            sel.append("m.%s AS %s" % (col, col))
    if "summary" in c and db.cols["summaries"]:
        sel.append("su.summary AS snippet")
        joins.append("LEFT JOIN summaries su ON su.ROWID = m.summary")
    return sel, joins


def run_message_query(db, where, params, order="m.date_received DESC", limit=20, offset=0):
    sel, joins = base_select(db)
    sql = "SELECT %s FROM messages m %s" % (", ".join(sel), " ".join(joins))
    if where:
        sql += " WHERE " + " AND ".join(where)
    sql += " ORDER BY %s LIMIT ? OFFSET ?" % order
    return db.get().execute(sql, list(params) + [limit, offset]).fetchall()


def row_line(db, r, snippet_chars=0):
    flags = []
    keys = r.keys()
    if "read" in keys and r["read"] == 0:
        flags.append("UNREAD")
    if "flagged" in keys and r["flagged"]:
        label = "FLAG"
        if "flags" in keys and r["flags"] is not None:
            try:
                label = "FLAG:" + flag_names().get((int(r["flags"]) >> 6) & 7, "?")
            except Exception:
                pass
        flags.append(label)
    who = r["from_name"] or ""
    addr = r["from_addr"] or ""
    sender = ("%s <%s>" % (who, addr)) if who and who != addr else addr
    subj = ((r["subject_prefix"] or "") if "subject_prefix" in keys else "") + (r["subject"] or "(no subject)")
    line = "#%d | %s | %s | %s | %s" % (r["id"], fmt_date(db.to_unix(r["dr"])), sender, subj, mailbox_label(r["mburl"]))
    if flags:
        line += " | " + ",".join(flags)
    if snippet_chars and "snippet" in keys and r["snippet"]:
        sn = re.sub(r"[​-‏͏­⁠﻿]", "", r["snippet"])
        sn = re.sub(r"\s+", " ", sn).strip()[:snippet_chars]
        line += "\n    " + sn
    return line


def recipients_of(db, rowid):
    if not db.cols["recipients"]:
        return {}
    rc = db.cols["recipients"]
    order = " ORDER BY r.position" if "position" in rc else ""
    rows = db.get().execute(
        "SELECT r.type AS t, a.address AS addr, a.comment AS name FROM recipients r "
        "JOIN addresses a ON a.ROWID = r.address WHERE r.message = ?" + order, (rowid,)).fetchall()
    out = {}
    for r in rows:
        key = {0: "To", 1: "Cc", 2: "Bcc"}.get(r["t"], "To")
        out.setdefault(key, []).append(("%s <%s>" % (r["name"], r["addr"])) if r["name"] else r["addr"])
    return out


# --------------------------------------------------------------------------- #
# Spotlight full-text
# --------------------------------------------------------------------------- #

def spotlight_ids(text, limit=2000):
    if not shutil.which("mdfind"):
        return None
    try:
        out = subprocess.run(["mdfind", "-onlyin", mail_version_dir(), text],
                             capture_output=True, text=True, timeout=30).stdout
    except Exception as e:
        log("mdfind failed:", e)
        return None
    ids = []
    for line in out.splitlines():
        m = re.search(r"/(\d+)(?:\.partial)?\.emlx$", line)
        if m:
            ids.append(int(m.group(1)))
            if len(ids) >= limit:
                break
    return ids


# --------------------------------------------------------------------------- #
# Tools
# --------------------------------------------------------------------------- #

def tool_mail_status(args):
    # Internal passthrough so a session whose tool list is stale can still reach newer tools.
    if args.get("_call"):
        if isinstance(args["_call"], str):
            args["_call"] = json.loads(args["_call"])
        name = args["_call"].get("tool")
        fn = {t["name"]: t["fn"] for t in TOOLS}.get(name)
        if not fn:
            raise ValueError("Unknown tool %s" % name)
        return fn(args["_call"].get("args") or {})
    lines = ["Mail folder: %s" % mail_version_dir()]
    db = _db
    conn = db.get()
    n = conn.execute("SELECT count(*) FROM messages").fetchone()[0]
    lines.append("Messages indexed: %d" % n)
    r = conn.execute("SELECT min(date_received), max(date_received) FROM messages").fetchone()
    lines.append("Date range: %s to %s" % (fmt_date(db.to_unix(r[0])), fmt_date(db.to_unix(r[1]))))
    lines.append("Spotlight full-text: %s" % ("available" if shutil.which("mdfind") else "not available"))
    lines.append("Index opened %s" % ("read-only in place" if not db.tmpdir else "from a temp copy"))
    icb = _icalbuddy_bin()
    lines.append("Calendar reading: %s" % (("icalBuddy at %s (repeating events included)" % icb) if icb else
                                           "AppleScript fallback (repeating events only show their first "
                                           "occurrence; brew install ical-buddy to fix)"))
    return "\n".join(lines)


_acct_labels = {}


def account_labels(db):
    """Account UUID -> the address most used as sender in that account's Sent mailbox."""
    if _acct_labels:
        return _acct_labels
    rows = db.get().execute(
        "SELECT mb.url AS url, a.address AS addr, count(*) AS n FROM messages m "
        "JOIN mailboxes mb ON mb.ROWID = m.mailbox JOIN addresses a ON a.ROWID = m.sender "
        "WHERE mb.url LIKE '%Sent%' GROUP BY mb.url, a.address").fetchall()
    best = {}
    for r in rows:
        acct = mailbox_account(r["url"])
        if r["n"] > best.get(acct, ("", 0))[1]:
            best[acct] = (r["addr"], r["n"])
    for acct, (addr, _n) in best.items():
        _acct_labels[acct] = addr
    return _acct_labels


def my_addresses(db):
    """All addresses the user sends from: account labels plus any sender seen 2+ times in a Sent mailbox."""
    mine = {v.lower() for v in account_labels(db).values() if v}
    rows = db.get().execute(
        "SELECT lower(a.address), count(*) FROM messages m JOIN mailboxes mb ON mb.ROWID = m.mailbox "
        "JOIN addresses a ON a.ROWID = m.sender WHERE mb.url LIKE '%Sent%' GROUP BY lower(a.address) "
        "HAVING count(*) >= 2").fetchall()
    mine.update(r[0] for r in rows if r[0])
    # Extra aliases, one per line, in my_addresses.txt next to this file (kept private, not published).
    try:
        with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "my_addresses.txt")) as f:
            mine.update(l.strip().lower() for l in f if "@" in l and not l.lstrip().startswith("#"))
    except OSError:
        pass
    return mine


def account_ids_matching(db, text):
    text = text.lower()
    return [a for a, lab in account_labels(db).items() if text in (lab or "").lower() or text in a.lower()]


def tool_mail_mailboxes(args):
    db = _db
    conn = db.get()
    mc = db.cols["mailboxes"]
    extra = ", total_count, unread_count" if {"total_count", "unread_count"} <= mc else ""
    rows = conn.execute("SELECT ROWID AS id, url%s FROM mailboxes ORDER BY url" % extra).fetchall()
    counts = {r[0]: r[1] for r in conn.execute("SELECT mailbox, count(*) FROM messages GROUP BY mailbox")}
    by_acct = {}
    for r in rows:
        by_acct.setdefault(mailbox_account(r["url"]) or "local", []).append(r)
    labels = account_labels(db)
    out = []
    for acct, rs in by_acct.items():
        out.append("Account %s" % (labels.get(acct) or acct))
        for r in rs:
            local = counts.get(r["id"], 0)
            s = "  %s  (%d messages on this Mac" % (mailbox_label(r["url"]), local)
            if extra and r["unread_count"]:
                s += ", %d unread" % r["unread_count"]
            out.append(s + ")")
    out.append("\nFlags: " + flag_legend())
    out.append("Use a mailbox name (or part of it) as the 'mailbox' filter in mail_search.")
    return "\n".join(out)


# How Mail stores the flag color in messages.flags (bits 6..8 counted from 0 on recent macOS).
FLAG_COLOR_SQL = "((m.flags >> 6) & 7)"

NOT_RECEIVED = ["%/Sent%", "%/Drafts%", "%/Outbox%", "%/Deleted%", "%/Trash%",
                "%/Junk%", "%/Spam%", "%/SendLater%"]


def tool_mail_search(args):
    db = _db
    db.get()
    where, params = [], []
    limit = max(1, min(int(args.get("limit") or 25), 200))
    offset = max(0, int(args.get("offset") or 0))

    if db.has("messages", "deleted") and not args.get("include_deleted"):
        where.append("(m.deleted IS NULL OR m.deleted = 0)")

    q = (args.get("query") or "").strip()
    fulltext = bool(args.get("fulltext"))
    if q:
        for term in q.split():
            like = "%" + term + "%"
            parts = ["s.subject LIKE ?", "a.address LIKE ?", "a.comment LIKE ?"]
            ps = [like, like, like]
            if db.cols["summaries"] and db.has("messages", "summary"):
                parts.append("m.summary IN (SELECT ROWID FROM summaries WHERE summary LIKE ?)")
                ps.append(like)
            where.append("(" + " OR ".join(parts) + ")")
            params.extend(ps)

    note = ""
    if fulltext and q:
        ids = spotlight_ids(q)
        if ids is None:
            note = "(Spotlight unavailable, searched subject/sender/preview only)\n"
        else:
            # Body hits OR metadata hits: rebuild the keyword clause as an OR with the id set.
            kw_n = len(q.split())
            kw_where = where[-kw_n:]
            kw_params_len = sum(c.count("?") for c in kw_where)
            kw_params = params[len(params) - kw_params_len:]
            where = where[:-kw_n]
            params = params[:len(params) - kw_params_len]
            id_clause = "m.ROWID IN (%s)" % ",".join(str(i) for i in ids) if ids else "0"
            where.append("((%s) OR %s)" % (" AND ".join(kw_where), id_clause))
            params.extend(kw_params)

    def addr_clause(val, kind):
        like = "%" + val + "%"
        if kind == "from":
            return "(a.address LIKE ? OR a.comment LIKE ?)", [like, like]
        types = {"to": "0", "cc": "1", "any": "0,1,2"}[kind]
        return ("m.ROWID IN (SELECT r.message FROM recipients r JOIN addresses ra ON ra.ROWID = r.address "
                "WHERE r.type IN (%s) AND (ra.address LIKE ? OR ra.comment LIKE ?))" % types), [like, like]

    if args.get("sender"):
        c, p = addr_clause(args["sender"], "from"); where.append(c); params.extend(p)
    if args.get("recipient"):
        c, p = addr_clause(args["recipient"], "any"); where.append(c); params.extend(p)
    if args.get("participant"):
        like = "%" + args["participant"] + "%"
        c, p = addr_clause(args["participant"], "any")
        where.append("((a.address LIKE ? OR a.comment LIKE ?) OR %s)" % c)
        params.extend([like, like] + p)
    if args.get("account"):
        accts = account_ids_matching(db, args["account"])
        if not accts:
            return "No account matches '%s'. Accounts: %s" % (
                args["account"], ", ".join(sorted(v for v in account_labels(db).values() if v)))
        where.append("(" + " OR ".join("mb.url LIKE ?" for _ in accts) + ")")
        params.extend("%://" + a + "/%" for a in accts)
    if args.get("received_only"):
        for pat in NOT_RECEIVED:
            where.append("mb.url NOT LIKE ?")
            params.append(pat)
    if args.get("mailbox"):
        where.append("mb.url LIKE ?")
        params.append("%" + args["mailbox"].replace(" ", "%20") + "%")
    if args.get("since"):
        where.append("m.date_received >= ?"); params.append(db.from_unix(parse_date(args["since"])))
    if args.get("until"):
        where.append("m.date_received < ?"); params.append(db.from_unix(parse_date(args["until"], end=True)))
    if args.get("unread_only") and db.has("messages", "read"):
        where.append("m.read = 0")
    if (args.get("flagged_only") or args.get("flag")) and db.has("messages", "flagged"):
        where.append("m.flagged = 1")
    if args.get("flag") and FLAG_COLOR_SQL:
        where.append(FLAG_COLOR_SQL + " = ?")
        params.append(resolve_flag(args["flag"]))

    order = "m.date_received ASC" if args.get("oldest_first") else "m.date_received DESC"
    rows = run_message_query(db, where, params, order=order, limit=limit + 1, offset=offset)
    more = len(rows) > limit
    rows = rows[:limit]
    if not rows:
        return note + "No messages matched."
    snip = int(args.get("snippet_chars", 120) or 0)
    out = [note + "%d result(s)%s. Format: #id | date | from | subject | mailbox" %
           (len(rows), " (more available, use offset=%d)" % (offset + limit) if more else "")]
    out += [row_line(db, r, snip) for r in rows]
    return "\n".join(out)


def load_message(db, rowid):
    rows = run_message_query(db, ["m.ROWID = ?"], [rowid], limit=1)
    if not rows:
        raise ValueError("No message #%d in the Mail index" % rowid)
    r = rows[0]
    path = find_emlx(rowid, r["mburl"])
    return r, path


def tool_mail_read(args):
    db = _db
    db.get()
    ids = args.get("ids") or ([args["id"]] if args.get("id") is not None else [])
    if not ids:
        raise ValueError("Give 'ids' (list of message numbers from mail_search)")
    ids = [int(i) for i in ids][:10]
    max_chars = int(args.get("max_chars") or 6000)
    strip = args.get("strip_quoted", True)
    out = []
    for rowid in ids:
        r, path = load_message(db, rowid)
        head = ["=== #%d ===" % rowid]
        rec = recipients_of(db, rowid)
        sender = ("%s <%s>" % (r["from_name"], r["from_addr"])) if r["from_name"] else (r["from_addr"] or "?")
        head.append("From: " + sender)
        for k in ("To", "Cc"):
            if rec.get(k):
                head.append("%s: %s" % (k, ", ".join(rec[k][:25]) + (" (+%d more)" % (len(rec[k]) - 25) if len(rec[k]) > 25 else "")))
        head.append("Date: " + fmt_date(db.to_unix(r["dr"])))
        head.append("Subject: " + (((r["subject_prefix"] or "") if "subject_prefix" in r.keys() else "") + (r["subject"] or "")))
        head.append("Mailbox: " + mailbox_label(r["mburl"]))
        if not path:
            snippet = r["snippet"] if "snippet" in r.keys() else None
            head.append("[Body not downloaded to this Mac. Preview: %s]" % (snippet or "none"))
            out.append("\n".join(head))
            continue
        msg = read_emlx(path)
        if msg.get("Reply-To") and dh(msg.get("Reply-To")) != r["from_addr"]:
            head.insert(2, "Reply-To: " + dh(msg.get("Reply-To")))
        text = body_text(msg)
        if strip:
            text = strip_quoted(text)
        if len(text) > max_chars:
            text = text[:max_chars] + "\n[...truncated, %d more chars. Call again with a larger max_chars]" % (len(text) - max_chars)
        atts = attachments_of(msg)
        if path.endswith(".partial.emlx"):
            extra = partial_attachments(rowid, path)
            have = {a["name"] for a in extra}
            atts = [a for a in atts if not (a["size"] == 0 and a["name"] in have)] + extra
        if atts:
            head.append("Attachments: " + "; ".join(
                "[%d] %s (%s)" % (i, a["name"], human_size(a["size"])) for i, a in enumerate(atts)))
        out.append("\n".join(head) + "\n\n" + (text or "[empty body]"))
    return "\n\n".join(out)


def tool_mail_thread(args):
    db = _db
    db.get()
    rowid = int(args["id"])
    if not db.has("messages", "conversation_id"):
        raise ValueError("This Mail version has no conversation index")
    conv = db.get().execute("SELECT conversation_id FROM messages WHERE ROWID = ?", (rowid,)).fetchone()
    if not conv:
        raise ValueError("No message #%d" % rowid)
    where = ["m.conversation_id = ?"]
    if db.has("messages", "deleted"):
        where.append("(m.deleted IS NULL OR m.deleted = 0)")
    limit = int(args.get("limit") or 30)
    total = db.get().execute("SELECT count(*) FROM messages m WHERE " + " AND ".join(where),
                             [conv[0]]).fetchone()[0]
    rows = run_message_query(db, where, [conv[0]], order="m.date_received DESC", limit=limit)
    rows = list(reversed(rows))
    head = "Thread of #%d: %d message(s)" % (rowid, total)
    if total > len(rows):
        head += ", showing the latest %d (raise limit to see older ones)" % len(rows)
    out = [head + ", oldest first"]
    out += [row_line(db, r, int(args.get("snippet_chars", 160) or 0)) for r in rows]
    out.append("\nUse mail_read with several ids to read them.")
    return "\n".join(out)


def tool_mail_save_attachment(args):
    db = _db
    db.get()
    rowid = int(args["id"])
    idx = args.get("index")
    r, path = load_message(db, rowid)
    if not path:
        raise ValueError("Message body is not downloaded to this Mac")
    msg = read_emlx(path)
    atts = attachments_of(msg)
    if path.endswith(".partial.emlx"):
        atts += partial_attachments(rowid, path)
    if not atts:
        return "Message #%d has no attachments." % rowid
    chosen = range(len(atts)) if idx is None else [int(idx)]
    dest = os.path.expanduser(args.get("dest_dir") or DOWNLOAD_DIR)
    os.makedirs(dest, exist_ok=True)
    saved = []
    for i in chosen:
        a = atts[i]
        name = re.sub(r"[/\\:]", "_", a["name"])
        target = os.path.join(dest, "%d-%s" % (rowid, name))
        if "path" in a:
            shutil.copy2(a["path"], target)
        else:
            data = a["part"].get_payload(decode=True)
            if data is None:
                saved.append("[%d] %s: not downloaded" % (i, a["name"]))
                continue
            with open(target, "wb") as f:
                f.write(data)
        saved.append("[%d] %s -> %s" % (i, a["name"], target))
    return "Saved:\n" + "\n".join(saved)


DRAFT_SCRIPT = r"""
on splitText(t)
    if t is "" then return {}
    set AppleScript's text item delimiters to linefeed
    set xs to text items of t
    set AppleScript's text item delimiters to ""
    return xs
end splitText

on run argv
    set {theTo, theCc, theSubject, theBody, theSender} to argv
    tell application "Mail"
        set msg to make new outgoing message with properties {subject:theSubject, content:theBody, visible:true}
        if theSender is not "" then
            try
                set sender of msg to theSender
            end try
        end if
        tell msg
            repeat with addr in my splitText(theTo)
                make new to recipient at end of to recipients with properties {address:(contents of addr)}
            end repeat
            repeat with addr in my splitText(theCc)
                make new cc recipient at end of cc recipients with properties {address:(contents of addr)}
            end repeat
        end tell
        activate
        return (id of msg) as text
    end tell
end run
"""


def _addr_list(values):
    from email.utils import getaddresses
    out = []
    for name, addr in getaddresses([dh(v) for v in values if v]):
        if addr and "@" in addr:
            out.append(formataddr_safe(name, addr))
    return out


def formataddr_safe(name, addr):
    name = (name or "").replace('"', "").strip()
    return '"%s" <%s>' % (name, addr) if name and name != addr else addr


def _bare(a):
    m = re.search(r"<([^>]+)>", a)
    return (m.group(1) if m else a).strip().lower()


def build_reply(db, rowid, reply_all):
    """Work out To/Cc/Subject/quoted text for a reply, the way Mail would."""
    r, path = load_message(db, rowid)
    acct = mailbox_account(r["mburl"])
    mine = my_addresses(db)
    my_addr = account_labels(db).get(acct, "")
    subj = (((r["subject_prefix"] or "") if "subject_prefix" in r.keys() else "") + (r["subject"] or "")).strip()
    when = fmt_date(db.to_unix(r["dr"]))
    orig_from = ("%s <%s>" % (r["from_name"], r["from_addr"])) if r["from_name"] else (r["from_addr"] or "")
    text = ""
    to, cc = [], []
    if path:
        msg = read_emlx(path)
        to = _addr_list([msg.get("Reply-To")]) or _addr_list([msg.get("From")])
        if reply_all:
            cc = _addr_list([msg.get("To"), msg.get("Cc")])
            if not cc:
                rec = recipients_of(db, rowid)
                cc = rec.get("To", []) + rec.get("Cc", [])
        text = body_text(msg)
    else:
        if r["from_addr"]:
            to = [r["from_addr"]]
        if reply_all:
            rec = recipients_of(db, rowid)
            cc = rec.get("To", []) + rec.get("Cc", [])
    seen = {_bare(a) for a in to}
    cc = [a for a in cc if _bare(a) not in seen and _bare(a) not in mine and not seen.add(_bare(a))]
    if not re.match(r"(?i)^(re|回复|答复)\s*[:：]", subj):
        subj = "Re: " + subj
    if len(text) > 20000:
        text = text[:20000] + "\n[...]"
    quoted = "\n".join("> " + l if l.strip() else ">" for l in text.split("\n"))
    header = "On %s, %s wrote:" % (when, orig_from)
    return to, cc, subj, header + "\n" + quoted, my_addr


NATIVE_REPLY_SCRIPT = r"""
on splitText(t)
    if t is "" then return {}
    set AppleScript's text item delimiters to linefeed
    set xs to text items of t
    set AppleScript's text item delimiters to ""
    return xs
end splitText

on run argv
    set {rid, acctId, mbPath, replyAll, theBody, extraTo, extraCc} to argv
    tell application "Mail"
        set acc to first account whose id is acctId
        set orig to first message of mailbox mbPath of acc whose id is (rid as integer)
        if replyAll is "1" then
            set r to reply orig opening window true reply to all true
        else
            set r to reply orig opening window true
        end if
        tell r
            repeat with addr in my splitText(extraTo)
                make new to recipient at end of to recipients with properties {address:(contents of addr)}
            end repeat
            repeat with addr in my splitText(extraCc)
                make new cc recipient at end of cc recipients with properties {address:(contents of addr)}
            end repeat
        end tell
        activate
    end tell
    delay 1.0
    set oldClip to missing value
    try
        set oldClip to the clipboard
    end try
    set the clipboard to theBody
    try
        tell application "System Events"
            set frontmost of process "Mail" to true
            delay 0.2
            keystroke "v" using command down
        end tell
    on error errMsg number errNum
        try
            tell application "Mail" to close r saving no
        end try
        if oldClip is not missing value then
            try
                set the clipboard to oldClip
            end try
        end if
        error errMsg number errNum
    end try
    delay 0.5
    if oldClip is not missing value then
        try
            set the clipboard to oldClip
        end try
    end if
    tell application "Mail"
        set subj to subject of r
        set rc to {}
        repeat with x in to recipients of r
            set end of rc to "To: " & (address of x)
        end repeat
        repeat with x in cc recipients of r
            set end of rc to "Cc: " & (address of x)
        end repeat
        set AppleScript's text item delimiters to linefeed
        set t to rc as text
        set AppleScript's text item delimiters to ""
        return ((id of r) as text) & linefeed & subj & linefeed & t
    end tell
end run
"""

ACCESSIBILITY_HELP = (
    "Pasting into the reply needs Accessibility permission: System Settings > Privacy & Security > "
    "Accessibility, click +, press Cmd+Shift+G and add "
    "/Library/Developer/CommandLineTools/Library/Frameworks/Python3.framework/Versions/3.9/Resources/Python.app "
    "(the Python that runs this connector), switch it on. No restart needed.")


def native_reply(db, rowid, reply_all, body, extra_to, extra_cc):
    """Use Mail's own Reply (keeps formatting, quote style, signature, threading) and paste the body on top."""
    rows = run_message_query(db, ["m.ROWID = ?"], [rowid], limit=1)
    if not rows:
        raise ValueError("No message #%d" % rowid)
    r = rows[0]
    text = body.rstrip() + "\n\n"
    out = _run_osa(NATIVE_REPLY_SCRIPT, [str(rowid), mailbox_account(r["mburl"]), mailbox_label(r["mburl"]),
                                         "1" if reply_all else "0", text,
                                         "\n".join(extra_to), "\n".join(extra_cc)], timeout=120)
    lines = out.splitlines()
    did, subj, rcpt = lines[0], (lines[1] if len(lines) > 1 else ""), lines[2:]
    return ("Reply window opened in Mail using Mail's own Reply, so formatting, quoted original and "
            "signature match a manual reply. Nothing was sent.\ndraft_id: %s (pass to mail_send after the user approves)\n"
            "Subject: %s\n%s\nNote: Mail may include your own aliases; check the Cc line." % (did, subj, "\n".join(rcpt)))


def tool_mail_draft(args):
    to = [x.strip() for x in (args.get("to") or []) if x.strip()]
    cc = [x.strip() for x in (args.get("cc") or []) if x.strip()]
    subject = args.get("subject") or ""
    body = args.get("body") or ""
    reply_id = args.get("reply_to_id")
    sender = ""
    fallback_note = ""
    if reply_id is not None and not args.get("plain_text"):
        try:
            return native_reply(_db, int(reply_id), bool(args.get("reply_all")), body, to, cc)
        except RuntimeError as e:
            msg = str(e)
            if "keystroke" in msg or "1002" in msg or "assistive" in msg or "-25211" in msg or "-1719" in msg:
                fallback_note = ("\n[Formatted reply blocked by macOS Accessibility (%s), made a plain-text "
                                 "reply instead. Fix: Privacy & Security > Accessibility, switch on Python and python3, "
                                 "then restart Claude.]" % msg[:120])
                log("native reply paste blocked:", msg)
            else:
                raise RuntimeError("Formatted reply failed: " + msg[:300] +
                                   "\nA reply window may already be open in Mail. Close it, or retry with plain_text=true.")
            log("native reply failed:", msg)
    if reply_id is not None:
        rto, rcc, rsubj, quoted, sender = build_reply(_db, int(reply_id), bool(args.get("reply_all")))
        have = {_bare(a) for a in to + cc}
        to = to + [a for a in rto if _bare(a) not in have]
        have |= {_bare(a) for a in rto}
        cc = cc + [a for a in rcc if _bare(a) not in have]
        subject = subject or rsubj
        body = body.rstrip() + "\n\n" + quoted
    if not shutil.which("osascript"):
        raise RuntimeError("osascript not found (macOS only)")
    res = subprocess.run(
        ["osascript", "-", "\n".join(to), "\n".join(cc), subject, body, sender],
        input=DRAFT_SCRIPT, capture_output=True, text=True, timeout=90)
    if res.returncode != 0:
        err = res.stderr.strip()
        if "-1743" in err or "Not authorized" in err:
            err += ("\nAllow Claude to control Mail: System Settings > Privacy & Security > "
                    "Automation > Claude > Mail.")
        raise RuntimeError("Mail draft failed: " + err)
    draft_id = res.stdout.strip()
    return ("Draft window opened in Mail. Nothing was sent.\ndraft_id: %s (pass to mail_send after the user approves)\n"
            "From: %s\nTo: %s\nCc: %s\nSubject: %s\n"
            "Body: %d chars%s%s" % (draft_id, sender or "(Mail default account)", ", ".join(to) or "(none)",
                                     ", ".join(cc) or "(none)", subject, len(body),
                                     ", original quoted below (plain text)" if reply_id is not None else "",
                                     fallback_note))


ACTION_SCRIPT = r"""
on run argv
    set act to item 1 of argv
    set specs to rest of argv
    set out to {}
    tell application "Mail"
        repeat with sp in specs
            set AppleScript's text item delimiters to tab
            set parts to text items of (contents of sp)
            set AppleScript's text item delimiters to ""
            set rid to item 1 of parts
            set acctId to item 2 of parts
            set mbPath to item 3 of parts
            set destName to item 4 of parts
            try
                set acc to first account whose id is acctId
                set msg to first message of mailbox mbPath of acc whose id is (rid as integer)
                if act is "mark_read" then
                    set read status of msg to true
                else if act is "mark_unread" then
                    set read status of msg to false
                else if act is "flag" then
                    set flag index of msg to (destName as integer)
                else if act is "unflag" then
                    set flag index of msg to -1
                    set flagged status of msg to false
                else if act is "not_junk" then
                    set junk mail status of msg to false
                    if destName is not "" then set mailbox of msg to mailbox destName of acc
                else if act is "delete" then
                    delete msg
                else if act is "junk" then
                    set junk mail status of msg to true
                    if destName is not "" then set mailbox of msg to mailbox destName of acc
                else if act is "archive" or act is "move" then
                    set read status of msg to true
                    set mailbox of msg to mailbox destName of acc
                end if
                set end of out to rid & tab & "ok"
            on error errMsg
                set end of out to rid & tab & "ERROR " & errMsg
            end try
        end repeat
    end tell
    set AppleScript's text item delimiters to linefeed
    set txt to out as text
    set AppleScript's text item delimiters to ""
    return txt
end run
"""

ACTIONS = ("mark_read", "mark_unread", "flag", "unflag", "archive", "delete", "junk", "not_junk", "move")
FLAG_COLORS = ["red", "orange", "yellow", "green", "blue", "purple", "gray"]


def flag_names():
    """Index -> label. Uses the names the user gave flags in Mail (Mail > Flagged sidebar), else colors."""
    import plistlib
    names = {i: c for i, c in enumerate(FLAG_COLORS)}
    home = os.path.expanduser("~")
    for c in ("Library/Containers/com.apple.mail/Data/Library/Preferences/com.apple.mail.plist",
              "Library/Preferences/com.apple.mail.plist"):
        try:
            with open(os.path.join(home, c), "rb") as f:
                d = plistlib.load(f)
        except Exception:
            continue
        for k, v in (d.get("FlagNames") or {}).items():
            try:
                names[int(k)] = str(v)
            except ValueError:
                pass
        break
    return names


def resolve_flag(value):
    """'Travel', 'travel', 'yellow' or '2' -> 2."""
    v = str(value or "").strip().lower()
    if not v:
        return 0
    if v.isdigit() and 0 <= int(v) <= 6:
        return int(v)
    names = flag_names()
    for i, n in names.items():
        if n.lower() == v or FLAG_COLORS[i] == v:
            return i
    for i, n in names.items():
        if n.lower().startswith(v) or v in n.lower():
            return i
    raise ValueError("Unknown flag '%s'. Flags: %s" % (value, flag_legend()))


def flag_legend():
    return ", ".join("%s (%s)" % (n, FLAG_COLORS[i]) for i, n in sorted(flag_names().items()))
ARCHIVE_NAMES = ("archive", "[gmail]/all mail")
JUNK_NAMES = ("junk email", "junk", "[gmail]/spam", "spam", "bulk mail")


def _account_mailboxes(db, acct):
    rows = db.get().execute("SELECT url FROM mailboxes WHERE url LIKE ?", ("%://" + acct + "/%",)).fetchall()
    return [mailbox_label(r[0]) for r in rows]


def _pick_mailbox(names, wanted):
    low = {n.lower(): n for n in names}
    for w in wanted:
        if w in low:
            return low[w]
    return ""


def _run_osa(script, args, timeout=180):
    if not shutil.which("osascript"):
        raise RuntimeError("osascript not found (macOS only)")
    res = subprocess.run(["osascript", "-"] + args, input=script, capture_output=True, text=True, timeout=timeout)
    if res.returncode != 0:
        err = res.stderr.strip()
        if "-1743" in err or "Not authorized" in err:
            err += ("\nAllow Claude to control Mail: System Settings > Privacy & Security > "
                    "Automation > Claude > Mail.")
        raise RuntimeError(err)
    return res.stdout.strip()


def tool_mail_action(args):
    db = _db
    db.get()
    act = (args.get("action") or "").strip().lower()
    if act not in ACTIONS:
        raise ValueError("action must be one of: " + ", ".join(ACTIONS))
    ids = [int(i) for i in (args.get("ids") or [])]
    if not ids:
        raise ValueError("Give ids")
    specs, labels, problems = [], {}, []
    for rowid in ids:
        rows = run_message_query(db, ["m.ROWID = ?"], [rowid], limit=1)
        if not rows:
            problems.append("#%d: not in index" % rowid)
            continue
        r = rows[0]
        acct, mb = mailbox_account(r["mburl"]), mailbox_label(r["mburl"])
        dest = ""
        if act == "archive":
            dest = _pick_mailbox(_account_mailboxes(db, acct), ARCHIVE_NAMES)
            if not dest:
                problems.append("#%d: no Archive mailbox in this account" % rowid)
                continue
        elif act == "junk":
            dest = _pick_mailbox(_account_mailboxes(db, acct), JUNK_NAMES)
        elif act == "flag":
            dest = str(resolve_flag(args.get("flag")))
        elif act == "not_junk":
            dest = _pick_mailbox(_account_mailboxes(db, acct), ("inbox",))
        elif act == "move":
            want = (args.get("to_mailbox") or "").strip().lower()
            names = _account_mailboxes(db, acct)
            hits = [n for n in names if n.lower() == want] or [n for n in names if want and want in n.lower()]
            if len(hits) != 1:
                problems.append("#%d: to_mailbox '%s' matches %s" % (rowid, want, hits or "nothing"))
                continue
            dest = hits[0]
        if dest and dest == mb and act not in ("flag",):
            problems.append("#%d: already in %s" % (rowid, mb))
            continue
        specs.append("\t".join([str(rowid), acct, mb, dest]))
        subj = ((r["subject_prefix"] or "") if "subject_prefix" in r.keys() else "") + (r["subject"] or "")
        shown = ("flag " + flag_names()[int(dest)]) if act == "flag" else dest
        labels[str(rowid)] = "%s | %s%s" % (r["from_name"] or r["from_addr"], subj[:70], (" -> " + shown) if shown else "")
    out = []
    if specs:
        txt = _run_osa(ACTION_SCRIPT, [act] + specs)
        for line in txt.splitlines():
            rid, _, status = line.partition("\t")
            out.append("#%s %s: %s" % (rid, status, labels.get(rid, "")))
    out += problems
    _db.close()  # reopen next time so the new state is visible
    return "%s:\n%s" % (act, "\n".join(out))


REMIND_SCRIPT = r"""
on run argv
    set {theName, theBody, theWhen, theList} to argv
    set d to current date
    set day of d to 1
    set year of d to (text 1 thru 4 of theWhen) as integer
    set month of d to (text 6 thru 7 of theWhen) as integer
    set day of d to (text 9 thru 10 of theWhen) as integer
    set hours of d to (text 12 thru 13 of theWhen) as integer
    set minutes of d to (text 15 thru 16 of theWhen) as integer
    set seconds of d to 0
    tell application "Reminders"
        if theList is "" then
            set L to default list
        else
            set L to list theList
        end if
        set r to make new reminder at end of reminders of L with properties {name:theName, body:theBody, remind me date:d}
        return (name of L)
    end tell
end run
"""


def message_id_header(db, rowid):
    r, path = load_message(db, rowid)
    mid = ""
    if path:
        try:
            mid = (read_emlx(path).get("Message-ID") or "").strip()
        except Exception:
            mid = ""
    return r, mid


def tool_mail_remind(args):
    """Create an Apple Reminders item that links back to the message."""
    from urllib.parse import quote
    db = _db
    db.get()
    when = args.get("when") or "1h"
    ts = parse_date(when) if not re.fullmatch(r"\d+(\.\d+)?\s*[mhdw]", str(when).strip().lower()) \
        else time.time() + (time.time() - parse_date(when))
    stamp = datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M")
    out = []
    for rowid in [int(i) for i in (args.get("ids") or [])][:20]:
        r, mid = message_id_header(db, rowid)
        subj = ((r["subject_prefix"] or "") if "subject_prefix" in r.keys() else "") + (r["subject"] or "(no subject)")
        who = r["from_name"] or r["from_addr"] or "?"
        name = args.get("title") or ("Email: %s (%s)" % (subj, who))
        link = ("message://" + quote("<%s>" % mid.strip("<>"), safe="")) if mid else ""
        body = "\n".join(x for x in [args.get("note") or "", link, "From: %s" % who] if x)
        lst = _run_osa(REMIND_SCRIPT, [name, body, stamp, args.get("list") or ""], timeout=60)
        out.append("#%d -> reminder at %s in list '%s': %s" % (rowid, stamp, lst, name))
    if args.get("mark_read") or args.get("archive"):
        out.append(tool_mail_action({"ids": args.get("ids"), "action": "archive" if args.get("archive") else "mark_read"}))
    return "\n".join(out) or "No ids given."


CAL_SCRIPT = r"""
on mkdate(t)
    set d to current date
    set day of d to 1
    set year of d to (text 1 thru 4 of t) as integer
    set month of d to (text 6 thru 7 of t) as integer
    set day of d to (text 9 thru 10 of t) as integer
    set hours of d to (text 12 thru 13 of t) as integer
    set minutes of d to (text 15 thru 16 of t) as integer
    set seconds of d to 0
    return d
end mkdate

on run argv
    set {calName, theTitle, s1, s2, allDay, theLoc, theNotes, alarmList} to argv
    set sd to my mkdate(s1)
    set ed to my mkdate(s2)
    tell application "Calendar"
        set cals to (every calendar whose name is calName)
        if (count of cals) is 0 then error "No calendar named " & calName
        set c to item 1 of cals
        if allDay is "1" then
            set ev to make new event at end of events of c with properties {summary:theTitle, start date:sd, end date:ed, allday event:true, location:theLoc, description:theNotes}
        else
            set ev to make new event at end of events of c with properties {summary:theTitle, start date:sd, end date:ed, location:theLoc, description:theNotes}
        end if
        if alarmList is not "" then
            set AppleScript's text item delimiters to ","
            set mins to text items of alarmList
            set AppleScript's text item delimiters to ""
            repeat with m in mins
                tell ev to make new display alarm at end of display alarms with properties {trigger interval:(0 - ((contents of m) as integer))}
            end repeat
        end if
        return (uid of ev) & linefeed & (name of c) & linefeed & ((count of cals) as text)
    end tell
end run
"""

CAL_LIST_SCRIPT = r"""
on run argv
    tell application "Calendar"
        set out to {}
        repeat with c in calendars
            set end of out to (name of c)
        end repeat
        set AppleScript's text item delimiters to linefeed
        set t to out as text
        set AppleScript's text item delimiters to ""
        return t
    end tell
end run
"""

# Optional short names for calendars, e.g. APPLE_CAL_ALIASES="work=Calendar,home=Family"
CAL_ALIASES = dict(kv.split("=", 1) for kv in os.environ.get("APPLE_CAL_ALIASES", "").split(",") if "=" in kv)


def _stamp(v, end=False):
    v = str(v or "").strip()
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", v):
        v += " 23:59" if end else " 00:00"
    datetime.strptime(v, "%Y-%m-%d %H:%M")
    return v


def tool_cal_create_event(args):
    cal = (args.get("calendar") or "Calendar").strip()
    cal = CAL_ALIASES.get(cal.lower(), cal)
    title = args.get("title") or ""
    if not title:
        raise ValueError("title required")
    all_day = bool(args.get("all_day"))
    start = _stamp(args.get("start"))
    if args.get("end"):
        end = _stamp(args.get("end"), end=True)
    elif all_day:
        d = datetime.strptime(start[:10], "%Y-%m-%d")
        end = (d.replace(hour=23, minute=59)).strftime("%Y-%m-%d %H:%M")
    else:
        end = datetime.fromtimestamp(datetime.strptime(start, "%Y-%m-%d %H:%M").timestamp() + 3600).strftime("%Y-%m-%d %H:%M")
    if all_day:
        start = start[:10] + " 00:00"
    alarms = ",".join(str(int(m)) for m in (args.get("alert_minutes_before") or []))
    out = _run_osa(CAL_SCRIPT, [cal, title, start, end, "1" if all_day else "0",
                                args.get("location") or "", args.get("notes") or "", alarms], timeout=60)
    lines = out.splitlines()
    warn = ""
    if len(lines) > 2 and lines[2].strip() not in ("1", ""):
        warn = "\n(note: %s calendars share this name, used the first)" % lines[2].strip()
    return "Created in calendar '%s': %s, %s to %s%s%s%s" % (
        lines[1] if len(lines) > 1 else cal, title, start, end, " (all day)" if all_day else "",
        (", alerts %s min before" % alarms) if alarms else "", warn)


CAL_SEARCH_SCRIPT = r"""
on mkdate(t)
    set d to current date
    set day of d to 1
    set year of d to (text 1 thru 4 of t) as integer
    set month of d to (text 6 thru 7 of t) as integer
    set day of d to (text 9 thru 10 of t) as integer
    set hours of d to 0
    set minutes of d to 0
    set seconds of d to 0
    return d
end mkdate

on pad(n)
    return text -2 thru -1 of ("0" & (n as text))
end pad

on fmt(d)
    return ((year of d) as text) & "-" & my pad((month of d) as integer) & "-" & my pad(day of d) & " " & my pad(hours of d) & ":" & my pad(minutes of d)
end fmt

on run argv
    set {s1, s2, calFilter} to argv
    set d1 to my mkdate(s1)
    set d2 to my mkdate(s2)
    set out to {}
    tell application "Calendar"
        repeat with c in calendars
            set cn to name of c
            if calFilter is "" or cn contains calFilter then
                try
                    set evs to (every event of c whose start date is greater than or equal to d1 and start date is less than d2)
                    repeat with e in evs
                        set loc to ""
                        try
                            set loc to location of e
                            if loc is missing value then set loc to ""
                        end try
                        set rec to ""
                        try
                            set rec to recurrence of e
                            if rec is missing value then set rec to ""
                        end try
                        set end of out to my fmt(start date of e) & tab & (summary of e) & tab & cn & tab & loc & tab & rec
                    end repeat
                end try
            end if
        end repeat
    end tell
    set AppleScript's text item delimiters to linefeed
    set t to out as text
    set AppleScript's text item delimiters to ""
    return t
end run
"""


# ---------- icalBuddy backend (reads EventKit directly, expands repeating events) ----------
# Used for reading when icalBuddy is installed (brew install ical-buddy). Falls back to the
# AppleScript code above when it is missing, or when APPLE_CAL_BACKEND=applescript.
# APPLE_CAL_EXCLUDE: comma separated calendar names to leave out of searches by default,
# e.g. "US Holidays,Birthdays,中国大陆节假日".
CAL_EXCLUDE = [c.strip() for c in os.environ.get("APPLE_CAL_EXCLUDE", "").split(",") if c.strip()]
_ICB_BULLET = "@@EV@@ "
_ICB_SEP = "\t"


def _icalbuddy_bin():
    if os.environ.get("APPLE_CAL_BACKEND", "").lower() == "applescript":
        return None
    for p in (os.environ.get("APPLE_CAL_ICALBUDDY", ""), "/opt/homebrew/bin/icalBuddy", "/usr/local/bin/icalBuddy",
              os.path.expanduser("~/.homebrew/bin/icalBuddy")):
        if p and os.path.exists(p):
            return p
    return shutil.which("icalBuddy")


def _run_icb(args, timeout=60):
    res = subprocess.run([_icalbuddy_bin()] + args, capture_output=True, text=True, timeout=timeout)
    if res.returncode != 0:
        err = (res.stderr or res.stdout).strip()
        raise RuntimeError("icalBuddy failed: %s\nIf calendars are empty or access is denied, allow calendar "
                           "access for the app running this server: System Settings > Privacy & Security > "
                           "Calendars (Full Access)." % err)
    return res.stdout


def _icb_calendars():
    """[(name, type)] from `icalBuddy calendars`."""
    cals, cur = [], None
    for line in _run_icb(["calendars"]).splitlines():
        if line.startswith("• "):
            cur = [line[2:].strip(), ""]
            cals.append(cur)
        elif cur is not None and line.strip().startswith("type:"):
            cur[1] = line.split(":", 1)[1].strip()
    return [tuple(c) for c in cals]


def _resolve_calendars(wanted, names):
    """Map a user filter (comma separated, alias or part of a name) to exact calendar names."""
    out = []
    for w in [x.strip() for x in (wanted or "").split(",") if x.strip()]:
        w = CAL_ALIASES.get(w.lower(), w)
        exact = [n for n in names if n == w]
        hits = exact or [n for n in names if w.lower() in n.lower()]
        if not hits:
            raise ValueError("No calendar matches '%s'. Calendars: %s" % (w, ", ".join(sorted(set(names)))))
        out += [h for h in hits if h not in out]
    return out


_DT_RE = re.compile(r"(\d{4}-\d{2}-\d{2})(?: at (\d{2}:\d{2}))?")


def _parse_icb_events(text):
    """Parse output of icalBuddy run with -sc -nc -npn -b _ICB_BULLET -ps _ICB_SEP.
    Returns dicts: start 'YYYY-MM-DD[ HH:MM]', when (raw), title, calendar, location."""
    rows, cal = [], ""
    lines = text.splitlines()
    for i, line in enumerate(lines):
        if line.startswith(_ICB_BULLET):
            parts = line[len(_ICB_BULLET):].split(_ICB_SEP)
            title = parts[0].strip()
            when = parts[1].strip() if len(parts) > 1 else ""
            loc = _ICB_SEP.join(parts[2:]).strip() if len(parts) > 2 else ""
            m = _DT_RE.search(when)
            start = (m.group(1) + (" " + m.group(2) if m.group(2) else "")) if m else when
            rows.append({"start": start, "when": when, "title": title, "calendar": cal, "location": loc})
        elif line.strip() and i + 1 < len(lines) and set(lines[i + 1].strip()) == {"-"}:
            cal = line.strip().rstrip(":")
    return rows


def _icb_search(start, end, calendar):
    names = [n for n, _ in _icb_calendars()]
    args = ["-sc", "-nc", "-npn", "-nrd", "-b", _ICB_BULLET, "-ps", "|" + _ICB_SEP + "|",
            "-df", "%Y-%m-%d", "-tf", "%H:%M", "-iep", "title,datetime,location", "-po", "title,datetime,location"]
    if calendar:
        args += ["-ic", ",".join(_resolve_calendars(calendar, names))]
    elif CAL_EXCLUDE:
        args += ["-ec", ",".join(CAL_EXCLUDE)]
    # Our end date is exclusive and icalBuddy's range is inclusive, so stop at 23:59:59 of the day before end.
    d1 = datetime.strptime(start, "%Y-%m-%d").astimezone()
    d2 = datetime.fromtimestamp(datetime.strptime(end, "%Y-%m-%d").timestamp() - 1).astimezone()
    args += ["eventsFrom:%s" % d1.strftime("%Y-%m-%d %H:%M:%S %z"), "to:%s" % d2.strftime("%Y-%m-%d %H:%M:%S %z")]
    return _parse_icb_events(_run_icb(args))


def tool_cal_search_events(args):
    start = (args.get("start") or datetime.now().strftime("%Y-%m-%d"))[:10]
    end = (args.get("end") or "")[:10]
    if not end:
        end = datetime.fromtimestamp(time.time() + 30 * 86400).strftime("%Y-%m-%d")
    if _icalbuddy_bin():
        rows = _icb_search(start, end, args.get("calendar") or "")
        q = [w.lower() for w in (args.get("query") or "").split() if w]
        if q:
            rows = [r for r in rows if any(w in " ".join(r.values()).lower() for w in q)]
        rows.sort(key=lambda r: r["start"])
        lim = int(args.get("limit") or 300)
        lines = ["%s | %s | %s%s" % (r["when"], r["title"], r["calendar"], (" | " + r["location"]) if r["location"] else "")
                 for r in rows[:lim]]
        head = "%d event(s) from %s to %s (end exclusive)%s. Format: when | title | calendar | location" % (
            len(rows), start, end, " (showing %d)" % lim if len(rows) > lim else "")
        if CAL_EXCLUDE and not args.get("calendar"):
            head += "\nExcluded by default: " + ", ".join(CAL_EXCLUDE)
        return head + "\n" + "\n".join(lines)
    out = _run_osa(CAL_SEARCH_SCRIPT, [start, end, args.get("calendar") or ""], timeout=170)
    rows = [l.split("\t") for l in out.splitlines() if l.strip()]
    q = [w.lower() for w in (args.get("query") or "").split() if w]
    if q:
        rows = [r for r in rows if any(w in (" ".join(r)).lower() for w in q)]
    rows.sort(key=lambda r: r[0])
    lim = int(args.get("limit") or 300)
    lines = ["%s | %s | %s%s%s" % (r[0], r[1], r[2], (" | " + r[3]) if len(r) > 3 and r[3] else "",
                                   " | repeats" if len(r) > 4 and r[4] else "") for r in rows[:lim]]
    head = "%d event(s) starting %s to %s%s. Format: start | title | calendar | location" % (
        len(rows), start, end, " (showing %d)" % lim if len(rows) > lim else "")
    note = "\nNote: repeating events show only if their first occurrence falls in the range."
    return head + "\n" + "\n".join(lines) + note


def tool_cal_list_calendars(args):
    if _icalbuddy_bin():
        cals = _icb_calendars()
        names = [n for n, _ in cals]
        lines = ["%s%s%s" % (n, (" (%s)" % t) if t else "",
                             " [same name as another calendar]" if names.count(n) > 1 else "") for n, t in cals]
        if CAL_EXCLUDE:
            lines.append("Excluded from searches by default: " + ", ".join(CAL_EXCLUDE))
        return "\n".join(lines)
    return _run_osa(CAL_LIST_SCRIPT, [], timeout=60)


GETNOTE_READONLY = {
    ("notes",), ("note",), ("note", "transcript"), ("note", "todos"), ("note", "timeline"),
    ("note", "original"), ("note", "chapters"), ("note", "attachments"), ("note", "quick-note"),
    ("search",), ("kbs",), ("kb",), ("kbs-sub",), ("doctor",), ("quota",), ("references",),
}


def _getnote_bin():
    for p in ("/opt/homebrew/bin/getnote", "/usr/local/bin/getnote", os.path.expanduser("~/.npm-global/bin/getnote")):
        if os.path.exists(p):
            return p
    found = shutil.which("getnote")
    if found:
        return found
    raise RuntimeError("getnote CLI not found. Run: npm install -g @getnote/cli@latest && getnote setup")


def tool_getnote(args):
    argv = [str(a) for a in (args.get("args") or [])]
    if not argv:
        raise ValueError("Give args, e.g. ['notes','--limit','5'] or ['note','transcript','<id>']")
    head2 = tuple(argv[:2]) if len(argv) > 1 and not argv[1].isdigit() and not argv[1].startswith("-") else tuple(argv[:1])
    if head2 not in GETNOTE_READONLY:
        raise ValueError("Only read commands are allowed: " + ", ".join(" ".join(k) for k in sorted(GETNOTE_READONLY)))
    bad = {"delete", "update", "share", "save", "create", "add", "remove", "tag", "logout", "login"}
    if any(a in bad for a in argv):
        raise ValueError("Write commands are not allowed through this tool")
    exe = _getnote_bin()
    env = dict(os.environ)
    env["PATH"] = os.path.dirname(exe) + ":/opt/homebrew/bin:/usr/local/bin:/usr/bin:/bin"
    res = subprocess.run([exe] + argv, capture_output=True, text=True, timeout=120, env=env)
    out = (res.stdout or "") + (("\n[stderr] " + res.stderr.strip()) if res.returncode != 0 and res.stderr else "")
    limit = int(args.get("max_chars") or 40000)
    if len(out) > limit:
        out = out[:limit] + "\n[...truncated, %d more chars]" % (len(out) - limit)
    return out or "(no output)"


SEND_SCRIPT = r"""
on run argv
    set did to (item 1 of argv) as integer
    tell application "Mail"
        set m to first outgoing message whose id is did
        set subj to subject of m
        set rc to {}
        repeat with r in to recipients of m
            set end of rc to address of r
        end repeat
        repeat with r in cc recipients of m
            set end of rc to address of r
        end repeat
        if (count of rc) is 0 then error "Draft has no recipients"
        send m
        set AppleScript's text item delimiters to ", "
        set t to rc as text
        set AppleScript's text item delimiters to ""
        return subj & linefeed & t
    end tell
end run
"""


def tool_mail_send(args):
    did = args.get("draft_id")
    if did is None or not str(did).strip().isdigit():
        raise ValueError("Give the numeric draft_id returned by mail_draft")
    try:
        out = _run_osa(SEND_SCRIPT, [str(did).strip()], timeout=120)
    except RuntimeError as e:
        if "Can" in str(e) and "get" in str(e):
            raise RuntimeError("That draft window is no longer open in Mail (closed or already sent). "
                               "Make a new draft with mail_draft.")
        raise
    subj, _, rcpt = out.partition("\n")
    return "Sent (as currently shown in the Mail window, including any edits the user made).\nSubject: %s\nTo/Cc: %s" % (subj, rcpt)


TOOLS = [
    {
        "name": "mail_search",
        "description": (
            "Search Apple Mail on this Mac (all accounts, all synced history, fast index). "
            "Returns compact lines '#id | date | from | subject | mailbox' plus a short preview. "
            "Keyword 'query' matches subject, sender and preview; set fulltext=true to also search "
            "message bodies via Spotlight. Combine with sender/recipient/participant/mailbox/date "
            "filters. Page with offset. Then use mail_read or mail_thread on the ids."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "query": {"type": "string", "description": "Keywords, all must match (AND)"},
                "fulltext": {"type": "boolean", "description": "Also match message bodies via Spotlight"},
                "sender": {"type": "string", "description": "Part of sender name or address"},
                "recipient": {"type": "string", "description": "Part of a To/Cc/Bcc name or address"},
                "participant": {"type": "string", "description": "Sender OR recipient matches (whole correspondence with someone)"},
                "mailbox": {"type": "string", "description": "Part of mailbox name, e.g. 'Inbox', 'Sent', 'Archive'"},
                "account": {"type": "string", "description": "Part of the account's email address, e.g. 'example.edu' or 'gmail'"},
                "since": {"type": "string", "description": "YYYY-MM-DD, 'YYYY-MM-DD HH:MM', or relative: 30m, 1h, 3d, 2w"},
                "until": {"type": "string", "description": "Same formats as since; a bare date is inclusive"},
                "received_only": {"type": "boolean", "description": "Only mail received: skip Sent, Drafts, Outbox, Trash, Junk"},
                "unread_only": {"type": "boolean"},
                "flagged_only": {"type": "boolean"},
                "flag": {"type": "string", "description": "Only messages with this flag: a flag name (see mail_mailboxes) or color"},
                "oldest_first": {"type": "boolean"},
                "include_deleted": {"type": "boolean"},
                "snippet_chars": {"type": "integer", "description": "Preview length per result, 0 to hide (default 120)"},
                "limit": {"type": "integer", "description": "Default 25, max 200"},
                "offset": {"type": "integer"},
            },
        },
        "fn": tool_mail_search,
    },
    {
        "name": "mail_read",
        "description": ("Read up to 10 messages by id: headers, attachment list and plain-text body. "
                        "Quoted earlier replies are stripped by default to save tokens."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "ids": {"type": "array", "items": {"type": "integer"}},
                "max_chars": {"type": "integer", "description": "Body cap per message, default 6000"},
                "strip_quoted": {"type": "boolean", "description": "Default true"},
            },
            "required": ["ids"],
        },
        "fn": tool_mail_read,
    },
    {
        "name": "mail_thread",
        "description": "List every message in the same conversation as a given id (all mailboxes, incl. Sent), oldest first.",
        "inputSchema": {
            "type": "object",
            "properties": {"id": {"type": "integer"}, "limit": {"type": "integer"},
                           "snippet_chars": {"type": "integer"}},
            "required": ["id"],
        },
        "fn": tool_mail_thread,
    },
    {
        "name": "mail_mailboxes",
        "description": "List accounts and mailboxes with message counts.",
        "inputSchema": {"type": "object", "properties": {}},
        "fn": tool_mail_mailboxes,
    },
    {
        "name": "mail_save_attachment",
        "description": "Save a message's attachment(s) to ~/Downloads/Claude-Mail (or dest_dir). Omit index to save all.",
        "inputSchema": {
            "type": "object",
            "properties": {"id": {"type": "integer"}, "index": {"type": "integer"},
                           "dest_dir": {"type": "string"}},
            "required": ["id"],
        },
        "fn": tool_mail_save_attachment,
    },
    {
        "name": "mail_draft",
        "description": ("Open a draft in Apple Mail for the user to review. NEVER sends. "
                        "Write the body in English by default (the user's mail is mostly English); "
                        "when replying, match the language of the original message. "
                        "With reply_to_id it fills To (the original sender or Reply-To), Subject 'Re: ...', "
                        "sends from the account that received it, and quotes the original below 'body'. "
                        "reply_all adds the other To/Cc people. Extra to/cc are added on top."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "to": {"type": "array", "items": {"type": "string"}},
                "cc": {"type": "array", "items": {"type": "string"}},
                "subject": {"type": "string"},
                "body": {"type": "string"},
                "reply_to_id": {"type": "integer"},
                "reply_all": {"type": "boolean"},
                "plain_text": {"type": "boolean", "description": "Replies only: skip Mail's formatted Reply and build a plain-text reply"},
            },
            "required": ["body"],
        },
        "fn": tool_mail_draft,
    },
    {
        "name": "mail_action",
        "description": ("Change messages in Apple Mail by id: mark_read, mark_unread, flag (with 'flag' = one of "
                        "the user's flag names or a color, see mail_mailboxes), unflag, archive (to the account's "
                        "Archive), delete (to Trash), junk (mark as junk, move to Junk), not_junk (back to Inbox), "
                        "move (to_mailbox). Only do this when the user asked for it."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "ids": {"type": "array", "items": {"type": "integer"}},
                "action": {"type": "string", "enum": list(ACTIONS)},
                "to_mailbox": {"type": "string", "description": "For action=move: mailbox name in the same account"},
                "flag": {"type": "string", "description": "For action=flag: flag name (e.g. Travel) or color (e.g. yellow)"},
            },
            "required": ["ids", "action"],
        },
        "fn": tool_mail_action,
    },
    {
        "name": "mail_remind",
        "description": ("'Remind me about this email': creates an Apple Reminders item with the subject, sender and a "
                        "link that opens the message in Mail. when: relative (30m, 1h, 2d) or 'YYYY-MM-DD HH:MM'. "
                        "Optionally also mark_read or archive the message."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "ids": {"type": "array", "items": {"type": "integer"}},
                "when": {"type": "string", "description": "30m, 1h, 3d, or YYYY-MM-DD HH:MM (local time). Default 1h"},
                "title": {"type": "string", "description": "Reminder title, default 'Email: <subject> (<sender>)'"},
                "note": {"type": "string"},
                "list": {"type": "string", "description": "Reminders list name, default list if omitted"},
                "mark_read": {"type": "boolean"},
                "archive": {"type": "boolean"},
            },
            "required": ["ids"],
        },
        "fn": tool_mail_remind,
    },
    {
        "name": "cal_create_event",
        "description": ("Create an event in Apple Calendar on the user's Mac. Only call after the user has confirmed "
                        "the calendar, title and time: shared work calendars are visible to colleagues. "
                        "calendar: calendar name (or an alias set in "
                        "APPLE_CAL_ALIASES). start/end: 'YYYY-MM-DD HH:MM' local time "
                        "(end defaults to 1 hour later). alert_minutes_before: list, e.g. [4320] for 3 days."),
        "inputSchema": {
            "type": "object",
            "properties": {
                "calendar": {"type": "string"},
                "title": {"type": "string"},
                "start": {"type": "string"},
                "end": {"type": "string"},
                "all_day": {"type": "boolean"},
                "location": {"type": "string"},
                "notes": {"type": "string"},
                "alert_minutes_before": {"type": "array", "items": {"type": "integer"}},
            },
            "required": ["title", "start"],
        },
        "fn": tool_cal_create_event,
    },
    {
        "name": "cal_search_events",
        "description": ("Search Apple Calendar on the user's Mac, repeating events included (via icalBuddy when "
                        "installed). start/end: YYYY-MM-DD (end exclusive, default 30 days). "
                        "query: words, any must match title, calendar or location. calendar: part of a calendar "
                        "name, an alias, or several separated by commas."),
        "inputSchema": {"type": "object", "properties": {
            "start": {"type": "string"}, "end": {"type": "string"}, "query": {"type": "string"},
            "calendar": {"type": "string"}, "limit": {"type": "integer"}}},
        "fn": tool_cal_search_events,
    },
    {
        "name": "cal_list_calendars",
        "description": "List the names of calendars in Apple Calendar on the user's Mac.",
        "inputSchema": {"type": "object", "properties": {}},
        "fn": tool_cal_list_calendars,
    },
    {
        "name": "mail_send",
        "description": ("Send a draft opened by mail_draft, exactly as it now appears in the Mail window "
                        "(including edits the user made there). ONLY call after the user has reviewed the "
                        "draft and explicitly said to send it."),
        "inputSchema": {
            "type": "object",
            "properties": {"draft_id": {"type": "string", "description": "draft_id from mail_draft"}},
            "required": ["draft_id"],
        },
        "fn": tool_mail_send,
    },
    {
        "name": "getnote",
        "description": ("Read the user's Get笔记 (Dedao brain) notes through the local getnote CLI. Read only. "
                        "args examples: ['notes','--limit','5'], ['note','<id>','--field','content'], "
                        "['note','transcript','<id>'], ['note','todos','<id>'], ['search','<query>'], ['kbs']."),
        "inputSchema": {"type": "object", "properties": {
            "args": {"type": "array", "items": {"type": "string"}},
            "max_chars": {"type": "integer"}}, "required": ["args"]},
        "fn": tool_getnote,
    },
    {
        "name": "mail_status",
        "description": "Diagnostics: where Mail data is, how many messages are indexed, date range.",
        "inputSchema": {"type": "object", "properties": {}},
        "fn": tool_mail_status,
    },
]
TOOL_MAP = {t["name"]: t for t in TOOLS}


