"""HR Hunter: local AI outreach.

Data model (SQLite, data/hrhunter.db):
  persons   -> the candidate (resume, contact details, strengths)
  campaigns -> one job area per person: job title x location ("AI Engineer · Dubai")
  leads     -> named HR / hiring people found for a campaign (unique per person, so nobody is emailed twice)
  runs      -> every hunt / send job with status, counts, timings and errors
  events    -> full activity log of every run (survives restarts)
Hunting and sending use `claude -p` (web search + the Gmail connector); agents run in parallel.
"""
import atexit
import hashlib
import hmac
import ipaddress
import json
import os
import re
import secrets
import shutil
import signal
import sqlite3
import subprocess
import threading
import time
import uuid
import zlib
from contextlib import closing
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, request, send_file, send_from_directory
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parent
DATA = ROOT / "data"
RESUMES = DATA / "resumes"
RESUMES.mkdir(parents=True, exist_ok=True)
DB = DATA / "hrhunter.db"
XLSX = DATA / "outreach.xlsx"
PORT = int(os.getenv("PORT", 7777))
CLAUDE = shutil.which("claude") or str(Path.home() / ".local/bin/claude")
MODEL = os.getenv("HUNT_MODEL", "sonnet")             # faster + lighter on usage limits than opus
AGENT_SIZE = 5                                        # contacts per hunting agent
MAX_AGENTS_PER_RUN = 8
MAX_ROUNDS = 12                                       # keep topping up until the target is hit
MIN_AGENTS = 3                                        # agents per round, even for small targets (diversity finds more)
HUNT_MAX_MIN = int(os.getenv("HUNT_MAX_MIN", 30))     # hard time limit per hunt
OVERSHOOT = 1.5                                       # agents aim higher; all stop the moment the target is hit
AGENT_TIMEOUT = int(os.getenv("AGENT_TIMEOUT", 900))  # seconds before a stuck agent is killed
AGENT_SLOTS = threading.BoundedSemaphore(int(os.getenv("MAX_PARALLEL_AGENTS", 10)))  # across all campaigns
SEND_BATCH = int(os.getenv("SEND_BATCH", 10))         # emails per claude call, sent in parallel
SEND_GAP = int(os.getenv("SEND_GAP", 10))             # seconds between batches
MAX_PER_SEND = int(os.getenv("MAX_PER_SEND", 150))
SEND_LOCK = threading.Lock()                          # one Gmail send job at a time
EMAIL_RE = re.compile(r"^[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}$")
FOCUSES = ["tech companies, startups and scale-ups", "large enterprises and multinationals",
           "AI/data-focused product companies and labs", "finance, fintech and banking",
           "e-commerce, retail, travel and logistics", "healthcare, energy, telecom and government-linked companies",
           "public hiring posts by in-house recruiters and hiring managers", "IT services and consulting firms (direct employers)"]
PERSON_FIELDS = ("name", "email", "phone", "linkedin", "portfolio", "current_location", "experience", "headline",
                 "about", "skills", "achievements")
CAMPAIGN_FIELDS = ("title", "location", "notes")

app = Flask(__name__, static_folder=str(ROOT / "static"))


class Missing(Exception):
    pass


def now():
    return datetime.now().strftime("%Y-%m-%d %H:%M:%S")


# ======================= database =======================
SCHEMA = """
create table if not exists persons(
  id text primary key, name text, email text, phone text, linkedin text, portfolio text, current_location text,
  experience text, headline text, about text, skills text, achievements text, resume_path text, created text, updated text);
create table if not exists campaigns(
  id text primary key, person_id text not null references persons(id) on delete cascade, title text, location text,
  notes text, default_count integer default 10, created text, updated text);
create table if not exists leads(
  id integer primary key, person_id text not null, campaign_id text, run_id text, company text, contact_name text,
  contact_title text, email text, country text, city text, source_url text, subject text, body text, status text,
  error text, message_id text, found_at text, sent_at text, unique(person_id, email));
create table if not exists runs(
  id text primary key, person_id text, campaign_id text, kind text, status text, requested integer,
  result integer default 0, started_at text, ended_at text, error text);
create table if not exists events(id integer primary key, run_id text, campaign_id text, ts text, level text, msg text);
create index if not exists ix_leads_c on leads(campaign_id);
create index if not exists ix_events_c on events(campaign_id, id);
create index if not exists ix_runs_c on runs(campaign_id, started_at);
"""


def db():
    c = sqlite3.connect(DB, timeout=30, isolation_level=None)
    c.row_factory = sqlite3.Row
    c.execute("pragma foreign_keys=on")
    return c


def q(sql, args=()):
    with closing(db()) as c:
        return [dict(r) for r in c.execute(sql, args).fetchall()]


def q1(sql, args=()):
    r = q(sql, args)
    return r[0] if r else None


def x(sql, args=()):
    with closing(db()) as c:
        return c.execute(sql, args).lastrowid


def init_db():
    with closing(db()) as c:
        c.execute("pragma journal_mode=wal")
        c.executescript(SCHEMA)
    if "note" not in {r["name"] for r in q("pragma table_info(leads)")}:
        x("alter table leads add column note text")
    x("update runs set status='interrupted', ended_at=?, error='server restarted' where status='running'", (now(),))


def migrate_legacy():
    """One-time import of the old JSON profiles + outreach.db into the person -> job area tree."""
    old_db, old_dir = DATA / "outreach.db", DATA / "profiles"
    if not old_dir.exists() or q1("select id from persons limit 1"):
        return
    profiles = sorted((json.loads(f.read_text()) for f in old_dir.glob("*.json")), key=lambda p: p.get("created", ""))
    people = {}
    for p in profiles:  # same name + email = same person
        key = ((p.get("name") or "").strip().lower(), (p.get("email") or "").strip().lower())
        people.setdefault(key, []).append(p)
    for group in people.values():
        latest = group[-1]
        pid = uuid.uuid4().hex[:10]
        resume = ""
        for p in reversed(group):
            src = Path(p.get("resume_path") or "")
            if src.is_file():
                dest = RESUMES / f"{pid}_{src.name.split('_', 1)[-1]}"
                shutil.copy(src, dest)
                resume = str(dest)
                break
        vals = [str(latest.get(k) or "") for k in PERSON_FIELDS]
        x(f"insert into persons(id,{','.join(PERSON_FIELDS)},resume_path,created,updated) values(?{',?' * len(PERSON_FIELDS)},?,?,?)",
          (pid, *vals, resume, group[0].get("created") or now(), now()))
        for p in group:
            locs = split_locations(p.get("locations")) if (p.get("locations") or "").strip() else [""]
            for i, loc in enumerate(locs):
                cid = p["id"] if i == 0 else uuid.uuid4().hex[:10]  # first job area keeps the old id so leads map 1:1
                x("insert or ignore into campaigns(id,person_id,title,location,notes,default_count,created,updated) values(?,?,?,?,?,?,?,?)",
                  (cid, pid, p.get("intent") or "", loc, p.get("looking") or "", int(p.get("count") or 10), p.get("created") or now(), now()))
            if old_db.exists():
                with closing(sqlite3.connect(old_db)) as oc:
                    oc.row_factory = sqlite3.Row
                    for r in oc.execute("select * from outreach where profile_id=?", (p["id"],)):
                        x("""insert or ignore into leads(person_id,campaign_id,company,contact_name,contact_title,email,country,city,
                             source_url,subject,body,status,error,found_at,sent_at) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                          (pid, p["id"], r["company"], r["contact_name"], r["contact_title"], r["email"], r["country"], r["city"],
                           r["source_url"], r["subject"], r["body"], r["status"], r["error"], r["found_at"], r["sent_at"]))
    old_dir.rename(DATA / "profiles_migrated")
    if old_db.exists():
        old_db.rename(DATA / "outreach_legacy.db")
    print(f"migrated {len(profiles)} legacy profiles into {len(people)} person(s)")


# ======================= helpers =======================
def split_locations(text):
    parts = [s.strip() for s in re.split(r",|\+|/|&|;|\band\b|\bor\b", text or "", flags=re.I) if s.strip()]
    return parts[:6] or ["anywhere"]


def campaign_name(c):
    return " · ".join(s for s in ((c.get("title") or "Untitled role").strip(), (c.get("location") or "").strip()) if s)


def ev(run_id, cid, msg, level="info"):
    x("insert into events(run_id,campaign_id,ts,level,msg) values(?,?,?,?,?)", (run_id, cid, now(), level, msg))


def pdf_links(path):
    try:
        raw = Path(path).read_bytes()
    except OSError:
        return []
    chunks = [raw]
    for st in re.findall(rb"stream\r?\n(.*?)\r?\nendstream", raw, re.S):  # links often sit in compressed streams
        try:
            chunks.append(zlib.decompress(st))
        except zlib.error:
            pass
    links = {m.decode("latin-1").strip() for c in chunks for m in re.findall(rb"/URI\s*\((.*?)\)", c)}
    return sorted(link for link in links if link.startswith("http"))[:10]


def save_resume(pid, f):
    dest = RESUMES / f"{pid}_{re.sub(r'[^A-Za-z0-9._-]', '_', f.filename or 'resume.pdf')}"
    for old in RESUMES.glob(f"{pid}_*"):
        old.unlink()
    f.save(dest)
    return str(dest)


# ---- child process management: every claude process is tracked and killed on cancel / shutdown ----
PROCS = set()
PROCS_LOCK = threading.Lock()


def kill(proc):
    if proc.poll() is None:
        try:
            os.killpg(proc.pid, signal.SIGTERM)
        except (ProcessLookupError, PermissionError):
            pass


@atexit.register
def kill_all():
    with PROCS_LOCK:
        for p in list(PROCS):
            kill(p)


signal.signal(signal.SIGTERM, lambda *_: (kill_all(), os._exit(0)))


def claude_stream(prompt, tools, ctx, on_part):
    """Run `claude -p` streaming JSON. Calls on_part(part) for each message part. Returns (ok, error_text)."""
    cmd = [CLAUDE, "-p", prompt, "--model", MODEL, "--output-format", "stream-json", "--verbose",
           "--allowedTools", *tools, "--disallowedTools", "Agent", "Task"]
    proc = subprocess.Popen(cmd, cwd=ROOT, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True, start_new_session=True)
    with PROCS_LOCK:
        PROCS.add(proc)
    ctx["procs"].add(proc)
    timer = threading.Timer(AGENT_TIMEOUT, kill, (proc,))
    timer.start()
    err, final = None, None
    try:
        for line in proc.stdout:
            try:
                e = json.loads(line)
            except ValueError:
                if line.strip():
                    err = line.strip()[:200]
                continue
            msg = e.get("message")
            if isinstance(msg, dict):
                for part in msg.get("content") or []:
                    if isinstance(part, dict):
                        on_part(part)
            if e.get("type") == "result":
                final = e
        proc.wait()
    finally:
        timer.cancel()
        with PROCS_LOCK:
            PROCS.discard(proc)
        ctx["procs"].discard(proc)
    if ctx["cancel"].is_set():
        return False, "cancelled"
    if final is None:
        return False, err or ("stopped" if proc.returncode else "no result from claude")
    text = final.get("result") or ""
    if final.get("is_error") or re.search(r"hit your .*limit|rate limit|usage limit", text, re.I):
        return False, text.strip()[:240] or "claude error"
    on_part({"type": "text", "text": text})  # final answer may repeat leads; duplicates are ignored
    return True, text


# ======================= jobs =======================
ACTIVE = {}  # campaign_id -> {"run_id", "kind", "cancel": Event, "procs": set}
ACTIVE_LOCK = threading.Lock()


def start_job(camp, kind, target=None, ids=None):
    with ACTIVE_LOCK:
        if camp["id"] in ACTIVE:
            return None
        run_id = uuid.uuid4().hex[:12]
        ctx = {"run_id": run_id, "kind": kind, "cancel": threading.Event(), "procs": set()}
        ACTIVE[camp["id"]] = ctx
    x("insert into runs(id,person_id,campaign_id,kind,status,requested,started_at) values(?,?,?,?,?,?,?)",
      (run_id, camp["person_id"], camp["id"], kind, "running", len(ids) if kind == "send" else target, now()))

    def wrapper():
        status, error, result = "done", None, 0
        try:
            result, error = hunt_job(ctx, camp, target) if kind == "hunt" else send_job(ctx, camp, ids)
            if ctx["cancel"].is_set():
                status = "cancelled"
            elif error and not result:
                status = "error"
        except Exception as e:  # noqa
            status, error = "error", f"{type(e).__name__}: {e}"
            ev(run_id, camp["id"], f"crashed: {error}", "error")
        finally:
            x("update runs set status=?, result=?, ended_at=?, error=? where id=?", (status, result, now(), error, run_id))
            with ACTIVE_LOCK:
                ACTIVE.pop(camp["id"], None)
            build_excel()

    threading.Thread(target=wrapper, daemon=True).start()
    return run_id


# ---------- hunting ----------
HUNT_PROMPT = """You are a fast, sharp recruiter-researcher working for ONE candidate.

CANDIDATE (json):
{person}

TARGET JOB: {title}
EXTRA NOTES: {notes}
RESUME: {resume}

TASK: Find {count} REAL, NAMED INDIVIDUALS with their own work email who hire for the company they work at
(in-house recruiter, talent acquisition partner, HR manager, engineering/AI hiring manager, or founder/CTO at a startup)
at reputable DIRECT employers likely to hire this candidate as "{title}" in: {location}.
FOCUS on: {focus}.
Keep going until you have {count}. Do not give up early: if one source dries up, switch source type.
Sources that work: public LinkedIn posts by in-house recruiters/hiring managers ("we're hiring ... email me at"),
job ads that name the contact person with their email (Germany: "Ansprechpartner/in"), company team/people/about pages,
startup job pages (Ashby, Greenhouse, Lever, Workable, Personio, join.com) that name the hiring manager with email,
Hacker News "Who is hiring" comments by founders/CTOs, meetup / conference organiser pages of company employees.

SPEED RULES
- Emails usually show up right in WebSearch result snippets. Search first, fetch rarely.
- Good queries: in-house recruiter / hiring-manager posts ("we're hiring" <role> {location} "email me" OR "reach out"),
  job ads naming a contact person + email ("contact person" OR "Ansprechpartner" OR "your contact"),
  "<company> talent acquisition {location} email", team/about/press pages listing a named recruiter or founder email.
- WebFetch a page ONLY to confirm an email you already saw in a snippet. Never fetch the same URL twice.
  Never crawl homepages hoping to find an email. Budget: max {searches} searches and {fetches} fetches.
- Do not use sub-agents.

TRUST RULES
- Only include an email you literally SAW on a public page. Put that page in source_url.
- Prefer sources from the last 6 months. In "note" give the role they hire for and the post date, in under 15 words.
- NEVER guess or pattern-generate emails.
- INDIVIDUALS ONLY: a person's own mailbox with their real full name in contact_name.
  REJECT shared mailboxes: careers@, jobs@, hr@, recruiting@, talent@, karriere@, bewerbung@, info@, hello@, etc.
- DIRECT EMPLOYERS ONLY: REJECT recruitment/staffing/headhunting agencies, RPO firms, body-shops, job boards, freelancers.
- Company-domain emails only (no gmail/yahoo/outlook/hotmail). Reputable real employers only.
- Skip these already-known emails: {exclude}

PITCH per contact, written AS the candidate TO THAT PERSON, opening "Hi <first name>,".
Subject under 8 words, specific. Body max 120 words: a specific hook about THIS company, 2 proof points with numbers
from the candidate's achievements, ask for a 15-minute call this week, mention the resume is attached, sign off with
name, phone, email and LinkedIn URL (skip empty ones). Professional, confident, human. No cliches, emojis or slang.

OUTPUT: the MOMENT you confirm each contact, print it on its own line as single-line JSON prefixed with LEAD:
LEAD: {{"company":"","contact_name":"Full Name","contact_title":"","email":"","country":"","city":"","source_url":"","note":"","is_agency":false,"subject":"","body":""}}
Do not wait until the end. Finish with the line DONE.
"""

GENERIC = set("""careers career jobs job hr humanresources recruiting recruitment recruiter recruiters talent talents
karriere bewerbung bewerbungen personal people team info hello contact kontakt office admin support sales apply application
applications cv resume hiring hire join work vacancy vacancies opportunities staffing service mail noreply no-reply
enquiries inquiries general emploi empleo lavoro""".split())
FREEMAIL = {"gmail.com", "googlemail.com", "yahoo.com", "outlook.com", "hotmail.com", "live.com", "icloud.com",
            "aol.com", "proton.me", "protonmail.com", "gmx.de", "gmx.net", "web.de", "mail.com", "yandex.com"}
AGENCY_RE = re.compile(r"recruit|staffing|headhunt|personalberatung|personaldienst|personalvermittlung|zeitarbeit|"
                       r"placement|manpower|executive search|talent (solutions|partners|agency)|hiring solutions|"
                       r"job ?board|jobs? portal|\bhr consult|agency", re.I)


def reject_reason(L):
    """Hard filter: named individuals at direct employers only."""
    email = (L.get("email") or "").strip().lower()
    local, _, domain = email.partition("@")
    name = (L.get("contact_name") or "").strip()
    if not EMAIL_RE.match(email):
        return "invalid email"
    if not str(L.get("source_url") or "").startswith("http"):
        return "no source page"
    if L.get("is_agency") is True or AGENCY_RE.search(f"{L.get('company', '')} {domain}"):
        return "agency"
    if domain in FREEMAIL:
        return "free-mail address"
    if any(t in GENERIC for t in re.split(r"[._+\-0-9]+", local) if t):
        return "shared mailbox"
    if len(name.split()) < 2 or re.search(r"\b(team|department|hr|recruiting|talent)\b", name, re.I):
        return "no named person"
    return None


def hunt_job(ctx, camp, target):
    person = q1("select * from persons where id=?", (camp["person_id"],))
    run_id, cid = ctx["run_id"], camp["id"]
    seen = {r["email"].lower() for r in q("select email from leads where person_id=?", (person["id"],))}
    state = {"found": 0, "fatal": None}
    lock = threading.Lock()
    locs = split_locations(camp["location"])
    fi, empty, deadline = 0, 0, time.time() + HUNT_MAX_MIN * 60
    ev(run_id, cid, f"hunt started: {target} contacts for {campaign_name(camp)}")
    for rnd in range(MAX_ROUNDS):
        need = target - state["found"]
        if need <= 0 or ctx["cancel"].is_set() or state["fatal"]:
            break
        if time.time() > deadline:
            ev(run_id, cid, f"time limit of {HUNT_MAX_MIN} min reached", "warn")
            break
        aim = int(need * OVERSHOOT) + 1
        k = max(max(1, -(-MIN_AGENTS // len(locs))), min(-(-aim // (AGENT_SIZE * len(locs))), MAX_AGENTS_PER_RUN // len(locs)))
        each = max(2, -(-aim // (k * len(locs))))
        tasks = []
        for loc in locs:
            for _ in range(k):
                tasks.append((loc, FOCUSES[fi % len(FOCUSES)], each))
                fi += 1
        before = state["found"]
        ev(run_id, cid, f"round {rnd + 1}: {len(tasks)} agents in parallel for {need} more contacts")
        threads = [threading.Thread(target=hunt_agent, args=(ctx, camp, person, loc, focus, n, target, seen, state, lock), daemon=True)
                   for loc, focus, n in tasks]
        for t in threads:
            t.start()
        for t in threads:
            t.join()
        if ctx["cancel"].is_set():
            break
        empty = empty + 1 if state["found"] == before else 0
        if empty >= 2:
            ev(run_id, cid, "two rounds in a row found nothing new, stopping", "warn")
            break
        if state["found"] < target:
            ev(run_id, cid, f"{state['found']}/{target} so far, next round with new company types and sources")
    if state["fatal"]:
        ev(run_id, cid, f"stopped: {state['fatal']}", "error")
    msg = "cancelled" if ctx["cancel"].is_set() else f"done: {state['found']}/{target} contacts found"
    ev(run_id, cid, msg, "ok" if state["found"] >= target else "warn")
    return state["found"], state["fatal"]


def hunt_agent(ctx, camp, person, location, focus, count, target, seen, state, lock):
    run_id, cid = ctx["run_id"], camp["id"]
    tag = f"{location[:16]} · {focus.split(',')[0].split(' ')[0]}"
    while not AGENT_SLOTS.acquire(timeout=1):
        if ctx["cancel"].is_set():
            return
    try:
        if ctx["cancel"].is_set() or state["found"] >= target:
            return
        resume = person.get("resume_path") or ""
        prompt = HUNT_PROMPT.format(
            person=json.dumps({k: person.get(k) for k in PERSON_FIELDS}, indent=1), title=camp["title"],
            notes=camp.get("notes") or "none", location=location, focus=focus, count=count,
            resume=f"file at {resume} (read it with the Read tool if useful)" if resume else "not provided",
            searches=max(25, count * 6), fetches=max(15, count * 4), exclude=", ".join(sorted(seen)) or "none")

        def accept(L):
            email = (L.get("email") or "").strip().lower()
            with lock:
                if state["found"] >= target or email in seen:
                    return
                seen.add(email)
                why = reject_reason(L)
                if not why:
                    try:
                        x("""insert into leads(person_id,campaign_id,run_id,company,contact_name,contact_title,email,country,city,
                             source_url,note,subject,body,status,found_at) values(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                          (person["id"], cid, run_id, L.get("company"), L.get("contact_name"), L.get("contact_title"), email,
                           L.get("country"), L.get("city"), L.get("source_url"), L.get("note"), L.get("subject"), L.get("body"), "found", now()))
                    except sqlite3.IntegrityError:
                        why = "already known"
                if not why:
                    state["found"] += 1
                n = state["found"]
            if why:
                ev(run_id, cid, f"[{tag}] filtered {email} ({L.get('company')}): {why}", "warn")
                return
            ev(run_id, cid, f"[{tag}] found {L.get('contact_name')} · {L.get('company')} -> {email}  ({n}/{target})", "ok")
            if n >= target:
                for p in list(ctx["procs"]):
                    kill(p)  # target hit: stop every agent of this run

        def on_part(part):
            if part.get("type") == "tool_use":
                i = part.get("input") or {}
                ev(run_id, cid, f"[{tag}] {part.get('name', '').lower()}: {i.get('query') or i.get('url') or i.get('file_path') or ''}")
            elif part.get("type") == "text":
                for m in re.finditer(r"LEAD:\s*(\{.*\})", part.get("text") or ""):
                    try:
                        accept(json.loads(m.group(1)))
                    except ValueError:
                        continue

        ev(run_id, cid, f"[{tag}] agent started (aiming for {count})")
        ok, err = claude_stream(prompt, ["WebSearch", "WebFetch", "Read"], ctx, on_part)
        if ok:
            note = re.sub(r"LEAD:.*", "", err or "").replace("DONE", "").strip().replace("\n", " ")
            ev(run_id, cid, f"[{tag}] agent finished{': ' + note[:220] if note else ''}")
        if not ok and err not in ("cancelled", "stopped") and state["found"] < target:
            ev(run_id, cid, f"[{tag}] agent error: {err}", "error")
            if re.search(r"limit", err or "", re.I):
                state["fatal"] = err
    finally:
        AGENT_SLOTS.release()


# ---------- sending ----------
SEND_PROMPT = """Send these {n} emails with mcp__claude_ai_Gmail__send_message.
Make ALL {n} tool calls in parallel in a single turn, one call per email, with EXACTLY the given arguments.
Copy every string verbatim and change nothing. Do not retry failures. When done, reply DONE.
{emails}"""


def send_job(ctx, camp, ids):
    run_id, cid = ctx["run_id"], camp["id"]
    person = q1("select * from persons where id=?", (camp["person_id"],))
    if not SEND_LOCK.acquire(blocking=False):
        ev(run_id, cid, "waiting for another send job to finish", "warn")
        while not SEND_LOCK.acquire(timeout=1):
            if ctx["cancel"].is_set():
                return 0, None
    try:
        marks = ",".join("?" * len(ids))
        rows = q(f"select * from leads where campaign_id=? and status in ('found','failed') and id in ({marks})", (cid, *ids))[:MAX_PER_SEND]
        resume = Path(person.get("resume_path") or "")
        att = None
        if resume.is_file():  # must live inside the project folder for the connector to attach it
            h = hashlib.sha256(resume.read_bytes()).hexdigest()
            att = [{"content": f"sha256:{h}:{resume}", "filename": resume.name.split("_", 1)[-1], "mimeType": "application/pdf"}]
        else:
            ev(run_id, cid, "no resume on file: sending without attachment", "warn")
        batches = [rows[i:i + SEND_BATCH] for i in range(0, len(rows), SEND_BATCH)]
        ev(run_id, cid, f"sending {len(rows)} emails via connected Gmail in {len(batches)} batch(es) of up to {SEND_BATCH}")
        sent = 0
        for n, batch in enumerate(batches, 1):
            if ctx["cancel"].is_set():
                break
            ev(run_id, cid, f"batch {n}/{len(batches)}: {len(batch)} emails in parallel")
            calls, results = {}, {}

            def on_part(part):
                if part.get("type") == "tool_use" and part.get("name", "").endswith("send_message"):
                    to = ((part.get("input") or {}).get("to") or [""])[0].lower()
                    if to not in calls.values():
                        calls[part["id"]] = to
                elif part.get("type") == "tool_result" and part.get("tool_use_id") in calls:
                    c = part.get("content")
                    txt = c if isinstance(c, str) else json.dumps(c)
                    m = re.search(r'\\?"id\\?"\s*:\s*\\?"([^"\\]+)', txt)
                    results[calls[part["tool_use_id"]]] = (not part.get("is_error") and bool(m), m.group(1) if m else txt[:200])

            args = [dict({"to": [r["email"]], "subject": r["subject"], "body": r["body"]}, **({"attachments": att} if att else {}))
                    for r in batch]
            ok, err = claude_stream(SEND_PROMPT.format(n=len(batch), emails=json.dumps(args, ensure_ascii=False, indent=1)),
                                    ["mcp__claude_ai_Gmail__send_message"], ctx, on_part)
            for r in batch:
                good, info = results.get(r["email"].lower(), (False, err or "not sent"))
                if good:
                    sent += 1
                    x("update leads set status='sent', sent_at=?, error=null, message_id=?, run_id=? where id=?", (now(), info, run_id, r["id"]))
                    ev(run_id, cid, f"sent -> {r['contact_name'] or ''} <{r['email']}> ({r['company']})", "ok")
                else:
                    x("update leads set status='failed', error=?, run_id=? where id=?", (info, run_id, r["id"]))
                    ev(run_id, cid, f"failed -> {r['email']}: {info}", "error")
            if err and re.search(r"limit", err, re.I):
                ev(run_id, cid, f"stopped: {err}", "error")
                break
            for _ in range(SEND_GAP if n < len(batches) else 0):
                if ctx["cancel"].is_set():
                    break
                time.sleep(1)
        ev(run_id, cid, "cancelled" if ctx["cancel"].is_set() else f"done: {sent}/{len(rows)} emails sent", "ok" if sent == len(rows) else "warn")
        return sent, None if sent else "nothing sent"
    finally:
        SEND_LOCK.release()


# ======================= excel =======================
_xl_lock = threading.Lock()


def build_excel():
    with _xl_lock:
        try:
            _build_excel()
        except Exception as e:  # noqa
            print("excel build failed:", e)


def _sheet(wb, title, cols, rows, wrap=(), status_col=None, link_col=None, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = title
    dark, neon, thin = "0B0F1A", "8FE9FF", Side(style="thin", color="E3E6EE")
    status_fill = {"sent": "C6F6D5", "failed": "FED7D7", "found": "FEF3C7", "skipped": "EDF2F7",
                   "done": "C6F6D5", "error": "FED7D7", "running": "DBEAFE", "cancelled": "EDF2F7", "interrupted": "FEF3C7"}
    ws.append([c[0] for c in cols])
    for i, (_, w) in enumerate(cols, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
        cell = ws.cell(row=1, column=i)
        cell.font = Font(bold=True, color=neon, size=11)
        cell.fill = PatternFill("solid", fgColor=dark)
        cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28
    for n, r in enumerate(rows, 2):
        ws.append(r)
        for i in range(1, len(cols) + 1):
            cell = ws.cell(row=n, column=i)
            cell.fill = PatternFill("solid", fgColor="F8F9FC" if n % 2 else "FFFFFF")
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical="top", wrap_text=i in wrap, indent=1)
        if status_col:
            c = ws.cell(row=n, column=status_col)
            c.fill = PatternFill("solid", fgColor=status_fill.get(str(c.value), "FFFFFF"))
            c.font = Font(bold=True)
        if link_col and str(ws.cell(row=n, column=link_col).value or "").startswith("http"):
            c = ws.cell(row=n, column=link_col)
            c.hyperlink = c.value
            c.font = Font(color="2563EB", underline="single")
    ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = ws.dimensions
    return ws


def _build_excel():
    camps = {c["id"]: c for c in q("select c.*, p.name person from campaigns c join persons p on p.id=c.person_id")}
    people = {p["id"]: p["name"] for p in q("select id, name from persons")}
    wb = Workbook()
    summ = q("""select p.name person, c.id cid, count(l.id) total, sum(l.status='found') ready, sum(l.status='sent') sent,
                sum(l.status='failed') failed, sum(l.status='skipped') skipped, max(coalesce(l.sent_at,l.found_at)) last
                from campaigns c join persons p on p.id=c.person_id left join leads l on l.campaign_id=c.id
                group by c.id order by p.name, c.title, c.location""")
    _sheet(wb, "Summary", [("Person", 22), ("Job area", 32), ("Contacts", 11), ("Ready", 9), ("Sent", 9), ("Failed", 9),
                           ("Skipped", 10), ("Last activity", 20)],
           [[s["person"], campaign_name(camps[s["cid"]]), s["total"], s["ready"] or 0, s["sent"] or 0, s["failed"] or 0,
             s["skipped"] or 0, s["last"]] for s in summ], first=True)
    leads = q("select * from leads order by person_id, campaign_id, id")
    _sheet(wb, "Contacts", [("Person", 18), ("Job area", 28), ("Company", 26), ("Contact", 22), ("Title", 24), ("Email", 32),
                            ("City", 14), ("Country", 14), ("Status", 10), ("Found", 19), ("Sent", 19), ("Subject", 36),
                            ("Pitch", 60), ("Source", 44), ("Note", 36), ("Error", 30)],
           [[people.get(l["person_id"], ""), campaign_name(camps[l["campaign_id"]]) if l["campaign_id"] in camps else "(removed job area)",
             l["company"], l["contact_name"], l["contact_title"], l["email"], l["city"], l["country"], l["status"], l["found_at"],
             l["sent_at"], l["subject"], l["body"], l["source_url"], l["note"], l["error"]] for l in leads],
           wrap=(13,), status_col=9, link_col=14)
    runs = q("select * from runs order by started_at desc")
    _sheet(wb, "Runs", [("Started", 19), ("Ended", 19), ("Person", 18), ("Job area", 28), ("Type", 8), ("Status", 12),
                        ("Requested", 11), ("Result", 9), ("Error", 50)],
           [[r["started_at"], r["ended_at"], people.get(r["person_id"], ""),
             campaign_name(camps[r["campaign_id"]]) if r["campaign_id"] in camps else "(removed job area)",
             r["kind"], r["status"], r["requested"], r["result"], r["error"]] for r in runs], wrap=(9,), status_col=6)
    tmp = XLSX.with_name("outreach.tmp.xlsx")
    wb.save(tmp)
    tmp.replace(XLSX)


# ======================= access control (phone via Tailscale + PIN) =======================
PIN_FILE = DATA / "pin"
if not PIN_FILE.exists():
    PIN_FILE.write_text(f"{secrets.randbelow(10**6):06d}")
    os.chmod(PIN_FILE, 0o600)
PIN = PIN_FILE.read_text().strip()
TOKEN = hashlib.sha256(f"hrhunter:{PIN}".encode()).hexdigest()
TAILNET = [ipaddress.ip_network("100.64.0.0/10"), ipaddress.ip_network("fd7a:115c:a1e0::/48")]
fails = {"n": 0}


@app.before_request
def guard():
    ip = ipaddress.ip_address(request.remote_addr)
    if ip.is_loopback:
        return None
    if not any(ip in n for n in TAILNET):
        return "forbidden", 403
    if request.path in ("/", "/api/login", "/api/ping"):
        return None
    if not hmac.compare_digest(request.cookies.get("t", ""), TOKEN):
        return jsonify(error="pin"), 401
    return None


@app.post("/api/login")
def login():
    if fails["n"] >= 10:
        return jsonify(error="too many tries, run: wake down && wake up"), 429
    if hmac.compare_digest(str((request.get_json(silent=True) or {}).get("pin", "")), PIN):
        r = jsonify(ok=True)
        r.set_cookie("t", TOKEN, max_age=90 * 86400, httponly=True, samesite="Strict")
        return r
    fails["n"] += 1
    time.sleep(1)
    return jsonify(error="wrong pin"), 401


@app.errorhandler(Missing)
def not_found(e):
    return jsonify(error=str(e)), 404


@app.errorhandler(Exception)
def on_error(e):
    code = getattr(e, "code", None)
    if not isinstance(code, int):
        app.logger.exception(e)
        code = 500
    return jsonify(error=getattr(e, "description", None) or str(e)), code


# ======================= API =======================
@app.get("/")
def index():
    return send_from_directory(app.static_folder, "index.html")


@app.get("/api/ping")
def ping():
    return "ok"


def need_person(pid):
    p = q1("select * from persons where id=?", (pid,))
    if not p:
        raise Missing("person not found")
    return p


def need_campaign(cid):
    c = q1("select * from campaigns where id=?", (cid,))
    if not c:
        raise Missing("job area not found")
    return c


@app.get("/api/tree")
def tree():
    stats = {r["campaign_id"]: r for r in q("""select campaign_id, count(*) total, sum(status='found') ready,
               sum(status='sent') sent, sum(status='failed') failed from leads group by campaign_id""")}
    out = []
    for p in q("select id, name, headline, created from persons order by created"):
        camps = q("select * from campaigns where person_id=? order by title, location", (p["id"],))
        for c in camps:
            c["name"] = campaign_name(c)
            c["stats"] = stats.get(c["id"], {"total": 0, "ready": 0, "sent": 0, "failed": 0})
            c["active"] = ACTIVE.get(c["id"], {}).get("kind")
        out.append(dict(p, campaigns=camps))
    return jsonify(people=out)


@app.get("/api/person/<pid>")
def get_person(pid):
    p = need_person(pid)
    p["resume_name"] = Path(p["resume_path"]).name.split("_", 1)[-1] if p.get("resume_path") else ""
    return jsonify(p)


@app.post("/api/person/<pid>")
def update_person(pid):
    need_person(pid)
    d = request.get_json(silent=True) or {}
    sets = [(k, str(d[k]).strip()) for k in PERSON_FIELDS if k in d]
    if sets:
        x(f"update persons set {', '.join(k + '=?' for k, _ in sets)}, updated=? where id=?", (*[v for _, v in sets], now(), pid))
    return get_person(pid)


@app.post("/api/person/<pid>/resume")
def replace_resume(pid):
    need_person(pid)
    f = request.files.get("file")
    if not f:
        return jsonify(error="no file"), 400
    x("update persons set resume_path=?, updated=? where id=?", (save_resume(pid, f), now(), pid))
    return get_person(pid)


@app.delete("/api/person/<pid>")
def delete_person(pid):
    p = need_person(pid)
    if any(c["id"] in ACTIVE for c in q("select id from campaigns where person_id=?", (pid,))):
        return jsonify(error="stop running jobs first"), 409
    if request.args.get("purge") == "1":
        x("delete from events where campaign_id in (select id from campaigns where person_id=?)", (pid,))
        x("delete from leads where person_id=?", (pid,))
        x("delete from runs where person_id=?", (pid,))
    x("delete from persons where id=?", (pid,))  # job areas cascade
    rp = Path(p.get("resume_path") or "")
    if rp.name.startswith(f"{pid}_"):
        rp.unlink(missing_ok=True)
    build_excel()
    return jsonify(ok=True)


ANALYZE = """Read the resume PDF at {path} with the Read tool.
Candidate's stated goal (may be empty): "{goal}"
Hyperlinks embedded in the PDF: {links}

Return ONLY a JSON object (no prose, no fences). Use "" when unknown. Never invent anything.
Crisp, professional recruiter tone. No slang, no emojis.
{{"name":"full name", "email":"", "phone":"with country code if shown", "linkedin":"full URL", "portfolio":"GitHub / site URLs",
 "current_location":"City, Country", "experience":"total years as a number",
 "headline":"one line, e.g. Gen AI Engineer, 2 yrs, multi-agent LLM systems",
 "about":"2 sentences: current role and what they are known for",
 "skills":"core skills and tools, comma separated",
 "achievements":"3 strongest quantified wins separated by ; ",
 "targets":[{{"title":"job title from the goal (or best fit from resume)","locations":["each place named in the goal"]}}],
 "notes":"level, role type, visa / relocation notes inferred from the goal"}}
One targets entry per distinct job title in the goal. locations must contain ONLY geographic places."""


def analyze_resume(path, goal):
    prompt = ANALYZE.format(path=path, goal=goal, links=", ".join(pdf_links(path)) or "none")
    out = subprocess.run([CLAUDE, "-p", prompt, "--model", MODEL, "--output-format", "json", "--allowedTools", "Read"],
                         cwd=ROOT, capture_output=True, text=True, timeout=300)
    res = json.loads(out.stdout or "{}")
    if res.get("is_error"):
        raise RuntimeError(res.get("result") or "claude error")
    m = re.search(r"\{.*\}", res.get("result") or "", re.S)
    return json.loads(m.group(0)) if m else {}


def add_campaigns(pid, title, locations, notes="", count=10):
    ids = []
    for loc in locations or [""]:
        loc = str(loc).strip()
        dup = q1("select id from campaigns where person_id=? and lower(title)=lower(?) and lower(location)=lower(?)", (pid, title, loc))
        if dup:
            ids.append(dup["id"])
            continue
        cid = uuid.uuid4().hex[:10]
        x("insert into campaigns(id,person_id,title,location,notes,default_count,created,updated) values(?,?,?,?,?,?,?,?)",
          (cid, pid, title.strip(), loc, notes or "", int(count or 10), now(), now()))
        ids.append(cid)
    return ids


@app.post("/api/onboard")
def onboard():
    """New person from resume + one-line goal. Creates one job area per title x location."""
    f = request.files.get("file")
    goal = (request.form.get("goal") or "").strip()
    pid = uuid.uuid4().hex[:10]
    x("insert into persons(id,created,updated) values(?,?,?)", (pid, now(), now()))
    info, warn = {}, None
    if f:
        path = save_resume(pid, f)
        x("update persons set resume_path=? where id=?", (path, pid))
        try:
            info = analyze_resume(path, goal)
        except Exception as e:  # noqa
            warn = f"Could not read the resume automatically ({e}). Fill in the profile by hand."
    sets = [(k, str(info.get(k) or "").strip()) for k in PERSON_FIELDS]
    x(f"update persons set {', '.join(k + '=?' for k, _ in sets)} where id=?", (*[v for _, v in sets], pid))
    ids = []
    for t in info.get("targets") or [{"title": goal, "locations": []}]:
        ids += add_campaigns(pid, (t.get("title") or goal or "").strip(), t.get("locations") or [""], info.get("notes"))
    return jsonify(person_id=pid, campaign_ids=ids, warning=warn)


@app.post("/api/person/<pid>/campaign")
def new_campaign(pid):
    need_person(pid)
    d = request.get_json(silent=True) or {}
    title = (d.get("title") or "").strip()
    if not title:
        return jsonify(error="job title required"), 400
    locs = split_locations(d["location"]) if (d.get("location") or "").strip() else [""]
    return jsonify(ids=add_campaigns(pid, title, locs, (d.get("notes") or "").strip(), d.get("default_count") or 10))


@app.get("/api/campaign/<cid>")
def get_campaign(cid):
    c = need_campaign(cid)
    c["name"] = campaign_name(c)
    a = ACTIVE.get(cid)
    c["active"] = a["kind"] if a else None
    p = need_person(c["person_id"])
    leads = q("""select id,company,contact_name,contact_title,email,country,city,source_url,note,subject,body,status,error,found_at,sent_at
                 from leads where campaign_id=? order by id desc""", (cid,))
    events = q("select id,ts,level,msg from events where campaign_id=? order by id desc limit 400", (cid,))[::-1]
    runs = q("select * from runs where campaign_id=? order by started_at desc limit 50", (cid,))
    missing = [k for k in ("name", "email", "experience", "achievements") if not (p.get(k) or "").strip()]
    return jsonify(campaign=c, person={"id": p["id"], "name": p["name"], "missing": missing, "has_resume": bool(p.get("resume_path"))},
                   leads=leads, events=events, runs=runs)


@app.post("/api/campaign/<cid>")
def update_campaign(cid):
    need_campaign(cid)
    d = request.get_json(silent=True) or {}
    sets = [(k, str(d[k]).strip()) for k in CAMPAIGN_FIELDS if k in d]
    if "default_count" in d:
        sets.append(("default_count", max(1, min(100, int(d["default_count"] or 10)))))
    if sets:
        x(f"update campaigns set {', '.join(k + '=?' for k, _ in sets)}, updated=? where id=?", (*[v for _, v in sets], now(), cid))
    return get_campaign(cid)


@app.delete("/api/campaign/<cid>")
def delete_campaign(cid):
    need_campaign(cid)
    if cid in ACTIVE:
        return jsonify(error="stop the running job first"), 409
    if request.args.get("purge") == "1":
        x("delete from leads where campaign_id=?", (cid,))
        x("delete from events where campaign_id=?", (cid,))
        x("delete from runs where campaign_id=?", (cid,))
    else:
        x("update leads set campaign_id=null where campaign_id=?", (cid,))  # kept as history under the person
    x("delete from campaigns where id=?", (cid,))
    build_excel()
    return jsonify(ok=True)


@app.post("/api/campaign/<cid>/hunt")
def api_hunt(cid):
    c = need_campaign(cid)
    p = need_person(c["person_id"])
    missing = [k for k in ("name", "email", "experience", "achievements") if not (p.get(k) or "").strip()]
    missing += [k for k in ("title", "location") if not (c.get(k) or "").strip()]
    if missing:
        return jsonify(error="Fill in first: " + ", ".join(missing)), 400
    n = max(1, min(100, int((request.get_json(silent=True) or {}).get("count") or c["default_count"] or 10)))
    x("update campaigns set default_count=? where id=?", (n, cid))
    run = start_job(c, "hunt", target=n)
    return jsonify(run_id=run) if run else (jsonify(error="a job is already running for this job area"), 409)


@app.post("/api/campaign/<cid>/send")
def api_send(cid):
    c = need_campaign(cid)
    ids = [int(i) for i in (request.get_json(silent=True) or {}).get("ids") or []]
    if not ids:
        return jsonify(error="select contacts first"), 400
    run = start_job(c, "send", ids=ids)
    return jsonify(run_id=run) if run else (jsonify(error="a job is already running for this job area"), 409)


@app.post("/api/campaign/<cid>/cancel")
def api_cancel(cid):
    ctx = ACTIVE.get(cid)
    if not ctx:
        return jsonify(ok=False)
    ctx["cancel"].set()
    for p in list(ctx["procs"]):
        kill(p)
    ev(ctx["run_id"], cid, "cancel requested", "warn")
    return jsonify(ok=True)


@app.post("/api/lead/<int:lid>")
def edit_lead(lid):
    lead = q1("select status from leads where id=?", (lid,))
    if not lead:
        raise Missing("contact not found")
    d = request.get_json(silent=True) or {}
    if lead["status"] == "sent" and ("subject" in d or "body" in d):
        return jsonify(error="already sent"), 400
    for k in ("subject", "body"):
        if k in d:
            x(f"update leads set {k}=? where id=?", (d[k], lid))
    if d.get("status") in ("found", "skipped") and lead["status"] != "sent":
        x("update leads set status=? where id=?", (d["status"], lid))
    return jsonify(ok=True)


@app.delete("/api/lead/<int:lid>")
def delete_lead(lid):
    x("delete from leads where id=?", (lid,))
    return jsonify(ok=True)


@app.get("/api/excel")
def excel():
    build_excel()
    return send_file(XLSX, as_attachment=True, download_name=f"hr_outreach_{datetime.now():%Y%m%d}.xlsx")


init_db()
migrate_legacy()

if __name__ == "__main__":
    build_excel()
    app.run(host="0.0.0.0", port=PORT, threaded=True)
