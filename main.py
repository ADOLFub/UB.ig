#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
main.py — StudentsHeba STUDENT INFORMATION extractor -> Excel.
ONE browser, ONE tab. Sequential: login -> read Student Information -> logout -> next.
Speed level = max logins per second (1=0.5, 2=1, 3=2, 4=4, 5=8) — a cap, not a promise;
actual pace is bounded by portal response time.
FLOW: inputs -> ONE pass over the whole range (1 attempt each) -> breakdown -> ASK
whether to retry -> on "y" a 3-attempt round over ONLY retryable ids -> Excel.
Disabled / No Student Found / mismatch = permanent: never retried, never counted
toward the breaker. Breaker trips only on consecutive systemic failures.
Field levels: 1 = Id/Name/Roll/Section ; 2 = +Group. (Father/Mother removed.)
"""
from __future__ import annotations
import argparse, asyncio, json, logging, os, random, re, sys, time, traceback
from datetime import datetime, timezone
from pathlib import Path

try:
    from playwright.sync_api import (Error as PWError, Page,
                                     TimeoutError as PWTimeout, sync_playwright)
except ImportError:
    print("Missing dependency: playwright\nRun: python -m pip install playwright openpyxl\nThen: python -m playwright install chromium")
    raise SystemExit(2)
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Missing dependency: openpyxl\nRun: python -m pip install playwright openpyxl")
    raise SystemExit(2)

CONFIG = {
    "LOGIN_URL": "https://studentsheba.com/login",
    "BASE_URL": "https://studentsheba.com/",
    "CACHE": "info_cache.json", "LOG_FILE": "info_run.log",
    "VIEWPORT": {"width": 1366, "height": 900},
    "PAGE_TIMEOUT_MS": 20_000, "NAV_TIMEOUT_MS": 30_000, "LOGIN_VERIFY_S": 15,
    "INFO_WAIT_S": 6, "RETRY_ATTEMPTS": 3, "FAILURE_BREAKER": 12,
    "BLOCK_ASSETS": True,
}

SPEED_LEVELS = {
    1: {"rate": 0.5, "label": "Safe max 0.5 logins/sec (1 every 2s)"},
    2: {"rate": 1.0, "label": "Normal max 1 login/sec"},
    3: {"rate": 2.0, "label": "Fast max 2 logins/sec"},
    4: {"rate": 4.0, "label": "Turbo max 4 logins/sec"},
    5: {"rate": 8.0, "label": "Max max 8 logins/sec (portal latency will be the limit)"},
}

STUDENT_INPUT = "#login_username"
EIIN_INPUT = "#login_password"
LOGIN_BUTTON = "button.ant-btn-primary[type='submit'], button.ant-btn-primary"
LOGIN_SUCCESS = ["div.site-menu", "a.nav-text:has-text('Logout')"]
LOGOUT_BUTTON = "a.nav-text:has-text('Logout')"
LOGOUT_CONFIRM = (".ant-modal-confirm button.ant-btn-primary, "
                  ".ant-popover:not(.ant-popover-hidden) button.ant-btn-dangerous, "
                  ".ant-popover:not(.ant-popover-hidden) button.ant-btn-primary, "
                  ".ant-modal button.ant-btn-primary")
CAPTCHA_SEL = ["iframe[src*='recaptcha']", "iframe[src*='hcaptcha']", ".g-recaptcha",
               ".h-captcha", "[class*='cf-turnstile']", "input[name*='captcha' i]"]
CHALLENGE_RE = re.compile(r"verify you are human|just a moment|attention required|checking your browser", re.I)
DISABLED_RE = re.compile(r"disable|inactive|deactivat|suspend|blocked|not\s+active", re.I)
BANGLA_DIGITS = str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789")

INFO_MARKER_RE = re.compile(r"student\s+information", re.I)
INFO_NAV = ["a.nav-text:has-text('Profile')", "a.nav-text:has-text('Student')",
            "a.nav-text:has-text('Info')", "a:has-text('Student Information')",
            "a[href*='profile']", "a[href*='student']",
            "li.ant-menu-item:has-text('Profile')"]
INFO_URL_CANDIDATES = ["", "student-profile", "profile", "student-info",
                       "student-information", "dashboard", "home"]

# Label recognizers kept for ALL labels (incl. parents) so parent lines are correctly
# skipped during parsing — but parent VALUES are never retained (see ALL_FIELDS).
LABEL_PATTERNS = [
    (re.compile(r"^student\s*id\s*:?$", re.I), "Student Id"),
    (re.compile(r"^student\s*name\s*:?$", re.I), "Student Name"),
    (re.compile(r"^father'?s?\s*name\s*:?$", re.I), "Father's Name"),
    (re.compile(r"^mother'?s?\s*name\s*:?$", re.I), "Mother's Name"),
    (re.compile(r"^class\s*:?$", re.I), "Class"),
    (re.compile(r"^section\s*:?$", re.I), "Section"),
    (re.compile(r"^group\s*:?$", re.I), "Group"),
    (re.compile(r"^roll(\s*(no|number))?\s*:?$", re.I), "Roll"),
]
INLINE_RX = re.compile(
    r"^(student\s*id|student\s*name|father'?s?\s*name|mother'?s?\s*name|class|section|group|"
    r"roll(?:\s*(?:no|number))?)\s*:\s*(.+)$", re.I)
INLINE_MAP = {"student id": "Student Id", "student name": "Student Name",
              "father's name": "Father's Name", "fathers name": "Father's Name",
              "mother's name": "Mother's Name", "mothers name": "Mother's Name",
              "class": "Class", "section": "Section", "group": "Group",
              "roll": "Roll", "roll no": "Roll", "roll number": "Roll"}
# Father's / Mother's Name intentionally NOT retained or exported.
ALL_FIELDS = ["Student Id", "Student Name", "Roll", "Section", "Group", "Class"]
LEVEL_COLUMNS = {
    1: ["Student Id", "Student Name", "Roll", "Section"],
    2: ["Student Id", "Student Name", "Roll", "Section", "Group"],
}
PERMANENT_KINDS = {"disabled", "rejected", "mismatch"}
log = logging.getLogger("infoscraper")

class AutomationStop(Exception): pass
class DisabledStudent(Exception): pass
class MissingResult(Exception): pass
class FilterError(Exception): pass
class WrongStudent(Exception): pass
class IncompleteInfo(Exception): pass
class SessionLeak(Exception): pass

class Pacer:
    """Single-tab pacing: never start more than `rate` logins per second."""
    def __init__(self, rate):
        self.min_gap = (1.0 / float(rate)) if rate and rate > 0 else 0.0
        self.last = 0.0
    def wait(self):
        if self.min_gap <= 0: return
        gap = time.monotonic() - self.last
        if gap < self.min_gap:
            time.sleep(self.min_gap - gap)
        self.last = time.monotonic()

def utc_now(): return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

def setup_logging(verbose, logfile):
    log.setLevel(logging.DEBUG); log.handlers.clear()
    sh = logging.StreamHandler(sys.stdout)
    sh.setLevel(logging.DEBUG if verbose else logging.INFO)
    sh.setFormatter(logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s", "%H:%M:%S"))
    fh = logging.FileHandler(logfile, encoding="utf-8"); fh.setLevel(logging.DEBUG)
    fh.setFormatter(logging.Formatter("%(asctime)s | %(levelname)-7s | %(message)s"))
    log.addHandler(sh); log.addHandler(fh)

def atomic_json(path, obj):
    tmp = path.with_suffix(path.suffix + ".tmp")
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2); f.flush(); os.fsync(f.fileno())
    os.replace(tmp, path)

def norm_digits(s): return (s or "").translate(BANGLA_DIGITS)

def any_visible(page, selectors):
    for sel in selectors:
        try:
            loc = page.locator(sel)
            for i in range(min(loc.count(), 4)):
                if loc.nth(i).is_visible(): return True
        except PWError: continue
    return False

def detect_blockers(page):
    if any_visible(page, CAPTCHA_SEL):
        raise AutomationStop("CAPTCHA present. Not bypassed — STOPPING.")
    try: title = page.title() or ""
    except PWError: title = ""
    if CHALLENGE_RE.search(title):
        raise AutomationStop(f"Bot challenge ('{title.strip()}'). Not bypassed — STOPPING.")

class NetGuard:
    def __init__(self): self.limited = None; self.forbidden = None
    def attach(self, page): page.on("response", self._on_response)
    def _on_response(self, r):
        try:
            if r.status == 429 and self.limited is None: self.limited = r.url
            elif r.status == 403 and self.forbidden is None: self.forbidden = r.url
        except Exception: pass
    def reset(self): self.limited = self.forbidden = None
    def check(self):
        if self.limited: raise AutomationStop(f"HTTP 429 from {self.limited}. Not bypassed — STOPPED.")
        if self.forbidden: raise AutomationStop(f"HTTP 403 from {self.forbidden}. Not bypassed — STOPPED.")

def ensure_logged_out(page, context):
    try:
        btn = page.locator(LOGOUT_BUTTON).first
        if btn.count() and btn.is_visible():
            btn.click(timeout=2500)
            try:
                c = page.locator(LOGOUT_CONFIRM).first
                c.wait_for(state="visible", timeout=1500); c.click(timeout=2500)
            except (PWTimeout, PWError): pass
            try: page.wait_for_selector(STUDENT_INPUT, timeout=3000)
            except PWTimeout: pass
    except (PWError, PWTimeout): pass
    try:
        context.clear_cookies()
        page.evaluate("() => { try { localStorage.clear(); sessionStorage.clear(); } catch (e) {} }")
    except PWError: pass

def login(page, context, sid, eiin, cfg):
    detect_blockers(page)
    page.goto(cfg["LOGIN_URL"], wait_until="domcontentloaded", timeout=cfg["NAV_TIMEOUT_MS"])
    try: page.wait_for_selector(STUDENT_INPUT, timeout=5000)
    except PWTimeout:
        page.goto(cfg["BASE_URL"], wait_until="domcontentloaded", timeout=cfg["NAV_TIMEOUT_MS"])
        page.wait_for_selector(STUDENT_INPUT, timeout=cfg["PAGE_TIMEOUT_MS"])
    if any_visible(page, LOGIN_SUCCESS):
        ensure_logged_out(page, context)
        page.goto(cfg["LOGIN_URL"], wait_until="domcontentloaded", timeout=cfg["NAV_TIMEOUT_MS"])
        page.wait_for_selector(STUDENT_INPUT, timeout=cfg["PAGE_TIMEOUT_MS"])
    page.fill(STUDENT_INPUT, str(sid)); page.fill(EIIN_INPUT, str(eiin))
    page.locator(LOGIN_BUTTON).first.click()
    deadline = time.monotonic() + cfg["LOGIN_VERIFY_S"]
    while time.monotonic() < deadline:
        if any_visible(page, LOGIN_SUCCESS): return
        try:
            err = page.locator(".ant-alert-error")
            if err.count() and err.first.is_visible():
                msg = err.first.inner_text(timeout=1200).strip()[:160]
                if DISABLED_RE.search(msg): raise DisabledStudent(f"{sid}: {msg}")
                raise MissingResult(f"Login rejected for {sid}: {msg}")
        except PWError: pass
        time.sleep(0.15)
    raise IncompleteInfo(f"Login not confirmed for {sid}.")

def logout(page, context):
    ended = False
    try:
        btn = page.locator(LOGOUT_BUTTON).first
        if btn.count() and btn.is_visible():
            btn.click()
            try:
                c = page.locator(LOGOUT_CONFIRM).first
                c.wait_for(state="visible", timeout=1500); c.click()
            except (PWTimeout, PWError): pass
            try:
                page.wait_for_selector(STUDENT_INPUT, timeout=4000); ended = True
            except PWTimeout:
                ended = not any_visible(page, LOGIN_SUCCESS)
    except (PWError, PWTimeout) as exc:
        log.warning("logout click failed — %s", str(exc)[:120])
    ensure_logged_out(page, context)
    return ended

def body_text(page):
    try: return page.locator("body").inner_text(timeout=4000)
    except PWError: return ""

def has_info(text):
    return bool(INFO_MARKER_RE.search(text)) and ("Student Name" in text or "Father's Name" in text)

def find_info_page(page, cfg):
    deadline = time.monotonic() + cfg["INFO_WAIT_S"]
    while time.monotonic() < deadline:
        if has_info(body_text(page)): return True
        time.sleep(0.25)
    for sel in INFO_NAV:
        try:
            loc = page.locator(sel).first
            if loc.count() and loc.is_visible():
                loc.click(timeout=2500)
                d2 = time.monotonic() + 3
                while time.monotonic() < d2:
                    if has_info(body_text(page)): return True
                    time.sleep(0.25)
        except (PWError, PWTimeout): continue
    for suffix in INFO_URL_CANDIDATES:
        try:
            page.goto(cfg["BASE_URL"] + suffix, wait_until="domcontentloaded", timeout=cfg["NAV_TIMEOUT_MS"])
        except (PWError, PWTimeout): continue
        d2 = time.monotonic() + 3
        while time.monotonic() < d2:
            if has_info(body_text(page)): return True
            time.sleep(0.25)
    try:
        dbg = {"url": page.url, "text_head": body_text(page)[:3000],
               "links": page.evaluate("() => [...document.querySelectorAll('a')].map(a => (a.textContent||'').trim() + ' | ' + (a.getAttribute('href')||'')).slice(0,60)")}
    except PWError:
        dbg = {"error": "could not read DOM"}
    atomic_json(Path("info_debug.json"), dbg)
    raise FilterError("Student Information block not found. DOM dump saved to info_debug.json.")

def parse_info_text(text):
    lines = [l.strip() for l in text.splitlines()]
    out = {}; i = 0
    while i < len(lines):
        line = lines[i]
        m = INLINE_RX.match(line)
        if m:
            key = INLINE_MAP.get(re.sub(r"\s+", " ", m.group(1).lower()).strip())
            val = m.group(2).strip()
            if key and val and not out.get(key): out[key] = val
            i += 1; continue
        canon = None
        for rx, name in LABEL_PATTERNS:
            if rx.match(line): canon = name; break
        if canon:
            j = i + 1
            while j < len(lines) and lines[j] in ("", ":"): j += 1
            val = lines[j] if j < len(lines) else ""
            if val and not any(rx.match(val) for rx, _ in LABEL_PATTERNS):
                if not out.get(canon): out[canon] = val
                i = j + 1; continue
        i += 1
    return out

def extract_info(page, sid):
    fields = parse_info_text(body_text(page))
    got_id = norm_digits(fields.get("Student Id", ""))
    if got_id and got_id != sid:
        raise WrongStudent(f"Info block shows id {got_id}, expected {sid}.")
    if not got_id: fields["Student Id"] = sid
    if not fields.get("Student Name"):
        raise IncompleteInfo(f"Student Name missing for {sid}.")
    return {k: fields.get(k, "") for k in ALL_FIELDS}

def export_excel(cache, ids, level, eiin, start, end):
    cols = LEVEL_COLUMNS[level]
    wb = Workbook(); ws = wb.active; ws.title = "Student Info"
    ws.append(cols)
    for c in ws[1]: c.font = Font(bold=True)
    for sid in ids:
        rec = cache.get(sid)
        if rec: ws.append([rec.get(c, "") for c in cols])
    for idx, col in enumerate(cols, 1):
        width = max([len(col)] + [len(str(cache.get(s, {}).get(col, ""))) for s in ids]) + 2
        ws.column_dimensions[get_column_letter(idx)].width = min(width, 45)
    ws.freeze_panes = "A2"
    path = Path(f"student_info_{eiin}_{start}-{end}_level{level}.xlsx")
    tmp = path.with_suffix(".tmp.xlsx")
    wb.save(tmp); os.replace(tmp, path)
    return path

def process_id(page, context, sid, cfg, guard):
    guard.reset()
    login(page, context, sid, cfg["EIIN"], cfg)
    guard.check()
    find_info_page(page, cfg)
    fields = extract_info(page, sid)
    if not logout(page, context):
        raise SessionLeak(f"Logout for {sid} not verified.")
    return fields

def _record_fail(state, sid, kind, err, cfg, counts_to_breaker):
    state["fails"][sid] = {"kind": kind, "error": str(err)[:200]}
    if counts_to_breaker:
        state["streak"] += 1
        if state["streak"] >= cfg["FAILURE_BREAKER"]:
            state["stop"] = f"{state['streak']} consecutive systemic failures"
    else:
        state["streak"] = 0 # portal answered correctly -> healthy

def run_pass(ids, cfg, state, attempts, pacer):
    """ONE browser, ONE context, ONE tab. Sequential over ids."""
    pw = browser = context = page = None
    guard = NetGuard()
    total = len(ids); t0 = time.monotonic()
    try:
        pw = sync_playwright().start()
        browser = pw.chromium.launch(headless=cfg["HEADLESS"])
        context = browser.new_context(viewport=cfg["VIEWPORT"], locale="en-US")
        context.set_default_timeout(cfg["PAGE_TIMEOUT_MS"])
        context.set_default_navigation_timeout(cfg["NAV_TIMEOUT_MS"])
        if cfg["BLOCK_ASSETS"]:
            def _route(route):
                try:
                    if route.request.resource_type in ("image", "media", "font"):
                        route.abort()
                    else:
                        route.continue_()
                except Exception:
                    pass
            context.route("**/*", _route)
        page = context.new_page()
        guard.attach(page)
        for idx, sid in enumerate(ids, 1):
            if state["stop"]: break
            if sid in state["cache"]: continue
            pacer.wait()
            outcome = None
            for attempt in range(1, attempts + 1):
                try:
                    fields = process_id(page, context, sid, cfg, guard)
                    fields["ts"] = utc_now()
                    state["cache"][sid] = fields
                    atomic_json(Path(cfg["CACHE"]), state["cache"])
                    state["streak"] = 0
                    state["fails"].pop(sid, None)
                    outcome = "done"
                    log.info("[%d/%d] %s OK — %s", idx, total, sid, fields.get("Student Name", ""))
                    break
                except AutomationStop as e:
                    state["stop"] = str(e); return
                except DisabledStudent as e:
                    _record_fail(state, sid, "disabled", e, cfg, False)
                    log.info("[%d/%d] %s DISABLED (permanent, no retry)", idx, total, sid)
                    outcome = "failed"; break
                except MissingResult as e:
                    _record_fail(state, sid, "rejected", e, cfg, False)
                    log.info("[%d/%d] %s NO STUDENT (permanent, no retry)", idx, total, sid)
                    outcome = "failed"; break
                except WrongStudent as e:
                    _record_fail(state, sid, "mismatch", e, cfg, False)
                    log.warning("[%d/%d] %s MISMATCH (permanent): %s", idx, total, sid, str(e)[:120])
                    outcome = "failed"; break
                except SessionLeak as e:
                    log.warning("[%s] %s — fresh context.", sid, e)
                    try: context.close()
                    except Exception: pass
                    context = browser.new_context(viewport=cfg["VIEWPORT"], locale="en-US")
                    context.set_default_timeout(cfg["PAGE_TIMEOUT_MS"])
                    context.set_default_navigation_timeout(cfg["NAV_TIMEOUT_MS"])
                    page = context.new_page(); guard.attach(page)
                    continue
                except (FilterError, IncompleteInfo, PWTimeout, PWError) as e:
                    if attempt < attempts:
                        time.sleep(1.5 * attempt + random.uniform(0, 0.5)); continue
                    _record_fail(state, sid, "transient", e, cfg, True)
                    log.warning("[%d/%d] %s FAILED (retryable): %s", idx, total, sid, str(e)[:160])
                    outcome = "failed"; break
                except Exception as e:
                    log.error("[%s] unexpected: %s\n%s", sid, e, traceback.format_exc()[-600:])
                    if attempt < attempts:
                        time.sleep(1.5 * attempt + random.uniform(0, 0.5)); continue
                    _record_fail(state, sid, "transient", e, cfg, True)
                    outcome = "failed"; break
            if outcome == "failed":
                try:
                    if page and not page.is_closed(): ensure_logged_out(page, context)
                except Exception: pass
            if idx % 25 == 0:
                rate = idx / max(0.001, time.monotonic() - t0)
                log.info("PROGRESS %d/%d | cached=%d | %.2f ids/sec", idx, total,
                         len(state["cache"]), rate)
    finally:
        for closer in (lambda: context.close() if context else None,
                       lambda: browser.close() if browser else None,
                       lambda: pw.stop() if pw else None):
            try: closer()
            except Exception: pass

def _prompt(label, validator, err):
    while True:
        try: raw = input(label)
        except EOFError: raise AutomationStop("Input ended before required value.")
        except KeyboardInterrupt: raise AutomationStop("Interrupted during input.")
        v = raw.strip()
        if validator(v): return v
        print(f" invalid — {err}")

def resolve_inputs(args):
    eiin = args.eiin.strip() if args.eiin is not None else _prompt(
        "EIIN (institution id, digits) > ", lambda v: v.isdigit(), "digits only, e.g. 108355")
    if args.eiin is not None and not eiin.isdigit():
        log.error("--eiin must be digits only"); return None
    start = args.start if args.start is not None else int(_prompt(
        "START_ID (first student id) > ", lambda v: v.isdigit(), "whole number"))
    end = args.end if args.end is not None else int(_prompt(
        f"END_ID (last student id, >= {start}) > ",
        lambda v: v.isdigit() and int(v) >= start, f"whole number >= {start}"))
    if start > end:
        log.error("--start must be <= --end"); return None
    if args.level is not None:
        level = args.level
    else:
        print("Which fields to extract?")
        print(" 1 = Student Id, Student Name, Roll, Section")
        print(" 2 = level 1 + Group")
        level = int(_prompt("Choose 1 / 2 > ", lambda v: v in ("1", "2"), "enter 1 or 2"))
    if args.speed is not None:
        speed = args.speed
    else:
        print("Speed (ONE tab, max logins per second):")
        for k in sorted(SPEED_LEVELS):
            print(f" {k} = {SPEED_LEVELS[k]['label']}")
        speed = int(_prompt("Choose 1-5 (Enter = 3) > ",
                            lambda v: v == "" or v in ("1", "2", "3", "4", "5"), "enter 1-5") or "3")
    return {"eiin": eiin, "start": start, "end": end, "level": level, "speed": speed}

def authorization_gate(flag, eiin):
    print("=" * 74)
    print(f"AUTHORIZATION NOTICE — institution-authorized bulk collection (EIIN {eiin}).")
    print("This tool never bypasses CAPTCHA, login, access restrictions, or rate limits.")
    print("=" * 74)
    if flag: return
    if input('Type exactly "I AM AUTHORIZED" to continue: ').strip() != "I AM AUTHORIZED":
        raise AutomationStop("Authorization not confirmed.")

def build_parser():
    p = argparse.ArgumentParser(description="StudentsHeba student-info extractor -> Excel (one tab).")
    p.add_argument("--eiin", default=None)
    p.add_argument("--start", type=int, default=None)
    p.add_argument("--end", type=int, default=None)
    p.add_argument("--level", type=int, choices=[1, 2], default=None)
    p.add_argument("--speed", type=int, choices=[1, 2, 3, 4, 5], default=None)
    p.add_argument("--limit", type=int, default=0)
    p.add_argument("--headless", action="store_true")
    p.add_argument("--no-block-assets", action="store_true")
    p.add_argument("--authorized", action="store_true")
    p.add_argument("--verbose", action="store_true")
    return p

def summarize(ids, state):
    extracted = [s for s in ids if s in state["cache"]]
    failed = [s for s in ids if s not in state["cache"]]
    kinds = {}
    for s in failed:
        k = state["fails"].get(s, {}).get("kind", "unprocessed")
        kinds[k] = kinds.get(k, 0) + 1
    retryable = [s for s in failed
                 if state["fails"].get(s, {}).get("kind", "unprocessed") not in PERMANENT_KINDS]
    return extracted, failed, kinds, retryable

def main():
    if sys.platform == "win32":
        try: asyncio.set_event_loop_policy(asyncio.WindowsProactorEventLoopPolicy())
        except Exception: pass
    try: sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception: pass
    args = build_parser().parse_args()
    setup_logging(args.verbose, CONFIG["LOG_FILE"])
    try: resolved = resolve_inputs(args)
    except AutomationStop as e:
        log.error("%s", e); return 2
    if resolved is None: return 2
    cfg = dict(CONFIG)
    cfg.update(EIIN=resolved["eiin"], START_ID=resolved["start"], END_ID=resolved["end"],
               HEADLESS=bool(args.headless), BLOCK_ASSETS=not args.no_block_assets)
    level = resolved["level"]; speed = resolved["speed"]
    pacer = Pacer(SPEED_LEVELS[speed]["rate"])
    ids = [str(i) for i in range(cfg["START_ID"], cfg["END_ID"] + 1)]
    if args.limit > 0: ids = ids[:args.limit]
    log.info("Confirmed: EIIN=%s IDs %d..%d (%d) fields-level=%d | ONE tab, %s",
             cfg["EIIN"], cfg["START_ID"], cfg["END_ID"], len(ids), level,
             SPEED_LEVELS[speed]["label"])
    try: authorization_gate(args.authorized, cfg["EIIN"])
    except (AutomationStop, EOFError) as e:
        log.error("%s", e); return 2
    except KeyboardInterrupt: return 130
    cache_path = Path(cfg["CACHE"])
    cache = {}
    if cache_path.exists():
        try: cache = json.loads(cache_path.read_text(encoding="utf-8"))
        except Exception as e: log.warning("cache unreadable (%s); starting fresh", e)
    state = {"cache": cache, "fails": {}, "stop": None, "streak": 0}
    pending = [s for s in ids if s not in cache]
    log.info("Resume: %d cached, %d pending.", len(ids) - len(pending), len(pending))
    exit_code = 0; xlsx = None
    try:
        if pending:
            t0 = time.monotonic()
            run_pass(pending, cfg, state, attempts=1, pacer=pacer)
            log.info("MAIN PASS DONE in %.0fs — one attempt per id, whole range.", time.monotonic() - t0)
        xlsx = export_excel(cache, ids, level, cfg["EIIN"], cfg["START_ID"], cfg["END_ID"])
        if state["stop"]:
            log.error("Pass stopped early: %s (leftovers are offered as retryable)", state["stop"])
        while True:
            extracted, failed, kinds, retryable = summarize(ids, state)
            log.info("RESULT: extracted=%d | not-extracted=%d | breakdown=%s",
                     len(extracted), len(failed), kinds or "{}")
            permanent = len(failed) - len(retryable)
            if permanent:
                log.info("Permanent (disabled / no-student / mismatch — never retried): %d", permanent)
            if not failed:
                log.info("All IDs extracted. Nothing to retry."); break
            if not retryable:
                log.info("All failures are permanent — nothing retryable."); break
            try:
                ans = input(f"\n{len(retryable)} IDs were not extracted (retryable). "
                            f"Retry them with {cfg['RETRY_ATTEMPTS']} attempts each? [y/N] > ").strip().lower()
            except (EOFError, KeyboardInterrupt):
                break
            if ans not in ("y", "yes"):
                log.info("Retry declined — finishing."); break
            for s in retryable: state["fails"].pop(s, None)
            state["streak"] = 0; state["stop"] = None
            log.info("RETRY PASS: %d ids, %d attempts each (same single tab).",
                     len(retryable), cfg["RETRY_ATTEMPTS"])
            run_pass(retryable, cfg, state, attempts=cfg["RETRY_ATTEMPTS"], pacer=pacer)
            xlsx = export_excel(cache, ids, level, cfg["EIIN"], cfg["START_ID"], cfg["END_ID"])
    except AutomationStop as e:
        log.error("STOPPED: %s", e); exit_code = 2
    except KeyboardInterrupt:
        log.warning("Interrupted — cache saved; re-run to resume."); exit_code = 130
    except Exception as e:
        log.exception("Fatal: %s", e); exit_code = 1
    finally:
        atomic_json(cache_path, state["cache"])
        if xlsx is None:
            try: xlsx = export_excel(cache, ids, level, cfg["EIIN"], cfg["START_ID"], cfg["END_ID"])
            except Exception as e: log.error("Excel export failed: %s", e)
        extracted, failed, kinds, retryable = summarize(ids, state)
        log.info("FINAL: extracted=%d/%d | not-extracted=%d | breakdown=%s | Excel: %s",
                 len(extracted), len(ids), len(failed), kinds or "{}",
                 xlsx.resolve() if xlsx else "NOT WRITTEN")
        if failed and exit_code == 0: exit_code = 1
    return exit_code

if __name__ == "__main__":
    sys.exit(main())
#Top10HackerMoments
