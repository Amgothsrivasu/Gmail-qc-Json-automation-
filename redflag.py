"""
Gmail QC (.qc.json) -> Red_flag_words Google Sheet   (Microsoft Edge, date range)

USAGE (PowerShell, in the folder that has details.json):
  py redflag.py                                      # today only
  py redflag.py --from 2026-12-01 --to 2026-12-09    # date range (inclusive)
  py redflag.py --from 2026-12-01 --to 2026-12-09 --dry-run   # nothing typed into the sheet

You do NOT need to start Edge yourself. If Edge is not already listening on port 9222,
the script starts its own Edge window (separate profile C:\\edge-debug-profile, your normal
Edge can stay open) and attaches to it.
First run: if Gmail asks for login, it uses details.json (mail_id / password) or waits
up to 3 minutes for you to log in by hand (OTP etc). Later runs stay logged in.

LIVE OUTPUT
  - console lines per mail / per word / VERIFY lines
  - output\\report_<from>_to_<to>.csv  (updated after every word)

CHANGES IN THIS VERSION
  - Tab creation: the right-click menu click now only matches menu items that are VISIBLE and
    ENABLED (Google Sheets keeps hidden, disabled copies of "Duplicate"/"Rename" in the DOM; the
    old code clicked one of those and timed out).
  - A screenshot is saved to output\\debug_tab_<name>.png if tab creation fails.
  - Opening the attachment viewer is retried once and has an extra fallback for finding the chip.

pip install playwright
"""
import argparse
import csv
import io
import json
import os
import re
import subprocess
import sys
import time
import urllib.request
from collections import defaultdict
from datetime import datetime, timedelta

from playwright.sync_api import sync_playwright

# ===================== CONFIG =====================
DEBUG_PORT = 9222
CDP_URL = f"http://127.0.0.1:{DEBUG_PORT}"          # 127.0.0.1, not "localhost" (avoids the ::1 refused error)
EDGE_PATHS = [
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
]
EDGE_PROFILE_DIR = r"C:\edge-debug-profile"
GMAIL_URL = "https://mail.google.com/mail/"
SHEET_ID = "1Vfx63MPcTWAqZegEOUZg_cx8qZ4MHM7vII5LWZH19fA"
DEFAULT_GID = "154478456"
FALLBACK_TO_DEFAULT_TAB = False   # False = skip a date if its dd-mm-yyyy tab is missing
HEADER_ROW = 2                    # row holding person names
FIRST_DATA_ROW = 3
OUTPUT_DIR = "output"
CREATE_TAB_IF_MISSING = True       # create the dd-mm-yyyy tab (copy of the latest earlier date tab, words cleared)
CELL_FORMAT = "{word}({pct}%)"     # what is typed in the sheet, e.g. SECURITY(26%). Use "{word}" for no percent
MIN_RATE = {"hand": 0.5, "face": 0.5, "pose": 0.5}   # flag a WORD only when its average rate is below 50%
PCT_DECIMALS = 1                   # decimals in the percent: 1 -> LOON(44.7%), 0 -> LOON(45%)
WRITE_LANGUAGE_ROW = True          # write the person's language (ASL / Auslan / BSL) in LANG_ROW above the name
LANG_ROW = 1                       # row holding the language label (name is in HEADER_ROW = 2)
DETAILS_FILE = "details.json"     # optional: {"mail_id": "...", "password": "..."}
# ==================================================


def log(msg):
    print(msg, flush=True)


def col_letter(idx):  # 0 -> A
    s, idx = "", idx + 1
    while idx:
        idx, r = divmod(idx - 1, 26)
        s = chr(65 + r) + s
    return s


def norm(s):
    return re.sub(r"[^a-z0-9]", "", s.lower())


def daterange(a, b):
    d = a
    while d <= b:
        yield d
        d += timedelta(days=1)


class Report:
    def __init__(self, path):
        new = not os.path.exists(path)
        self.path = path
        self.f = open(path, "a", newline="", encoding="utf-8-sig")
        self.w = csv.writer(self.f)
        if new:
            self.w.writerow(["date", "person", "language", "word", "source_mail", "status", "verified"])
            self.f.flush()

    def add(self, *row):
        self.w.writerow(row)
        self.f.flush()


# ---------------- Edge connection ----------------
def port_is_open():
    try:
        urllib.request.urlopen(CDP_URL + "/json/version", timeout=2)
        return True
    except Exception:
        return False


def ensure_edge_running():
    if port_is_open():
        log("Edge debug port already open - attaching")
        return
    exe = next((p for p in EDGE_PATHS if os.path.exists(p)), None)
    if not exe:
        sys.exit("msedge.exe not found. Set EDGE_PATHS at the top of the script.")
    log("Starting Edge with remote debugging (separate profile, your normal Edge is untouched)...")
    subprocess.Popen([
        exe,
        f"--remote-debugging-port={DEBUG_PORT}",
        f"--user-data-dir={EDGE_PROFILE_DIR}",
        "--no-first-run",
        "--no-default-browser-check",
        "about:blank",
    ])
    for _ in range(40):
        if port_is_open():
            return
        time.sleep(1)
    sys.exit("Edge started but port 9222 did not open. Close every Edge window that uses "
             f"{EDGE_PROFILE_DIR} (Task Manager -> msedge.exe) and run again.")


# ---------------- Gmail part ----------------
def close_any_overlay(page):
    try:
        page.keyboard.press("Escape")
        page.wait_for_timeout(400)
        page.keyboard.press("Escape")
        page.wait_for_timeout(400)
    except Exception:
        pass


def safe_goto(page, url, tries=3):
    # Gmail/Sheets can take a long time to fire the "load" event; wait only for the DOM and retry
    for k in range(tries):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            return True
        except Exception as e:
            log(f"   page load slow ({e.__class__.__name__}), retry {k + 1}/{tries}")
    log("   continuing anyway - waiting for the page to appear")
    return False


def ensure_gmail_login(page):
    if page.url.startswith("https://mail.google.com/"):
        close_any_overlay(page)          # Gmail already open in this window - reuse it
    else:
        safe_goto(page, GMAIL_URL)
    page.wait_for_timeout(3000)
    email_box = page.locator('input[name="identifier"]:visible')
    if email_box.count() > 0:
        if os.path.exists(DETAILS_FILE):
            with open(DETAILS_FILE, "r") as f:
                d = json.load(f)
            email_box.fill(d["mail_id"])
            page.get_by_role("button", name="Next").click()
            pw = page.locator('input[type="password"]:visible')
            pw.wait_for(state="visible", timeout=30000)
            pw.fill(d["password"])
            page.get_by_role("button", name="Next").click()
        else:
            log(f"{os.path.abspath(DETAILS_FILE)} not found - log in to Gmail by hand in the Edge window "
                "(waiting up to 5 minutes, including OTP)...")
    # Wait for the real inbox on mail.google.com. (A URL pattern like **/mail/** also matches the
    # Google sign-in page, because its "continue=" parameter contains /mail/.)
    deadline = time.time() + 300
    while time.time() < deadline:
        try:
            if page.url.startswith("https://mail.google.com/") and page.locator('table[role="grid"]').count() > 0:
                log("Gmail opened successfully")
                return
        except Exception:
            pass
        page.wait_for_timeout(1500)
    sys.exit("Gmail inbox did not appear within 5 minutes. Log in in the Edge window and run again.")


def run_search(page, day, retries=2):
    ds = day.strftime("%Y-%m-%d")
    nxt = (day + timedelta(days=1)).strftime("%Y-%m-%d")
    query = f"subject:(SHAPPE QC FLAGGED) after:{ds} before:{nxt} has:attachment"
    for attempt in range(retries + 1):
        try:
            close_any_overlay(page)
            box = page.locator('input[placeholder="Search mail"]')
            box.click(timeout=10000)
            box.fill("")
            box.fill(query)
            box.press("Enter")
            rows = page.locator('div[role="main"] table[role="grid"] tr.zA')
            rows.first.wait_for(state="visible", timeout=20000)
            page.wait_for_timeout(1500)
            return rows
        except Exception as e:
            if attempt == retries:
                return None          # no mails (or search failed)
            close_any_overlay(page)
            page.wait_for_timeout(1000)


def parse_json_text(text):
    a, b = text.find("{"), text.rfind("}")
    if a == -1 or b == -1:
        raise ValueError("no json found")
    return json.loads(text[a:b + 1])


def read_attachment_via_popup(context, page, att):
    """Your original proven method: click attachment, read text of the opened tab."""
    try:
        with context.expect_page(timeout=6000) as info:
            att.click()
        popup = info.value
        popup.wait_for_load_state()
        popup.wait_for_timeout(3000)
        text = popup.locator("body").inner_text()
        popup.close()
        return text
    except Exception:
        page.wait_for_timeout(3000)
        return page.locator("body").inner_text()


def get_flagged_words(qc):
    min_hand, min_face, min_pose = MIN_RATE["hand"], MIN_RATE["face"], MIN_RATE["pose"]

    parts = qc.get("key", "").split("/")          # RAW-DATA/ASL/<person>/file.zip
    person = parts[2] if len(parts) > 3 else None
    lang = parts[1] if len(parts) > 1 else "ASL"

    words = defaultdict(lambda: {"hand": [], "face": [], "pose": []})
    for s in qc.get("per_seq_stats", []):
        folder = s["seq"].split("/")[0]            # ASL_SECURITY GUARD
        l, _, word = folder.partition("_")
        lang = l or lang
        if not person:
            m = re.search(r"seq_\d+_(.+)$", s["seq"])
            person = m.group(1) if m else "unknown"
        words[word]["hand"].append(s["hand_rate"])
        words[word]["face"].append(s["face_rate"])
        words[word]["pose"].append(s["pose_rate"])

    flagged = []
    avg = lambda x: sum(x) / len(x)
    for w, r in words.items():
        reasons, failing = [], []
        if avg(r["hand"]) < min_hand:
            reasons.append(f"hand {avg(r['hand']):.{PCT_DECIMALS}%}")
            failing.append(avg(r["hand"]))
        if avg(r["face"]) < min_face:
            reasons.append(f"face {avg(r['face']):.{PCT_DECIMALS}%}")
            failing.append(avg(r["face"]))
        if avg(r["pose"]) < min_pose:
            reasons.append(f"pose {avg(r['pose']):.{PCT_DECIMALS}%}")
            failing.append(avg(r["pose"]))
        if reasons:
            # exact average of the lowest failing metric, formatted (string) with PCT_DECIMALS decimals
            flagged.append((w, ", ".join(reasons), f"{min(failing) * 100:.{PCT_DECIMALS}f}"))
    return person, lang, flagged


DL_BTN = 'button[aria-label="Download"]'
SAVED_FILE = os.path.join(OUTPUT_DIR, "_tmp_attachment.json")
LIST_ROWS = 'div[role="main"] table[role="grid"] tr.zA'

DEBUG_JS = """() => {
  const hits = [];
  document.querySelectorAll('*').forEach(e => {
    for (const a of e.attributes) {
      if (/download|attid|view=att/i.test(a.name + '=' + a.value)) {
        hits.push(e.tagName + '.' + String(e.className).slice(0, 60) + '  ' + a.name + '=' + a.value.slice(0, 160));
        break;
      }
    }
  });
  return {url: location.href, title: document.title, hits: hits.slice(0, 60),
          says_attachment: document.body.innerText.toLowerCase().includes('attachment')};
}"""


def dump_debug(page, ds, n):
    base = os.path.join(OUTPUT_DIR, f"debug_{ds}_mail{n}")
    try:
        page.screenshot(path=base + ".png")
    except Exception:
        pass
    try:
        with open(base + ".json", "w", encoding="utf-8") as f:
            json.dump(page.evaluate(DEBUG_JS), f, indent=2)
    except Exception:
        pass
    return base


def open_attachment_viewer(page, rows, i):
    # In the search list every mail shows its attachment chip. Clicking the chip opens the
    # file viewer (url gets ?projector=1) - the same viewer you see by hand.
    row = rows.nth(i)
    row.wait_for(state="visible", timeout=15000)
    row.scroll_into_view_if_needed()
    page.wait_for_timeout(500)

    chip = row.get_by_text(re.compile(r"^\s*ASL_recordings")).first
    if chip.count() == 0:
        # fallback 1: any attachment chip in the row (file name may differ)
        chip = row.locator("div.brc, div.aZo, span.aZo, [aria-label^='Attachment']").first
    if chip.count() > 0:
        chip.click(timeout=5000)
    else:
        # fallback 2: last cell of the row
        row.locator("td.xY, td.a4W").last.click(timeout=5000)
    page.locator(DL_BTN).first.wait_for(state="visible", timeout=15000)
    page.wait_for_timeout(1000)


def open_attachment_viewer_retry(page, day, i, attempts=2):
    last_err = None
    for k in range(attempts):
        try:
            rows = page.locator(LIST_ROWS)
            open_attachment_viewer(page, rows, i)
            return
        except Exception as e:
            last_err = e
            close_any_overlay(page)
            if "projector=1" in page.url:
                try:
                    page.locator('[aria-label="Close"]').first.click(timeout=3000)
                except Exception:
                    pass
            page.wait_for_timeout(1500)
            try:
                page.locator(LIST_ROWS).first.wait_for(state="visible", timeout=8000)
            except Exception:
                run_search(page, day)
    raise last_err


def read_viewer_json(page):
    # 1) press the viewer's Download button and read the saved file (complete file, most reliable)
    try:
        with page.expect_download(timeout=20000) as dl:
            page.locator(DL_BTN).first.click()
        dl.value.save_as(SAVED_FILE)
        with open(SAVED_FILE, "r", encoding="utf-8", errors="ignore") as f:
            return parse_json_text(f.read()), "download button"
    except Exception:
        pass
    # 2) read the text shown in the viewer (page or any frame)
    for fr in page.frames:
        try:
            t = fr.locator("body").inner_text(timeout=4000)
            if '"verdict"' in t and '"per_seq_stats"' in t:
                return parse_json_text(t), "viewer text"
        except Exception:
            continue
    return None, ""


def close_viewer(page, day):
    close_any_overlay(page)
    if "projector=1" in page.url:
        try:
            page.locator('[aria-label="Close"]').first.click(timeout=3000)
        except Exception:
            pass
    try:
        page.locator(LIST_ROWS).first.wait_for(state="visible", timeout=8000)
        page.wait_for_timeout(500)
    except Exception:
        run_search(page, day)


def collect_from_gmail(context, page, day, seen_keys):
    ds = day.strftime("%Y-%m-%d")
    page.bring_to_front()
    rows = run_search(page, day)
    if rows is None:
        log(f"[{ds}] no QC mails found")
        return {}
    total = rows.count()
    log(f"[{ds}] {total} mail(s) found")

    result = defaultdict(lambda: {"lang": "ASL", "words": {}})   # words: word -> source file

    for i in range(total):
        try:
            open_attachment_viewer_retry(page, day, i)
        except Exception as e:
            base = dump_debug(page, ds, i + 1)
            log(f"[{ds}] mail {i+1}/{total}: could not open the attachment viewer, skipped (debug: {base}.png)")
            close_viewer(page, day)
            continue

        qc, how = read_viewer_json(page)
        if qc is None:
            base = dump_debug(page, ds, i + 1)
            log(f"[{ds}] mail {i+1}/{total}: JSON NOT READ - saved {base}.png (send me this)")
            close_viewer(page, day)
            continue

        name = os.path.basename(qc.get("key", f"mail{i+1}")) + ".qc.json"
        st = qc.get("stats", {})
        overall = (f"overall hand {st.get('hand_detection_rate', 0):.1%}, "
                   f"face {st.get('face_detection_rate', 0):.1%}, pose {st.get('pose_detection_rate', 0):.1%}")
        if qc.get("key") in seen_keys:
            log(f"[{ds}] mail {i+1}/{total}: duplicate (ignored)")
            close_viewer(page, day)
            continue
        seen_keys.add(qc.get("key"))

        person, lang, flagged = get_flagged_words(qc)
        if flagged:
            txt = "; ".join(f"{w} ({why})" for w, why, _ in flagged)
            log(f"[{ds}] mail {i+1}/{total}: json read ({how}) {person} [{lang}] {overall} -> FLAG: {txt}")
        else:
            log(f"[{ds}] mail {i+1}/{total}: json read ({how}) {person} [{lang}] {overall} -> "
                f"no word below {MIN_RATE['hand']:.0%}, nothing to add")
        result[person]["lang"] = lang
        for w, _, pct in flagged:
            result[person]["words"].setdefault(w, {"src": name, "pct": pct})

        close_viewer(page, day)

    return result


# ---------------- Sheet part ----------------
def fetch_grid(context, gid):
    url = f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/export?format=csv&gid={gid}"
    return list(csv.reader(io.StringIO(context.request.get(url).text())))


def base_word(cell):
    # "SECURITY(26%)" / "Diopter(137)" -> normalised "security" / "diopter"
    return norm(re.sub(r"\([^)]*\)\s*$", "", cell))


def list_tab_names(page):
    try:
        return [t.strip() for t in page.locator(".docs-sheet-tab-name").all_inner_texts()]
    except Exception:
        return []


def gid_from_url(page):
    m = re.search(r"gid=(\d+)", page.url)
    return m.group(1) if m else None


def switch_tab(page, tab_name):
    tab = page.locator(".docs-sheet-tab-name", has_text=tab_name)
    if tab.count() > 0:
        tab.first.scroll_into_view_if_needed()
        tab.first.click()
    else:
        # many tabs: try the "All Sheets" list
        try:
            page.locator('[aria-label="All Sheets"], #sheet-menu').first.click(timeout=3000)
            page.locator('[role="menuitemradio"], [role="menuitem"]', has_text=tab_name).first.click(timeout=3000)
        except Exception:
            try:
                page.keyboard.press("Escape")
            except Exception:
                pass
            return None
    page.wait_for_timeout(1500)
    return gid_from_url(page)


def all_tab_names(page):
    names = list_tab_names(page)
    try:
        page.locator('[aria-label="All Sheets"], #sheet-menu').first.click(timeout=3000)
        page.wait_for_timeout(500)
        for t in page.locator('[role="menuitemradio"], [role="menuitem"]').all_inner_texts():
            t = t.strip()
            if t and t not in names:
                names.append(t)
        page.keyboard.press("Escape")
    except Exception:
        pass
    return names


def pick_template(page, day):
    # latest existing dd-mm-yyyy tab before `day` (else the latest one overall)
    dated = []
    for n in all_tab_names(page):
        try:
            dated.append((datetime.strptime(n.strip(), "%d-%m-%Y"), n.strip()))
        except ValueError:
            pass
    if not dated:
        return None
    # Use the NEWEST dated tab overall (not the nearest earlier one): its row 2 has the most
    # up-to-date list of people. The words are cleared in the copy anyway.
    return max(dated)[1]


def click_tab_menu_item(page, label, attempts=3):
    """Right-click the active sheet tab and click a menu item by its label.

    Google Sheets keeps many hidden, disabled copies of menu items (e.g. 'Duplicate') in the DOM.
    Only a VISIBLE, ENABLED item is the one in the context menu we just opened, so we match only those.
    """
    item_re = re.compile(rf"^\s*{re.escape(label)}\b", re.I)
    last_err = None
    for _ in range(attempts):
        try:
            try:
                page.keyboard.press("Escape")            # close any menu left open
            except Exception:
                pass
            page.locator(".docs-sheet-active-tab").first.click(button="right")
            page.wait_for_timeout(700)
            item = page.locator(
                '[role="menuitem"]:visible:not(.goog-menuitem-disabled):not([aria-disabled="true"])',
                has_text=item_re,
            ).first
            item.wait_for(state="visible", timeout=4000)
            item.click(timeout=4000)
            return
        except Exception as e:
            last_err = e
            page.wait_for_timeout(800)
    raise last_err


def create_date_tab(page, context, tab_name, template):
    # duplicate the template tab, rename it, clear the old words (rows 1-2 stay: teams + person names)
    tgid = switch_tab(page, template)
    if tgid is None:
        return None
    tgrid = fetch_grid(context, tgid)
    ncols = max((len(r) for r in tgrid), default=1)
    nrows = max(len(tgrid), FIRST_DATA_ROW)

    try:
        click_tab_menu_item(page, "Duplicate")
        page.wait_for_timeout(2500)

        click_tab_menu_item(page, "Rename")
        page.wait_for_timeout(500)
        page.keyboard.press("Control+A")
        page.keyboard.type(tab_name, delay=30)
        page.keyboard.press("Enter")
        page.wait_for_timeout(1500)
    except Exception:
        try:
            page.screenshot(path=os.path.join(OUTPUT_DIR, f"debug_tab_{tab_name}.png"))
            log(f"   saved screenshot output\\debug_tab_{tab_name}.png")
        except Exception:
            pass
        raise

    nb = page.locator("input.waffle-name-box")
    nb.click()
    nb.fill(f"A{FIRST_DATA_ROW}:{col_letter(ncols - 1)}{nrows}")
    nb.press("Enter")
    page.wait_for_timeout(500)
    page.keyboard.press("Delete")
    page.wait_for_timeout(1500)
    return switch_tab(page, tab_name)


def column_words(grid, col):
    return [r[col].strip() if col < len(r) else "" for r in grid[FIRST_DATA_ROW - 1:]]


def put_cell(page, cell, text, skip_if_merged=False):
    """Select `cell` through the name box and type `text`. Returns False (and types nothing)
    when skip_if_merged is set and the cell is part of a merged range (name box shows 'A1:B1')."""
    nb = page.locator("input.waffle-name-box")
    nb.click()
    nb.fill(cell)
    nb.press("Enter")
    page.wait_for_timeout(500)
    if skip_if_merged:
        try:
            if ":" in nb.input_value():
                return False
        except Exception:
            pass
    page.keyboard.type(text, delay=30)
    page.keyboard.press("Delete")     # remove Sheets autocomplete suggestion
    page.keyboard.press("Enter")
    page.wait_for_timeout(500)
    return True


def add_person_header(page, headers, person):
    """Type the person's name into the first empty cell after the last name in row 2.
    Returns the new column index. Row 1 (team label) is not filled - add it by hand if you need it."""
    last = max((i for i, h in enumerate(headers) if h.strip()), default=-1)
    col = last + 1
    cell = f"{col_letter(col)}{HEADER_ROW}"
    nb = page.locator("input.waffle-name-box")
    nb.click()
    nb.fill(cell)
    nb.press("Enter")
    page.wait_for_timeout(500)
    page.keyboard.type(person, delay=30)
    page.keyboard.press("Delete")     # remove Sheets autocomplete suggestion
    page.keyboard.press("Enter")
    page.wait_for_timeout(800)
    while len(headers) <= col:
        headers.append("")
    headers[col] = person
    return col


def write_to_sheet(context, page, day, data, report, dry_run, tab_override=None, use_open_tab=False,
                   add_missing_people=False):
    ds = day.strftime("%Y-%m-%d")
    tab_name = tab_override or day.strftime("%d-%m-%Y")
    page.bring_to_front()

    virtual = False
    if use_open_tab:
        gid = gid_from_url(page) or DEFAULT_GID
        log(f"[{ds}] using the sheet tab that is already open (gid={gid})")
    else:
        gid = switch_tab(page, tab_name)
        if gid is None and CREATE_TAB_IF_MISSING and not tab_override:
            template = pick_template(page, day)
            if template is None:
                log(f"[{ds}] no dd-mm-yyyy tab found to copy, cannot create '{tab_name}'")
            elif dry_run:
                log(f"[{ds}] DRY RUN: tab '{tab_name}' does not exist - it would be created as a copy of "
                    f"'{template}' with the old words cleared")
                gid = switch_tab(page, template)
                virtual = True
            else:
                log(f"[{ds}] tab '{tab_name}' missing - creating it from '{template}' ...")
                try:
                    gid = create_date_tab(page, context, tab_name, template)
                except Exception as e:
                    log(f"[{ds}] !! could not create the tab automatically ({e})")
                    gid = None
                if gid:
                    log(f"[{ds}] tab '{tab_name}' created")
        if gid is None:
            names = list_tab_names(page)
            log(f"[{ds}] !! sheet tab '{tab_name}' not found - nothing written.")
            log(f"        tabs I can see (last 8): {names[-8:]}")
            log("        -> create a tab named exactly '" + tab_name + "', or run with --tab \"<existing tab name>\", "
                "or --use-open-tab to write into the tab that is open in the sheet window")
            for person, info in data.items():
                for w, d in info["words"].items():
                    report.add(ds, person, info["lang"], CELL_FORMAT.format(word=w, pct=d["pct"]), d["src"],
                               "tab not found", "")
            return
        if not virtual:
            log(f"[{ds}] sheet tab '{tab_name}' ready (gid={gid})")

    grid = fetch_grid(context, gid)
    if virtual:
        grid = grid[:HEADER_ROW]        # pretend the new tab is empty below the header rows
    headers = grid[HEADER_ROW - 1] if len(grid) >= HEADER_ROW else []
    written = []
    lang_written = []

    for person, info in data.items():
        words = info["words"]
        if not words:
            continue
        p = norm(person)
        col = next((i for i, h in enumerate(headers) if norm(h) and (norm(h) in p or p in norm(h))), None)
        if col is None and add_missing_people:
            if dry_run:
                log(f"[{ds}] DRY RUN: '{person}' not in row {HEADER_ROW} - would add the name header "
                    f"and language '{info['lang']}' in row {LANG_ROW}")
                for w, d in words.items():
                    report.add(ds, person, info["lang"], CELL_FORMAT.format(word=w, pct=d["pct"]), d["src"],
                               "dry run (header would be added)", "")
                continue
            col = add_person_header(page, headers, person)
            log(f"[{ds}] added name header '{person}' in {col_letter(col)}{HEADER_ROW}")
        if col is None:
            log(f"[{ds}] !! '{person}' not found in row {HEADER_ROW} of the sheet - add the name header first "
                "(or run with --add-missing-people)")
            for w, d in words.items():
                report.add(ds, person, info["lang"], CELL_FORMAT.format(word=w, pct=d["pct"]), d["src"],
                           "person not in sheet", "")
            continue

        # language label above the name (only when that cell is empty and not merged)
        if WRITE_LANGUAGE_ROW and info["lang"]:
            lang_cells = grid[LANG_ROW - 1] if len(grid) >= LANG_ROW else []
            current = lang_cells[col].strip() if col < len(lang_cells) else ""
            if not current:
                if dry_run:
                    log(f"[{ds}] DRY RUN: {person}: would write language '{info['lang']}' in "
                        f"{col_letter(col)}{LANG_ROW}")
                elif put_cell(page, f"{col_letter(col)}{LANG_ROW}", info["lang"], skip_if_merged=True):
                    log(f"[{ds}] {person}: language '{info['lang']}' written in {col_letter(col)}{LANG_ROW}")
                    lang_written.append((person, col, info["lang"]))
                else:
                    log(f"[{ds}] {person}: {col_letter(col)}{LANG_ROW} is a merged cell - language not written")

        existing = column_words(grid, col)
        last = max((i for i, v in enumerate(existing) if v), default=-1)
        start_row = FIRST_DATA_ROW + last + 1
        have = {base_word(v) for v in existing if v}

        new_items = []
        for w, d in words.items():
            text = CELL_FORMAT.format(word=w, pct=d["pct"])
            if norm(w) in have:
                log(f"[{ds}] {person}: '{w}' already in column {col_letter(col)} (skipped)")
                report.add(ds, person, info["lang"], text, d["src"], "already present", "yes")
            else:
                new_items.append((w, text, d["src"]))
        if not new_items:
            continue

        cell = f"{col_letter(col)}{start_row}"
        log(f"[{ds}] {person}: writing {[t for _, t, _ in new_items]} from {cell}")
        if dry_run:
            for w, text, src in new_items:
                report.add(ds, person, info["lang"], text, src, "dry run", "")
            continue

        nb = page.locator("input.waffle-name-box")
        nb.click()
        nb.fill(cell)
        nb.press("Enter")
        page.wait_for_timeout(500)
        for w, text, src in new_items:
            page.keyboard.type(text, delay=30)
            page.keyboard.press("Delete")     # remove Sheets autocomplete suggestion
            page.keyboard.press("Enter")
            page.wait_for_timeout(250)
            written.append((person, info["lang"], col, w, text, src))

    if written or lang_written:
        sets = {}
        for _ in range(4):
            page.wait_for_timeout(2500)           # let Sheets autosave
            grid2 = fetch_grid(context, gid)
            sets = {}
            for _, _, col, _, _, _ in written:
                sets.setdefault(col, {base_word(v) for v in column_words(grid2, col) if v})
            if all(norm(w) in sets[col] for _, _, col, w, _, _ in written):
                break
        for person, lang, col, w, text, src in written:
            ok = norm(w) in sets[col]
            log(f"[{ds}] VERIFY {person} / {text}: {'OK in sheet' if ok else 'NOT FOUND - check manually'}")
            report.add(ds, person, lang, text, src, "written", "yes" if ok else "NO")
        for person, col, lang in lang_written:
            row1 = grid2[LANG_ROW - 1] if len(grid2) >= LANG_ROW else []
            got = row1[col].strip() if col < len(row1) else ""
            ok = got == lang
            log(f"[{ds}] VERIFY {person} / language {lang} in row {LANG_ROW}: "
                f"{'OK in sheet' if ok else 'NOT FOUND - check manually'}")
            report.add(ds, person, lang, f"language (row {LANG_ROW})", "", "written", "yes" if ok else "NO")


def main():
    ap = argparse.ArgumentParser()
    today = datetime.now().strftime("%Y-%m-%d")
    ap.add_argument("--from", dest="d_from", default=today, help="start date YYYY-MM-DD")
    ap.add_argument("--to", dest="d_to", default=None, help="end date YYYY-MM-DD (default = start date)")
    ap.add_argument("--dry-run", action="store_true", help="do not type into the sheet")
    ap.add_argument("--tab", default=None, help="write into this sheet tab instead of the dd-mm-yyyy tab")
    ap.add_argument("--no-create-tab", action="store_true", help="never create a missing date tab")
    ap.add_argument("--use-open-tab", action="store_true",
                    help="write into whichever tab is open in the sheet window (the gid in DEFAULT_GID)")
    ap.add_argument("--add-missing-people", action="store_true",
                    help="(now the default, kept so old commands still work)")
    ap.add_argument("--no-add-missing-people", action="store_true",
                    help="do NOT add a person's name to row 2 when it is missing from the tab")
    args = ap.parse_args()
    global CREATE_TAB_IF_MISSING
    if args.no_create_tab:
        CREATE_TAB_IF_MISSING = False

    d_from = datetime.strptime(args.d_from, "%Y-%m-%d")
    d_to = datetime.strptime(args.d_to or args.d_from, "%Y-%m-%d")
    if d_to < d_from:
        sys.exit("--to must be on or after --from")

    os.makedirs(OUTPUT_DIR, exist_ok=True)
    report = Report(os.path.join(OUTPUT_DIR, f"report_{d_from:%Y-%m-%d}_to_{d_to:%Y-%m-%d}.csv"))
    log(f"Range: {d_from:%Y-%m-%d} -> {d_to:%Y-%m-%d}   dry_run={args.dry_run}")
    log(f"Report file: {report.path}")

    ensure_edge_running()

    with sync_playwright() as p:
        browser = p.chromium.connect_over_cdp(CDP_URL)
        context = browser.contexts[0]

        gmail_page = next((pg for pg in context.pages if pg.url.startswith("https://mail.google.com/")), None) \
            or context.new_page()
        ensure_gmail_login(gmail_page)

        sheet_page = context.new_page()
        safe_goto(sheet_page, f"https://docs.google.com/spreadsheets/d/{SHEET_ID}/edit?gid={DEFAULT_GID}")
        try:
            sheet_page.wait_for_selector("input.waffle-name-box", timeout=60000)
        except Exception:
            sys.exit("Sheet did not open. Make sure this Edge window is logged in to the account that "
                     "can edit Red_flag_words, then run again.")

        seen_keys = set()
        for day in daterange(d_from, d_to):
            data = collect_from_gmail(context, gmail_page, day, seen_keys)
            if data:
                write_to_sheet(context, sheet_page, day, data, report, args.dry_run,
                               tab_override=args.tab, use_open_tab=args.use_open_tab,
                               add_missing_people=not args.no_add_missing_people)

        report.f.close()
        log("Done. Open the report CSV for the full status list.")
        # no browser.close(): leave the Edge window open so you can check the sheet


if __name__ == "__main__":
    main()
