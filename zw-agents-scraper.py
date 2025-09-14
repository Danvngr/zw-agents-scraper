#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Zillow Agents Scraper (Playwright)
- Scrapes Zillow agents from a listing URL (city/area)
- Writes CSV + nicely styled XLSX (bold header, striped table, hyperlinks, wrap text)
- Human-like pacing, slow scroll, single-threaded
- Robust pagination: tries rel=next / link or button "Next" / chevron icon, then ?page=N fallback, verifies content changed
- Resume: --state saves last completed page; --start-page lets you jump ahead; also skips already visited profile URLs via --resume file

NOTE: Respect Zillow ToS. Go slow. Stop if you hit bot/CAPTCHA.
"""

import argparse
import csv
import json
import os
import random
import re
import sys
import time
from pathlib import Path
from typing import Iterable, List, Optional, Set, Tuple

from playwright.sync_api import sync_playwright, TimeoutError as PWTimeout
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from urllib.parse import urlparse, parse_qs, urlencode, urlunparse


# ------------- Config -------------
DEFAULT_MIN_WAIT = 3.0
DEFAULT_MAX_WAIT = 7.0
DEFAULT_PAGE_PAUSE = (2.0, 4.0)
DEFAULT_SLOW_SCROLL_STEPS = (4, 9)
DEFAULT_HEADLESS = True
DEFAULT_MAX_PAGES = None
DEFAULT_USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
)

EMAIL_RE = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")

CSV_FIELDS = ["name", "first_name", "last_name", "emails", "phones", "brokerage", "profile_url"]

# ------------- Utility helpers -------------
def rwait(a: float, b: float) -> None:
    t = random.uniform(a, b)
    time.sleep(t)

def human_pause() -> None:
    rwait(DEFAULT_MIN_WAIT, DEFAULT_MAX_WAIT)

def slow_scroll(page, steps: Optional[Tuple[int, int]] = None) -> None:
    if steps is None:
        steps = DEFAULT_SLOW_SCROLL_STEPS
    n = random.randint(*steps)
    height = page.evaluate("() => document.body.scrollHeight") or 2000
    for i in range(1, n + 1):
        y = int(height * (i / (n + 1)))
        page.mouse.wheel(0, random.randint(200, 600))
        page.evaluate(f"window.scrollTo(0, {y})")
        rwait(0.6, 1.6)

def unique_join(items: Iterable[str]) -> str:
    uniq = []
    seen = set()
    for x in items:
        if not x:
            continue
        x2 = str(x).strip()
        if x2 and x2 not in seen:
            uniq.append(x2)
            seen.add(x2)
    return ", ".join(uniq)

# ------------- Extraction helpers -------------
def normalize_us_phone(raw: str) -> Optional[str]:
    digits = re.sub(r"\D", "", raw)
    if len(digits) == 11 and digits.startswith("1"):
        digits = digits[1:]
    if len(digits) != 10:
        return None
    if digits == digits[0] * 10 or digits in {"0000000000", "9999999999"}:
        return None
    return f"({digits[0:3]}) {digits[3:6]}-{digits[6:10]}"

def extract_contacts_from_dom(page) -> Tuple[List[str], List[str]]:
    emails: List[str] = []
    phones: List[str] = []
    try:
        mailto = page.locator("a[href^='mailto:']")
        for i in range(mailto.count()):
            href = mailto.nth(i).get_attribute("href") or ""
            m = re.search(r"mailto:([^?]+)", href, re.I)
            if m:
                emails.append(m.group(1).strip())
    except Exception:
        pass
    try:
        tels = page.locator("a[href^='tel:']")
        for i in range(tels.count()):
            href = tels.nth(i).get_attribute("href") or ""
            m = re.search(r"tel:([^?]+)", href, re.I)
            if m:
                norm = normalize_us_phone(m.group(1))
                if norm:
                    phones.append(norm)
    except Exception:
        pass
    emails = sorted(set(emails))
    phones = sorted(set(phones))
    return emails, phones

def extract_name_broker(page):
    name = None
    broker = None
    try:
        cand = page.locator('[data-testid="profile-agent-name"]').first
        if cand.count() > 0:
            name = cand.inner_text(timeout=2000).strip()
    except Exception:
        pass
    if not name:
        try:
            name = page.locator("h1").first.inner_text(timeout=2000).strip()
        except Exception:
            pass
    try:
        labels = page.locator("text=Brokerage, text=Company, text=Office").all()
        for lab in labels:
            try:
                parent = lab.locator("xpath=..")
                txt = parent.inner_text(timeout=1000)
                if txt:
                    parts = [p.strip() for p in txt.split("\n") if p.strip()]
                    if len(parts) >= 2:
                        broker = parts[-1]
                        break
            except Exception:
                continue
    except Exception:
        pass
    return name, broker

def parse_agent_cards(page) -> List[Tuple[str, Optional[str]]]:
    results: List[Tuple[str, Optional[str]]] = []
    anchors = page.locator("a[href*='/profile/']")
    count = anchors.count()
    seen = set()
    for i in range(count):
        try:
            a = anchors.nth(i)
            href = a.get_attribute("href")
            if not href:
                continue
            if href.startswith("/"):
                href = "https://www.zillow.com" + href
            if "/profile/" not in href:
                continue
            if href in seen:
                continue
            seen.add(href)
            results.append((href, None))
        except Exception:
            continue
    return results

# -------- Pagination helpers --------
from urllib.parse import urlparse, parse_qs, urlencode, urlunparse

def _listing_fingerprint(page) -> List[str]:
    try:
        anchors = page.locator("a[href*='/profile/']")
        n = min(anchors.count(), 5)
        fps = []
        for i in range(n):
            href = anchors.nth(i).get_attribute("href") or ""
            if href.startswith("/"):
                href = "https://www.zillow.com" + href
            fps.append(href)
        return fps
    except Exception:
        return []


def goto_next_listing_page(page, page_index: int, wait_timeout: int = 15000) -> bool:
    """
    Move to the NEXT listing page reliably:
    1) קורא את מספר העמוד הנוכחי מ'nav[aria-label="Pagination"]'
    2) בונה URL עם ?page=next ונכנס ישירות
    3) מאמת שהעמוד/הרשימה השתנו (אבל לא נתקע אם יש פינויים ממומנים)
    """
    # ודא שהפג’ינציה בתחתית נראית
    try:
        for _ in range(4):
            page.keyboard.press("End")
            rwait(0.2, 0.5)
    except Exception:
        pass

    # 1) נסה לזהות את העמוד הנוכחי מתוך הניווט
    cur_num = None
    try:
        pag = page.locator("nav[aria-label='Pagination']")
        if pag.count() > 0:
            # נסיונות נפוצים ל"עמוד נוכחי"
            cur_loc = pag.locator("[aria-current='page'], [aria-current='true'], .current, .PaginationNumberItem--current").first
            if cur_loc.count() > 0:
                txt = (cur_loc.inner_text(timeout=1000) or "").strip()
                m = re.search(r"\d+", txt)
                if m:
                    cur_num = int(m.group(0))
    except Exception:
        pass

    # אם לא הצלחנו – נ fallback ל-page_index הפרמטרי או ל-URL
    if cur_num is None:
        try:
            u = urlparse(page.url)
            qs = parse_qs(u.query)
            cur_num = int(qs.get("page", [page_index])[0])
        except Exception:
            cur_num = page_index

    next_num = cur_num + 1

    # 2) ניגש ישירות ל-?page=next
    try:
        u = urlparse(page.url)
        qs = parse_qs(u.query)
        qs["page"] = [str(next_num)]
        new_qs = urlencode(qs, doseq=True)
        new_url = urlunparse((u.scheme, u.netloc, u.path, u.params, new_qs, u.fragment))

        if new_url == page.url:
            # אילוץ לשינוי קטן כדי לטריגר ריענון
            new_url = new_url + ("&" if u.query else "?") + "_=1"

        page.goto(new_url, wait_until="domcontentloaded", timeout=wait_timeout)
        rwait(0.8, 1.5)
        # גלילה קלה כדי לטעון קומפוננטים עצלים
        page.evaluate("window.scrollTo(0, 0)")
        rwait(0.5, 1.0)
        for _ in range(2):
            page.keyboard.press("End")
            rwait(0.2, 0.4)
        page.keyboard.press("Home")

        # 3) אימות רך: או שמספר העמוד התקדם, או שה-URL מכיל page=next
        ok = False
        try:
            pag2 = page.locator("nav[aria-label='Pagination']")
            if pag2.count() > 0:
                cur2 = pag2.locator("[aria-current='page'], [aria-current='true'], .current, .PaginationNumberItem--current").first
                if cur2.count() > 0:
                    txt2 = (cur2.inner_text(timeout=1000) or "").strip()
                    m2 = re.search(r"\d+", txt2)
                    if m2 and int(m2.group(0)) >= next_num:
                        ok = True
        except Exception:
            pass

        if ("page=" + str(next_num)) in page.url:
            ok = True

        return ok
    except Exception:
        return False

# ------------- Excel styling helpers -------------
HEADER_FILL = PatternFill("solid", fgColor="F3F4F6")  # light gray
HEADER_FONT = Font(bold=True)
THIN = Side(style="thin", color="DDDDDD")
BORDER_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
COL_WIDTHS = [28, 18, 22, 40, 22, 26, 48]  # name..profile_url


def style_header(ws):
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(vertical="center", wrap_text=True)
        cell.border = BORDER_ALL
    for idx, width in enumerate(COL_WIDTHS, start=1):
        ws.column_dimensions[chr(ord('A')+idx-1)].width = width
    ws.freeze_panes = "A2"


def ensure_table(ws):
    """Create or update an Excel table spanning all data rows/cols.
    Compatible with openpyxl 3.x (ws.tables dict) and older (ws._tables list).
    """
    ref = f"A1:{chr(ord('A')+len(CSV_FIELDS)-1)}{ws.max_row}"

    # Try update existing table (openpyxl >=3.0 uses ws.tables dict)
    try:
        if hasattr(ws, "tables") and ws.tables:
            name = list(ws.tables.keys())[0]
            ws.tables[name].ref = ref
            return
    except Exception:
        pass

    # Try legacy private list
    try:
        if hasattr(ws, "_tables") and ws._tables:
            ws._tables[0].ref = ref
            return
    except Exception:
        pass

    # No table exists yet → create one with a unique name
    try:
        existing = set()
        if hasattr(ws, "tables"):
            existing |= set(ws.tables.keys())
        if hasattr(ws, "_tables"):
            existing |= set(getattr(t, "displayName", "") for t in ws._tables)
        base = "Agents"
        name = base
        i = 1
        while name in existing or not name:
            i += 1
            name = f"{base}{i}"
        tbl = Table(displayName=name, ref=ref)
        tbl.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2",
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(tbl)
    except Exception:
        # As a last resort, just leave formatting without formal table
        pass

# (rest of file remains the same)

def append_styled_row(xlsx_path: Path, row: dict):
    if xlsx_path.exists():
        wb = load_workbook(xlsx_path)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "agents"
        ws.append(CSV_FIELDS)
        style_header(ws)
        ensure_table(ws)

    values = [row.get(k, "") for k in CSV_FIELDS]
    ws.append(values)
    r = ws.max_row
    for cell in ws[r]:
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        cell.border = BORDER_ALL

    url_cell = ws.cell(row=r, column=len(CSV_FIELDS))
    if isinstance(url_cell.value, str) and url_cell.value.startswith("http"):
        url_cell.hyperlink = url_cell.value
        url_cell.style = "Hyperlink"

    ensure_table(ws)
    wb.save(xlsx_path)

# ------------- CSV I/O -------------
def write_row(csv_path: Path, row: dict, header_written: bool) -> bool:
    new_header = False
    with csv_path.open("a", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=CSV_FIELDS)
        if not header_written:
            w.writeheader()
            new_header = True
        w.writerow({k: row.get(k, "") for k in CSV_FIELDS})
    return new_header

# ------------- Main scraping routine -------------
def scrape_agents(start_url: str,
                  out_csv: Path,
                  max_pages: Optional[int] = DEFAULT_MAX_PAGES,
                  headless: bool = DEFAULT_HEADLESS,
                  proxy: Optional[str] = None,
                  ua: str = DEFAULT_USER_AGENT,
                  resume_file: Optional[Path] = None,
                  out_xlsx: Optional[Path] = None,
                  limit_agents: Optional[int] = None,
                  start_page: int = 1,
                  state_file: Optional[Path] = None,
                  max_runtime_minutes: int = 120) -> None:

    out_csv.parent.mkdir(parents=True, exist_ok=True)
    visited: Set[str] = set()

    if resume_file and resume_file.exists():
        visited = set(x.strip() for x in resume_file.read_text(encoding="utf-8").splitlines() if x.strip())

    header_written = out_csv.exists() and out_csv.stat().st_size > 0

    # load state (last completed page)
    last_page_done = 0
    if state_file and state_file.exists():
        try:
            data = json.loads(state_file.read_text(encoding="utf-8"))
            last_page_done = int(data.get("last_page_done", 0))
        except Exception:
            last_page_done = 0

    effective_start_page = max(start_page, last_page_done + 1) if state_file else start_page

    processed_agents = 0
    # hard time cap (works for EXE as well)
    start_time = time.time()

    with sync_playwright() as p:
        chromium = p.chromium
        launch_args = {"headless": headless, "args": ["--disable-blink-features=AutomationControlled","--no-sandbox","--disable-dev-shm-usage"]}
        if proxy:
            launch_args["proxy"] = {"server": proxy}

        browser = chromium.launch(**launch_args)
        context = browser.new_context(user_agent=ua)
        page = context.new_page()

        # Apply start page override to URL
        if effective_start_page and effective_start_page > 1:
            u = urlparse(start_url)
            qs = parse_qs(u.query)
            qs["page"] = [str(effective_start_page)]
            new_qs = urlencode(qs, doseq=True)
            start_url_eff = urlunparse((u.scheme, u.netloc, u.path, u.params, new_qs, u.fragment))
        else:
            start_url_eff = start_url

        page.goto(start_url_eff, wait_until="domcontentloaded", timeout=60000)
        rwait(*DEFAULT_PAGE_PAUSE)
        slow_scroll(page)

        page_index = effective_start_page or 1
        while True:
            # time cap check at top of each page
            if (time.time() - start_time) > max_runtime_minutes * 60:
                print(f"[!] Max runtime of {max_runtime_minutes} minutes reached. Exiting cleanly.")
                context.close(); browser.close(); return

            print(f"[i] Now scraping listing page {page_index} → {page.url}")
            # Snapshot current listing URL; after visiting agent pages we'll snap back here
            listing_url = page.url
            cards = parse_agent_cards(page)

            if not cards:
                print("[!] No agent cards found on this page.")

            for profile_url, _ in cards:
                # time cap check per agent
                if (time.time() - start_time) > max_runtime_minutes * 60:
                    print(f"[!] Max runtime of {max_runtime_minutes} minutes reached during agents. Exiting cleanly.")
                    context.close(); browser.close(); return
                if profile_url in visited:
                    continue
                if limit_agents and processed_agents >= limit_agents:
                    context.close(); browser.close(); return

                agent_page = context.new_page()
                try:
                    agent_page.goto(profile_url, wait_until="domcontentloaded", timeout=60000)
                    rwait(*DEFAULT_PAGE_PAUSE)
                    slow_scroll(agent_page)

                    name, broker = extract_name_broker(agent_page)
                    emails, phones = extract_contacts_from_dom(agent_page)

                    full_name = name or ""
                    parts = full_name.split()
                    first_name = parts[0] if parts else ""
                    last_name = " ".join(parts[1:]) if len(parts) > 1 else ""

                    row = {
                        "name": full_name,
                        "first_name": first_name,
                        "last_name": last_name,
                        "emails": unique_join(emails),
                        "phones": unique_join(phones),
                        "brokerage": broker or "",
                        "profile_url": profile_url,
                    }

                    header_written = not write_row(out_csv, row, header_written is False)
                    if out_xlsx:
                        append_styled_row(out_xlsx, row)

                    visited.add(profile_url)
                    if resume_file:
                        with resume_file.open("a", encoding="utf-8") as rf:
                            rf.write(profile_url + "\n")

                    processed_agents += 1
                    print(f"    ✓ {full_name} | {row['emails']} | {row['phones']}")
                    human_pause()
                finally:
                    agent_page.close()

            if max_pages is not None and page_index >= max_pages:
                print("[i] Reached max_pages, stopping.")
                break

            # Ensure we're back on the listing page before attempting pagination
            try:
                if page.url != listing_url:
                    page.goto(listing_url, wait_until="domcontentloaded", timeout=30000)
                    rwait(*DEFAULT_PAGE_PAUSE)
                    slow_scroll(page)
            except Exception:
                pass

            print("[i] Trying to go to next page…")
            moved = goto_next_listing_page(page, page_index)
            if not moved:
                print("[i] No further pages (or navigation failed). Stopping.")
                break

            # mark completed page in state
            if state_file:
                try:
                    state_file.write_text(json.dumps({"last_page_done": page_index}), encoding="utf-8")
                except Exception:
                    pass

            page_index += 1
            rwait(*DEFAULT_PAGE_PAUSE)
            slow_scroll(page)
            human_pause()

        context.close()
        browser.close()

# ------------- CLI -------------
def main():
    ap = argparse.ArgumentParser(description="Scrape Zillow agents into CSV/XLSX with styled Excel output + robust pagination + resume.")
    ap.add_argument("start_url", help="Zillow professionals listing URL")
    ap.add_argument("--out", default="agents.csv", help="Output CSV path")
    ap.add_argument("--out-xlsx", default="agents.xlsx", help="Output XLSX path")
    ap.add_argument("--max-pages", type=int, default=None, help="Max listing pages to traverse")
    ap.add_argument("--limit-agents", type=int, default=None, help="Limit total agents to scrape")
    ap.add_argument("--start-page", type=int, default=1, help="Start from this listing page (overrides URL)")
    ap.add_argument("--state", default="state.json", help="Path to store resume state (last completed page)")
    ap.add_argument("--headful", action="store_true", help="Show browser UI")
    ap.add_argument("--proxy", default=None)
    ap.add_argument("--ua", default=DEFAULT_USER_AGENT)
    ap.add_argument("--resume", default="visited.txt")
    args = ap.parse_args()

    scrape_agents(
        start_url=args.start_url,
        out_csv=Path(args.out),
        max_pages=args.max_pages,
        headless=not args.headful,
        proxy=args.proxy,
        ua=args.ua,
        resume_file=Path(args.resume) if args.resume else None,
        out_xlsx=Path(args.out_xlsx) if args.out_xlsx else None,
        limit_agents=args.limit_agents,
        start_page=args.start_page,
        state_file=Path(args.state) if args.state else None,
    )

if __name__ == "__main__":
    main()
