#!/usr/bin/env python3
"""
Verify the built Fall '26 Final Exam Portal.

Static checks (always):
  - no Student ID lookup UI, logic, or wording in index.html / ANNOUNCEMENT.md
  - no 9-digit student IDs anywhere in the outputs
  - embedded JSON parses and matches data/schedule.json
  - 243 sittings, 13 days, 62 same-day pairs, 56 no-sitting-final courses
  - CSAI 205 (and the other unconfirmed slots) are preserved and announced
  - HTML tags are balanced
  - the build is deterministic (rebuilding gives byte-identical files)

Browser checks (with --browser; needs Python Playwright + Chrome/Chromium):
  - no console errors or uncaught exceptions
  - directory, search, filters, course dialog, builder, .ics export,
    same-day pairs, no-sitting-final, announcement dialog
  - no horizontal scroll at phone width

Usage:
  python3 verify_portal.py [--source WORKBOOK.xlsx] [--browser] [--screenshots DIR]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import subprocess
import sys
from html.parser import HTMLParser
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent
HTML = ROOT / "index.html"
JSON_PATH = ROOT / "data" / "schedule.json"
ANNOUNCEMENT = ROOT / "ANNOUNCEMENT.md"
DATA_TAG_RE = re.compile(r'<script id="portal-data" type="application/json">(.*?)</script>', re.DOTALL)
STUDENT_ID_RE = re.compile(r"(?<![0-9a-f])20\d{7}(?![0-9a-f])")
FORBIDDEN = [
    (re.compile(r"student[\s_-]*id", re.I), "the phrase “Student ID”"),
    (re.compile(r'id="lookup', re.I), "a lookup element id"),
    (re.compile(r"hero-student|lookup-results|lookup-form|data-sample-id|studentIndex|lookupStudent", re.I), "lookup code"),
    (re.compile(r'inputmode="numeric"', re.I), "a numeric ID input"),
    (re.compile(r"<form\b", re.I), "a <form>"),
    (re.compile(r"sameDayByStudent|sameDayStudents\"", re.I), "per-student same-day data"),
]
VOID = {"area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "source", "track", "wbr"}

failures: list[str] = []
BUILD_ARGS: list[str] = []


def check(ok: bool, message: str):
    print(f"  {'PASS' if ok else 'FAIL'}  {message}")
    if not ok:
        failures.append(message)


class TagBalance(HTMLParser):
    def __init__(self):
        super().__init__(convert_charrefs=True)
        self.stack: list[tuple[str, int]] = []
        self.errors: list[str] = []

    def handle_starttag(self, tag, attrs):
        if tag not in VOID:
            self.stack.append((tag, self.getpos()[0]))

    def handle_startendtag(self, tag, attrs):
        pass

    def handle_endtag(self, tag):
        if tag in VOID:
            return
        if not self.stack:
            self.errors.append(f"stray </{tag}> at line {self.getpos()[0]}")
            return
        open_tag, line = self.stack.pop()
        if open_tag != tag:
            self.errors.append(f"<{open_tag}> (line {line}) closed by </{tag}> at line {self.getpos()[0]}")


def embedded_text(html: str) -> str:
    match = DATA_TAG_RE.search(html)
    if not match:
        raise SystemExit("index.html has no portal-data block; run build_portal.py first.")
    return match.group(1)


def meta_description(html: str) -> str:
    match = re.search(r'<meta name="description" content="([^"]*)"', html)
    return match.group(1) if match else ""


def file_hashes():
    return {p.name: hashlib.sha256(p.read_bytes()).hexdigest() for p in (HTML, JSON_PATH, ANNOUNCEMENT)}


def static_checks():
    html = HTML.read_text(encoding="utf-8")
    announcement = ANNOUNCEMENT.read_text(encoding="utf-8")
    payload = embedded_text(html)
    check(len(DATA_TAG_RE.findall(html)) == 1, "exactly one embedded portal-data block")
    data = json.loads(payload)
    check(data == json.loads(JSON_PATH.read_text(encoding="utf-8")), "embedded JSON matches data/schedule.json")
    check("<" not in payload, "embedded JSON contains no raw '<' (script-safe)")

    print("\nStudent ID lookup removed")
    shell = html.replace(payload, "")
    for label, text in (("index.html (markup + JS)", shell), ("embedded JSON", payload), ("ANNOUNCEMENT.md", announcement)):
        for pattern, what in FORBIDDEN:
            hit = pattern.search(text)
            check(not hit, f"{label}: no {what}" + (f" (found {hit.group(0)!r})" if hit else ""))
    scrubbed = payload.replace(data["meta"]["sourceSha256"], "")
    for label, text in (("index.html", shell + scrubbed), ("ANNOUNCEMENT.md", announcement),
                        ("data/schedule.json", JSON_PATH.read_text(encoding="utf-8").replace(data["meta"]["sourceSha256"], ""))):
        hit = STUDENT_ID_RE.search(text)
        check(not hit, f"{label}: no 9-digit student IDs" + (f" (found {hit.group(0)})" if hit else ""))
    check(len(html.encode()) < 600_000, f"index.html slimmed to {len(html.encode()):,} bytes (was 1.74 MB with rosters)")

    print("\nData completeness")
    c = data["meta"]["counts"]
    check(len(data["exams"]) == 243 == c["examSittings"], f"243 exam sittings ({len(data['exams'])})")
    check(len(data["days"]) == 13 == c["examDays"], f"13 exam days ({len(data['days'])})")
    check(data["days"][0]["label"] == "SAT 2nd JAN" and data["days"][-1]["label"] == "MON 18th JAN", "days run SAT 2nd JAN → MON 18th JAN")
    check(sum(d["examCount"] for d in data["days"]) == 243, "day counts sum to 243")
    check(len(data["sameDayPairs"]) == 62 == c["sameDayPairs"], f"62 same-day pairs ({len(data['sameDayPairs'])})")
    ids = {e["id"] for e in data["exams"]}
    check(all(p["exam1Id"] in ids and p["exam2Id"] in ids for p in data["sameDayPairs"]), "every pair links to two sittings")
    check(len(data["notScheduled"]) == 56 == c["noSittingFinal"], f"56 no-sitting-final courses ({len(data['notScheduled'])})")
    check(sorted(r["label"] for r in data["reasons"]) == sorted([
        "Submission", "Final in last lab session", "Senior project / internship / training", "No lecture schedule, no midterm"]),
        "four no-sitting-final reasons present")
    check(sum(r["count"] for r in data["reasons"]) == 56, "reason counts sum to 56")
    check(sum(1 for e in data["exams"] if e["roster"]) == 38, "38 sittings carry a room breakdown")
    check(all(e["instructors"] for e in data["exams"]), "every sitting has an instructor value (TBA when blank)")

    print("\nCSAI 205 and other unconfirmed slots")
    by_code = {e["courseCode"]: e for e in data["exams"]}
    e = by_code["CSAI 205"]
    opts = [(o["day"], o["time"]) for o in e["slotConflict"]["options"]]
    check(opts == [("MON 11th JAN", "11:00-13:00"), ("SAT 16th JAN", "08:30-10:30")], f"CSAI 205 slots {opts}")
    check("Exam tab" in e["slotConflict"]["options"][0]["sources"], "CSAI 205 MON 11th JAN slot attributed to the Exam tab")
    check("CSAI_205 room sheet" in e["slotConflict"]["options"][1]["sources"], "CSAI 205 SAT 16th JAN slot attributed to the CSAI_205 sheet")
    check(e["rooms"] == ["G006-B", "G011-B", "G019-B"] and e["students"] == 366 and e["sections"] == 3, "CSAI 205 rooms/366 students/3 sections")
    check(e["severity"] == "critical", "CSAI 205 marked critical")
    e = by_code["CSAI 201"]
    check([(o["day"], o["time"]) for o in e["slotConflict"]["options"]] == [("THU 14th JAN", "13:30-15:30"), ("SUN 17th JAN", "16:00-18:00")],
          "CSAI 201 slots THU 14th JAN 13:30 / SUN 17th JAN 16:00")
    flagged = sorted(x["courseCode"] for x in data["exams"] if x["slotConflict"])
    check(flagged == ["CIE 452", "CSAI 201", "CSAI 205", "CSAI 301", "MATH 103"], f"unconfirmed slots: {flagged}")
    for code in flagged:
        check(f"**{code} —" in announcement, f"announcement lists {code}")
    check("wait for the confirmed slot" in announcement.lower(), "announcement tells students to wait for the confirmed slot")
    check("MON 11th JAN, 11:00–13:00" in announcement and "SAT 16th JAN, 08:30–10:30" in announcement, "announcement shows both CSAI 205 slots")
    overlaps = [(p["course1"], p["course2"]) for p in data["sameDayPairs"] if p["overlap"]]
    check(len(overlaps) == 2 and all("MATSCI 201" in pair for pair in overlaps), f"time clashes: {overlaps}")
    check("Exam time clashes" in announcement, "announcement covers time clashes")
    check(announcement == data["meta"]["announcementMarkdown"], "ANNOUNCEMENT.md matches the in-portal announcement")

    print("\nMarkup")
    parser = TagBalance()
    parser.feed(html)
    parser.close()
    check(not parser.errors and not parser.stack, "tags balanced"
          + (f": {parser.errors[:3]} open={parser.stack[:3]}" if parser.errors or parser.stack else ""))
    dom_ids = re.findall(r'\bid="([^"$]+)"', shell)
    dupes = sorted({i for i in dom_ids if dom_ids.count(i) > 1})
    check(not dupes, f"no duplicate static ids {dupes or ''}")
    for target in ("directory", "builder", "pairs", "integrity"):
        check(f'id="{target}"' in shell, f"#{target} section present")
    check(bool(meta_description(shell)) and "student id" not in meta_description(shell).lower(),
          "meta description is course-sitting framed")

    print("\nDeterminism")
    before = file_hashes()
    result = subprocess.run([sys.executable, str(ROOT / "build_portal.py"), *BUILD_ARGS], capture_output=True, text=True)
    check(result.returncode == 0, "rebuild succeeds" + ("" if result.returncode == 0 else f": {result.stderr.strip()[-300:]}"))
    check(file_hashes() == before, "rebuild produces byte-identical outputs")


def browser_checks(shots: Path | None):
    from playwright.sync_api import sync_playwright

    url = HTML.as_uri()
    with sync_playwright() as pw:
        browser = None
        candidates: list[dict[str, Any]] = [{"channel": "chrome"}, {"executable_path": "/usr/bin/chromium-browser"}, {}]
        for kwargs in candidates:
            try:
                browser = pw.chromium.launch(**kwargs)
                break
            except Exception:  # noqa: BLE001
                continue
        if not browser:
            check(False, "launch a Chromium browser")
            return
        errors: list[str] = []
        ctx = browser.new_context(viewport={"width": 1366, "height": 900}, accept_downloads=True)
        page = ctx.new_page()
        page.on("console", lambda m: errors.append(f"console.{m.type}: {m.text}") if m.type == "error" and "fonts.g" not in m.text else None)
        page.on("pageerror", lambda e: errors.append(f"pageerror: {e}"))
        page.goto(url, wait_until="load")
        page.wait_for_selector(".sit-row")

        print("\nDirectory")
        check(page.locator(".sit-row").count() == 243, f"directory renders 243 rows ({page.locator('.sit-row').count()})")
        check(page.locator("[data-dir-day]").count() == 14, "13 day pills + All days")
        check(page.locator(".sit-day-head").count() == 13, "13 day group headers in chronological view")
        check(page.locator("#dir-time option").count() == 9, "8 time slots + All")
        page.fill("#dir-search", "csai205")
        check(page.locator(".sit-row").count() == 1 and "CSAI 205" in page.inner_text(".sit-row"), "compact search 'csai205' finds CSAI 205")
        row = page.inner_text(".sit-row")
        check("SAT 16th JAN" in row and "Slot not confirmed" in row, "CSAI 205 row shows the alternative slot and flag")
        page.fill("#dir-search", "CSAI 112")
        check(any("CSAI 102 / CSAI 112" in t for t in page.locator(".sit-row").all_inner_texts()), "cross-listed half 'CSAI 112' finds CSAI 102 / CSAI 112")
        page.fill("#dir-search", "G011-B")
        check(page.locator(".sit-row").count() > 5, f"room search G011-B ({page.locator('.sit-row').count()} rows)")
        page.click("#dir-reset")
        page.click('[data-dir-day="MON 18th JAN"]')
        mon18 = next(d["examCount"] for d in json.loads(embedded_text(HTML.read_text()))["days"] if d["label"] == "MON 18th JAN")
        check(page.locator(".sit-row").count() == mon18, f"day pill MON 18th JAN → {mon18} rows")
        page.click("#dir-reset")
        page.select_option("#dir-time", "16:00-18:00")
        check(page.locator(".sit-row").count() == 56, "time slot 16:00–18:00 → 56 rows")
        page.click("#dir-reset")
        page.select_option("#dir-dept", "SPC")
        check(any("REE 208 / SPC 228" in t for t in page.locator(".sit-row").all_inner_texts()), "department SPC includes cross-listed REE 208 / SPC 228")
        page.click("#dir-reset")
        data = json.loads(embedded_text(HTML.read_text()))
        clash_ids = {i for p in data["sameDayPairs"] if p["overlap"] for i in (p["exam1Id"], p["exam2Id"])}
        n_flag = sum(1 for e in data["exams"] if e["slotConflict"] or e["roomCheck"] or e["id"] in clash_ids)
        page.click("#dir-flagged")
        check(page.locator(".sit-row").count() == n_flag, f"flagged only → {n_flag} rows ({page.locator('.sit-row').count()})")
        page.click("#dir-reset")
        check(page.locator(".sit-row").count() == 243, "reset restores 243 rows")
        if shots:
            page.screenshot(path=str(shots / "desktop-top.png"))
            page.locator("#directory").screenshot(path=str(shots / "desktop-directory.png"), timeout=20000)

        print("\nCourse dialog")
        page.fill("#dir-search", "CSAI 205")
        page.click(".sit-row .course-link")
        dlg = page.locator("#course-dialog")
        check(dlg.is_visible(), "course dialog opens")
        text = dlg.inner_text()
        for needle in ("MON 11th JAN · 11:00–13:00", "SAT 16th JAN · 08:30–10:30", "CSAI_205 room sheet", "G006-B", "G019-B", "366", "Wait for the confirmed slot", "Same-day pairs"):
            check(needle.lower() in text.lower(), f"CSAI 205 dialog shows “{needle}”")
        if shots:
            dlg.screenshot(path=str(shots / "dialog-csai205.png"))
        dlg.locator("[data-toggle-exam]").click()
        check(dlg.locator('[data-toggle-exam][aria-pressed="true"]').count() == 1, "dialog Add button switches to Added")
        page.keyboard.press("Escape")
        page.click("#dir-reset")

        print("\nSchedule builder")
        for code in ("CSAI 252", "MATSCI 201", "PHYS 101"):
            page.fill("#finder", code)
            page.locator(f'#finder-results .finder-row:has(.code:text-is("{code}")) [data-toggle-exam]').click()
        timeline = page.inner_text("#timeline")
        alerts = page.inner_text("#builder-alerts")
        check(page.locator(".tl-item").count() == 4, f"4 courses in timeline ({page.locator('.tl-item').count()})")
        check("overlap" in alerts.lower() and "MATSCI 201" in alerts, "builder flags the MATSCI 201 / PHYS 101 overlap")
        check("unconfirmed slot" in alerts and "CSAI 205" in alerts, "builder flags CSAI 205's unconfirmed slot")
        check("30 min gap · back-to-back" in timeline, "builder marks CSAI 252 → CSAI 205 as back-to-back")
        check(page.locator('#dir-list [data-toggle-exam][aria-pressed="true"]').count() == 4, "directory rows show Added for the 4 courses")
        with page.expect_download() as dl:
            page.click("#builder-ics")
        ics = Path(dl.value.path()).read_bytes().decode("utf-8")
        check(ics.count("BEGIN:VEVENT") == 4, "ICS export has 4 events")
        check("[UNCONFIRMED] CSAI 205" in ics and "DTSTART:20270111T110000" in ics, "ICS marks CSAI 205 unconfirmed at the Exam-tab slot")
        check(all(len(line.encode()) <= 75 for line in ics.split("\r\n")), "ICS lines folded to ≤ 75 octets")
        page.emulate_media(media="print")
        check(page.locator("#print-sheet").is_visible() and not page.locator("#directory").is_visible(), "print view shows only the schedule")
        check(page.locator("#print-content tbody tr").count() == 4, "print table has 4 rows")
        page.emulate_media(media="screen")
        if shots:
            page.locator("#builder").screenshot(path=str(shots / "desktop-builder.png"))

        print("\nSame-day pairs & no sitting final")
        check(page.locator("#pairs-list .pair").count() == 62, f"62 pair rows ({page.locator('#pairs-list .pair').count()})")
        page.fill("#pairs-search", "CIE 452")
        check("Exam tab lists SAT 9th JAN" in page.inner_text("#pairs-list"), "CIE 452 pair notes the Exam-tab day mismatch")
        page.fill("#pairs-search", "")
        page.click("#pairs-flagged")
        flagged_pairs = page.locator("#pairs-list .pair").count()
        check(0 < flagged_pairs < 62, f"flagged-only pairs filter ({flagged_pairs})")
        if shots:
            page.locator("#pairs").screenshot(path=str(shots / "desktop-pairs.png"))
        page.click("#tab-no-final")
        check(page.locator("#nf-list .nf-row").count() == 56, "56 no-sitting-final rows")
        page.click('[data-reason="lab"]')
        check(page.locator("#nf-list .nf-row").count() == 17, "reason filter: Final in last lab session → 17")
        page.click('#nf-count [data-reason="all"]')
        page.fill("#nf-search", "ENGL 152")
        check(page.locator("#nf-list .nf-row").count() == 1, "search ENGL 152 → 1 row")

        print("\nAnnouncement")
        page.click(".notice-bar [data-open-announcement]")
        ann = page.inner_text("#announcement-dialog")
        check("Unconfirmed exam slots" in ann and "CSAI 205" in ann, "announcement dialog renders")
        page.keyboard.press("Escape")

        print("\nPhone width")
        mobile = browser.new_context(viewport={"width": 390, "height": 844}, device_scale_factor=2, is_mobile=True, has_touch=True)
        mp = mobile.new_page()
        mp.on("pageerror", lambda e: errors.append(f"mobile pageerror: {e}"))
        mp.goto(url, wait_until="load")
        mp.wait_for_selector(".sit-row")
        overflow = mp.evaluate("document.documentElement.scrollWidth - window.innerWidth")
        check(overflow <= 0, f"no horizontal scroll at 390px (overflow {overflow}px)")
        row_box = mp.locator(".sit-row").first.bounding_box()
        check(row_box and row_box["width"] <= 390, "directory rows fit the phone width")
        if shots:
            mp.screenshot(path=str(shots / "mobile-top.png"))
            mp.locator("#directory").scroll_into_view_if_needed()
            mp.evaluate("document.getElementById('dir-search').value='CSAI 20'; document.getElementById('dir-search').dispatchEvent(new Event('input'))")
            mp.locator("#dir-list").screenshot(path=str(shots / "mobile-directory.png"))
        mobile.close()

        print("\nRuntime errors")
        check(not errors, "no console errors or uncaught exceptions" + (f": {errors[:5]}" if errors else ""))
        browser.close()


def main():
    parser = argparse.ArgumentParser(description="Verify the Fall '26 Final Exam Portal build.")
    parser.add_argument("--browser", action="store_true", help="also run headless-browser checks")
    parser.add_argument("--screenshots", type=Path, help="directory for browser screenshots")
    parser.add_argument("--source", type=Path, help="workbook to rebuild from for the determinism check")
    args = parser.parse_args()
    if args.source:
        BUILD_ARGS.extend(["--source", str(args.source.resolve())])
    print("Static checks")
    static_checks()
    if args.browser:
        if args.screenshots:
            args.screenshots.mkdir(parents=True, exist_ok=True)
        browser_checks(args.screenshots)
    print()
    if failures:
        print(f"{len(failures)} check(s) FAILED")
        sys.exit(1)
    print("All checks passed.")


if __name__ == "__main__":
    main()
