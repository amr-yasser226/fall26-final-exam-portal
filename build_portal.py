#!/usr/bin/env python3
"""
Build the Fall '26 Final Exam Portal.

Reads Fall26_FinalExam_RoomLists.xlsx, validates the workbook structure,
cross-checks every sheet against the Exam tab, and writes:
  - data/schedule.json   (course-level dataset; no student IDs)
  - ANNOUNCEMENT.md      (ready-to-post student announcement)
  - index.html           (injects the JSON into the self-contained portal)

The portal is framed around course sittings. Student IDs in the roster and
Same-Day_Students sheets are read only to validate the workbook and to
cross-check exam slots; they are never written to any output, because the
workbook only has rosters for 38 of 243 sittings and a per-student lookup
would give students an incomplete answer.

The output is deterministic: the same workbook always produces byte-identical
files (no wall-clock timestamps; the workbook's SHA-256 is recorded instead).

Usage:
  python3 build_portal.py [--source WORKBOOK.xlsx] [--html index.html]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from collections import Counter, defaultdict
from datetime import date
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit(
        "openpyxl is required. Install it with:\n"
        "  python3 -m pip install --user openpyxl"
    )

ROOT = Path(__file__).resolve().parent
DEFAULT_SOURCE = ROOT / "Fall26_FinalExam_RoomLists.xlsx"
DATA_DIR = ROOT / "data"
JSON_PATH = DATA_DIR / "schedule.json"
DEFAULT_HTML = ROOT / "index.html"
ANNOUNCEMENT_PATH = ROOT / "ANNOUNCEMENT.md"
PORTAL_URL = "https://amr-yasser226.github.io/fall26-final-exam-portal/"

EXPECTED_SHEETS = 42
EXPECTED_EXAMS = 243
EXPECTED_SAME_DAY_PAIRS = 62
EXPECTED_SAME_DAY_RECORDS = 421
EXPECTED_SAME_DAY_UNIQUE = 385
EXPECTED_NOT_SCHEDULED = 56
EXPECTED_ROSTERS = 38
EXPECTED_DAYS = 13
# Courses whose sheets disagree on the exam day/time. If the workbook is
# corrected (or a new disagreement appears) the build stops so a human
# re-reads the announcement before it goes out.
EXPECTED_SLOT_CONFLICTS = {"CSAI 201", "CSAI 205", "CSAI 301", "CIE 452", "MATH 103"}
EXPECTED_TIME_OVERLAPS = 2
BACK_TO_BACK_GAP_MIN = 30

MONTHS = {
    "JAN": 1,
    "FEB": 2,
    "MAR": 3,
    "APR": 4,
    "MAY": 5,
    "JUN": 6,
    "JUL": 7,
    "AUG": 8,
    "SEP": 9,
    "OCT": 10,
    "NOV": 11,
    "DEC": 12,
}
MONTH_NAMES = {
    1: "January",
    2: "February",
    3: "March",
    4: "April",
    5: "May",
    6: "June",
    7: "July",
    8: "August",
    9: "September",
    10: "October",
    11: "November",
    12: "December",
}
WEEKDAY_NAMES = {
    "MON": "Monday",
    "TUE": "Tuesday",
    "WED": "Wednesday",
    "THU": "Thursday",
    "FRI": "Friday",
    "SAT": "Saturday",
    "SUN": "Sunday",
}

DAY_RE = re.compile(
    r"^(SAT|SUN|MON|TUE|WED|THU|FRI)\s+(\d{1,2})(?:st|nd|rd|th)\s+([A-Z]{3})$",
    re.IGNORECASE,
)
TIME_RE = re.compile(r"^(\d{1,2}):(\d{2})\s*-\s*(\d{1,2}):(\d{2})$")
ROOM_HEADER_RE = re.compile(
    r"^Room:\s*(?P<room>.+?)\s*\|\s*(?P<students>\d+)\s*students\s*\|\s*cap:\s*(?P<capacity>\d+)\s*$",
    re.IGNORECASE,
)
STUDENT_ID_RE = re.compile(r"^\d{9}$")

REASON_GROUPS = {
    "no final exam (submission)": ("submission", "Submission"),
    "final in last lab session": ("lab", "Final in last lab session"),
    "Senior project / internship / training": (
        "project",
        "Senior project / internship / training",
    ),
    "no lecture schedule, no midterm": (
        "no-lecture",
        "No lecture schedule, no midterm",
    ),
}
REASON_ORDER = {"submission": 0, "lab": 1, "project": 2, "no-lecture": 3}
REASON_GUIDANCE = {
    "submission": "Complete and submit your final work as your instructor directs.",
    "lab": "Your final is held in the last lab session. Attend it.",
    "project": "Follow your supervisor’s schedule and deadlines.",
    "no-lecture": "Confirm what is required with your instructor.",
}

SEVERITY_RANK = {"critical": 0, "warning": 1, "info": 2}


def norm_ws(value) -> str:
    """Collapse all whitespace runs and trim."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def norm_key(value) -> str:
    return norm_ws(value).upper()


def norm_id(value) -> str:
    """Normalize a student ID to a plain 9-digit string (validation only)."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not value.is_integer():
            return ""
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def norm_section(value) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return ""
    if isinstance(value, (int, float)):
        if isinstance(value, float) and not value.is_integer():
            return str(value).strip()
        return str(int(value))
    text = str(value).strip()
    if text.endswith(".0") and text[:-2].isdigit():
        text = text[:-2]
    return text


def int_value(value, default: int = 0) -> int:
    if value is None or value == "":
        return default
    try:
        return int(float(value))
    except (TypeError, ValueError):
        return default


def split_codes(code: str) -> list[str]:
    """Split a combined course code on slashes, preserving display spacing."""
    parts = [norm_ws(part) for part in re.split(r"\s*/\s*", norm_ws(code))]
    return [part for part in parts if part]


def dept_of(code: str) -> str:
    first = norm_ws(code)
    return first.split(" ")[0].upper() if first else "OTHER"


def parse_day_label(label: str) -> dict:
    text = norm_ws(label).upper()
    match = DAY_RE.match(text)
    if not match:
        raise ValueError(f"Unrecognized exam day label: {label!r}")
    weekday, day_text, month_text = match.groups()
    day_num = int(day_text)
    month_num = MONTHS[month_text]
    year = 2027  # Fall '26 -> January 2027 exam cycle
    d = date(year, month_num, day_num)
    if d.strftime("%a").upper() != weekday:
        raise ValueError(
            f"Day label {label!r} does not match calendar weekday "
            f"({d.strftime('%A')})"
        )
    return {
        "label": norm_ws(label),
        "weekday": weekday,
        "weekdayLong": WEEKDAY_NAMES[weekday],
        "day": day_num,
        "month": month_num,
        "year": year,
        "iso": d.isoformat(),
        "display": f"{WEEKDAY_NAMES[weekday]} {day_num} {MONTH_NAMES[month_num]} {year}",
        "short": f"{weekday.title()} {day_num} {MONTH_NAMES[month_num][:3]}",
    }


def parse_time_range(value: str) -> dict:
    text = norm_ws(value)
    match = TIME_RE.match(text)
    if not match:
        raise ValueError(f"Unrecognized time range: {value!r}")
    start_h, start_m, end_h, end_m = (int(part) for part in match.groups())
    if not (0 <= start_h <= 23 and 0 <= end_h <= 23):
        raise ValueError(f"Invalid time range: {value!r}")
    if not (0 <= start_m <= 59 and 0 <= end_m <= 59):
        raise ValueError(f"Invalid time range: {value!r}")
    start = f"{start_h:02d}:{start_m:02d}"
    end = f"{end_h:02d}:{end_m:02d}"
    if start_h * 60 + start_m >= end_h * 60 + end_m:
        raise ValueError(f"Time range ends before it starts: {value!r}")
    return {
        "label": f"{start}-{end}",
        "start": start,
        "end": end,
        "startMin": start_h * 60 + start_m,
        "endMin": end_h * 60 + end_m,
    }


def try_time(value: str):
    try:
        return parse_time_range(value)
    except ValueError:
        return None


def normalize_room(room: str) -> str:
    """Normalize room codes for comparison (G35-B -> G035-B)."""
    text = norm_ws(room).upper()
    match = re.match(r"^([A-Z]+)(\d+)(.*)$", text)
    if match:
        letters, number, suffix = match.groups()
        return f"{letters}{number.zfill(3)}{suffix}"
    return text


def section_sort_key(section: str):
    text = norm_ws(section)
    return (0, int(text), "") if text.isdigit() else (1, 0, text)


def section_range(sections: list[str]) -> str:
    ordered = sorted({norm_ws(s) for s in sections if norm_ws(s)}, key=section_sort_key)
    if not ordered:
        return "—"
    if len(ordered) == 1:
        return ordered[0]
    if all(s.isdigit() for s in ordered):
        numbers = [int(s) for s in ordered]
        if numbers == list(range(numbers[0], numbers[-1] + 1)):
            return f"{numbers[0]}–{numbers[-1]}"
    return ", ".join(ordered)


def en_dash(time_label: str) -> str:
    return time_label.replace("-", "–")


def rows_of(ws, width: int):
    """Non-empty data rows below the header row."""
    rows = []
    for row in range(2, ws.max_row + 1):
        values = [ws.cell(row, col).value for col in range(1, width + 1)]
        if all(value is None or norm_ws(value) == "" for value in values):
            continue
        rows.append(values)
    return rows


# ---------------------------------------------------------------------------
# Workbook parsing
# ---------------------------------------------------------------------------


def load_workbook(source: Path):
    if not source.exists():
        raise SystemExit(f"Workbook not found: {source}")
    wb = openpyxl.load_workbook(source, data_only=True)
    if len(wb.sheetnames) != EXPECTED_SHEETS:
        raise SystemExit(
            f"Expected {EXPECTED_SHEETS} sheets, found {len(wb.sheetnames)}."
        )
    for name in ("Exam", "Same-Day_courses", "Same-Day_Students", "Not Scheduled"):
        if name not in wb.sheetnames:
            raise SystemExit(f"Missing required sheet: {name}")
    return wb


def parse_exam_sheet(ws):
    raw_rows = rows_of(ws, 8)
    if len(raw_rows) != EXPECTED_EXAMS:
        raise SystemExit(
            f"Exam sheet: expected {EXPECTED_EXAMS} rows, found {len(raw_rows)}."
        )

    day_info = {}
    for values in raw_rows:
        label = norm_ws(values[0])
        if label not in day_info:
            day_info[label] = parse_day_label(label)
    if len(day_info) != EXPECTED_DAYS:
        raise SystemExit(
            f"Exam sheet: expected {EXPECTED_DAYS} exam days, found {len(day_info)}."
        )
    days_sorted = sorted(day_info.values(), key=lambda item: item["iso"])
    for order, info in enumerate(days_sorted, start=1):
        info["order"] = order

    exams = []
    seen_codes = set()
    for values in raw_rows:
        day = day_info[norm_ws(values[0])]
        time_data = parse_time_range(values[1])
        course_code = norm_ws(values[2])
        if not course_code:
            raise SystemExit(f"Exam sheet: blank course code in row {values!r}")
        if norm_key(course_code) in seen_codes:
            raise SystemExit(f"Exam sheet: duplicate course code {course_code!r}")
        seen_codes.add(norm_key(course_code))
        codes = split_codes(course_code)
        rooms = [norm_ws(part) for part in str(values[7] or "").split(",")]
        exams.append(
            {
                "id": "",
                "day": day["label"],
                "dayOrder": day["order"],
                "dayIso": day["iso"],
                "time": time_data["label"],
                "timeStart": time_data["start"],
                "timeEnd": time_data["end"],
                "startMin": time_data["startMin"],
                "endMin": time_data["endMin"],
                "courseCode": course_code,
                "courseCodes": codes,
                "courseTitle": norm_ws(values[3]) or "Untitled course",
                "sections": int_value(values[4], 1),
                "instructors": norm_ws(values[5]) or "TBA",
                "students": int_value(values[6], 0),
                "rooms": [room for room in rooms if room],
                "departments": sorted({dept_of(code) for code in codes}),
                "roster": None,
                "slotConflict": None,
                "roomCheck": None,
                "countNote": None,
                "severity": None,
                "pairIds": [],
            }
        )

    exams.sort(
        key=lambda item: (
            item["dayOrder"],
            item["startMin"],
            item["endMin"],
            item["courseCode"],
        )
    )
    for index, exam in enumerate(exams, start=1):
        exam["id"] = f"ex-{index:03d}"
    return exams, days_sorted


def parse_same_day_courses(ws, exam_by_code, day_info):
    rows = rows_of(ws, 4)
    if len(rows) != EXPECTED_SAME_DAY_PAIRS:
        raise SystemExit(
            f"Same-Day_courses: expected {EXPECTED_SAME_DAY_PAIRS} rows, "
            f"found {len(rows)}."
        )

    pairs = []
    for index, values in enumerate(rows, start=1):
        day_label = norm_ws(values[0])
        pair_text = norm_ws(values[1])
        time_text = norm_ws(values[2])
        parts = [norm_ws(part) for part in pair_text.split("→")]
        if len(parts) != 2 or not all(parts):
            raise SystemExit(f"Malformed same-day pair row {index}: {pair_text!r}")
        if day_label not in day_info:
            raise SystemExit(f"Same-Day_courses row {index}: unknown day {day_label!r}")
        course1, course2 = parts
        exam1 = exam_by_code.get(norm_key(course1))
        exam2 = exam_by_code.get(norm_key(course2))
        if not exam1 or not exam2:
            raise SystemExit(
                f"Same-Day_courses row {index}: {pair_text!r} not found in Exam tab."
            )
        time_parts = [norm_ws(part) for part in time_text.split("→")]
        sheet1 = try_time(time_parts[0]) if len(time_parts) == 2 else None
        sheet2 = try_time(time_parts[1]) if len(time_parts) == 2 else None
        pairs.append(
            {
                "id": f"sdp-{index:03d}",
                "day": day_label,
                "dayOrder": day_info[day_label]["order"],
                "exam1Id": exam1["id"],
                "exam2Id": exam2["id"],
                "course1": exam1["courseCode"],
                "course2": exam2["courseCode"],
                "sheetTime1": sheet1["label"] if sheet1 else None,
                "sheetTime2": sheet2["label"] if sheet2 else None,
                "sheetTimeRaw": time_text,
                "sharedStudents": int_value(values[3], 0),
            }
        )
    return pairs


def parse_same_day_students(ws, exam_by_code, day_info):
    """Validate the per-student same-day sheet and return slot claims only.

    Student IDs never leave this function.
    """
    rows = rows_of(ws, 6)
    if len(rows) != EXPECTED_SAME_DAY_RECORDS:
        raise SystemExit(
            f"Same-Day_Students: expected {EXPECTED_SAME_DAY_RECORDS} rows, "
            f"found {len(rows)}."
        )
    unique_ids = set()
    claims = []  # (exam, day_label, time_label)
    for index, values in enumerate(rows, start=1):
        student_id = norm_id(values[0])
        if not STUDENT_ID_RE.match(student_id):
            raise SystemExit(f"Same-Day_Students row {index}: invalid student ID")
        unique_ids.add(student_id)
        day_label = norm_ws(values[1])
        if day_label not in day_info:
            raise SystemExit(f"Same-Day_Students row {index}: unknown day {day_label!r}")
        for code_value, time_value in ((values[2], values[3]), (values[4], values[5])):
            exam = exam_by_code.get(norm_key(code_value))
            if not exam:
                raise SystemExit(
                    f"Same-Day_Students row {index}: {norm_ws(code_value)!r} "
                    "not found in Exam tab."
                )
            time_data = try_time(time_value)
            if time_data:
                claims.append((exam, day_label, time_data["label"]))
    if len(unique_ids) != EXPECTED_SAME_DAY_UNIQUE:
        raise SystemExit(
            f"Same-Day_Students: expected {EXPECTED_SAME_DAY_UNIQUE} unique students, "
            f"found {len(unique_ids)}."
        )
    return claims, len(rows), len(unique_ids)


def parse_not_scheduled(ws):
    rows = rows_of(ws, 4)
    if len(rows) != EXPECTED_NOT_SCHEDULED:
        raise SystemExit(
            f"Not Scheduled: expected {EXPECTED_NOT_SCHEDULED} rows, found {len(rows)}."
        )
    courses = []
    for index, values in enumerate(rows, start=1):
        reason = norm_ws(values[3])
        if reason not in REASON_GROUPS:
            raise SystemExit(f"Not Scheduled row {index}: unknown reason {reason!r}")
        group, label = REASON_GROUPS[reason]
        courses.append(
            {
                "id": f"ns-{index:03d}",
                "courseCode": norm_ws(values[0]),
                "courseName": norm_ws(values[1]),
                "students": int_value(values[2], 0),
                "reasonGroup": group,
                "reasonLabel": label,
            }
        )
    courses.sort(
        key=lambda item: (REASON_ORDER.get(item["reasonGroup"], 99), item["courseCode"])
    )
    return courses


def parse_rosters(wb, exam_by_code):
    """Summarize each room roster sheet. Only aggregates are kept."""
    roster_sheets = wb.sheetnames[4:]
    if len(roster_sheets) != EXPECTED_ROSTERS:
        raise SystemExit(
            f"Expected {EXPECTED_ROSTERS} room roster sheets, found {len(roster_sheets)}."
        )

    for sheet_name in roster_sheets:
        ws = wb[sheet_name]
        top_text = norm_ws(ws.cell(1, 1).value)
        parts = [norm_ws(part) for part in top_text.split("|")]
        if len(parts) != 4:
            raise SystemExit(f"Roster {sheet_name}: malformed header row: {top_text!r}")
        course_code, roster_day, roster_time, students_text = parts
        students_match = re.search(r"(\d+)", students_text)
        if not students_match:
            raise SystemExit(f"Roster {sheet_name}: cannot read header student count.")
        parse_day_label(roster_day)
        roster_time_data = parse_time_range(roster_time)

        exam = exam_by_code.get(norm_key(course_code))
        if not exam:
            raise SystemExit(
                f"Roster {sheet_name}: course {course_code!r} not found in Exam sheet."
            )
        if exam["roster"]:
            raise SystemExit(f"Roster {sheet_name}: second roster for {course_code}.")

        rooms = []
        all_ids = set()
        assignment_keys = set()
        entry_count = 0
        for col in range(1, ws.max_column + 1):
            value = ws.cell(2, col).value
            if not (isinstance(value, str) and value.strip().startswith("Room:")):
                continue
            match = ROOM_HEADER_RE.match(norm_ws(value))
            if not match:
                raise SystemExit(
                    f"Roster {sheet_name}: malformed room header at column {col}: {value!r}"
                )
            if (
                norm_key(ws.cell(3, col + 1).value) != "STUDENT ID"
                or norm_key(ws.cell(3, col + 2).value) != "SECTION"
            ):
                raise SystemExit(
                    f"Roster {sheet_name}: expected Student ID/Section headers "
                    f"at column {col + 1}/{col + 2}."
                )
            room_name = norm_ws(match.group("room"))
            room_ids = set()
            sections = set()
            for row in range(4, ws.max_row + 1):
                id_value = ws.cell(row, col + 1).value
                section_value = ws.cell(row, col + 2).value
                if id_value is None and section_value is None:
                    continue
                student_id = norm_id(id_value)
                if not STUDENT_ID_RE.match(student_id):
                    raise SystemExit(
                        f"Roster {sheet_name}: invalid student ID in row {row}."
                    )
                section = norm_section(section_value)
                entry_count += 1
                room_ids.add(student_id)
                all_ids.add(student_id)
                assignment_keys.add((student_id, room_name, section))
                if section:
                    sections.add(section)
            ordered_sections = sorted(sections, key=section_sort_key)
            rooms.append(
                {
                    "room": room_name,
                    "students": len(room_ids),
                    "statedStudents": int(match.group("students")),
                    "capacity": int(match.group("capacity")),
                    "sections": ordered_sections,
                    "sectionRange": section_range(ordered_sections),
                }
            )
        if not rooms:
            raise SystemExit(f"Roster {sheet_name}: no room headers found.")

        exam["roster"] = {
            "sheet": sheet_name,
            "headerDay": roster_day,
            "headerTime": roster_time_data["label"],
            "headerStudents": int(students_match.group(1)),
            "uniqueStudents": len(all_ids),
            "rowCount": entry_count,
            "duplicateRows": entry_count - len(assignment_keys),
            "rooms": rooms,
        }


# ---------------------------------------------------------------------------
# Cross-sheet checks
# ---------------------------------------------------------------------------


def attach_slot_conflicts(exams, pairs, student_claims, day_info):
    """Collect every (day, time) each sheet claims for a course.

    A course is flagged when the sheets do not all agree on one slot.
    """
    claims = defaultdict(lambda: defaultdict(list))  # exam id -> (day, time) -> sources

    def add(exam, day_label, time_label, source):
        sources = claims[exam["id"]][(day_label, time_label)]
        if source not in sources:
            sources.append(source)

    by_id = {exam["id"]: exam for exam in exams}
    for exam in exams:
        add(exam, exam["day"], exam["time"], "Exam tab")
        if exam["roster"]:
            add(
                exam,
                exam["roster"]["headerDay"],
                exam["roster"]["headerTime"],
                f"{exam['roster']['sheet']} room sheet",
            )
    for pair in pairs:
        for key in ("1", "2"):
            sheet_time = pair[f"sheetTime{key}"]
            if sheet_time:
                add(by_id[pair[f"exam{key}Id"]], pair["day"], sheet_time, "Same-Day_courses sheet")
    for exam, day_label, time_label in student_claims:
        add(exam, day_label, time_label, "Same-Day_Students sheet")

    for exam in exams:
        options = claims[exam["id"]]
        if len(options) < 2:
            continue
        built = []
        for (day_label, time_label), sources in options.items():
            day = day_info[day_label] if day_label in day_info else parse_day_label(day_label)
            time_data = parse_time_range(time_label)
            built.append(
                {
                    "day": day_label,
                    "dayIso": day["iso"],
                    "time": time_label,
                    "startMin": time_data["startMin"],
                    "endMin": time_data["endMin"],
                    "sources": sources,
                }
            )
        # Exam tab first, then chronological.
        built.sort(key=lambda o: (0 if "Exam tab" in o["sources"] else 1, o["dayIso"], o["startMin"]))
        exam["slotConflict"] = {"options": built}


def attach_room_checks(exams):
    for exam in exams:
        roster = exam["roster"]
        if not roster:
            continue
        exam_rooms = {normalize_room(room) for room in exam["rooms"]}
        sheet_rooms = {normalize_room(room["room"]) for room in roster["rooms"]}
        if exam_rooms != sheet_rooms:
            exam["roomCheck"] = {
                "examRooms": exam["rooms"],
                "sheetRooms": [room["room"] for room in roster["rooms"]],
                "onlyExamTab": sorted(exam_rooms - sheet_rooms),
                "onlyRoomSheet": sorted(sheet_rooms - exam_rooms),
            }
        notes = []
        if exam["students"] != roster["headerStudents"] or roster["headerStudents"] != roster["uniqueStudents"]:
            notes.append(
                f"The Exam tab lists {exam['students']} students; the {roster['sheet']} "
                f"room sheet header says {roster['headerStudents']} and its rows hold "
                f"{roster['uniqueStudents']} students."
            )
        if roster["duplicateRows"]:
            notes.append(
                f"The {roster['sheet']} room sheet repeats {roster['duplicateRows']} "
                "rows; room counts above are de-duplicated."
            )
        if notes:
            exam["countNote"] = " ".join(notes)


def enrich_pairs(pairs, exams_by_id):
    for pair in pairs:
        exam1 = exams_by_id[pair["exam1Id"]]
        exam2 = exams_by_id[pair["exam2Id"]]
        exam1["pairIds"].append(pair["id"])
        exam2["pairIds"].append(pair["id"])
        same_day = exam1["day"] == pair["day"] and exam2["day"] == pair["day"]
        pair["examTabSameDay"] = same_day
        if same_day:
            first, second = sorted((exam1, exam2), key=lambda e: (e["startMin"], e["endMin"]))
            pair["overlap"] = first["endMin"] > second["startMin"]
            pair["gapMin"] = None if pair["overlap"] else second["startMin"] - first["endMin"]
        else:
            pair["overlap"] = False
            pair["gapMin"] = None
        pair["unconfirmed"] = bool(exam1["slotConflict"] or exam2["slotConflict"])
    pairs.sort(
        key=lambda p: (
            p["dayOrder"],
            min(exams_by_id[p["exam1Id"]]["startMin"], exams_by_id[p["exam2Id"]]["startMin"]),
            p["course1"],
            p["course2"],
        )
    )


def build_integrity(exams, pairs, exams_by_id):
    items = []
    for exam in exams:
        if exam["slotConflict"]:
            items.append(
                {
                    "kind": "slot",
                    "severity": "critical",
                    "examIds": [exam["id"]],
                    "title": f"{exam['courseCode']}: exam slot not confirmed",
                    "lines": [
                        f"{o['day']} · {en_dash(o['time'])} ({', '.join(o['sources'])})"
                        for o in exam["slotConflict"]["options"]
                    ],
                }
            )
    for pair in pairs:
        if pair["overlap"]:
            a, b = exams_by_id[pair["exam1Id"]], exams_by_id[pair["exam2Id"]]
            items.append(
                {
                    "kind": "overlap",
                    "severity": "critical",
                    "examIds": [a["id"], b["id"]],
                    "title": f"{a['courseCode']} and {b['courseCode']} overlap on {pair['day']}",
                    "lines": [
                        f"{a['courseCode']}: {en_dash(a['time'])}",
                        f"{b['courseCode']}: {en_dash(b['time'])}",
                        f"{pair['sharedStudents']} student(s) registered in both "
                        "(Same-Day_courses sheet).",
                    ],
                }
            )
    for exam in exams:
        check = exam["roomCheck"]
        if check:
            lines = [
                f"Exam tab: {', '.join(check['examRooms']) or '—'}",
                f"{exam['roster']['sheet']} room sheet: {', '.join(check['sheetRooms']) or '—'}",
            ]
            items.append(
                {
                    "kind": "rooms",
                    "severity": "warning",
                    "examIds": [exam["id"]],
                    "title": f"{exam['courseCode']}: room lists differ",
                    "lines": lines,
                }
            )
    for exam in exams:
        if exam["countNote"]:
            items.append(
                {
                    "kind": "count",
                    "severity": "info",
                    "examIds": [exam["id"]],
                    "title": f"{exam['courseCode']}: student count note",
                    "lines": [exam["countNote"]],
                }
            )
    items.sort(key=lambda item: (SEVERITY_RANK[item["severity"]], item["kind"] != "slot", item["title"]))
    for index, item in enumerate(items, start=1):
        item["id"] = f"note-{index:03d}"
    return items


def assign_severity(exams, pairs):
    overlapping = set()
    for pair in pairs:
        if pair["overlap"]:
            overlapping.update((pair["exam1Id"], pair["exam2Id"]))
    for exam in exams:
        if exam["slotConflict"] or exam["id"] in overlapping:
            exam["severity"] = "critical"
        elif exam["roomCheck"]:
            exam["severity"] = "warning"
        elif exam["countNote"]:
            exam["severity"] = "info"


# ---------------------------------------------------------------------------
# Announcement
# ---------------------------------------------------------------------------


def option_text(option):
    return f"{option['day']}, {en_dash(option['time'])}"


def source_text(option):
    """Short provenance for the announcement; the portal shows every source."""
    sources = option["sources"]
    if "Exam tab" in sources:
        return "Exam tab"
    sheets = [s for s in sources if s.endswith("room sheet")]
    return sheets[0] if sheets else "Same-Day sheets"


def render_announcement(dataset) -> str:
    counts = dataset["meta"]["counts"]
    exams = dataset["exams"]
    by_id = {exam["id"]: exam for exam in exams}
    slot_exams = sorted(
        (exam for exam in exams if exam["slotConflict"]),
        key=lambda e: (e["slotConflict"]["options"][0]["dayIso"], e["startMin"], e["courseCode"]),
    )
    overlap_pairs = [pair for pair in dataset["sameDayPairs"] if pair["overlap"]]
    room_exams = [exam for exam in exams if exam["roomCheck"]]
    window = dataset["meta"]["examWindow"]

    lines = [
        "# Fall ’26 Final Exams — Schedule Portal Now Live",
        "",
        f"**Exam window:** {window['startDisplay']} – {window['endDisplay']}",
        f"**In the portal:** {counts['examSittings']} exam sittings · {counts['examDays']} exam days · "
        f"{counts['sameDayPairs']} same-day course pairs · {counts['noSittingFinal']} courses without a sitting final",
        "",
        f"**Open the portal:** {PORTAL_URL}",
        "",
        "The **Fall ’26 Final Exam Portal** puts every exam sitting from the official workbook in one searchable directory. Use it to:",
        "",
        "- Find each of your courses by **course code, title, instructor, or room**, and filter by day, department, or time slot.",
        f"- Open a course to see its day, time, rooms, sections, and student count. {counts['roomBreakdowns']} courses also show a room-by-section breakdown.",
        "- Add your courses to **My exam schedule** to see them day by day, spot same-day, back-to-back, and overlapping exams, then print the list or export it to your calendar (`.ics`).",
        "- Check the **Same-day pairs** and **No sitting final** lists.",
        "",
        "Search for every course you are registered in, one at a time. A course you can’t find may be on the **No sitting final** list.",
        "",
        "## Unconfirmed exam slots: wait for the confirmed slot",
        "",
        f"For these {len(slot_exams)} courses, the official workbook lists **two different slots**. "
        "**Don’t plan around either one yet.** Wait until your instructor or the Registrar confirms the slot.",
        "",
    ]
    for exam in slot_exams:
        options = exam["slotConflict"]["options"]
        alternatives = " **or** ".join(
            f"{option_text(o)} ({source_text(o)})" for o in options
        )
        lines.append(
            f"- **{exam['courseCode']} — {exam['courseTitle']}:** {alternatives}. "
            f"Room{'s' if len(exam['rooms']) != 1 else ''} {', '.join(exam['rooms'])} · {exam['students']} students · "
            f"{exam['sections']} section{'s' if exam['sections'] != 1 else ''}."
        )
    lines += [
        "",
        "If you take one of these courses, check it against your other exams on **every** slot listed. "
        "The portal’s schedule builder does this for you and warns you if either slot would clash.",
        "",
    ]
    if overlap_pairs:
        lines += [
            "## Exam time clashes",
            "",
            "The workbook schedules these exams on the same day at overlapping times:",
            "",
        ]
        for pair in overlap_pairs:
            a, b = by_id[pair["exam1Id"]], by_id[pair["exam2Id"]]
            lines.append(
                f"- **{pair['day']}:** {a['courseCode']} ({en_dash(a['time'])}) overlaps "
                f"{b['courseCode']} ({en_dash(b['time'])}). "
                f"{pair['sharedStudents']} student{'s are' if pair['sharedStudents'] != 1 else ' is'} registered in both."
            )
        lines += [
            "",
            "If you are registered in both courses, contact both instructors and the Registrar **now**. "
            "Wait for the confirmed slot before you plan that day.",
            "",
        ]
    if room_exams:
        codes = ", ".join(exam["courseCode"] for exam in room_exams)
        lines += [
            "## Rooms still being finalized",
            "",
            f"For **{codes}**, the room list on the Exam tab doesn’t match the room sheet. "
            "Check your room again shortly before the exam and go to the room your instructor confirms.",
            "",
        ]
    lines += [
        "## Same-day exams",
        "",
        "Two exams on one day are not a clash if their times don’t overlap. But many same-day pairs are back-to-back, "
        "with only a 30-minute gap. Plan how you will get between rooms, and bring what you need for both exams.",
        "",
        "## Courses without a sitting final",
        "",
        f"These {counts['noSittingFinal']} courses have no written sitting exam. Follow the reason shown in the portal:",
        "",
    ]
    for group, label in (
        ("submission", "Submission"),
        ("lab", "Final in last lab session"),
        ("project", "Senior project / internship / training"),
        ("no-lecture", "No lecture schedule, no midterm"),
    ):
        lines.append(f"- **{label}:** {REASON_GUIDANCE[group]}")
    lines += [
        "",
        "## Before you book travel",
        "",
        "Dates, times, and rooms can still change. The portal is a convenience built from the official Fall ’26 workbook, "
        "and it is not the final word. Confirm with your instructor and the Registrar before you book travel or make other plans, "
        "and check again in the week before your exams. If a course shows a warning in the portal, treat it as unresolved until it is confirmed.",
        "",
        "— Fall ’26 Final Examination Team",
        "",
    ]
    return "\n".join(lines)


# ---------------------------------------------------------------------------
# Dataset
# ---------------------------------------------------------------------------


def build_dataset(wb, source: Path):
    exams, days = parse_exam_sheet(wb["Exam"])
    exam_by_code = {norm_key(exam["courseCode"]): exam for exam in exams}
    exams_by_id = {exam["id"]: exam for exam in exams}
    day_info = {day["label"]: day for day in days}

    pairs = parse_same_day_courses(wb["Same-Day_courses"], exam_by_code, day_info)
    student_claims, same_day_records, same_day_unique = parse_same_day_students(
        wb["Same-Day_Students"], exam_by_code, day_info
    )
    not_scheduled = parse_not_scheduled(wb["Not Scheduled"])
    parse_rosters(wb, exam_by_code)

    attach_slot_conflicts(exams, pairs, student_claims, day_info)
    attach_room_checks(exams)
    enrich_pairs(pairs, exams_by_id)
    assign_severity(exams, pairs)
    integrity = build_integrity(exams, pairs, exams_by_id)

    day_counts = Counter(exam["day"] for exam in exams)
    pair_day_counts = Counter(pair["day"] for pair in pairs)
    day_objects = [
        {
            **day,
            "examCount": day_counts.get(day["label"], 0),
            "pairCount": pair_day_counts.get(day["label"], 0),
        }
        for day in days
    ]

    times = {}
    for exam in exams:
        slot = times.setdefault(
            exam["time"],
            {"label": exam["time"], "startMin": exam["startMin"], "endMin": exam["endMin"], "examCount": 0},
        )
        slot["examCount"] += 1
    time_objects = sorted(times.values(), key=lambda t: (t["startMin"], t["endMin"]))

    dept_counts = Counter(dept for exam in exams for dept in exam["departments"])
    departments = [{"code": code, "count": count} for code, count in sorted(dept_counts.items())]

    reason_counts = Counter(course["reasonGroup"] for course in not_scheduled)
    reasons = [
        {
            "group": group,
            "label": label,
            "guidance": REASON_GUIDANCE[group],
            "count": reason_counts.get(group, 0),
        }
        for group, label in sorted(set(REASON_GROUPS.values()), key=lambda gl: REASON_ORDER[gl[0]])
    ]

    severity_counts = Counter(item["severity"] for item in integrity)
    counts = {
        "examSittings": len(exams),
        "examDays": len(days),
        "timeSlots": len(time_objects),
        "departments": len(departments),
        "roomBreakdowns": sum(1 for exam in exams if exam["roster"]),
        "sameDayPairs": len(pairs),
        "sameDayPairDays": len(pair_day_counts),
        "sameDayStudentRecords": same_day_records,
        "sameDayUniqueStudents": same_day_unique,
        "noSittingFinal": len(not_scheduled),
        "noSittingFinalEnrollments": sum(course["students"] for course in not_scheduled),
        "slotConflicts": sum(1 for exam in exams if exam["slotConflict"]),
        "timeOverlaps": sum(1 for pair in pairs if pair["overlap"]),
        "roomDifferences": sum(1 for exam in exams if exam["roomCheck"]),
        "countNotes": sum(1 for exam in exams if exam["countNote"]),
        "notesCritical": severity_counts.get("critical", 0),
        "notesWarning": severity_counts.get("warning", 0),
        "notesInfo": severity_counts.get("info", 0),
    }

    data_notes = [
        "Every sitting comes from the Exam tab. Room-by-section breakdowns come from the "
        f"{counts['roomBreakdowns']} room sheets; the other {counts['examSittings'] - counts['roomBreakdowns']} "
        "sittings list rooms only.",
        "Each exam’s day and time are checked against the room sheet header, the Same-Day_courses sheet, "
        "and the Same-Day_Students sheet. If any of them disagree, the course is marked "
        "“Slot not confirmed” and every candidate slot is shown.",
        "Same-day pairs, shared-student counts, and time gaps come from the Same-Day_courses sheet. "
        "Overlaps and gaps are worked out from Exam-tab times.",
        "Student counts can differ by a few between the Exam tab and a room sheet. These are listed as count notes.",
        "Blank instructors in the Exam tab are shown as TBA.",
        "The portal works course by course: search for each course you are registered in.",
    ]

    first, last = day_objects[0], day_objects[-1]
    meta = {
        "term": "Fall ’26",
        "examCycle": "Fall 2026 → January 2027",
        "sourceFile": source.name,
        "sourceSha256": hashlib.sha256(source.read_bytes()).hexdigest(),
        "sourceSheetCount": len(wb.sheetnames),
        "examWindow": {
            "start": first["label"],
            "end": last["label"],
            "startIso": first["iso"],
            "endIso": last["iso"],
            "startDisplay": f"{first['weekdayLong']} {first['day']} {MONTH_NAMES[first['month']]}",
            "endDisplay": f"{last['weekdayLong']} {last['day']} {MONTH_NAMES[last['month']]} {last['year']}",
        },
        "backToBackGapMin": BACK_TO_BACK_GAP_MIN,
        "portalUrl": PORTAL_URL,
        "counts": counts,
        "dataNotes": data_notes,
        "announcementMarkdown": "",
    }

    dataset = {
        "meta": meta,
        "days": day_objects,
        "times": time_objects,
        "departments": departments,
        "reasons": reasons,
        "exams": exams,
        "sameDayPairs": pairs,
        "notScheduled": not_scheduled,
        "integrity": integrity,
    }
    validate(dataset)
    meta["announcementMarkdown"] = render_announcement(dataset)
    return dataset


def validate(dataset):
    counts = dataset["meta"]["counts"]
    checks = [
        (counts["examSittings"] == EXPECTED_EXAMS, f"expected {EXPECTED_EXAMS} exam sittings"),
        (counts["examDays"] == EXPECTED_DAYS, f"expected {EXPECTED_DAYS} exam days"),
        (counts["sameDayPairs"] == EXPECTED_SAME_DAY_PAIRS, f"expected {EXPECTED_SAME_DAY_PAIRS} same-day pairs"),
        (counts["noSittingFinal"] == EXPECTED_NOT_SCHEDULED, f"expected {EXPECTED_NOT_SCHEDULED} no-sitting-final courses"),
        (counts["roomBreakdowns"] == EXPECTED_ROSTERS, f"expected {EXPECTED_ROSTERS} room sheets"),
        (counts["timeOverlaps"] == EXPECTED_TIME_OVERLAPS, f"expected {EXPECTED_TIME_OVERLAPS} overlapping pairs"),
    ]
    for ok, message in checks:
        if not ok:
            raise SystemExit(f"Validation failed: {message}.")

    found = {exam["courseCode"] for exam in dataset["exams"] if exam["slotConflict"]}
    if found != EXPECTED_SLOT_CONFLICTS:
        raise SystemExit(
            "Slot-conflict set changed. Review the workbook, then update "
            "EXPECTED_SLOT_CONFLICTS.\n"
            f"  newly conflicting: {sorted(found - EXPECTED_SLOT_CONFLICTS)}\n"
            f"  no longer conflicting: {sorted(EXPECTED_SLOT_CONFLICTS - found)}"
        )

    csai205 = next(exam for exam in dataset["exams"] if exam["courseCode"] == "CSAI 205")
    options = [(o["day"], o["time"]) for o in csai205["slotConflict"]["options"]]
    expected = [("MON 11th JAN", "11:00-13:00"), ("SAT 16th JAN", "08:30-10:30")]
    if options != expected:
        raise SystemExit(f"CSAI 205 candidate slots changed: {options}")
    if csai205["rooms"] != ["G006-B", "G011-B", "G019-B"] or csai205["students"] != 366 or csai205["sections"] != 3:
        raise SystemExit("CSAI 205 rooms/students/sections changed unexpectedly.")

    scrubbed = {**dataset, "meta": {k: v for k, v in dataset["meta"].items() if k != "sourceSha256"}}
    text = json.dumps(scrubbed, ensure_ascii=False)
    if re.search(r"(?<!\d)20\d{7}(?!\d)", text):
        raise SystemExit("A 9-digit student ID leaked into the dataset.")


# ---------------------------------------------------------------------------
# Output
# ---------------------------------------------------------------------------


def write_json(dataset):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    JSON_PATH.write_text(json.dumps(dataset, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def write_announcement(dataset):
    ANNOUNCEMENT_PATH.write_text(dataset["meta"]["announcementMarkdown"], encoding="utf-8")


DATA_TAG_RE = re.compile(
    r'(<script id="portal-data" type="application/json">)(.*?)(</script>)',
    re.DOTALL,
)


def embed_json(dataset) -> str:
    """Compact JSON that is safe inside a <script> element."""
    text = json.dumps(dataset, ensure_ascii=False, separators=(",", ":"))
    return (
        text.replace("<", "\\u003c")
        .replace(">", "\\u003e")
        .replace("&", "\\u0026")
        .replace(" ", "\\u2028")
        .replace(" ", "\\u2029")
    )


def inject_html(dataset, html_path: Path):
    if not html_path.exists():
        raise SystemExit(f"{html_path.name} not found; it holds the portal template.")
    html = html_path.read_text(encoding="utf-8")
    if len(DATA_TAG_RE.findall(html)) != 1:
        raise SystemExit(
            f'Expected exactly one <script id="portal-data" type="application/json"> in {html_path.name}.'
        )
    safe = embed_json(dataset)
    updated = DATA_TAG_RE.sub(lambda m: m.group(1) + safe + m.group(3), html, count=1)
    html_path.write_text(updated, encoding="utf-8")

    # Round-trip: the embedded payload must parse back to the same dataset.
    match = DATA_TAG_RE.search(html_path.read_text(encoding="utf-8"))
    if not match or json.loads(match.group(2)) != dataset:
        raise SystemExit("Embedded JSON does not round-trip to the dataset.")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Build the Fall '26 Final Exam Portal.")
    parser.add_argument("--source", type=Path, default=DEFAULT_SOURCE, help="workbook to read")
    parser.add_argument("--html", type=Path, default=DEFAULT_HTML, help="portal HTML to inject into")
    args = parser.parse_args(argv)
    source = args.source.resolve()
    html_path = args.html.resolve()

    print(f"Reading {source.name} …")
    wb = load_workbook(source)
    dataset = build_dataset(wb, source)
    write_json(dataset)
    write_announcement(dataset)
    inject_html(dataset, html_path)

    counts = dataset["meta"]["counts"]
    print("Built:")
    for path in (JSON_PATH, ANNOUNCEMENT_PATH, html_path):
        print(f"  {path}  ({path.stat().st_size:,} bytes)")
    print("Counts:")
    for key, value in counts.items():
        print(f"  {key}: {value}")
    print("Flags:")
    for item in dataset["integrity"]:
        if item["severity"] != "info":
            print(f"  [{item['severity'].upper():8s}] {item['title']}")


if __name__ == "__main__":
    main()
