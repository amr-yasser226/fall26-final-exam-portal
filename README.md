# Fall ’26 Final Exam Portal

**Live portal:** https://amr-yasser226.github.io/fall26-final-exam-portal/

A single-page, student-facing directory of every Fall ’26 final exam sitting (2–18 January 2027), built from the official exam workbook. Students search by course, not by student ID, so nobody gets a partial or misleading answer.

| | |
|---|---|
| Exam sittings | 243 |
| Exam days | 13 (SAT 2nd JAN – MON 18th JAN) |
| Same-day course pairs | 62 |
| Courses without a sitting final | 56 |
| Slots awaiting confirmation | 5 |
| Time clashes | 2 |

## What students can do

- **Directory.** Search all 243 sittings by course code (`CSAI 205`, `csai205`, or either half of a cross-listed code), title, instructor, or room. Filter by day, department, or time slot, or switch to **Flagged only**.
- **Course details.** Each course shows its day, time, rooms, sections, student count, and instructor. Where the workbook has one (38 courses), it also shows a room-by-section breakdown. Same-day pairs and any data discrepancies appear here too.
- **My exam schedule.** Add courses to see them day by day. Overlaps, back-to-back slots (30 minutes or less apart), and unconfirmed slots are flagged. For an unconfirmed course, the builder also checks the *alternative* slot against the student’s other exams. The schedule can be printed or exported as `.ics` for any calendar app. Each student’s list is saved only in their own browser.
- **Same-day pairs.** All 62 pairs with exam times, the gap between them, and shared-student counts.
- **No sitting final.** The 56 courses assessed some other way, grouped by reason, with what to do for each.
- **Announcement.** A ready-to-post student announcement, available from the top bar or in [`ANNOUNCEMENT.md`](ANNOUNCEMENT.md).

## Known workbook discrepancies

The build checks every sheet against the `Exam` tab. Where sheets disagree, the portal shows **both** values and tells students to wait for the confirmed slot. It never picks one silently.

**Unconfirmed slots**

| Course | Exam tab | Other sheet |
|---|---|---|
| MATH 103 | SAT 2nd JAN 08:30–10:30 | SAT 9th JAN 11:00–13:00 (`MATH_103` room sheet) |
| CIE 452 | SAT 9th JAN 13:30–15:30 | SUN 10th JAN 11:00–13:00 (Same-Day sheets) |
| CSAI 301 | SUN 10th JAN 13:30–15:30 | SUN 17th JAN 11:00–13:00 (`CSAI_301` room sheet) |
| CSAI 205 | MON 11th JAN 11:00–13:00 | SAT 16th JAN 08:30–10:30 (`CSAI_205` room sheet) |
| CSAI 201 | THU 14th JAN 13:30–15:30 | SUN 17th JAN 16:00–18:00 (`CSAI_201` room sheet) |

**Time clashes.** On TUE 12th JAN, MATSCI 201 (11:00–13:00) overlaps PHYS 101 and PHYS 201 (both 11:00–14:00).

**Rooms differ** between the Exam tab and the room sheet for MATH 103, MATH 105, MATH 201, CSAI 102 / CSAI 112, and both ENGL 004 groups. Small student-count differences are listed in the portal’s *Data notes* section.

## Privacy

- The source workbook is **not** in this repository and is excluded by `.gitignore`. Its roster sheets contain student IDs.
- Student IDs are read only during the build, to validate the workbook and cross-check slots. They never reach `index.html`, `data/schedule.json`, or the announcement. `verify_portal.py` fails if a 9-digit ID appears in any output.
- The portal makes no network requests apart from loading fonts from Google Fonts. It has no analytics.

## Repository layout

```
index.html           The portal: one self-contained page with the data embedded
data/schedule.json   The same course-level dataset as plain JSON
ANNOUNCEMENT.md      Student announcement (generated; don't edit by hand)
build_portal.py      Reads the workbook, validates it, writes the three files above
verify_portal.py     Static and headless-browser checks of the build
og-image.png         Link-preview image shown when the URL is shared in chats
```

## Updating the portal when the workbook changes

You need Python 3.10+ and `openpyxl`. For the browser checks you also need Playwright and Chrome or Chromium.

```bash
python3 -m pip install --user openpyxl
python3 -m pip install --user playwright   # optional, for --browser checks
```

1. **Put the new workbook next to the repo, not in it.** For example, `../Fall26_FinalExam_RoomLists.xlsx`. If you place it inside the folder, `.gitignore` keeps it out of commits, but outside is safer.
2. **Rebuild:**
   ```bash
   python3 build_portal.py --source ../Fall26_FinalExam_RoomLists.xlsx
   ```
   This regenerates `index.html`, `data/schedule.json`, and `ANNOUNCEMENT.md`. The output is deterministic, so the same workbook always produces identical files.
3. **Verify:**
   ```bash
   python3 verify_portal.py --source ../Fall26_FinalExam_RoomLists.xlsx --browser
   ```
4. **Publish:**
   ```bash
   git add index.html data/schedule.json ANNOUNCEMENT.md
   git commit -m "Update schedule from revised workbook"
   git push
   ```
   GitHub Pages redeploys automatically, usually within a minute or two. The link stays the same.

### When the build stops on purpose

`build_portal.py` checks the workbook’s shape and stops if anything is off:

- **Counts changed** (243 sittings, 13 days, 62 pairs, 56 courses without a sitting final, 38 room sheets). If the change is genuine, update the `EXPECTED_*` constants at the top of `build_portal.py`.
- **The set of unconfirmed slots changed.** This includes the Registrar fixing one, which is good news. The error lists what changed. Re-read the announcement, then update `EXPECTED_SLOT_CONFLICTS` (and `EXPECTED_TIME_OVERLAPS` if needed) and rebuild. The stop exists so that a corrected or newly broken slot is never published without someone looking at it.
- **A malformed sheet** (unexpected header, day label, or time range). The message names the sheet and row.

### Changing the published link

If the repository is renamed or moved, update `PORTAL_URL` in `build_portal.py` and rebuild, so the announcement points to the right place.

## Running it locally

Open `index.html` in a browser. It works directly from disk, with no server needed. Without internet access it uses system fonts.

## Disclaimer

This is a student-facing convenience built from the official Fall ’26 exam workbook. It is not the official record. Dates, times, and rooms can change. Always confirm with your instructor and the Registrar.

## License

The code is released under the [MIT License](LICENSE). The exam schedule data comes from the institution’s official workbook and is included only so students can read their exam schedule.
