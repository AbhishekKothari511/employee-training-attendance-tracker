# Employee Training Attendance Tracking System

A simple, VBA-based Microsoft Excel (`.xlsm`) tool to record training session attendance without typing employee details again and again.

You enter the session details once, search and pick the presenter(s) and attendees from a master list of **50+ employees**, and click **Save Attendance** to log everyone into the Attendance Master sheet.

---

## Key Requirements

- **VBA-based Excel workbook** (`.xlsm`) for desktop Microsoft Excel
- **50+ fictional employees** in the Employee Master (including a few duplicate names and inactive employees for testing)
- **Multiple presenters** allowed per session (1 or more, no limit)
- **Unlimited attendees** per session (no fixed row limit)
- **Searchable employee picker** showing `Emp Code | Emp Name | Department` so identical names are never confused
- **Auto-fill** employee details (name, department, designation) automatically
- **One-click save** that saves everyone as separate rows under one `Session ID`
- **Validation** to block missing fields, invalid durations, unknown/inactive employees, duplicate employee-role entries, and accidental double-saves
- **View / Search** past sessions and **Export** the Attendance Master to `.xlsx` or `.csv`

---

## Tech Stack

- **Microsoft Excel (Desktop)** — `.xlsm` macro-enabled workbook
- **VBA (Visual Basic for Applications)** — forms, search, validation, one-click save, and export buttons
- **Excel UserForms** — clean search and multi-select popup for presenters and attendees
- **Excel Tables, Formulas & Data Validation** — structured data storage, dropdowns, and quick filtering
- **Git & GitHub** — version control and daily progress tracking

---

## Attendance Master Sheet Fields

Includes all 8 required fields from mentor feedback, plus supporting fields to keep records clean and traceable:

| Column | Required By | Notes |
| --- | --- | --- |
| `Session ID` | Assignment brief | Unique ID generated for each session (e.g., `SES-2026-001`) |
| `Emp Code` | Mentor email (#1) | Unique employee identifier |
| `Emp Name` | Mentor email (#2) | Auto-filled from Employee Master |
| `Designation` | Mentor email (#3) | Auto-filled from Employee Master |
| `Department` | Mentor email (#4) | Auto-filled from Employee Master |
| `Training Topic` | Mentor email (#5) | Session title/topic |
| `Delivery Date` | Mentor email (#6) | Date of the training session |
| `Training Type` | Assignment brief | `Internal`, `External`, or `Impact Session` |
| `Role` | Assignment brief | `Presenter` or `Attendee` |
| `Delivery/Presenter Minutes` | Mentor email (#7) | Session duration in minutes for presenters (`0` for attendees) |
| `Attendee Minutes` | Mentor email (#8) | Session duration in minutes for attendees (`0` for presenters) |
| `Remarks` | Assignment brief | Optional notes |
| `Recorded At` | Assignment brief | Date and time the record was saved |

---

## Planned Workbook Structure

- **`Employee_Master`** — 60 fictional employees (`Emp Code`, `Emp Name`, `Designation`, `Department`, `Active Status`)
- **`Attendance_Entry`** — Session form, live presenter/attendee lists, and action buttons (`Add`, `Remove`, `Save Attendance`, `Clear`)
- **`Attendance_Master`** — Filterable log of all saved attendance rows + `Export to Excel / CSV` buttons
- **`Instructions_&_Tests`** — Setup guide and test case checklist

---

## 6-Day Plan

### Day 1 — Planning, Requirements & Repo Setup
- Review the project brief and mentor email feedback.
- Finalize all required columns (including separate Presenter and Attendee minutes).
- Decide sheet layout, workbook flow, and VBA architecture.
- Set up this GitHub repo and document the plan in `README.md`.
- **Outcome:** Clear requirements, repo live on GitHub, and ready-to-build blueprint.

### Day 2 — Workbook Layout & 50+ Employee Dataset
- Create the 4 sheets with clean formatting and headers.
- Add **60 fictional employees** (with a few duplicate names and inactive records for real-world testing).
- Build the `Attendance_Entry` form layout (topic, date, duration, training type, remarks).
- Set up dropdowns, Excel Tables, and starter styling.
- **Outcome:** Working workbook layout with 60 realistic employees ready for VBA logic.

### Day 3 — Searchable Picker & Dynamic Lists (No Limits)
- Build a VBA UserForm to search employees as you type (partial name/code match).
- Display `Emp Code | Emp Name | Department` so duplicate names are easy to tell apart.
- Allow adding/removing **multiple presenters** and **unlimited attendees** (no fixed row cap).
- Auto-fill name, designation, and department for every selected employee.
- **Outcome:** Smooth employee search and auto-fill with unlimited presenters and attendees.

### Day 4 — Validation & One-Click Save Logic
- Add `Save Attendance` macro to generate a unique `Session ID` and save every presenter and attendee as separate rows.
- Calculate `Delivery/Presenter Minutes` for presenters and `Attendee Minutes` for attendees automatically.
- Add checks for missing mandatory fields, invalid/zero durations, inactive/unknown employees, duplicate employee-role rows in the same session, and double-click/re-save prevention.
- Show clear success or error popup messages and reset the form cleanly after saving.
- **Outcome:** Reliable one-click saving with zero duplicate or broken records.

### Day 5 — Review, Search & Export Features
- Add a simple search/filter bar on `Attendance_Master` (filter by topic, date, employee, or training type).
- Build **Export to CSV** and **Export to Excel (`.xlsx`)** buttons that save a clean copy of the master sheet.
- Add a small summary block (total sessions, total presenter minutes, total attendee minutes).
- Clean up button layout, sheet protection where helpful, and error handling.
- **Outcome:** Full end-to-end app where past records can be searched and exported easily.

### Day 6 — Testing, Documentation & Demo
- Run test cases: duplicate names, duplicate employee-role entry, double-saving, missing fields, invalid duration, inactive employee, multiple presenters, and 10+ attendees.
- Fix any bugs found and do a final UI polish.
- Write step-by-step setup instructions and a filled test cases sheet inside the workbook and `docs/`.
- Record a short demo walkthrough and push the final `.xlsm` file and exported VBA source code to GitHub.
- **Outcome:** Tested, documented, and submission-ready project.

---

## Current Progress

- [x] Day 1: Repo setup & project plan
- [ ] Day 2: Workbook structure & 60-employee dataset
- [ ] Day 3: Searchable picker & unlimited presenter/attendee lists
- [ ] Day 4: Validation & one-click save
- [ ] Day 5: Search/filter & Excel/CSV export
- [ ] Day 6: Testing, instructions & final demo
