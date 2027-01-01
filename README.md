# Employee Training Attendance Tracking System

A production-ready Microsoft Excel VBA (`.xlsm`) system built for a **real company with 500+ employees** to record, validate, analyze, and export training session attendance without repeatedly typing employee details.

You enter session details once, search or bulk-add presenters and attendees from **500+ employees**, and click **Save Attendance** to log everyone cleanly into the Attendance Master table.

---

## Key Capabilities (500-Employee Edition)

- **Excel VBA workbook** (`.xlsm`) designed for desktop Microsoft Excel
- **500 fictional employees** in `Employee_Master` (10 departments, corporate `@example.com` emails, **6 duplicate-name groups** incl. triple-duplicate *Rohit Sharma*, and **20 inactive records** for real-world testing)
- **Fast at scale** — real Excel Tables (`tblEmployees`, `tblMaster`), in-memory VBA array/`Dictionary` caching, and bulk-array writes
- **Multiple presenters & unlimited attendees** — supports 1 or more presenters and any number of attendees per session (tested for 250+ townhall sessions)
- **Same employee across multiple sessions** — anyone can attend or present as many different sessions as needed; duplicates are blocked only within the same session/role
- **Fast attendee entry** — live-search multi-select popup (`Emp Code | Emp Name | Department`), Department quick-add, Bulk Paste Emp Codes / CSV import, and HR Employee Sync
- **Approved `Attendance_Master` layout** — 14 visible columns (8 required + 6 supporting, with separate `Training Type` [`Internal`/`External`] and `Session Category` [`Training Session`/`Impact Session`]) + 3 discreet trailing audit columns (`Recorded By`, `Record Status`, `Source`)
- **Company-grade safeguards** — sheet protection, `Void Session` audit workflow, Read-Only file-lock warning, automatic rolling backups, and clean error logging
- **Dashboard & Exports** — department hours, type/category matrix, monthly trend, `% Workforce Trained`, employee transcript lookup, and Full/Filtered `.xlsx` + UTF-8 `.csv` export

---

## Tech Stack

- **Microsoft Excel (Desktop)** — `.xlsx` / `.xlsm` with Excel Tables (`ListObject`) & Data Validation
- **VBA (Visual Basic for Applications)** — in-memory cache, validation engine, bulk save, audit/backup, dashboard refresh & export
- **Excel UserForms** — live-search multi-select picker & bulk paste/CSV importer
- **Git & GitHub** — version control with one meaningful commit per day

---

## Workbook Structure (6 Sheets)

| Sheet | Purpose |
| --- | --- |
| **`Dashboard`** | Management KPIs, department hours, `Internal/External × Training/Impact` breakdown, monthly trend & `% Workforce Trained` |
| **`Attendance_Entry`** | Session details form, unlimited dynamic presenter/attendee lists, and fast-add / save controls |
| **`Attendance_Master`** | Real Excel Table (`tblMaster`) matching the approved layout — 14 primary columns + 3 trailing audit columns, filter bar, KPI cards & Excel/CSV export |
| **`Employee_Master`** | Real Excel Table (`tblEmployees`) with **500 fictional employees** (unique `Emp Code`, name, designation, department, email, active status) |
| **`Config`** | Centralized editable dropdown lists, Session ID prefix, backup settings & workbook configuration |
| **`Instructions_&_Tests`** | Daily user guide, admin guide (HR sync, voiding, shared-drive tips) & 16-case acceptance/scale test checklist |

---

## `Attendance_Master` Columns

| # | Column Name | Source | Notes |
| --- | --- | --- | --- |
| 1 | `Session ID` | Project brief | Auto-generated (`SES-2026-001`, etc.) |
| 2 | `Emp Code` | Mentor req #1 | Unique employee identifier |
| 3 | `Emp Name` | Mentor req #2 | Value snapshot at time of session |
| 4 | `Designation` | Mentor req #3 | Value snapshot at time of session |
| 5 | `Department` | Mentor req #4 | Value snapshot at time of session |
| 6 | `Training Topic` | Mentor req #5 | Session title/topic |
| 7 | `Delivery Date` | Mentor req #6 | Date the session took place |
| 8 | `Training Type` | Brief + feedback | `Internal` or `External` |
| 9 | `Session Category` | Mentor feedback | `Training Session` or `Impact Session` |
| 10 | `Role` | Project brief | `Presenter` or `Attendee` |
| 11 | `Delivery / Presenter Min` | Mentor req #7 | Duration in mins for Presenter (`0` for Attendee) |
| 12 | `Attendee Min` | Mentor req #8 | Duration in mins for Attendee (`0` for Presenter) |
| 13 | `Remarks` | Project brief | Optional notes |
| 14 | `Recorded At` | Project brief | Timestamp when saved |
| 15 | `Recorded By` *(audit)* | Production upgrade | Windows/Excel username (discreet trailing column) |
| 16 | `Record Status` *(audit)* | Production upgrade | `Active` or `Voided` |
| 17 | `Source` *(audit)* | Production / AI-ready | `Manual`, `Dept Add`, `Bulk Paste`, or `Import` |

---

## 4-Day Build Plan (1 Commit / Day)

- [x] **Day 1 — Docs, 500-Employee Dataset & Workbook Structure**
  - Commit FRS docs, approved mockup image, and updated `README.md`.
  - Build all 6 sheets with real Excel Tables (`tblEmployees`, `tblMaster`), **500 fictional employees**, `Config` dropdowns, 15 sample sessions (~180 rows), and 16 test cases.
- [x] **Day 2 — Fast VBA Engine, Validation & One-Click Save**
  - `modConfig`, `modDataCache` (in-memory array + `Dictionary`, ~27 ms load for 500 employees), `modValidation`, and `modAttendance` (unlimited dynamic lists, bulk-array atomic save, duplicate/double-save/read-only guards).
  - Compiled & verified `Employee_Training_Attendance_Tracker.xlsm` (250-attendee bulk add tested in ~23 ms, all 8 automated checks passed).
- [x] **Day 3 — Live Search Picker, Bulk Tools & HR Sync**
  - `frmEmployeePicker` (live-search multi-select + dept filter + `Select All Visible` + `Show Inactive` toggle), `frmBulkPaste` (CSV/code/email matcher that flags duplicates, inactive, unknown & ambiguous names — never guesses), `frmDeptAdd` (1-click department / all-active townhall add), and `modBulkImport` (HR Employee Sync: joiners, promotions, exits).
  - Verified with 15/15 automated in-Excel checks (incl. 61-person dept add, ambiguous name refusal, and HR sync `500 -> 501` employees).
- [x] **Day 4 — Dashboard, Filters, Exports, Audit Trail & Final `.xlsm`**
  - `modFilterExport` (multi-criteria filter incl. month/date match + Full/Filtered `.xlsx` & UTF-8 `.csv` exports), `modAuditBackup` (`Void Session` audit trail, rolling auto-backups, `error_log.txt`), `modDashboard` (Monthly Trend, Employee Transcript lookup, Go-Live Reset + visual polish showing all 10 departments).
  - End-to-end QA verified (`73` filtered rows exported cleanly to both `.xlsx` and UTF-8 `.csv`, voiding `SES-2026-001` excluded 8 rows cleanly while preserving history, auto-backup verified, all 16 test cases marked `Pass` inside `Instructions_&_Tests`).

---

## How to Use (Quick Start)

1. Download and open **`Employee_Training_Attendance_Tracker.xlsm`** in **Desktop Microsoft Excel** and click **Enable Content** to allow macros.
2. Start on **`Dashboard`** for executive KPIs, department hours, monthly trends, and Employee Transcript lookup (enter an `Emp Code` like `EMP1018` and click **Lookup**).
3. Use **`Attendance_Entry`** to record a session:
   - Enter Topic, Date, Duration (`Hrs` + `Mins`), `Training Type` (`Internal`/`External`), `Session Category` (`Training Session`/`Impact Session`), and optional Remarks.
   - Add 1+ presenters and unlimited attendees via **Live Search Picker**, **Bulk Paste / CSV**, or **+ Add Dept / Townhall**.
   - Click **SAVE ATTENDANCE** once — validates all rules, saves atomically to `tblMaster`, updates KPIs/Dashboard, and creates a rolling backup inside `\Backups\`.
4. Use **`Attendance_Master`** to filter/search past sessions and export **Full or Filtered** views to `.xlsx` or UTF-8 `.csv`.
5. Use **`Employee_Master` → Sync HR File** whenever employees join, get promoted, or exit (marks exits `Inactive` without deleting history).
6. For clean production go-live, use **Dashboard → Go-Live Reset** (automatically takes a backup before clearing fictional sample rows).

> **Note:** After running the automated build scripts, you can uncheck *"Trust access to the VBA project object model"* in Excel (*File → Options → Trust Center → Trust Center Settings → Macro Settings*) — normal macro usage does not require it.

---

## Docs & Previews

- [Functional Requirements Specification (FRS.md)](./docs/FRS.md)
- [FRS PDF](./docs/FRS_Employee_Training_Attendance_Tracker.pdf)
- [Approved `Attendance_Master` Mockup](./docs/attendance_master_demo.png)
- [Final `Attendance_Master` Excel Preview (PDF)](./docs/day4_attendance_master_preview.pdf)
- [Final `Dashboard` Excel Preview (PDF)](./docs/day4_dashboard_preview.pdf)
