# Functional Requirements Specification (FRS)
## Employee Training Attendance Tracking System (Excel VBA)

| Field | Details |
| --- | --- |
| **Document Version** | 1.0 |
| **Platform** | Microsoft Excel Desktop (`.xlsm` with VBA) |
| **Repository** | https://github.com/AbhishekKothari511/employee-training-attendance-tracker |

---

## 1. Purpose & Scope

The goal of this tool is to record attendance for training sessions (both presenters and attendees) quickly and accurately inside **Microsoft Excel**, without repeatedly typing employee details.

Users enter the session details once, search and select employees from a master list of **60 fictional employees**, and save everyone to the `Attendance_Master` sheet in one click.

**In Scope:**
- Desktop Excel macro-enabled workbook (`.xlsm`)
- 60 fictional employee records (meeting the 50+ requirement)
- Multiple presenters and unlimited attendees per session
- Automatic lookup/fill, validation, duplicate prevention, filtering, and Excel/CSV export

**Out of Scope (v1):**
- Web/cloud hosting, user login/SSO, automated emails, and Excel Online / Google Sheets macro execution.

---

## 2. Users

- **Training Coordinator / Operator:** Enters session details, picks presenters and attendees, saves attendance, and exports records.
- **Reviewer / Mentor / Management:** Views and filters saved sessions, checks total presenter/attendee minutes, and reviews exported reports.

---

## 3. Functional Requirements (FR)

| ID | Feature | Requirement Description | Priority |
| --- | --- | --- | --- |
| **FR-01** | Employee Master | Maintain at least **50+ employees** (60 fictional records) with `Emp Code` (unique ID), `Emp Name`, `Designation`, `Department`, and `Active Status`. Include duplicate names and a few inactive employees for testing. | High |
| **FR-02** | Session Details | Capture `Training Topic`, `Delivery Date`, `Duration` (hours/minutes, converted to total minutes), `Training Type` (`Internal` or `External`), `Session Category` (`Training Session` or `Impact Session`), and optional `Remarks`. | High |
| **FR-03** | Searchable Selection | Provide a VBA search popup/UserForm where users type part of an employee's name or code. Display `Emp Code \| Emp Name \| Department` so identical names are never confused. | High |
| **FR-04** | Auto-Fill Details | Selecting an employee automatically fills `Emp Name`, `Designation`, and `Department` from `Employee_Master`. No manual typing of employee details is needed. | High |
| **FR-05** | Multiple Presenters & Unlimited Attendees | Allow selecting **1 or more presenters** and **any number of attendees** (no fixed row limit) with easy Add/Remove controls. | High |
| **FR-06** | One-Click Save | Clicking **Save Attendance** once generates a unique `Session ID` (e.g., `SES-2026-001`) and saves each participant as a separate row in `Attendance_Master`, recording duration under `Delivery/Presenter Minutes` for presenters (`0` for attendees) and `Attendee Minutes` for attendees (`0` for presenters). | High |
| **FR-07** | Validation & Duplicate Checks | Block saving and show clear feedback if: mandatory fields are missing, duration is zero/negative/invalid, an employee is unknown or inactive, the same `Emp Code + Role` is added twice in the same session, or Save is clicked twice accidentally for the same session. | High |
| **FR-08** | Review, Search & Filter | Let users view/search/filter saved records in `Attendance_Master` by name/code/topic, training type (`Internal`/`External`), session category (`Training Session`/`Impact Session`), department, role, or date. Show live KPI totals (sessions, records, unique employees, presenter minutes, attendee minutes). | Medium |
| **FR-09** | Export to Excel / CSV | Provide one-click buttons to export `Attendance_Master` to a clean `.xlsx` workbook or `.csv` file without modifying the live log. | High |
| **FR-10** | Setup Guide & Test Cases | Include an `Instructions_&_Tests` sheet inside the workbook with simple setup steps and filled test case results. | Medium |

---

## 4. Non-Functional Requirements (NFR)

- **Usability:** Simple, beginner-friendly Excel layout with clear buttons and popup messages — no coding knowledge needed to operate.
- **Data Integrity:** All validations run *before* writing rows so partial or duplicate records are never saved.
- **No Fixed Cap:** Dynamic VBA lists and growing Excel tables support 60+ employees and any number of presenters/attendees.
- **Performance:** Search filtering and one-click saving should finish within 1–2 seconds for typical sessions.
- **Compatibility:** Runs on desktop Microsoft Excel (2016/2019/2021/Microsoft 365) with macros enabled.

---

## 5. Data Structure

### 5.1 `Employee_Master` Sheet (5 columns)
`Emp Code` (unique) | `Emp Name` | `Designation` | `Department` | `Active Status` (`Active` / `Inactive`)

### 5.2 `Attendance_Master` Sheet (14 columns)

Includes all **8 required columns** from mentor email feedback plus **6 supporting columns** (including separate `Training Type` and `Session Category` columns):

| # | Column Name | Source | Description |
| --- | --- | --- | --- |
| 1 | `Session ID` | Assignment brief | Auto-generated unique ID per session (e.g., `SES-2026-001`) |
| 2 | `Emp Code` | **Mentor Email #1** | Unique employee code |
| 3 | `Emp Name` | **Mentor Email #2** | Auto-filled full name |
| 4 | `Designation` | **Mentor Email #3** | Auto-filled job title |
| 5 | `Department` | **Mentor Email #4** | Auto-filled department name |
| 6 | `Training Topic` | **Mentor Email #5** | Session title/topic |
| 7 | `Delivery Date` | **Mentor Email #6** | Date the session took place |
| 8 | `Training Type` | Assignment brief + feedback | `Internal` or `External` |
| 9 | `Session Category` | Mentor feedback | `Training Session` or `Impact Session` |
| 10 | `Role` | Assignment brief | `Presenter` or `Attendee` |
| 11 | `Delivery/Presenter Minutes` | **Mentor Email #7** | Duration in minutes for `Presenter`; `0` for `Attendee` |
| 12 | `Attendee Minutes` | **Mentor Email #8** | Duration in minutes for `Attendee`; `0` for `Presenter` |
| 13 | `Remarks` | Assignment brief | Optional session notes |
| 14 | `Recorded At` | Assignment brief | Timestamp when saved |

**How minutes are split (example for a 90-minute session):**
- Presenter row → `Delivery/Presenter Minutes = 90`, `Attendee Minutes = 0`
- Attendee row → `Delivery/Presenter Minutes = 0`, `Attendee Minutes = 90`

---

## 6. Expected User Workflow

1. Open `Attendance_Entry` and enter session details (topic, date, duration, training type, session category, remarks).
2. Click **Add Presenter** → search employee by name/code → add one or more presenters.
3. Click **Add Attendee** → search employee by name/code → add as many attendees as needed.
4. Review the auto-filled employee details (`Emp Code`, `Emp Name`, `Designation`, `Department`).
5. Click **Save Attendance** once → system validates everything, saves all rows to `Attendance_Master`, shows confirmation, and resets the form for the next session.

---

## 7. Sample Demo Layout — `Attendance_Master`

Below is a sample layout mockup of the `Attendance_Master` sheet showing fictional data, KPI summary cards, filter controls, separate `Training Type` (`Internal`/`External`) and `Session Category` (`Training Session`/`Impact Session`) columns, duplicate-name distinction (`Rohit Sharma` in Engineering vs HR), multiple presenters on one session (`SES-2026-001`), separated minutes, and one-click Excel/CSV export buttons:

![Attendance_Master Sample Demo Layout](./attendance_master_demo.png)

---

## 8. Acceptance & Test Scenarios

| Test ID | Scenario | Expected Result |
| --- | --- | --- |
| **TC-01** | Save session with 1 presenter and 5+ attendees | All rows saved under one `Session ID` with correct roles and minutes |
| **TC-02** | Save session with multiple presenters (e.g., 2+) | All presenters logged with full `Delivery/Presenter Minutes` and `0` attendee minutes |
| **TC-03** | Add 10+ attendees in one session | No row cap hit; all attendees saved accurately |
| **TC-04** | Search a duplicate name (e.g., `Rohit Sharma`) | Picker clearly shows `Emp Code` & `Department` so the right person is chosen |
| **TC-05** | Add the same employee twice with the same role in one session | Blocked with a clear duplicate warning message |
| **TC-06** | Click `Save Attendance` twice for the same session | Prevented — no duplicate records written |
| **TC-07** | Missing topic / date / presenter / attendees | Blocked with message listing missing field(s) |
| **TC-08** | Duration set to `0`, negative, or text | Blocked with invalid duration warning |
| **TC-09** | Select an inactive or unknown employee | Blocked from saving |
| **TC-10** | Export to Excel (`.xlsx`) and CSV (`.csv`) | Clean exported files match `Attendance_Master` rows accurately |

---

## 9. Confirmation Needed Before Build

1. Please confirm the **column order** of `Attendance_Master` shown above looks right.
2. Is `SES-2026-001` a good format for `Session ID`?
3. Should an employee be allowed to be both a Presenter **and** an Attendee in the same session, or only one role per session? (Currently planned: block duplicate `Emp Code + Role` per session.)
