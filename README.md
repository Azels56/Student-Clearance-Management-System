# Student Clearance Management System

A desktop **Student Clearance Management System** built with a **Microsoft Access (VBA) front-end** backed by **MySQL 8.0 over 64-bit ODBC**. All records, business rules, audit logs, and status rollups live in MySQL (`clearance_db`), while Access provides a reproducible, script-generated desktop UI (`ClearanceSystem.accdb`) with role-based views, printable certificates, and reminder notices.

---

## Key Features

- **Access Front-End + MySQL 8.0 Back-End**:
  - Zero data stored inside `ClearanceSystem.accdb` — 16 DSN-less ODBC linked tables and 12 MySQL pass-through queries.
  - **Code-generated UI**: `access/Build-AccessFrontend.ps1` builds all 11 forms, 7 reports, linked tables, relationships, and VBA modules (`basApp.txt`, `basBuilder.txt`) from source.
- **Role-Based Access Control (4 Roles)**:
  - `ADMIN`: Manages student records, views all 5 office sign-offs per student, prints certificates, and signs for their assigned office.
  - `DEAN` & `SIGNATORY`: Process clearances for their assigned office (`DEAN`, `REG`, `BUR`, `LIB`, `OSA`) with mandatory remarks on holds/refusals.
  - `STUDENT`: Auto-provisioned read-only portal (`frmMyClearance`) showing their per-office status, deadline, office location maps, and remarks.
- **Server-Side Business Logic (MySQL Stored Procedures, Triggers & Views)**:
  - Automatic enrollment of new students into the active term with 5 per-office sign-off rows, a 21-day deadline, an `ADDED` audit entry, and a student sign-in (`trg_students_after_insert`).
  - Atomic status updates (`sp_set_office_clearance`) that upsert office decisions, recompute overall status (`NOT_CLEARED` > `CLEARED` > `PENDING` > `IN_PROGRESS`), and append an immutable row to `activity_logs`.
- **Dashboard & Clearance Processing**:
  - Live term KPIs (`Total`, `Cleared`, `In progress`, `Pending`, `Not cleared`, `Overdue`) and per-office progress cards with status bands and office map photos (`access/office-maps/`).
  - Live search-as-you-type grid, modal confirmation panel (`frmMarkClearance`), and immutable Activity Log viewer (`frmLogs`).
- **Printable Documents & Optional Android SMS Gateway**:
  - Printable **Certificate of Clearance**, **Clearance Slip**, **Reminder Notice**, and student/signatory summary reports with one-click PDF export.
  - Optional local-network Android HTTP SMS gateway (`SMS_GATEWAY_URL` in `access/basApp.txt`) with full delivery logging in `reminders`.

---

## Architecture & Database Overview

```mermaid
flowchart LR
    UI["Microsoft Access Front-End\n(ClearanceSystem.accdb + VBA)"]
    ODBC["MySQL Connector/ODBC\n(64-bit, DSN-less)"]
    DB[("MySQL 8.0\nclearance_db\n16 tables · 7 views · 5 procs · 2 triggers")]
    SMS["Optional Android Phone\nHTTP SMS Gateway"]

    UI <--> ODBC <--> DB
    UI -. "Log SMS (WinHTTP)" .-> SMS
```

See [docs/ERD.md](docs/ERD.md) for the full 16-table Entity-Relationship Diagram and schema rules.

### Database Objects Summary

| Layer | Objects | Highlights |
| :--- | :---: | :--- |
| **MySQL Tables** | 16 | 8 lookups (`colleges`, `courses`, `offices`, `roles`, `semesters`, `clearance_statuses`, `log_actions`, `reminder_channels`) + 8 data tables (`terms`, `users`, `students`, `clearances`, `clearance_signoffs`, `activity_logs`, `reminder_templates`, `reminders`) |
| **MySQL Views** | 7 | `vw_students`, `vw_clearance_by_office`, `vw_clearance_header`, `vw_office_signoffs`, `vw_dashboard_counts`, `vw_office_progress`, `vw_activity_logs` |
| **MySQL Routines** | 5 procs + 2 triggers | `sp_recompute_overall`, `sp_enroll_student_clearance`, `sp_set_office_clearance`, `sp_set_current_term`, `sp_log_action`, `trg_students_after_insert`, `trg_students_after_update` |
| **Access Forms** | 11 | `frmLogin`, `frmMain`, `frmDashboard`, `frmClearance`, `frmMarkClearance`, `frmStudent`, `frmStudentCard`, `frmMyClearance`, `frmLogs`, `frmReports`, `fsubClearanceDetails` |
| **Access Reports** | 7 | `rptClearanceCertificate`, `rptClearanceSlip`, `rptReminderNotice`, `rptStudentsAll`, `rptStudentsGraduating`, `rptStudentsNotGraduating`, `rptSignatories` |

---

## Repository Structure

```text
Student-Clearance-Management-System/
├── access/
│   ├── ClearanceSystem.accdb      # Generated Access front-end (placeholder ODBC password)
│   ├── Build-AccessFrontend.ps1   # Rebuilds ClearanceSystem.accdb from VBA source
│   ├── basApp.txt                 # Runtime VBA logic (login, nav, ODBC, SMS, reports)
│   ├── basBuilder.txt             # Automated Access form/report/link builder + test harnesses
│   ├── export-samples.ps1         # Exports sample certificate & notice PDFs
│   ├── verify-markdialog.ps1      # Automated verification harness for clearance marking
│   ├── verify-sms.ps1             # Local HTTP stub verification harness for SMS gateway
│   ├── campus.jpg                 # Login screen campus banner
│   └── office-maps/               # Per-office photo/map placeholders (BUR, DEAN, LIB, OSA, REG)
├── database/
│   ├── 01_schema.sql              # Tables, keys, indexes, CHECK constraints
│   ├── 02_views.sql               # 7 read-only reporting/UI views
│   ├── 03_routines.sql            # 5 stored procedures + 2 triggers
│   ├── 04_seed_data.sql           # Reference lookups, terms, and 6 demo staff accounts
│   ├── 05_app_user.sql            # Least-privilege MySQL app user (clearance_app)
│   ├── 06_demo_data.sql           # Optional 21-student demo dataset matching the HTML mockup
│   ├── 07_clear_data.sql          # Clears student/clearance records while keeping staff accounts
│   ├── 08_sample_data.sql         # Optional 10-student sample dataset for the active term
│   ├── 09_upgrade.sql             # Schema upgrade script for earlier installations
│   ├── 10_student_accounts.sql    # Backfills student self-service accounts
│   ├── 11_twenty_students.sql     # Optional 20-student placeholder batch insert
│   ├── 99_reset.sql               # Drops schema & app user for a clean reinstall
│   ├── install.ps1                # Automated MySQL installer script
│   └── _run_order.txt             # SQL execution order reference
├── docs/
│   ├── ACCESS_SETUP.md            # Installation, ODBC setup, SMS gateway & verification guide
│   ├── ADMIN_GUIDE.md             # Day-to-day administrator & signatory walkthrough
│   └── ERD.md                     # Entity-relationship diagram and schema design notes
├── clearance_system_mockup.html   # Static HTML/CSS/JS prototype mockup
├── .gitignore
└── README.md
```

---

## Getting Started

### Prerequisites (Windows, 64-bit)
- **MySQL Server 8.0** (running on port `3306`)
- **MySQL Connector/ODBC (64-bit)** (must match Access bitness)
- **Microsoft Access (64-bit)** (Office 2016 / 2019 / 2021 / Microsoft 365)

### Setup Steps
1. **Clone the repository:**
   ```bash
   git clone https://github.com/Azels56/Student-Clearance-Management-System.git
   cd Student-Clearance-Management-System
   ```
2. **Set a local MySQL app password** (replace `CHANGE_ME_LOCAL_PASS` in both files so they match):
   - `database/05_app_user.sql`
   - `access/basApp.txt` (`DB_PASS` — and update `ODBC_DRIVER` if your installed MySQL ODBC driver version differs)
3. **Install the MySQL database:**
   ```powershell
   cd database
   powershell -NoProfile -ExecutionPolicy Bypass -File .\install.ps1
   # Optional: add -WithDemoData to load the demo dataset
   ```
4. **Trust the `access/` folder in Microsoft Access:**
   - Open Access → *File → Options → Trust Center → Trust Center Settings → Trusted Locations* → add the `access` folder.
5. **Build the Access front-end** (links tables using your local `DB_PASS`):
   ```powershell
   cd ..\access
   powershell -NoProfile -ExecutionPolicy Bypass -File .\Build-AccessFrontend.ps1 -Force
   ```
6. **Open `access/ClearanceSystem.accdb`** and sign in with one of the seeded demo accounts (`admin` / `admin123`, `dean` / `dean123`, `registrar` / `registrar123`, `cashier` / `cashier123`, `librarian` / `library123`, `osa` / `osa123`).

For full setup details, troubleshooting, and built-in verification checks (`fnVerifyLinks`, `fnVerifyLogin`, `fnVerifySms`, etc.), see [docs/ACCESS_SETUP.md](docs/ACCESS_SETUP.md) and [docs/ADMIN_GUIDE.md](docs/ADMIN_GUIDE.md).

---

## Security & Sample Data Notice

- All sample student lists (`06_demo_data.sql`, `08_sample_data.sql`, `11_twenty_students.sql`) contain **placeholder data only**, and no live database backups or student PDFs are included.
- `CHANGE_ME_LOCAL_PASS` is a placeholder credential — set your own local password and rotate the seeded demo staff passwords before deploying beyond a local development machine.
