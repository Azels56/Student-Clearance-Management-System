# clearance_db — entity relationship

MySQL 8.0, InnoDB, `utf8mb4`. 16 tables: 8 lookups and 8 that carry data.

Clearance is tracked **per office**: one status row per student per term per
clearing office, with free-text remarks. There are no itemised requirement rows —
"Library: 2 books unreturned" is a remark on the Library row, not two child
records.

```mermaid
erDiagram
    colleges           ||--o{ courses            : offers
    courses            ||--o{ students           : enrols
    semesters          ||--o{ terms              : "instance of"
    offices            ||--o{ users              : staffs
    roles              ||--o{ users              : grants

    students           ||--o{ clearances         : "has per term"
    terms              ||--o{ clearances         : scopes
    clearance_statuses ||--o{ clearances         : "overall status"

    clearances         ||--o{ clearance_signoffs : "one row per office"
    offices            ||--o{ clearance_signoffs : signs
    clearance_statuses ||--o{ clearance_signoffs : "office status"
    users              |o--o{ clearance_signoffs : signatory

    log_actions        ||--o{ activity_logs      : classifies
    users              |o--o{ activity_logs      : "acted"
    students           |o--o{ activity_logs      : "about"
    offices            |o--o{ activity_logs      : "at"

    students           ||--o{ reminders          : "notified"
    reminder_templates ||--o{ reminders          : renders
    reminder_channels  ||--o{ reminders          : "sent via"
    offices            |o--o{ reminders          : "issued by office"
    users              |o--o{ reminders          : "issued by"
    users              |o--o{ students           : "created"
```

## The two rules that matter

**Uniqueness.** `clearances` is unique on `(student_id, term_id)` and
`clearance_signoffs` on `(clearance_id, office_id)`. A student cannot have two
clearances in one term, and an office cannot have two opinions about the same
clearance. Everything else follows from that.

**Overall status**, computed by `sp_recompute_overall` and stored on
`clearances.overall_status_id`:

```
any office NOT_CLEARED  ->  NOT_CLEARED
else all offices CLEARED ->  CLEARED
else any office PENDING  ->  PENDING
else                          IN_PROGRESS
```

A refusal outranks a hold, and a hold outranks silence. An office that put a
reason on file has answered the student, and the answer is not "nothing has
happened yet" — which is why PENDING is not folded into IN_PROGRESS. Folding
them together is what once hid every held-up student from the dashboard.

It is stored rather than derived because the dashboard and the grid both read it
per row, and because `date_completed` has to be stamped at the moment the last
office signs. Only `sp_recompute_overall` writes it, and it is called at the end
of every path that touches a signoff row, so the two cannot disagree. Because
the rule lives in one place, changing it leaves stored rows one edit out of
date — `03_routines.sql` re-applies it to every clearance as it runs.

## Lookup tables

All eight are the same shape — `INT UNSIGNED` surrogate key, a short `code` the
application matches on, a `name` it displays. Every `code` is unique, and nothing
outside these tables hard-codes an id.

| Table | Extra columns | Seeded rows |
|---|---|---|
| `colleges` | `is_active` | SCS |
| `courses` | `college_id` → `colleges`, `is_active` | BSIT, BSCS, BSIS |
| `offices` | `sort_order`, `is_active`, `location`, `details`, `image_path` | DEAN, REG, BUR, LIB, OSA |
| `roles` | `can_manage_students` | ADMIN Y, DEAN N, SIGNATORY N, STUDENT N — only the administrator keeps the student list |
| `semesters` | `sort_order` | 1ST, 2ND, SUMMER |
| `clearance_statuses` | `badge_class`, `sort_order` | CLEARED `g`, IN_PROGRESS `b`, PENDING `y`, NOT_CLEARED `r` |
| `log_actions` | `badge_class` | ADDED `b`, CLEARED `g`, PENDING `y`, NOT_CLEARED `r`, UPDATED `b`, LOGIN `b` |
| `reminder_channels` | — | SMS, EMAIL, PRINT |

Two of those columns do more work than their names suggest.
`offices.sort_order` fixes the order offices print in on the certificate and
is also how the certificate finds the signature block's signatory — `sort_order
= 1` is the Dean's Office. `badge_class` carries the mockup's CSS class (`g`
green, `y` amber, `r` red, `b` blue), so the badge colours are data rather than a
`Switch()` buried in a form.

`roles.can_manage_students` is the whole of the permission model: `'Y'` shows Add
Student, `'N'` hides it. It replaces the mockup's `switchOffice()`, which decided
the same thing in JavaScript.

## `terms`

| Column | Type | Notes |
|---|---|---|
| `term_id` | INT UNSIGNED PK | |
| `school_year` | VARCHAR(9) | `2026-2027` |
| `semester_id` | FK → `semesters` | UNIQUE together with `school_year` |
| `is_current` | CHAR(1) `'Y'/'N'` | indexed; exactly one `'Y'` |
| `date_opened`, `date_closed` | DATE NULL | `date_closed` NULL while the term is open |

Change the current term with `sp_set_current_term`, not by editing the flag: the
procedure clears the old `'Y'` in the same statement that sets the new one, so
there is never a moment with two current terms or none.

## `users`

| Column | Type | Notes |
|---|---|---|
| `user_id` | INT UNSIGNED PK | |
| `username` | VARCHAR(40) UNIQUE | a student's is their student number |
| `password_hash` | CHAR(64) | `SHA2(password, 256)`, lowercase hex, **unsalted** |
| `full_name` | VARCHAR(100) | the name printed in Signatory and on the certificate |
| `position_title` | VARCHAR(60) NULL | |
| `office_id` | FK → `offices`, **NULL allowed** | the office this account signs for; NULL for a student, who signs for nothing |
| `role_id` | FK → `roles` | |
| `is_active` | CHAR(1) | `frmLogin` rejects `'N'` |
| `created_at` | DATETIME | `DEFAULT CURRENT_TIMESTAMP` |

`office_id` is the front-end's whole notion of "which office am I". There is
no office picker; `frmClearance` filters on the logged-in user's office,
and `sp_set_office_clearance` records that user as the signatory.

It is NULL for exactly one kind of account. Students get a sign-in of their
own — username is the student number, password is their last name — so they
can open the system and see where their clearance stands. That credential is
weak and guessable on purpose: it is a lookup of a record the student already
owns, not a secret, and it guards nothing but their own row. `fnLogin` reads
it through a `LEFT JOIN` on `offices`, because an inner one would lock every
student out.

The password is stored as `SHA2(LOWER(TRIM(last_name)), 256)` and matched
through the same expression, so a student can type their name in whatever case
they like. No staff account carries a lower-cased hash, so staff passwords
keep the exact case they were seeded with.

## `students`

| Column | Type | Notes |
|---|---|---|
| `student_id` | INT UNSIGNED PK | |
| `student_no` | VARCHAR(20) UNIQUE | `15-00366` |
| `last_name`, `first_name` | VARCHAR(50) | |
| `middle_name` | VARCHAR(50) NULL | |
| `course_id` | FK → `courses` | college comes through the course |
| `year_level` | SMALLINT UNSIGNED | CHECK 1–6; the form writes 4 (Fourth Year) and never asks |
| `gender` | VARCHAR(10) NULL | CHECK Male / Female / Other |
| `nationality` | VARCHAR(60) NULL | starts as Filipino on the form |
| `birth_date` | DATE NULL | feeds the age on the certificate |
| `guardian_name` | VARCHAR(120) NULL | a parent, **or** whoever is the guardian — one field |
| `mobile_no`, `email`, `address` | VARCHAR(20/100/200) NULL | reminder recipients |
| `remarks` | VARCHAR(500) NULL | |
| `is_active` | CHAR(1) | |
| `created_at` | DATETIME | |
| `created_by_user_id` | FK → `users` NULL | who added the row |

The "Last, First Middle" string the mockup shows is assembled in the views, not
stored. A generated column would look tidier, but Access tries to write back to
every column of a linked table and a generated column rejects that.

Inserting a row here does more than it looks: `trg_students_after_insert`
enrols the student into the current term, creates the five **In progress**
office rows, writes the ADDED log entry, and creates the student's sign-in.
That is why `frmStudent` needs no code beyond Save — and why adding a student
through SQL is enough to give them a working account.

`trg_students_after_update` keeps that account in step. The password IS the
last name, so correcting a last name on the Student page has to correct the
hash too, or the student is quietly locked out of a record the office can
still see. Same for the student number, which is the username. Both are
guarded on the column actually having changed.

## `clearances` — the header

| Column | Type | Notes |
|---|---|---|
| `clearance_id` | INT UNSIGNED PK | |
| `student_id` | FK → `students` | ON DELETE CASCADE |
| `term_id` | FK → `terms` | UNIQUE together with `student_id` |
| `overall_status_id` | FK → `clearance_statuses` | derived — `sp_recompute_overall` owns it |
| `remarks` | VARCHAR(500) NULL | the Student Remarks box |
| `created_at` | DATETIME | |
| `started_at` | DATETIME NULL | when processing began: the day the student was added |
| `due_at` | DATETIME NULL | `started_at` + 21 days — the three-week window |
| `date_completed` | DATETIME NULL | stamped when the last office clears |

## `clearance_signoffs` — one row per office

| Column | Type | Notes |
|---|---|---|
| `signoff_id` | INT UNSIGNED PK | |
| `clearance_id` | FK → `clearances` | ON DELETE CASCADE |
| `office_id` | FK → `offices` | UNIQUE together with `clearance_id` |
| `status_id` | FK → `clearance_statuses` | |
| `signed_by_user_id` | FK → `users` NULL | NULL while the row is untouched |
| `remarks` | VARCHAR(500) NULL | "Outstanding balance: ₱1,500.00" |
| `signed_at` | DATETIME NULL | |
| `updated_at` | DATETIME NULL | set by the procedure, **not** `ON UPDATE` |

This is the only table the four status buttons write to, and they reach it only
through `sp_set_office_clearance`, which upserts the row, recomputes the
header and writes the log entry in one call. The grid is deliberately read-only so
there is no second path that could set a status without an audit row.

`signed_at` carries the day an office made its decision, and PENDING counts as
a decision: "on hold since the 4th, one book outstanding" is what the student
needs to read. IN_PROGRESS is the absence of a decision — the row is back to
outstanding — so it is the one status that clears the date.

`updated_at` is filled in by the procedure rather than declared `ON UPDATE
CURRENT_TIMESTAMP`. The declarative version is neater and breaks Access: the
value changes underneath a linked-table edit, Access compares what it wrote with
what is now there, and refuses the save with "the record has been changed by
another user".

## `activity_logs`

| Column | Type | Notes |
|---|---|---|
| `log_id` | INT UNSIGNED PK | |
| `logged_at` | DATETIME | `DEFAULT CURRENT_TIMESTAMP`, indexed |
| `user_id` | FK → `users` NULL | |
| `action_id` | FK → `log_actions` | |
| `student_id` | FK → `students` NULL | ON DELETE SET NULL |
| `office_id` | FK → `offices` NULL | |
| `description` | VARCHAR(255) NULL | |

`student_id` is SET NULL rather than CASCADE on purpose. Deleting a student
removes their clearance rows — those are current state — but the log entry saying
someone was added and cleared is the record that it happened, and it should
survive. Everything the log line needs to read is in `description`.

## `reminder_templates` and `reminders`

| `reminder_templates` | Type | Notes |
|---|---|---|
| `template_id` | INT UNSIGNED PK | |
| `code`, `name` | VARCHAR(30/60) | BALANCE, UNRETURNED, REQUIREMENTS |
| `subject` | VARCHAR(150) | |
| `body` | VARCHAR(1000) | `{{student_name}}`, `{{student_no}}`, `{{office}}`, `{{term}}`, `{{amount}}`, `{{details}}` |
| `is_active` | CHAR(1) | |

| `reminders` | Type | Notes |
|---|---|---|
| `reminder_id` | INT UNSIGNED PK | |
| `student_id` | FK → `students` | ON DELETE CASCADE |
| `office_id` | FK → `offices` NULL | the office the hold is at |
| `template_id` | FK → `reminder_templates` | |
| `channel_id` | FK → `reminder_channels` | SMS / EMAIL / PRINT |
| `recipient` | VARCHAR(120) NULL | the mobile number or address used |
| `sent_at` | DATETIME | `DEFAULT CURRENT_TIMESTAMP`, indexed |
| `sent_by_user_id` | FK → `users` NULL | |
| `notes` | VARCHAR(255) NULL | |

A row here records a reminder that was raised — and, for the SMS channel, it is
also the record of a message that was really transmitted, through the Android
phone gateway configured in `SMS_GATEWAY_URL`. E-mail is not transmitted: there
is no SMTP account in this build, so an EMAIL row records the intent only.
`recipient` stores the number or address the notice was addressed to, and `notes`
carries the outcome in words — `Sent via the phone gateway.`,
`Gateway failed: …`, or `Recorded only - no SMS gateway is configured.`

## Views and routines

Seven views, all read-only, each one feeding a specific screen:

| View | Grain | Feeds |
|---|---|---|
| `vw_students` | student | the student list, with the display name assembled |
| `vw_clearance_by_office` | student × term × office | the clearance grid — both the office's status and the overall status |
| `vw_clearance_header` | student × term | the certificate header, the details panel, the student's own page |
| `vw_office_signoffs` | student × term × office | the certificate's office table, the student's own page |
| `vw_dashboard_counts` | term | the six stat tiles |
| `vw_office_progress` | term × office | the dashboard's per-office cards |
| `vw_activity_logs` | log row | the Activity Logs page |

Access reaches all seven through **pass-through queries**, never linked tables. A
view has no unique index, so linking one makes Access ask you to nominate a record
identifier — which stalls an unattended build — and the result is read-only
regardless. Writes go to the linked base tables and to the procedures.

| Routine | Does |
|---|---|
| `sp_recompute_overall(clearance_id)` | applies the overall-status rule and stamps `date_completed` |
| `sp_enroll_student_clearance(student_id, term_id)` | header plus five In-progress office rows |
| `sp_set_office_clearance(student_no, term_id, office_id, status_code, remarks, user_id)` | the single write path behind the four buttons |
| `sp_set_current_term(term_id)` | moves `is_current` atomically |
| `sp_log_action(user_id, action_code, student_id, office_id, description)` | one audit row |
| `trg_students_after_insert` | auto-enrols a new student into the current term, and creates their sign-in |
| `trg_students_after_update` | keeps that sign-in in step when the student number or last name is corrected |

`03_routines.sql` ends by re-applying `sp_recompute_overall` to every
clearance. The rule is stored on each row rather than derived at read time, so
a change to the rule leaves every stored answer one edit out of date. The
re-apply runs the same procedure the buttons call — the rule is never written
out a second time — and it is idempotent, so re-running the file is free.

## Why the column types look the way they do

Five constraints run through the whole schema, and all five exist because Access
over ODBC is less forgiving than MySQL:

- **Every table has an `INT UNSIGNED AUTO_INCREMENT` primary key.** A linked table
  with no unique index opens read-only, with no error to explain why.
- **No `BIGINT`.** Access renders BIGINT columns as `#Deleted` — every cell in the
  row, not just that column.
- **No `BIT` or `TINYINT(1)`.** The connector's mapping to Access's Yes/No is
  unreliable, so flags are `CHAR(1)` `'Y'`/`'N'` with a CHECK constraint.
- **No `ON UPDATE CURRENT_TIMESTAMP`.** See `clearance_signoffs.updated_at` above.
- **`VARCHAR`, never `TEXT`, for remarks.** A memo-mapped column is awkward to
  edit in a datasheet cell; `VARCHAR(500)` behaves like a normal text box.

None of these cost anything here. They are only worth knowing if you extend the
schema — a `BIGINT` id added later will break the front-end in a way whose error
message points nowhere near the cause.
