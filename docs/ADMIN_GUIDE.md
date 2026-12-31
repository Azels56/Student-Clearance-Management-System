# Administrator Guide

How to run the Student Clearance Management System from the administrator's
seat, step by step. It assumes the system is already installed; if it is not,
or if you need to rebuild the front-end after a schema change, that is
[ACCESS_SETUP.md](ACCESS_SETUP.md). The tables and columns behind every screen
are in [ERD.md](ERD.md).

Two things to know before you read any further, because they shape everything
below.

**The administrator signs for the Dean's Office.** `admin` is not a super-user
that can sign on behalf of any office from the buttons. It is an account
attached to the Dean's Office with an ADMIN role, so the clearance grid you see
is the Dean's Office column, and the Cleared / In progress / Not cleared buttons
write Dean's Office rows. What the ADMIN role adds is the ability to add
students and to *see* every other office's row for the selected student. To
change another office's row you either sign in as that office or run one SQL
call — both are covered below.

**SMS is really sent; e-mail is not.** **Log SMS** sends the text through an
Android phone with a SIM that sits on the same network as this PC — no
internet, no per-message fee, just the phone's own load (one-time setup: Part
7a). **Log e-mail** has no mail account behind it in this build: it records the
intent and opens the printable notice. Every reminder, sent or not, is recorded
in `reminders` with a note that says exactly what happened, and the notice
can always be printed and handed over.

---

## Quick start — from an empty database to a printed certificate

The short version, in the order the parts below cover it in detail.

1. **Open** `access\ClearanceSystem.accdb`. The Sign in window appears; the
   caret is in the username box, and Enter submits from anywhere.
2. **Sign in** as `admin` / `admin123`. The shell opens on the Dashboard.
   (`dean` / `dean123` signs for the Dean's Office too, but only `admin` keeps
   the student list, so step 3 needs the administrator.)
3. **Students** (left rail) → fill in Student No., Last Name, First Name,
   pick Course, Year level, Semester → **Save student**. The new student is
   enrolled in the current term automatically, with all five offices In progress, with a deadline 21 days out — and gets a sign-in of their own, which the
   green line under the buttons names.
4. **Clearance Processing** (left rail) → the new student is in the grid →
   click the row to select it.
5. Press **Cleared**, **Pending**, or **Not cleared**. The **Confirm panel**
   opens: the student is restated, type the remark, press **Confirm** — or
   Cancel/Esc to write nothing. Pending and Not cleared both refuse an empty
   remark, on purpose.
6. Sign out, sign in as the next office (`registrar123`, `cashier123`,
   `library123`, `osa123`), and repeat step 5 for their rows.
7. Back as `admin` or `dean`: select the student → **Certificate** to preview,
   **Save as PDF** to write `certificate-<student no>.pdf` next to the .accdb.
8. Optional: **Log SMS** really sends through the configured phone gateway;
   **Log e-mail / Print notice** record the reminder and put a printable notice
   on screen (e-mail is not sent — no mail account in this build).
9. **Activity Logs** shows every action, newest first.

To start over with no records: `database\07_clear_data.sql` (keeps accounts and
reference tables), or `install.ps1 -ClearData` from `database\`.

---

## What is in here

Parts 1 to 9 are the walkthrough, in the order you would actually do them.
Everything after that is reference.

| | |
|---|---|
| **Part 1** | Start the system and sign in |
| **Part 2** | Read the window |
| **Part 3** | The Dashboard |
| **Part 4** | Add a student |
| **Part 5** | Clearance Processing — sign, hold, refuse |
| **Part 6** | Print the clearance certificate |
| **Part 7** | Record a reminder |
| **Part 8** | Activity Logs |
| **Part 9** | Finish |
| *Reference* | What the administrator has that a signatory does not |
| *Reference* | Administration the forms do not cover — accounts, term rollover, backups |
| *Reference* | Checking on the system, without opening Access |
| *Reference* | When something looks wrong |
| *Reference* | The shape of a semester |
| *Reference* | Before this leaves your PC |

---

## Before you start

| Needs to be true | How to check |
|---|---|
| MySQL 8.0 is running | `Get-Service MySQL*` shows `Running` |
| `clearance_db` exists with the six accounts | step 1.3 below fails loudly if not |
| Microsoft Access is installed, 64-bit | it has to match the ODBC driver |
| `MySQL ODBC 26.7 Unicode Driver` is installed, 64-bit | ODBC Data Sources (64-bit) → Drivers |

All four were verified on this machine when the system was built. WAMP's own
MySQL (`wampmysqld64`) is not used and should stay stopped — the MySQL service
owns port 3306. (The service is named `MySQL80` on a fresh install; the MySQL
Installer renames it to `MySQL81` when it upgrades the server, which is what
this machine ended up with. `Get-Service MySQL*` prints whichever name is
there, and that is the one to use in the commands below.)

## The accounts

Six accounts ship with the system. Demo passwords are `<username>123` —
**except `librarian`, whose password is `library123`.**

| Sign in as | Password | Name printed on the certificate | Office | Role | Can add students |
|---|---|---|---|---|---|
| `admin` | `admin123` | System Administrator | Dean's Office | Administrator | yes |
| `dean` | `dean123` | Romero, Romesa D. | Dean's Office | Dean's Office | yes |
| `registrar` | `registrar123` | Reyes, Maria L. | Registrar's Office | Office signatory | no |
| `cashier` | `cashier123` | Cashier | Bursar's Office | Office signatory | no |
| `librarian` | `library123` | Santos, Juan P. | Library | Office signatory | no |
| `osa` | `osa123` | Cruz, Ana M. | OSA | Office signatory | no |

`Cashier` as a signatory name is a placeholder carried over from the HTML
mockup, not a person. Replace it with a real name before anyone prints a
certificate for real — the SQL is in *Rename a signatory* below.

### The student accounts

These six are not the only sign-ins. **Every student gets an account of their
own**, created automatically the moment their row is saved on the Students
page. There is nothing to set up and no list to keep:

| They sign in with | Their password |
|---|---|
| their student number — `24-01002` | their last name — `delacruz` |

The password is not case-sensitive: `Dela Cruz`, `delacruz` and ` DELA CRUZ ` all work.
It is a deliberately weak, guessable credential — it is a way for a student to
look up a record that is already theirs, not a secret, and it opens nothing but
their own clearance. Students created before this was added were given accounts
when the database was upgraded, so an existing intake already has them.

Two things follow from that, and both are normal rather than faults:

- **There is no change-password screen**, and no way for a student to lock
  themselves out. If a last name is corrected on the Students page, the
  password follows it automatically.
- **A student who is deleted or switched off cannot sign in.** The account
  stays, but the sign-in refuses with "That student record is no longer on
  file" — which is the honest answer, and what to say if one of them asks.

What a student sees when they sign in is *My clearance* — one row per office,
with that office's status, who decided it, when, and the remark they left.
It is read-only. They can look; they cannot sign anything.

---

## Part 1 — Start the system and sign in

### 1.1 Make sure MySQL is up

Access holds no data of its own — it is forms over MySQL. With the server down
the login screen still opens, but the password check cannot run and the screen
says `Cannot reach MySQL:` instead of letting anyone in.

```powershell
Get-Service MySQL*
```

If it says `Stopped`, start it from an **administrator** PowerShell (the name
comes from the command above — `MySQL80`, or `MySQL81` on this machine):

```powershell
Start-Service MySQL80
```

### 1.2 Open the front-end

Double-click:

```
...\Student Clearance Management System\access\ClearanceSystem.accdb
```

The window opens with no ribbon and no navigation pane. That is deliberate —
the app is meant to look like an application, not like Access — and it is
undone by closing Access, not by signing out. To get the ribbon back for one
session, hold **SHIFT** while opening the file, which skips the startup form
entirely. `F11` brings back the navigation pane alone.

### 1.3 Sign in

Type `admin` / `admin123` and press **Sign in**.

What happens behind that button: the password is hashed by MySQL
(`SHA2(...,256)`) and compared server-side, your office and role are read from
the `users` table, the current term is loaded, the four data queries are
rewritten to your office and term, and a `LOGIN` row is written to
`activity_logs`. A wrong password writes nothing.

The message tells you which of two things went wrong. `Wrong username or
password.` means exactly that — and an account that has been switched off
reports the same, by design. `Cannot reach MySQL:` followed by a driver error
means the server is down or the connection is broken, so go back to 1.1.

---

## Part 2 — Read the window

The dark green bar across the top carries the system name on the left and, on
the right, who you are: your name, your office and job title under it, then a
chip with the **current term** — `2025-2026 / 2nd Semester` as things stand: the
second semester is when a graduating student settles everything, so that is the
term the system runs on.
Everything on every page is filtered to that term. **Sign out** and **Exit** are
the two buttons at the far right, and they are the only ways out of the window:
it has no close button, so nobody can end up looking at an empty Access shell
with the navigation pane hidden.

The rail down the left side is the whole application. At its foot, a SIGNED IN AS
card repeats your name with your role and office code — `Administrator | DEAN`
for `admin` — so there is never a question of which office you are about to sign
for.

| Page | What it is for |
|---|---|
| **Dashboard** | Where the term stands, at a glance |
| **Clearance Processing** | The working screen — sign, hold, refuse, print, remind |
| **Students** | Add a student, or open one and update their details |
| **Student card** | Every student in the term on one page, with how far each has got |
| **Activity Logs** | Who did what, most recent first |

The rail closes up over anything your role cannot use, rather than leaving a
gap, and the order is the same for every account. Sign in as `registrar` and
**Students** is gone; the two items below it move up a slot each.

A student's rail is one item: **My clearance**. No Dashboard, no Clearance
Processing, no Students, no Activity Logs — and the window opens straight on
that page. The Dashboard is the office's view of the whole term, all counts and
queues for people who have to act on them; a student has exactly one clearance
and no decisions to make about it.

**Add Student appears only for the administrator.** Sign
in as `registrar` and the button is not merely disabled, it is gone, and the
rail closes up so nothing looks broken.

---

## Part 3 — The Dashboard

The page opens with the system's full name — **Student Clearance Management
System** — and the current term beside it. Below that, six tiles count students
in the current term: **Total, Cleared, In progress, Pending, Not cleared,
Overdue**. Below them, one card per clearing office.

Each office card, read top to bottom, is: the office's name and the percentage
of its students it has signed; **a picture of where it is**; where that is in
words; what the desk handles; a two-line tally; and a progress bar. A coloured
band runs across the top of every card, and it is the fastest thing on the page
to read:

| Band | Means |
|---|---|
| **Green** | No office business outstanding — every student signed, or well on the way with nothing refused and nothing on hold |
| **Amber** | At least one student is on hold at this desk, with a reason on file |
| **Red** | At least one student has been refused by this desk |

So a glance across the tops of the five cards tells you which desk the queue is
stuck at. Beside the section heading, `n of 5 offices fully signed` counts how
many desks have finished everybody.

Three things about the numbers worth knowing so you don't misread them:

- The six tiles are the **overall** status per student, one student counted
  once. A student is Cleared only when all five offices have signed; one
  outstanding office makes the whole student Pending, and any refusal makes
  them Not Cleared.
- **Pending and In progress are different things**, which is why they get a
  tile each. In progress means no office has decided. Pending means an office
  looked at the student and put a reason on file — a book still out, a balance
  unpaid. Pending is the tile to act on: those students are waiting on
  something specific, and you can read what it is on Clearance Processing.
  A student held up at one office is Pending even while the other four have
  signed, so the tile can be high on a day with nothing else wrong.
- The office cards are **not** filtered to your office. All five always show,
  even the ones you cannot sign for. That is the point of the page — it is how
  you tell which desk the queue is stuck at.

On a database with no students the tiles read `0` and every card says
`0 of 0 cleared` / `no students yet`. That is correct, not an error.

**The pictures are placeholders** until somebody replaces them:
`access\office-maps\DEAN.png` and its four siblings ship as pale cards reading
"A picture of this office goes here". Drop a photograph over the file — same
name, same folder — and the dashboard and the students' own page both pick it
up with no rebuild. The frame is 1.7:1, near enough to the shape a phone camera
takes, and the picture is fitted inside it rather than cropped or stretched, so
a taller or wider photograph simply sits in the middle with space around it.
The path is stored per office in `offices.image_path`, so a different filename
needs that column updated too.

**Refresh** re-reads the term. Use it after other offices have been signing —
the page does not poll. The last six log entries sit at the foot of the page;
the full history is one click away on **Activity Logs**.

---

## Part 4 — Add a student

**Only the administrator keeps the student list.** The Dean's Office and the
signatories sign clearances; the rail simply does not offer them this page.

### 4.1 Fill in the form — or open one and edit it

Click **Students**. The cursor lands in Student number, and the page is ready for
a new student. To change one who is already on file, use **Find a student**: start
typing a number or a name, pick them from the list, change what you need, and
press **Save student**. The same button does both jobs — it adds a new student,
and it writes over the one the picker opened.

| Field | Required | Notes |
|---|---|---|
| Student number | **yes** | Must be unique. This is the number everything else is keyed on |
| Last name | **yes** | |
| First name | **yes** | |
| Middle name | no | |
| Course | **yes** | Pick from the list — BSIT, BSCS, BSIS (all under SCS) |
| Gender | no | Male, Female or Other — left blank if nobody has said |
| Birthday | no | Feeds the age on the certificate's student bar |
| Nationality | no | Starts as Filipino |
| Parents / guardian | no | A parent, or whoever is responsible for the student — one box, because it is not always a parent |
| Mobile number | no | Needed later if you want to record an SMS reminder |
| E-mail | no | Needed later if you want to record an e-mail reminder |
| Address | no | |
| Remarks | no | The student's own remark — editable on Clearance Processing (STUDENT REMARKS) and printed on the certificate |

There is **no year-level field**: everyone on this list is Fourth Year, because
clearance is graduating business. The page writes the 4 in for you and says so
under the buttons.

The **STUDENT ID** at the top of the card is the row's key — `(new)` until you
save, then the number MySQL assigned. It is the same number the clearance grid
shows and the log reports for the selected student.

### 4.2 Save

Press **Save student**. Adding a student gives you:

```
25-00001 saved and enrolled in 2025-2026 / 2nd Semester -- all five offices In progress, due in three weeks.
```

Editing one gives `25-00001 updated.` A green line means it worked; a red line
names the box that needs attention, and the cursor is put there.

The enrolment is not done by the form. A database trigger
(`trg_students_after_insert`) creates the clearance header and its five
**In progress** office rows the instant the student row lands, and stamps the
**three-week deadline** — started today, due 21 days on. That is why the student
turns up on Clearance Processing immediately, for every office at once, and why
their due date is already on the page.

If the save fails, the usual cause is a student number already on file — the
message says so. Nothing is written on a failure.

### 4.3 Next student

**Clear the form** gives you a blank one. It asks first if you have typed
anything, so a stray click cannot throw away a half-entered student.

### 4.4 What this form deliberately cannot do

It is an add-only form. It never shows an existing student, so it cannot be
used to correct a misspelt name, change a course, update a mobile number or
delete anyone. Those are administrator jobs and they are done in SQL — *Correct
or remove a student* below.

---

## Part 5 — Clearance Processing

This is where the work happens. Click **Clearance Processing**.

### 5.1 What the grid is showing you

One row per student enrolled in the current term, and the status column is
**your office's** status — the Dean's Office, when you are signed in as `admin`.
The column heading says which office, in capitals, so there is no doubt. The
overall status sits in its own column beside it, so you can see both "I have
signed" and "the student is still not finished".

The row you click is **tinted green**, and the panel underneath follows it: that
is the row every button on the page acts on. Nothing is tinted until you click,
which is the point — before a click there is no row for the buttons to act on.

The line under the grid counts what you are looking at:

```
20 students in Dean's Office for 2025-2026 / 2nd Semester.
```

### 5.2 Find a student

Start typing in the search box — **the list filters as you type**, no button
needed. Pressing **Enter** or clicking **Search** does the same thing, and the
match is case-insensitive, so `delacruz`, `Dela Cruz` and `24-01002` all find the
same student. The footer says what it did (`1 match for "Dela Cruz"`), and the
caret stays in the box so the next search is one keystroke away. **Show all**
clears it and brings the whole office list back.

A search that finds nothing says so plainly — `Nothing matches "bern" in Dean's
Office.` — rather than leaving you with an empty grid to interpret.

### 5.3 Select a student

Click the row. The panel below fills in: name, course and year, the row's keys
(**Student ID** and **Clearance ID**, on the right of that line), the current
status, the student's own remarks — the **STUDENT REMARKS** box, which you can
type in and save with **Save student remarks**; that text is what the
certificate prints under STUDENT REMARKS — and, because you are an
administrator, **ALL OFFICES FOR THIS STUDENT** on the right, listing all five
offices with each one's status, signatory and date.

That panel is the administrator's real advantage. A signatory sees only their
own row and a note saying so. You can tell a student exactly which desk to go
to next without signing in as anyone else.

### 5.4 Sign, hold, or refuse

Four buttons, all writing your office's row for the selected student:

| Button | Means |
|---|---|
| **Cleared** | This office is satisfied. Stamped with your name and today's date |
| **In progress** | Back to outstanding — nothing decided yet. This is how you undo a premature Cleared, and it is the state every student starts in |
| **Pending** | On hold, for the reason in the remark — a book not returned, a balance unpaid. Stamped with your name and today's date, because the hold is a decision |
| **Not cleared** | This office is refusing to sign, for the reason in the remark. Also stamped with your name and the date |

**Pending is the everyday button; Not cleared is the last resort.** Both record
your name, your reason and the date, and both stop the student's clearance from
completing — the difference is what they tell the student. Pending says "bring
this back and we will sign". Not cleared says "this office will not sign". Use
Pending for the things students routinely fix — a library book, a form, a fee —
because the remark goes straight to the student's own page and there is nothing
else they need to be told.

Each button opens the **Confirm panel** first — the same small dialog the
mockup draws:

```
+-- Mark as Cleared -------------------------+
|  Student: Valdez, Rochel Ann Carmona (15-00366)     |
|                                              |
|  REMARKS                                     |
|  [ what the student sees on the notice ... ] |
|                                              |
|                    [ Cancel ]  [ Confirm ]   |
+----------------------------------------------+
```

The panel restates the student, shows who the signature will be recorded as,
and carries a **Remarks** box pre-loaded with whatever is already stored, so
you can see what you are about to overwrite. **Confirm** saves; **Cancel** (or
Esc) writes nothing at all.

**Pending and Not cleared will not go through with an empty remark.** Confirm
stops and tells you to type what is outstanding, and *why this is on hold* for
Pending — for example, "One library book still out: Introduction to Computing."
The remark is what the student reads on the printed notice, on their own page
and on the certificate, so a hold with no reason on file would leave them with
nothing to act on. Cleared and In progress need no remark.

The **REMARK FOR THIS OFFICE** box on the page below the grid is a read-only
display of the stored remark — it is what the panel's box is pre-loaded from.
Type in the panel, not there. (The box beside it, **STUDENT REMARKS**, is the
student's own remark and is editable on the page — see 5.3.)

One Confirm does four things in a single database call
(`sp_set_office_clearance`): it writes your office's row with you recorded
against it, recomputes the student's overall status by the rule below, dates the
row if it is a decision, and writes an audit row carrying the remark. It cannot
get half of that done.

**The overall status rule.** Any office Not Cleared → the student is Not
Cleared. Otherwise, all five cleared → **Cleared**; any office Pending → the
student is **Pending**; anything else → **In progress**. A refusal outranks a
hold and a hold outranks silence, so a student held up at the Library reads
Pending on the dashboard rather than In progress. This lives in one place in
the database, so the grid, the dashboard, the certificate, the student's own
page and the SQL can never disagree.

### 5.5 Correcting a mistake

Pressed Cleared on the wrong student? Press **In progress** on that student — the
overall status recomputes and both changes stay in the activity log. Nothing is
destroyed and nothing needs a database repair.

### 5.6 What the student sees

Worth reading once, because it explains what they will ask you about. A student
signing in with their student number and last name lands on **My clearance**,
which shows, in this order:

- their name, student number, year and course, and the term;
- their **overall status** and their deadline, with how many days are left —
  or how many they are over;
- their own remarks, if any are on file;
- then **one row per office**, in the order the certificate prints them: the
  office, a picture of where it is, its location and what it handles, its
  status, who decided it and when, and the remark that office left.

Everything an office types into the Confirm panel shows up there, which is the
point of the two buttons that require a remark. "Bursar's Office — Pending —
Outstanding balance of P1,500.00 for miscellaneous fees." is a sentence the
student can act on without asking anyone. An office that has recorded nothing
reads *"This office has not recorded anything yet."*, and one that signed
without comment reads *"Signed off with nothing outstanding."* — so a blank
never has to be interpreted.

The page is read-only and it is the whole of their session. They cannot sign
anything, cannot see another student, and cannot reach the Dashboard, Students
or Activity Logs pages — the rail does not offer them and `fnNav` refuses them
by name if they are reached another way.

---

## Part 6 — Print the clearance certificate

With a student selected on Clearance Processing:

- **Certificate** opens the printable certificate on screen. Print it from
  Access's print command, or `Ctrl+P`.
- **Save as PDF** writes the file and tells you where it went:

  ```
  ...\Student Clearance Management System\access\certificate-25-00001.pdf
  ```

  Same folder as `ClearanceSystem.accdb`, named after the student number.

The certificate carries the student information bar, one line per office with
that office's status, signatory and date, the remarks, and the signature block.

Both buttons refuse to open without a student selected, and both check that the
clearance still exists in the database first. That check is there because a
certificate rendered against a missing clearance came out as a blank page with a
signature line under it — a document that looks signed and says nothing must not
be printable.

Printing a certificate for a student who is not fully cleared is allowed and
sometimes what you want: the certificate then shows which offices are
outstanding and what they are waiting for. It is only a *clearance* certificate
when every line reads Cleared.

---

## Part 7 — Record a reminder

Select a student on Clearance Processing, then **Log SMS**, **Log e-mail** or
**Print notice**.

**Log SMS really sends** — when a phone gateway is configured (Part 7a below,
one-time setup). The text goes out through the Android phone's own SIM, so
there is no internet provider and no per-message fee. The message that is sent
is short by design, about one text:

```
STUDENT CLEARANCE: Valdez, Rochel Ann (15-00366) - clearance is on hold at
the Bursar's Office. Outstanding balance of 1,500.00 - please settle it.
```

**Log e-mail does not send.** There is no mail account in this build. It
records the intent and opens the printable notice. And every reminder — sent,
printed or merely recorded — writes a row into `reminders`: who, which
office, which template, which channel, which recipient, timestamped, attributed
to you, and a **notes** column that says exactly what happened
(`Sent via the phone gateway.`, `Gateway failed: …`, `Recorded only - …`).
Read that column before telling a student they were notified.

Which notice comes out depends on the office you are signed in as: the Bursar's
Office sends the outstanding-balance notice, the Library the unreturned-items
notice, everyone else the pending-requirements notice. The office's remark is
substituted into the notice body and the SMS, which is another reason to keep
the remark specific.

If the phone is off, out of signal, or no gateway is configured, nothing
breaks: the reminder is still logged, the note says why it did not go out, and
the printable notice still opens. Print it and hand it over, or use the
recorded row as evidence the student was told.

Four things will stop a reminder outright:

- No student selected.
- **Your office has already cleared this student.** Every notice says the
  clearance is on hold at *this* office, so it would be untrue. If another
  office is holding things up, that office sends its own notice.
- SMS with no mobile number on file, or e-mail with no e-mail address —
  it tells you to print the notice instead. Print needs neither.
- Nothing else: a dead gateway is reported, not fatal.

### Part 7a — One-time setup for the SMS phone

Full walkthrough in [ACCESS_SETUP.md](ACCESS_SETUP.md#sending-sms-through-the-phone-gateway);
the short version: put an SMS-gateway app on an Android phone with a SIM, test
the app's URL in the PC's browser (`http://<phone-ip>:8080/send?phone=…&message=…`),
paste the same URL into `SMS_GATEWAY_URL` in `access\basApp.txt` with `{to}` and
`{msg}` in place of the number and text, then rebuild with
`Build-AccessFrontend.ps1 -Force`. The phone and the PC must be on the same
network — the same WiFi, or the PC joined to the phone's hotspot; no internet
is involved.

---

## Part 8 — Activity Logs

Every sign-in, every student added and every status change, newest first, up to
the last 400 entries. Each row shows the time, the action, who did it, which
student, which office, and the remark that was typed at the time.

Use the **action** dropdown to filter to one kind of event, **Show all** to clear
the filter, **Refresh** to pick up what other offices have done since you opened
the page.

The right-hand end of the line under the grid names the row the highlight is on
— `Log entry 128`. That is `activity_logs.log_id`, so it matches an entry to a
row in SQL without guessing by timestamp.

The log is not filtered to your office — every account sees all of it. That is
intentional: it is the audit trail, and an audit trail you can narrow to
yourself is not much of one.

Nothing here can be edited or deleted from the front-end.

---

## Part 9 — Finish

**Sign out** asks to confirm, closes the pages and returns to the login screen,
ready for the next person. The Access session stays open, so the ribbon stays
hidden.

**Quit** closes Access and restores the ribbon on the way out.

Either way there is nothing to save. Every change went to MySQL when you made
it.

---

## What the administrator has that a signatory does not

| | `admin` | An office signatory |
|---|---|---|
| Add Student | yes | button is hidden, and the page refuses if reached another way |
| ALL OFFICES panel for the selected student | visible | hidden, with a note explaining why |
| Clearance grid | Dean's Office rows | their own office's rows |
| Cleared / In progress / Pending / Not cleared | writes the Dean's Office row | writes their own office's row |
| Dashboard, all five office cards | yes | yes — same page for everyone |
| Activity Logs | all offices | all offices |
| Certificate and PDF | yes | yes |
| Reminders | yes, for the Dean's Office | yes, for their own office |

The one role that can add students is the one with
`can_manage_students = 'Y'` in the `roles` table — `ADMIN`. The Dean's Office
signs clearances; it does not keep the student list. Nothing in the front-end is
hard-coded to a username — and note that the grid follows the account's
**office**, not its role. An ADMIN account attached to the Library would see and
sign the Library's rows; `admin` sees the Dean's Office because that is the
office it belongs to.

| | A student |
|---|---|
| Rail | My clearance, and nothing else — the one item sits in the top slot |
| Dashboard | not offered. It is the office's view of the whole term |
| Clearance grid | their own five office rows, read-only |
| Signing anything | no — no button, and the pages refuse if reached another way |
| Students, Student card, Activity Logs | none of them |

---

## Administration the forms do not cover

These are the jobs there is no screen for. They are done in SQL, through the same
low-privilege account the front-end uses, so none of them needs `root`:

```powershell
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u clearance_app -p -D clearance_db
```

`-p` with nothing after it prompts for the password rather than leaving it in
your command history. The password is in `database\05_app_user.sql`. MySQL
Workbench works just as well if you prefer a window; connect as `clearance_app`
to `clearance_db`.

Every statement in this section was run against this database before it was
written down — inside a transaction that was rolled back, so nothing was left
behind — apart from the two that need `root`, the backup and the restore. Where a
statement is destructive it says so.

### Rename a signatory

The name printed on every certificate that office signs. Changing it does not
alter certificates already saved as PDF.

```sql
UPDATE users
   SET full_name = 'Dela Cruz, Juan M.', position_title = 'Cashier'
 WHERE username = 'cashier';
```

### Add an account

One per person who needs to sign. `role_id` decides what they can do; `SIGNATORY`
is the right role for an office, `DEAN` for the Dean's Office, `ADMIN` for
another administrator.

```sql
INSERT INTO users (username, password_hash, full_name, position_title,
                   office_id, role_id, is_active)
VALUES ('assistreg', SHA2('ChangeMe123', 256), 'Reyes, Ana B.', 'Assistant Registrar',
        (SELECT office_id FROM offices WHERE code = 'REG'),
        (SELECT role_id      FROM roles       WHERE code = 'SIGNATORY'), 'Y');
```

Office codes are `DEAN`, `REG`, `BUR`, `LIB`, `OSA`. Two accounts can share
an office — whichever one signs is the name that gets stamped on the row.

### Reset a password

There is no change-password screen. MySQL does the hashing, exactly as the login
does:

```sql
UPDATE users SET password_hash = SHA2('TheNewPassword', 256)
 WHERE username = 'registrar';
```

### Switch an account off, and back on

Prefer this to deleting an account. The account stops being able to sign in, and
every row it already signed keeps its name.

```sql
UPDATE users SET is_active = 'N' WHERE username = 'osa';   -- off
UPDATE users SET is_active = 'Y' WHERE username = 'osa';   -- on again
```

### Correct another office's status

The one thing an administrator can do in SQL that the buttons will not do:
write a status for an office you are not signed in as. Same procedure the
buttons call, so the overall status is recomputed and the audit row is written
exactly as if the office had done it itself.

```sql
CALL sp_set_office_clearance(
  '25-00001',                                                   -- student number
  (SELECT term_id FROM terms WHERE is_current = 'Y'),            -- term
  (SELECT office_id FROM offices WHERE code = 'BUR'),    -- office
  'CLEARED',                       -- CLEARED | PENDING | NOT_CLEARED
  'Settled at the cashier, receipt 44812.',                      -- remark, or NULL
  (SELECT user_id FROM users WHERE username = 'admin'));         -- who is doing it
```

The log will say `admin` did it, which is the honest record. Use it to unstick a
clearance when a signatory is away — not as a routine shortcut, because the
whole point of the per-office rows is that each office answers for its own.

### Correct or remove a student

The Student page edits every field the form carries — name, course, gender,
birthday, nationality, parents or guardian, contacts, address and remarks. What
it deliberately does not do is **delete** anyone, or change a student's term
enrolment. For those, and for bulk edits, use SQL:

```sql
UPDATE students
   SET first_name = 'Jonathan', mobile_no = '09171234567', email = 'jm@example.edu'
 WHERE student_no = '25-00001';
```

Deleting is destructive and cascades: the student's clearance header, all five
office rows and their reminder history go with them. The activity log rows
survive with the student blanked out, so the audit trail keeps a record that
something was done to a student who is no longer on file. Prefer switching them
off:

```sql
UPDATE students SET is_active = 'N' WHERE student_no = '25-00001';
```

Delete only for a row entered by mistake, and check what you are about to remove
first:

```sql
SELECT student_id, student_no, last_name, first_name FROM students
 WHERE student_no = '25-00001';
DELETE FROM students WHERE student_no = '25-00001';
```

### Open a new term and roll the students over

The system runs on the **second semester** of a school year, because that is when
a graduating student settles every accountability. When the next batch arrives,
three steps, in this order. Say the new term is the 2nd Semester of 2027-2028.

**1. Create the term.** Each school year and semester pair may only exist once,
so this errors if the term is already there — which is the answer to "did I
already do this?".

```sql
INSERT INTO terms (school_year, semester_id, is_current)
SELECT '2027-2028', semester_id, 'N' FROM semesters WHERE code = '2ND';
```

Semester codes are `1ST`, `2ND`, `SUMMER`.

**2. Make it the current term.** Every page in the front-end follows this, and
only one term can hold it — the procedure closes the old one for you.

```sql
SET @t := (SELECT t.term_id FROM terms t
             JOIN semesters s ON s.semester_id = t.semester_id
            WHERE t.school_year = '2027-2028' AND s.code = '2ND');
CALL sp_set_current_term(@t);
```

**3. Enrol the students.** The trigger only enrols a student when the student row
is first created, so an existing student needs one call per person. Generate the
calls, then run what comes out:

```sql
SELECT CONCAT('CALL sp_enroll_student_clearance(', student_id, ', ', @t, ');')
  FROM students WHERE is_active = 'Y' ORDER BY student_id;
```

Each call creates that student's header plus five PENDING office rows. It is safe
to re-run — a student already enrolled in the term is left alone.

Nothing from the old term is touched. It stays queryable, and every certificate
already issued still says what it said.

### Back up, and restore

Run these as `root`. A full backup includes the views, procedures and the
trigger, and reading those needs privileges the front-end account deliberately
does not have.

From the project folder:

```powershell
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysqldump.exe" -u root -p `
    --routines --triggers --single-transaction `
    --result-file="backup-clearance_db-$(Get-Date -Format yyyyMMdd).sql" `
    clearance_db
```

`--result-file` rather than `> file.sql` on purpose. PowerShell writes redirected
output in its own text encoding, which can leave a dump MySQL will not read back;
letting mysqldump write the file sidesteps that.

Restoring **overwrites everything in the schema** — it is not a merge. PowerShell
has no `<` input redirection, and piping the file in breaks the password prompt,
so do it from inside the client. Connect:

```powershell
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db
```

then at the `mysql>` prompt, with forward slashes in the path:

```sql
source C:/path/to/Student-Clearance-Management-System/clearance_db-backup.sql
```

Take a backup before a term rollover and before any bulk SQL. It is the only
undo this system has.

### Start over with empty tables

`database\07_clear_data.sql` empties the students, clearances, office rows,
activity logs and reminders and leaves the accounts, offices, courses, statuses
and terms in place. It is destructive and there is no confirmation prompt.

From the project folder:

```powershell
cd ".\database"
powershell -NoProfile -ExecutionPolicy Bypass -File ".\install.ps1" -ClearData
```

Its last few `ALTER TABLE ... AUTO_INCREMENT = 1` lines need `root` and are
cosmetic — skip them and the next student simply gets the next id rather than
id 1. To put the twenty demo students back instead, `-WithDemoData`. Both
switches are documented in [ACCESS_SETUP.md](ACCESS_SETUP.md).

---

## Checking on the system

Useful things to run when you want the numbers without opening Access. All four
work as `clearance_app`.

Where the current term stands — the same four numbers as the dashboard tiles:

```sql
SELECT school_year, semester_name, total_students, cleared_count,
       pending_count, not_cleared_count
  FROM vw_dashboard_counts
 WHERE term_id = (SELECT term_id FROM terms WHERE is_current = 'Y');
```

Which office is holding up the most students:

```sql
SELECT office_name, total_students, cleared_count, pending_count, not_cleared_count
  FROM vw_office_progress
 WHERE term_id = (SELECT term_id FROM terms WHERE is_current = 'Y')
 ORDER BY not_cleared_count DESC, pending_count DESC;
```

Everything outstanding for one student, office by office:

```sql
SELECT office_name, status_name, signatory_name, signed_at, remarks
  FROM vw_office_signoffs
 WHERE student_no = '25-00001'
 ORDER BY office_name;
```

Who has been signing today:

```sql
SELECT logged_at, action_name, user_name, student_no, office_name, description
  FROM vw_activity_logs
 WHERE logged_at >= CURDATE()
 ORDER BY logged_at DESC;
```

---

## When something looks wrong

| What you see | What it is |
|---|---|
| `Cannot reach MySQL:` on the login screen | The server is not running. `Start-Service MySQL80` (or `MySQL81` — check with `Get-Service MySQL*`) from an administrator prompt |
| A password you know is right is refused | The account is switched off (`is_active = 'N'`), or someone reset the password. Both look identical on purpose |
| A student cannot sign in | Remember the password is their **last name**, and the username is their **student number**. `That student record is no longer on file` means the student was deleted or switched off — not that the password is wrong |
| No **Students** in the rail | Only the administrator keeps the student list; the Dean's Office and the signatories sign clearances instead |
| No **Clearance Processing** in the rail | That is a student's account. Students sign nothing and see only their own clearance, so the rail offers them **My clearance** and nothing else — not even the Dashboard |
| `No students are enrolled in <term> yet.` | Correct for an empty term. Add students, or roll the existing ones over — step 3 of the rollover |
| The grid is missing students you know are there | A search filter is still applied. **Show all** |
| Dashboard numbers look out of date | It does not poll. **Refresh** |
| A student's overall status reads Pending but no office is refusing them | Correct. One office has put a hold on with a reason; the other four may have signed. The reason is on the student's own page and in the Activity Logs |
| **Pending** or **Not cleared** will not go through | The remark box is empty. It is required for both, and only for those two |
| The office pictures are blank rectangles | They are placeholders — the files say so. Replace `access\office-maps\<CODE>.png` with a photograph, same name and folder, and it appears without a rebuild |
| `... has already cleared this student` on a reminder | Your office has signed, so a notice from your office would be untrue. The office still holding it up sends its own |
| `Click a student in the list first.` | Select a row before Certificate, PDF or a reminder |
| No ribbon, no navigation pane | By design. SHIFT while opening skips startup; `F11` shows the pane |
| `#Deleted` in a grid, or a write-conflict dialog | An ODBC-level problem, not a form problem. See the troubleshooting table in [ACCESS_SETUP.md](ACCESS_SETUP.md) |
| `Compile error: Sub or Function not defined` | `basApp.txt` was edited without rebuilding the `.accdb`. `Build-AccessFrontend.ps1 -Force` |

---

## The shape of a semester

The whole cycle, in order, with where each step lives.

1. **Open the term** and make it current — SQL, *Open a new term and roll the
   students over*.
2. **Get the students in.** New students through Students, returning students
   through step 3 of the rollover.
3. **Offices work their queues.** Each signatory signs in and clears, holds or
   refuses their own rows. You watch the Dashboard to see which desk is behind.
4. **Chase the stragglers.** Filter the grid, record reminders, hand out the
   printed notices.
5. **Unstick what needs it.** A signatory away for the week is the case for
   *Correct another office's status*.
6. **Issue certificates** to students whose five offices all read Cleared.
7. **Back up** before you roll into the next term.

---

## Before this leaves your PC

Four things are the way they are because this is a local build, and all four
are wrong for anything shared:

- **The demo passwords are published** — in this file, in
  `database\04_seed_data.sql`, and in the mockup. Change all six before anyone
  else can reach the machine.
- **Every student's password is their own last name**, which anyone who knows
  the student already knows — and on a shared machine any student could sign in
  as any other by guessing. That is acceptable for a record lookup on one PC
  behind the registrar's desk; it is not acceptable over a network. If this ever
  moves off this machine, students need real passwords before it does.
- **`users.password_hash` is unsalted SHA-256.** It is hashed by MySQL, because
  that is the only hash Access can verify through a pass-through query, and it
  means two students who share a surname share a hash. Fine for a school
  project; not a pattern to carry into anything real.
- **The `clearance_app` password is plaintext in two places** — in
  `database\05_app_user.sql` and in every linked table's connection string
  inside the `.accdb`. That account is limited to reading and writing rows and
  running the procedures: no schema changes, no privilege changes, and it is
  never `root`. Changing it means changing both places and rebuilding the
  front-end.
