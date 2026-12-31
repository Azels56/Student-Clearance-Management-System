# Access front-end setup

`ClearanceSystem.accdb` holds no data. Every row lives in MySQL; Access
supplies the forms, the activity log and the printable certificate, and talks
to MySQL over ODBC. Two consequences worth knowing up front:

- Nothing you enter in Access is stored in the `.accdb`. Back up the MySQL
  database, not the front-end file.
- The `.accdb` is **generated**. `Build-AccessFrontend.ps1` deletes and rebuilds
  it, so anything you re-draw by hand is lost on the next run. Change
  `access\basBuilder.txt` instead and re-run the script.

## What has to be installed

| Component | Why | This machine |
|---|---|---|
| MySQL Server 8.0 | holds the data | installed, service `MySQL80` — or `MySQL81` if the MySQL Installer has since upgraded it (`Get-Service MySQL*` prints the name) |
| MySQL Workbench 8.0 | runs the install scripts | installed |
| MySQL Connector/ODBC, **64-bit** | Access's link to MySQL | 26.7 Unicode + ANSI |
| Microsoft Access, **64-bit** | the front-end | Office 16, x64 |

The bitness line is the one that matters. 64-bit Access cannot use a 32-bit
ODBC driver, and the error it gives ("Data source name not found and no default
driver specified") never mentions bitness. Both halves here are 64-bit, so this
is already right — just don't "fix" it later by installing the 32-bit connector.

**Workbench is a window, not a participant.** The front-end talks straight to
the MySQL *Server* over ODBC — server, port, database and account are written
into `access\basApp.txt` and baked into the linked tables at build time (see
*Where the front-end connects*, below). MySQL Workbench is only a convenient
way to look at the same database by hand, and the system runs identically
whether it is installed or not. Installing Workbench without a server gets you
nothing; the server without Workbench is all the system needs.

WAMP is present in `C:\wamp64` and its `wampmysqld64` service is stopped. Leave
it that way: the MySQL service owns port 3306.

## Step 1 — install the database

Needs `root`, because creating a schema and a user is DDL.

**With Workbench** (simplest): open each file from `database\` and press the
lightning bolt, in this order:

```
01_schema.sql      tables, keys, indexes, CHECK constraints
02_views.sql       7 read-only views
03_routines.sql    5 stored procedures + 1 trigger
04_seed_data.sql   reference data, the two terms, the six sign-in accounts
05_app_user.sql    the clearance_app account Access connects as
```

Those five give you a working, empty system: the offices, the courses, the
current term and the six logins, and no student records at all. Two optional
files handle the demo data, and neither is needed for the system to run:

```
06_demo_data.sql   the mockup's 21 students, their office rows and its 6 log entries
07_clear_data.sql  deletes every student record again, keeping the six accounts
```

`06` used to be part of `04`, and was split out so that reinstalling does not
quietly put the twenty demo students back. Both are re-runnable, and `07` is the
file to reach for when you want to hand the system over with real data only.

`07`'s last five statements reset the `AUTO_INCREMENT` counters, which needs
`ALTER` — `clearance_app` does not have it. They are last on purpose: run the
file as `clearance_app` and everything that matters still happens, and only the
tail fails. Skipping them costs nothing but a gap in the id sequence.

**Or from the command line:**

```powershell
cd "database"
powershell -NoProfile -ExecutionPolicy Bypass -File ".\install.ps1"
```

It prompts for the root password and pipes each file through `mysql.exe` in
order, stopping at the first error. The password goes into a temporary
`--defaults-extra-file` that is deleted afterwards, so it never appears on the
command line where other users could read it.

| Switch | Does |
|---|---|
| *(none)* | `01`–`05`. A working, empty system |
| `-WithDemoData` | also runs `06_demo_data.sql` — the mockup's 21 students |
| `-ClearData` | runs `07_clear_data.sql` only: empties the student records, keeps the accounts |
| `-Reset` | runs `99_reset.sql` first, dropping the schema and the app user |

`-ClearData` runs as root, so unlike running `07` by hand it does reset the
`AUTO_INCREMENT` counters too.

Check it worked:

```sql
SELECT * FROM clearance_db.vw_dashboard_counts WHERE is_current = 'Y';
-- with 06_demo_data.sql: 20 students, 12 cleared, 5 pending, 3 not cleared
-- without it:            no rows at all
```

No rows is the correct answer on a system with no students, not a fault. The
view is built from `clearances`, so a term nobody is enrolled in produces
nothing rather than a row of zeros — which is why the front-end reads the
`terms` table for its heading and does not depend on this view to know which
term it is in.

Twenty, not twenty-one, when the demo data is loaded: `Fabroa, John Canile
Antiquera (15-00140)` appears only in the mockup's activity log, never in its
grid, so he is seeded into the **previous** term. That keeps his log entry
honest without inflating the current term's count.

## Step 2 — build the front-end

```powershell
cd "access"
powershell -NoProfile -ExecutionPolicy Bypass -File ".\Build-AccessFrontend.ps1"
```

Access opens visibly while it works; that is deliberate, so you can see any
dialog it decides to show. The script:

1. reads the ODBC settings out of `basApp.txt`, so they are defined in exactly
   one place,
2. checks the 64-bit driver is registered and that `clearance_app` can actually
   read `vw_dashboard_counts` — a clear failure here beats a vague one from
   Access later,
3. creates `ClearanceSystem.accdb` (Access 2007 format),
4. imports `basApp.txt` and `basBuilder.txt` as modules,
5. runs `BuildAll` **inside Access**, which links the 16 tables, creates the
   10 pass-through queries, gives those tables their relationships — so
   *Database Tools > Relationships* (or *All Relationships* on that window's
   ribbon) draws the ERD instead of an empty grid — and builds 8 forms and
   2 reports,
6. exports `verify-certificate-15-00366.pdf` so you can check the certificate
   layout without opening Access.

Step 6 is skipped, and says so, when there are no students to certify. An empty
database is a supported state, and reporting it as a build warning only teaches
you to ignore the warnings that matter. Step 2 tells you which case you are in:
it prints the current term, and adds "no students yet, the records are cleared"
when that is what it found.

The script does not touch macro security. It checks `CurrentProject.IsTrusted`
as soon as the database exists and stops there if Access does not trust the
folder — `BuildAll` is VBA, and untrusted VBA does not run, so the alternative
is `Application.Run` failing later with a bare HRESULT that explains nothing.
If that check stops you, add the `access` folder under *File > Options > Trust
Center > Trust Center Settings > Trusted Locations* and re-run.

One more constraint shapes the VBA the script calls: **Access's
`Application.Run` will not accept arguments from PowerShell.** Passed plainly it
demands a `[ref]`; passed as `[ref]` — or through `Type.InvokeMember` — it raises
`DISP_E_TYPEMISMATCH`, because Access wants ByRef Variants and .NET hands it a
BSTR. So every function the script runs takes no arguments and reads what it
needs from a `Public Const` in `basApp.txt`. That is why the sample student is
`SAMPLE_STUDENT_NO` there and `fnExportSampleCertificate` is a wrapper around
`fnExportCertificate`, rather than the student number being typed in the
PowerShell as well.

## Where the front-end connects

These constants in `access\basApp.txt` are the whole connection — server, port,
database and account:

```vba
Public Const ODBC_DRIVER As String = "MySQL ODBC 26.7 Unicode Driver"
Public Const DB_SERVER   As String = "localhost"
Public Const DB_PORT     As String = "3306"
Public Const DB_NAME     As String = "clearance_db"
Public Const DB_USER     As String = "clearance_app"
Public Const DB_PASS     As String = "CHANGE_ME_LOCAL_PASS"
```

The build reads those and links all 16 tables **DSN-less**: the connect string
is written into each linked table, so no ODBC data source has to be created on
the machine at all. (The `clearance_dsn` in *Linking by hand* is only for the
manual route.) Two kinds of query sit on top of those links:

- **The pass-throughs** (`DashboardCounts`, `OfficeProgress`, `ClearanceSignoffs`,
  `CertificateData`, `ReminderNoticeData`, the combos) carry the same connect
  string and let MySQL run the SQL.
- **The two native queries** (`ClearanceGrid`, `ActivityLogs`) run in Access over
  the linked tables. They are the pages you type on, and that is why: a
  pass-through gives a form a read-only snapshot, and Access refuses every
  keystroke on one.

**To see the connection from inside Access:** *External Data > Linked Table
Manager* lists every linked table and its data source, or in the immediate
window:

```vb
?CurrentDb.TableDefs("students").Connect
-- ODBC;DRIVER={MySQL ODBC 26.7 Unicode Driver};SERVER=localhost;...
```

**To see it from MySQL's side**, with the app open and signed in — the app's
session is the one belonging to `clearance_app` and sitting in `clearance_db`:

```sql
SELECT ID, USER, DB, COMMAND, TIME FROM information_schema.PROCESSLIST;
-- 14 | clearance_app | clearance_db | Sleep | 2      <- the signed-in app
```

Change any of the four values and rebuild the front-end — editing `basApp.txt`
alone changes nothing, because the `.accdb` carries its own copy of the string
in every link.

## Logging in

The `.accdb` opens on `frmLogin`. Seeded accounts:

| Username | Password | Signs for | Can add students |
|---|---|---|---|
| `admin` | `admin123` | all offices (ADMIN) | yes |
| `dean` | `dean123` | Dean's Office | yes |
| `registrar` | `registrar123` | Registrar's Office | no |
| `cashier` | `cashier123` | Bursar's Office | no |
| `librarian` | `library123` | Library | no |
| `osa` | `osa123` | Office of Student Affairs | no |

Note `librarian` / `library123` — the odd one out.

Your login decides which office you are signing for. The mockup had a
sidebar dropdown that switched offices; that was scaffolding for a static
page. Here the office comes from `users.office_id`, and **Add Student**
is hidden unless your role has `can_manage_students = 'Y'`.

## What each screen does

| Form | Notes |
|---|---|
| `frmDashboard` | The landing page. The system's full name at 28pt — the largest type in the application, and the only place that writes the name out in full — then six stat tiles, then one card per office: its name and percentage, a 1600-twip photo frame, a two-line location, a four-line description, a two-line tally and a progress bar, with a coloured status band across the top. Four log entries at the foot. Read from `vw_dashboard_counts`, `vw_office_progress` and `vw_activity_logs` for the current term. Unbound throughout: every value is written into a label by `basApp.DashFill` |
| `frmClearance` | The grid, filtered server-side to your office and the current term. Search box filters on student number or name. The row you click is tinted green: `ClearanceGrid` carries an `is_selected` column (`IIf(cd.signoff_id = <the picked id>, 'Y', 'N')`), and every cell's format condition reads it. `basApp.fnClearancePickRow` rebuilds the statement with the clicked row's id and re-reads the grid — see the note below on why the marker is a column and not a control |
| `frmStudentCard` | Every student in the current term on one page, once each: student number, name, course, how many offices have signed (`n of 5`), their overall status as a coloured badge, the deadline and whether they may graduate. A pass-through over `vw_graduation_status`, so it fills itself — and filtered to the current term, because that view is one row per student per term |
| `frmStudent` | Add or edit a student. Saving is all it has to do — see below |
| `frmMarkClearance` | The Confirm panel the four status buttons open: the student restated, the remarks box pre-loaded from what is stored, Cancel and Confirm. Modal (opened with `acDialog`), and Enter confirms / Esc cancels |
| `frmLogs` | `vw_activity_logs`, newest first, with the action filter from the mockup. Its last column is headed REMARKS, not DESCRIPTION: the stored text repeats the office, the status word and the student's name that the four narrower columns already show, so the grid displays only the part that is new — the reason an office withheld its signature — and leaves the cell empty when there was none |
| `rptClearanceCertificate` | The printable certificate, one page per student |
| `rptReminderNotice` | The printable reminder |

**Why clicking a row used to flash `#Name?`.** Rebuilding the grid's statement is
not enough on its own — a form that is already bound goes on serving the statement
it was bound to — so `ResetGridSql` rebinds it. That rebind used to be to `""`,
and with no record source every bound control on the form genuinely has no field
to read, so Access painted the whole grid as `#Name?` for the moment it took. It
now rebinds to **the same statement with no rows** (`SELECT * FROM ClearanceGrid
WHERE 1 = 0`): every column still resolves, so there is nothing to paint as an
error, and the swap then lands on the rebuilt grid as before.

Two things that look like fixes here and are not. `Application.Echo False` across
the unbind, and an `f.Repaint` after it, both work from a click — but this code is
also reached from the search box's **timer**, and neither is safe from that path.
A failure there cannot be caught by anything: there is no caller to trap it, and
it reaches COM as a bare `0x800A9C68`. Neither call is in the rebind path now.

**Type scale.** Four sizes, and what they are for:

| Size | Used for |
|---|---|
| 28pt | the system's name on the dashboard, and nothing else |
| 18pt | every page title (`PageTitle`), so the working screens all sit one rank below the dashboard |
| 10–16pt | card and section headings, KPI numbers, field labels, the office percentage |
| 8–9pt | body text: cell contents, card details and tallies, activity rows, column captions |

An Access label neither shrinks nor wraps to fit a box it has outgrown — it
truncates — so every box in `basBuilder` is sized for the longest value the
database actually holds rather than for the label in a screenshot. The office
cards are the worked example: their location is two lines because
"Administration Building, Ground Floor, Window 3" is 45 characters and the
column holds about 32, and their description is four lines because OSA's is 101
characters. When you add an office, or type a longer `location` or `details`
into one, check the card still reads to the end of the sentence.

The same rule applies downwards, and it is easier to get wrong: **a label needs
more height than its font size suggests.** Access lays a line out low in its
box, and an 11pt line runs to about 320 twips — so a section heading's label is
340 tall with its rule 420 below the top, not the 300 and 320 that look right on
paper. At 300/320 the rule was drawn two twips under where the glyphs actually
ended, and the green line ran through the descenders of "Progress by office".
`fnVerifyStudentLogin` measures that gap and fails below 60 twips.

**The four status buttons** — Cleared / In progress / Pending / Not cleared —
each open the **Confirm panel** (`frmMarkClearance`): the student restated, a
Remarks box
pre-loaded with whatever is already stored, and Cancel / Confirm. Confirm calls
one stored procedure, `sp_set_office_clearance`, carrying that remark as
your office's row — not the student's own remarks. **Pending and Not cleared**
will not go
through with the box empty: a student given no reason on file cannot
act on it, and that remark is exactly what the printed notice, the student's own
page and the
certificate show. The panel is opened modally, so nothing behind it can be
clicked while it is up, and Cancel writes nothing at all. The procedure upserts
your office's row, recomputes the student's overall status and writes the
activity-log entry in one call, so those three can never drift out of step. The
grid itself is read-only for exactly that reason: there is no way to set a
status without the audit row being written.

The overall status follows one rule, implemented once in
`sp_recompute_overall`: any office Not Cleared → **Not Cleared**; otherwise,
all five cleared → **Cleared**; otherwise any office Pending → **Pending**;
otherwise **In progress**.

A refusal outranks a hold, and a hold outranks silence. An office that put a
reason on file has answered the student, and the answer is not "nothing has
happened yet" — which is why PENDING is reported rather than folded into
IN_PROGRESS. Because that answer is stored on `clearances` rather than derived,
`03_routines.sql` ends by re-applying the rule to every clearance it finds: it
runs the same procedure the buttons call, so a change to the rule lands on the
rows that already exist instead of only on the next edit.

**Adding a student** needs no code in the front-end. `trg_students_after_insert`
fires on the server, enrols the new student into the current term, creates the
five In progress office rows, starts the three-week deadline, writes the ADDED
log entry, and creates the student's own sign-in — the student number is the
username and the last name is the password, lower-cased so it does not matter
how they type it. `trg_students_after_update` follows a corrected student
number or last name into that account.

## Sending SMS through the phone gateway

**Log SMS** really sends. There is no internet gateway and no per-message fee:
the text goes out through an Android phone with a SIM that sits on the same
network as this PC — the same WiFi, or the PC joined to the phone's own
hotspot. The phone needs carrier signal exactly as it would to send a text by
hand; the PC only needs to reach the phone.

**Step 1 — put a gateway app on the phone.** Any free app that answers a plain
HTTP call works: search the Play Store for an "SMS gateway" app and pick one
whose description states its HTTP API (most listen on a port in the 8080-8090
range, often with a username and password you set in the app). Install it, give
it SMS permission, and start it.

**Step 2 — find the phone's address.** The app usually displays it as
`http://<ip>:<port>`; the phone's WiFi settings show the same address. On the
PC joined to the phone's hotspot the phone is typically `192.168.42.129`.

**Step 3 — test it from a browser before touching anything else.** Put the
phone's URL in the PC's browser, with a real number and a short message, in the
shape the app documents — usually:

```
http://192.168.42.129:8080/send?phone=09171234567&message=test
```

The phone should send the text. If the browser cannot reach it, stop here: the
front-end will not either. A phone in airplane mode, or with a data-only SIM,
will not send — this uses the SIM, not the internet.

**Step 4 — paste the template into the front-end.** Open `access\basApp.txt`
and fill in `SMS_GATEWAY_URL` with the same URL, the number replaced by `{to}`
and the message by `{msg}`:

```vba
Public Const SMS_GATEWAY_URL As String = _
    "http://192.168.42.129:8080/send?phone={to}&message={msg}"
```

`{to}` is passed digits-only (`0917-555-0101` becomes `09175550101`) and `{msg}`
is percent-encoded, so an ampersand or a peso sign in a remark survives the
trip. If the app wants a username and password, they go in this same line.

**Step 5 — rebuild and try it.** Run `Build-AccessFrontend.ps1 -Force`, sign
in, select a student, press **Log SMS**. The message box says what happened,
and `reminders.notes` records the same thing: `Sent via the phone
gateway.`, `Gateway failed: …`, or `Recorded only - no SMS gateway is
configured.` The printable notice opens either way.

**When the phone is off or nothing is configured**, nothing breaks: the
reminder is still logged, the note says exactly why it did not go out, and the
notice is still printable. **E-mail is a different story** — there is no SMTP
account in this build, so **Log e-mail** records the intent and nothing more.

**SMS is sent; e-mail is not.** **Log SMS** writes the row to `reminders` and
then really sends the text through the phone gateway described above — that is
the one channel that transmits. **Log e-mail** writes the same row and stops
there: there is no SMTP account in this build, so it records the intent and
nothing more. **Print notice** opens the printable notice with the template's
`{{placeholders}}` filled in by MySQL.

Every path records what actually happened, so `reminders.notes` never claims a
message went out that did not: `Sent via the phone gateway.`,
`Gateway failed: …`, or `Recorded only - no SMS gateway is configured.`

## The window it opens in

The build sets the startup properties, so the `.accdb` opens as an application
rather than as a database file: `frmLogin` on launch, the title bar reading
Student Clearance System, and the navigation pane, the document tabs and the
status bar all off. The ribbon goes too — through `DoCmd.ShowToolbar` rather than
a minimal custom ribbon, because a custom ribbon still leaves the tab strip and
its ~150px of height behind, and the forms are laid out for a 1440×829 client
area. Nothing about that is stored: `fnBoot` hides the ribbon once per Access
session, so closing Access brings it back. Signing out does not — it reopens
`frmLogin` in the same session, where the ribbon is already gone.

`AllowSpecialKeys` is left **on** deliberately, which gives you two ways back to
the ordinary Access shell:

- **Hold Shift while opening the file.** Startup is skipped entirely — navigation
  pane, ribbon, document tabs, no `frmLogin`. This is how you inspect the linked
  tables or run the checks below, and it is the way back in if a form is ever
  broken enough to stop the app booting.
- **Press F11 in a running session** to bring the navigation pane back on its
  own. The ribbon does not come back with it: it was removed with `ShowToolbar`,
  not collapsed, so Ctrl+F1 has nothing to expand. Type
  `DoCmd.ShowToolbar "Ribbon", acToolbarYes` in the immediate window (Alt+F11,
  Ctrl+G) if you want it back without restarting.

To keep them permanently, change `SetStartup` in `basBuilder.txt`
(`StartUpShowDBWindow`, `ShowDocumentTabs`, `StartUpShowStatusBar`) and drop the
`ShowToolbar` call from `fnBoot` in `basApp.txt`, then rebuild. Ticking the boxes
under *File > Options > Current Database* works too but is undone by the next
build. Be aware of what the ribbon costs: the forms are laid out for a 1440×829
client area, and putting ~150px of ribbon back clips the bottom of `frmMain` on a
1440×900 screen.

## What an empty database looks like

Worth knowing, because it is the state a fresh install and `07_clear_data.sql`
both leave you in, and none of it is an error:

- **Dashboard** — six tiles reading 0, and all five office cards still present,
  each "0 of 0 cleared". The cards come from a LEFT JOIN out of `offices`, so
  an office with no work to do is listed rather than missing.
- **Clearance Processing** — the grid shows its headers and, under them, "No
  students are enrolled in *term* yet." A search that matches nothing says so
  differently: "Nothing matches *what you typed* in *your office*." The panel
  below reads "No student selected" and "Select a student above."
- **Certificate** and **Save as PDF** refuse with "Click a student in the list
  first." rather than opening. A certificate with no student on it still renders
  a signature line, and a blank document that looks signed must not be printable.
- **Activity Logs** — one row per sign-in, and nothing else. Signing in is
  itself a logged action, so the log is never truly empty once anyone has used
  the system.

The one thing that *is* worth acting on: if the build script warns "No term is
flagged current", `04_seed_data.sql` has not run. Without a current term nothing
can be enrolled, and Add Student will fail rather than being unavailable.

## Checking it actually works

Eight checks ship inside the `.accdb`, in `basBuilder`. All take no arguments, so
you can run them from the VBA immediate window (Alt+F11, then Ctrl+G):

```vb
?fnVerifyLinks()
?fnVerifyLogin()
?fnVerifyStudent()
?fnVerifyStudentLogin()
?fnVerifyCard()
?fnVerifyReports()
?fnVerifyMarkPanel()
?fnVerifySearch()
?fnVerifySms()
?fnVerifyErd()
```

`fnVerifyCard` covers the Student card page, which is the one page that fills
itself and so has no loader in `basApp` to look at. It checks the rail offers
the page and does not bury it under Activity Logs, that a row is a row rather
than a screenful (the Detail section of a continuous form is one row, and it
was set to the height of the whole page), that the list can be scrolled, that
the header section and its column captions exist, that the page draws no record
selector or navigation strip of its own, that there is exactly one row per
student enrolled this term, and that the three columns that were showing the
wrong thing now read `5 of 5`, `Yes` and a coloured status badge.

`fnVerifyStudent` covers the Student page's promises: a student saved there gets
Fourth Year without being asked, **Filipino** on the nationality box without
anyone typing it, five offices at **In progress**, and a deadline 21 days out;
opening that student again and editing the personal details round-trips through
MySQL; and the page belongs to the administrator — the Dean's button is gone.
It deletes its own `TEST-900` student when it finishes, along with the account
the trigger made for them.

`fnVerifyStudentLogin` follows one student the whole way through the student
half of the system, and it is the check to run after touching any of it. It
adds its own student, so the trigger that creates the sign-in is exercised the
way the Add Student form exercises it, then signs in as that student with the
last name in the **wrong case and with stray spaces** — which is how a student
types their own name, and the reason the hash is lower-cased. It then checks
the rail (My clearance as the only item — a student has no Dashboard, no
Clearance Processing and no Students page), the page (their name,
their five offices at In progress, an office's picture and location), signs in
as the Library and confirms that **Pending with no reason is refused and
writes nothing**, confirms one *with* a reason, checks the Dashboard's Pending
tile counts them, and finally signs back in as the student to see that the
reason and the PENDING status reached their own page. It removes its student
and their account at the end, so it is safe to run against a database with
real records in it.

`fnVerifyErd` is the shortest of them and worth running after any schema
change: it reports how many of the 22 foreign keys have a relationship in the
`.accdb`. The relationships are unenforced on purpose — MySQL enforces the
real constraints, and an unenforced relation is what Access will accept between
linked tables; they exist so the Relationships window can draw the ERD.

`fnVerifySearch` drives the Clearance page **the way the window actually uses
it** — sign in, `fnNav`, then the form comes off `frmMain!subBody` — because
every other check on that page opens `frmClearance` as a page of its own, and a
search wrinkle that only shows up inside the shell would slip past them. It
puts text in the search box with no button pressed and waits for the page's
own timer, checks a miss and the way back, and covers the two id displays
(the keys under the selected student, and the id Add Student shows once MySQL
has assigned it). It also covers the two things that used to fail **silently**
on this page: the deadline on the selected-student line, and the green tint on
the row you click. Neither reported anything — the line simply came out short
and no row was ever tinted. It leaves a `TEST-002` student behind only if it fails
between saving and cleaning up; `07_clear_data.sql` removes it either way.

**Why the row highlight is a query column.** Both of those failures had the
same cause: they read hidden controls created into the repeating detail row, and
Access dropped those controls out of the saved form. The reference then resolved
against nothing, so the format condition was stored with an empty expression —
no error, no clue, no highlight.

The deadline was easy: it reads `due_at` off the grid's own row through `Sel()`,
which needs no control at all. The highlight needed a value the whole form could
compare against, and a continuous form has no per-row handles. Two repairs that
keep a control — creating it in the form header, and replacing it with a
`TempVar` — both abort the build with a design-time error that no `On Error`
catches, so both are documented in `basBuilder.RowTint` as tried and rejected.

What works is to stop using a control: the marker is a **column of the grid's
statement**, which the form cannot drop. The cost is one re-read of the grid per
click, which on a class-sized list is nothing. Note that changing the QueryDef's
SQL and calling `Requery` is *not* enough while the form is bound to it — Access
accepts the new statement and keeps serving the old one. `basApp.ResetGridSql`
unbinds the form for the length of the swap, and puts the search filter back
afterwards.

`fnVerifyLinks` is the ODBC write test, and it is the one worth re-running after
any schema change. It edits a student's remarks through a dynaset on the
**linked table** — the same path `frmStudent` uses, not a pass-through query —
reads the row back, then inserts a throwaway student and counts the office rows
the server-side trigger created. Three failures it is designed to catch:

- a save refused with *"the record has been changed by another user"* — the
  `OPTION=3` / FLAG_FOUND_ROWS problem,
- error 3167 on reading the row back, which is what `#Deleted` cells look like
  from code,
- a missing or silent trigger, which shows up as `details=0`.

A pass looks like this:

```
ok|marker=ODBC write test 2026-09-02 05:19:17|readback=match|newno=ZZ-051917
  |student_id=22|clearance_id=33|details=5|pending=5
```

On a database with no demo data the edit half has no row to edit, and reports
`marker=(no demo data to edit)|readback=skipped`. The rest still runs, and the
rest is the part that matters after a schema change: the insert goes through the
linked table and `details=5|pending=5` is the server-side trigger doing its job.

It deliberately leaves the marker remark and the test student behind, so you can
confirm them in MySQL on a connection Access never touched — a function that
tidied up after itself would only prove that Access believed its own write.
Clean up with:

```sql
DELETE FROM activity_logs WHERE student_id = (SELECT student_id FROM students WHERE student_no = 'ZZ-051917');
DELETE FROM students WHERE student_no = 'ZZ-051917';   -- cascades to clearances and details
UPDATE students SET remarks = NULL WHERE student_no = '15-00366';   -- only if the demo data is loaded
```

`fnVerifyLogin` types into `txtUsername` / `txtPassword` and calls the real
`fnLogin`, so it tests the form and its pass-through `SHA2()` check rather than a
re-implementation. It confirms a wrong password is refused with the session left
empty, a right one opens `frmMain`, and **Add Student** is hidden for
`registrar` (SIGNATORY, `can_manage_students = 'N'`) and visible for `admin`.
It also checks the two focus rules that keep the themed **Sign in** button from
painting itself light blue with a washed-out caption: the caret is in the
username box when the window opens, and back there after an empty form is
submitted.
It leaves three LOGIN rows in `activity_logs` — the refused attempt writes
none — so `DELETE FROM activity_logs WHERE action_id = (SELECT action_id FROM log_actions WHERE code = 'LOGIN');` afterwards if you want
the log to match the seed. All four checks run unattended, which is why the sign-out
they use between accounts is `SignOut` rather than the `fnLogout` behind the
button: the button asks Yes/No first, and driven over COM nobody can answer it.

`fnVerifyMarkPanel` drives the Confirm panel behind **Cleared / Pending / Not
cleared** through three paths and reads MySQL after each: Confirm a Cleared
(remark saved, overall recomputed, audit row carries the remark); Confirm a Not
cleared with an *empty* remark (refused, panel stays open, nothing written,
then accepted once the reason is typed); and Cancel, which must leave the row
untouched. (`fnVerifyStudentLogin` is what covers Pending's own rule.) It needs
one student on file — it uses `TEST-001` — and the panel is
opened without `acDialog`, because a modal dialog over COM waits forever for a
click that cannot come. `access\verify-markdialog.ps1` wraps the whole thing:
it seeds the student, calls the check, prints the report, and clears the
records again:

```powershell
cd "..\access"; powershell -NoProfile -ExecutionPolicy Bypass -File ".\verify-markdialog.ps1"
```

`fnVerifyReports` reads the three printable documents **as words**, which is the
only way the bug it exists for could ever have been caught. `BuildSlip` turns the
certificate's labels into the slip's by swapping the word `CERTIFICATE`, and the
certificate's own title is `CERTIFICATE OF CLEARANCE` — so the slip was going out
titled **`CLEARANCE SLIP OF CLEARANCE`**. It printed, it exported, it opened
without a single error; only reading it showed it. The same read of the notice
found a remark that already ended in a full stop becoming two, because the
template puts one after `{{amount}}` and the remark had one of its own.

So the check reads the slip's labels and asserts the title is exactly
`CLEARANCE SLIP`, that nothing on it still says "certificate", and that the
certificate has not become a slip; then it builds a real notice for a remark
ending in a stop and asserts the rendered body has no `..` and carries the
remark. It writes that remark into `TEST-001`'s office row and puts it back. It
signs out before reading the reports, because opening a report in design view
while a bound form is open is what threw a bare error `0` when it ran the other
way round.

Two lessons from writing it, both about reading a saved query from VBA:

* `PTOpen` wraps whatever you hand it in a **pass-through** query, and a
  pass-through is sent to MySQL verbatim. `... FROM ReminderNoticeData` therefore
  asks the *server* for a table of that name, which does not exist there. A saved
  Access query has to be opened so Access resolves it:
  `CurrentDb.OpenRecordset("ReminderNoticeData", dbOpenSnapshot)`.
* A failure from a pass-through arrives as a bare **error 0 with no
  description**. When a harness prints `HARNESS ERROR: [0]` and nothing else,
  suspect the statement, not the code around it — the field names and syntax of
  what you sent are the first thing to check.

Two more things about this module, both learned by breaking it:

* **A procedure may not sit between two module-level declarations.** In VBA the
  declarations have to come first; put a `Sub` or `Function` in the middle of
  them and every declaration below it becomes a compile error. It does not
  report as one. Access stops in the VBA editor in **break mode** on some
  unrelated line that happens to *use* one of those variables — for a while this
  was `mRibbonOff` inside `fnBoot` — and over automation the same failure arrives
  as a bare `0x800A9C68`. `basApp` says so in a comment above `mRibbonOff`, and
  `fnGetTrace`/`VTrace` were both briefly added and removed at the *end* of the
  module for exactly this reason.
* **VBA compiles lazily, per procedure.** One procedure with a syntax error does
  not stop its neighbours in the same module running. That is why a single
  harness can throw `0x800A9C68` while the eight beside it pass, and why the
  fault looks like it is everywhere at once when it is one line.
  `access\probe-compile.ps1` is the way to find it: it loads one module into the
  database and calls a named procedure, in seconds instead of a full rebuild.
  `-Probe fnVerifySearch` answering *"cannot find the procedure"* means the
  module is fine and that procedure was removed — a **different** answer from
  `0x800A9C68`, and the distinction is the whole diagnosis.

`fnVerifySearch` is therefore written with **no line continuations at all**. It
lost an afternoon to one continuation mistyped as `&`, which no amount of
reading found. Long lines are the price.

`fnVerifySms` exercises the phone-gateway sender without a phone:
`access\verify-sms.ps1` starts a stub HTTP endpoint on this PC, aims the sender
at it through `gSmsUrlTest` (a harness-only variable — the real address lives in
`SMS_GATEWAY_URL`), and then checks both ends of the wire — what the stub
received (digits-only number, percent-encoded message) and what MySQL recorded
(`reminders.notes` says `Sent via the phone gateway.`). It also proves the
refusals: no gateway configured, a URL template missing `{to}`/`{msg}`, and an
unreachable port are all reported rather than raised:

```powershell
cd "..\access"; powershell -NoProfile -ExecutionPolicy Bypass -File ".\verify-sms.ps1" -KeepStudent
```

**Both `verify-sms.ps1` and `verify-markdialog.ps1` end by running
`07_clear_data.sql`**, so both now **refuse to start** if `clearance_db` holds
any student that is not a `TEST-`/`ZZ-` row — they print what they would have
deleted and stop. `-KeepStudent` skips the clearing step and is allowed through,
which is the way to exercise either of them against a database with real records
in it.

That guard is not decoration. `verify-sms.ps1` was once run against the school's
own data and emptied it — 10 students, 10 clearances, 50 sign-off rows and the
audit log — because a note in another harness script claimed this pair did not
clear. They do. Nothing was lost only because a full `mysqldump` from earlier
the same day existed, which is the other lesson: **take a dump before running
anything that writes.**

The other two checks are SQL, not Access:

These two need the demo data — they name one of its students:

```sql
-- the overall-status rule, flipped and flipped back
CALL sp_set_office_clearance('13-00333', 2, 4, 'NOT_CLEARED', 'test', 5);
SELECT code FROM clearance_statuses s JOIN clearances c ON c.overall_status_id = s.status_id
 WHERE c.clearance_id = 1;                                  -- NOT_CLEARED
CALL sp_set_office_clearance('13-00333', 2, 4, 'CLEARED', NULL, 5);
SELECT code FROM clearance_statuses s JOIN clearances c ON c.overall_status_id = s.status_id
 WHERE c.clearance_id = 1;                                  -- CLEARED again
SELECT * FROM vw_dashboard_counts WHERE is_current = 'Y';   -- 20 / 12 / 5 / 3
```

Each call also writes its own `activity_logs` row, which is the point: there is
no way to set a status without the audit entry, because both happen inside the
one procedure. `signed_at` moves to today when you do this, so put it back if
you care about the seeded date.

## Upgrading a database that already holds data

Two kinds of upgrade, and the second one applies to almost everybody.

**A database installed before the student detail fields, the deadline columns
and the office locations existed** needs `09_upgrade.sql` — it adds those, and
the **In progress** status. **Any database holding students that predates the
student accounts** needs `10_student_accounts.sql` on top: it adds the STUDENT
role, lets a user exist with no office, and gives every student already on file
a sign-in. It also fills in the nationality of any student whose row is blank —
the Student form's default was written in a way Access could not evaluate, so
on an older database it never applied to anyone. Delete that one UPDATE from the
file before running it if the students on file are not Philippine nationals.

Both are safe to run twice — every step is guarded. Run as root:

```powershell
cd "database"
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db -e "SOURCE C:/<path>/database/09_upgrade.sql"
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db -e "SOURCE C:/<path>/database/10_student_accounts.sql"
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db -e "SOURCE C:/<path>/database/02_views.sql"
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db -e "SOURCE C:/<path>/database/03_routines.sql"
```

`02` and `03` come **after** both, on purpose: the new office columns are read
by `vw_office_signoffs`, and the student-account trigger, the PENDING-aware
recompute rule and the re-apply-everything step all live in `03`. Until `03`
has run, a student added through Access gets no sign-in. Then rebuild the
front-end, because the student's own page is a new form:

```powershell
cd "..\access"; powershell -NoProfile -ExecutionPolicy Bypass -File ".\Build-AccessFrontend.ps1" -Force
```

`09_upgrade.sql` backfills every clearance's `started_at`/`due_at` (21 days from
the day it was created) and puts the status sort orders right. It used to turn
existing `PENDING` rows into `IN_PROGRESS`; it no longer does, because PENDING
is a hold with a reason on file and rewriting those rows would erase every hold
in the database. A row that has never been touched — no signatory, no remark —
is the only one that still means "nothing has happened", and the statement that
moves those is in the file, commented out.

## Moving the whole system to another PC

Two things travel: **the data** (a dump of the MySQL database) and **the project
folder**. The `.accdb` does not need to — it holds no rows, and the build on the
new PC makes a fresh one and links it to that machine's MySQL. Moving a copy of
it would only carry the old machine's ODBC password with it.

**On the old PC** — a read-only copy, nothing is changed:

```powershell
cd "Student Clearance Management System"
& "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysqldump.exe" -u root -p `
    --routines --triggers --single-transaction `
    --result-file="clearance_db-backup.sql" clearance_db
```

Copy that file and the whole project folder across. The dump carries the tables,
every row, the 7 views, the 5 procedures and the trigger. It does **not** carry
the `clearance_app` account — a MySQL user is not part of a schema — which is
what step 3 below is for. Keep the dump: it is also the backup.

**On the new PC:**

1. **Install MySQL Server 8.0** (note the root password) and confirm the
   service is up: `Get-Service MySQL*` should say `Running`.
2. **Install the MySQL Connector/ODBC — 64-bit — and Microsoft Access 64-bit.**
   The two must match: a 64-bit Access cannot see a 32-bit driver, and the error
   it gives never mentions bitness.
3. **Create the schema and the app account**, then load the data. From the
   project folder:
   ```powershell
   cd "database"
   powershell -NoProfile -ExecutionPolicy Bypass -File ".\install.ps1"          # 01-05: empty schema + clearance_app
   & "C:\Program Files\MySQL\MySQL Server 8.0\bin\mysql.exe" -u root -p -D clearance_db -e "SOURCE C:/path/to/clearance_db-backup.sql"
   ```
   The dump drops and recreates each table, so loading it over the fresh schema
   is safe and it keeps the account step 3 just made. Skip the second command if
   the new PC should start empty instead.
4. **Trust the folder.** Access > *File > Options > Trust Center > Trust Center
   Settings > Trusted Locations* → add the `access` folder. Without this the VBA
   that builds the forms is not allowed to run, and the build stops with a plain
   "Access does not trust" message.
5. **Build the front-end.** From the project folder:
   ```powershell
   cd "access"
   powershell -NoProfile -ExecutionPolicy Bypass -File ".\Build-AccessFrontend.ps1"
   ```
   That creates `ClearanceSystem.accdb`, links the 16 tables over ODBC, gives
   them their relationships, and builds the 8 forms and 2 reports.
6. **Sign in** as `admin` / `admin123`, then run `?fnVerifyLinks()` and
   `?fnVerifyLogin()` from the immediate window (Alt+F11, Ctrl+G) to confirm the
   new machine can read and write. `?fnVerifySearch()` and `?fnVerifyErd()` are
   worth a look too.

Two per-machine settings live in `access\basApp.txt` and are worth checking on
the new PC:

| Setting | When to change it |
|---|---|
| `DB_SERVER` | Only if MySQL runs on a *different* machine than Access; it is `localhost` otherwise |
| `SMS_GATEWAY_URL` | The Android phone's address (Part 7a) — it is per-network, so it changes with the PC |

Before anyone else uses it, change the six demo passwords — the SQL is in
*Reset a password* in [ADMIN_GUIDE.md](ADMIN_GUIDE.md).

## Regenerating after a schema change

```powershell
# database changes
cd "database"; powershell -NoProfile -ExecutionPolicy Bypass -File ".\install.ps1" -Reset

# then rebuild the front-end
cd "..\access"; powershell -NoProfile -ExecutionPolicy Bypass -File ".\Build-AccessFrontend.ps1" -Force
```

`-Reset` runs `99_reset.sql` first, which **drops `clearance_db` and the
`clearance_app` user**. Everything entered through Access goes with it. The
script makes you type `DROP` to confirm.

If you only added or renamed a column, you don't need the reset — re-run the
one changed `.sql` file, then rebuild the front-end so the linked tables pick
up the new shape. Access caches column lists per linked table; editing the
database alone does not update the `.accdb`.

## Linking by hand, if the script can't run

The build script links tables with a DSN-less connect string. Access's own UI
won't accept one — it insists on a named data source — so doing it by hand takes
one extra step.

1. Run the **64-bit** ODBC administrator: `C:\Windows\System32\odbcad32.exe`
   (the 32-bit one lives in `SysWOW64`; the wrong one will not show the driver).
2. *System DSN > Add > MySQL ODBC 26.7 Unicode Driver*, then fill in:
   name `clearance_db`, server `localhost`, port `3306`,
   user `clearance_app`, password `CHANGE_ME_LOCAL_PASS`, database `clearance_db`.
3. *Details > Connection* → set **Flags 1: FLAG_FIELD_LENGTH** and
   **FLAG_FOUND_ROWS**. FOUND_ROWS is not optional. Without it Access asks MySQL
   how many rows an UPDATE *changed* rather than *matched*, decides the row
   vanished underneath it, and refuses the save with "the record has been changed
   by another user".
4. In Access: *External Data > New Data Source > From Other Sources > ODBC
   Database > **Link** to the data source*, pick the DSN, and select the 16
   tables — `colleges`, `courses`, `offices`, `roles`, `semesters`,
   `clearance_statuses`, `log_actions`, `reminder_channels`, `reminder_templates`,
   `terms`, `users`, `students`, `clearances`, `clearance_signoffs`,
   `activity_logs`, `reminders`. Tick *Save password*.
5. Do **not** link the `vw_*` views. A view has no primary key, so Access opens
   the "Select Unique Record Identifier" dialog and, whatever you pick, the
   result is read-only anyway. The views are reached through pass-through
   queries instead — that is what every `qpt*` query in the database is.

## When something breaks

| Symptom | Cause |
|---|---|
| "Data source name not found and no default driver specified" | Driver name or bitness. Compare `ODBC_DRIVER` in `basApp.txt` with `Get-OdbcDriver -Platform '64-bit'` |
| "Authentication plugin 'caching_sha2_password' cannot be loaded" | Old connector. Uncomment the `mysql_native_password` block at the end of `05_app_user.sql` and re-run it |
| `BuildAll` returns `FAILED at LinkTables` | The schema, the seed or the `clearance_app` account isn't there yet. Run `01`–`05` first |
| `BuildAll` throws a bare HRESULT and Access opens the VBA editor in `[break]` mode | The VBA does not compile, so nothing ran. Every module-level declaration has to sit above the first procedure — a `Public` variable left below an `End Function` in `basApp.txt` stops the whole project |
| `Run-time error '3001': Invalid argument` from a pass-through helper | `dbSQLPassThrough` was passed to `QueryDef.OpenRecordset`. That option belongs to `Database.OpenRecordset` when you hand it raw SQL; a `QueryDef` that already has a `Connect` string rejects it outright |
| Access puts up a modal *Microsoft Visual Basic* error box and the build script never returns | An unhandled VBA error under `Application.Run` blocks the COM caller until somebody clicks that dialog, which is no use unattended. Every function the script calls returns its error as text instead. If it still happens, read the message off the dialog, then `taskkill /F /IM MSACCESS.EXE` |
| `#Deleted` in every cell of a linked table | A `BIGINT` or `BIT`/`TINYINT(1)` column crept into the schema, or the table has no unique index |
| "The record has been changed by another user" when saving | `OPTION=3` missing from the connect string, or a column was given `ON UPDATE CURRENT_TIMESTAMP` |
| A linked table opens read-only | No primary key on the MySQL table |
| "Select Unique Record Identifier" appears | You are linking a view. Cancel — use the pass-through query |
| Login says "Cannot reach MySQL" | The MySQL service is stopped (`Get-Service MySQL*`), or `DB_PASS` in `basApp.txt` no longer matches `05_app_user.sql` |
| Access prompts for a password at run time | The stored login didn't take. Re-run the build script |
| `₱` prints as `?` | The column or connection isn't utf8mb4. The schema is; check the DSN's character set if you built one by hand |
| PowerShell refuses to run the script | Call it as `powershell -NoProfile -ExecutionPolicy Bypass -File ".\script.ps1"`, as in the commands above. That runs the one file without weakening the machine's execution policy for everything else running at the same time |
| `Compile error: Sub or Function not defined` from one of the `fnVerify*` checks | You edited `basApp.txt` and did not rebuild. The `.accdb` carries a *copy* of the module; editing the text file changes nothing until `Build-AccessFrontend.ps1 -Force` re-imports it |
| `Failed to open required defaults file: C:\Users\First` — the path cut short at a space, then `Fatal error in defaults handling` | The Windows user name or temp path contains a space (`C:\Users\RHED OMNES\...`) and the installer passed the option file to `mysql.exe` unquoted. Fixed in `install.ps1`; a project copied before that fix still shows it. Two ways out: re-copy `database\install.ps1`, or skip the temporary file altogether — store the password once with `mysql_config_editor set --login-path=root --host=localhost --port=3306 --user=root --password` and run the installer as `install.ps1 -LoginPath root` |
| `Found option without preceding group in config file ... at line 1` | Same file, different cause: it was written with a UTF-8 byte-order mark, which MySQL will not accept at the head of an option file. Also fixed in `install.ps1` — re-copy it |

## Security, plainly

This is a local, single-PC, offline build, and it is written that way:

- **`clearance_app`'s password is plaintext in two places** — in
  `05_app_user.sql` and in the connect string Access stores against every linked
  table. Anyone with the `.accdb` has the database password. To change it: edit
  `05_app_user.sql`, re-run it as root, then re-run
  `Build-AccessFrontend.ps1 -Force` so the links pick the new one up. Editing
  the SQL alone changes nothing in the `.accdb`.
- **`clearance_app` gets DML plus EXECUTE and nothing else** — no CREATE, DROP,
  ALTER or GRANT, and no access to any other schema on the server. A compromised
  front-end can corrupt clearance data, which is bad, but it cannot restructure
  or drop anything, and it is not `root`.
- **User passwords are unsalted SHA-256** (`users.password_hash`), because a
  pass-through `SHA2(?, 256)` comparison is what Access can do without a
  cryptography library. Fine for a school project; do not carry the pattern into
  anything real. A real system salts per user and uses bcrypt/argon2, which means
  the login has to move server-side.
- Put this on a shared machine or a network and all three of those become real
  problems, in that order.



