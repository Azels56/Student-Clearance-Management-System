-- =====================================================================
-- 04_seed_data.sql  --  reference data and sign-in accounts
-- Run after 03_routines.sql.
--
-- This file sets up an EMPTY, WORKING system: the eight lookup tables,
-- the two terms, and the six sign-in accounts. No students, no
-- clearances, no activity log. That is the state you want on a machine
-- that is about to have real records typed into it.
--
-- The twenty demo students from clearance_system_mockup.html used to
-- live here. They are now in 06_demo_data.sql, which is optional and
-- which install.ps1 only runs when you pass -WithDemoData.
--
-- Re-runnable, and destructive by design: it clears every table,
-- including students and clearances, before reinserting the reference
-- rows. To empty the records but KEEP the accounts, use
-- 07_clear_data.sql instead.
--
-- The file is UTF-8. Workbench reads UTF-8 by default; from the CLI pass
-- --default-character-set=utf8mb4.
-- =====================================================================

USE clearance_db;
SET NAMES utf8mb4;

DELETE FROM reminders;
DELETE FROM activity_logs;
DELETE FROM clearance_signoffs;
DELETE FROM clearances;
DELETE FROM students;
DELETE FROM users;
DELETE FROM terms;
DELETE FROM reminder_templates;
DELETE FROM reminder_channels;
DELETE FROM log_actions;
DELETE FROM clearance_statuses;
DELETE FROM semesters;
DELETE FROM roles;
DELETE FROM offices;
DELETE FROM courses;
DELETE FROM colleges;


-- ---------------------------------------------------------------------
-- Lookups
-- ---------------------------------------------------------------------
INSERT INTO colleges (code, name) VALUES
  ('SCS', 'Science of Computer Studies');

INSERT INTO courses (college_id, code, name) VALUES
  ((SELECT college_id FROM colleges WHERE code='SCS'), 'BSIT', 'BS Information Technology'),
  ((SELECT college_id FROM colleges WHERE code='SCS'), 'BSCS', 'BS Computer Science'),
  ((SELECT college_id FROM colleges WHERE code='SCS'), 'BSIS', 'BS Information Systems');

-- sort_order doubles as the "#" column on the printed certificate.
-- location and details are the words the dashboard shows; image_path points at
-- the picture of the desk, a file beside the front-end (access\office-maps\),
-- so the whole folder can be moved and the pictures move with it. Doubled
-- backslashes because MySQL reads a single one as an escape character.
INSERT INTO offices (code, name, location, details, image_path, sort_order) VALUES
  ('DEAN', 'Dean''s Office',      'SCS Building, 2nd Floor, Room 204',
   'Clearance signatures, graduation matters and student records. 8:00-17:00, Mon-Fri.',
   'office-maps\\DEAN.png', 1),
  ('REG',  'Registrar''s Office', 'Administration Building, Ground Floor',
   'Academic records, transcript, Form 137, and the clearance certificate. 8:00-17:00, Mon-Fri.',
   'office-maps\\REG.png', 2),
  ('BUR',  'Bursar''s Office',    'Administration Building, Ground Floor, Window 3',
   'Tuition and fee balances and official receipts. Bring your student number. 8:00-16:00, Mon-Fri.',
   'office-maps\\BUR.png', 3),
  ('LIB',  'Library',             'Learning Resource Center, 2nd Floor',
   'Returned books and library accounts. 8:00-19:00, Mon-Sat.',
   'office-maps\\LIB.png', 4),
  ('OSA',  'OSA',                 'Student Center, Ground Floor',
   'Office of Student Affairs: organisations, community service hours and conduct. 8:00-17:00, Mon-Fri.',
   'office-maps\\OSA.png', 5);

-- Only the administrator adds or edits students: the Dean's Office signs
-- clearances, it does not keep the student list. The front-end's guard reads
-- this column, so changing it here changes what the rail offers.
--
-- STUDENT adds no permission at all -- it exists so a student's own account
-- can be told apart from a staff one, and routed to the one page that shows
-- their own clearance instead of every student's.
INSERT INTO roles (code, name, can_manage_students) VALUES
  ('ADMIN',     'System Administrator', 'Y'),
  ('DEAN',      'Dean',                 'N'),
  ('SIGNATORY', 'Office Signatory', 'N'),
  ('STUDENT',   'Student',          'N');

INSERT INTO semesters (code, name, sort_order) VALUES
  ('1ST',    '1st Semester', 1),
  ('2ND',    '2nd Semester', 2),
  ('SUMMER', 'Summer',       3);

-- badge_class matches the mockup's .badge g / y / b / r classes. IN_PROGRESS
-- is what a new student starts as -- nothing has been decided yet. PENDING is
-- a hold an office put on with a reason on file ("two books still out"), and
-- NOT_CLEARED is a refusal. PENDING sorts before NOT_CLEARED so a list of
-- statuses runs Cleared, In progress, Pending, Not cleared.
INSERT INTO clearance_statuses (code, name, badge_class, sort_order) VALUES
  ('CLEARED',     'Cleared',     'g', 1),
  ('IN_PROGRESS', 'In progress', 'b', 2),
  ('PENDING',     'Pending',     'y', 3),
  ('NOT_CLEARED', 'Not Cleared', 'r', 4);

-- badge_class matches the mockup's .log-act g / r / b classes.
INSERT INTO log_actions (code, name, badge_class) VALUES
  ('ADDED',       'Added',       'b'),
  ('CLEARED',     'Cleared',     'g'),
  ('PENDING',     'Pending',     'y'),
  ('NOT_CLEARED', 'Not Cleared', 'r'),
  ('UPDATED',     'Updated',     'b'),
  ('LOGIN',       'Login',       'b');

INSERT INTO reminder_channels (code, name) VALUES
  ('SMS',   'SMS'),
  ('EMAIL', 'E-mail'),
  ('PRINT', 'Printed Notice');

INSERT INTO reminder_templates (code, name, subject, body) VALUES
  ('BALANCE',
   'Outstanding Balance',
   'Clearance on hold - outstanding balance',
   'Good day {{student_name}} ({{student_no}}). Your clearance for {{term}} is on hold at the {{office}}. Outstanding amount: {{amount}}. Please settle at the Bursar''s Office to proceed.'),
  ('UNRETURNED',
   'Unreturned Items',
   'Clearance on hold - unreturned items',
   'Good day {{student_name}} ({{student_no}}). The {{office}} has recorded unreturned items under your name. Please return them or settle the corresponding fee to complete your clearance for {{term}}.'),
  ('REQUIREMENTS',
   'Pending Requirements',
   'Clearance on hold - pending requirements',
   'Good day {{student_name}} ({{student_no}}). The {{office}} is still waiting for the following requirement(s): {{details}}. Kindly submit to complete your clearance for {{term}}.');


-- ---------------------------------------------------------------------
-- Terms. Both start is_current = 'N' on purpose (see the header note);
-- the one the system runs on is opened at the foot of this file, and it
-- is the SECOND semester: clearance is graduating business, and a
-- graduating student settles every accountability at the end of the
-- second semester, before the diploma is released.
--
-- The mockup's timestamps are late August 2026 -- the opening weeks of
-- 1st Semester 2026-2027, which is the term its 20 demo students sit in
-- when 06_demo_data.sql is loaded. That file is optional and re-points
-- the current term at that 1st-semester term for the duration of the
-- demo; the operating system expects the 2nd-semester term instead.
-- ---------------------------------------------------------------------
INSERT INTO terms (school_year, semester_id, is_current, date_opened, date_closed) VALUES
  ('2025-2026', (SELECT semester_id FROM semesters WHERE code='2ND'), 'N', '2026-01-05', '2026-05-30'),
  ('2026-2027', (SELECT semester_id FROM semesters WHERE code='1ST'), 'N', '2026-08-10', NULL);

SET @term_2nd := (SELECT t.term_id FROM terms t JOIN semesters s ON s.semester_id = t.semester_id
                   WHERE t.school_year = '2025-2026' AND s.code = '2ND');
SET @term_1st := (SELECT t.term_id FROM terms t JOIN semesters s ON s.semester_id = t.semester_id
                   WHERE t.school_year = '2026-2027' AND s.code = '1ST');


-- ---------------------------------------------------------------------
-- Users -- one signatory per clearing office, plus an administrator.
-- Student accounts are NOT seeded here: trg_students_after_insert creates
-- one per student as the student is added, with the student number as the
-- username and the last name as the password.
--
-- full_name is taken verbatim from the mockup's deptUsers / deptData so
-- the certificate prints exactly what the prototype printed. That does
-- mean the Bursar's signatory is literally named "Cashier" -- a
-- placeholder in the mockup, not a person. Replace it with a real name.
--
-- Demo passwords, all of the form <username>123, hashed with SHA2(...,256).
-- Change them before this is used for anything real.
-- ---------------------------------------------------------------------
INSERT INTO users (username, password_hash, full_name, position_title, office_id, role_id) VALUES
  ('admin',     SHA2('admin123', 256),     'System Administrator', 'IT Administrator',
     (SELECT office_id FROM offices WHERE code='DEAN'),
     (SELECT role_id FROM roles WHERE code='ADMIN')),
  ('dean',      SHA2('dean123', 256),      'Romero, Romesa D.',    'Dean, Science of Computer Studies',
     (SELECT office_id FROM offices WHERE code='DEAN'),
     (SELECT role_id FROM roles WHERE code='DEAN')),
  ('registrar', SHA2('registrar123', 256), 'Reyes, Maria L.',      'Registrar',
     (SELECT office_id FROM offices WHERE code='REG'),
     (SELECT role_id FROM roles WHERE code='SIGNATORY')),
  ('cashier',   SHA2('cashier123', 256),   'Cashier',              'Cashier',
     (SELECT office_id FROM offices WHERE code='BUR'),
     (SELECT role_id FROM roles WHERE code='SIGNATORY')),
  ('librarian', SHA2('library123', 256),   'Santos, Juan P.',      'Head Librarian',
     (SELECT office_id FROM offices WHERE code='LIB'),
     (SELECT role_id FROM roles WHERE code='SIGNATORY')),
  ('osa',       SHA2('osa123', 256),       'Cruz, Ana M.',         'OSA Head',
     (SELECT office_id FROM offices WHERE code='OSA'),
     (SELECT role_id FROM roles WHERE code='SIGNATORY'));

SET @u_admin     := (SELECT user_id FROM users WHERE username='admin');
SET @u_dean      := (SELECT user_id FROM users WHERE username='dean');
SET @u_registrar := (SELECT user_id FROM users WHERE username='registrar');
SET @u_cashier   := (SELECT user_id FROM users WHERE username='cashier');
SET @u_librarian := (SELECT user_id FROM users WHERE username='librarian');
SET @u_osa       := (SELECT user_id FROM users WHERE username='osa');

-- ---------------------------------------------------------------------
-- Open the current term: the SECOND semester, 2025-2026 (see the note at
-- the terms table for why). From this point a student inserted through
-- Access fires trg_students_after_insert and auto-enrols into it with five
-- In-progress office rows -- and gets a sign-in of their own along with
-- them, which is why this file seeds the STUDENT role above.
--
-- To run on a different term, change the argument -- never the flag:
--   CALL sp_set_current_term(@term_1st);   -- back to the mockup's term
-- ---------------------------------------------------------------------
CALL sp_set_current_term(@term_2nd);


-- ---------------------------------------------------------------------
-- Sanity checks. Expected on a fresh install: six users, five
-- offices, three statuses, two terms, and no students.
--
--   SELECT username, full_name, position_title FROM users ORDER BY user_id;
--   SELECT * FROM vw_dashboard_counts;      -- 0 / 0 / 0 / 0
--   SELECT COUNT(*) FROM students;          -- 0
-- ---------------------------------------------------------------------
