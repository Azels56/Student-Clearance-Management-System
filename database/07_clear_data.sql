-- =====================================================================
-- 07_clear_data.sql  --  empty the records, keep the sign-in accounts
--
-- Wipes everything a user typed in -- students, clearances, office
-- sign-offs, the activity log, the reminder log -- and leaves the system
-- able to sign in and start again from nothing.
--
-- KEPT: users, and every reference table those accounts depend on
--       (offices, roles, colleges, courses, semesters, terms,
--        clearance_statuses, log_actions, reminder_channels,
--        reminder_templates). Deleting offices or roles would break
--        the very logins this script is meant to preserve.
--
-- CLEARED: reminders, activity_logs, clearance_signoffs,
--          clearances, students -- children first, so the foreign keys
--          never block a delete -- plus the STUDENT sign-in accounts
--          that were derived from those students. See the note on that
--          delete below; the six staff accounts are never touched.
--
-- ALSO: the six documented passwords are written back over whatever is in
--       users.password_hash, so an account whose hash has drifted -- as
--       registrar's had on this machine -- can sign in again.
--
-- Run it as root, in Workbench or from the CLI. Only the last five lines
-- need root -- the AUTO_INCREMENT resets, which clearance_app has no ALTER
-- for -- and they are last precisely so that running the file as
-- clearance_app still does everything that matters and only fails at the
-- end. They were in the middle once, where the first error ended the run
-- before the passwords were ever reset. Losing them costs nothing but a
-- gap in the id sequence: the first student typed in gets id 22 instead
-- of 1.
--
-- Safe to run repeatedly.
-- =====================================================================

USE clearance_db;

DELETE FROM reminders;
DELETE FROM activity_logs;
DELETE FROM clearance_signoffs;
DELETE FROM clearances;
DELETE FROM students;

-- ---------------------------------------------------------------------
-- The per-student sign-in accounts go with the students.
--
-- They are derived data: the enrolment trigger makes one per student,
-- named for the student number, with no office. Leaving them behind
-- would block the next student to hold that number -- the trigger's own
-- INSERT would collide on the unique username -- and an account with no
-- student behind it cannot sign in to anything useful anyway. This file
-- predates those accounts and used to keep every row in users, which was
-- right when the only rows were the six staff logins.
--
-- The staff accounts are matched by role, not by name, so this cannot
-- reach them: they are ADMIN, DEAN and SIGNATORY.
-- ---------------------------------------------------------------------
DELETE FROM users
 WHERE role_id = (SELECT role_id FROM roles WHERE code = 'STUDENT');

-- ---------------------------------------------------------------------
-- Put the six sign-in passwords back to their documented values.
--
-- This is here because one account -- registrar -- was found on this
-- machine with a hash that did not match the password it is documented
-- with, so it could not sign in at all. Rather than guess at how, the
-- reset makes the file the authority: after running this, the passwords
-- below are the passwords, whatever was in the column before.
--
-- Unsalted SHA-256 with no per-user salt is what Access can verify
-- through a pass-through query, and that is the only reason for it. It is
-- fine for a local school project and is not a pattern to carry forward.
--
--     admin     / admin123        Administrator, Dean's Office
--     dean      / dean123         Dean's Office
--     registrar / registrar123    Registrar's Office
--     cashier   / cashier123      Bursar's Office
--     librarian / library123      Library
--     osa       / osa123          Office of Student Affairs
-- ---------------------------------------------------------------------
UPDATE users SET password_hash = SHA2('admin123', 256)     WHERE username = 'admin';
UPDATE users SET password_hash = SHA2('dean123', 256)      WHERE username = 'dean';
UPDATE users SET password_hash = SHA2('registrar123', 256) WHERE username = 'registrar';
UPDATE users SET password_hash = SHA2('cashier123', 256)   WHERE username = 'cashier';
UPDATE users SET password_hash = SHA2('library123', 256)   WHERE username = 'librarian';
UPDATE users SET password_hash = SHA2('osa123', 256)       WHERE username = 'osa';

UPDATE users SET is_active = 'Y'
 WHERE username IN ('admin','dean','registrar','cashier','librarian','osa');

-- ---------------------------------------------------------------------
-- What should be left. The first query returns five zeros; the second
-- lists the six accounts you can still sign in with.
-- ---------------------------------------------------------------------
SELECT (SELECT COUNT(*) FROM students)          AS students,
       (SELECT COUNT(*) FROM clearances)        AS clearances,
       (SELECT COUNT(*) FROM clearance_signoffs) AS details,
       (SELECT COUNT(*) FROM activity_logs)     AS logs,
       (SELECT COUNT(*) FROM reminders)    AS reminders;

SELECT u.user_id, u.username, u.full_name, u.position_title,
       d.name AS office, r.code AS role, u.is_active,
       CASE WHEN u.password_hash = SHA2(CASE u.username
                 WHEN 'admin'     THEN 'admin123'
                 WHEN 'dean'      THEN 'dean123'
                 WHEN 'registrar' THEN 'registrar123'
                 WHEN 'cashier'   THEN 'cashier123'
                 WHEN 'librarian' THEN 'library123'
                 WHEN 'osa'       THEN 'osa123'
               END, 256)
            THEN 'documented password works' ELSE 'HASH DOES NOT MATCH' END AS sign_in
  FROM users u
  LEFT JOIN offices d ON d.office_id = u.office_id
  LEFT JOIN roles       r ON r.role_id       = u.role_id
 ORDER BY u.user_id;

-- ---------------------------------------------------------------------
-- Last, and root-only. Start the id sequences over so the first student
-- typed in is 1 rather than 22 -- cosmetic, which is why it sits after
-- the work that is not: as clearance_app these fail, and by then
-- the tables are already empty and the passwords already reset.
--
-- users is here too, now that the student accounts are deleted along
-- with their students: the six staff accounts keep ids 1-6 and the next
-- account made is 7, instead of jumping to wherever the deleted logins
-- left the counter. Asking for 1 is safe on every one of these -- MySQL
-- will not set the counter below max(id)+1, so a table that still has
-- rows simply lands just past its highest id.
--
-- To READ the result, do not trust information_schema.TABLES on its own:
-- it serves a CACHED statistic for InnoDB. It reported students as 50
-- after this had already set it to 1, which read as "the reset failed"
-- and was not true. Force a fresh read with
--     SET SESSION information_schema_stats_expiry = 0;
-- or run ANALYZE TABLE first.
-- ---------------------------------------------------------------------
ALTER TABLE reminders     AUTO_INCREMENT = 1;
ALTER TABLE activity_logs      AUTO_INCREMENT = 1;
ALTER TABLE clearance_signoffs  AUTO_INCREMENT = 1;
ALTER TABLE clearances         AUTO_INCREMENT = 1;
ALTER TABLE students           AUTO_INCREMENT = 1;
ALTER TABLE users              AUTO_INCREMENT = 1;
