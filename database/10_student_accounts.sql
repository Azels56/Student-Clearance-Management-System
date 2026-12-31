-- =====================================================================
-- 10_student_accounts.sql -- give every student a sign-in of their own,
-- put PENDING back as a status an office can set, and repair the
-- nationality column.
-- =====================================================================
--
-- A database created by running 01-05 (and 09) today still needs this file,
-- because the three changes below are all things a running database has to
-- be told about. It only:
--
--   1. adds the STUDENT role, and lets a user exist with no office, so a
--      student's account can be told apart from a signatory's;
--   2. creates the sign-in for every student already on file -- the
--      username is the student number and the password is the last name.
--      Students added from now on get theirs from the trigger instead;
--   3. fills in the nationality of every student whose row is still empty.
--      The Student form's default was written as an expression that Access
--      could not evaluate, so on this database it never applied to anyone;
--   4. repairs the status sort order, where PENDING and NOT_CLEARED had
--      both ended up at 3.
--
-- Run it as root, then re-run the two files that define the rules and the
-- views -- both are written to be re-runnable:
--
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/10_student_accounts.sql"
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/02_views.sql"
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/03_routines.sql"
--
-- 02 and 03 come after on purpose: the new overall rule (an office hold
-- now makes the student PENDING, not In progress) lives in
-- sp_recompute_overall, and the student-account trigger lives in 03 too.
--
-- Safe to run twice: every step is guarded, and the account backfill only
-- touches students who do not have an account yet.
-- =====================================================================

USE clearance_db;

-- ---------------------------------------------------------------------
-- 1a. A student belongs to no office, so the column has to allow that.
--     The foreign key is dropped and put back around the change; it would
--     otherwise refuse a NULL.
-- ---------------------------------------------------------------------
SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.TABLE_CONSTRAINTS
    WHERE CONSTRAINT_SCHEMA = 'clearance_db' AND TABLE_NAME = 'users'
      AND CONSTRAINT_NAME = 'fk_users_office' AND CONSTRAINT_TYPE = 'FOREIGN KEY') = 1,
  'ALTER TABLE users DROP FOREIGN KEY fk_users_office',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT IS_NULLABLE FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'users' AND COLUMN_NAME = 'office_id') = 'NO',
  'ALTER TABLE users MODIFY office_id INT UNSIGNED NULL COMMENT ''the office this account signs for; NULL for a student, who signs for nothing''',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.TABLE_CONSTRAINTS
    WHERE CONSTRAINT_SCHEMA = 'clearance_db' AND TABLE_NAME = 'users'
      AND CONSTRAINT_NAME = 'fk_users_office' AND CONSTRAINT_TYPE = 'FOREIGN KEY') = 0,
  'ALTER TABLE users ADD CONSTRAINT fk_users_office FOREIGN KEY (office_id) REFERENCES offices (office_id)',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

-- ---------------------------------------------------------------------
-- 1b. The role. can_manage_students is 'N' -- a student manages nobody,
--     and the front-end's only use for this column is the Add Student
--     button. What makes a student different is the role CODE: fnLogin
--     routes on it, to a page that shows one clearance instead of all.
-- ---------------------------------------------------------------------
INSERT INTO roles (code, name, can_manage_students)
SELECT 'STUDENT', 'Student', 'N'
 WHERE NOT EXISTS (SELECT 1 FROM roles WHERE code = 'STUDENT');

-- ---------------------------------------------------------------------
-- 2. An account for every student already on file.
--
--    The hash is SHA2 of the last name, LOWER-CASED and trimmed, and the
--    login accepts that form as well as the exact one -- so a student can
--    type "dela cruz" for a row filed as "Dela Cruz". Only accounts made
--    this way carry a lower-cased hash, so staff passwords keep the exact
--    case they were seeded with.
--
--    The LEFT JOIN against users is what makes this re-runnable: a student
--    who already has an account is not in the result.
-- ---------------------------------------------------------------------
INSERT INTO users (username, password_hash, full_name, position_title, office_id, role_id)
SELECT s.student_no,
       SHA2(LOWER(TRIM(s.last_name)), 256),
       LEFT(CONCAT(s.last_name, ', ', s.first_name,
            IF(s.middle_name IS NULL OR s.middle_name = '', '',
               CONCAT(' ', s.middle_name))), 100),
       'Student', NULL, r.role_id
  FROM students s
  CROSS JOIN (SELECT role_id FROM roles WHERE code = 'STUDENT') r
  LEFT JOIN users u ON u.username = s.student_no
 WHERE u.user_id IS NULL;

-- ---------------------------------------------------------------------
-- 3. Nationality.
--
--    students.nationality was always meant to start as 'Filipino' -- the
--    form's Nationality box carries it as a default, and docs\ERD.md says
--    so. The default was written as the bare word Filipino, which Access
--    reads as a reference to a field or function of that name, so it
--    evaluated to an error instead of a value and was never applied to
--    anybody. Every student on this database has an empty column.
--
--    This fills those in. It only touches rows that are NULL or blank --
--    a nationality somebody typed is left exactly as it is -- and it is
--    deliberately its own statement, so removing it is one line.
--
--    Delete this block before running the file if the students on file are
--    not Philippine nationals and the blank is the truthful answer.
-- ---------------------------------------------------------------------
UPDATE students
   SET nationality = 'Filipino'
 WHERE nationality IS NULL OR TRIM(nationality) = '';

-- ---------------------------------------------------------------------
-- 4. PENDING and NOT_CLEARED had both ended up with sort_order 3, so a
--    list of statuses could come out in either order. Give NOT_CLEARED its
--    own slot: Cleared, In progress, Pending, Not cleared.
-- ---------------------------------------------------------------------
UPDATE clearance_statuses SET sort_order = 3 WHERE code = 'PENDING';
UPDATE clearance_statuses SET sort_order = 4 WHERE code = 'NOT_CLEARED';

-- ---------------------------------------------------------------------
-- Report what the upgrade did.
-- ---------------------------------------------------------------------
SELECT 'STUDENT role' AS step,
       COUNT(*) AS present FROM roles WHERE code = 'STUDENT'
UNION ALL
SELECT 'users may have no office (1 = yes)',
       (SELECT IS_NULLABLE = 'YES' FROM information_schema.COLUMNS
         WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'users'
           AND COLUMN_NAME = 'office_id')
UNION ALL
SELECT 'student accounts',
       COUNT(*) FROM users u JOIN roles r ON r.role_id = u.role_id
        WHERE r.code = 'STUDENT'
UNION ALL
SELECT 'students still without an account',
       COUNT(*) FROM students s LEFT JOIN users u ON u.username = s.student_no
        WHERE u.user_id IS NULL
UNION ALL
SELECT 'students still without a nationality',
       COUNT(*) FROM students WHERE nationality IS NULL OR TRIM(nationality) = ''
UNION ALL
SELECT 'status sort orders are distinct (1 = yes)',
       (SELECT COUNT(DISTINCT sort_order) = COUNT(*) FROM clearance_statuses);

-- Next, as root: 02_views.sql, then 03_routines.sql. That second file is
-- what installs the new overall rule and the student-account trigger --
-- until it has run, a student added through Access gets no sign-in.
--
-- Then rebuild the front-end, because the student's own page is a new form:
--   powershell -ExecutionPolicy Bypass -File ..\access\Build-AccessFrontend.ps1 -Force
