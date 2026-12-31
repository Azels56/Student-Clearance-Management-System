-- =====================================================================
-- 09_upgrade.sql -- bring an EXISTING clearance_db up to the student-record
-- and deadline changes (Stage 1), without losing anything.
-- =====================================================================
--
-- A database created by running 01-05 today already has all of this; this file
-- exists for one that was installed before the change. It only adds: the new
-- student columns, the clearance deadline columns, the office location /
-- details / picture columns, the IN_PROGRESS status, and it fills in the
-- deadlines a clearance should have had.
--
-- Run it as root, then re-run the two files that define the rules and the
-- views -- both are written to be re-runnable:
--
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/09_upgrade.sql"
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/02_views.sql"
--     mysql -u root -p -D clearance_db -e "SOURCE C:/.../database/03_routines.sql"
--
-- 02 and 03 come after on purpose: the views and the recompute rule both read
-- the new columns this file adds.
--
-- Safe to run twice: every step is guarded, and the backfill only touches rows
-- whose deadline is still empty.
-- =====================================================================

USE clearance_db;

-- ---------------------------------------------------------------------
-- students: the extra details the Student form edits
-- ---------------------------------------------------------------------
SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students' AND COLUMN_NAME = 'gender') = 0,
  'ALTER TABLE students ADD COLUMN gender VARCHAR(10) NULL COMMENT ''Male / Female / Other'' AFTER year_level',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students' AND COLUMN_NAME = 'nationality') = 0,
  'ALTER TABLE students ADD COLUMN nationality VARCHAR(60) NULL AFTER gender',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students' AND COLUMN_NAME = 'birth_date') = 0,
  'ALTER TABLE students ADD COLUMN birth_date DATE NULL AFTER nationality',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students' AND COLUMN_NAME = 'guardian_name') = 0,
  'ALTER TABLE students ADD COLUMN guardian_name VARCHAR(120) NULL COMMENT ''a parent, or whoever is the student''''s guardian'' AFTER birth_date',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students' AND COLUMN_NAME = 'updated_at') = 0,
  'ALTER TABLE students ADD COLUMN updated_at DATETIME NULL COMMENT ''last edit made on the Student form'' AFTER created_at',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

-- The gender rule, added once. MySQL has no "ADD CONSTRAINT IF NOT EXISTS",
-- so check the catalog first.
SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.TABLE_CONSTRAINTS
    WHERE CONSTRAINT_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students'
      AND CONSTRAINT_NAME = 'chk_students_gender') = 0,
  'ALTER TABLE students ADD CONSTRAINT chk_students_gender CHECK (gender IS NULL OR gender IN (''Male'',''Female'',''Other''))',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

-- ---------------------------------------------------------------------
-- clearances: the three-week window
-- ---------------------------------------------------------------------
SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'clearances' AND COLUMN_NAME = 'started_at') = 0,
  'ALTER TABLE clearances ADD COLUMN started_at DATETIME NULL COMMENT ''when processing began: the day the student was added'' AFTER overall_status_id',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'clearances' AND COLUMN_NAME = 'due_at') = 0,
  'ALTER TABLE clearances ADD COLUMN due_at DATETIME NULL COMMENT ''started_at + 21 days -- the three-week processing window'' AFTER started_at',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.STATISTICS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'clearances' AND INDEX_NAME = 'ix_clearances_due') = 0,
  'ALTER TABLE clearances ADD KEY ix_clearances_due (due_at)',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

-- Every clearance that has no deadline gets one: 21 days from the day it was
-- created, which for an upgrade is the closest thing to "when it started".
UPDATE clearances
   SET started_at = created_at,
       due_at     = created_at + INTERVAL 21 DAY
 WHERE started_at IS NULL OR due_at IS NULL;

-- ---------------------------------------------------------------------
-- offices: where they are, and the picture of it
-- ---------------------------------------------------------------------
SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'offices' AND COLUMN_NAME = 'location') = 0,
  'ALTER TABLE offices ADD COLUMN location VARCHAR(120) NULL COMMENT ''the words: "SCS Building, 2nd floor"'' AFTER name',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'offices' AND COLUMN_NAME = 'details') = 0,
  'ALTER TABLE offices ADD COLUMN details VARCHAR(255) NULL COMMENT ''what the desk handles, opening hours, anything useful'' AFTER location',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

SET @sql := IF(
  (SELECT COUNT(*) FROM information_schema.COLUMNS
    WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'offices' AND COLUMN_NAME = 'image_path') = 0,
  'ALTER TABLE offices ADD COLUMN image_path VARCHAR(255) NULL COMMENT ''picture of where it is, relative to the front-end'' AFTER details',
  'DO 0');
PREPARE s FROM @sql; EXECUTE s; DEALLOCATE PREPARE s;

-- Fill them in only where they are still empty, so a name or a picture someone
-- has already set by hand is left alone. Doubled backslashes: MySQL reads a
-- single one as an escape character.
UPDATE offices SET location = 'SCS Building, 2nd Floor, Room 204',
                   details  = 'Clearance signatures, graduation matters and student records. 8:00-17:00, Mon-Fri.',
                   image_path = 'office-maps\\DEAN.png'
 WHERE code = 'DEAN' AND location IS NULL;
UPDATE offices SET location = 'Administration Building, Ground Floor',
                   details  = 'Academic records, transcript, Form 137, and the clearance certificate. 8:00-17:00, Mon-Fri.',
                   image_path = 'office-maps\\REG.png'
 WHERE code = 'REG' AND location IS NULL;
UPDATE offices SET location = 'Administration Building, Ground Floor, Window 3',
                   details  = 'Tuition and fee balances and official receipts. Bring your student number. 8:00-16:00, Mon-Fri.',
                   image_path = 'office-maps\\BUR.png'
 WHERE code = 'BUR' AND location IS NULL;
UPDATE offices SET location = 'Learning Resource Center, 2nd Floor',
                   details  = 'Returned books and library accounts. 8:00-19:00, Mon-Sat.',
                   image_path = 'office-maps\\LIB.png'
 WHERE code = 'LIB' AND location IS NULL;
UPDATE offices SET location = 'Student Center, Ground Floor',
                   details  = 'Office of Student Affairs: organisations, community service hours and conduct. 8:00-17:00, Mon-Fri.',
                   image_path = 'office-maps\\OSA.png'
 WHERE code = 'OSA' AND location IS NULL;

-- ---------------------------------------------------------------------
-- the new status, and what PENDING means now
-- ---------------------------------------------------------------------
-- A database installed before IN_PROGRESS existed started every new student
-- on PENDING. This file used to move every PENDING row onto IN_PROGRESS to
-- match -- and it must not any more. PENDING is a status an office sets on
-- purpose, with a reason on file ("two books still out"), and
-- sp_recompute_overall now reports it; rewriting those rows would erase
-- every hold in the database and tell the students nothing.
--
-- If you are upgrading a database old enough that its students still START
-- on PENDING, the rows to move are the ones no office has touched -- not
-- every PENDING row. That is what the commented statement below does.
INSERT INTO clearance_statuses (code, name, badge_class, sort_order)
SELECT 'IN_PROGRESS', 'In progress', 'b', 2
 WHERE NOT EXISTS (SELECT 1 FROM clearance_statuses WHERE code = 'IN_PROGRESS');

-- PENDING keeps its row and sorts before NOT_CLEARED, so a list of statuses
-- reads Cleared, In progress, Pending, Not cleared.
UPDATE clearance_statuses SET sort_order = 3 WHERE code = 'PENDING';
UPDATE clearance_statuses SET sort_order = 4 WHERE code = 'NOT_CLEARED';

-- Untouched rows only: nobody has decided, so the new word for that is
-- In progress. A row with a signatory or a remark on it is a hold somebody
-- placed, and it now means what it says.
--
-- UPDATE clearance_signoffs cd
--   JOIN clearance_statuses cs ON cs.status_id = cd.status_id
--    SET cd.status_id = (SELECT status_id FROM clearance_statuses WHERE code = 'IN_PROGRESS')
--  WHERE cs.code = 'PENDING'
--    AND cd.signed_by_user_id IS NULL
--    AND COALESCE(cd.remarks, '') = '';

-- Only the administrator keeps the student list from now on.
UPDATE roles SET can_manage_students = 'N' WHERE code = 'DEAN';

-- ---------------------------------------------------------------------
-- Report what the upgrade did.
-- ---------------------------------------------------------------------
SELECT 'students columns' AS step,
       SUM(COLUMN_NAME IN ('gender','nationality','birth_date','guardian_name','updated_at')) AS present
  FROM information_schema.COLUMNS
 WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'students'
UNION ALL
SELECT 'clearances deadlines',
       SUM(COLUMN_NAME IN ('started_at','due_at'))
  FROM information_schema.COLUMNS
 WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'clearances'
UNION ALL
SELECT 'offices picture columns',
       SUM(COLUMN_NAME IN ('location','details','image_path'))
  FROM information_schema.COLUMNS
 WHERE TABLE_SCHEMA = 'clearance_db' AND TABLE_NAME = 'offices'
UNION ALL
SELECT 'IN_PROGRESS status',
       COUNT(*)
  FROM clearance_statuses WHERE code = 'IN_PROGRESS'
UNION ALL
SELECT 'clearances still without a deadline',
       COUNT(*)
  FROM clearances WHERE due_at IS NULL;

-- Next, as root: 02_views.sql, then 03_routines.sql. 04_seed_data.sql is NOT
-- re-run -- it would replace the accounts and reference rows.
