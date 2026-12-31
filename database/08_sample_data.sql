-- =====================================================================
-- 08_sample_data.sql -- a small, realistic set of students to work with
-- =====================================================================
--
-- Ten graduating students, across the three courses, with a spread of
-- clearances that makes every screen worth looking at: two who are fully
-- cleared (so there is something to print a certificate for), several held
-- up at one office or another, and a couple of refusals with reasons on
-- file. Two of them carry the student's own remark, which is the text the
-- certificate prints under STUDENT REMARKS.
--
-- This is NOT the mockup's demo set -- that one is 06_demo_data.sql and
-- sits in the first semester. This file enrols into whatever term is
-- CURRENT, which on this installation is the second semester: the term a
-- graduating student settles everything in. That is the whole point of it.
--
-- Re-runnable. It deletes its own students (student numbers 24-01001 to
-- 24-01010) and everything that cascades from them, then puts them back,
-- so running it twice does not double the list.
--
-- To remove it again and keep the accounts and reference data:
--     DELETE FROM students WHERE student_no LIKE '24-010%';
-- or hand the system over with nothing in it at all:
--     install.ps1 -ClearData      (or database\07_clear_data.sql)
--
-- Every clearance below goes through sp_set_office_clearance, the same
-- procedure the Cleared / Pending / Not cleared buttons call. So the
-- overall status is computed by the database, and the activity log gets a
-- real entry for each one -- the Activity Logs page is not a mock-up.
--
-- Run it as clearance_app (it needs no root):
--     mysql -u clearance_app -p --default-character-set=utf8mb4 < 08_sample_data.sql
-- =====================================================================

USE clearance_db;

-- ---------------------------------------------------------------------
-- Start clean: this file's students only. ON DELETE CASCADE takes their
-- clearance headers, office rows and reminders with them, and the log
-- keeps its entries with the student blanked out -- which is how the
-- audit trail behaves for any deletion.
-- ---------------------------------------------------------------------
DELETE FROM students WHERE student_no LIKE '24-010%';

-- ---------------------------------------------------------------------
-- The students. Year level is 4 -- Fourth Year -- because clearance is
-- graduating business. Inserting a student fires
-- trg_students_after_insert, which enrols them into the current term and
-- gives them one PENDING row per office, so nothing below has to create
-- a clearance by hand.
-- ---------------------------------------------------------------------
SET @u_admin := (SELECT user_id FROM users WHERE username = 'admin');

INSERT INTO students
  (student_no, last_name, first_name, middle_name, course_id, year_level,
   mobile_no, email, address, created_by_user_id) VALUES
  ('24-01001', 'Valdez',   'Rochel Ann',  'Carmona', (SELECT course_id FROM courses WHERE code='BSIT'), 4,
   '09171234501', 'rochel.valdez@example.edu',  'Cabadbaran City', @u_admin),
  ('24-01002', 'Dela Cruz', 'Alex',       'Mendoza',   (SELECT course_id FROM courses WHERE code='BSIT'), 4,
   '09171234502', 'alex.delacruz@example.edu', NULL,             @u_admin),
  ('24-01003', 'Bautista', 'Marco',       'Ramos', (SELECT course_id FROM courses WHERE code='BSCS'), 4,
   '09171234503', 'marco.bautista@example.edu',   NULL,             @u_admin),
  ('24-01004', 'Santos',   'Ana Marie',   'Lopez',   (SELECT course_id FROM courses WHERE code='BSIS'), 4,
   '09171234504', 'ana.santos@example.edu',      NULL,             @u_admin),
  ('24-01005', 'Bernardo', 'Ben',         'Pascual', (SELECT course_id FROM courses WHERE code='BSCS'), 4,
   NULL,          NULL,                          NULL,             @u_admin),
  ('24-01006', 'Cruz',     'Cara',        'Santos',  (SELECT course_id FROM courses WHERE code='BSIS'), 4,
   '09171234506', NULL,                          NULL,             @u_admin),
  ('24-01007', 'Reyes',    'Miguel',      'Antonio', (SELECT course_id FROM courses WHERE code='BSIT'), 4,
   '09171234507', 'miguel.reyes@example.edu',    NULL,             @u_admin),
  ('24-01008', 'Garcia',   'Liza Marie',  NULL,      (SELECT course_id FROM courses WHERE code='BSCS'), 4,
   '09171234508', NULL,                          NULL,             @u_admin),
  ('24-01009', 'Torres',   'Paolo',       'Rafael',  (SELECT course_id FROM courses WHERE code='BSIS'), 4,
   NULL,          NULL,                          NULL,             @u_admin),
  ('24-01010', 'Ramos',    'Kim Alexandra', NULL,    (SELECT course_id FROM courses WHERE code='BSIT'), 4,
   NULL,          'kim.ramos@example.edu',       NULL,             @u_admin);

-- The student's own remark: the one on the Clearance Processing page under
-- STUDENT REMARKS, and the only remark the certificate prints under that
-- heading. The office remarks further down belong to the offices.
UPDATE clearances c
  JOIN students s ON s.student_id = c.student_id
   SET c.remarks = 'Cleared for graduation. No outstanding accountabilities.'
 WHERE s.student_no = '24-01001';

UPDATE clearances c
  JOIN students s ON s.student_id = c.student_id
   SET c.remarks = 'Graduating with honours. Registrar''s Office to confirm the final transcript.'
 WHERE s.student_no = '24-01004';


-- ---------------------------------------------------------------------
-- Who is signing, and at which desk.
-- ---------------------------------------------------------------------
SET @term   := (SELECT term_id FROM terms WHERE is_current = 'Y');
SET @d_dean := (SELECT office_id FROM offices WHERE code = 'DEAN');
SET @d_reg  := (SELECT office_id FROM offices WHERE code = 'REG');
SET @d_bur  := (SELECT office_id FROM offices WHERE code = 'BUR');
SET @d_lib  := (SELECT office_id FROM offices WHERE code = 'LIB');
SET @d_osa  := (SELECT office_id FROM offices WHERE code = 'OSA');
SET @u_dean := (SELECT user_id FROM users WHERE username = 'dean');
SET @u_reg  := (SELECT user_id FROM users WHERE username = 'registrar');
SET @u_bur  := (SELECT user_id FROM users WHERE username = 'cashier');
SET @u_lib  := (SELECT user_id FROM users WHERE username = 'librarian');
SET @u_osa  := (SELECT user_id FROM users WHERE username = 'osa');

-- ---------------------------------------------------------------------
-- 24-01001 -- every office signed. Certificate-ready.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01001', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01001', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01001', @term, @d_bur,  'CLEARED', 'Paid in full. Official receipt 44812.', @u_bur);
CALL sp_set_office_clearance('24-01001', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01001', @term, @d_osa,  'CLEARED', NULL, @u_osa);

-- ---------------------------------------------------------------------
-- 24-01002 -- held up at the Bursar's Office: overall status PENDING.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01002', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01002', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01002', @term, @d_bur,  'PENDING',
     'Outstanding balance of P1,500.00 for miscellaneous fees.', @u_bur);
CALL sp_set_office_clearance('24-01002', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01002', @term, @d_osa,  'CLEARED', NULL, @u_osa);

-- ---------------------------------------------------------------------
-- 24-01003 -- a refusal: the Library is withholding the signature.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01003', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01003', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01003', @term, @d_bur,  'CLEARED', NULL, @u_bur);
CALL sp_set_office_clearance('24-01003', @term, @d_lib,  'NOT_CLEARED',
     'Unreturned book: Database System Concepts (2 copies). Return or settle the replacement fee.', @u_lib);

-- ---------------------------------------------------------------------
-- 24-01004 -- her own remark is on file (above); the Registrar is waiting
-- for a document.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01004', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01004', @term, @d_reg,  'PENDING',
     'Form 137 not yet on file. Kindly submit to the Registrar''s Office.', @u_reg);
CALL sp_set_office_clearance('24-01004', @term, @d_lib,  'CLEARED', NULL, @u_lib);

-- ---------------------------------------------------------------------
-- 24-01005 -- untouched: every office still PENDING. This is what a
-- student looks like the moment they are enrolled.
-- ---------------------------------------------------------------------

-- ---------------------------------------------------------------------
-- 24-01006 -- every office signed. A second certificate.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01006', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01006', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01006', @term, @d_bur,  'CLEARED', NULL, @u_bur);
CALL sp_set_office_clearance('24-01006', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01006', @term, @d_osa,  'CLEARED', NULL, @u_osa);

-- ---------------------------------------------------------------------
-- 24-01007 -- a refusal at the Bursar's Office, with the amount on file.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01007', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01007', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01007', @term, @d_bur,  'NOT_CLEARED',
     'Unsettled tuition balance of P8,250.00. Clearance withheld until fully paid.', @u_bur);
CALL sp_set_office_clearance('24-01007', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01007', @term, @d_osa,  'CLEARED', NULL, @u_osa);

-- ---------------------------------------------------------------------
-- 24-01008 -- OSA is waiting on community service hours.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01008', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01008', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01008', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01008', @term, @d_osa,  'PENDING',
     'Community service hours incomplete (4 of 8 rendered).', @u_osa);

-- ---------------------------------------------------------------------
-- 24-01009 -- only the Dean's Office has signed so far.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01009', @term, @d_dean, 'CLEARED', NULL, @u_dean);

-- ---------------------------------------------------------------------
-- 24-01010 -- everything but the Bursar's Office.
-- ---------------------------------------------------------------------
CALL sp_set_office_clearance('24-01010', @term, @d_dean, 'CLEARED', NULL, @u_dean);
CALL sp_set_office_clearance('24-01010', @term, @d_reg,  'CLEARED', NULL, @u_reg);
CALL sp_set_office_clearance('24-01010', @term, @d_lib,  'CLEARED', NULL, @u_lib);
CALL sp_set_office_clearance('24-01010', @term, @d_osa,  'CLEARED', NULL, @u_osa);


-- ---------------------------------------------------------------------
-- Two reminders, so the reminder screens have history. A row here means
-- "a reminder was issued"; reminders.notes records what actually became
-- of it, and these say they were recorded, not sent.
-- ---------------------------------------------------------------------
INSERT INTO reminders
  (student_id, office_id, template_id, channel_id, recipient, sent_at, sent_by_user_id, notes)
SELECT s.student_id, @d_bur,
       (SELECT template_id FROM reminder_templates WHERE code = 'BALANCE'),
       (SELECT channel_id  FROM reminder_channels  WHERE code = 'SMS'),
       s.mobile_no, NOW() - INTERVAL 2 DAY, @u_bur,
       'Recorded only - seeded history entry.'
  FROM students s WHERE s.student_no = '24-01002';

INSERT INTO reminders
  (student_id, office_id, template_id, channel_id, recipient, sent_at, sent_by_user_id, notes)
SELECT s.student_id, @d_bur,
       (SELECT template_id FROM reminder_templates WHERE code = 'BALANCE'),
       (SELECT channel_id  FROM reminder_channels  WHERE code = 'SMS'),
       s.mobile_no, NOW() - INTERVAL 1 DAY, @u_bur,
       'Recorded only - seeded history entry.'
  FROM students s WHERE s.student_no = '24-01007';

INSERT INTO reminders
  (student_id, office_id, template_id, channel_id, recipient, sent_at, sent_by_user_id, notes)
SELECT s.student_id, @d_lib,
       (SELECT template_id FROM reminder_templates WHERE code = 'UNRETURNED'),
       (SELECT channel_id  FROM reminder_channels  WHERE code = 'EMAIL'),
       s.email, NOW() - INTERVAL 1 DAY, @u_lib,
       'Recorded only - seeded history entry.'
  FROM students s WHERE s.student_no = '24-01003';


-- ---------------------------------------------------------------------
-- What you should now see. The same numbers the Dashboard tiles show for
-- the current term: 10 students, 2 cleared, 6 pending, 2 not cleared.
-- (A student's overall status is CLEARED only when all five offices have
-- signed; one refusal makes the whole student NOT_CLEARED.)
-- ---------------------------------------------------------------------
SELECT school_year, semester_name, total_students, cleared_count,
       pending_count, not_cleared_count
  FROM vw_dashboard_counts
 WHERE term_id = @term;

-- And the working list, as the Dean's Office sees it.
SELECT student_no, full_name, year_label, course_code,
       office_status_name, overall_status_name, office_remarks
  FROM vw_clearance_by_office
 WHERE is_current = 'Y' AND office_code = 'DEAN'
 ORDER BY student_no;
