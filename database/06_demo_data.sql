-- =====================================================================
-- 06_demo_data.sql  --  OPTIONAL demo data mirroring
--                       clearance_system_mockup.html
--
-- Run after 04_seed_data.sql. Nothing else depends on this file: the
-- system is fully usable without it, with the six sign-in accounts and
-- the reference tables from 04 and no student records at all.
--
-- It was split out of 04_seed_data.sql so that reinstalling does not
-- silently put the twenty demo students back. install.ps1 skips it
-- unless you pass -WithDemoData.
--
-- Re-runnable: it clears the transactional tables first, exactly as
-- 07_clear_data.sql does, then rebuilds them.
--
-- The file is UTF-8 and contains the peso sign. Workbench reads UTF-8 by
-- default; from the CLI pass --default-character-set=utf8mb4.
--
-- Sequencing note: both terms are forced to is_current = 'N' below, so
-- trg_students_after_insert skips its auto-enrolment while this script
-- builds the clearance rows explicitly. sp_set_current_term() is called
-- at the very end, after which new students DO auto-enrol.
-- =====================================================================

USE clearance_db;
SET NAMES utf8mb4;

DELETE FROM reminders;
DELETE FROM activity_logs;
DELETE FROM clearance_signoffs;
DELETE FROM clearances;
DELETE FROM students;

-- Stand the trigger down for the duration (see the header note).
UPDATE terms SET is_current = 'N';

SET @term_prev := (SELECT t.term_id FROM terms t JOIN semesters s ON s.semester_id = t.semester_id
                    WHERE t.school_year = '2025-2026' AND s.code = '2ND');
SET @term_cur  := (SELECT t.term_id FROM terms t JOIN semesters s ON s.semester_id = t.semester_id
                    WHERE t.school_year = '2026-2027' AND s.code = '1ST');

SET @u_admin     := (SELECT user_id FROM users WHERE username='admin');
SET @u_dean      := (SELECT user_id FROM users WHERE username='dean');
SET @u_registrar := (SELECT user_id FROM users WHERE username='registrar');
SET @u_cashier   := (SELECT user_id FROM users WHERE username='cashier');
SET @u_librarian := (SELECT user_id FROM users WHERE username='librarian');
SET @u_osa       := (SELECT user_id FROM users WHERE username='osa');

-- ---------------------------------------------------------------------
-- Students -- the 20 rows of the mockup's clearance grid, in grid order,
-- all BS Information Technology / 4th year, exactly as displayed.
--
-- Mobile numbers, e-mail addresses and street addresses are invented:
-- the mockup only showed placeholders (09XX-XXX-XXXX, name@school.edu)
-- and the reminder feature needs somewhere to point. Replace with real
-- contact details, or blank them out, before using this for real.
--
-- Row 21, Fabroa, appears only in the mockup's activity log and never in
-- its grid. He is seeded into the PREVIOUS term further down, so his log
-- entry stays meaningful without pushing the current-term count off 20.
-- ---------------------------------------------------------------------
SET @c_bsit := (SELECT course_id FROM courses WHERE code='BSIT');

INSERT INTO students
  (student_no, last_name, first_name, middle_name, course_id, year_level,
   mobile_no, email, address, created_by_user_id)
VALUES
  ('13-00333','Zablan',    'Jason Earl',      'De Asis',   @c_bsit, 4, '0917-555-0101', 'jzablan@school.edu.ph',    'Brgy. San Isidro, Cabanatuan City, Nueva Ecija',        @u_admin),
  ('15-00366','Valdez',    'Rochel Ann',      'Carmona',   @c_bsit, 4, '0917-555-0102', 'rvaldez@school.edu.ph',    '12 Mabini St., Brgy. Bagong Sikat, Cabanatuan City',    @u_admin),
  ('15-00264','Tareno',    'Mar Angelo',      'Lumba',     @c_bsit, 4, '0917-555-0103', 'mtareno@school.edu.ph',    'Brgy. Sumacab Este, Cabanatuan City, Nueva Ecija',      @u_admin),
  ('15-00088','Abuel',     'Justin Roy',      'Anel',      @c_bsit, 4, '0917-555-0104', 'jabuel@school.edu.ph',     '45 Rizal Ave., Brgy. Kapitan Pepe, Cabanatuan City',    @u_admin),
  ('14-00090','Guevarra',  'Patrick',         'Morlega',   @c_bsit, 4, '0917-555-0105', 'pguevarra@school.edu.ph',  'Brgy. Aduas Norte, Cabanatuan City, Nueva Ecija',       @u_admin),
  ('15-00270','Taneo',     'Christan Oliver', 'Gan',       @c_bsit, 4, '0917-555-0106', 'ctaneo@school.edu.ph',     '7 Del Pilar St., Brgy. Sangitan, Cabanatuan City',      @u_admin),
  ('15-00323','Bernardo',  'Bruce Byron',     'Pascua',    @c_bsit, 4, '0917-555-0107', 'bbernardo@school.edu.ph',  'Brgy. Bantug, Cabanatuan City, Nueva Ecija',            @u_admin),
  ('15-00401','Cruz',      'Maria Anna',      'Santos',    @c_bsit, 4, '0917-555-0108', 'mcruz@school.edu.ph',      '88 Burgos St., Brgy. Dicarma, Cabanatuan City',         @u_admin),
  ('15-00402','Dela Cruz', 'John Mark',       'Reyes',     @c_bsit, 4, '0917-555-0109', 'jdelacruz@school.edu.ph',  'Brgy. H. Concepcion, Cabanatuan City, Nueva Ecija',     @u_admin),
  ('15-00403','Mendoza',   'Anna Marie',      'Lopez',     @c_bsit, 4, '0917-555-0110', 'amendoza@school.edu.ph',   '3 Bonifacio St., Brgy. Lourdes, Cabanatuan City',       @u_admin),
  ('15-00404','Garcia',    'Paulo Miguel',    'Cruz',      @c_bsit, 4, '0917-555-0111', 'pgarcia@school.edu.ph',    'Brgy. Mabini Homesite, Cabanatuan City, Nueva Ecija',   @u_admin),
  ('15-00405','Ramos',     'Ella Mae',        'Torres',    @c_bsit, 4, '0917-555-0112', 'eramos@school.edu.ph',     '21 Luna St., Brgy. Sanciangco, Cabanatuan City',        @u_admin),
  ('15-00406','Villanueva','Mark Anthony',    'Diaz',      @c_bsit, 4, '0917-555-0113', 'mvillanueva@school.edu.ph','Brgy. Valle Cruz, Cabanatuan City, Nueva Ecija',        @u_admin),
  ('15-00407','Castillo',  'Sofia Bianca',    'Rivera',    @c_bsit, 4, '0917-555-0114', 'scastillo@school.edu.ph',  '9 Gomez St., Brgy. Padre Burgos, Cabanatuan City',      @u_admin),
  ('15-00408','Aquino',    'Gabriel Luis',    'Manalo',    @c_bsit, 4, '0917-555-0115', 'gaquino@school.edu.ph',    'Brgy. Caalibangbangan, Cabanatuan City, Nueva Ecija',   @u_admin),
  ('15-00409','Santos',    'Hannah Grace',    'Fernandez', @c_bsit, 4, '0917-555-0116', 'hsantos@school.edu.ph',    '14 Zamora St., Brgy. Kalikid Sur, Cabanatuan City',     @u_admin),
  ('15-00410','Reyes',     'Carlo Miguel',    'Bautista',  @c_bsit, 4, '0917-555-0117', 'creyes@school.edu.ph',     'Brgy. Magsaysay Norte, Cabanatuan City, Nueva Ecija',   @u_admin),
  ('15-00411','Lopez',     'Bianca Camille',  'Castro',    @c_bsit, 4, '0917-555-0118', 'blopez@school.edu.ph',     '30 Tinio St., Brgy. Sangitan East, Cabanatuan City',    @u_admin),
  ('15-00412','Gonzales',  'Rafael Jose',     'Ramirez',   @c_bsit, 4, '0917-555-0119', 'rgonzales@school.edu.ph',  'Brgy. Pamaldan, Cabanatuan City, Nueva Ecija',          @u_admin),
  ('15-00413','Tan',       'Kimberly Anne',   'Chua',      @c_bsit, 4, '0917-555-0120', 'ktan@school.edu.ph',       '5 Sanciangco St., Brgy. Cinco-Cinco, Cabanatuan City',  @u_admin),
  ('15-00140','Fabroa',    'John Canile',     'Antiquera', @c_bsit, 4, '0917-555-0121', 'jfabroa@school.edu.ph',    'Brgy. Bakod Bayan, Cabanatuan City, Nueva Ecija',       @u_admin);


-- ---------------------------------------------------------------------
-- Enrolment. One clearance header per student per term, then five
-- PENDING office rows underneath each -- the same shape
-- sp_enroll_student_clearance() produces, done set-based so the seed is
-- fast and deterministic.
-- ---------------------------------------------------------------------
SET @st_cleared     := (SELECT status_id FROM clearance_statuses WHERE code='CLEARED');
SET @st_pending     := (SELECT status_id FROM clearance_statuses WHERE code='PENDING');
SET @st_not_cleared := (SELECT status_id FROM clearance_statuses WHERE code='NOT_CLEARED');

INSERT INTO clearances (student_id, term_id, overall_status_id, created_at)
SELECT s.student_id, @term_cur, @st_pending, '2026-08-25 08:00:00'
  FROM students s
 WHERE s.student_no <> '15-00140';

INSERT INTO clearances (student_id, term_id, overall_status_id, created_at)
SELECT s.student_id, @term_prev, @st_pending, '2026-05-04 08:00:00'
  FROM students s
 WHERE s.student_no = '15-00140';

INSERT INTO clearance_signoffs (clearance_id, office_id, status_id)
SELECT c.clearance_id, d.office_id, @st_pending
  FROM clearances c
 CROSS JOIN offices d;


-- ---------------------------------------------------------------------
-- Sign every current-term office row off as CLEARED first, then
-- punch the eight holes that produce the mockup's badges. Signatory and
-- date per office come from the mockup's deptData array.
--
-- signed_at is "when the office acted", not "when it cleared" -- the
-- mockup shows the Bursar's row carrying Cashier / 2026-08-30 even
-- though that row is not cleared, and that is the honest reading: some-
-- body recorded the decision on that date.
-- ---------------------------------------------------------------------
UPDATE clearance_signoffs cd
  JOIN clearances  c ON c.clearance_id  = cd.clearance_id
  JOIN offices d ON d.office_id = cd.office_id
   SET cd.status_id = @st_cleared,
       cd.signed_by_user_id = CASE d.code
                                WHEN 'DEAN' THEN @u_dean
                                WHEN 'REG'  THEN @u_registrar
                                WHEN 'BUR'  THEN @u_cashier
                                WHEN 'LIB'  THEN @u_librarian
                                ELSE             @u_osa
                              END,
       cd.signed_at = CASE d.code
                          WHEN 'DEAN' THEN '2026-08-30 09:05:00'
                          WHEN 'REG'  THEN '2026-08-29 10:20:00'
                          WHEN 'BUR'  THEN '2026-08-30 08:45:00'
                          WHEN 'LIB'  THEN '2026-08-28 14:10:00'
                          ELSE             '2026-08-28 11:30:00'
                        END
 WHERE c.term_id = @term_cur;


-- Fabroa's archived term: fully cleared, dated inside that term's window
-- (Jan-May 2026) rather than in August, so the row is chronologically
-- possible. His Dean's Office date is the one his log entry refers to.
UPDATE clearance_signoffs cd
  JOIN clearances  c ON c.clearance_id  = cd.clearance_id
  JOIN offices d ON d.office_id = cd.office_id
   SET cd.status_id = @st_cleared,
       cd.signed_by_user_id = CASE d.code
                                WHEN 'DEAN' THEN @u_dean
                                WHEN 'REG'  THEN @u_registrar
                                WHEN 'BUR'  THEN @u_cashier
                                WHEN 'LIB'  THEN @u_librarian
                                ELSE             @u_osa
                              END,
       cd.signed_at = CASE d.code
                          WHEN 'DEAN' THEN '2026-05-28 15:40:00'
                          WHEN 'REG'  THEN '2026-05-26 09:15:00'
                          WHEN 'BUR'  THEN '2026-05-27 10:05:00'
                          WHEN 'LIB'  THEN '2026-05-25 13:30:00'
                          ELSE             '2026-05-25 08:50:00'
                        END
 WHERE c.term_id = @term_prev;


-- ---------------------------------------------------------------------
-- The eight exceptions. Five PENDING and three NOT CLEARED, one
-- office each, chosen so every computed overall status matches the
-- badge the mockup renders, and so the three students named in the
-- activity log fail in the office their log entry names.
--
-- Valdez (15-00366) is the mockup's one internal contradiction: her grid
-- badge says Pending, her Bursar's row renders Not Cleared, and her
-- panel banner reads "4 of 5 cleared". Seeding Bursar's as PENDING makes
-- the badge, the dashboard totals and the detail table agree. Change
-- 'PENDING' to 'NOT_CLEARED' below if you want it the other way -- the
-- dashboard then reads 12 / 4 / 4 instead of 12 / 5 / 3.
-- ---------------------------------------------------------------------
UPDATE clearance_signoffs cd
  JOIN clearances      c  ON c.clearance_id  = cd.clearance_id
  JOIN students        s  ON s.student_id    = c.student_id
  JOIN offices     d  ON d.office_id = cd.office_id
  JOIN (
              SELECT '15-00366' AS student_no, 'BUR' AS office_code, 'PENDING' AS status_code,
                     'Outstanding balance of ₱1,500.00 for miscellaneous fees. Clearance will be granted upon full payment.' AS remarks
    UNION ALL SELECT '14-00090', 'LIB', 'PENDING',
                     'Unreturned book: Database System Concepts (2 copies). Return or settle the replacement fee.'
    UNION ALL SELECT '15-00410', 'REG', 'PENDING',
                     'Form 137 not yet on file. Kindly submit to the Registrar''s Office.'
    UNION ALL SELECT '15-00411', 'OSA', 'PENDING',
                     'Community service hours incomplete (4 of 8 rendered).'
    UNION ALL SELECT '15-00412', 'BUR', 'PENDING',
                     'Outstanding balance of ₱750.00 for laboratory fees.'
    UNION ALL SELECT '15-00264', 'BUR', 'NOT_CLEARED',
                     'Unsettled tuition balance of ₱8,250.00. Clearance withheld until fully paid.'
    UNION ALL SELECT '15-00323', 'REG', 'NOT_CLEARED',
                     'Incomplete academic records. Clearance withheld pending submission of missing documents.'
    UNION ALL SELECT '15-00413', 'LIB', 'NOT_CLEARED',
                     'Lost library material not yet replaced. Clearance withheld.'
       ) x ON x.student_no = s.student_no AND x.office_code = d.code
  JOIN clearance_statuses cs ON cs.code = x.status_code
   SET cd.status_id = cs.status_id,
       cd.remarks   = x.remarks
 WHERE c.term_id = @term_cur;


-- ---------------------------------------------------------------------
-- Roll the office rows up into each header. This is the same rule
-- sp_recompute_overall() applies, expressed set-based for all 21 headers
-- at once: any NOT_CLEARED wins, else any PENDING, else CLEARED.
-- ---------------------------------------------------------------------
UPDATE clearances c
  JOIN (
    SELECT cd.clearance_id,
           SUM(cs.code = 'NOT_CLEARED') AS n_not_cleared,
           SUM(cs.code = 'PENDING')     AS n_pending
      FROM clearance_signoffs cd
      JOIN clearance_statuses cs ON cs.status_id = cd.status_id
     GROUP BY cd.clearance_id
       ) t ON t.clearance_id = c.clearance_id
   SET c.overall_status_id = CASE WHEN t.n_not_cleared > 0 THEN @st_not_cleared
                                  WHEN t.n_pending     > 0 THEN @st_pending
                                  ELSE                          @st_cleared
                             END;

-- A fully cleared clearance completed on the day its last office signed.
UPDATE clearances c
   SET c.date_completed = (SELECT MAX(cd.signed_at)
                             FROM clearance_signoffs cd
                            WHERE cd.clearance_id = c.clearance_id)
 WHERE c.overall_status_id = @st_cleared;

UPDATE clearance_signoffs
   SET updated_at = signed_at
 WHERE signed_at IS NOT NULL;

-- The mockup's Student Remarks box, verbatim.
UPDATE clearances c
  JOIN students s ON s.student_id = c.student_id
   SET c.remarks = 'Bursar''s Office: Outstanding balance of ₱1,500.00 for miscellaneous fees. Clearance will be granted upon full payment.'
 WHERE s.student_no = '15-00366' AND c.term_id = @term_cur;


-- ---------------------------------------------------------------------
-- Handy id variables for the activity log below.
-- ---------------------------------------------------------------------
SET @d_dean := (SELECT office_id FROM offices WHERE code='DEAN');
SET @d_reg  := (SELECT office_id FROM offices WHERE code='REG');
SET @d_bur  := (SELECT office_id FROM offices WHERE code='BUR');
SET @d_lib  := (SELECT office_id FROM offices WHERE code='LIB');
SET @d_osa  := (SELECT office_id FROM offices WHERE code='OSA');

SET @a_added       := (SELECT action_id FROM log_actions WHERE code='ADDED');
SET @a_cleared     := (SELECT action_id FROM log_actions WHERE code='CLEARED');
SET @a_pending     := (SELECT action_id FROM log_actions WHERE code='PENDING');
SET @a_not_cleared := (SELECT action_id FROM log_actions WHERE code='NOT_CLEARED');

-- Four office rows are re-dated so signed_at agrees with the
-- timestamp on the matching log entry. Without this the log would claim
-- the Library cleared Abuel on the 30th while his row said the 28th.
UPDATE clearance_signoffs cd
  JOIN clearances c ON c.clearance_id = cd.clearance_id
  JOIN students   s ON s.student_id   = c.student_id
   SET cd.signed_at = CASE
         WHEN s.student_no = '13-00333' AND cd.office_id = @d_dean THEN '2026-08-30 09:15:00'
         WHEN s.student_no = '15-00366' AND cd.office_id = @d_bur  THEN '2026-08-30 09:10:00'
         WHEN s.student_no = '15-00088' AND cd.office_id = @d_lib  THEN '2026-08-30 08:45:00'
         WHEN s.student_no = '15-00323' AND cd.office_id = @d_reg  THEN '2026-08-29 15:45:00'
         ELSE cd.signed_at
       END,
       cd.updated_at = cd.signed_at
 WHERE c.term_id = @term_cur;


-- Re-derive completion dates now that four rows have moved.
UPDATE clearances c
   SET c.date_completed = (SELECT MAX(cd.signed_at)
                             FROM clearance_signoffs cd
                            WHERE cd.clearance_id = c.clearance_id)
 WHERE c.overall_status_id = @st_cleared;


-- ---------------------------------------------------------------------
-- Activity log -- the mockup's six rows, in the same order.
--
-- description is phrased exactly the way sp_set_office_clearance()
-- phrases it ("<Office>: <STATUS>[ - remarks]"), so seeded history
-- and history the app generates are indistinguishable.
--
-- Two departures, both forced by decisions made above:
--   * Valdez's row is PENDING, not NOT CLEARED, because her Bursar's row
--     is seeded PENDING. Amber instead of red in the log filter.
--   * Fabroa's row moves from 2026-08-29 16:20 to 2026-05-25 08:50, the
--     date OSA actually signed him off in his (archived) term. The
--     mockup's timestamp put a 2nd-Semester event in August.
-- ---------------------------------------------------------------------
-- trg_students_after_insert already logged an ADDED row for each of the
-- 21 students above. That is correct behaviour, but it is not the history
-- the mockup shows, so clear it and seed the six rows deliberately.
DELETE FROM activity_logs;

INSERT INTO activity_logs (logged_at, user_id, action_id, student_id, office_id, description) VALUES
  ('2026-08-30 09:15:00', @u_dean,      @a_cleared,     (SELECT student_id FROM students WHERE student_no='13-00333'), @d_dean, 'Dean''s Office: CLEARED'),
  ('2026-08-30 09:10:00', @u_cashier,   @a_pending,     (SELECT student_id FROM students WHERE student_no='15-00366'), @d_bur,  'Bursar''s Office: PENDING - Outstanding balance of ₱1,500.00 for miscellaneous fees.'),
  ('2026-08-30 08:45:00', @u_librarian, @a_cleared,     (SELECT student_id FROM students WHERE student_no='15-00088'), @d_lib,  'Library: CLEARED'),
  ('2026-08-30 08:30:00', @u_admin,     @a_added,       (SELECT student_id FROM students WHERE student_no='15-00270'), NULL,    'Student added: Taneo, Christan Oliver Gan (15-00270)'),
  ('2026-05-25 08:50:00', @u_osa,       @a_cleared,     (SELECT student_id FROM students WHERE student_no='15-00140'), @d_osa,  'OSA: CLEARED'),
  ('2026-08-29 15:45:00', @u_registrar, @a_not_cleared, (SELECT student_id FROM students WHERE student_no='15-00323'), @d_reg,  'Registrar''s Office: NOT_CLEARED - Incomplete academic records.');


-- ---------------------------------------------------------------------
-- One sample reminder, so the Logs/reminder screens are not empty.
--
-- A row here means "a reminder was issued". Whether anything was actually
-- transmitted depends on the gateway: SMS goes out through the Android
-- phone when ACCESS_SETUP.md has been followed, e-mail never sends, and
-- reminders.notes records which of those happened for every row.
-- ---------------------------------------------------------------------
INSERT INTO reminders
  (student_id, office_id, template_id, channel_id, recipient, sent_at, sent_by_user_id, notes)
SELECT s.student_id, @d_bur,
       (SELECT template_id FROM reminder_templates WHERE code='BALANCE'),
       (SELECT channel_id  FROM reminder_channels  WHERE code='SMS'),
       s.mobile_no, '2026-08-30 09:12:00', @u_cashier,
       'Recorded only - seeded history entry.'
  FROM students s
 WHERE s.student_no = '15-00366';

-- ---------------------------------------------------------------------
-- Finally, re-open the current term. Everything above ran with both
-- terms flagged 'N' so trg_students_after_insert stayed out of the way;
-- from this point a new student inserted through Access auto-enrols into
-- 1st Semester 2026-2027 and gets five PENDING office rows.
--
-- Deliberately the 1st-semester term: that is where the twenty demo
-- students above sit, because that is the term the mockup draws. The
-- operating system runs on the 2nd-semester term instead (clearance is
-- graduating business -- see 04_seed_data.sql); to put it back after a
-- demo, call sp_set_current_term with the 2nd-semester term id.
-- ---------------------------------------------------------------------
CALL sp_set_current_term(@term_cur);


-- ---------------------------------------------------------------------
-- Sanity checks. Expected: 20 / 12 / 5 / 3 for the current term, which
-- is what the mockup's stat tiles and grid footer show.
--
--   SELECT * FROM vw_dashboard_counts;
--   SELECT * FROM vw_office_progress;
--   SELECT student_no, full_name, overall_status_name FROM vw_clearance_by_office
--    WHERE office_code = 'DEAN' AND is_current = 'Y' ORDER BY student_no;
--   SELECT * FROM vw_activity_logs ORDER BY logged_at DESC;
-- ---------------------------------------------------------------------
