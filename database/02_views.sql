-- =====================================================================
-- 02_views.sql  --  read-only display views for the Access front-end
-- Run after 01_schema.sql.
--
-- The Access build exposes these as PASS-THROUGH queries, not as linked
-- tables. A linked view has no unique index, so Access would pop the
-- "Select Unique Record Identifier" dialog on every link -- which stalls an
-- automated build. Pass-through queries never prompt and are read-only,
-- which is exactly what a display grid needs. Writes go to the linked base
-- tables and to sp_set_office_clearance() instead.
-- =====================================================================

USE clearance_db;


-- ---------------------------------------------------------------------
-- vw_students -- assembles the "Last, First Middle" display name the
-- mockup shows, plus the course/college a student belongs to.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_students AS
SELECT
    s.student_id,
    s.student_no,
    CONCAT(
        s.last_name, ', ', s.first_name,
        IF(s.middle_name IS NULL OR s.middle_name = '', '', CONCAT(' ', s.middle_name))
    )                                            AS full_name,
    s.last_name,
    s.first_name,
    s.middle_name,
    s.year_level,
    CONCAT(s.year_level,
           CASE s.year_level WHEN 1 THEN 'st' WHEN 2 THEN 'nd' WHEN 3 THEN 'rd' ELSE 'th' END
    )                                            AS year_label,
    s.gender,
    s.nationality,
    s.birth_date,
    TIMESTAMPDIFF(YEAR, s.birth_date, CURDATE())  AS age,
    s.guardian_name,
    c.course_id,
    c.code                                       AS course_code,
    c.name                                       AS course_name,
    col.college_id,
    col.code                                     AS college_code,
    col.name                                     AS college_name,
    s.mobile_no,
    s.email,
    s.address,
    s.remarks,
    s.is_active,
    s.created_at,
    s.updated_at
FROM students  s
JOIN courses   c   ON c.course_id   = s.course_id
JOIN colleges  col ON col.college_id = c.college_id;


-- ---------------------------------------------------------------------
-- vw_clearance_by_office -- the Clearance Processing grid.
-- One row per student + term + clearing office. Carries BOTH that
-- office's own status (what its buttons change) and the student's overall
-- status, so the grid can show them as separate columns. frmClearance
-- filters this to the logged-in user's office_id.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_clearance_by_office AS
SELECT
    cd.signoff_id,
    cl.clearance_id,
    t.term_id,
    t.school_year,
    sem.name                AS semester_name,
    t.is_current,
    vs.student_id,
    vs.student_no,
    vs.full_name,
    vs.year_label,
    vs.course_code,
    vs.mobile_no,
    vs.email,
    d.office_id,
    d.code                  AS office_code,
    d.name                  AS office_name,
    d.sort_order            AS office_sort,
    ds.status_id            AS office_status_id,
    ds.code                 AS office_status_code,
    ds.name                 AS office_status_name,
    ds.badge_class          AS office_badge,
    os.status_id            AS overall_status_id,
    os.code                 AS overall_status_code,
    os.name                 AS overall_status_name,
    os.badge_class          AS overall_badge,
    cd.signed_by_user_id,
    u.full_name             AS signatory_name,
    cd.signed_at,
    cd.remarks              AS office_remarks,
    cl.remarks              AS student_remarks,
    cl.due_at,
    DATEDIFF(cl.due_at, CURDATE())                              AS days_left,
    (cl.due_at IS NOT NULL AND cl.due_at < NOW())               AS is_overdue
FROM clearance_signoffs  cd
JOIN clearances         cl  ON cl.clearance_id  = cd.clearance_id
JOIN terms              t   ON t.term_id        = cl.term_id
JOIN semesters          sem ON sem.semester_id  = t.semester_id
JOIN vw_students        vs  ON vs.student_id    = cl.student_id
JOIN offices        d   ON d.office_id  = cd.office_id
JOIN clearance_statuses   ds  ON ds.status_id     = cd.status_id
JOIN clearance_statuses   os  ON os.status_id     = cl.overall_status_id
LEFT JOIN users         u   ON u.user_id        = cd.signed_by_user_id;


-- ---------------------------------------------------------------------
-- vw_clearance_header -- one row per student + term. Record source for
-- the certificate report's header and for the Clearance Details panel.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_clearance_header AS
SELECT
    cl.clearance_id,
    cl.term_id,
    t.school_year,
    sem.name                AS semester_name,
    t.is_current,
    vs.student_id,
    vs.student_no,
    vs.full_name,
    vs.year_label,
    vs.course_code,
    vs.course_name,
    vs.college_code,
    vs.mobile_no,
    vs.email,
    vs.address,
    os.code                 AS overall_status_code,
    os.name                 AS overall_status_name,
    os.badge_class          AS overall_badge,
    cl.remarks              AS student_remarks,
    cl.started_at,
    cl.due_at,
    DATEDIFF(cl.due_at, CURDATE())                              AS days_left,
    (cl.due_at IS NOT NULL AND cl.due_at < NOW())               AS is_overdue,
    cl.date_completed,
    (SELECT COUNT(*) FROM clearance_signoffs x
      WHERE x.clearance_id = cl.clearance_id)                    AS office_total,
    (SELECT COUNT(*) FROM clearance_signoffs x
       JOIN clearance_statuses y ON y.status_id = x.status_id
      WHERE x.clearance_id = cl.clearance_id
        AND y.code = 'CLEARED')                                  AS office_cleared
FROM clearances       cl
JOIN terms            t   ON t.term_id       = cl.term_id
JOIN semesters        sem ON sem.semester_id = t.semester_id
JOIN vw_students      vs  ON vs.student_id   = cl.student_id
JOIN clearance_statuses os  ON os.status_id    = cl.overall_status_id;


-- ---------------------------------------------------------------------
-- vw_office_signoffs -- the certificate's office table, and the one row
-- per office the student's own page is built from.
-- office_sort doubles as the "#" column in the mockup.
-- location and details travel with the row so the student is told where
-- the desk is and what it handles, not just that it has not signed.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_office_signoffs AS
SELECT
    cd.signoff_id,
    cl.clearance_id,
    cl.term_id,
    cl.student_id,
    s.student_no,
    d.sort_order            AS row_no,
    d.office_id,
    d.code                  AS office_code,
    d.name                  AS office_name,
    d.location              AS office_location,
    d.details               AS office_details,
    cs.code                 AS status_code,
    cs.name                 AS status_name,
    cs.badge_class          AS badge_class,
    u.full_name             AS signatory_name,
    cd.signed_at,
    cd.remarks
FROM clearance_signoffs  cd
JOIN clearances         cl ON cl.clearance_id = cd.clearance_id
JOIN students           s  ON s.student_id    = cl.student_id
JOIN offices        d  ON d.office_id  = cd.office_id
JOIN clearance_statuses   cs ON cs.status_id     = cd.status_id
LEFT JOIN users         u  ON u.user_id        = cd.signed_by_user_id;


-- ---------------------------------------------------------------------
-- vw_dashboard_counts -- the six stat tiles, per term.
-- pending_count and in_progress_count are separate on purpose: a student
-- held up for a stated reason (a book still out) is not the same as one no
-- office has looked at yet, and the tiles would otherwise hide the first
-- group entirely.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_dashboard_counts AS
SELECT
    t.term_id,
    t.school_year,
    sem.name                                        AS semester_name,
    t.is_current,
    COUNT(*)                                        AS total_students,
    SUM(cs.code = 'CLEARED')                        AS cleared_count,
    SUM(cs.code = 'IN_PROGRESS')                    AS in_progress_count,
    SUM(cs.code = 'PENDING')                        AS pending_count,
    SUM(cs.code = 'NOT_CLEARED')                    AS not_cleared_count,
    SUM(cs.code <> 'CLEARED' AND cl.due_at IS NOT NULL
        AND cl.due_at < NOW())                      AS overdue_count
FROM clearances       cl
JOIN terms            t   ON t.term_id       = cl.term_id
JOIN semesters        sem ON sem.semester_id = t.semester_id
JOIN clearance_statuses cs  ON cs.status_id    = cl.overall_status_id
GROUP BY t.term_id, t.school_year, sem.name, t.is_current;


-- ---------------------------------------------------------------------
-- vw_office_progress -- the dashboard's office cards.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_office_progress AS
SELECT
    cl.term_id,
    d.office_id,
    d.code                       AS office_code,
    d.name                       AS office_name,
    d.sort_order,
    d.is_active,
    COUNT(*)                     AS total_students,
    SUM(cs.code = 'CLEARED')     AS cleared_count,
    SUM(cs.code = 'IN_PROGRESS') AS in_progress_count,
    SUM(cs.code = 'PENDING')     AS pending_count,
    SUM(cs.code = 'NOT_CLEARED') AS not_cleared_count
FROM clearance_signoffs  cd
JOIN clearances         cl ON cl.clearance_id = cd.clearance_id
JOIN offices        d  ON d.office_id  = cd.office_id
JOIN clearance_statuses   cs ON cs.status_id     = cd.status_id
GROUP BY cl.term_id, d.office_id, d.code, d.name, d.sort_order, d.is_active;


-- ---------------------------------------------------------------------
-- vw_graduation_status -- who is graduating, and who is not.
-- One row per student + term, the shape the student card and the printed
-- slip both read: the overall status, how many offices have signed, how many
-- refused, where the three-week deadline stands, and a plain yes/no for
-- "may graduate". A refusal or an unsigned office keeps is_graduating at 0.
-- ---------------------------------------------------------------------
CREATE OR REPLACE VIEW vw_graduation_status AS
SELECT
    cl.clearance_id,
    cl.term_id,
    s.student_id,
    s.student_no,
    CONCAT(s.last_name, ', ', s.first_name,
           IF(s.middle_name IS NULL OR s.middle_name = '', '',
              CONCAT(' ', s.middle_name)))                              AS full_name,
    c.code                                                              AS course_code,
    os.code                                                             AS overall_status_code,
    os.name                                                             AS overall_status_name,
    os.badge_class                                                      AS overall_badge,
    cl.started_at,
    cl.due_at,
    DATEDIFF(cl.due_at, CURDATE())                                      AS days_left,
    (cl.due_at IS NOT NULL AND cl.due_at < NOW())                       AS is_overdue,
    cl.date_completed,
    (SELECT COUNT(*) FROM clearance_signoffs x
      WHERE x.clearance_id = cl.clearance_id)                           AS office_total,
    (SELECT COUNT(*) FROM clearance_signoffs x
       JOIN clearance_statuses y ON y.status_id = x.status_id
      WHERE x.clearance_id = cl.clearance_id
        AND y.code = 'CLEARED')                                         AS office_cleared,
    (SELECT COUNT(*) FROM clearance_signoffs x
       JOIN clearance_statuses y ON y.status_id = x.status_id
      WHERE x.clearance_id = cl.clearance_id
        AND y.code = 'NOT_CLEARED')                                     AS office_refused,
    (os.code = 'CLEARED')                                               AS is_graduating
FROM clearances       cl
JOIN students         s  ON s.student_id  = cl.student_id
JOIN courses          c  ON c.course_id   = s.course_id
JOIN clearance_statuses os ON os.status_id = cl.overall_status_id;


CREATE OR REPLACE VIEW vw_activity_logs AS
SELECT
    l.log_id,
    l.logged_at,
    la.code           AS action_code,
    la.name           AS action_name,
    la.badge_class,
    l.user_id,
    u.username,
    u.full_name       AS user_name,
    l.student_id,
    vs.student_no,
    vs.full_name      AS student_name,
    l.office_id,
    d.name            AS office_name,
    l.description
FROM activity_logs l
JOIN log_actions    la ON la.action_id     = l.action_id
LEFT JOIN users     u  ON u.user_id        = l.user_id
LEFT JOIN vw_students vs ON vs.student_id  = l.student_id
LEFT JOIN offices d  ON d.office_id = l.office_id;


-- =====================================================================
-- Done. 7 views.
-- Next: 03_routines.sql
-- =====================================================================
