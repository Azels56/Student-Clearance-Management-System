-- =====================================================================
-- Twenty sample students, added through the same door the app uses.
--
-- These are inserted into students and nothing else: the enrolment
-- trigger does the rest, exactly as it does when a student is typed into
-- the Students page. Each one gets a clearance for the current term,
-- five office rows at In progress, and a sign-in account whose username
-- is the student number and whose password is their last name.
--
-- Written as INSERT ... SELECT over a UNION ALL list rather than twenty
-- VALUES rows so the course is named by its CODE -- 'BSIT', not a number
-- nobody can read -- and so the list can be checked at a glance.
-- =====================================================================
USE clearance_db;

INSERT INTO students (student_no, last_name, first_name, middle_name, year_level, gender, course_id)
SELECT x.no, x.ln, x.fn, x.mn, 4, x.sex, (SELECT course_id FROM courses WHERE code = x.cr)
FROM (
    SELECT '24-10001' AS no, 'Dela Cruz'  AS ln, 'Juan'         AS fn, 'Mateo'     AS mn, 'BSIT' AS cr, 'Male'   AS sex
    UNION ALL SELECT '24-10002', 'Santos',     'Marco',       'Rafael',    'BSIT', 'Male'
    UNION ALL SELECT '24-10003', 'Reyes',      'Carlo',       'Miguel',    'BSCS', 'Male'
    UNION ALL SELECT '24-10004', 'Garcia',     'Adrian',      'Lucas',     'BSIT', 'Male'
    UNION ALL SELECT '24-10005', 'Mendoza',    'Liza',        'Marie',     'BSIS', 'Female'
    UNION ALL SELECT '24-10006', 'Bautista',   'Paolo',       'Daniel',    'BSIT', 'Male'
    UNION ALL SELECT '24-10007', 'Torres',     'Clara',       'Mae',       'BSCS', 'Female'
    UNION ALL SELECT '24-10008', 'Ramos',      'Elena',       'Lourdes',   'BSIS', 'Female'
    UNION ALL SELECT '24-10009', 'Castro',     'Kenneth',     'James',     'BSIT', 'Male'
    UNION ALL SELECT '24-10010', 'Navarro',    'Patricia',    'Ann',       'BSIS', 'Female'
    UNION ALL SELECT '24-10011', 'Aquino',     'Gabriel',     'Luis',      'BSIT', 'Male'
    UNION ALL SELECT '24-10012', 'Flores',     'Hannah',      'Grace',     'BSCS', 'Female'
    UNION ALL SELECT '24-10013', 'Villanueva', 'Roberto',     'Jose',      'BSIT', 'Male'
    UNION ALL SELECT '24-10014', 'Castillo',   'Sofia',       'Bianca',    'BSIS', 'Female'
    UNION ALL SELECT '24-10015', 'Fernandez',  'Neil',        'Bryan',     'BSIT', 'Male'
    UNION ALL SELECT '24-10016', 'Soriano',    'Aiza',        'Claire',    'BSCS', 'Female'
    UNION ALL SELECT '24-10017', 'Pascual',    'Edward',      'Jason',     'BSIT', 'Male'
    UNION ALL SELECT '24-10018', 'Rivera',     'Melody',      'Joy',       'BSIS', 'Female'
    UNION ALL SELECT '24-10019', 'Salazar',    'Erwin',       'Paul',      'BSIT', 'Male'
    UNION ALL SELECT '24-10020', 'Rosales',    'Trisha',      'Kaye',      'BSCS', 'Female'
) x;

-- ---------------------------------------------------------------------
-- Placeholder mobile numbers for testing the SMS reminder workflow.
-- ---------------------------------------------------------------------
UPDATE students
   SET mobile_no = CONCAT('0917-555-', RIGHT(student_no, 4))
 WHERE student_no LIKE '24-100%'
   AND (mobile_no IS NULL OR mobile_no = '');