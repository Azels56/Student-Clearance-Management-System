-- =====================================================================
-- Student Clearance Processing and Requirements Tracking System
-- 01_schema.sql  --  database, tables, keys, indexes, constraints
-- Target: MySQL 8.0 (InnoDB, utf8mb4)
--
-- Run order: 99_reset.sql (optional) -> 01 -> 02 -> 03 -> 04 -> 05
--
-- Access/ODBC compatibility rules observed throughout:
--   * every table has an INT UNSIGNED AUTO_INCREMENT primary key
--     (a linked table without a unique index is READ-ONLY in Access)
--   * no BIGINT            -> Access renders BIGINT columns as #Deleted
--   * no BIT / TINYINT(1)  -> the connector maps those to BOOL erratically;
--                             yes/no flags are CHAR(1) 'Y'/'N' instead
--   * no ON UPDATE CURRENT_TIMESTAMP -> causes Access write conflicts
--   * VARCHAR, not TEXT, for remarks -> stays editable in datasheet grids
-- =====================================================================

CREATE DATABASE IF NOT EXISTS clearance_db
  CHARACTER SET utf8mb4
  COLLATE utf8mb4_0900_ai_ci;

USE clearance_db;

SET NAMES utf8mb4;
SET FOREIGN_KEY_CHECKS = 1;


-- =====================================================================
-- SECTION 1 -- LOOKUP TABLES
-- =====================================================================

-- Academic colleges (the "Office" combo on the Add Student form).
CREATE TABLE colleges (
  college_id  INT UNSIGNED NOT NULL AUTO_INCREMENT,
  code        VARCHAR(10)  NOT NULL,
  name        VARCHAR(100) NOT NULL,
  is_active   CHAR(1)      NOT NULL DEFAULT 'Y',
  PRIMARY KEY (college_id),
  UNIQUE KEY uq_colleges_code (code),
  CONSTRAINT chk_colleges_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Degree programmes, each belonging to one college.
CREATE TABLE courses (
  course_id   INT UNSIGNED NOT NULL AUTO_INCREMENT,
  college_id  INT UNSIGNED NOT NULL,
  code        VARCHAR(20)  NOT NULL,
  name        VARCHAR(100) NOT NULL,
  is_active   CHAR(1)      NOT NULL DEFAULT 'Y',
  PRIMARY KEY (course_id),
  UNIQUE KEY uq_courses_code (code),
  KEY ix_courses_college (college_id),
  CONSTRAINT fk_courses_college
    FOREIGN KEY (college_id) REFERENCES colleges (college_id),
  CONSTRAINT chk_courses_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Clearing offices that must sign a clearance.
CREATE TABLE offices (
  office_id INT UNSIGNED      NOT NULL AUTO_INCREMENT,
  code          VARCHAR(10)       NOT NULL,
  name          VARCHAR(60)       NOT NULL,
  location      VARCHAR(120)      NULL COMMENT 'the words: "SCS Building, 2nd floor"',
  details       VARCHAR(255)      NULL COMMENT 'what the desk handles, opening hours, anything useful',
  image_path    VARCHAR(255)      NULL COMMENT 'picture of where it is, relative to the front-end: office-maps\\DEAN.png',
  sort_order    SMALLINT UNSIGNED NOT NULL DEFAULT 0,
  is_active     CHAR(1)           NOT NULL DEFAULT 'Y',
  PRIMARY KEY (office_id),
  UNIQUE KEY uq_offices_code (code),
  KEY ix_offices_sort (sort_order),
  CONSTRAINT chk_offices_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Application roles. can_manage_students drives the Add Student button,
-- the same rule switchOffice() applies in the HTML mockup. STUDENT is the
-- odd one out: it is not an office that signs, it is the student the
-- clearance belongs to, and it sees only their own rows.
CREATE TABLE roles (
  role_id             INT UNSIGNED NOT NULL AUTO_INCREMENT,
  code                VARCHAR(20)  NOT NULL,
  name                VARCHAR(50)  NOT NULL,
  can_manage_students CHAR(1)      NOT NULL DEFAULT 'N',
  PRIMARY KEY (role_id),
  UNIQUE KEY uq_roles_code (code),
  CONSTRAINT chk_roles_can_manage CHECK (can_manage_students IN ('Y','N'))
) ENGINE=InnoDB;

CREATE TABLE semesters (
  semester_id INT UNSIGNED      NOT NULL AUTO_INCREMENT,
  code        VARCHAR(10)       NOT NULL,
  name        VARCHAR(30)       NOT NULL,
  sort_order  SMALLINT UNSIGNED NOT NULL DEFAULT 0,
  PRIMARY KEY (semester_id),
  UNIQUE KEY uq_semesters_code (code)
) ENGINE=InnoDB;

-- badge_class mirrors the mockup's CSS classes: g = green, y = amber, r = red.
CREATE TABLE clearance_statuses (
  status_id   INT UNSIGNED      NOT NULL AUTO_INCREMENT,
  code        VARCHAR(20)       NOT NULL,
  name        VARCHAR(30)       NOT NULL,
  badge_class CHAR(1)           NOT NULL,
  sort_order  SMALLINT UNSIGNED NOT NULL DEFAULT 0,
  PRIMARY KEY (status_id),
  UNIQUE KEY uq_clearance_statuses_code (code),
  CONSTRAINT chk_clearance_statuses_badge CHECK (badge_class IN ('g','y','r','b'))
) ENGINE=InnoDB;

CREATE TABLE log_actions (
  action_id   INT UNSIGNED NOT NULL AUTO_INCREMENT,
  code        VARCHAR(20)  NOT NULL,
  name        VARCHAR(30)  NOT NULL,
  badge_class CHAR(1)      NOT NULL,
  PRIMARY KEY (action_id),
  UNIQUE KEY uq_log_actions_code (code),
  CONSTRAINT chk_log_actions_badge CHECK (badge_class IN ('g','y','r','b'))
) ENGINE=InnoDB;

CREATE TABLE reminder_channels (
  channel_id INT UNSIGNED NOT NULL AUTO_INCREMENT,
  code       VARCHAR(10)  NOT NULL,
  name       VARCHAR(30)  NOT NULL,
  PRIMARY KEY (channel_id),
  UNIQUE KEY uq_reminder_channels_code (code)
) ENGINE=InnoDB;


-- =====================================================================
-- SECTION 2 -- CORE TABLES
-- =====================================================================

-- A term is one school year + one semester. Clearance is always per term.
-- Exactly one row should carry is_current = 'Y'; use sp_set_current_term()
-- to change it rather than editing the flag by hand.
CREATE TABLE terms (
  term_id     INT UNSIGNED NOT NULL AUTO_INCREMENT,
  school_year VARCHAR(9)   NOT NULL COMMENT 'e.g. 2025-2026',
  semester_id INT UNSIGNED NOT NULL,
  is_current  CHAR(1)      NOT NULL DEFAULT 'N',
  date_opened DATE         NULL,
  date_closed DATE         NULL,
  PRIMARY KEY (term_id),
  UNIQUE KEY uq_terms_year_sem (school_year, semester_id),
  KEY ix_terms_semester (semester_id),
  KEY ix_terms_current (is_current),
  CONSTRAINT fk_terms_semester
    FOREIGN KEY (semester_id) REFERENCES semesters (semester_id),
  CONSTRAINT chk_terms_is_current CHECK (is_current IN ('Y','N'))
) ENGINE=InnoDB;

-- One account per clearing office signatory, one administrator, and one
-- account per student -- created automatically by trg_students_after_insert.
-- full_name is the name printed in the Signatory column and on the certificate.
CREATE TABLE users (
  user_id        INT UNSIGNED NOT NULL AUTO_INCREMENT,
  username       VARCHAR(40)  NOT NULL,
  password_hash  CHAR(64)     NOT NULL COMMENT 'SHA2(password, 256), lowercase hex',
  full_name      VARCHAR(100) NOT NULL,
  position_title VARCHAR(60)  NULL,
  office_id  INT UNSIGNED NULL COMMENT 'the office this account signs for; NULL for a student, who signs for nothing',
  role_id        INT UNSIGNED NOT NULL,
  is_active      CHAR(1)      NOT NULL DEFAULT 'Y',
  created_at     DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP,
  PRIMARY KEY (user_id),
  UNIQUE KEY uq_users_username (username),
  KEY ix_users_office (office_id),
  KEY ix_users_role (role_id),
  CONSTRAINT fk_users_office
    FOREIGN KEY (office_id) REFERENCES offices (office_id),
  CONSTRAINT fk_users_role
    FOREIGN KEY (role_id) REFERENCES roles (role_id),
  CONSTRAINT chk_users_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Name is stored in three parts; the "Last, First Middle" display string the
-- mockup shows is assembled in the views, not stored, so Access never tries
-- to write to a computed column.
CREATE TABLE students (
  student_id         INT UNSIGNED      NOT NULL AUTO_INCREMENT,
  student_no         VARCHAR(20)       NOT NULL,
  last_name          VARCHAR(50)       NOT NULL,
  first_name         VARCHAR(50)       NOT NULL,
  middle_name        VARCHAR(50)       NULL,
  course_id          INT UNSIGNED      NOT NULL,
  year_level         SMALLINT UNSIGNED NOT NULL,
  gender             VARCHAR(10)       NULL COMMENT 'Male / Female / Other',
  nationality        VARCHAR(60)       NULL,
  birth_date         DATE              NULL,
  guardian_name      VARCHAR(120)      NULL COMMENT 'a parent, or whoever is the student''s guardian',
  mobile_no          VARCHAR(20)       NULL,
  email              VARCHAR(100)      NULL,
  address            VARCHAR(200)      NULL,
  remarks            VARCHAR(500)      NULL,
  is_active          CHAR(1)           NOT NULL DEFAULT 'Y',
  created_at         DATETIME          NOT NULL DEFAULT CURRENT_TIMESTAMP,
  updated_at         DATETIME          NULL COMMENT 'last edit made on the Student form',
  created_by_user_id INT UNSIGNED      NULL,
  PRIMARY KEY (student_id),
  UNIQUE KEY uq_students_no (student_no),
  KEY ix_students_course (course_id),
  KEY ix_students_lastname (last_name, first_name),
  KEY ix_students_created_by (created_by_user_id),
  CONSTRAINT fk_students_course
    FOREIGN KEY (course_id) REFERENCES courses (course_id),
  CONSTRAINT fk_students_created_by
    FOREIGN KEY (created_by_user_id) REFERENCES users (user_id),
  CONSTRAINT chk_students_year_level CHECK (year_level BETWEEN 1 AND 6),
  CONSTRAINT chk_students_gender CHECK (gender IS NULL OR gender IN ('Male','Female','Other')),
  CONSTRAINT chk_students_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Clearance header: one per student per term. overall_status_id is derived
-- from the detail rows by sp_recompute_overall() -- never set it by hand.
CREATE TABLE clearances (
  clearance_id      INT UNSIGNED NOT NULL AUTO_INCREMENT,
  student_id        INT UNSIGNED NOT NULL,
  term_id           INT UNSIGNED NOT NULL,
  overall_status_id INT UNSIGNED NOT NULL,
  started_at        DATETIME     NULL COMMENT 'when processing began: the day the student was added',
  due_at            DATETIME     NULL COMMENT 'started_at + 21 days -- the three-week processing window',
  remarks           VARCHAR(500) NULL COMMENT 'the Student Remarks box',
  created_at        DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP,
  date_completed    DATETIME     NULL COMMENT 'set when all offices clear',
  PRIMARY KEY (clearance_id),
  UNIQUE KEY uq_clearances_student_term (student_id, term_id),
  KEY ix_clearances_term (term_id),
  KEY ix_clearances_status (overall_status_id),
  KEY ix_clearances_due (due_at),
  CONSTRAINT fk_clearances_student
    FOREIGN KEY (student_id) REFERENCES students (student_id) ON DELETE CASCADE,
  CONSTRAINT fk_clearances_term
    FOREIGN KEY (term_id) REFERENCES terms (term_id),
  CONSTRAINT fk_clearances_status
    FOREIGN KEY (overall_status_id) REFERENCES clearance_statuses (status_id)
) ENGINE=InnoDB;

-- One row per clearance per clearing office. This is the table the
-- Cleared / Not Cleared buttons write to, always via
-- sp_set_office_clearance() so the header and the log stay in step.
CREATE TABLE clearance_signoffs (
  signoff_id         INT UNSIGNED NOT NULL AUTO_INCREMENT,
  clearance_id      INT UNSIGNED NOT NULL,
  office_id     INT UNSIGNED NOT NULL,
  status_id         INT UNSIGNED NOT NULL,
  signed_by_user_id INT UNSIGNED NULL,
  remarks           VARCHAR(500) NULL,
  signed_at       DATETIME     NULL,
  updated_at        DATETIME     NULL,
  PRIMARY KEY (signoff_id),
  UNIQUE KEY uq_signoffs_clearance_office (clearance_id, office_id),
  KEY ix_signoffs_office (office_id),
  KEY ix_signoffs_status (status_id),
  KEY ix_signoffs_signatory (signed_by_user_id),
  CONSTRAINT fk_signoffs_clearance
    FOREIGN KEY (clearance_id) REFERENCES clearances (clearance_id) ON DELETE CASCADE,
  CONSTRAINT fk_signoffs_office
    FOREIGN KEY (office_id) REFERENCES offices (office_id),
  CONSTRAINT fk_signoffs_status
    FOREIGN KEY (status_id) REFERENCES clearance_statuses (status_id),
  CONSTRAINT fk_signoffs_signatory
    FOREIGN KEY (signed_by_user_id) REFERENCES users (user_id)
) ENGINE=InnoDB;


-- =====================================================================
-- SECTION 3 -- AUDIT AND NOTIFICATION
-- =====================================================================

-- Feeds the Activity Logs page. Written by sp_set_office_clearance(),
-- the students trigger, and the login form.
CREATE TABLE activity_logs (
  log_id        INT UNSIGNED NOT NULL AUTO_INCREMENT,
  logged_at  DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP,
  user_id       INT UNSIGNED NULL,
  action_id     INT UNSIGNED NOT NULL,
  student_id    INT UNSIGNED NULL,
  office_id INT UNSIGNED NULL,
  description   VARCHAR(255) NULL,
  PRIMARY KEY (log_id),
  KEY ix_logs_datetime (logged_at),
  KEY ix_logs_user (user_id),
  KEY ix_logs_action (action_id),
  KEY ix_logs_student (student_id),
  KEY ix_logs_office (office_id),
  CONSTRAINT fk_logs_user
    FOREIGN KEY (user_id) REFERENCES users (user_id),
  CONSTRAINT fk_logs_action
    FOREIGN KEY (action_id) REFERENCES log_actions (action_id),
  CONSTRAINT fk_logs_student
    FOREIGN KEY (student_id) REFERENCES students (student_id) ON DELETE SET NULL,
  CONSTRAINT fk_logs_office
    FOREIGN KEY (office_id) REFERENCES offices (office_id)
) ENGINE=InnoDB;

-- The three reminder templates in the mockup's dropdown.
-- {{...}} placeholders are substituted by the Access front-end.
CREATE TABLE reminder_templates (
  template_id INT UNSIGNED  NOT NULL AUTO_INCREMENT,
  code        VARCHAR(30)   NOT NULL,
  name        VARCHAR(60)   NOT NULL,
  subject     VARCHAR(150)  NOT NULL,
  body        VARCHAR(1000) NOT NULL,
  is_active   CHAR(1)       NOT NULL DEFAULT 'Y',
  PRIMARY KEY (template_id),
  UNIQUE KEY uq_reminder_templates_code (code),
  CONSTRAINT chk_reminder_templates_is_active CHECK (is_active IN ('Y','N'))
) ENGINE=InnoDB;

-- Audit trail of reminders. Recording a row here does NOT transmit anything:
-- no SMS gateway or SMTP account is wired up. The front-end logs the intent
-- and prints the notice.
CREATE TABLE reminders (
  reminder_id     INT UNSIGNED NOT NULL AUTO_INCREMENT,
  student_id      INT UNSIGNED NOT NULL,
  office_id   INT UNSIGNED NULL,
  template_id     INT UNSIGNED NOT NULL,
  channel_id      INT UNSIGNED NOT NULL,
  recipient       VARCHAR(120) NULL COMMENT 'mobile number or e-mail used',
  sent_at   DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP,
  sent_by_user_id INT UNSIGNED NULL,
  notes           VARCHAR(255) NULL,
  PRIMARY KEY (reminder_id),
  KEY ix_reminders_student (student_id),
  KEY ix_reminders_office (office_id),
  KEY ix_reminders_template (template_id),
  KEY ix_reminders_channel (channel_id),
  KEY ix_reminders_by (sent_by_user_id),
  KEY ix_reminders_datetime (sent_at),
  CONSTRAINT fk_reminders_student
    FOREIGN KEY (student_id) REFERENCES students (student_id) ON DELETE CASCADE,
  CONSTRAINT fk_reminders_office
    FOREIGN KEY (office_id) REFERENCES offices (office_id),
  CONSTRAINT fk_reminders_template
    FOREIGN KEY (template_id) REFERENCES reminder_templates (template_id),
  CONSTRAINT fk_reminders_channel
    FOREIGN KEY (channel_id) REFERENCES reminder_channels (channel_id),
  CONSTRAINT fk_reminders_by
    FOREIGN KEY (sent_by_user_id) REFERENCES users (user_id)
) ENGINE=InnoDB;


-- =====================================================================
-- Done. 16 tables.
-- Next: 02_views.sql
-- =====================================================================
