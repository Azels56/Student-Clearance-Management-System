-- =====================================================================
-- 03_routines.sql  --  stored procedures + trigger
-- Run after 02_views.sql.
--
-- All clearance writes should go through sp_set_office_clearance().
-- It is the only place that touches a detail row, recomputes the header
-- and writes the audit log, so those three can never drift apart.
--
-- DELIMITER is understood by MySQL Workbench and the mysql CLI. If you
-- paste these into a tool that does not support it, run each routine
-- separately without the DELIMITER lines.
-- =====================================================================

USE clearance_db;

DROP TRIGGER   IF EXISTS trg_students_after_insert;
DROP TRIGGER   IF EXISTS trg_students_after_update;
DROP PROCEDURE IF EXISTS sp_recompute_overall;
DROP PROCEDURE IF EXISTS sp_enroll_student_clearance;
DROP PROCEDURE IF EXISTS sp_set_office_clearance;
DROP PROCEDURE IF EXISTS sp_set_current_term;
DROP PROCEDURE IF EXISTS sp_log_action;

DELIMITER $$

-- ---------------------------------------------------------------------
-- sp_recompute_overall -- the one implementation of the overall rule:
--   any office NOT_CLEARED          -> NOT_CLEARED
--   else all offices CLEARED        -> CLEARED
--   else any office PENDING         -> PENDING
--   else                            -> IN_PROGRESS
--
-- A refusal outranks a hold, and a hold outranks silence: an office that
-- put a reason on file has answered the student, and the answer is not
-- "nothing has happened yet". Collapsing PENDING into IN_PROGRESS is what
-- hid every held-up student from the dashboard tiles.
-- ---------------------------------------------------------------------
CREATE PROCEDURE sp_recompute_overall(IN p_clearance_id INT UNSIGNED)
BEGIN
    DECLARE v_total       INT DEFAULT 0;
    DECLARE v_not_cleared INT DEFAULT 0;
    DECLARE v_cleared     INT DEFAULT 0;
    DECLARE v_pending     INT DEFAULT 0;
    DECLARE v_code        VARCHAR(20);
    DECLARE v_status_id   INT UNSIGNED;

    SELECT COUNT(*),
           COALESCE(SUM(cs.code = 'NOT_CLEARED'), 0),
           COALESCE(SUM(cs.code = 'CLEARED'), 0),
           COALESCE(SUM(cs.code = 'PENDING'), 0)
      INTO v_total, v_not_cleared, v_cleared, v_pending
      FROM clearance_signoffs cd
      JOIN clearance_statuses  cs ON cs.status_id = cd.status_id
     WHERE cd.clearance_id = p_clearance_id;

    IF v_total = 0 THEN
        SET v_code = 'IN_PROGRESS';
    ELSEIF v_not_cleared > 0 THEN
        SET v_code = 'NOT_CLEARED';
    ELSEIF v_cleared = v_total THEN
        SET v_code = 'CLEARED';
    ELSEIF v_pending > 0 THEN
        SET v_code = 'PENDING';
    ELSE
        SET v_code = 'IN_PROGRESS';
    END IF;

    SET v_status_id = (SELECT status_id FROM clearance_statuses WHERE code = v_code);

    UPDATE clearances
       SET overall_status_id = v_status_id,
           date_completed    = IF(v_code = 'CLEARED', COALESCE(date_completed, NOW()), NULL)
     WHERE clearance_id = p_clearance_id;
END$$


-- ---------------------------------------------------------------------
-- sp_enroll_student_clearance -- give a student a clearance header for a
-- term plus one IN_PROGRESS row per active clearing office, and starts the
-- three-week clock on the header. Idempotent, so it is safe to call again
-- after a new office is added.
-- ---------------------------------------------------------------------
CREATE PROCEDURE sp_enroll_student_clearance(
    IN p_student_id INT UNSIGNED,
    IN p_term_id    INT UNSIGNED
)
BEGIN
    DECLARE v_clearance_id INT UNSIGNED;
    DECLARE v_started_id   INT UNSIGNED;

    -- A new student's clearance is not "pending" -- it is under way from the
    -- moment they are added, so every office row starts as IN_PROGRESS, and the
    -- header carries the three-week window: started today, due 21 days on.
    SET v_started_id = (SELECT status_id FROM clearance_statuses WHERE code = 'IN_PROGRESS');

    SET v_clearance_id = (SELECT clearance_id FROM clearances
                           WHERE student_id = p_student_id AND term_id = p_term_id);

    IF v_clearance_id IS NULL THEN
        INSERT INTO clearances (student_id, term_id, overall_status_id, started_at, due_at)
        VALUES (p_student_id, p_term_id, v_started_id, NOW(), NOW() + INTERVAL 21 DAY);
        SET v_clearance_id = LAST_INSERT_ID();
    END IF;

    INSERT INTO clearance_signoffs (clearance_id, office_id, status_id)
    SELECT v_clearance_id, d.office_id, v_started_id
      FROM offices d
     WHERE d.is_active = 'Y'
       AND NOT EXISTS (SELECT 1 FROM clearance_signoffs x
                        WHERE x.clearance_id  = v_clearance_id
                          AND x.office_id = d.office_id);

    CALL sp_recompute_overall(v_clearance_id);
END$$


-- ---------------------------------------------------------------------
-- sp_set_office_clearance -- THE entry point behind the Cleared / In
-- progress / Pending / Not cleared buttons. Upserts one office row,
-- recomputes the header, writes the audit log.
--
-- p_term_id NULL means "the current term".
-- p_status_code is one of CLEARED / IN_PROGRESS / PENDING / NOT_CLEARED.
-- ---------------------------------------------------------------------
CREATE PROCEDURE sp_set_office_clearance(
    IN p_student_no    VARCHAR(20),
    IN p_term_id       INT UNSIGNED,
    IN p_office_id INT UNSIGNED,
    IN p_status_code   VARCHAR(20),
    IN p_remarks       VARCHAR(500),
    IN p_user_id       INT UNSIGNED
)
BEGIN
    DECLARE v_student_id   INT UNSIGNED;
    DECLARE v_term_id      INT UNSIGNED;
    DECLARE v_clearance_id INT UNSIGNED;
    DECLARE v_status_id    INT UNSIGNED;
    DECLARE v_action_id    INT UNSIGNED;
    DECLARE v_office_name    VARCHAR(60);
    DECLARE v_signed       DATETIME;

    SET v_student_id = (SELECT student_id FROM students WHERE student_no = p_student_no);
    IF v_student_id IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Unknown student number.';
    END IF;

    SET v_term_id = COALESCE(p_term_id,
                             (SELECT term_id FROM terms WHERE is_current = 'Y' LIMIT 1));
    IF v_term_id IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'No current term is set.';
    END IF;

    SET v_status_id = (SELECT status_id FROM clearance_statuses WHERE code = p_status_code);
    IF v_status_id IS NULL THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Unknown clearance status code.';
    END IF;

    IF NOT EXISTS (SELECT 1 FROM offices
                    WHERE office_id = p_office_id AND is_active = 'Y') THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Unknown or inactive office.';
    END IF;

    CALL sp_enroll_student_clearance(v_student_id, v_term_id);

    SET v_clearance_id = (SELECT clearance_id FROM clearances
                           WHERE student_id = v_student_id AND term_id = v_term_id);

    -- Cleared, Pending and Not cleared are all decisions an office made, and
    -- each carries the day it made it. Pending included: "held since the 4th,
    -- one book outstanding" is exactly what the student needs to read.
    -- IN_PROGRESS is the absence of a decision -- the row is back to
    -- outstanding -- so it is the one status that clears the date.
    SET v_signed = IF(p_status_code = 'IN_PROGRESS', NULL, NOW());

    -- Existence check rather than ROW_COUNT(): re-applying the same status
    -- changes no rows, and ROW_COUNT() would report 0 and trigger a
    -- duplicate-key INSERT.
    IF EXISTS (SELECT 1 FROM clearance_signoffs
                WHERE clearance_id = v_clearance_id
                  AND office_id = p_office_id) THEN
        UPDATE clearance_signoffs
           SET status_id         = v_status_id,
               signed_by_user_id = p_user_id,
               remarks           = p_remarks,
               signed_at       = v_signed,
               updated_at        = NOW()
         WHERE clearance_id  = v_clearance_id
           AND office_id = p_office_id;
    ELSE
        INSERT INTO clearance_signoffs
            (clearance_id, office_id, status_id, signed_by_user_id,
             remarks, signed_at, updated_at)
        VALUES
            (v_clearance_id, p_office_id, v_status_id, p_user_id,
             p_remarks, v_signed, NOW());
    END IF;

    CALL sp_recompute_overall(v_clearance_id);

    SET v_office_name = (SELECT name FROM offices WHERE office_id = p_office_id);
    SET v_action_id = COALESCE(
        (SELECT action_id FROM log_actions WHERE code = p_status_code),
        (SELECT action_id FROM log_actions WHERE code = 'UPDATED'));

    INSERT INTO activity_logs (user_id, action_id, student_id, office_id, description)
    VALUES (p_user_id, v_action_id, v_student_id, p_office_id,
            CONCAT(v_office_name, ': ', p_status_code,
                   IF(p_remarks IS NULL OR p_remarks = '', '', CONCAT(' - ', p_remarks))));
END$$


-- ---------------------------------------------------------------------
-- sp_set_current_term -- keeps exactly one term flagged current, which a
-- CHECK constraint cannot express.
-- ---------------------------------------------------------------------
CREATE PROCEDURE sp_set_current_term(IN p_term_id INT UNSIGNED)
BEGIN
    IF NOT EXISTS (SELECT 1 FROM terms WHERE term_id = p_term_id) THEN
        SIGNAL SQLSTATE '45000' SET MESSAGE_TEXT = 'Unknown term.';
    END IF;
    UPDATE terms SET is_current = 'N' WHERE is_current = 'Y';
    UPDATE terms SET is_current = 'Y' WHERE term_id = p_term_id;
END$$


-- ---------------------------------------------------------------------
-- sp_log_action -- generic audit entry, used by the login form and the
-- reminder buttons in Access.
-- ---------------------------------------------------------------------
CREATE PROCEDURE sp_log_action(
    IN p_user_id       INT UNSIGNED,
    IN p_action_code   VARCHAR(20),
    IN p_student_id    INT UNSIGNED,
    IN p_office_id INT UNSIGNED,
    IN p_description   VARCHAR(255)
)
BEGIN
    DECLARE v_action_id INT UNSIGNED;
    SET v_action_id = COALESCE(
        (SELECT action_id FROM log_actions WHERE code = p_action_code),
        (SELECT action_id FROM log_actions WHERE code = 'UPDATED'));

    INSERT INTO activity_logs (user_id, action_id, student_id, office_id, description)
    VALUES (p_user_id, v_action_id, p_student_id, p_office_id, p_description);
END$$


-- ---------------------------------------------------------------------
-- trg_students_after_insert -- a new student is enrolled into the current
-- term automatically, so the Access "Save Student" button needs no VBA of
-- its own. If no term is flagged current the enrolment is skipped, which
-- is what lets 04_seed_data.sql build its rows deterministically.
--
-- It also hands the student a sign-in of their own, so they can open the
-- system and see where their own clearance stands. Two things about that
-- account are worth stating plainly:
--
--   * the username is the student number and the password is their last
--     name, lower-cased. That is a weak, guessable credential, and it is
--     meant to be: it is a lookup of a record the student already owns,
--     not a secret. It must never be reused for anything that matters.
--
--   * the account is created on a NOT EXISTS check rather than left to
--     collide with the unique index. An error raised inside a trigger
--     aborts the whole student INSERT, and adding a student must never
--     fail because a username was already taken.
-- ---------------------------------------------------------------------
CREATE TRIGGER trg_students_after_insert
AFTER INSERT ON students
FOR EACH ROW
BEGIN
    DECLARE v_term_id   INT UNSIGNED;
    DECLARE v_action_id INT UNSIGNED;
    DECLARE v_role_id   INT UNSIGNED;
    DECLARE v_taken     INT DEFAULT 0;

    SET v_term_id = (SELECT term_id FROM terms WHERE is_current = 'Y' LIMIT 1);
    IF v_term_id IS NOT NULL THEN
        CALL sp_enroll_student_clearance(NEW.student_id, v_term_id);
    END IF;

    SET v_action_id = (SELECT action_id FROM log_actions WHERE code = 'ADDED');
    INSERT INTO activity_logs (user_id, action_id, student_id, description)
    VALUES (NEW.created_by_user_id, v_action_id, NEW.student_id,
            CONCAT('Student added: ', NEW.last_name, ', ',
                   CONCAT_WS(' ', NEW.first_name, NEW.middle_name),
                   ' (', NEW.student_no, ')'));

    IF NEW.is_active = 'Y' THEN
        SET v_role_id = (SELECT role_id FROM roles WHERE code = 'STUDENT');
        SET v_taken   = (SELECT COUNT(*) FROM users WHERE username = NEW.student_no);
        IF v_role_id IS NOT NULL AND v_taken = 0 THEN
            INSERT INTO users (username, password_hash, full_name,
                               position_title, office_id, role_id)
            VALUES (NEW.student_no,
                    SHA2(LOWER(TRIM(NEW.last_name)), 256),
                    LEFT(CONCAT(NEW.last_name, ', ', NEW.first_name,
                         IF(NEW.middle_name IS NULL OR NEW.middle_name = '', '',
                            CONCAT(' ', NEW.middle_name))), 100),
                    'Student', NULL, v_role_id);
        END IF;
    END IF;
END$$


-- ---------------------------------------------------------------------
-- trg_students_after_update -- keep a student's sign-in in step with the
-- row it was made from. The password IS the last name, so a last name
-- corrected on the Student page has to correct the account too, or the
-- student is quietly locked out of a record the office can still see.
-- Same for the student number, which is the username.
--
-- Only those two columns are watched; nothing else on the form is the
-- account's business.
-- ---------------------------------------------------------------------
CREATE TRIGGER trg_students_after_update
AFTER UPDATE ON students
FOR EACH ROW
BEGIN
    IF NOT (NEW.student_no <=> OLD.student_no) THEN
        UPDATE users SET username = NEW.student_no
         WHERE username = OLD.student_no;
    END IF;
    IF NOT (NEW.last_name <=> OLD.last_name) THEN
        UPDATE users SET password_hash = SHA2(LOWER(TRIM(NEW.last_name)), 256)
         WHERE username = NEW.student_no;
    END IF;
END$$


-- ---------------------------------------------------------------------
-- Re-apply the rule to every clearance already on file.
--
-- sp_recompute_overall runs when a signoff row changes, so a clearances
-- row keeps whatever the rule said the last time one did -- and when the
-- RULE itself changes, every stored answer is one edit out of date. That
-- is not hypothetical: before PENDING was restored, a student whose only
-- hold was a Library book was stored as In progress, and would have gone
-- on reading that way on the dashboard, the certificate and every query
-- until some office happened to touch their row.
--
-- The loop is a throwaway procedure because MySQL cannot iterate outside
-- one. It calls the same sp_recompute_overall the buttons call -- the
-- rule is not written out a second time, which is the whole point of
-- having it in one place. Created and dropped in the same breath, so it
-- is not part of the schema afterwards. Safe to re-run: recomputing a
-- clearance whose stored answer is already correct changes nothing.
-- ---------------------------------------------------------------------
DROP PROCEDURE IF EXISTS sp_reapply_overall_rule$$

CREATE PROCEDURE sp_reapply_overall_rule()
BEGIN
    DECLARE v_done INT DEFAULT 0;
    DECLARE v_cid  INT UNSIGNED;
    DECLARE cur CURSOR FOR SELECT clearance_id FROM clearances;
    DECLARE CONTINUE HANDLER FOR NOT FOUND SET v_done = 1;

    OPEN cur;
    reapply: LOOP
        FETCH cur INTO v_cid;
        IF v_done = 1 THEN LEAVE reapply; END IF;
        CALL sp_recompute_overall(v_cid);
    END LOOP;
    CLOSE cur;
END$$

CALL sp_reapply_overall_rule()$$
DROP PROCEDURE sp_reapply_overall_rule$$

DELIMITER ;


-- =====================================================================
-- Done. 5 procedures + 2 triggers.
-- Next: 04_seed_data.sql
-- =====================================================================
