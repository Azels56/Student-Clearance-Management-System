-- =====================================================================
-- 05_app_user.sql  --  the account Access connects as.
-- Run last, as root, after 04_seed_data.sql.
--
-- clearance_app gets DML plus EXECUTE and nothing else: no CREATE, no
-- DROP, no ALTER, no GRANT. If the front-end is ever compromised it can
-- corrupt data, which is bad enough, but it cannot restructure or drop
-- the schema and it cannot reach any other database on this server.
--
-- READ THIS ABOUT THE PASSWORD
-- The password below is a fixed, documented, local-only value, and it
-- ends up in plaintext twice: here, and in the connect string Access
-- stores against every linked table. That is normal for an offline
-- capstone build on one PC. It is not acceptable anywhere else. Before
-- this database is put on a shared machine or a network:
--   1. change it here and re-run this file,
--   2. re-run access\Build-AccessFrontend.ps1 so the linked tables pick
--      up the new one (Access caches it; editing this file alone does
--      nothing to the .accdb).
-- =====================================================================

USE clearance_db;

DROP USER IF EXISTS 'clearance_app'@'localhost';

CREATE USER 'clearance_app'@'localhost'
  IDENTIFIED BY 'CHANGE_ME_LOCAL_PASS';

-- Data, but never structure.
GRANT SELECT, INSERT, UPDATE, DELETE
   ON clearance_db.*
   TO 'clearance_app'@'localhost';

-- The Cleared / Not Cleared buttons and the login form call procedures.
GRANT EXECUTE
   ON clearance_db.*
   TO 'clearance_app'@'localhost';

FLUSH PRIVILEGES;


-- ---------------------------------------------------------------------
-- If ODBC login fails with "Authentication plugin cannot be loaded",
-- the connector could not negotiate caching_sha2_password. Connector/ODBC
-- 26.7 normally handles it; if yours does not, uncomment this and re-run.
-- mysql_native_password still exists in MySQL 8.0 but is deprecated and
-- gone in 8.4, so treat it as a last resort, not a default.
-- ---------------------------------------------------------------------
-- ALTER USER 'clearance_app'@'localhost'
--   IDENTIFIED WITH mysql_native_password BY 'CHANGE_ME_LOCAL_PASS';
-- FLUSH PRIVILEGES;


-- ---------------------------------------------------------------------
-- Verify. Expect exactly the two GRANT lines above, and USAGE.
-- ---------------------------------------------------------------------
SHOW GRANTS FOR 'clearance_app'@'localhost';

-- =====================================================================
-- Done. The install is complete -- next, build the Access front-end:
--   powershell -ExecutionPolicy Bypass -File access\Build-AccessFrontend.ps1
-- =====================================================================
