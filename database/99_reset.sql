-- =====================================================================
-- 99_reset.sql  --  wipe the database so 01..05 can be re-run cleanly.
--
-- DESTRUCTIVE: this drops clearance_db and every row in it.
-- Run it only on a development/demo copy.
--
-- The app account is dropped too, so 05_app_user.sql must be re-run after.
-- If Access already has linked tables, they will report "not found" until
-- you re-run 01..05; the links themselves survive and start working again.
-- =====================================================================

DROP DATABASE IF EXISTS clearance_db;
DROP USER IF EXISTS 'clearance_app'@'localhost';
FLUSH PRIVILEGES;
