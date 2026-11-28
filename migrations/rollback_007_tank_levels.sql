-- ====================================================================
-- Rollback for: 007_tank_levels.sql
-- Drops the new tank_level_* tables in FK dependency order.
-- ====================================================================

DROP TABLE IF EXISTS tank_level_readings;
DROP TABLE IF EXISTS tank_level_tanks;
DROP TABLE IF EXISTS tank_level_chart_rows;
DROP TABLE IF EXISTS tank_level_factors;
DROP TABLE IF EXISTS tank_level_models;
