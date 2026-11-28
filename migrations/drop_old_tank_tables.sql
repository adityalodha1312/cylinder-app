-- run ONLY after checking the CSV export and after the new system is live
-- Drops the old Daily Tank Level Reporting tables in FK dependency order.
-- Do NOT execute automatically.

DROP TABLE IF EXISTS tank_readings;
DROP TABLE IF EXISTS storage_tanks;
DROP TABLE IF EXISTS tank_chart_rows;
DROP TABLE IF EXISTS tank_gas_factors;
DROP TABLE IF EXISTS tank_models;
