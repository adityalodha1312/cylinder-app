# Business Rules — Cylinder Tracker

## 1. General Rules
- All database dates matching "today" use India Standard Time (`Asia/Kolkata`, IST), never UTC (`TR-09`).
- Legacy `BulkTank` / Google Sheets inventory (`bulk_tanks`, `/admin/tanks/update`) is separate from the Daily Tank Reading System and remains untouched.

## 2. Cylinder Operations
- Existing cylinder tracking, batch billing, receipts, and dispatch rules apply as implemented in `app.py`.

## 3. Tank Conversion & Daily Tank Reading Rules
- **TR-01 — Isolated Schema:** New tank tables (`tank_level_models`, `tank_level_chart_rows`, `tank_level_factors`, `tank_level_tanks`, `tank_level_readings`) use isolated SQLAlchemy metadata (`tank_level_meta`) and are created only via `migrations/007_tank_levels.sql` (never auto-created/altered at startup). Missing tables render `"Tank tables not installed"`.
- **TR-02 — Gauge Conversion (Single Converter):**
  - `mmwc_plate` ("mmWC with plate chart"): reading `> 0` and `<= 10000` mmWC; linear interpolation between surrounding calibration rows; below first row -> status `"below chart range"` (`kg=None`, `sm3=None`, no extrapolation); chart max -> `"Full"`; above chart max -> `"above full"` (capped at chart max litres) and flagged.
  - `direct_litres` ("Direct litres (dial in litres x 1000)"): reading `> 0` with max 3 decimal places; `litres = reading * 1000`; exact `full_level_litres` -> `"Full"`, above `full_level_litres` -> `"above full"` (flagged); UI displays `"Read the <gas> scale"`.
  - Conversion factors (editable, defaults): Oxygen `1.142 kg/L` & `0.770 SM3/kg`; Nitrogen `0.808` & `0.880`; Argon `1.393` & `0.617`. Nitrogen applies a `0.90` (90%) output multiplier across both `mmwc_plate` and `direct_litres` while saving the raw entered `gauge_reading` (`kg = litres * kg_per_litre * 0.90`, `SM3 = kg * sm3_per_kg`); Oxygen and Argon use `1.00`.
- **TR-03 — Snapshot Factors & No Litres Exposed:** Each reading stores `chart_model_used`, `gauge_type_used`, `kg_per_litre_used`, `sm3_per_kg_used`. Internal chart `litres` and `full_level_litres` are never returned in API JSON or exported to Excel (UI may echo direct-dial scale equivalence like `"3 = 3,000 L"` / `"3,000 L"` from `gauge_reading * 1000` for clarity).
- **TR-04 — Pressure Storage:** Optional numeric pressure `>= 0` saved as entered with unit (`kg/cm2`, `bar`, `psi`). Does not alter `kg` or `SM3`.
- **TR-05 — Dynamic Net Change (Never Stored):** Computed at display/export time as `current_kg - prev_valid_kg` (skipping `is_test=True` and `kg IS NULL` readings), reporting `days_since`, `per_day_avg`, `"Net decrease in period"`, or `"Net increase in period"`.
- **TR-06 — Daily Uniqueness & Partial Batch Resilience:** One reading per tank per day with `"Update it"` option. In batch save, blank rows are skipped and a bad row never blocks valid rows.
- **TR-07 — Tank Lifecycle Locks:** Tank names are unique. Gas and chart model lock once readings exist. Changing gauge type affects new readings only. Tanks with readings cannot be deleted (deactivate instead); inactive tanks stay in reports.
- **TR-08 — Test Flag:** Admins can mark/unmark `is_test`. Test readings are never deleted automatically and are excluded from KPIs, trend chart, and net change.
- **TR-09 — IST Date:** `"Today"` and future-date validation always use IST (`Asia/Kolkata`).
- **TR-10 — Access Control:** Entry (`/tanks/entry`, `/tanks`, `/api/tanks/*`) requires any logged-in user (`@login_required`); Reports, Setup, Toggle Test, and Excel Export (`/admin/tanks*`, `/admin/tank_levels/*`) require `@admin_required` (`manager`, `owner`).

---

## Rule Change Log
- **2026-11-28 (Tank Rebuild):** Deleted legacy Daily Tank Level Reporting system (`storage_tanks`, `tank_readings`, `tank_models`, `tank_chart_rows`, `tank_gas_factors` code paths, `services/tank_service.py`, `templates/tanks_admin.html`, `migrations/005_tank_level_reporting.sql`, `tests/test_tank_reporting.py`, `#worker-tank-card` in `templates/scan.html`, and legacy tank messages). Created isolated `tank_level_*` schema (`migrations/007_tank_levels.sql`) and replaced with Section 3 rules `TR-01`–`TR-10`.
- **2026-11-30 (N2 90% Output Multiplier):** Updated `TR-02` so Nitrogen (`N2`) tank conversions multiply `kg` and `SM3` by `0.90` (90% of base chart/dial calculation) across both `mmwc_plate` and `direct_litres` while storing the raw entered `gauge_reading` to prevent double-discounting on reload/update.
- **2026-11-30 (SPA Hub & Direct-Dial Scale Display):** Updated `TR-03` clarification to display direct-dial scale equivalents (`"3 = 3,000 L"` / `"3,000 L"`) in UI and Export `Reading` column while keeping zero `litres`/`_litres`/`full_level_litres` keys in API JSON and no `Litres` column in Excel export. Converted `/admin/tanks` into a 3-tab single-page interface with lazy-loaded Setup and fresh-refetched Reports + `gas` filter on Excel export.
