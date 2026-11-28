# Daily Tank Reading System — Rebuild Inventory & Plan

**Branch:** `tank-rebuild` (created from `main` at `18b6af6`)  
**Rollback Tag:** `pre-tank-rebuild` -> `18b6af6`  
**Mode:** Phase 0 (Read-only inventory, data export, and plan)

---

## 0. Documentation & Rule Files Check

Per prompt instructions to read `AGENTS.md`, `BUSINESS_RULES.md`, `rules_protected_messages.txt`, and check `scripts/run_checks.py`:
- `AGENTS.md`: **Not present** in repository.
- `BUSINESS_RULES.md`: **Not present** in repository.
- `rules_protected_messages.txt`: **Not present** in repository.
- `scripts/run_checks.py`: **Not present** in repository (`scripts/` directory does not exist).
- Existing docs scanned (`architecture.md`, `codebase_memory.md`, `database-map.md`, `memory.md`, `routes.md`): only reference `BulkTank` / `bulk_tanks` (Google Sheets BulkTank inventory, **kept untouched**). None reference the Daily Tank Level Reporting feature.

> **Ambiguity Note:** Because `AGENTS.md`, `BUSINESS_RULES.md`, `rules_protected_messages.txt`, and `scripts/run_checks.py` do not exist in the repo, touched rule IDs cannot be listed until confirmed whether they live elsewhere or should be created fresh in Phase 1 / Final.

---

## 1. Phase 0 Inventory — Existing Daily Tank Reading System

### Code & File Locations

| Component | File | Exact Lines | Notes |
|---|---|---|---|
| **Startup DDL & Seeding** | `app.py` | `562–718` | Creates `tank_models`, `tank_chart_rows`, `tank_gas_factors`, `storage_tanks`, `tank_readings` and seeds `13K17VEN` + 3 factors + 47 chart rows at startup |
| **IST Helper + Tank Imports** | `app.py` | `11724–11749` | `IST_TZ`, `get_ist_today()`, imports from `models` and `services.tank_service` |
| **API Routes (JSON)** | `app.py` | `11752–12080` | `api_tank_calculate` (`11752–11764`), `api_tanks_active_list` (`11767–11810`), `api_tank_reading_save` (`11813–11939`), `api_tank_readings_batch_save` (`11942–12080`) |
| **Admin Hub + Alias Routes** | `app.py` | `12085–12281` | `admin_tanks_hub` (`/admin/tanks`, `12085–12264`), `/admin/tanks/daily` (`12268–12271`), `/admin/tanks/report` (`12273–12276`), `/admin/tanks/manage` (`12278–12281`) |
| **Admin Setup CRUD Routes** | `app.py` | `12286–12522` | `admin_storage_tank_create` (`12286–12331`), `admin_storage_tank_edit` (`12334–12372`), `admin_storage_tank_toggle_status` (`12375–12385`), `admin_storage_tank_delete` (`12388–12405`), `admin_tank_factors_update` (`12408–12435`), `admin_tank_charts_upload` (`12438–12522`) |
| **Excel Export Route** | `app.py` | `12525–12634` | `admin_tanks_export_excel` (`/admin/tanks/export`) |
| **SQLAlchemy Models (`TankBase`)** | `models.py` | `561–703` | `tank_meta`, `TankBase`, `TankModel`, `TankChartRow`, `TankGasFactor`, `StorageTank`, `TankReading` |
| **Conversion Service** | `services/tank_service.py` | `1–288` (entire file) | `DEFAULT_FACTORS`, `CHART_13K17VEN`, `normalize_pressure`, `check_pressure_warning`, `get_gas_factors`, `get_chart_rows`, `interpolate_litres`, `calculate_tank_values`, `get_previous_good_reading`, `compute_net_change` |
| **Services Package Init** | `services/__init__.py` | `1` | Comment-only `# Services package` (no import line inside `__init__.py`) |
| **Admin Template** | `templates/tanks_admin.html` | `1–1193` (entire file) | Unified Entry / Reports / Manage template |
| **Admin Sidebar Nav** | `templates/admin_base.html` | `900–906` | `<!-- Tanks --> <a href="/admin/tanks" ...>Tanks</a>` |
| **Scan Page Drawer Link** | `templates/scan.html` | `902–907` | `<a href="/admin/tanks">Tanks</a>` in admin slide-out drawer inside `scan.html` (check lines `870–930`: visible inside admin nav drawer) |
| **Scan Page Worker Tank Card** | `templates/scan.html` | `1121–1225` (HTML), `4942–5262` (JS) | `#worker-tank-card` placed inside `#step-jobs` (Driver queue step); JS `wtState`, `wtInit`, `wtFetchTanks`, `wtRenderPills`, `wtSelectTank`, `wtOnDateChange`, `wtOnInputChange`, `wtCalculate`, `wtSubmitReading` |
| **SQL Migration** | `migrations/005_tank_level_reporting.sql` | `1–161` (entire file) | Old schema DDL & seed |
| **Tests** | `tests/test_tank_reporting.py` | `1–294` (entire file) | Unit + endpoint tests for old tank system |
| **Untracked Scratch Scripts (Not Deleted in Code Removal unless asked)** | `scratch/check_db_contents.py`, `scratch/check_readings.py`, `scratch/clean_test_tank.py`, `test_tab_clicks.py` | — | Ad-hoc untracked scripts referencing old tank tables |

### Untouched BulkTank Inventory (Different Feature — DO NOT TOUCH)
- `app.py`: lines `775, 795, 797, 812, 3864–3970, 4171–4266, 7444–7553, 7830` (`BulkTank`, `/admin/tanks/update`, `bulk_tanks_ws`, inventory reports)
- `models.py`: lines `155–174` (`BulkTank`)
- `templates/inventory.html`, `sync.py`, `architecture.md`, `database-map.md`, `routes.md`

### Dependency Confirmation
- Confirmed via repo-wide search: no cylinder tracking, billing (`AccountsBatch`), dispatch matrix, driver job queue, spare parts, or vehicle refuelling code imports or queries `TankBase`, `tank_service`, or `/api/tanks/*`.
- Only `tests/test_tank_reporting.py`, `templates/tanks_admin.html`, `templates/admin_base.html`, and `templates/scan.html` depend on the Daily Tank Reading routes/services.

---

## 2. Production Data Export (Read-Only)

Exported inside `BEGIN; SET TRANSACTION READ ONLY; SET LOCAL statement_timeout = '30000';` with `ROLLBACK;` to `outputs/tank_export_old/` (uncommitted):

| File | Query Scope | Row Count |
|---|---|---|
| `outputs/tank_export_old/readings.csv` | `tank_readings LEFT JOIN storage_tanks` | **6** |
| `outputs/tank_export_old/tanks.csv` | `storage_tanks LEFT JOIN tank_models` | **3** (`N2-1`, `OXY-1`, `ARG-1`) |
| `outputs/tank_export_old/factors.csv` | `tank_gas_factors` | **3** (`Argon`, `Nitrogen`, `Oxygen`) |
| `outputs/tank_export_old/chart_models.csv` | `tank_models LEFT JOIN tank_chart_rows` | **47** rows across **1** model (`13K17VEN`: 11 N2, 16 O2, 20 Ar) |

---

## 3. Who Can Enter Readings Today & `scan.html` Usage

### Current Route Role Matrix
| Route | Current Decorator | Who Can Access |
|---|---|---|
| `/api/tanks/calculate` (`POST`) | `@login_required` | Any logged-in role (`driver`, `filler`, `accounts`, `manager`, `owner`) |
| `/api/tanks/active_list` (`GET`) | `@login_required` | Any logged-in role |
| `/api/tanks/reading/save` (`POST`) | `@login_required` | Any logged-in role |
| `/api/tanks/readings/batch-save` (`POST`) | `@login_required` | Any logged-in role |
| `/admin/tanks` + `/daily` + `/report` + `/manage` | `@admin_required` | `manager`, `owner` only |
| `/admin/storage_tanks/*`, `/admin/tank_factors/update`, `/admin/tank_charts/upload`, `/admin/tanks/export` | `@admin_required` | `manager`, `owner` only |

### Whether Workers Use the Tank Card in `scan.html`
- **Role visibility bug in existing UI:** `#worker-tank-card` (`scan.html:1121`) sits inside `<div id="step-jobs" class="step-container">` (`scan.html:1112`). In `scan.html:2490–2511`, `#step-jobs` is only activated when `userRole === "driver"`. **`filler` users never see `#step-jobs`**, and `manager`/`owner` default to `step-1`.
- **Actual production evidence (`outputs/tank_export_old/readings.csv`):** All **6** existing readings (`2026-11-12` at `23:04:21–23:04:23` and `2026-11-14` at `17:44:17–17:44:19`) were saved ~1 second apart per date across all 3 tanks (`OXY-1`, `N2-1`, `ARG-1`), matching the PC batch-save flow on `/admin/tanks` rather than worker mobile entry. Furthermore, `recorded_by_id` is `NULL` on all 6 rows because `check_login()` (`app.py:1602`) stores `{'username', 'role', 'name'}` in `session['user']` (without `'id'`).

---

## 4. Rebuild Plan (Phases 1–3)

### Phase 1: Remove Old System (Code Only)
1. Remove startup DDL/seed block (`app.py:562–718`), tank imports/helpers/routes (`app.py:11724–12634` — note keep `get_ist_today` or re-place cleanly if needed by rebuild).
2. Remove `TankBase` models (`models.py:561–703`).
3. Delete `services/tank_service.py`, `templates/tanks_admin.html`, `migrations/005_tank_level_reporting.sql`, `tests/test_tank_reporting.py`.
4. Remove `#worker-tank-card` HTML (`scan.html:1121–1225`) and `wt*` JS (`scan.html:4942–5262`) from `templates/scan.html`, plus the `Tanks` nav link from `templates/admin_base.html:900–906` (and confirm whether `scan.html:902–907` `/admin/tanks` link should also be removed in Phase 1).
5. Create `migrations/drop_old_tank_tables.sql` (do NOT execute) dropping `tank_readings`, `storage_tanks`, `tank_chart_rows`, `tank_gas_factors`, `tank_models` in dependency order with the exact required warning header.

### Phase 2: New Backend & Conversion
#### New Tables (`migrations/007_tank_levels.sql` + matching rollback `migrations/rollback_007_tank_levels.sql`)
Using isolated SQLAlchemy `MetaData` (`tank_level_meta`, `TankLevelBase`) so `db.create_all()` never touches them. Missing tables gracefully show `"Tank tables not installed"`.

1. **`tank_level_models`**
   - `id SERIAL PRIMARY KEY`
   - `model_name VARCHAR(100) UNIQUE NOT NULL`
   - `description TEXT`
   - `created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
2. **`tank_level_chart_rows`**
   - `id SERIAL PRIMARY KEY`
   - `model_id INT NOT NULL REFERENCES tank_level_models(id) ON DELETE CASCADE`
   - `gas VARCHAR(50) NOT NULL`
   - `mmwc NUMERIC(10,2) NOT NULL`
   - `litres NUMERIC(12,2) NOT NULL`
   - `created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
   - `UNIQUE (model_id, gas, mmwc)`
3. **`tank_level_factors`**
   - `id SERIAL PRIMARY KEY`
   - `gas VARCHAR(50) UNIQUE NOT NULL`
   - `kg_per_litre NUMERIC(10,4) NOT NULL`
   - `sm3_per_kg NUMERIC(10,4) NOT NULL`
   - `updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
4. **`tank_level_tanks`**
   - `id SERIAL PRIMARY KEY`
   - `name VARCHAR(100) UNIQUE NOT NULL`
   - `gas VARCHAR(50) NOT NULL` (`Oxygen`, `Nitrogen`, `Argon`)
   - `gauge_type VARCHAR(50) NOT NULL DEFAULT 'mmwc_plate'` (`mmwc_plate` | `direct_litres`)
   - `chart_model VARCHAR(100)` (nullable for `direct_litres`, e.g. `13K17VEN` for `mmwc_plate`)
   - `full_level_litres NUMERIC(12,2)` (required for `direct_litres`, optional/derived from max chart row for `mmwc_plate`)
   - `default_pressure_unit VARCHAR(20) NOT NULL DEFAULT 'kg/cm2'` (`kg/cm2`, `bar`, `psi`)
   - `location_notes TEXT`
   - `display_order INT NOT NULL DEFAULT 0`
   - `is_active BOOLEAN NOT NULL DEFAULT TRUE`
   - `created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
   - `updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
5. **`tank_level_readings`**
   - `id SERIAL PRIMARY KEY`
   - `tank_id INT NOT NULL REFERENCES tank_level_tanks(id)`
   - `reading_date DATE NOT NULL`
   - `reading_time TIME`
   - `gauge_reading NUMERIC(12,3) NOT NULL`
   - `gauge_unit VARCHAR(20) NOT NULL` (`mmWC` | `L x 1000`)
   - `pressure_value NUMERIC(10,2)`
   - `pressure_unit VARCHAR(20) NOT NULL DEFAULT 'kg/cm2'`
   - `kg NUMERIC(14,4)` (NULL when below chart range)
   - `sm3 NUMERIC(14,4)` (NULL when below chart range)
   - `chart_model_used VARCHAR(100)`
   - `gauge_type_used VARCHAR(50) NOT NULL`
   - `kg_per_litre_used NUMERIC(10,4) NOT NULL`
   - `sm3_per_kg_used NUMERIC(10,4) NOT NULL`
   - `status VARCHAR(50) NOT NULL DEFAULT 'ok'` (`ok`, `below_chart`, `full`, `above_full`)
   - `is_test BOOLEAN NOT NULL DEFAULT FALSE`
   - `recorded_by VARCHAR(100)`
   - `notes TEXT`
   - `created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
   - `updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP`
   - `UNIQUE (tank_id, reading_date)`
   - *(No `net_change_kg` column stored — computed dynamically on read across valid non-test readings with non-null `kg`.)*

#### Seed Data in `007_tank_levels.sql` (No tanks seeded)
- Model `13K17VEN` with exact chart rows (N2: `400..4461`, O2: `400..6299`, Ar: `400..7709`).
- Factors: `Oxygen` (`1.142`, `0.770`), `Nitrogen` (`0.808`, `0.880`), `Argon` (`1.393`, `0.617`).

#### Conversion Service (`services/tank_level_service.py`)
Single converter used by preview API, single/batch save, and reports:
- `mmwc_plate`: `0 < reading <= 10000`. Below first chart row -> status `"below chart range"` (`kg=None, sm3=None`, no extrapolation). Linear interpolation between two nearest rows -> `litres`. If `reading == max_row` -> status `"Full"`. If `reading > max_row` (or `> full_level_litres` if overridden) -> status `"above full"` (capped or calculated at chart max — *to confirm below*).
- `direct_litres`: `reading > 0`, max 3 decimals; `litres = reading * 1000`; `kg = litres * kg_per_litre`; `sm3 = kg * sm3_per_kg`. Exact `full_level_litres` -> `"Full"`, `> full_level_litres` -> `"above full"`.
- Litres is computed internally for `kg`/`sm3` and Python unit tests, **never** displayed in UI, returned in HTTP JSON responses, or exported to Excel.
- Net change computed at read time vs most recent prior reading for same tank where `is_test = FALSE` and `kg IS NOT NULL`: returns `change_kg`, `days_since`, `per_day_avg`, and label (`"Net decrease in period"` / `"Net increase in period"`).
- `today` always uses IST (`Asia/Kolkata`).

#### Planned Routes & Replacement Mapping
| Old Route / Item | New Route / Replacement | Auth Role |
|---|---|---|
| `scan.html` worker card | Dedicated entry page (e.g. `GET /tanks/entry` — **URL to confirm**) | `@login_required` |
| `/api/tanks/calculate` | `POST /api/tanks/calculate` (omits `litres` in JSON) | `@login_required` |
| `/api/tanks/active_list` | `GET /api/tanks/active_list` (includes last valid reading, days ago, net change base) | `@login_required` |
| `/api/tanks/reading/save` | `POST /api/tanks/reading/save` (`allow_update` toggle) | `@login_required` |
| `/api/tanks/readings/batch-save` | `POST /api/tanks/readings/batch-save` (independent per-row validation) | `@login_required` |
| `/admin/tanks` (+ aliases) | `GET /admin/tanks` (Reports & Setup hub; keeps `/admin/tanks/update` BulkTank untouched) | `@admin_required` |
| `/admin/storage_tanks/*`, `factors`, `charts` | Rebuilt setup endpoints under `/admin/tanks/...` (excluding `/admin/tanks/update`) | `@admin_required` |
| `/admin/tanks/export` | `GET /admin/tanks/export` (no `litres` column, includes `test` flag, `days_since`, `change_kg`) | `@admin_required` |
| New admin action | `POST /admin/tanks/reading/<id>/toggle-test` | `@admin_required` |

### Phase 3: Screens (Phone & PC, 768px Breakpoint)
- Dedicated Entry screen (`templates/tank_entry.html`): responsive mobile compact card list + sticky save bar + IST today / Yesterday shortcut + `inputmode="decimal"` / `enterkeyhint="next"` + `"Not reported yet today"` summary; PC editable grid + `"Save all readings"`.
- Admin Reports & Setup (`templates/tanks_admin.html` rebuilt cleanly): 3 KPI cards, collapsible filters, Chart.js kg-over-time trend chart (220px mobile height, short `16k` labels), cards on mobile / sortable table on PC, Excel export, Setup tab with Tank cards + add/edit form + Factor cards + Chart CSV upload preview.

---

## 5. Risks & Ambiguities Requiring Confirmation Before Phase 1 ("GO")

1. **Missing repo files:** `AGENTS.md`, `BUSINESS_RULES.md`, `rules_protected_messages.txt`, and `scripts/run_checks.py` do not exist in `E:\Cylinder_MVP`. Confirm whether I should skip them in Phase 1 or create initial versions in Final.
2. **Last chart step in Final integrity test:** In `13K17VEN`, interior 400-mmWC rows step cleanly by `1071–1072` (N2), `758–759` (O2), `620` (Ar), while the final top row ends at irregular mmWC (`4461` for N2 = +1213 L over 461 mmWC; `6299` for O2 = +547 L over 299 mmWC; `7709` for Ar = +147 L over 109 mmWC). Confirm the integrity test checks interior 400-mmWC intervals (or step rate per mmWC), since the partial final row (`4461/6299/7709`) naturally has a smaller/larger `litres` delta than a full 400-mmWC step.
3. **`above full` calculation for plate-chart & direct-litres tanks:** Should `above full` on `mmwc_plate` cap `litres` at the chart's full level (`11,623 L`) as the old code did, or interpolate/compute linearly for `direct_litres` (`reading * 1000`) while flagging `"above full"`?
4. **Entry page URL & navigation link:** Confirm the new Entry route path (e.g. `/tanks/entry` or `/tanks`) and confirm whether `scan.html:902–907` (`<a href="/admin/tanks">Tanks</a>` in the admin drawer of `scan.html`) should be kept or removed in Phase 1.
5. **Pressure unit label normalization:** Prompt mentions `kg/cm2`, `bar`, or `psi` (`tank_gas` factors / `kg/cm²` in old data). Confirm storing `'kg/cm2'` (ASCII) or `'kg/cm²'` for consistency.
6. **`recorded_by` source:** Since `session['user']` holds `{'username', 'role', 'name'}` (no `id`), confirm storing `session['user']['username']` (or `'name'`) in `tank_level_readings.recorded_by`.
