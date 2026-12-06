from datetime import datetime, date, timedelta, timezone
from decimal import Decimal, InvalidOperation
import threading
import time
from types import SimpleNamespace
import sqlalchemy as sa
from db import db
from models import (
    TankLevelModel,
    TankLevelChartRow,
    TankLevelFactor,
    TankLevelTank,
    TankLevelReading,
)

_CACHE_LOCK = threading.Lock()
_TABLES_CACHE = {}     # engine_id -> expires_at
_FACTORS_CACHE = {'data': None, 'expires_at': 0.0}
_CHARTS_CACHE = {}     # (model_key, gas_lower) -> (rows, expires_at)
_TANKS_CACHE = {}      # tank_id -> (dict_or_none, expires_at)
_PREV_CACHE = {}       # (tank_id, ref_date_iso) -> (summary_or_none, expires_at)


def _cache_enabled() -> bool:
    """Bypass in-process cache on SQLite (tests) so fixtures stay completely isolated."""
    try:
        return db.engine.dialect.name != 'sqlite'
    except Exception:
        return False


def clear_tank_level_cache(scope: str = None):
    """Invalidate cached tank metadata/charts/factors/previous-reading snapshots after writes."""
    with _CACHE_LOCK:
        if scope in (None, 'tables'):
            _TABLES_CACHE.clear()
        if scope in (None, 'factors'):
            _FACTORS_CACHE['data'] = None
            _FACTORS_CACHE['expires_at'] = 0.0
        if scope in (None, 'charts'):
            _CHARTS_CACHE.clear()
        if scope in (None, 'tanks'):
            _TANKS_CACHE.clear()
        if scope in (None, 'readings'):
            _PREV_CACHE.clear()

try:
    from zoneinfo import ZoneInfo
    IST_TZ = ZoneInfo('Asia/Kolkata')
except Exception:
    IST_TZ = timezone(timedelta(hours=5, minutes=30))


def get_ist_now(now_utc: datetime = None) -> datetime:
    """Return current datetime in Asia/Kolkata (IST)."""
    if now_utc is not None:
        if now_utc.tzinfo is None:
            now_utc = now_utc.replace(tzinfo=timezone.utc)
        return now_utc.astimezone(IST_TZ)
    return datetime.now(IST_TZ)


def get_ist_today(now_utc: datetime = None) -> date:
    """Return current calendar date in IST (never UTC)."""
    return get_ist_now(now_utc).date()


VALID_GASES = ('Oxygen', 'Nitrogen', 'Argon')
GAUGE_PLATE = 'mmwc_plate'
GAUGE_DIRECT = 'direct_litres'
VALID_GAUGE_TYPES = (GAUGE_PLATE, GAUGE_DIRECT)
VALID_PRESSURE_UNITS = ('kg/cm2', 'bar', 'psi')

GAUGE_LABELS = {
    GAUGE_PLATE: 'mmWC with plate chart',
    GAUGE_DIRECT: 'Direct litres (dial in litres x 1000)',
}

GAUGE_UNITS = {
    GAUGE_PLATE: 'mmWC',
    GAUGE_DIRECT: 'L x 1000',
}

DEFAULT_FACTORS = {
    'Oxygen':   {'kg_per_litre': 1.1420, 'sm3_per_kg': 0.7700},
    'Nitrogen': {'kg_per_litre': 0.8080, 'sm3_per_kg': 0.8800},
    'Argon':    {'kg_per_litre': 1.3930, 'sm3_per_kg': 0.6170},
}

GAS_OUTPUT_MULTIPLIERS = {
    'Nitrogen': 0.90,
}

CHART_13K17VEN = {
    'Nitrogen': [
        (400.0, 767.0), (800.0, 1838.0), (1200.0, 2910.0), (1600.0, 3981.0),
        (2000.0, 5053.0), (2400.0, 6124.0), (2800.0, 7196.0), (3200.0, 8267.0),
        (3600.0, 9338.0), (4000.0, 10410.0), (4461.0, 11623.0),
    ],
    'Oxygen': [
        (400.0, 460.0), (800.0, 1213.0), (1200.0, 1972.0), (1600.0, 2730.0),
        (2000.0, 3489.0), (2400.0, 4248.0), (2800.0, 5007.0), (3200.0, 5765.0),
        (3600.0, 6524.0), (4000.0, 7283.0), (4400.0, 8042.0), (4800.0, 8800.0),
        (5200.0, 9559.0), (5600.0, 10318.0), (6000.0, 11076.0), (6299.0, 11623.0),
    ],
    'Argon': [
        (400.0, 330.0), (800.0, 936.0), (1200.0, 1556.0), (1600.0, 2176.0),
        (2000.0, 2796.0), (2400.0, 3416.0), (2800.0, 4036.0), (3200.0, 4656.0),
        (3600.0, 5276.0), (4000.0, 5896.0), (4400.0, 6516.0), (4800.0, 7136.0),
        (5200.0, 7756.0), (5600.0, 8376.0), (6000.0, 8996.0), (6400.0, 9616.0),
        (6800.0, 10236.0), (7200.0, 10856.0), (7600.0, 11476.0), (7709.0, 11623.0),
    ],
}

REQUIRED_TABLES = {
    'tank_level_models',
    'tank_level_chart_rows',
    'tank_level_factors',
    'tank_level_tanks',
    'tank_level_readings',
}


def tank_tables_installed() -> bool:
    """Return True only if all 5 tank_level_* tables exist in the configured DB (cached on Postgres)."""
    try:
        eng = db.engine
        if _cache_enabled():
            exp = _TABLES_CACHE.get(id(eng), 0.0)
            if time.monotonic() < exp:
                return True
        insp = sa.inspect(eng)
        existing = set(insp.get_table_names())
        ok = REQUIRED_TABLES.issubset(existing)
        if ok and _cache_enabled():
            with _CACHE_LOCK:
                _TABLES_CACHE[id(eng)] = time.monotonic() + 300.0
        return ok
    except Exception:
        return False


def normalize_gas_name(gas: str) -> str:
    g = (gas or '').strip().lower()
    if g in ('oxygen', 'o2', 'lox'):
        return 'Oxygen'
    if g in ('nitrogen', 'n2', 'lin'):
        return 'Nitrogen'
    if g in ('argon', 'ar', 'lar'):
        return 'Argon'
    return (gas or '').strip().capitalize()


def normalize_pressure_unit(unit: str) -> str:
    u = (unit or 'kg/cm2').strip()
    if u in ('kg/cm²', 'kg/cm2'):
        return 'kg/cm2'
    if u.lower() == 'bar':
        return 'bar'
    if u.lower() == 'psi':
        return 'psi'
    return 'kg/cm2'


def format_date_display(d) -> str:
    """Format a date object or YYYY-MM-DD string consistently as '28 Nov 2026'."""
    if not d:
        return ''
    if isinstance(d, str):
        try:
            d = datetime.strptime(d.strip(), '%Y-%m-%d').date()
        except ValueError:
            return d
    return d.strftime('%d %b %Y')


def format_reading_display(gauge_reading, gauge_unit: str, gauge_type_used: str = '') -> str:
    """Format stored gauge reading with its unit ('3,000 L' for direct L x 1000, '800 mmWC' for plate)."""
    if gauge_reading is None:
        return '—'
    val = float(gauge_reading)
    if gauge_type_used == GAUGE_DIRECT or gauge_unit == GAUGE_UNITS[GAUGE_DIRECT]:
        litres_equiv = val * 1000.0
        return f"{litres_equiv:,.0f} L"
    if abs(val - round(val)) < 1e-6:
        return f"{val:,.0f} {gauge_unit}"
    return f"{val:,.2f} {gauge_unit}".rstrip('0').rstrip('.')


def get_tank_full_kg(gas_name: str, gauge_type: str, chart_model: str = '13K17VEN', full_level_litres=None, factors_override=None, chart_rows_override=None):
    """Compute a tank's 100%-full capacity in kg (never exposes litres)."""
    canonical = normalize_gas_name(gas_name)
    if canonical not in VALID_GASES:
        return None
    full_l = float(full_level_litres) if (full_level_litres is not None and float(full_level_litres) > 0) else None
    if full_l is None and (gauge_type or GAUGE_PLATE) == GAUGE_PLATE:
        rows = chart_rows_override if chart_rows_override is not None else get_chart_rows(chart_model or '13K17VEN', canonical)
        if rows:
            full_l = float(rows[-1][1])
    if full_l is None or full_l <= 0:
        return None
    if factors_override is not None:
        kg_per_l = float(factors_override[0])
    else:
        kg_per_l, _ = get_gas_factors(canonical)
    output_mult = GAS_OUTPUT_MULTIPLIERS.get(canonical, 1.0)
    return round(full_l * kg_per_l * output_mult, 1)


def get_gas_factors(gas_name: str):
    """Fetch (kg_per_litre, sm3_per_kg) from cache/DB or defaults."""
    canonical = normalize_gas_name(gas_name)
    try:
        now = time.monotonic()
        if _cache_enabled():
            with _CACHE_LOCK:
                cached = _FACTORS_CACHE['data'] if now < _FACTORS_CACHE['expires_at'] else None
            if cached is not None:
                if canonical in cached:
                    return cached[canonical]
            else:
                all_rows = TankLevelFactor.query.all()
                mapping = {normalize_gas_name(r.gas): (float(r.kg_per_litre), float(r.sm3_per_kg)) for r in all_rows}
                with _CACHE_LOCK:
                    _FACTORS_CACHE['data'] = mapping
                    _FACTORS_CACHE['expires_at'] = now + 120.0
                if canonical in mapping:
                    return mapping[canonical]
        else:
            row = TankLevelFactor.query.filter(
                sa.func.lower(TankLevelFactor.gas) == canonical.lower()
            ).first()
            if row:
                return float(row.kg_per_litre), float(row.sm3_per_kg)
    except Exception:
        pass
    d = DEFAULT_FACTORS.get(canonical, {'kg_per_litre': 1.0, 'sm3_per_kg': 1.0})
    return float(d['kg_per_litre']), float(d['sm3_per_kg'])


def get_chart_rows(model_name: str, gas_name: str):
    """Return sorted [(mmwc, litres), ...] for model_name and gas (1 joined query, cached)."""
    canonical = normalize_gas_name(gas_name)
    model_key = (model_name or '13K17VEN').strip().upper()
    cache_key = (model_key, canonical.lower())
    try:
        now = time.monotonic()
        if _cache_enabled():
            with _CACHE_LOCK:
                hit = _CHARTS_CACHE.get(cache_key)
                if hit and now < hit[1]:
                    return list(hit[0])
        rows = (
            db.session.query(TankLevelChartRow.mmwc, TankLevelChartRow.litres)
            .join(TankLevelModel, TankLevelChartRow.model_id == TankLevelModel.id)
            .filter(
                sa.func.upper(TankLevelModel.model_name) == model_key,
                sa.func.lower(TankLevelChartRow.gas) == canonical.lower(),
            )
            .order_by(TankLevelChartRow.mmwc.asc())
            .all()
        )
        if rows and len(rows) >= 2:
            pts = [(float(r[0]), float(r[1])) for r in rows]
            if _cache_enabled():
                with _CACHE_LOCK:
                    _CHARTS_CACHE[cache_key] = (pts, now + 120.0)
            return list(pts)
    except Exception:
        pass
    if model_key == '13K17VEN' and canonical in CHART_13K17VEN:
        return list(CHART_13K17VEN[canonical])
    return []


def get_tank_meta(tank_id: int):
    """Fetch tank conversion metadata dict (cached 120s on Postgres to avoid per-keystroke DB round-trips)."""
    now = time.monotonic()
    if _cache_enabled():
        with _CACHE_LOCK:
            hit = _TANKS_CACHE.get(tank_id)
            if hit and now < hit[1]:
                return hit[0]
    tank = TankLevelTank.query.get(tank_id)
    meta = None
    if tank:
        meta = {
            'id': tank.id,
            'gas': tank.gas,
            'gauge_type': tank.gauge_type,
            'chart_model': tank.chart_model or '13K17VEN',
            'full_level_litres': float(tank.full_level_litres) if tank.full_level_litres is not None else None,
            'default_pressure_unit': tank.default_pressure_unit,
        }
    if _cache_enabled():
        with _CACHE_LOCK:
            _TANKS_CACHE[tank_id] = (meta, now + 120.0)
    return meta


def get_previous_valid_summary(tank_id: int, before_date: date):
    """Cached lightweight previous-reading summary for live preview net-change."""
    key = (tank_id, before_date.isoformat())
    now = time.monotonic()
    if _cache_enabled():
        with _CACHE_LOCK:
            hit = _PREV_CACHE.get(key)
            if hit and now < hit[1]:
                return hit[0]
    prev_r = get_previous_valid_reading(tank_id, before_date)
    summary = (
        SimpleNamespace(kg=float(prev_r.kg), reading_date=prev_r.reading_date)
        if (prev_r and prev_r.kg is not None)
        else None
    )
    if _cache_enabled():
        with _CACHE_LOCK:
            _PREV_CACHE[key] = (summary, now + 60.0)
    return summary


def parse_positive_decimal(raw_val, max_decimals: int = None, max_value: float = None, field_name: str = 'Reading'):
    """Validate strict positive float/Decimal input."""
    if raw_val is None or str(raw_val).strip() == '':
        return None, f"{field_name} is required."
    s = str(raw_val).strip()
    try:
        dec = Decimal(s)
    except (InvalidOperation, ValueError):
        return None, f"{field_name} must be a valid number."
    if not dec.is_finite():
        return None, f"{field_name} must be a finite number."
    if dec <= 0:
        return None, f"{field_name} must be above 0."
    if max_decimals is not None:
        exp = dec.as_tuple().exponent
        if isinstance(exp, int) and (-exp) > max_decimals:
            return None, f"{field_name} allows at most {max_decimals} decimal places."
    val = float(dec)
    if max_value is not None and val > max_value:
        return None, f"{field_name} must be {max_value:g} or below."
    return val, None


def validate_pressure(pressure_raw, pressure_unit: str):
    """Pressure is optional; when entered it must be >= 0 and does not alter kg/SM3."""
    p_unit = normalize_pressure_unit(pressure_unit)
    if pressure_raw is None or str(pressure_raw).strip() == '':
        return None, p_unit, None
    try:
        p_val = float(str(pressure_raw).strip())
    except (ValueError, TypeError):
        return None, p_unit, "Pressure must be a valid number."
    if p_val < 0:
        return None, p_unit, "Pressure must be 0 or more."
    return p_val, p_unit, None


def interpolate_plate_litres(chart_rows, reading_mmwc: float, full_level_override: float = None):
    """
    Linear interpolation on sorted [(mmwc, litres), ...].
    Returns (litres, status, flag_msg).
    - Below first row -> (None, 'below chart range', ...)
    - Exact max chart row (or full level) -> (full_litres, 'Full', None)
    - Above full level -> (full_litres, 'above full', ...)
    """
    if not chart_rows or len(chart_rows) < 2:
        return None, 'error', 'Chart data missing or incomplete.'

    min_mmwc, min_l = chart_rows[0]
    max_mmwc, max_l = chart_rows[-1]
    effective_full = float(full_level_override) if (full_level_override is not None and float(full_level_override) > 0) else max_l

    if reading_mmwc < min_mmwc:
        return None, 'below chart range', f"Below chart range (minimum {min_mmwc:g} mmWC); no kg or SM3 computed."

    if reading_mmwc > max_mmwc:
        return effective_full, 'above full', f"Above full level ({max_mmwc:g} mmWC)."

    if reading_mmwc == max_mmwc:
        return max_l, 'Full', None

    if reading_mmwc == min_mmwc:
        return min_l, 'ok', None

    for i in range(len(chart_rows) - 1):
        x1, l1 = chart_rows[i]
        x2, l2 = chart_rows[i + 1]
        if reading_mmwc == x1:
            return l1, 'ok', None
        if reading_mmwc == x2:
            if i + 1 == len(chart_rows) - 1:
                return l2, 'Full', None
            return l2, 'ok', None
        if x1 < reading_mmwc < x2:
            litres = l1 + ((reading_mmwc - x1) / (x2 - x1)) * (l2 - l1)
            if full_level_override is not None and float(full_level_override) > 0:
                if abs(litres - effective_full) < 1e-6:
                    return litres, 'Full', None
                if litres > effective_full:
                    return effective_full, 'above full', "Above tank full level."
            return litres, 'ok', None

    return effective_full, 'above full', f"Above full level ({max_mmwc:g} mmWC)."


def convert_tank_reading(
    gas: str,
    gauge_type: str,
    reading_raw,
    pressure_raw=None,
    pressure_unit: str = 'kg/cm2',
    chart_model: str = '13K17VEN',
    full_level_litres=None,
    factors_override=None,
    chart_rows_override=None,
):
    """
    Single server conversion function shared by live preview API, saving, and reports.
    Returns dict including internal `_litres` (must be stripped by HTTP/export serializers).
    """
    canonical_gas = normalize_gas_name(gas)
    if canonical_gas not in VALID_GASES:
        return {'status': 'error', 'error': 'Gas must be Oxygen, Nitrogen, or Argon.'}

    g_type = (gauge_type or GAUGE_PLATE).strip()
    if g_type not in VALID_GAUGE_TYPES:
        return {'status': 'error', 'error': 'Invalid gauge type.'}

    p_val, p_unit, p_err = validate_pressure(pressure_raw, pressure_unit)
    if p_err:
        return {'status': 'error', 'error': p_err}

    warnings = []
    model_used = (chart_model or '').strip() if g_type == GAUGE_PLATE else ''

    chart_rows = None
    if g_type == GAUGE_PLATE:
        reading_val, r_err = parse_positive_decimal(reading_raw, max_decimals=2, max_value=10000.0, field_name='Gauge reading')
        if r_err:
            return {'status': 'error', 'error': r_err}
        chart_rows = chart_rows_override if chart_rows_override is not None else get_chart_rows(model_used or '13K17VEN', canonical_gas)
        litres, status, flag_msg = interpolate_plate_litres(chart_rows, reading_val, full_level_override=full_level_litres)
        if status == 'error':
            return {'status': 'error', 'error': flag_msg}
        if flag_msg:
            warnings.append(flag_msg)
        model_used = model_used or '13K17VEN'
    else:
        reading_val, r_err = parse_positive_decimal(reading_raw, max_decimals=3, field_name='Dial reading')
        if r_err:
            return {'status': 'error', 'error': r_err}
        litres = reading_val * 1000.0
        full_val = float(full_level_litres) if (full_level_litres is not None and float(full_level_litres) > 0) else None
        if full_val is not None:
            if abs(litres - full_val) < 1e-6:
                status = 'Full'
            elif litres > full_val:
                status = 'above full'
                warnings.append("Above tank full level.")
            else:
                status = 'ok'
        else:
            status = 'ok'

    if factors_override is not None:
        kg_per_l, sm3_per_kg = float(factors_override[0]), float(factors_override[1])
    else:
        kg_per_l, sm3_per_kg = get_gas_factors(canonical_gas)

    output_mult = GAS_OUTPUT_MULTIPLIERS.get(canonical_gas, 1.0)
    full_kg = get_tank_full_kg(
        canonical_gas,
        g_type,
        chart_model=model_used or '13K17VEN',
        full_level_litres=full_level_litres,
        factors_override=(kg_per_l, sm3_per_kg),
        chart_rows_override=chart_rows,
    )
    kg = None
    sm3 = None
    out_litres = None
    if litres is not None:
        out_litres = litres * output_mult
        kg = litres * kg_per_l * output_mult
        sm3 = kg * sm3_per_kg
    pct_full = round((kg / full_kg) * 100.0, 1) if (kg is not None and full_kg and full_kg > 0) else None

    return {
        'status': status,
        'gas': canonical_gas,
        'gauge_type': g_type,
        'gauge_unit': GAUGE_UNITS[g_type],
        'gauge_reading': reading_val,
        'pressure_value': p_val,
        'pressure_unit': p_unit,
        '_litres': litres,
        'litres': round(out_litres, 1) if out_litres is not None else None,
        'litres_raw': out_litres,
        'kg': round(kg, 1) if kg is not None else None,
        'kg_raw': kg,
        'sm3': round(sm3, 1) if sm3 is not None else None,
        'sm3_raw': sm3,
        'full_kg': full_kg,
        'pct_full': pct_full,
        'chart_model_used': model_used or None,
        'kg_per_litre_used': kg_per_l,
        'sm3_per_kg_used': sm3_per_kg,
        'warnings': warnings,
        'hint': f"Read the {canonical_gas} scale" if g_type == GAUGE_DIRECT else '',
    }


def to_public_conversion_payload(calc: dict) -> dict:
    """Strip internal `_litres` / `litres_raw` keys before returning JSON to any API consumer."""
    return {k: v for k, v in calc.items() if k not in ('_litres', 'litres_raw')}


def format_net_change(current_kg, current_date: date, prev_reading, is_test: bool = False):
    """
    Compute dynamic net change from current_kg vs previous non-test reading with valid kg.
    Never stored in DB. Returns dict with change_kg, days_since, per_day_avg, label.
    """
    if is_test or current_kg is None or prev_reading is None or getattr(prev_reading, 'kg', None) is None:
        return {
            'change_kg': None,
            'days_since': None,
            'per_day_avg': None,
            'change_label': 'First valid reading' if (not is_test and current_kg is not None and prev_reading is None) else '',
            'prev_kg': None,
            'prev_date': None,
        }

    prev_kg = float(prev_reading.kg)
    diff = float(current_kg) - prev_kg
    days = max(1, (current_date - prev_reading.reading_date).days) if (current_date and prev_reading.reading_date) else None
    per_day = round(diff / days, 1) if days else None

    if diff < -0.05:
        label = 'Net decrease in period'
    elif diff > 0.05:
        label = 'Net increase in period'
    else:
        label = 'No change in period'

    return {
        'change_kg': round(diff, 1),
        'days_since': days,
        'per_day_avg': per_day,
        'change_label': label,
        'prev_kg': round(prev_kg, 1),
        'prev_date': prev_reading.reading_date.strftime('%Y-%m-%d') if prev_reading.reading_date else None,
    }


def get_previous_valid_reading(tank_id: int, before_date: date):
    """Fetch most recent earlier reading for tank_id where is_test is False and kg IS NOT NULL."""
    try:
        return (
            TankLevelReading.query
            .filter(TankLevelReading.tank_id == tank_id)
            .filter(TankLevelReading.reading_date < before_date)
            .filter(TankLevelReading.is_test.is_(False))
            .filter(TankLevelReading.kg.isnot(None))
            .order_by(TankLevelReading.reading_date.desc(), TankLevelReading.id.desc())
            .first()
        )
    except Exception:
        return None


def enrich_readings_with_net_change(readings_desc, all_valid_history=None):
    """
    Given a list of TankLevelReading objects (e.g. for reports), compute net_change dynamically
    using all non-test valid readings ordered chronologically per tank.
    Returns list of dicts (public, zero litres keys).
    """
    if not readings_desc:
        return []

    if all_valid_history is None:
        tank_ids = list({r.tank_id for r in readings_desc})
        all_valid_history = (
            TankLevelReading.query
            .filter(TankLevelReading.tank_id.in_(tank_ids))
            .filter(TankLevelReading.is_test.is_(False))
            .filter(TankLevelReading.kg.isnot(None))
            .order_by(TankLevelReading.tank_id.asc(), TankLevelReading.reading_date.asc(), TankLevelReading.id.asc())
            .all()
        )

    valid_by_tank = {}
    for h in all_valid_history:
        valid_by_tank.setdefault(h.tank_id, []).append(h)

    enriched = []
    for r in readings_desc:
        d = r.to_public_dict()
        prev_r = None
        if not r.is_test and r.kg is not None:
            for cand in valid_by_tank.get(r.tank_id, []):
                if cand.reading_date < r.reading_date:
                    prev_r = cand
                else:
                    break
        chg = format_net_change(float(r.kg) if r.kg is not None else None, r.reading_date, prev_r, is_test=bool(r.is_test))
        d['change_kg'] = chg['change_kg']
        d['days_since'] = chg['days_since']
        d['per_day_avg'] = chg['per_day_avg']
        d['change_label'] = chg['change_label']
        enriched.append(d)

    return enriched


def parse_chart_csv(csv_text: str):
    """Parse mmwc,litres CSV lines (or gas,mmwc,litres) and validate strict monotonicity."""
    rows = []
    for idx, line in enumerate((csv_text or '').splitlines(), 1):
        clean = line.strip()
        if not clean or clean.startswith('#'):
            continue
        parts = [p.strip() for p in clean.split(',')]
        if len(parts) < 2:
            return None, f"Line {idx}: expected at least 2 columns (mmwc, litres)."
        if parts[0].lower() in ('mmwc', 'gas'):
            continue
        try:
            if len(parts) >= 3:
                mmwc_val = float(parts[1])
                litres_val = float(parts[2])
                gas_val = normalize_gas_name(parts[0])
            else:
                mmwc_val = float(parts[0])
                litres_val = float(parts[1])
                gas_val = None
        except ValueError:
            return None, f"Line {idx}: invalid numeric values in '{clean}'."
        if mmwc_val <= 0 or litres_val <= 0:
            return None, f"Line {idx}: mmWC and litres must be positive."
        rows.append((gas_val, mmwc_val, litres_val))

    if len(rows) < 2:
        return None, "Chart must contain at least 2 calibration rows."

    # Validate strict increasing per gas (or default group)
    by_gas = {}
    for g, m, l in rows:
        by_gas.setdefault(g, []).append((m, l))
    for g, pts in by_gas.items():
        if len(pts) < 2:
            return None, f"Gas '{g or 'default'}' must have at least 2 calibration rows."
        pts.sort(key=lambda x: x[0])
        for i in range(len(pts) - 1):
            if pts[i + 1][0] <= pts[i][0]:
                return None, f"mmWC values must be strictly increasing ({pts[i][0]} >= {pts[i+1][0]})."
            if pts[i + 1][1] <= pts[i][1]:
                return None, f"Litres values must be strictly increasing ({pts[i][1]} >= {pts[i+1][1]})."
    return by_gas, None
