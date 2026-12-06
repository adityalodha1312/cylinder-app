import os
import json
from datetime import datetime, date, timezone
from io import BytesIO
import pytest
from flask import Flask
from openpyxl import load_workbook

from db import db
from models import (
    tank_level_meta,
    TankLevelModel,
    TankLevelChartRow,
    TankLevelFactor,
    TankLevelTank,
)
from services.tank_level_service import (
    CHART_13K17VEN,
    DEFAULT_FACTORS,
    GAS_OUTPUT_MULTIPLIERS,
    GAUGE_PLATE,
    GAUGE_DIRECT,
    convert_tank_reading,
    to_public_conversion_payload,
    get_ist_today,
)
import app as main_app_mod


def _collect_keys(obj):
    keys = set()
    if isinstance(obj, dict):
        for k, v in obj.items():
            keys.add(k)
            keys |= _collect_keys(v)
    elif isinstance(obj, list):
        for x in obj:
            keys |= _collect_keys(x)
    return keys


@pytest.fixture()
def tank_client():
    tapp = Flask(
        __name__,
        template_folder=os.path.join(main_app_mod.app.root_path, main_app_mod.app.template_folder),
        static_folder=os.path.join(main_app_mod.app.root_path, main_app_mod.app.static_folder),
    )
    tapp.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///:memory:'
    tapp.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
    tapp.config['TESTING'] = True
    tapp.secret_key = 'tank-rebuild-test'
    tapp.context_processor(main_app_mod.static_version_processor)
    tapp.jinja_env.globals['is_gas_bank'] = main_app_mod.is_gas_bank
    db.init_app(tapp)

    for rule in main_app_mod.app.url_map.iter_rules():
        if any(p in rule.rule for p in ('/tanks', '/api/tanks', '/admin/tanks', '/admin/tank_levels', '/api/admin/tanks')):
            if rule.rule == '/admin/tanks/update':
                continue
            vf = main_app_mod.app.view_functions[rule.endpoint]
            methods = [m for m in rule.methods if m not in ('HEAD', 'OPTIONS')]
            tapp.add_url_rule(rule.rule, endpoint=rule.endpoint, view_func=vf, methods=methods)

    with tapp.app_context():
        db.metadata.create_all(db.engine)
        tank_level_meta.create_all(db.engine)
        for g, f in DEFAULT_FACTORS.items():
            db.session.add(TankLevelFactor(gas=g, kg_per_litre=f['kg_per_litre'], sm3_per_kg=f['sm3_per_kg']))
        m = TankLevelModel(model_name='13K17VEN', description='Seeded 13K17VEN')
        db.session.add(m)
        db.session.flush()
        for g, pts in CHART_13K17VEN.items():
            for mv, lv in pts:
                db.session.add(TankLevelChartRow(model_id=m.id, gas=g, mmwc=mv, litres=lv))
        db.session.commit()
        yield tapp.test_client()


def test_every_chart_row_for_each_gas():
    """Verify exact conversion at every chart row for Oxygen, Nitrogen (90%), and Argon."""
    for gas, rows in CHART_13K17VEN.items():
        kf = DEFAULT_FACTORS[gas]['kg_per_litre']
        sf = DEFAULT_FACTORS[gas]['sm3_per_kg']
        mult = GAS_OUTPUT_MULTIPLIERS.get(gas, 1.0)
        for idx, (mmwc, litres) in enumerate(rows):
            res = convert_tank_reading(gas=gas, gauge_type=GAUGE_PLATE, reading_raw=mmwc, chart_model='13K17VEN')
            expected_status = 'Full' if idx == len(rows) - 1 else 'ok'
            assert res['status'] == expected_status
            assert res['_litres'] == pytest.approx(litres, abs=0.01)
            expected_kg = litres * kf * mult
            expected_sm3 = expected_kg * sf
            assert res['kg'] == pytest.approx(round(expected_kg, 1), abs=0.1)
            assert res['sm3'] == pytest.approx(round(expected_sm3, 1), abs=0.1)


def test_required_conversion_benchmarks():
    """Verify N2 (with 0.90 multiplier), Ar 5000, and Direct litres (O2 & N2)."""
    n2_2000 = convert_tank_reading(gas='Nitrogen', gauge_type=GAUGE_PLATE, reading_raw=2000)
    assert n2_2000['gauge_reading'] == pytest.approx(2000.0, abs=0.01)
    assert n2_2000['_litres'] == pytest.approx(5053.0, abs=0.01)
    assert n2_2000['kg'] == pytest.approx(3674.5, abs=0.1)
    assert n2_2000['sm3'] == pytest.approx(3233.6, abs=0.1)

    n2_2900 = convert_tank_reading(gas='Nitrogen', gauge_type=GAUGE_PLATE, reading_raw=2900)
    assert n2_2900['_litres'] == pytest.approx(7463.75, abs=0.01)
    assert n2_2900['kg'] == pytest.approx(5427.6, abs=0.1)
    assert n2_2900['sm3'] == pytest.approx(4776.3, abs=0.1)

    ar_5000 = convert_tank_reading(gas='Argon', gauge_type=GAUGE_PLATE, reading_raw=5000)
    assert ar_5000['_litres'] == pytest.approx(7446.0, abs=0.01)
    assert ar_5000['kg'] == pytest.approx(10372.3, abs=0.1)
    assert ar_5000['sm3'] == pytest.approx(6399.7, abs=0.1)

    n2_2100 = convert_tank_reading(gas='Nitrogen', gauge_type=GAUGE_PLATE, reading_raw=2100)
    assert n2_2100['kg'] == pytest.approx(3869.2, abs=0.1)
    assert n2_2100['sm3'] == pytest.approx(3404.9, abs=0.1)

    dir_43 = convert_tank_reading(gas='Oxygen', gauge_type=GAUGE_DIRECT, reading_raw=4.3, full_level_litres=10000)
    assert dir_43['_litres'] == pytest.approx(4300.0, abs=0.01)
    assert dir_43['kg'] == pytest.approx(4910.6, abs=0.1)
    assert dir_43['sm3'] == pytest.approx(3781.2, abs=0.1)

    n2_dir = convert_tank_reading(gas='Nitrogen', gauge_type=GAUGE_DIRECT, reading_raw=5.0, full_level_litres=10000)
    assert n2_dir['gauge_reading'] == pytest.approx(5.0, abs=0.01)
    assert n2_dir['kg'] == pytest.approx(3636.0, abs=0.1)
    assert n2_dir['sm3'] == pytest.approx(3199.7, abs=0.1)


def test_boundaries_below_full_and_above_full():
    """Verify below first row, exact full, and above full."""
    below = convert_tank_reading(gas='Oxygen', gauge_type=GAUGE_PLATE, reading_raw=399)
    assert below['status'] == 'below chart range'
    assert below['_litres'] is None and below['kg'] is None and below['sm3'] is None

    exact_full = convert_tank_reading(gas='Nitrogen', gauge_type=GAUGE_PLATE, reading_raw=4461)
    assert exact_full['status'] == 'Full'
    assert exact_full['_litres'] == pytest.approx(11623.0, abs=0.01)

    above_plate = convert_tank_reading(gas='Oxygen', gauge_type=GAUGE_PLATE, reading_raw=6500)
    assert above_plate['status'] == 'above full'
    assert above_plate['warnings']

    above_direct = convert_tank_reading(gas='Oxygen', gauge_type=GAUGE_DIRECT, reading_raw=10.5, full_level_litres=10000)
    assert above_direct['status'] == 'above full'
    assert above_direct['_litres'] == pytest.approx(10500.0, abs=0.01)


def test_chart_integrity_strictly_increasing_and_regular_steps():
    """Verify litres strictly increase and interior 400-mmWC steps are within 1% of usual step."""
    usual_steps = {'Nitrogen': 1071.0, 'Oxygen': 759.0, 'Argon': 620.0}
    for gas, usual in usual_steps.items():
        rows = CHART_13K17VEN[gas]
        for i in range(len(rows) - 1):
            assert rows[i + 1][0] > rows[i][0]
            assert rows[i + 1][1] > rows[i][1]
        # Interior 400-mmWC steps after first row (from 800..4000 / 6000 / 7600)
        for i in range(1, len(rows) - 2):
            dm = rows[i + 1][0] - rows[i][0]
            dl = rows[i + 1][1] - rows[i][1]
            assert dm == 400.0
            assert abs(dl - usual) / usual <= 0.01, f"{gas} step {rows[i]}->{rows[i+1]} delta {dl} vs {usual}"


def test_ist_date_at_0030():
    """At 00:30 IST (19:00 UTC previous day), IST today must already be the new calendar day."""
    utc_dt = datetime(2026, 11, 27, 19, 0, 0, tzinfo=timezone.utc)
    assert get_ist_today(utc_dt) == date(2026, 11, 28)


def test_daily_unique_batch_partial_test_flag_roles_and_no_litres(tank_client):
    """Test one-per-day Update, partial batch save, test exclusion, route roles, and no litres in responses."""
    # Unauthenticated blocked
    assert tank_client.get('/tanks/entry').status_code == 302
    assert tank_client.get('/api/tanks/active_list').status_code == 401

    # Admin creates fake tanks
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'adm1', 'role': 'owner', 'name': 'Admin'}
    tank_client.post('/admin/tank_levels/tanks/create', data={
        'name': 'Fake-N2', 'gas': 'Nitrogen', 'gauge_type': GAUGE_PLATE,
        'chart_model': '13K17VEN', 'default_pressure_unit': 'kg/cm2', 'display_order': 1
    })
    tank_client.post('/admin/tank_levels/tanks/create', data={
        'name': 'Fake-O2', 'gas': 'Oxygen', 'gauge_type': GAUGE_DIRECT,
        'full_level_litres': '10000', 'default_pressure_unit': 'bar', 'display_order': 2
    })
    t_n2 = TankLevelTank.query.filter_by(name='Fake-N2').first()
    t_o2 = TankLevelTank.query.filter_by(name='Fake-O2').first()

    # Worker role checks
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'drv1', 'role': 'driver', 'name': 'Driver'}
    assert tank_client.get('/tanks/entry').status_code == 200
    assert tank_client.get('/admin/tanks').status_code in (302, 403)
    assert tank_client.get('/admin/tanks/export').status_code in (302, 403)
    assert tank_client.post('/admin/tank_levels/tanks/delete', data={'tank_id': t_n2.id}).status_code in (302, 403)

    # One reading per day + Update it
    r1 = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_n2.id, 'reading_date': '2026-11-20', 'reading': 2900, 'pressure': 8.5
    })
    assert r1.status_code == 200 and r1.get_json()['success'] is True

    r_dup = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_n2.id, 'reading_date': '2026-11-20', 'reading': 2800
    })
    assert r_dup.get_json()['requires_update_confirmation'] is True

    r_upd = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_n2.id, 'reading_date': '2026-11-20', 'reading': 2900, 'allow_update': True
    })
    assert r_upd.get_json()['success'] is True

    # Test reading excluded from net change
    r_test = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_n2.id, 'reading_date': '2026-11-21', 'reading': 3200
    })
    test_id = r_test.get_json()['reading']['id']
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'adm1', 'role': 'owner', 'name': 'Admin'}
    tank_client.post(f'/admin/tanks/reading/{test_id}/toggle-test', json={})

    r_next = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_n2.id, 'reading_date': '2026-11-22', 'reading': 2100
    })
    d_next = r_next.get_json()['reading']
    assert d_next['days_since'] == 2
    assert d_next['change_label'] == 'Net decrease in period'
    assert d_next['gauge_reading'] == pytest.approx(2100.0, abs=0.01)
    assert d_next['change_kg'] == pytest.approx(-1558.3, abs=0.2)

    # Batch save with one bad row -> good row saves
    r_batch = tank_client.post('/api/tanks/readings/batch-save', json={
        'reading_date': '2026-11-22',
        'readings': [
            {'tank_id': t_o2.id, 'reading': 4.3, 'pressure': 5.0},
            {'tank_id': t_n2.id, 'reading': -10},
        ]
    })
    bd = r_batch.get_json()
    assert bd['saved_count'] == 1 and bd['failed_count'] == 1

    # Public litres included for all gases; internal _litres/litres_raw/full_level_litres remain stripped
    r_calc = tank_client.post('/api/tanks/calculate', json={'tank_id': t_n2.id, 'reading': 2900})
    assert r_calc.get_json()['litres'] == pytest.approx(6717.4, abs=0.1)
    r_list = tank_client.get('/api/tanks/active_list?date=2026-11-22')
    for payload in (r1.get_json(), r_next.get_json(), bd, r_calc.get_json(), r_list.get_json()):
        assert not (_collect_keys(payload) & {'_litres', 'litres_raw', 'full_level_litres'})
    assert r_next.get_json()['reading']['litres'] == pytest.approx(4788.7, abs=0.1)

    r_exp = tank_client.get('/admin/tanks/export')
    wb = load_workbook(BytesIO(r_exp.data))
    hdrs = [c.value for c in wb.active[1]]
    assert 'Quantity (L)' in hdrs
    assert 'Test Flag' in hdrs


def test_admin_tanks_hub_three_tabs_and_default_daily_entry(tank_client):
    """Opening /admin/tanks renders 3 tabs (Daily Entry, Reports, Setup) defaulting to Daily Entry."""
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'adm1', 'role': 'owner', 'name': 'Admin'}

    r_default = tank_client.get('/admin/tanks')
    assert r_default.status_code == 200
    html_def = r_default.get_data(as_text=True)
    assert 'Daily Entry' in html_def
    assert 'Reports' in html_def
    assert 'Setup' in html_def
    assert 'id="tk-tab-btn-entry" class="tk-tab active"' in html_def
    assert 'id="tk-panel-entry"' in html_def
    assert 'id="tk-panel-report"' in html_def
    assert 'id="tk-panel-setup"' in html_def
    assert 'id="te-pc-tbody"' in html_def
    assert 'No tanks set up yet' in html_def
    assert 'history.pushState' in html_def
    assert 'toggleTestFlag(' in html_def
    assert 'Confirm test?' not in html_def
    assert "cache: 'no-store'" in html_def
    assert 'is-collapsed' in html_def
    assert 'te-gauge-box' in html_def
    assert 'Pressure (optional)' in html_def
    assert 'Already saved (tap to overwrite)' not in html_def
    assert 'All ${total} saved' in html_def
    assert 'id="te-keypad"' in html_def
    assert 'inputmode="none"' in html_def

    r_rep = tank_client.get('/admin/tanks?tab=report')
    assert r_rep.status_code == 200
    assert 'id="tk-tab-btn-report" class="tk-tab active"' in r_rep.get_data(as_text=True)

    r_set = tank_client.get('/admin/tanks?tab=setup')
    assert r_set.status_code == 200
    assert 'id="tk-tab-btn-setup" class="tk-tab active"' in r_set.get_data(as_text=True)

    # Reports JSON API + Excel gas filter
    tank_client.post('/admin/tank_levels/tanks/create', data={
        'name': 'Rep-O2', 'gas': 'Oxygen', 'gauge_type': GAUGE_DIRECT,
        'full_level_litres': '10000', 'default_pressure_unit': 'kg/cm2'
    })
    tank_client.post('/admin/tank_levels/tanks/create', data={
        'name': 'Rep-N2', 'gas': 'Nitrogen', 'gauge_type': GAUGE_PLATE,
        'chart_model': '13K17VEN', 'default_pressure_unit': 'kg/cm2'
    })
    t_o2 = TankLevelTank.query.filter_by(name='Rep-O2').first()
    t_n2 = TankLevelTank.query.filter_by(name='Rep-N2').first()
    tank_client.post('/api/tanks/reading/save', json={'tank_id': t_o2.id, 'reading_date': '2026-11-28', 'reading': 3})
    tank_client.post('/api/tanks/reading/save', json={'tank_id': t_n2.id, 'reading_date': '2026-11-28', 'reading': 800})

    rep_all = tank_client.get('/api/admin/tanks/reports?from_date=2026-11-01&to_date=2026-11-30')
    assert rep_all.status_code == 200
    rj = rep_all.get_json()
    assert not (_collect_keys(rj) & {'_litres', 'litres_raw', 'full_level_litres'})
    assert rj['has_period_changes'] is False
    o2_row = [x for x in rj['readings'] if x['tank_name'] == 'Rep-O2'][0]
    n2_row = [x for x in rj['readings'] if x['tank_name'] == 'Rep-N2'][0]
    assert o2_row['reading_display'] == '3,000 L'
    assert o2_row['litres'] == pytest.approx(3000.0, abs=0.1)
    assert n2_row['litres'] == pytest.approx(1654.2, abs=0.1)
    assert o2_row['reading_date_fmt'] == '28 Nov 2026'

    rep_oxy = tank_client.get('/api/admin/tanks/reports?from_date=2026-11-01&to_date=2026-11-30&gas=Oxygen')
    assert all(x['tank_gas'] == 'Oxygen' for x in rep_oxy.get_json()['readings'])

    exp_oxy = tank_client.get('/admin/tanks/export?from_date=2026-11-01&to_date=2026-11-30&gas=Oxygen')
    wb_oxy = load_workbook(BytesIO(exp_oxy.data))
    rows_oxy = list(wb_oxy.active.iter_rows(min_row=2, values_only=True))
    assert len(rows_oxy) == 1 and rows_oxy[0][1] == 'Rep-O2' and rows_oxy[0][3] == '3,000 L'

    setup_res = tank_client.get('/api/admin/tanks/setup_data')
    assert setup_res.status_code == 200 and len(setup_res.get_json()['tanks_setup']) == 2

    # Save a second reading on 2026-11-30 for Rep-O2 and verify 1-click toggle-test lifecycle
    r2_save = tank_client.post('/api/tanks/reading/save', json={'tank_id': t_o2.id, 'reading_date': '2026-11-30', 'reading': 4.0})
    r2_id = r2_save.get_json()['reading']['id']

    # Non-admin rejected
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'drv1', 'role': 'driver', 'name': 'Driver'}
    assert tank_client.post(f'/admin/tanks/reading/{r2_id}/toggle-test', json={}).status_code == 403

    # Admin marks as test in 1 click (JSON empty body)
    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'adm1', 'role': 'owner', 'name': 'Admin'}
    assert tank_client.post('/admin/tanks/reading/999999/toggle-test', json={}).status_code == 404

    t_on = tank_client.post(f'/admin/tanks/reading/{r2_id}/toggle-test', json={})
    assert t_on.status_code == 200 and t_on.get_json()['is_test'] is True

    rep_test = tank_client.get('/api/admin/tanks/reports?from_date=2026-11-01&to_date=2026-11-30').get_json()
    assert rep_test['has_period_changes'] is False
    o2_stock = [s for s in rep_test['per_tank_stock'] if s['tank_id'] == t_o2.id][0]
    assert o2_stock['last_read_date'] == '2026-11-28'
    assert len([c for c in rep_test['chart_readings'] if c['tank_id'] == t_o2.id]) == 1

    # Excel export includes the row marked 'Test' with empty change
    exp_t = tank_client.get('/admin/tanks/export?from_date=2026-11-01&to_date=2026-11-30&gas=Oxygen')
    wb_t = load_workbook(BytesIO(exp_t.data))
    rows_t = list(wb_t.active.iter_rows(min_row=2, values_only=True))
    row_30 = [rw for rw in rows_t if rw[0] == '30 Nov 2026'][0]
    assert row_30[5] == pytest.approx(4000.0, abs=0.1)
    assert row_30[11] == 'Test' and row_30[8] in ('', None)

    # Admin unmarks in 1 click (empty POST with X-Requested-With) -> restored cleanly
    t_off = tank_client.post(
        f'/admin/tanks/reading/{r2_id}/toggle-test',
        headers={'X-Requested-With': 'XMLHttpRequest', 'Accept': 'application/json'},
    )
    assert t_off.status_code == 200 and t_off.get_json()['is_test'] is False
    rep_restored = tank_client.get('/api/admin/tanks/reports?from_date=2026-11-01&to_date=2026-11-30').get_json()
    assert rep_restored['has_period_changes'] is True
    o2_stock2 = [s for s in rep_restored['per_tank_stock'] if s['tank_id'] == t_o2.id][0]
    assert o2_stock2['last_read_date'] == '2026-11-30'

    # Updating a test reading from Daily Entry clears is_test back to False
    tank_client.post(f'/admin/tanks/reading/{r2_id}/toggle-test', json={})
    r2_upd = tank_client.post('/api/tanks/reading/save', json={
        'tank_id': t_o2.id, 'reading_date': '2026-11-30', 'reading': 4.5, 'allow_update': True
    })
    assert r2_upd.get_json()['reading']['is_test'] is False

    # Alias and worker entry
    r_alias = tank_client.get('/admin/tanks/daily')
    assert r_alias.status_code == 302
    assert '/admin/tanks?tab=entry' in r_alias.headers['Location']

    with tank_client.session_transaction() as sess:
        sess['user'] = {'username': 'drv1', 'role': 'driver', 'name': 'Driver'}
    r_worker = tank_client.get('/tanks/entry')
    assert r_worker.status_code == 200
    worker_html = r_worker.get_data(as_text=True)
    assert 'No tanks set up yet' in worker_html
    assert 'id="te-keypad"' in worker_html
    assert 'href="/scan"' in worker_html
    # Driver scan page shows Tank Entry link
    with tank_client.application.test_request_context('/scan'):
        from flask import render_template
        scan_html = render_template(
            'scan.html',
            user={'username': 'drv1', 'role': 'driver', 'name': 'Driver'},
            customers=[], fill_required=True, gas_types=[]
        )
        assert 'href="/tanks/entry"' in scan_html
        assert 'Tank Entry' in scan_html
        assert 'Daily Tank Entry' in scan_html
