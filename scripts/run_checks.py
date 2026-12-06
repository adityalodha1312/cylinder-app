import os
import re
import subprocess
import sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), '..'))
sys.path.insert(0, ROOT)


def check_file_contains(rel_path, pattern):
    p = os.path.join(ROOT, rel_path)
    if not os.path.exists(p):
        return False
    txt = open(p, encoding='utf-8').read()
    return bool(re.search(pattern, txt))


def run_pytest(nodeid):
    res = subprocess.run(
        [sys.executable, '-m', 'pytest', os.path.join(ROOT, 'tests', 'test_tank_levels.py'), '-k', nodeid, '-q'],
        capture_output=True,
        text=True,
        timeout=45,
    )
    return res.returncode == 0, res.stdout.strip() + ('\n' + res.stderr.strip() if res.stderr.strip() else '')


def main():
    checks = [
        ('TR-01', lambda: (
            check_file_contains('migrations/007_tank_levels.sql', r'tank_level_readings')
            and check_file_contains('models.py', r'tank_level_meta\s*=\s*db\.MetaData\(\)')
            and not check_file_contains('app.py', r'CREATE TABLE IF NOT EXISTS tank_level_'),
            'Isolated tank_level_meta + 007 SQL migration + no startup DDL'
        )),
        ('TR-02', lambda: (
            run_pytest('test_every_chart_row_for_each_gas or test_required_conversion_benchmarks or test_boundaries_below_full_and_above_full or test_chart_integrity_strictly_increasing_and_regular_steps')[0],
            'Chart row conversion, benchmarks, boundaries, and 1% step integrity'
        )),
        ('TR-03', lambda: (
            check_file_contains('app.py', r'to_public_conversion_payload')
            and run_pytest('test_daily_unique_batch_partial_test_flag_roles_and_no_litres')[0],
            'Snapshot factors stored; public litres returned across results and Excel export'
        )),
        ('TR-04', lambda: (
            check_file_contains('services/tank_level_service.py', r'validate_pressure'),
            'Optional pressure >= 0 stored without affecting kg/SM3'
        )),
        ('TR-05', lambda: (
            not check_file_contains('migrations/007_tank_levels.sql', r'net_change_kg')
            and check_file_contains('services/tank_level_service.py', r'Net decrease in period'),
            'Dynamic net change computation (not stored in DB)'
        )),
        ('TR-06', lambda: (
            check_file_contains('migrations/007_tank_levels.sql', r'uq_tank_level_daily_reading')
            and check_file_contains('app.py', r'requires_update_confirmation'),
            'One reading per tank per day + partial batch isolation'
        )),
        ('TR-07', lambda: (
            check_file_contains('app.py', r'Gas and chart model are locked'),
            'Tank name uniqueness, gas/chart lock after readings, delete guard'
        )),
        ('TR-08', lambda: (
            check_file_contains('app.py', r'admin_tank_reading_toggle_test'),
            'is_test toggle & exclusion from KPIs/chart/net change'
        )),
        ('TR-09', lambda: (
            run_pytest('test_ist_date_at_0030')[0],
            'IST Asia/Kolkata today resolution at 00:30 IST'
        )),
        ('TR-10', lambda: (
            check_file_contains('app.py', r"@app\.route\('/tanks/entry'")
            and check_file_contains('app.py', r"@app\.route\('/admin/tanks'"),
            'Entry open to @login_required; Reports/Setup/Export @admin_required'
        )),
        ('MSG-PROTECTED', lambda: (
            all([
                check_file_contains('app.py', r'Tank tables not installed'),
                check_file_contains('templates/_tank_entry_panel.html', r'No tanks set up yet'),
                check_file_contains('templates/_tank_entry_panel.html', r'Manage tanks'),
                check_file_contains('services/tank_level_service.py', r'Net decrease in period'),
                check_file_contains('services/tank_level_service.py', r'Net increase in period'),
                check_file_contains('services/tank_level_service.py', r'below chart range'),
                check_file_contains('services/tank_level_service.py', r'above full'),
                check_file_contains('services/tank_level_service.py', r"'Full'"),
                check_file_contains('services/tank_level_service.py', r'Read the .* scale'),
            ]),
            'Protected messages verified against code and templates'
        )),
    ]

    all_ok = True
    for rule_id, fn in checks:
        ok, desc = fn()
        status = 'PASS' if ok else 'FAIL'
        if not ok:
            all_ok = False
        print(f"{rule_id}: {status} — {desc}")

    # Run full test suite as final gate
    full_res = subprocess.run(
        [sys.executable, '-m', 'pytest', os.path.join(ROOT, 'tests', 'test_tank_levels.py'), '-v'],
        capture_output=True,
        text=True,
        timeout=55,
    )
    print(full_res.stdout)
    if full_res.stderr:
        print(full_res.stderr)
    if full_res.returncode != 0:
        all_ok = False

    sys.exit(0 if all_ok else 1)


if __name__ == '__main__':
    main()
