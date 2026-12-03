"""
The Dashboard's Denied per month must equal the half-yearly report's (Final Rejection + Resub Rejected), the
reference definition (Claim Cycle V2). Runs against the live database, so it compares the two calculations on the
same data rather than pinned numbers. Skips if the report scripts or the database are not available.

    cd backend && python -m pytest tests/test_denial_matches_report.py -q
"""
import importlib.util
import os
import sys
from datetime import date
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
SCRIPTS = Path(os.environ.get("REPORT_SCRIPTS", Path(__file__).resolve().parents[2] / "report-scripts"))
GEN = SCRIPTS / "half_yearly_report_generator.py"
FACILITIES = ("ALNOOR-DEIRA", "ALNOOR-QUSAIS", "DHA-F-0001604", "SABAH-ALNOOR-MED")
D0, D1 = date(2026, 1, 1), date(2026, 6, 30)


@pytest.fixture(scope="module")
def env():
    if not GEN.exists():
        pytest.skip(f"report generator not found at {GEN}")
    try:
        from app.database import SessionLocal, engine
        db = SessionLocal()
        db.execute(__import__("sqlalchemy").text("SELECT 1"))
    except Exception as e:
        pytest.skip(f"database not available: {e}")
    sys.path.insert(0, str(SCRIPTS))
    spec = importlib.util.spec_from_file_location("hy_report", GEN)
    mod = importlib.util.module_from_spec(spec)
    old_argv = sys.argv; sys.argv = [str(GEN)]
    try:
        spec.loader.exec_module(mod)
    finally:
        sys.argv = old_argv
    mod.period_start, mod.period_end = D0, D1
    yield db, engine, mod
    db.close()


@pytest.mark.parametrize("code", FACILITIES)
def test_dashboard_denied_matches_report(env, code):
    from sqlalchemy import text
    from app.routers import dashboard
    db, engine, mod = env
    fid = db.execute(text("SELECT id FROM facilities WHERE facility_code = :c"), {"c": code}).scalar()
    if fid is None:
        pytest.skip(f"{code} not in this database")
    with engine.connect() as conn:
        _, monthly = mod.get_period_data(conn, fid)
    report = {r.month_dt.strftime("%Y-%m"): float(r.final_rejection) + float(r.resub_rejected) for r in monthly}
    app = {m["month"]: m["denied"] for m in dashboard._build(db, fid, D0, D1)["months"]}
    db.rollback()
    bad = {m: (round(report[m], 2), app.get(m)) for m in report if abs(report[m] - app.get(m, 0)) > 1.0}
    assert not bad, f"{code}: month -> (report, dashboard) differ: {bad}"
