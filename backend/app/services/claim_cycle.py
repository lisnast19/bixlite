"""
claim_cycle.py — precomputed per-claim ingredients of the Claim Cycle V2 figures (Dashboard, Analytics).

One row per (facility, claim) that has an original submission: original treatment date, latest submission id,
original / latest resubmission / latest reconciliation net, and the claim's RA totals (count, paid, latest RA net and
date, latest denial code). The date-dependent parts (21-day window, Denied vs In progress) are still worked out at
query time from these columns, so the table only has to change when claims or remittances change.

A background thread checks every few minutes whether claims/remittances changed (Postgres row-change counters) and
rebuilds the table in one go (build a new table, swap it in), then clears the Dashboard/Analytics caches.
"""
from __future__ import annotations

import threading
import time

from sqlalchemy import text

CHECK_EVERY = 300
_lock = threading.Lock()
_state = {"sig": None, "built": None, "secs": None}

_BUILD = """
CREATE TABLE claim_cycle_new AS
WITH ca AS (
  SELECT facility_id, claim_id,
         (array_agg(id ORDER BY submission_date DESC NULLS LAST, id DESC))[1] lid,
         (array_agg(coalesce(net_amount, 0) ORDER BY id) FILTER (WHERE resubmission_key = ''))[1] onet,
         (array_agg(encounter_start ORDER BY id) FILTER (WHERE resubmission_key = ''))[1] enc0,
         (array_agg(net_amount ORDER BY id DESC) FILTER (WHERE resubmission_key NOT IN ('', 'reconciliation')))[1] resub_net,
         (array_agg(net_amount ORDER BY id DESC) FILTER (WHERE resubmission_key = 'reconciliation'))[1] recons_net
  FROM claims GROUP BY 1, 2),
p AS (   -- every RA row counts (the same RA file id is reused across a claim's RAs)
  SELECT facility_id, claim_id, count(*) ra_n, sum(coalesce(paid_amount, 0)) paid,
         (array_agg(coalesce(net_amount, 0) ORDER BY id DESC))[1] lnet,
         (array_agg(remittance_date::date ORDER BY id DESC))[1] last_ra,
         (array_agg(nullif(denial_code, '') ORDER BY remittance_date DESC, id DESC) FILTER (WHERE nullif(denial_code, '') IS NOT NULL))[1] dcode,
         (array_agg(denial_description ORDER BY remittance_date DESC, id DESC) FILTER (WHERE nullif(denial_code, '') IS NOT NULL))[1] ddesc
  FROM remittances GROUP BY 1, 2)
SELECT ca.*, p.ra_n, p.paid, p.lnet, p.last_ra, p.dcode, p.ddesc
FROM ca LEFT JOIN p ON p.facility_id = ca.facility_id AND p.claim_id = ca.claim_id
WHERE ca.enc0 IS NOT NULL
"""

_SIG = """SELECT coalesce(sum(n_tup_ins + n_tup_upd + n_tup_del), 0) FROM pg_stat_user_tables
          WHERE relname IN ('claims', 'remittances')"""


def exists(db) -> bool:
    return bool(db.execute(text("SELECT to_regclass('claim_cycle') IS NOT NULL")).scalar())


def rebuild(db=None) -> float:
    """Rebuild the table (≈ tens of seconds for all facilities). Safe to call concurrently: one build at a time."""
    from ..database import SessionLocal
    own = db is None
    db = db or SessionLocal()
    with _lock:
        t = time.time()
        try:
            sig = db.execute(text(_SIG)).scalar()
            db.execute(text("SET LOCAL work_mem = '128MB'"))
            db.execute(text("DROP TABLE IF EXISTS claim_cycle_new"))
            db.execute(text(_BUILD))
            db.execute(text("CREATE UNIQUE INDEX ON claim_cycle_new (facility_id, claim_id)"))
            db.execute(text("CREATE INDEX ON claim_cycle_new (enc0)"))
            db.execute(text("DROP TABLE IF EXISTS claim_cycle"))
            db.execute(text("ALTER TABLE claim_cycle_new RENAME TO claim_cycle"))
            for ix in db.execute(text("SELECT indexname FROM pg_indexes WHERE tablename = 'claim_cycle'")).scalars():
                if ix.startswith("claim_cycle_new"):
                    db.execute(text(f'ALTER INDEX "{ix}" RENAME TO "{ix.replace("claim_cycle_new", "claim_cycle", 1)}"'))
            db.commit()
            db.execute(text("ANALYZE claim_cycle"))
            db.commit()
            _state.update(sig=sig, built=time.strftime("%Y-%m-%d %H:%M"), secs=round(time.time() - t, 1))
        except Exception:
            db.rollback()
            raise
        finally:
            if own:
                db.close()
    _clear_caches()
    return _state["secs"]


def ensure(db) -> None:
    """Build the table now if it does not exist yet (first start)."""
    if not exists(db):
        db.rollback()
        rebuild()


def _clear_caches():
    try:
        from ..routers import analytics, dashboard
        dashboard._cache.clear()
        analytics._CYCLE_CACHE.clear()
        analytics._REPORT_CACHE.clear()
    except Exception:
        pass


def _loop():
    from ..database import SessionLocal
    while True:
        db = SessionLocal()
        try:
            sig = db.execute(text(_SIG)).scalar()
            if not exists(db) or sig != _state["sig"]:
                db.rollback()
                rebuild()
                from ..routers import dashboard
                dashboard.warm()
                print(f"[claim_cycle] rebuilt in {_state['secs']} s")
        except Exception as e:   # never take the app down
            print(f"[claim_cycle] rebuild failed: {e}")
        finally:
            db.close()
        time.sleep(CHECK_EVERY)


def start():
    threading.Thread(target=_loop, daemon=True).start()
