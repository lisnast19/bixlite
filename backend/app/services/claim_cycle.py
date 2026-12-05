"""
claim_cycle.py — the ONE claim-cycle calculation (Claim Cycle V2) used by the Dashboard, Analytics, alerts and the
report generators (half-yearly, quarterly, report-with-charts).

Database objects (installed by install(); all report scripts and app queries read them):
  claim_cycle            table, one row per (facility, claim) with an original submission: original treatment date,
                         latest submission id, original / latest resubmission / latest reconciliation net, whether a
                         submission tagged 'reconciliation' exists, and the claim's RA totals. Rebuilt in one go.
  claim_cycle_meta       when it was built and the claims/remittances change counter at that time.
  claim_cycle_refresh()  procedure: rebuild the table (new table, swap). One build at a time.
  claim_cycle_stale()    true when claims/remittances changed since the last build.
  claim_outcome(as_of)   per-claim figures: net, paid, denial, final_rejection, resub_rejected, denied, reconcilable,
                         window_open, outstanding, unsettled_ar, in_progress. as_of decides the 21-day window.

Rules (agreed 3 Dec 2026):
  net          the latest Correction's net if the claim was corrected (eClaimLink: a correction replaces the claim),
               else the original submission's net; 0 -> latest RA net; floored at total paid (when an RA exists)
  denial       net - paid, when an RA exists
  window open  latest RA within 21 days of as_of (day 21 still open)
  resub_rejected  resubmission filed, 2+ RAs, still denied -> min(resubmission net, denial)
  final_rejection no resubmission, denied, window closed -> denial; OR reconciliation filed (tag 'reconciliation')
                  and answered (an RA dated on/after the reconciliation's submission date) and still denied -> the rest of the denial (10 Nov rule); denied never
                  exceeds the denial
  partial resub  the part of a denial not resubmitted -> final_rejection once the window closes, else window_open /
               outstanding (5 Dec 2026)
  outstanding  no RA -> net; reconciliation answered and denied -> 0; reconciliation filed -> min(recons net,
               denial); resubmission awaiting its RA -> min(resub net, denial); denied inside the window -> denial
"""
from __future__ import annotations

import threading
import time

from sqlalchemy import text

CHECK_EVERY = 300
_installed = False

_SIG = """coalesce((SELECT sum(n_tup_ins + n_tup_upd + n_tup_del) FROM pg_stat_user_tables
                    WHERE relname IN ('claims', 'remittances')), 0)"""

_DDL = [
    "CREATE TABLE IF NOT EXISTS claim_cycle_meta (id int PRIMARY KEY DEFAULT 1, sig numeric, built_at timestamptz, secs numeric)",
    f"""
CREATE OR REPLACE PROCEDURE claim_cycle_refresh() LANGUAGE plpgsql AS $$
DECLARE t0 timestamptz := clock_timestamp(); s numeric;
BEGIN
  PERFORM pg_advisory_xact_lock(778201);
  s := {_SIG};
  PERFORM set_config('work_mem', '128MB', true);
  DROP TABLE IF EXISTS claim_cycle_new;
  CREATE TABLE claim_cycle_new AS
  WITH ca AS (
    SELECT facility_id, claim_id,
           (array_agg(id ORDER BY submission_date DESC NULLS LAST, id DESC))[1] lid,
           (array_agg(coalesce(net_amount, 0) ORDER BY id) FILTER (WHERE resubmission_key = ''))[1] onet,
           (array_agg(encounter_start ORDER BY id) FILTER (WHERE resubmission_key = ''))[1] enc0,
           (array_agg(net_amount ORDER BY id DESC) FILTER (WHERE resubmission_key NOT IN ('', 'reconciliation')))[1] resub_net,
           (array_agg(net_amount ORDER BY id DESC) FILTER (WHERE resubmission_key = 'reconciliation'))[1] recons_net,
           (array_agg(net_amount ORDER BY id DESC) FILTER (WHERE resubmission_key = 'correction'))[1] corr_net,
           bool_or(resubmission_key = 'reconciliation') has_recons,
           max(submission_date::date) FILTER (WHERE resubmission_key = 'reconciliation') recons_date
    FROM claims GROUP BY 1, 2),
  p AS (   -- every RA row counts (the same RA file id is reused across a claim's RAs)
    SELECT facility_id, claim_id, count(*) ra_n, sum(coalesce(paid_amount, 0)) paid,
           (array_agg(coalesce(net_amount, 0) ORDER BY id DESC))[1] lnet,
           (array_agg(remittance_date::date ORDER BY id DESC))[1] last_ra,
           max(remittance_date::date) max_ra,
           (array_agg(coalesce(paid_amount, 0) ORDER BY remittance_date, id))[1] fpaid,
           (array_agg(nullif(denial_code, '') ORDER BY remittance_date DESC, id DESC) FILTER (WHERE nullif(denial_code, '') IS NOT NULL))[1] dcode,
           (array_agg(denial_description ORDER BY remittance_date DESC, id DESC) FILTER (WHERE nullif(denial_code, '') IS NOT NULL))[1] ddesc
    FROM remittances GROUP BY 1, 2)
  SELECT ca.*, p.ra_n, p.paid, p.lnet, p.last_ra, p.max_ra, p.fpaid, p.dcode, p.ddesc
  FROM ca LEFT JOIN p ON p.facility_id = ca.facility_id AND p.claim_id = ca.claim_id
  WHERE ca.enc0 IS NOT NULL;
  CREATE UNIQUE INDEX claim_cycle_new_pk ON claim_cycle_new (facility_id, claim_id);
  CREATE INDEX claim_cycle_new_enc0 ON claim_cycle_new (enc0);
  DROP TABLE IF EXISTS claim_cycle;
  ALTER TABLE claim_cycle_new RENAME TO claim_cycle;
  ALTER INDEX claim_cycle_new_pk RENAME TO claim_cycle_pk;
  ALTER INDEX claim_cycle_new_enc0 RENAME TO claim_cycle_enc0;
  ANALYZE claim_cycle;
  INSERT INTO claim_cycle_meta (id, sig, built_at, secs) VALUES (1, s, now(), extract(epoch FROM clock_timestamp() - t0))
  ON CONFLICT (id) DO UPDATE SET sig = EXCLUDED.sig, built_at = EXCLUDED.built_at, secs = EXCLUDED.secs;
END $$""",
    f"""
CREATE OR REPLACE FUNCTION claim_cycle_stale() RETURNS boolean LANGUAGE sql STABLE AS $$
  SELECT to_regclass('claim_cycle') IS NULL
      OR coalesce((SELECT sig FROM claim_cycle_meta WHERE id = 1), -1) <> {_SIG}
$$""",
]

_OUTCOME = """
CREATE OR REPLACE FUNCTION claim_outcome(as_of date DEFAULT current_date)
RETURNS TABLE (facility_id int, claim_id text, enc0 timestamptz, sub_month date, lid bigint, remitted boolean,
               orig_net numeric, corr_net numeric,
               ra_count bigint, last_ra date, has_recons boolean, resub_net numeric, recons_net numeric,
               net numeric, paid numeric, ra_net numeric, denial numeric, window_open_flag boolean,
               final_rejection numeric, resub_rejected numeric, denied numeric, reconcilable numeric,
               window_open numeric, outstanding numeric, unsettled_ar numeric, in_progress numeric,
               dcode text, ddesc text)
LANGUAGE sql STABLE AS $$
  WITH a AS (
    SELECT k.facility_id, k.claim_id, k.enc0, k.lid, k.ra_n IS NOT NULL remitted, coalesce(k.ra_n, 0) ra_count,
           k.last_ra, coalesce(k.has_recons, false) has_recons,
           coalesce(k.resub_net, 0)::numeric resub_net, coalesce(k.recons_net, 0)::numeric recons_net,
           coalesce(k.paid, 0)::numeric paid, k.dcode, k.ddesc,
           (CASE WHEN k.ra_n IS NULL THEN coalesce(k.corr_net, k.onet, 0)
                 ELSE greatest(CASE WHEN coalesce(k.corr_net, k.onet, 0) = 0 THEN coalesce(k.lnet, 0)
                                    ELSE coalesce(k.corr_net, k.onet) END,
                               coalesce(k.paid, 0)) END)::numeric net,
           coalesce(k.onet, 0)::numeric orig_net,
           k.corr_net::numeric corr_net, k.last_ra IS NOT NULL AND k.last_ra >= as_of - 21 w,
           coalesce(k.has_recons AND k.max_ra >= k.recons_date, false) recons_answered
    FROM claim_cycle k),
  b AS (
    SELECT a.*, CASE WHEN remitted THEN greatest(net - paid, 0) ELSE 0 END denial FROM a),
  c AS (
    SELECT b.*, recons_answered AND denial > 0 rf,
           CASE WHEN resub_net > 0 AND ra_count >= 2 AND denial > 0 THEN least(resub_net, denial) ELSE 0 END rr,
           -- part of the denial NOT resubmitted (partial resubmission): final rejection once the window closes (5 Dec rule)
           CASE WHEN NOT (recons_answered AND denial > 0) AND NOT has_recons AND resub_net > 0 AND denial > 0
                THEN greatest(denial - least(resub_net, denial), 0) ELSE 0 END rem
    FROM b)
  SELECT facility_id, claim_id::text, enc0, date_trunc('month', enc0)::date, lid, remitted, orig_net, corr_net, ra_count, last_ra,
         has_recons, resub_net, recons_net, net, paid, CASE WHEN remitted THEN net ELSE 0 END, denial, w,
         CASE WHEN rf THEN denial - rr WHEN resub_net = 0 AND denial > 0 AND NOT w THEN denial ELSE 0 END
           + CASE WHEN NOT w THEN rem ELSE 0 END,
         rr,
         CASE WHEN rf THEN denial WHEN resub_net = 0 AND denial > 0 AND NOT w THEN denial ELSE 0 END + CASE WHEN rf THEN 0 ELSE rr END
           + CASE WHEN NOT w THEN rem ELSE 0 END,
         CASE WHEN rr > 0 AND NOT has_recons THEN rr ELSE 0 END,
         CASE WHEN NOT rf AND resub_net = 0 AND denial > 0 AND w THEN denial ELSE 0 END + CASE WHEN w THEN rem ELSE 0 END,
         CASE WHEN NOT remitted THEN net
              WHEN rf THEN 0
              WHEN has_recons THEN greatest(least(recons_net, denial), 0)
              WHEN resub_net > 0 AND ra_count = 1 THEN greatest(least(resub_net, denial), 0)
              WHEN resub_net = 0 AND denial > 0 AND w THEN denial ELSE 0 END + CASE WHEN w THEN rem ELSE 0 END,
         CASE WHEN NOT remitted THEN net ELSE 0 END,
         CASE WHEN NOT remitted THEN 0
              WHEN rf THEN 0
              WHEN has_recons THEN greatest(least(recons_net, denial), 0)
              WHEN resub_net > 0 AND ra_count = 1 THEN greatest(least(resub_net, denial), 0)
              WHEN resub_net = 0 AND denial > 0 AND w THEN denial ELSE 0 END + CASE WHEN w THEN rem ELSE 0 END,
         dcode, ddesc::text
  FROM c
$$"""


def install(db) -> None:
    """Create/update the shared database objects; build the table if it doesn't exist yet."""
    global _installed
    for ddl in _DDL:
        db.execute(text(ddl))
    db.commit()
    if not db.execute(text("SELECT to_regclass('claim_cycle') IS NOT NULL")).scalar():
        db.execute(text("CALL claim_cycle_refresh()")); db.commit()
    elif not db.execute(text("SELECT count(*) FROM information_schema.columns WHERE table_name = 'claim_cycle' "
                             "AND column_name = 'fpaid'")).scalar():
        db.execute(text("CALL claim_cycle_refresh()")); db.commit()   # table from before fpaid (first RA paid, recovery tracker)
    db.execute(text("DROP FUNCTION IF EXISTS claim_outcome(date)"))
    db.execute(text(_OUTCOME))
    db.commit()
    _installed = True


def ensure(db) -> None:
    """Make sure the objects exist (first request after start)."""
    if not _installed:
        from ..database import SessionLocal
        s = SessionLocal()
        try:
            install(s)
        finally:
            s.close()


def rebuild() -> float:
    from ..database import SessionLocal
    db = SessionLocal()
    try:
        db.execute(text("CALL claim_cycle_refresh()")); db.commit()
        secs = float(db.execute(text("SELECT secs FROM claim_cycle_meta WHERE id = 1")).scalar() or 0)
    finally:
        db.close()
    _clear_caches()
    return round(secs, 1)


def _clear_caches():
    try:
        from ..routers import analytics, dashboard, recovery
        recovery._cache.clear()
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
            if not _installed:
                install(db)
            if db.execute(text("SELECT claim_cycle_stale()")).scalar():
                db.rollback()
                secs = rebuild()
                from ..routers import dashboard
                dashboard.warm()
                print(f"[claim_cycle] rebuilt in {secs} s")
        except Exception as e:   # never take the app down
            print(f"[claim_cycle] rebuild failed: {e}")
            db.rollback()
        finally:
            db.close()
        time.sleep(CHECK_EVERY)


def start():
    threading.Thread(target=_loop, daemon=True).start()
