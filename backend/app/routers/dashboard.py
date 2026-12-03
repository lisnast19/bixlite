"""
dashboard.py — Claim cycle status for the Dashboard.

  GET /api/dashboard/cycle?facility_id=&date_from=&date_to=   claims by encounter date, where each one is in the cycle

One row per claim (latest submission; amount = the ORIGINAL submission's net, Claim Cycle V2). Paid = all RAs for the claim, capped at the
claim net. Denied = Final Rejection (no resubmission, 21-day window closed) + Resub Rejected (resubmission denied
again); In progress = resubmission/reconciliation awaiting its RA or a denial inside the 21-day window; Awaiting RA =
net of claims with no RA yet — the half-yearly report's definitions. Results are cached for an hour per (facility, dates) — the data only changes with the nightly fetch.
"""
from __future__ import annotations

import threading
import time
from datetime import date, timedelta
from typing import Optional

from fastapi import APIRouter, Depends, HTTPException
from sqlalchemy import text
from sqlalchemy.orm import Session

from ..database import get_db
from ..models import User
from ..security import resolve_facility, check_facility, allowed_facility_ids, is_clinic_user, get_current_user

router = APIRouter(prefix="/api/dashboard", tags=["dashboard"])
TTL = 3600
_cache: dict = {}

_SQL = """
WITH k AS MATERIALIZED (   -- claims whose ORIGINAL submission falls in the dates (a correction may change the date)
  SELECT DISTINCT ON (facility_id, claim_id) facility_id, claim_id, encounter_start enc0
  FROM claims
  WHERE resubmission_key = '' AND encounter_start >= :d0 AND encounter_start < :d1
    AND (CAST(:f AS int) IS NULL OR facility_id = :f)
    AND facility_id NOT IN (SELECT id FROM facilities WHERE facility_code = 'GHAF-001')
  ORDER BY facility_id, claim_id, id),
ca AS (   -- one pass over the claim's submissions (Claim Cycle V2)
  SELECT x.facility_id, x.claim_id,
         (array_agg(x.id ORDER BY x.submission_date DESC NULLS LAST, x.id DESC))[1] lid,
         (array_agg(coalesce(x.net_amount, 0) ORDER BY x.id) FILTER (WHERE x.resubmission_key = ''))[1] onet,
         (array_agg(x.net_amount ORDER BY x.id DESC) FILTER (WHERE x.resubmission_key NOT IN ('', 'reconciliation')))[1] resub_net,
         (array_agg(x.net_amount ORDER BY x.id DESC) FILTER (WHERE x.resubmission_key = 'reconciliation'))[1] recons_net
  FROM claims x JOIN k USING (facility_id, claim_id) GROUP BY 1, 2),
p AS (   -- every RA row counts (the same RA file id is reused across a claim's RAs)
  SELECT r.facility_id, r.claim_id, count(*) ra_n, sum(coalesce(r.paid_amount, 0)) paid,
         (array_agg(coalesce(r.net_amount, 0) ORDER BY r.id DESC))[1] lnet,
         (array_agg(r.remittance_date::date ORDER BY r.id DESC))[1] last_ra
  FROM remittances r JOIN k USING (facility_id, claim_id) GROUP BY 1, 2),
dn AS (
  SELECT k.enc0 encounter_start, cl.submission_date, p.claim_id IS NOT NULL remitted, coalesce(p.ra_n, 0) ra_n, p.last_ra,
         coalesce(p.paid, 0) tpaid, coalesce(ca.resub_net, 0) resub_net, coalesce(ca.recons_net, 0) recons_net,
         coalesce(cl.resubmission_count, 0) > 0 OR cl.resubmission_type IS NOT NULL resub,
         -- SN 03/2019 3.9.4: emergency (encounter type with Emergency Room) RA due in 7 days, else 45 (3.9.1)
         CASE WHEN coalesce((cl.encounter_type IN ('2', '4', '6') OR (cl.encounter_type ILIKE '%emergency%' AND cl.encounter_type NOT ILIKE '%no emergency%')), false) THEN 7 ELSE 45 END sn_days,
         n.cnet, CASE WHEN p.claim_id IS NOT NULL THEN greatest(n.cnet - coalesce(p.paid, 0), 0) ELSE 0 END denial
  FROM k JOIN ca ON ca.facility_id = k.facility_id AND ca.claim_id = k.claim_id JOIN claims cl ON cl.id = ca.lid
  LEFT JOIN p ON p.facility_id = k.facility_id AND p.claim_id = k.claim_id
  CROSS JOIN LATERAL (SELECT CASE WHEN p.claim_id IS NULL THEN coalesce(ca.onet, cl.net_amount, 0)   -- original net;
       ELSE greatest(CASE WHEN coalesce(ca.onet, cl.net_amount, 0) = 0 THEN coalesce(p.lnet, 0)      -- 0 -> latest RA net;
                          ELSE coalesce(ca.onet, cl.net_amount, 0) END, coalesce(p.paid, 0)) END cnet) n),   -- floor at paid
x AS (   -- outcome per claim, same rules as the half-yearly report / Claim Cycle V2
  SELECT to_char(encounter_start, 'YYYY-MM') m, cnet net, resub, remitted, least(greatest(tpaid, 0), cnet) paid,
         CASE WHEN resub_net = 0 AND denial > 0 AND NOT (last_ra > current_date - 21) THEN denial ELSE 0 END
           + CASE WHEN resub_net > 0 AND ra_n >= 2 AND denial > 0 THEN least(resub_net, denial) ELSE 0 END denied,
         CASE WHEN NOT remitted THEN 0
              WHEN recons_net > 0 THEN greatest(least(recons_net, denial), 0)
              WHEN resub_net > 0 AND ra_n = 1 THEN greatest(least(resub_net, denial), 0)
              WHEN resub_net = 0 AND denial > 0 AND last_ra > current_date - 21 THEN denial ELSE 0 END in_progress,
         CASE WHEN NOT remitted THEN current_date - submission_date::date END age, sn_days
  FROM dn)
SELECT m, count(*) n, sum(net) net, count(*) FILTER (WHERE resub) resub,
       count(*) FILTER (WHERE remitted AND paid >= net - 0.5) full_n,
       count(*) FILTER (WHERE remitted AND paid > 0.5 AND paid < net - 0.5) part_n,
       count(*) FILTER (WHERE remitted AND paid <= 0.5 AND net > 0.5) den_n,
       count(*) FILTER (WHERE NOT remitted) await_n,
       count(*) FILTER (WHERE NOT remitted AND age > sn_days) overdue_n,
       sum(paid) paid, sum(denied) FILTER (WHERE remitted) denied, sum(in_progress) in_progress,
       sum(net) FILTER (WHERE NOT remitted) awaiting, sum(net) FILTER (WHERE NOT remitted AND age > sn_days) overdue
FROM x GROUP BY 1 ORDER BY 1
"""

COUNTS = ("n", "resub", "full_n", "part_n", "den_n", "await_n", "overdue_n")
AMOUNTS = ("net", "paid", "denied", "in_progress", "awaiting", "overdue")


@router.get("/cycle")
def claim_cycle(facility_id: Optional[int] = None, date_from: Optional[date] = None, date_to: Optional[date] = None,
                db: Session = Depends(get_db), user: User = Depends(get_current_user)):
    facility_id = resolve_facility(db, user, facility_id)
    d1 = date_to or date.today()
    d0 = date_from or (d1.replace(day=1) - timedelta(days=335)).replace(day=1)
    if d0 > d1:
        raise HTTPException(400, "date_from is after date_to")
    key = (facility_id, d0, d1)
    hit = _cache.get(key)
    if hit and time.time() - hit[0] < TTL:
        return hit[1]
    if hit:   # stale: answer now, recompute in the background (All facilities takes ~9 s)
        if key not in _busy:
            threading.Thread(target=_refresh, args=(facility_id, d0, d1), daemon=True).start()
        return hit[1]
    return _build(db, facility_id, d0, d1)


_busy: set = set()


def _refresh(facility_id, d0, d1):
    from ..database import SessionLocal
    key = (facility_id, d0, d1)
    if key in _busy:
        return
    _busy.add(key)
    db = SessionLocal()
    try:
        _build(db, facility_id, d0, d1)
    except Exception:
        pass
    finally:
        db.close()
        _busy.discard(key)


def warm():
    """Pre-compute the default All-facilities view at startup so the first Dashboard open is instant."""
    d1 = date.today()
    y, m = divmod(d1.year * 12 + d1.month - 1 - 11, 12)   # same as the page's "Last 12 months" preset
    d0 = date(y, m + 1, 1)
    threading.Thread(target=_refresh, args=(None, d0, d1), daemon=True).start()


def _build(db, facility_id, d0, d1):
    key = (facility_id, d0, d1)
    db.execute(text("SET LOCAL work_mem = '64MB'"))   # claim-cycle sorts; transaction-scoped
    rows = db.execute(text(_SQL), {"f": facility_id, "d0": d0, "d1": d1 + timedelta(days=1)}).mappings().all()
    months = [{"month": r["m"], **{k: int(r[k] or 0) for k in COUNTS}, **{k: round(float(r[k] or 0), 2) for k in AMOUNTS}}
              for r in rows]
    total = {k: sum(m[k] for m in months) for k in COUNTS + AMOUNTS}
    out = {"facility_id": facility_id, "date_from": d0.isoformat(), "date_to": d1.isoformat(),
           "total": total, "months": months, "as_of": time.strftime("%Y-%m-%d %H:%M")}
    _cache[key] = (time.time(), out)
    if len(_cache) > 200:
        _cache.pop(min(_cache, key=lambda k: _cache[k][0]))
    return out
