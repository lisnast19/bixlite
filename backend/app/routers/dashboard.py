"""
dashboard.py — Claim cycle status for the Dashboard.

  GET /api/dashboard/cycle?facility_id=&date_from=&date_to=   claims by encounter date, where each one is in the cycle

One row per claim (latest submission; amount = the ORIGINAL submission's net, Claim Cycle V2). Paid = all RAs for the claim, capped at the
claim net. Denied = Final Rejection (no resubmission, 21-day window closed) + Resub Rejected (resubmission denied
again); In progress = resubmission/reconciliation awaiting its RA or a denial inside the 21-day window; Awaiting RA =
net of claims with no RA yet — the half-yearly report's definitions. Per-claim ingredients come from the precomputed claim_cycle table (rebuilt when claims/remittances change); results
are cached for an hour per (facility, dates).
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
WITH o AS (   -- the shared claim-cycle calculation (services/claim_cycle.py); month = ORIGINAL treatment date
  SELECT * FROM claim_outcome(current_date)
  WHERE enc0 >= :d0 AND enc0 < :d1 AND (CAST(:f AS int) IS NULL OR facility_id = :f)
    AND facility_id NOT IN (SELECT id FROM facilities WHERE facility_code = 'GHAF-001')),
x AS (
  SELECT to_char(o.enc0, 'YYYY-MM') m, o.net, o.remitted, least(greatest(o.paid, 0), o.net) paid, o.denied, o.in_progress,
         -- in progress split: resubmission / reconciliation sent and awaiting its RA vs denied inside the 21-day window
         CASE WHEN o.has_recons OR o.resub_net > 0 THEN o.in_progress - o.window_open ELSE 0 END resub_await,
         coalesce(cl.resubmission_count, 0) > 0 OR cl.resubmission_type IS NOT NULL resub,
         CASE WHEN NOT o.remitted THEN current_date - cl.submission_date::date END age,
         -- SN 03/2019 3.9.4: emergency (encounter type with Emergency Room) RA due in 7 days, else 45 (3.9.1)
         CASE WHEN coalesce((cl.encounter_type IN ('2', '4', '6') OR (cl.encounter_type ILIKE '%emergency%' AND cl.encounter_type NOT ILIKE '%no emergency%')), false) THEN 7 ELSE 45 END sn_days
  FROM o JOIN claims cl ON cl.id = o.lid)
SELECT m, count(*) n, sum(net) net, count(*) FILTER (WHERE resub) resub,
       count(*) FILTER (WHERE remitted AND paid >= net - 0.5) full_n,
       count(*) FILTER (WHERE remitted AND paid > 0.5 AND paid < net - 0.5) part_n,
       count(*) FILTER (WHERE remitted AND paid <= 0.5 AND net > 0.5) den_n,
       count(*) FILTER (WHERE NOT remitted) await_n,
       count(*) FILTER (WHERE NOT remitted AND age > sn_days) overdue_n,
       sum(paid) paid, sum(denied) FILTER (WHERE remitted) denied, sum(in_progress) in_progress,
       sum(net) FILTER (WHERE NOT remitted) awaiting, sum(resub_await) resub_await, count(*) FILTER (WHERE resub_await > 0.005) resub_await_n, sum(net) FILTER (WHERE NOT remitted AND age > sn_days) overdue
FROM x GROUP BY 1 ORDER BY 1
"""

COUNTS = ("n", "resub", "full_n", "part_n", "den_n", "await_n", "overdue_n", "resub_await_n")
AMOUNTS = ("net", "paid", "denied", "in_progress", "awaiting", "overdue", "resub_await")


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
    from ..services import claim_cycle
    claim_cycle.ensure(db)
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
