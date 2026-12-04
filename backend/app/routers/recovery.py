"""
recovery.py — Recovery tracker: of the money denied on the first remittance, how much Ghaf got back.

  GET /api/recovery?facility_id=&months=12     by facility and by original treatment month

Per claim (shared calculation, services/claim_cycle.py; month = ORIGINAL treatment date):
  first_denied  net - paid on the first RA (claims with an RA)
  recovered     paid on later RAs (resubmission / reconciliation), capped at first_denied
                split into via_recons (a submission tagged 'reconciliation' exists) and via_resub
  in_progress   still being chased (claim_outcome.in_progress)
  lost          denied for good (claim_outcome.denied)
  rate          recovered / first_denied
"""
from __future__ import annotations

import time
from datetime import date
from typing import Optional

from fastapi import APIRouter, Depends
from sqlalchemy import text
from sqlalchemy.orm import Session

from ..database import get_db
from ..models import User
from ..security import resolve_facility, allowed_facility_ids, get_current_user

router = APIRouter(prefix="/api/recovery", tags=["recovery"])
TTL = 1800
_cache: dict = {}

_SQL = """
WITH x AS (
  SELECT o.facility_id, to_char(o.enc0, 'YYYY-MM') m, o.has_recons,
         greatest(o.net - coalesce(k.fpaid, 0), 0) fd,
         greatest(o.paid - coalesce(k.fpaid, 0), 0) later, o.in_progress, o.denied
  FROM claim_outcome(current_date) o
  JOIN claim_cycle k ON k.facility_id = o.facility_id AND k.claim_id = o.claim_id
  WHERE o.remitted AND o.enc0 >= :d0 AND (CAST(:f AS int) IS NULL OR o.facility_id = :f)
    AND (CAST(:allowed AS int[]) IS NULL OR o.facility_id = ANY(CAST(:allowed AS int[])))
    AND o.facility_id NOT IN (SELECT id FROM facilities WHERE facility_code = 'GHAF-001')),
y AS (SELECT x.*, least(later, fd) rec FROM x WHERE fd > 0.005)
SELECT y.facility_id, f.facility_name AS name, m, count(*) n, count(*) FILTER (WHERE rec > 0.005) rec_n,
       sum(fd) first_denied, sum(rec) recovered,
       sum(rec) FILTER (WHERE has_recons) via_recons, sum(rec) FILTER (WHERE NOT has_recons) via_resub,
       sum(in_progress) in_progress, sum(denied) lost
FROM y JOIN facilities f ON f.id = y.facility_id
GROUP BY 1, 2, 3 ORDER BY 3, 2
"""

AMTS = ("first_denied", "recovered", "via_recons", "via_resub", "in_progress", "lost")


def _sum(rows):
    t = {"n": sum(r["n"] for r in rows), "rec_n": sum(r["rec_n"] for r in rows)}
    for k in AMTS:
        t[k] = round(sum(r[k] for r in rows), 2)
    t["rate"] = round(100 * t["recovered"] / t["first_denied"], 1) if t["first_denied"] else None
    return t


@router.get("")
def recovery(facility_id: Optional[int] = None, months: int = 12,
             db: Session = Depends(get_db), user: User = Depends(get_current_user)):
    allowed = allowed_facility_ids(db, user)
    if facility_id is not None or (allowed is not None and len(allowed) == 1):
        facility_id = resolve_facility(db, user, facility_id)
    months = max(1, min(int(months), 36))
    t = date.today()
    y, mo = divmod(t.year * 12 + t.month - 1 - (months - 1), 12)
    d0 = date(y, mo + 1, 1)
    al = None if allowed is None else sorted(allowed)
    key = (facility_id, d0, tuple(al) if al else None)
    hit = _cache.get(key)
    if hit and time.time() - hit[0] < TTL:
        return hit[1]
    from ..services import claim_cycle
    claim_cycle.ensure(db)
    rows = [{"facility_id": r["facility_id"], "facility": r["name"], "month": r["m"], "n": int(r["n"]),
             "rec_n": int(r["rec_n"]), **{k: float(r[k] or 0) for k in AMTS}}
            for r in db.execute(text(_SQL), {"f": facility_id, "d0": d0, "allowed": al}).mappings()]
    by_m, by_f = {}, {}
    for r in rows:
        by_m.setdefault(r["month"], []).append(r)
        by_f.setdefault((r["facility_id"], r["facility"]), []).append(r)
    out = {"facility_id": facility_id, "date_from": d0.isoformat(), "as_of": time.strftime("%Y-%m-%d %H:%M"),
           "total": _sum(rows),
           "months": [{"month": m, **_sum(v)} for m, v in sorted(by_m.items())],
           "facilities": sorted(({"facility_id": k[0], "facility": k[1], **_sum(v)} for k, v in by_f.items()),
                                key=lambda r: -r["recovered"])}
    _cache[key] = (time.time(), out)
    return out
