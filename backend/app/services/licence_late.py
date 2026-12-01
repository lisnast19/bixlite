"""
licence_late.py — clinician-licence denials that were NOT resubmitted within the 21-day window.

These are resubmitted late with an intimation to the payer: the clinician was eligible on the service date and the
resubmission is late for a technical reason; the payer is asked to settle with the applicable late fee.
One workbook: Summary (by receiver / clinician) + Data (one row per denied activity) + one sheet per receiver.
"""
from __future__ import annotations

import re
from collections import defaultdict
from datetime import date, datetime, timedelta
from typing import List

from sqlalchemy import text
from sqlalchemy.orm import Session

WINDOW_DAYS = 21
REMARK = ("Clinician was eligible during the service date and resubmission was carried out after the timeline due to "
          "technical reason. Kindly consider with applicable late fee and settle the claim.")

_SQL = text("""
WITH lastra AS (
  SELECT DISTINCT ON (r.claim_id, d.activity_id) r.claim_id, d.activity_id, d.activity_code, r.remittance_date ra_date,
         d.net, d.paid_amount, d.denial_code,
         concat_ws(' ', nullif(d.denial_description, ''), nullif(r.denial_description, ''), nullif(r.tpa_comments, '')) reason
  FROM remittances r JOIN remittance_activity_details d ON d.remittance_id_fk = r.id
  WHERE r.facility_id = :f
  ORDER BY r.claim_id, d.activity_id, r.remittance_date DESC, r.id DESC),
lic AS (SELECT * FROM lastra WHERE reason ~* 'licen' AND paid_amount < net - 0.009),
orig AS (SELECT DISTINCT ON (claim_id) * FROM claims
         WHERE facility_id = :f AND coalesce(resubmission_key, '') = '' AND claim_id IN (SELECT claim_id FROM lic)
         ORDER BY claim_id, id)
SELECT l.*, o.encounter_start::date dos, o.submission_date::date first_sub, o.receiver_id, o.receiver_name,
       o.payer_id, o.payer_name, o.member_id, coalesce(nullif(o.clinician_name, ''), o.clinician_id) clinician,
       o.clinician_id,
       (SELECT count(*) FROM claims x WHERE x.facility_id = :f AND x.claim_id = l.claim_id
          AND coalesce(x.resubmission_key, '') <> '') resubs,
       (SELECT count(*) FROM claim_activities a WHERE a.claim_id_fk = o.id) n_act,
       (SELECT a.authorization_id FROM claim_activities a WHERE a.claim_id_fk = o.id AND a.activity_id = l.activity_id LIMIT 1) auth
FROM lic l JOIN orig o ON o.claim_id = l.claim_id
ORDER BY o.receiver_id, o.encounter_start, l.claim_id, l.activity_id""")


def items(db: Session, fid: int) -> List[dict]:
    from .payer_names import payer_name
    today = date.today()
    out = []
    for r in db.execute(_SQL, {"f": fid}):
        if r.resubs or not r.ra_date or (today - r.ra_date).days <= WINDOW_DAYS:
            continue   # resubmitted already, or still inside the window (normal worklist)
        valid = (r.first_sub or r.ra_date) + timedelta(days=730)
        out.append({
            "claim_id": r.claim_id, "activity_id": r.activity_id, "activity_code": r.activity_code,
            "treatment_date": r.dos, "first_sub": r.first_sub, "ra_date": r.ra_date,
            "deadline": r.ra_date + timedelta(days=WINDOW_DAYS), "days_late": (today - r.ra_date).days - WINDOW_DAYS,
            "receiver": " – ".join(x for x in (r.receiver_id, r.receiver_name or payer_name(r.receiver_id or "")) if x),
            "payer": " – ".join(x for x in (r.payer_id, r.payer_name or payer_name(r.payer_id or "")) if x),
            "member_id": r.member_id, "clinician": r.clinician, "auth": r.auth, "n_act": r.n_act,
            "denial_code": r.denial_code, "reason": (r.reason or "")[:300],
            "denied": round(float(r.net or 0) - float(r.paid_amount or 0), 2), "valid_until": valid,
            "remark": REMARK,
        })
    return out


def to_workbook(facility_name: str, rows: List[dict]):
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
    T = PatternFill("solid", fgColor="1E6B75"); G = PatternFill("solid", fgColor="8BC34A")
    W = Font(bold=True, color="FFFFFF"); B = Font(bold=True)
    wb = openpyxl.Workbook()
    sm = wb.active; sm.title = "Summary"
    tot = sum(x["denied"] for x in rows)
    sm["A1"] = (f"{facility_name} — clinician licence denials not resubmitted within the {WINDOW_DAYS}-day timeline: "
                f"{len({x['claim_id'] for x in rows})} claims, {len(rows)} activities, AED {tot:,.2f}. Resubmit with the "
                f"remark below and intimate the payer; record the payer's reply in the last column.")
    sm["A1"].font = Font(bold=True, size=12, color="1E6B75")
    sm["A2"] = f"Remark: {REMARK}"; sm["A2"].font = Font(italic=True)
    sm["A3"] = f"Generated {datetime.now():%d %b %Y %H:%M}"; sm["A3"].font = Font(italic=True, color="666666")
    r = 5
    for title, key in (("By receiver", "receiver"), ("By clinician", "clinician")):
        sm.cell(r, 1, title).font = Font(bold=True, color="1E6B75"); r += 1
        for j, h in enumerate([title.split()[-1].capitalize(), "Claims", "Activities", "Denied (AED)", "Treatment dates"], 1):
            c = sm.cell(r, j, h); c.font = W; c.fill = T
        g = defaultdict(list)
        for x in rows:
            g[x[key] or "—"].append(x)
        for k, rs in sorted(g.items(), key=lambda kv: -sum(x["denied"] for x in kv[1])):
            r += 1
            ds = [x["treatment_date"] for x in rs if x["treatment_date"]]
            for j, v in enumerate([k, len({x["claim_id"] for x in rs}), len(rs), round(sum(x["denied"] for x in rs), 2),
                                   f"{min(ds):%d/%m/%Y} – {max(ds):%d/%m/%Y}" if ds else ""], 1):
                c = sm.cell(r, j, v)
                if j == 4: c.number_format = "#,##0.00"
        r += 1
        for j, v in enumerate(["Total", len({x["claim_id"] for x in rows}), len(rows), round(tot, 2)], 1):
            c = sm.cell(r, j, v); c.font = B
            if j == 4: c.number_format = "#,##0.00"
        r += 2
    for col, w in zip("ABCDE", [50, 10, 12, 16, 26]):
        sm.column_dimensions[col].width = w

    cols = [("Claim ID", "claim_id"), ("Activity ID", "activity_id"), ("Activities on Claim", "n_act"),
            ("Treatment Date", "treatment_date"), ("First Submission", "first_sub"), ("RA Date", "ra_date"),
            ("Resubmission Deadline (21 days)", "deadline"), ("Days Late", "days_late"), ("Receiver", "receiver"),
            ("Payer", "payer"), ("Member ID", "member_id"), ("Clinician", "clinician"), ("Auth ID", "auth"),
            ("Activity Code", "activity_code"), ("Denial Code", "denial_code"), ("Denial Reason", "reason"),
            ("Denied (AED)", "denied"), ("Claim Valid Until (24 months)", "valid_until"),
            ("Resubmission Remark / Intimation to Payer", "remark"), ("Payer Reply / Outcome (date)", "reply")]
    sheets = [("Data", rows)]
    by_rcv = defaultdict(list)
    for x in rows:
        by_rcv[x["receiver"] or "—"].append(x)
    for k, rs in sorted(by_rcv.items(), key=lambda kv: -sum(x["denied"] for x in kv[1])):
        sheets.append((re.sub(r"[\\/*?:\[\]]", "", k)[:31], rs))
    for title, rs in sheets:
        ws = wb.create_sheet(title)
        ws.append([h for h, _ in cols])
        for i, c in enumerate(ws[1]):
            c.font = W; c.fill = G if i == len(cols) - 1 else T
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for x in rs:
            ws.append([x.get(k) for _, k in cols])
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=cols[c.column - 1][0].startswith(("Denial Reason", "Resubmission Remark")))
                if isinstance(c.value, date): c.number_format = "DD/MM/YYYY"
                if cols[c.column - 1][0] == "Denied (AED)": c.number_format = "#,##0.00"
        for i, (h, _) in enumerate(cols, 1):
            ws.column_dimensions[get_column_letter(i)].width = 55 if h.startswith(("Denial Reason", "Resubmission Remark", "Payer Reply")) else max(11, min(26, len(h) + 3))
        ws.freeze_panes = "C2"; ws.auto_filter.ref = ws.dimensions
    return wb
