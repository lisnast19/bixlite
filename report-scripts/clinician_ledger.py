#!/usr/bin/env python3.12
"""Clinician claim-level ledger (example): one sheet per clinician, every claim with a
medical-necessity / clinical-justification denial in the period.
Usage: python3.12 clinician_ledger.py --facility APOLLO --from 2026-06-01 --to 2026-08-31"""
import argparse, os, sys, re
from datetime import date
ap = argparse.ArgumentParser(); ap.add_argument('--facility', required=True)
ap.add_argument('--from', dest='d0', required=True); ap.add_argument('--to', dest='d1', required=True)
a = ap.parse_args()
sys.argv = ['report_with_charts.py', '--period', 'H1-2026']
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import report_with_charts as R
from sqlalchemy import text
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

SQL = """
WITH c AS (SELECT DISTINCT ON (claim_id) claim_id, encounter_start::date AS enc, receiver_id,
                  COALESCE(NULLIF(TRIM(clinician_name), ''), clinician_id) AS cn, id
           FROM claims WHERE facility_id = :f AND resubmission_key = '' AND encounter_start::date BETWEEN :d0 AND :d1
           ORDER BY claim_id, id),
lr AS (SELECT DISTINCT ON (claim_id) claim_id, id, tpa_comments FROM remittances WHERE facility_id = :f ORDER BY claim_id, id DESC),
rs AS (SELECT claim_id, MAX(resubmission_type) AS rtype, COUNT(*) AS n FROM claims
       WHERE facility_id = :f AND resubmission_key NOT IN ('', 'reconciliation') GROUP BY 1)
SELECT c.claim_id, c.enc, c.receiver_id, c.cn, d.activity_code, split_part(TRIM(d.denial_code), '|', 1) AS code,
       GREATEST(COALESCE(d.net, 0) - COALESCE(d.paid_amount, 0), 0) AS denied, lr.tpa_comments,
       COALESCE(d.denial_description, '') AS reason,
       COALESCE(rs.rtype, '') AS rtype,
       (SELECT string_agg(diagnosis_code, ', ' ORDER BY sequence_no) FROM claim_diagnoses WHERE claim_id_fk = c.id) AS dx
FROM c JOIN lr USING (claim_id) JOIN remittance_activity_details d ON d.remittance_id_fk = lr.id
LEFT JOIN rs USING (claim_id)
WHERE COALESCE(TRIM(d.denial_code), '') <> ''
"""
with R.engine.connect() as conn:
    fac = R.get_facilities(conn, facility_filter=a.facility)[0]
    rows = conn.execute(text(SQL), {'f': fac.id, 'd0': a.d0, 'd1': a.d1}).fetchall()
rname = {}
sys.path.insert(0, os.path.expanduser('~/my_project/ghaf-app/backend'))
from app.services.denial_category import classify
CLINICAL = ('Medical necessity', 'Medical necessity — frequency', 'Medical necessity — alternative service', 'Coding',
            'Coding — panel composition')
_old = lambda c, t: c.startswith(('MNEC', 'CODE')) or c == 'CLAI-014' or bool(R.MED_NEC_RE.search(t or ''))
def category(r):
    """Category from the payer's reason for this activity; denial-code rule when the reason says nothing."""
    cat, _, elsewhere = classify(r.reason or r.tpa_comments or '', r.activity_code or '', '', r.code or '')
    if cat and not elsewhere:
        return cat
    if r.code.startswith('MNEC-006') and r.activity_code in R.CONSULT_ALL:
        return 'Consultation visit rules'
    return 'Medical necessity' if _old(r.code, r.tpa_comments) else (cat or 'Other')
by, cats = {}, {}
for r in rows:
    if float(r.denied or 0) <= 0: continue
    cat = category(r)
    if cat not in CLINICAL: continue
    cats[(r.claim_id, r.activity_code, r.code)] = cat
    by.setdefault(R._norm_lic(r.cn), []).append(r)
wb = openpyxl.Workbook(); wb.remove(wb.active)
H = PatternFill('solid', fgColor='1E6B75')
top = sorted(by.items(), key=lambda kv: -sum(float(x.denied) for x in kv[1]))[:10]
for cn, rs in top:
    ws = wb.create_sheet(re.sub(r'[\\/*?:\[\]]', '', R.clinician_label(cn).split(' (')[0])[:31])
    ws.append([R.clinician_label(cn, True)]); ws['A1'].font = Font(bold=True, size=12, color='144D56')
    ws.append([f'{len({x.claim_id for x in rs})} claims · AED {sum(float(x.denied) for x in rs):,.2f} denied · treatment {a.d0} to {a.d1}'])
    ws.append([])
    cols = ['Claim', 'Treatment date', 'Receiver', 'Service', 'Description', 'Diagnosis codes', 'Denial code',
            'Denial description', 'Category', 'Denied (AED)', 'TPA comment', 'Resubmission']
    ws.append(cols)
    for c in ws[4]: c.font = Font(bold=True, color='FFFFFF'); c.fill = H; c.alignment = Alignment(wrap_text=True)
    for x in sorted(rs, key=lambda x: (x.enc, x.claim_id)):
        ws.append([x.claim_id, x.enc, x.receiver_id, x.activity_code, R.activity_desc(x.activity_code), x.dx or '',
                   x.code, R.DENIAL_DESC.get(x.code, ''), cats.get((x.claim_id, x.activity_code, x.code), ''),
                   round(float(x.denied), 2),
                   ' '.join((x.tpa_comments or '').split())[:200], x.rtype or 'Not resubmitted'])
    for col, w in zip('ABCDEFGHIJKL', [22, 13, 10, 18, 30, 22, 11, 32, 24, 11, 60, 18]): ws.column_dimensions[col].width = w
    ws.freeze_panes = 'B5'; ws.auto_filter.ref = f'A4:L{ws.max_row}'
_d = os.path.expanduser(f'~/ghaf_reports/clinician-ledger/{fac.facility_code}'); os.makedirs(_d, exist_ok=True)
out = os.path.join(_d, f'{fac.facility_code}_clinician_ledger_{a.d0}_to_{a.d1}.xlsx')
wb.save(out); print('✅', out, len(top), 'clinicians')
