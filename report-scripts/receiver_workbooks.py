#!/usr/bin/env python3.12
"""
Receiver-wise workbooks in ClaimCycleV2 format (one sheet per receiver):

  followup        — open claims (awaiting RA, resubmitted awaiting RA, denied with window open),
                    plus Age and Provider Remarks: "Requesting for claim status and settlement asap"
  reconciliation  — claims eligible for reconciliation (resubmission denied, no reconciliation filed yet),
                    plus Category and a Provider Remarks line tailored to the denial category

Usage:
  python3.12 receiver_workbooks.py followup       --facility APOLLO --from 2025-01-01 --to 2026-10-31
  python3.12 receiver_workbooks.py reconciliation --facility APOLLO --period FY-2025
  python3.12 receiver_workbooks.py reconciliation --facility APOLLO --period H1-2026
"""
import argparse, os, sys, re
from datetime import date, datetime

ap = argparse.ArgumentParser()
ap.add_argument('kind', choices=['followup', 'reconciliation', 'recoverability', 'licence_late'])
ap.add_argument('--facility', required=True, help='Facility code or name substring')
ap.add_argument('--period', help='FY-YYYY | H1-YYYY | H2-YYYY')
ap.add_argument('--from', dest='dfrom'); ap.add_argument('--to', dest='dto')
a = ap.parse_args()

BACKEND = os.path.expanduser('~/my_project/ghaf-app/backend')
for line in open(os.path.join(BACKEND, '.env')):
    if '=' in line and not line.startswith('#'):
        k, v = line.strip().split('=', 1); os.environ.setdefault(k, v)
sys.path.insert(0, BACKEND)
from app.database import SessionLocal
from app.routers.reports import _build_claim_cycle_v2, CLAIM_CYCLE_V2_COLS
from app.models import Facility
from sqlalchemy import text
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

TODAY = date.today()
WINDOW = 21

def period_dates():
    if a.period:
        kind, y = a.period.upper().split('-'); y = int(y)
        return {'FY': (date(y, 1, 1), date(y, 12, 31)), 'H1': (date(y, 1, 1), date(y, 6, 30)),
                'H2': (date(y, 7, 1), date(y, 12, 31))}[kind], a.period.upper()
    d0 = date.fromisoformat(a.dfrom or '2024-01-01'); d1 = date.fromisoformat(a.dto or TODAY.isoformat())
    return (d0, d1), f'{d0:%Y%m%d}-{d1:%Y%m%d}'

def num(v):
    try: return float(v or 0)
    except (TypeError, ValueError): return 0.0

def todate(v):
    if isinstance(v, datetime): return v.date()
    if isinstance(v, date): return v
    try: return datetime.strptime(str(v)[:10], '%d/%m/%Y').date()
    except ValueError:
        try: return date.fromisoformat(str(v)[:10])
        except ValueError: return None

# ── Reconciliation remarks by denial category ────────────────────────────────
CONTRACT = ('PRCE-001', 'PRCE-007', 'PRCE-011', 'CLAI-012', 'CLAI-017', 'CLAI-023')
REMARKS = {
    'Medical necessity': ('As the activity was rendered based on the clinical presentation, requesting your consideration '
                          'to settle on a B to B basis. Awaiting your confirmation to proceed with Resub under Reconciliation.'),
    'Contract & tariff': ('The service was billed as per the agreed contract and tariff. Requesting your review and settlement '
                          'on a B to B basis. Awaiting your confirmation to proceed with Resub under Reconciliation.'),
    'Eligibility & approval': ('The service was rendered in good faith based on the eligibility and approval status at the time '
                               'of the visit. Requesting your consideration to settle on a B to B basis. Awaiting your '
                               'confirmation to proceed with Resub under Reconciliation.'),
    'Consultation visit rules': ('The consultation was rendered as clinically required for the presentation. Requesting your '
                                 'consideration to settle on a B to B basis. Awaiting your confirmation to proceed with Resub '
                                 'under Reconciliation.'),
    'Other': ('Requesting your review of the denial and settlement on a B to B basis. Awaiting your confirmation to proceed '
              'with Resub under Reconciliation.'),
}
from app.services.denial_category import classify
_GROUP = {  # reason-based category -> reconciliation remark group
    'Medical necessity': 'Medical necessity', 'Medical necessity — frequency': 'Medical necessity',
    'Medical necessity — alternative service': 'Medical necessity', 'Coding': 'Medical necessity',
    'Coding — panel composition': 'Medical necessity', 'Contract & tariff': 'Contract & tariff',
    'Contractual (CLAI-012)': 'Contract & tariff', 'Contractual (CLAI-012, no reason given)': 'Contract & tariff',
    'Prior approval': 'Eligibility & approval', 'Coverage / eligibility': 'Eligibility & approval',
    'Patient share': 'Eligibility & approval', 'Clinician licence': 'Eligibility & approval',
    'GP referral': 'Eligibility & approval', 'Inpatient overlap': 'Eligibility & approval',
    'Consultation visit rules': 'Consultation visit rules'}
def category(code, comment):
    cat, _, elsewhere = classify(comment or '', '', '', (code or '').split('|')[0].strip().upper())
    if cat in _GROUP and not elsewhere:
        return _GROUP[cat]
    return _category_by_code(code, comment)
def _category_by_code(code, comment):
    c = (code or '').split('|')[0].strip().upper()
    if c.startswith(('MNEC', 'CODE')) or c in ('CLAI-014', 'PRCE-002', 'PRCE-006', 'PRCE-008', 'PRCE-009', 'PRCE-010') \
            or re.search(r'medical(ly)?\s+(necess|justif|indicat)|not\s+(medically|clinically)', comment or '', re.I):
        return 'Medical necessity'
    if c in CONTRACT: return 'Contract & tariff'
    if c.startswith(('ELIG', 'AUTH', 'NCOV', 'COPY', 'BENX')): return 'Eligibility & approval'
    if c.startswith('MNEC-006'): return 'Consultation visit rules'
    return 'Other'

# ── Build ─────────────────────────────────────────────────────────────────────
db = SessionLocal()
fac = db.query(Facility).filter((Facility.facility_code.ilike(f'%{a.facility}%')) |
                                (Facility.facility_name.ilike(f'%{a.facility}%'))).first()
if os.environ.get('GHAF_FACILITY_ID'):
    fac = db.get(Facility, int(os.environ['GHAF_FACILITY_ID']))
if not fac: sys.exit(f'No facility matching {a.facility}')
if a.kind == 'licence_late':
    from app.services import licence_late as LL
    rows_ = LL.items(db, fac.id)
    name = (fac.facility_code if fac.facility_code not in ('DHA-F-0253862', 'DHA-F-0001604')
            else {'DHA-F-0253862': 'APOLLO', 'DHA-F-0001604': 'WECARE'}[fac.facility_code])
    outdir = os.path.expanduser(f'~/ghaf_reports/receiver-workbooks/{name}')
    os.makedirs(outdir, exist_ok=True)
    fn = os.path.join(outdir, f'{name}_Licence_Late_Resubmission_{TODAY:%Y%m%d}.xlsx')
    LL.to_workbook(fac.facility_name, rows_).save(fn)
    print(f'✅ {fn}\n   {len({x["claim_id"] for x in rows_}):,} claims, {len(rows_):,} activities; AED {sum(x["denied"] for x in rows_):,.2f}')
    sys.exit(0)
(d0, d1), tag = period_dates()
if a.kind in ('reconciliation', 'recoverability'):
    # Same workbooks as the Resubmission worklist (reason-based categories, recoverability review):
    # reconciliation = reconcilable lines only + 'Needs facility check'; recoverability = every line with its route.
    from app.services import resub_worklist as RW
    data = RW.build_worklist(db, fac.id)
    data['items'] = [x for x in data['items'] if x['bucket'] == 'reconciliation' and x.get('treatment_date')
                     and d0.isoformat() <= x['treatment_date'] <= d1.isoformat()]
    wb = RW.to_workbook(fac.facility_name, data, audience=a.kind)
    name = (fac.facility_code if fac.facility_code not in ('DHA-F-0253862', 'DHA-F-0001604')
            else {'DHA-F-0253862': 'APOLLO', 'DHA-F-0001604': 'WECARE'}[fac.facility_code])
    outdir = os.path.expanduser(f'~/ghaf_reports/receiver-workbooks/{name}')
    os.makedirs(outdir, exist_ok=True)
    fn = os.path.join(outdir, f'{name}_{a.kind.capitalize()}_{tag}_{TODAY:%Y%m%d}.xlsx')
    wb.save(fn)
    items = data['items']
    pay = [x for x in items if x.get('recon_route') == 'Recover from payer']
    print(f'✅ {fn}\n   {len(items):,} reconciliation lines; reconcilable {len(pay):,} (AED {sum(x["denied"] for x in pay):,.2f})')
    sys.exit(0)
wb_src, _, n = _build_claim_cycle_v2(db, fac.id, None, None, d0, d1, 'treatment_date')
src = wb_src.active
hdr = [c.value for c in src[1]]
ix = {h: i for i, h in enumerate(hdr)}
rows = [list(r) for r in src.iter_rows(min_row=2, values_only=True) if r and r[0] is not None]

# original submission date per claim (for ageing)
sub_dt = {x.claim_id: x.d for x in db.execute(text("""
    SELECT DISTINCT ON (claim_id) claim_id, submission_date::date AS d FROM claims
    WHERE facility_id = :f AND resubmission_key = '' ORDER BY claim_id, id"""), {'f': fac.id})}

out_rows = []
for r in rows:
    g = lambda h: r[ix[h]] if h in ix else None
    status = str(g('Claim Cycle Status') or '')
    init_den, final_rej = num(g('Initial Denied')), num(g('Final Rejection'))
    resub, recons, resub_rej = num(g('Resub Amount')), num(g('Recons Amount')), num(g('Resub Rejected'))
    ra_dt = todate(g('Latest RA File Date'))
    if a.kind == 'followup':
        awaiting = 'Awaiting RA' in status
        window_open = (init_den > 0 and resub == 0 and final_rej == 0 and ra_dt is not None
                       and (TODAY - ra_dt).days <= WINDOW)
        if not (awaiting or window_open or num(g('Outstanding')) > 0): continue
        sd = sub_dt.get(str(g('Claim Number')))
        age = (TODAY - sd).days if sd else None
        out_rows.append(r + [age, 'Requesting for claim status and settlement asap'])
    else:
        # eligible: resubmission denied by the payer and no reconciliation filed yet
        if not (resub_rej > 0 and recons == 0): continue
        cat = category(g('Denial Code'), g('TPA Comments'))
        out_rows.append(r + [cat, REMARKS[cat]])

extra = ['Age (days)', 'Provider Remarks'] if a.kind == 'followup' else ['Reconciliation Category', 'Provider Remarks']
cols = hdr + extra
by_rec = {}
for r in out_rows:
    rid = str(r[ix['Receiver Id']] or '—'); nm = str(r[ix['Receiver Name']] or '').strip()
    by_rec.setdefault((rid, nm), []).append(r)

wb = openpyxl.Workbook(); wb.remove(wb.active)
HEAD = PatternFill('solid', fgColor='1E6B75'); EXTRA = PatternFill('solid', fgColor='8BC34A')
# summary sheet
sm = wb.create_sheet('Summary')
amt_col = 'Outstanding' if a.kind == 'followup' else 'Resub Rejected'
sm.append(['Receiver Id', 'Receiver Name', 'Claims', f'{"Open" if a.kind == "followup" else "Reconcilable"} amount (AED)'])
for c in sm[1]: c.font = Font(bold=True, color='FFFFFF'); c.fill = HEAD
def amount(r):
    if a.kind == 'reconciliation': return num(r[ix['Resub Rejected']])
    return num(r[ix['Unsettled/AR']]) or num(r[ix['Outstanding']]) or num(r[ix['Initial Denied']])
for (rid, nm), rs in sorted(by_rec.items(), key=lambda kv: -sum(amount(r) for r in kv[1])):
    sm.append([rid, nm, len(rs), round(sum(amount(r) for r in rs), 2)])
sm.append(['Total', '', len(out_rows), round(sum(amount(r) for r in out_rows), 2)])
for c in sm[sm.max_row]: c.font = Font(bold=True)
for col, w in zip('ABCD', [12, 50, 10, 22]): sm.column_dimensions[col].width = w

for (rid, nm), rs in sorted(by_rec.items(), key=lambda kv: -len(kv[1])):
    title = re.sub(r'[\\/*?:\[\]]', '', f'{rid} {nm}')[:31]
    ws = wb.create_sheet(title)
    ws.append(cols)
    for i, c in enumerate(ws[1]):
        c.font = Font(bold=True, color='FFFFFF'); c.fill = EXTRA if i >= len(hdr) else HEAD
        c.alignment = Alignment(wrap_text=True, vertical='top')
    for r in sorted(rs, key=lambda r: -(r[-2] or 0) if a.kind == 'followup' else 0):
        ws.append(r)
    ws.freeze_panes = 'D2'; ws.auto_filter.ref = ws.dimensions
    for i, h in enumerate(cols, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 60 if h == 'Provider Remarks' else max(11, min(28, len(h) + 4))

name = (fac.facility_code if fac.facility_code not in ('DHA-F-0253862', 'DHA-F-0001604')
        else {'DHA-F-0253862': 'APOLLO', 'DHA-F-0001604': 'WECARE'}[fac.facility_code])
outdir = os.path.expanduser(f'~/ghaf_reports/receiver-workbooks/{name}')
os.makedirs(outdir, exist_ok=True)
fn = os.path.join(outdir, f'{name}_{"Receiver_Followup" if a.kind == "followup" else "Reconciliation"}_{tag}_{TODAY:%Y%m%d}.xlsx')
wb.save(fn)
print(f'✅ {fn}\n   {len(out_rows):,} claims across {len(by_rec)} receivers; amount AED {sum(amount(r) for r in out_rows):,.2f}')
