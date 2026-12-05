#!/usr/bin/env python3
"""
Ghaf Quarterly Claim Summary Generator
Generates PDF + Word reports for all active facilities for a given quarter.

Usage:
  python3 quarterly_report_generator.py               # auto-detect quarter from today
  python3 quarterly_report_generator.py --period Q1-2026
  python3 quarterly_report_generator.py --period Q2-2026
  python3 quarterly_report_generator.py --period Q3-2026
  python3 quarterly_report_generator.py --period annual-2026

Quarter definitions:
  Q1 = Jan–Apr   (sent May 20)
  Q2 = May–Aug   (sent Sep 20)
  Q3 = Sep–Dec   (sent Jan 20 next year)
  Annual = Jan–Dec (sent Feb 20 next year)
"""
import argparse, math, os, re, sys
import sys as _sys, os as _os; _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
from chart_fix import pad_bars
from datetime import date, timedelta
from decimal import Decimal

# ── CLI / period resolution ───────────────────────────────────────────────────
parser = argparse.ArgumentParser()
parser.add_argument('--period', help='Q1-YYYY | Q2-YYYY | Q3-YYYY | Q4-YYYY | annual-YYYY')
args = parser.parse_args()

def resolve_period(spec):
    """Return (period_start, period_end, quarter_label, short_label, out_tag).
    Calendar quarters (changed 21 Nov 2026): Q1 Jan–Mar, Q2 Apr–Jun, Q3 Jul–Sep, Q4 Oct–Dec."""
    import calendar
    QS = {1: (1, 3), 2: (4, 6), 3: (7, 9), 4: (10, 12)}
    def quarter(q, y):
        m0, m1 = QS[q]
        s, e = date(y, m0, 1), date(y, m1, calendar.monthrange(y, m1)[1])
        return s, e, f'Q{q} {y}', f'{s:%b} – {e:%b} {y}', f'Q{q}-{y}'
    if spec:
        p = spec.lower()
        if p.startswith('annual-'):
            y = int(p.split('-')[1])
            return date(y,1,1), date(y,12,31), f'Annual {y}', f'Jan – Dec {y}', f'annual-{y}'
        m = re.fullmatch(r'q([1-4])-(\d{4})', p)
        if m:
            return quarter(int(m[1]), int(m[2]))
        sys.exit(f'Unknown period: {spec}. Use Q1-YYYY … Q4-YYYY or annual-YYYY')
    # No period given: the most recently completed quarter
    today = date.today()
    q = (today.month - 1) // 3          # 0 = we are in Q1, so last completed is Q4 of last year
    return quarter(4, today.year - 1) if q == 0 else quarter(q, today.year)

period_start, period_end, quarter_label, period_str, out_tag = resolve_period(args.period)

OUT_DIR = os.path.expanduser(f'~/ghaf_reports/quarterly/{out_tag}')
os.makedirs(OUT_DIR, exist_ok=True)

LOGO        = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets', 'ghaf_logo.png')
SKIP_CODES  = {'GHAF-001'}
SKIP_USERS  = {'', 'N/A', 'demo_user', 'n/a'}
DB_ENV_PATH = os.path.expanduser('~/my_project/ghaf-app/backend/.env')

# Friendly file-name overrides for facilities whose codes are DHA portal IDs
FILE_NAME_OVERRIDES = {
    'DHA-F-0001604': 'WECARE',
    'DHA-F-0253862': 'APOLLO',
}

# ── Load DATABASE_URL ─────────────────────────────────────────────────────────
db_url = None
if os.path.exists(DB_ENV_PATH):
    for line in open(DB_ENV_PATH):
        if line.startswith('DATABASE_URL='):
            db_url = line.strip().split('=', 1)[1]
            break
db_url = db_url or os.environ.get('DATABASE_URL', 'postgresql+psycopg2://ghaf@localhost:5432/ghaf_app')

from sqlalchemy import create_engine, text
engine = create_engine(db_url)

# ── Colours ───────────────────────────────────────────────────────────────────
from reportlab.lib.colors import HexColor, white
C_TEAL      = HexColor('#1E6B75')
C_TEAL_DARK = HexColor('#144D56')
C_LIME      = HexColor('#8BC34A')
C_GREY      = HexColor('#333333')
C_MID_GREY  = HexColor('#666666')
C_LIGHT_BG  = HexColor('#F2F8F9')
C_WHITE     = white

# ── ReportLab ─────────────────────────────────────────────────────────────────
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.platypus import (
    BaseDocTemplate, PageTemplate, Frame, Paragraph, Spacer,
    Table, TableStyle, PageBreak, NextPageTemplate
)
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER, TA_RIGHT
from reportlab.platypus.flowables import Flowable

W, H = A4
ML = 2.2*cm; MR = 2.2*cm; MT = 2.2*cm; MB = 1.8*cm
TW = W - ML - MR

def s(name, **kw):
    d = dict(fontName='Helvetica', fontSize=10, leading=14,
             textColor=C_GREY, spaceAfter=5, spaceBefore=2)
    d.update(kw); return ParagraphStyle(name, **d)

ST = {
    'body':      s('body'),
    'small':     s('small', fontSize=8.5, leading=12),
    'italic':    s('italic', fontName='Helvetica-Oblique', fontSize=9, textColor=C_MID_GREY),
    'cov_title': s('cov_title', fontName='Helvetica-Bold', fontSize=24,
                   leading=30, textColor=C_TEAL_DARK, spaceAfter=4),
    'cov_sub':   s('cov_sub', fontName='Helvetica-Bold', fontSize=13,
                   textColor=C_TEAL, spaceAfter=6),
    'cov_meta':  s('cov_meta', fontSize=9.5, textColor=C_MID_GREY,
                   fontName='Helvetica-Oblique', spaceAfter=4),
    'th':        s('th', fontName='Helvetica-Bold', fontSize=8.5,
                   textColor=C_WHITE, alignment=TA_CENTER, spaceAfter=0),
    'td':        s('td', fontSize=8.5, leading=12, textColor=C_GREY, spaceAfter=0),
    'td_r':      s('td_r', fontSize=8.5, leading=12, textColor=C_GREY,
                   alignment=TA_RIGHT, spaceAfter=0),
    'td_b':      s('td_b', fontName='Helvetica-Bold', fontSize=8.5,
                   leading=12, textColor=C_TEAL_DARK, spaceAfter=0),
    'td_br':     s('td_br', fontName='Helvetica-Bold', fontSize=8.5,
                   leading=12, textColor=C_TEAL_DARK, alignment=TA_RIGHT, spaceAfter=0),
    'kpi_lbl':   s('kpi_lbl', fontSize=8, textColor=C_MID_GREY,
                   fontName='Helvetica-Oblique', spaceAfter=1),
    'kpi_val':   s('kpi_val', fontName='Helvetica-Bold', fontSize=15,
                   textColor=C_TEAL_DARK, spaceAfter=1),
    'kpi_sub':   s('kpi_sub', fontSize=8, textColor=C_MID_GREY,
                   fontName='Helvetica-Oblique', spaceAfter=0),
    'sec_head':  s('sec_head', fontName='Helvetica-Bold', fontSize=13,
                   textColor=C_TEAL_DARK, spaceAfter=4, spaceBefore=14),
}

def P(text, st='body'): return Paragraph(str(text), ST[st])
def Sp(h):              return Spacer(1, h)
def fmt(v):             return f'{float(v):,.2f}' if v else '0.00'
def pct(a, b):          return f'{float(a)/float(b)*100:.1f}%' if b and float(b) else '—'

# ── Flowables ─────────────────────────────────────────────────────────────────
class TealHR(Flowable):
    def __init__(self, col=None, t=0.8, sb=2, sa=6):
        super().__init__()
        self.col = col or C_TEAL; self.t = t; self.spaceBefore = sb; self.spaceAfter = sa
    def wrap(self, aw, ah): self._aw = aw; return (aw, self.t+2)
    def draw(self):
        self.canv.setStrokeColor(self.col); self.canv.setLineWidth(self.t)
        self.canv.line(0, self.t/2, self._aw, self.t/2)

class LimeLine(Flowable):
    def __init__(self, ww=60, t=4):
        super().__init__(); self.lw = ww; self.t = t; self.spaceAfter = 8; self.spaceBefore = 2
    def wrap(self, aw, ah): return (aw, self.t+4)
    def draw(self):
        self.canv.setStrokeColor(C_LIME); self.canv.setLineWidth(self.t)
        self.canv.line(0, self.t/2, self.lw, self.t/2)

class SecHead(Flowable):
    def __init__(self, num, title):
        super().__init__()
        self.num = str(num); self.title = title
        self.spaceAfter = 6; self.spaceBefore = 16
    def wrap(self, aw, ah): self._aw = aw; return (aw, 22)
    def draw(self):
        c = self.canv
        c.setFont('Helvetica-Bold', 13); c.setFillColor(C_TEAL)
        c.drawString(0, 6, f'{self.num}.')
        nw = c.stringWidth(f'{self.num}.  ', 'Helvetica-Bold', 13)
        c.setFillColor(C_TEAL_DARK); c.drawString(nw, 6, self.title)
        c.setStrokeColor(C_TEAL); c.setLineWidth(0.8); c.line(0, 0, self._aw, 0)

def HR(): return TealHR()

# ── Page backgrounds ──────────────────────────────────────────────────────────
def draw_cover(canv, doc):
    canv.saveState()
    canv.setFillColor(C_TEAL_DARK); canv.rect(0, H-1.1*cm, W, 1.1*cm, fill=1, stroke=0)
    canv.setFillColor(C_LIME);      canv.rect(0, H-1.35*cm, W, 0.25*cm, fill=1, stroke=0)
    canv.setFillColor(C_TEAL_DARK); canv.rect(0, 0, W, 1.0*cm, fill=1, stroke=0)
    canv.setFillColor(C_LIME);      canv.rect(0, 1.0*cm, W, 0.2*cm, fill=1, stroke=0)
    canv.setFillColor(C_TEAL);      canv.rect(0, 1.2*cm, 0.35*cm, H-2.5*cm, fill=1, stroke=0)
    def hex_lines(cx, cy, r, col, lw=0.8):
        canv.setStrokeColor(col); canv.setLineWidth(lw)
        pts = [(cx+r*math.cos(math.radians(60*i+30)), cy+r*math.sin(math.radians(60*i+30))) for i in range(6)]
        canv.lines([(pts[i][0], pts[i][1], pts[(i+1)%6][0], pts[(i+1)%6][1]) for i in range(6)])
    hex_lines(W*0.82, H*0.38, 52, HexColor('#D0E8EB'), 1.0)
    hex_lines(W*0.82, H*0.38, 38, HexColor('#8BC34A'), 0.6)
    hex_lines(W*0.72, H*0.26, 28, HexColor('#D0E8EB'), 0.7)
    hex_lines(W*0.88, H*0.52, 22, HexColor('#8BC34A'), 0.6)
    if os.path.exists(LOGO):
        canv.drawImage(LOGO, W-3.5*cm, H-3.5*cm, width=2.8*cm, height=2.8*cm,
                       mask='auto', preserveAspectRatio=True)
    canv.setFont('Helvetica-Bold', 7); canv.setFillColor(C_WHITE)
    canv.drawString(1.5*cm, 0.35*cm,
        'Ghaf Medical Billing Services EST  |  www.ghafservices.com  |  contact@ghafservices.com')
    canv.restoreState()

def make_interior_cb(fac_name):
    def draw_interior(canv, doc):
        canv.saveState()
        canv.setFillColor(C_TEAL_DARK); canv.rect(0, 0, 0.4*cm, H, fill=1, stroke=0)
        canv.setFillColor(C_LIME);      canv.rect(0.4*cm, 0, 0.12*cm, H*0.35, fill=1, stroke=0)
        canv.setFillColor(C_LIGHT_BG);  canv.rect(0, 0, W, 1.1*cm, fill=1, stroke=0)
        canv.setStrokeColor(C_TEAL); canv.setLineWidth(0.6); canv.line(0, 1.1*cm, W, 1.1*cm)
        if os.path.exists(LOGO):
            canv.drawImage(LOGO, W-MR-1.6*cm, H-2.4*cm, width=1.6*cm, height=1.6*cm,
                           mask='auto', preserveAspectRatio=True)
        canv.setFont('Helvetica-Bold', 7); canv.setFillColor(C_TEAL_DARK)
        canv.drawString(0.8*cm, 0.55*cm, 'Ghaf Medical Billing Services EST')
        canv.setFont('Helvetica', 7); canv.setFillColor(C_MID_GREY)
        canv.drawString(0.8*cm, 0.25*cm,
            f'Quarterly Claim Summary  |  {fac_name}  |  {quarter_label}')
        canv.setFont('Helvetica', 7); canv.setFillColor(C_MID_GREY)
        canv.drawRightString(W-1.5*cm, 0.38*cm, f'Page {doc.page}')
        canv.restoreState()
    return draw_interior

# ── Table builder ─────────────────────────────────────────────────────────────
def build_table(headers, rows, col_widths, total_row=True, left_cols=(0,)):
    head = [P(h, 'th') for h in headers]
    data = [head]
    for i, row in enumerate(rows):
        is_total = total_row and i == len(rows)-1
        fmt_row = []
        for j, cell in enumerate(row):
            if is_total:
                fmt_row.append(P(cell, 'td_br') if j > 0 else P(cell, 'td_b'))
            else:
                fmt_row.append(P(cell, 'td') if j in left_cols else P(cell, 'td_r'))
        data.append(fmt_row)
    style = [
        ('BACKGROUND',     (0,0),  (-1,0),  C_TEAL),
        ('ROWBACKGROUNDS', (0,1),  (-1,-1), [C_WHITE, C_LIGHT_BG]),
        ('GRID',           (0,0),  (-1,-1), 0.4, HexColor('#CCDDDF')),
        ('TOPPADDING',     (0,0),  (-1,-1), 4),
        ('BOTTOMPADDING',  (0,0),  (-1,-1), 4),
        ('LEFTPADDING',    (0,0),  (-1,-1), 6),
        ('RIGHTPADDING',   (0,0),  (-1,-1), 6),
        ('ALIGN',          (1,0),  (-1,-1), 'RIGHT'),
    ]
    if total_row and len(rows) > 0:
        last = len(data)-1
        style += [
            ('BACKGROUND', (0,last), (-1,last), HexColor('#E8F4F6')),
            ('LINEABOVE',  (0,last), (-1,last), 1.0, C_TEAL),
        ]
    t = Table(data, colWidths=col_widths, repeatRows=1)
    t.setStyle(TableStyle(style))
    return t

# ── DB Queries ────────────────────────────────────────────────────────────────
def get_facilities(conn):
    _ensure_claim_cycle(conn)
    return conn.execute(text("""
        SELECT id, facility_code, facility_name
        FROM facilities
        WHERE is_active = true
          AND facility_code NOT IN ('GHAF-001')
          AND (   COALESCE(eclaimlink_username, '') NOT IN ('', 'N/A', 'demo_user', 'n/a')
               OR COALESCE(riayati_username, '')    NOT IN ('', 'N/A', 'n/a'))   -- Riayati-only facilities too
          AND (CAST(:only_fid AS int) IS NULL OR id = CAST(:only_fid AS int))
        ORDER BY facility_name
    """), {"only_fid": int(os.environ["GHAF_FACILITY_ID"]) if os.environ.get("GHAF_FACILITY_ID") else None}).fetchall()

# Denial-code descriptions and text shortener used by the shared builders
try:
    sys.path.insert(0, os.path.expanduser('~/my_project/ghaf-app/backend'))
    from app.routers.reports import DENIAL_CODE_MAP as _DCM
    DENIAL_DESC = {k: v.get('description', '') for k, v in _DCM.items()}
except Exception:
    DENIAL_DESC = {}

def _short(s, n=110):
    s = ' '.join(str(s or '').split())
    return s if len(s) <= n else s[:n-1] + '…'

# Quarterly labels used by the shared builders
period_label, dispatch_note = quarter_label, 'Quarterly report'

def _ensure_claim_cycle(conn):
    """The figures come from the app's shared claim-cycle calculation (claim_outcome in the database, see
    backend/app/services/claim_cycle.py). Rebuild its per-claim table first if claims/remittances changed."""
    if conn.execute(text("SELECT claim_cycle_stale()")).scalar():
        conn.execute(text("CALL claim_cycle_refresh()"))
        conn.commit()

# Per-claim financials: the shared Claim Cycle V2 calculation; params :fid, :s, :e (treatment-date range)
PER_CLAIM_CTES = """
        WITH outcome AS (
            SELECT claim_id, sub_month, net AS initial_net, ra_net, paid AS paid_amount, ra_count,
                   resub_net, recons_net, last_ra AS latest_ra_date, denial,
                   final_rejection, resub_rejected, reconcilable, window_open, outstanding, unsettled_ar
            FROM claim_outcome(CURRENT_DATE)
            WHERE facility_id = :fid AND enc0::date >= :s AND enc0::date <= :e
        )
"""

def get_denial_codes(conn, fac_id):
    """Denied amount per treatment month and denial code, from the latest RA's denied service lines
    of claims counted as Denied (Final Rejection + Resub Rejected)."""
    return conn.execute(text(PER_CLAIM_CTES + """
        , den AS (SELECT claim_id, sub_month FROM outcome WHERE final_rejection + resub_rejected > 0),
        lr AS (SELECT DISTINCT ON (r.claim_id) r.claim_id, r.id AS rid
               FROM remittances r JOIN den USING (claim_id)
               WHERE r.facility_id = :fid ORDER BY r.claim_id, r.id DESC)
        SELECT den.sub_month AS month_dt, SPLIT_PART(UPPER(TRIM(a.denial_code)), '|', 1) AS code,
               SUM(GREATEST(COALESCE(a.net, 0) - COALESCE(a.paid_amount, 0), 0)) AS amt
        FROM den JOIN lr USING (claim_id)
        JOIN remittance_activity_details a ON a.remittance_id_fk = lr.rid
        WHERE COALESCE(TRIM(a.denial_code), '') <> ''
        GROUP BY 1, 2
    """), {'fid': fac_id, 's': period_start, 'e': period_end}).fetchall()

def claim_outcomes(conn, fac_id, start, end):
    """Per-claim figures keyed by claim_id: submitted, ra_net, paid, denied, outstanding."""
    rows = conn.execute(text(PER_CLAIM_CTES + """
        SELECT claim_id, initial_net AS submitted, ra_net, paid_amount AS paid,
               final_rejection + resub_rejected AS denied, outstanding
        FROM outcome
    """), {'fid': fac_id, 's': start, 'e': end})
    return {r.claim_id: r for r in rows}

def get_period_data(conn, fac_id):
    """
    Returns (summary_row, monthly_rows) using the same per-claim financial logic
    as ClaimCycleV2 (_build_claim_cycle_v2 in backend reports.py):
      - Date filter   : claims.encounter_start (treatment date) within the period,
                        initial submission (S1) claims only; months by encounter month
      - Net Submitted : earliest S1 net_amount, with ClaimCycleV2's two fallbacks:
                        0 → latest RA net_amount; then floored at total paid (PRCE-001 delta)
      - RA Net        : = Net Submitted when RA received  (UAE DHA rule)
      - Paid          : SUM(remittances.paid_amount) across ALL RAs for the claim
      - Denied        : Final Rejection + Resub Rejected
                        Final Rejection = denial when no resub filed
                        Resub Rejected  = min(resub_net, denial) when resub AND 2nd RA denied
      - Outstanding   : No RA → Net Submitted · S3 Recons filed → min(recons, denial)
                        · Resub awaiting 2nd RA → min(resub, denial) · else 0
    """
    base_ctes = PER_CLAIM_CTES
    params = {'fid': fac_id, 's': period_start, 'e': period_end}

    summary = conn.execute(text(base_ctes + """
        SELECT
            COUNT(*)                                AS cnt,
            COALESCE(SUM(initial_net),     0)       AS net_submitted,
            COALESCE(SUM(ra_net),          0)       AS ra_net_total,
            COALESCE(SUM(paid_amount),     0)       AS paid_total,
            COALESCE(SUM(final_rejection), 0)       AS final_rejection,
            COALESCE(SUM(resub_rejected),  0)       AS resub_rejected,
            COALESCE(SUM(unsettled_ar),    0)       AS unsettled_ar,
            COALESCE(SUM(outstanding),     0)       AS outstanding,
            COALESCE(SUM(reconcilable),    0)       AS reconcilable,
            COALESCE(SUM(window_open),     0)       AS window_open
        FROM outcome
    """), params).fetchone()

    monthly = conn.execute(text(base_ctes + """
        SELECT
            TO_CHAR(sub_month, 'Mon YYYY')          AS month_label,
            sub_month                               AS month_dt,
            COUNT(*)                                AS cnt,
            COALESCE(SUM(initial_net),     0)       AS submitted,
            COALESCE(SUM(ra_net),          0)       AS ra_net,
            COALESCE(SUM(paid_amount),     0)       AS paid,
            COALESCE(SUM(final_rejection), 0)       AS final_rejection,
            COALESCE(SUM(resub_rejected),  0)       AS resub_rejected,
            COALESCE(SUM(outstanding),     0)       AS outstanding
        FROM outcome
        GROUP BY sub_month
        ORDER BY sub_month
    """), params).fetchall()

    return summary, monthly



# ── Receiver-wise and clinician-wise breakdowns (added 21 Nov 2026) ─────────
def _load_clinician_names():
    import csv
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets'); out = {}
    for fn in ('eclaimlink_clinicians.csv', 'clinician_names.csv'):
        try:
            with open(os.path.join(base, fn), newline='') as fh:
                for r in csv.DictReader(fh):
                    out[r['license'].strip().upper()] = r['name'].strip()
        except OSError:
            pass
    return out
_CLIN = None
def clinician_label(lic):
    global _CLIN
    if _CLIN is None: _CLIN = _load_clinician_names()
    k = str(lic or '').strip().upper()
    n = _CLIN.get(k) or (_CLIN.get('MOH' + k) if k[:1] == 'D' and k[1:].isdigit() else '')
    return f'{n} ({lic})' if n else (str(lic) if lic else '—')

_RNAME = None
def receiver_name(conn, rid, nm):
    """Receiver display name: claim's own name, else the most used name in claims, else the eClaimLink list."""
    global _RNAME
    if nm and nm != rid: return nm
    if _RNAME is None:
        _RNAME = {}
        try:
            import json
            p = os.path.expanduser('~/my_project/ghaf-app/backend/app/data/eclaimlink_payers.json')
            d = json.load(open(p))
            items = d.items() if isinstance(d, dict) else ((x.get('code'), x.get('name')) for x in d)
            for k, v in items:
                if k and v: _RNAME[str(k).upper()] = v if isinstance(v, str) else (v.get('name') or '')
        except Exception:
            pass
        for r in conn.execute(text("""SELECT DISTINCT ON (receiver_id) receiver_id, TRIM(receiver_name) AS nm
                FROM (SELECT receiver_id, receiver_name, COUNT(*) n FROM claims WHERE COALESCE(TRIM(receiver_name), '') <> ''
                      GROUP BY 1, 2) x ORDER BY receiver_id, n DESC""")):
            if r.nm and r.nm != r.receiver_id: _RNAME[str(r.receiver_id).upper()] = r.nm
    return _RNAME.get(str(rid or '').upper(), '')

def get_breakdowns(conn, fac_id):
    """Per-claim outcomes joined to the initial claim's receiver and clinician."""
    rows = conn.execute(text(PER_CLAIM_CTES + """
        , who AS (SELECT DISTINCT ON (c.claim_id) c.claim_id, c.receiver_id, TRIM(c.receiver_name) AS receiver_name,
                         COALESCE(NULLIF(TRIM(c.clinician_id), ''), NULLIF(TRIM(c.clinician_name), '')) AS cn
                  FROM claims c WHERE c.facility_id = :fid AND c.resubmission_key = ''
                    AND c.encounter_start::date BETWEEN :s AND :e ORDER BY c.claim_id, c.id)
        SELECT o.claim_id, o.initial_net AS submitted, o.ra_net, o.paid_amount AS paid,
               o.final_rejection + o.resub_rejected AS denied, o.outstanding,
               w.receiver_id, w.receiver_name, w.cn
        FROM outcome o LEFT JOIN who w USING (claim_id)
    """), {'fid': fac_id, 's': period_start, 'e': period_end}).fetchall()
    def group(keyf, labelf):
        g = {}
        for r in rows:
            k = keyf(r); v = g.setdefault(k, [0, Decimal('0'), Decimal('0'), Decimal('0'), Decimal('0'), Decimal('0')])
            v[0] += 1
            for i, fld in enumerate(('submitted', 'ra_net', 'paid', 'denied', 'outstanding'), 1):
                v[i] += Decimal(str(getattr(r, fld) or 0))
        out = [[labelf(k)] + v for k, v in sorted(g.items(), key=lambda kv: -kv[1][1])]
        tot = ['Total', sum(x[1] for x in out)] + [sum((x[i] for x in out), Decimal('0')) for i in range(2, 7)]
        return out + [tot]
    rec = group(lambda r: (r.receiver_id or '—', receiver_name(conn, r.receiver_id, r.receiver_name)),
                lambda k: f'{_short(k[1], 40)} ({k[0]})' if k[1] else k[0])
    cli = group(lambda r: r.cn or '—', clinician_label)
    return rec, cli

BRK_HEAD = ['{}', 'Claims', 'Submitted<br/>(AED)', 'RA Net<br/>(AED)', 'Paid<br/>(AED)', 'Denied<br/>(AED)', 'Outstanding<br/>(AED)']
def _brk_rows(rows):
    return [[r[0], f'{int(r[1]):,}'] + [fmt(x) for x in r[2:]] for r in rows]


# ── Top denial reasons with concise, factual insights (21 Nov 2026; replaces the paid/denied rate chart) ──
ACTIVITY_DESC = {
    '9': 'Consultation – GP (initial)', '9.01': 'Consultation – GP follow-up (free)',
    '9.02': 'Consultation – GP repeat', '10': 'Consultation – Specialist (initial)',
    '10.01': 'Consultation – Specialist follow-up (free)', '10.02': 'Consultation – Specialist repeat',
    '11': 'Consultation – Consultant (initial)', '11.02': 'Consultation – Consultant repeat',
    '86140': 'C-reactive protein (CRP)', '85025': 'CBC with automated differential',
    '80061': 'Lipid panel', '83036': 'Haemoglobin A1c (HbA1c)', '84443': 'TSH',
    '84439': 'Free T4', '84481': 'Free T3', '84550': 'Uric acid',
    '86738': 'Mycoplasma antibody', '86060': 'Antistreptolysin O (ASO) titre',
    '87804': 'Influenza rapid immunoassay', '87880': 'Strep A rapid test',
    '82565': 'Creatinine', '84460': 'ALT (SGPT)', '84450': 'AST (SGOT)',
    '82947': 'Glucose, quantitative', '82465': 'Cholesterol, total', '83721': 'LDL cholesterol, direct',
    '84478': 'Triglycerides', '82306': 'Vitamin D, 25-hydroxy', '82607': 'Vitamin B12',
    '82728': 'Ferritin', '83540': 'Iron', '82310': 'Calcium, total', '84484': 'Troponin, quantitative',
    '84702': 'hCG, quantitative', '82043': 'Urine microalbumin', '80076': 'Hepatic function panel',
    '81001': 'Urinalysis with microscopy', '85652': 'ESR, automated',
    '93000': 'ECG with interpretation', '93306': 'Echocardiography, transthoracic (complete)',
    '93015': 'Cardiovascular stress test', '94640': 'Nebulizer / inhalation treatment',
    '96360': 'IV hydration, initial hour', '96361': 'IV hydration, each additional hour',
    '96365': 'IV infusion, initial hour', '96374': 'IV push, single/initial drug',
    '96375': 'IV push, each additional drug', '96372': 'Therapeutic injection (SC/IM)',
    '76700': 'Ultrasound abdomen, complete', '76856': 'Ultrasound pelvis, complete',
    '69210': 'Removal of impacted cerumen', '17110': 'Destruction of benign lesions (e.g. warts)',
    '31231': 'Nasal endoscopy, diagnostic', '92100': 'Serial tonometry', '97602': 'Wound debridement, non-selective',
    'D0220': 'Periapical radiograph (first)', 'D1110': 'Prophylaxis (cleaning) – adult',
    'D2391': 'Resin composite – 1 surface, posterior', 'D2392': 'Resin composite – 2 surfaces, posterior',
    'D2393': 'Resin composite – 3 surfaces, posterior', 'D2394': 'Resin composite – 4+ surfaces, posterior',
    'D2332': 'Resin composite – 3 surfaces, anterior', 'D2335': 'Resin composite – 4+ surfaces, anterior',
    'D2740': 'Crown – porcelain/ceramic', 'D2751': 'Crown – porcelain fused to base metal',
    'D3320': 'Root canal – premolar', 'D3330': 'Root canal – molar', 'D7210': 'Surgical extraction',
}

def activity_desc(code):
    c = str(code or '').strip()
    if c in ACTIVITY_DESC: return ACTIVITY_DESC[c]
    if c.count('-') >= 2: return 'Drug (DHA drug code)'
    return ''

import re as _re2
_ID_TOKEN = _re2.compile(r"\b(?=[A-Za-z0-9/._-]*\d)[A-Za-z0-9/._-]{3,}\b")
def _remark_parts(txt):
    """Split a TPA comment into its reasons (joined with ~ or numbered) and return (theme, clean text) pairs;
    reference-only remarks (tags, IDs) are dropped."""
    out = []
    for p in _re2.split(r"~|\n|\s\d+\.\s", txt or ''):
        clean = _re2.sub(r"^\s*\d+[.)]\s*", "", p).strip()
        t = _ID_TOKEN.sub("#", clean)
        t = _re2.sub(r"[{}\[\]()]", " ", t); t = _re2.sub(r"\s+", " ", t).strip(" #.-").lower()
        t = _re2.sub(r"^(tag|ref|reference|claim|auth|approval) ?#?$", "", t).strip()
        if len(t) >= 4 and _re2.search(r"[a-z]{3}", t):
            clean = _re2.sub(r"\{[^}]*\}", "", clean).strip(" ,;.")
            segs = list(dict.fromkeys(x.strip() for x in _re2.split(r"[,;]\s*", clean) if x.strip()))  # drop repeats
            out.append((t, ', '.join(segs)))
    return out

def top_remark(rs, codes_by_claim=None):
    """TPA remark covering the largest denied amount for this code (21 Nov 2026: ranked by amount, not count).
    A claim's remark is only used when it clearly belongs to this code: the claim was denied for this code
    alone, or the remark part names the code. Raw 'Activity ID: n - CODE' references are skipped."""
    code = rs[0].code if rs else ''
    claim_amt = {}
    for x in rs: claim_amt[x.claim_id] = claim_amt.get(x.claim_id, 0.0) + float(x.amt)
    total = sum(claim_amt.values())
    amt, cnt, sample, seen = {}, {}, {}, set()
    for x in rs:
        if x.claim_id in seen: continue
        seen.add(x.claim_id)
        parts = [(t, c) for t, c in _remark_parts(x.tpa_comments) if not _re2.match(r'activity id\b', t)]
        if len((codes_by_claim or {}).get(x.claim_id, {code})) != 1:
            parts = [(t, c) for t, c in parts if code.lower() in t]
        keys = {}
        for t, clean in parts:   # merge wordings that differ only in codes, numbers or punctuation
            k = _re2.sub(r'\s+', ' ', _re2.sub(r'[^a-z ]', ' ', _re2.sub(r'\([^)]*\)', '', clean.lower()))).strip()
            if k: keys.setdefault(k, clean)
        for t, clean in keys.items():
            amt[t] = amt.get(t, 0.0) + claim_amt[x.claim_id]; cnt[t] = cnt.get(t, 0) + 1; sample.setdefault(t, clean)
    if not amt: return '—'
    t = max(amt, key=amt.get)
    return f'{_short(sample[t], 60)} <font size=7 color="#5F7579">(AED {fmt(amt[t])} · {amt[t] / total * 100:.0f}% · {cnt[t]} claims)</font>'

def get_top_denials(conn, fac_id, top_n=5):
    """Denied service lines (latest RA of claims counted as Denied), with receiver / clinician / month."""
    rows = conn.execute(text(PER_CLAIM_CTES + """
        , den AS (SELECT claim_id, sub_month FROM outcome WHERE final_rejection + resub_rejected > 0),
        lr AS (SELECT DISTINCT ON (r.claim_id) r.claim_id, r.id AS rid
               FROM remittances r JOIN den USING (claim_id)
               WHERE r.facility_id = :fid ORDER BY r.claim_id, r.id DESC),
        who AS (SELECT DISTINCT ON (c.claim_id) c.claim_id, c.receiver_id, TRIM(c.receiver_name) AS receiver_name,
                       COALESCE(NULLIF(TRIM(c.clinician_id), ''), NULLIF(TRIM(c.clinician_name), '')) AS cn
                FROM claims c WHERE c.facility_id = :fid AND c.resubmission_key = ''
                  AND c.encounter_start::date BETWEEN :s AND :e ORDER BY c.claim_id, c.id)
        SELECT den.claim_id, den.sub_month, SPLIT_PART(UPPER(TRIM(a.denial_code)), '|', 1) AS code,
               TRIM(a.activity_code) AS act,
               GREATEST(COALESCE(a.net, 0) - COALESCE(a.paid_amount, 0), 0) AS amt,
               w.receiver_id, w.receiver_name, w.cn, rr.tpa_comments
        FROM den JOIN lr USING (claim_id)
        JOIN remittances rr ON rr.id = lr.rid
        JOIN remittance_activity_details a ON a.remittance_id_fk = lr.rid
        LEFT JOIN who w ON w.claim_id = den.claim_id
        WHERE COALESCE(TRIM(a.denial_code), '') <> ''
    """), {'fid': fac_id, 's': period_start, 'e': period_end}).fetchall()
    rows = [r for r in rows if float(r.amt or 0) > 0]
    if not rows: return None
    total = sum(float(r.amt) for r in rows)
    by = {}
    for r in rows: by.setdefault(r.code, []).append(r)
    ranked = sorted(by.items(), key=lambda kv: -sum(float(x.amt) for x in kv[1]))
    def top(rs, key, n=1):
        g = {}
        for x in rs:
            k = key(x); g[k] = g.get(k, 0.0) + float(x.amt)
        return sorted(g.items(), key=lambda kv: -kv[1])[:n]
    codes_by_claim = {}
    for r in rows: codes_by_claim.setdefault(r.claim_id, set()).add(r.code)
    table = []
    for code, rs in ranked[:top_n]:
        amt = sum(float(x.amt) for x in rs)
        table.append((code, DENIAL_DESC.get(code, ''), len({x.claim_id for x in rs}), len(rs), amt, amt / total * 100, top_remark(rs, codes_by_claim)))
    code, rs = ranked[0]; amt = sum(float(x.amt) for x in rs)
    acts = top(rs, lambda x: x.act, 3)
    recv = top(rs, lambda x: (x.receiver_id, receiver_name(conn, x.receiver_id, x.receiver_name)), 2)
    clin = top(rs, lambda x: x.cn, 2)
    mons = top(rs, lambda x: x.sub_month, 12)
    return dict(total=total, table=table, code=code, amt=amt, acts=acts, recv=recv, clin=clin,
                months=sorted(mons), n_codes=len(by))

def insight_rows(td):
    """Rows (breakdown, item, AED, share) for the top denial code."""
    amt = td['amt']; rows = []
    def add(label, items):
        for i, (name, v) in enumerate(items):
            rows.append([label if i == 0 else '', name, fmt(v), f'{v / amt * 100:.0f}%'])
    add('Service', [(f'{c} {activity_desc(c)}'.strip(), v) for c, v in td['acts']])
    add('Receiver', [(f'{_short(n or rid, 50)} ({rid})', v) for (rid, n), v in td['recv']])
    add('Clinician', [(clinician_label(k), v) for k, v in td['clin']])
    return rows

def top_denial_insights(td):
    """Short factual bullets about the top denial code (no interpretation)."""
    if not td: return []
    code, amt = td['code'], td['amt']
    pc = lambda v: f'{v / amt * 100:.0f}%'
    out = [f'<b>{code}</b> ({_short(DENIAL_DESC.get(code, "") or "no description", 70)}) is the largest denial reason: '
           f'AED {fmt(amt)}, {td["table"][0][5]:.0f}% of all denied amounts this quarter.']
    a = '; '.join(f'{c}{" " + activity_desc(c) if activity_desc(c) else ""} – AED {fmt(v)} ({pc(v)})' for c, v in td['acts'])
    out.append(f'<b>Services most affected:</b> {a}.')
    r = '; '.join(f'{_short(n or rid, 45)} ({rid}) – {pc(v)}' for (rid, n), v in td['recv'])
    out.append(f'<b>Receivers:</b> {r}.')
    c = '; '.join(f'{clinician_label(k)} – {pc(v)}' for k, v in td['clin'])
    out.append(f'<b>Clinicians:</b> {c}.')
    if len(td['months']) > 1:
        m = ', '.join(f'{d:%b} AED {fmt(v)}' for d, v in td['months'])
        out.append(f'<b>By treatment month:</b> {m}.')
    return out

# ── Word helpers ──────────────────────────────────────────────────────────────
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def _rgb(h): h=h.lstrip('#'); return RGBColor(int(h[:2],16),int(h[2:4],16),int(h[4:],16))

def set_cell_bg(cell, hex_color):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hex_color.lstrip('#'))
    tcPr.append(shd)

def style_header_row(row):
    for cell in row.cells:
        set_cell_bg(cell, '1E6B75')
        for p in cell.paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in p.runs:
                run.bold = True; run.font.color.rgb = RGBColor(255,255,255); run.font.size = Pt(9)

def add_section_heading(doc, num, title):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(18); p.paragraph_format.space_after = Pt(4)
    run = p.add_run(f'{num}. {title}')
    run.bold = True; run.font.size = Pt(13); run.font.color.rgb = _rgb('144D56')

# ── PDF builder ───────────────────────────────────────────────────────────────
def chart_month_outcome(monthly):
    """Same pattern as the claim submission report (21 Nov 2026): stacked Paid / Denied / Outstanding bars,
    a dot for the submitted amount, and the denial % of remitted (RA Net) on the right axis."""
    import io, matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    from reportlab.platypus import Image
    lab  = [m.month_label[:3] + ' ' + m.month_label[-2:] for m in monthly]
    paid = [float(m.paid) for m in monthly]
    den  = [float(m.final_rejection) + float(m.resub_rejected) for m in monthly]
    out  = [float(m.outstanding) for m in monthly]
    subm = [float(m.submitted) for m in monthly]
    fig, ax = plt.subplots(figsize=(7.4, 2.9))
    x = range(len(lab))
    ax.bar(x, paid, 0.6, color='#1E6B75', label='Paid')
    ax.bar(x, den, 0.6, bottom=paid, color='#C0392B', label='Denied')
    ax.bar(x, out, 0.6, bottom=[p_ + d_ for p_, d_ in zip(paid, den)], color='#E8A33D', label='Outstanding')
    ax.plot(x, subm, 'o', color='#144D56', ms=4, label='Submitted')
    ax.set_xticks(list(x)); ax.set_xticklabels(lab, fontsize=8)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f'{v/1000:,.0f}k'))
    ax.tick_params(axis='y', labelsize=8, colors='#5F7579')
    ax.grid(axis='y', color='#EEF3F4', lw=0.8); ax.set_axisbelow(True)
    ax2 = ax.twinx()
    ran_ = [float(m.ra_net) for m in monthly]   # denial % is on the remitted amount (RA Net), never submitted
    rate = [d / r_ * 100 if r_ else 0 for d, r_ in zip(den, ran_)]
    ax2.plot(x, rate, '-', color='#7A1F16', lw=1.4, marker='s', ms=3, label='Denial % of remitted')
    for i, r in enumerate(rate):
        ax2.annotate(f'{r:.0f}%', (i, r), textcoords='offset points', xytext=(0, 5), ha='center', fontsize=7,
                     color='#7A1F16', bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.85))
    ax2.set_ylim(0, max(rate + [10]) * 1.6)
    ax2.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f'{v:.0f}%'))
    ax2.tick_params(axis='y', labelsize=8, colors='#5F7579')
    h1, l1 = ax.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax.legend(h1 + h2, l1 + l2, fontsize=7, ncol=5, loc='upper center', bbox_to_anchor=(0.5, -0.12), frameon=False)
    ax.set_title('Submitted amount by treatment month: paid, denied and outstanding (AED)', fontsize=9.5,
                 color='#144D56', loc='left')
    buf = io.BytesIO(); pad_bars(fig); fig.tight_layout(); fig.savefig(buf, format='png', dpi=200); plt.close(fig)
    buf.seek(0)
    w = 16*cm
    return Image(buf, width=w, height=w * 2.9 / 7.4)

TYPICAL_AGE_DAYS = 90   # months whose treatment period ended this long ago feed the typical denial rate
OUTLIER_X        = 1.5  # a month is left out when its denial rate exceeds 1.5 × the median month

def typical_denial(monthly):
    """Denial % of RA Net over months ended TYPICAL_AGE_DAYS+ ago, leaving out outlier months.
    Returns (rate, excluded month labels)."""
    import calendar, statistics
    cut = date.today() - timedelta(days=TYPICAL_AGE_DAYS)
    rate = lambda m: (float(m.final_rejection) + float(m.resub_rejected)) / float(m.ra_net)
    old = [m for m in monthly if float(m.ra_net) and
           date(m.month_dt.year, m.month_dt.month, calendar.monthrange(m.month_dt.year, m.month_dt.month)[1]) <= cut]
    if not old: return '—', [], []
    cap = statistics.median(rate(m) for m in old) * OUTLIER_X
    keep = [m for m in old if rate(m) <= cap]
    den = sum(float(m.final_rejection) + float(m.resub_rejected) for m in keep)
    return (pct(den, sum(float(m.ra_net) for m in keep)), [m.month_label.split()[0] for m in old if rate(m) > cap],
            [m.month_dt for m in keep])

def top_denial_code(monthly, codes):
    """Largest denial code by denied amount over the WHOLE report period (user rule 5 Dec 2026; only the typical
    denial rate card uses months 90+ days old). codes: rows (month_dt, code, amt).
    Returns (code, % of RA Net, % of denied, amount) or None."""
    keep = {m.month_dt for m in monthly}
    if not keep or not codes: return None
    tot = {}
    for r in codes:
        if r.month_dt in keep: tot[r.code] = tot.get(r.code, 0.0) + float(r.amt)
    if not tot: return None
    code = max(tot, key=tot.get)
    ran = sum(float(m.ra_net) for m in monthly if m.month_dt in keep)
    # % of denials = share of the period's total Denied (Final Rejection + Resub Rejected), same as the Denied KPI
    den = sum(float(m.final_rejection) + float(m.resub_rejected) for m in monthly if m.month_dt in keep)
    return code, pct(tot[code], ran), pct(tot[code], den or sum(tot.values())), tot[code]

def chart_month_rates(monthly):
    """Per treatment month: Paid % and Denied % of RA Net (lines)."""
    import io, matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.ticker import PercentFormatter
    from reportlab.platypus import Image
    lab  = [m.month_label.split()[0] for m in monthly]
    ran  = [float(m.ra_net) for m in monthly]
    paid = [float(m.paid) / r * 100 if r else 0 for m, r in zip(monthly, ran)]
    den  = [(float(m.final_rejection) + float(m.resub_rejected)) / r * 100 if r else 0 for m, r in zip(monthly, ran)]
    fig, ax = plt.subplots(figsize=(7.4, 2.8))
    x = list(range(len(lab)))
    for vals, col, name in ((paid, '#1E6B75', 'Paid % of RA Net'), (den, '#C9A15A', 'Denied % of RA Net')):
        ax.plot(x, vals, marker='o', color=col, lw=2, label=name)
        for i, v in zip(x, vals):
            ax.text(i, v + 3, f'{v:.0f}%', ha='center', va='bottom', fontsize=7.5, color=col)
    ax.set_xticks(x); ax.set_xticklabels(lab, fontsize=9); ax.set_ylim(0, 110)
    ax.yaxis.set_major_formatter(PercentFormatter(decimals=0))
    ax.tick_params(axis='y', labelsize=8, colors='#5F7579')
    for sp in ('top', 'right'): ax.spines[sp].set_visible(False)
    ax.grid(axis='y', color='#EEF3F4', lw=0.8); ax.set_axisbelow(True)
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.1), ncol=2, frameon=False, fontsize=9)
    ax.set_title('Paid and denied rate by treatment month (% of RA Net)', fontsize=9.5, color='#144D56', loc='left')
    buf = io.BytesIO(); pad_bars(fig); fig.tight_layout(); fig.savefig(buf, format='png', dpi=200); plt.close(fig)
    buf.seek(0)
    w = 16*cm
    return Image(buf, width=w, height=w * 2.8 / 7.4)

def build_pdf(fcode, fname, summ, monthly, out_path, codes=None, brk=None, td_top=None):
    submitted   = Decimal(str(summ.net_submitted))
    ra_net      = Decimal(str(summ.ra_net_total))
    paid        = Decimal(str(summ.paid_total))
    denied      = Decimal(str(summ.final_rejection)) + Decimal(str(summ.resub_rejected))
    unsettled   = Decimal(str(summ.unsettled_ar))
    outstanding = Decimal(str(summ.outstanding))
    reconcilable = Decimal(str(summ.reconcilable))
    cnt         = int(summ.cnt)
    td          = typical_denial(monthly)
    tc          = top_denial_code(monthly, codes)

    interior_cb = make_interior_cb(fname)
    doc = BaseDocTemplate(out_path, title=os.path.splitext(os.path.basename(out_path))[0].replace('_', ' '), author='Ghaf Business Services', pagesize=A4,
                          leftMargin=ML, rightMargin=MR, topMargin=MT, bottomMargin=MB)
    inter_f = Frame(ML+0.6*cm, MB+1.2*cm, W-ML-MR-0.6*cm, H-MT-MB-1.8*cm, id='inter_f')
    doc.addPageTemplates([PageTemplate(id='interior', frames=[inter_f], onPage=interior_cb)])

    story = []

    # ── Title block (single-page report) ──────────────────────────────────
    story.append(P('Quarterly Claim Summary', 'cov_title'))
    story.append(LimeLine(ww=70, t=5))
    story.append(P(fname, 'cov_sub'))
    story.append(P(f'Period: {period_str}  ({period_label})', 'cov_meta'))
    story.append(P(f'{dispatch_note}  |  Generated: {date.today().strftime("%-d %B %Y")}  |  All amounts in AED', 'cov_meta'))
    story.append(Sp(0.4*cm))

    # Section 1: KPIs  (3 rows × 2)
    story.append(SecHead(1, 'Key Performance Indicators'))
    story.append(Sp(0.2*cm))
    kpi_pairs = [
        [('Submitted (Net)', f'AED {fmt(submitted)}', f'{cnt:,} claims'),
         ('RA Net',          f'AED {fmt(ra_net)}',    f'{pct(ra_net, submitted)} of Submitted')],
        [('Paid',            f'AED {fmt(paid)}',      f'{pct(paid, ra_net)} of RA Net'),
         ('Denied',          f'AED {fmt(denied)}',    f'{pct(denied, ra_net)} of RA Net')],
        [('Outstanding',     f'AED {fmt(outstanding)}', f'incl. AED {fmt(unsettled)} awaiting first RA'),
         ('Reconcilable',    f'AED {fmt(reconcilable)}', 'Resubmission rejected — eligible for reconciliation')],
        [('Typical denial rate', td[0], f'Months {TYPICAL_AGE_DAYS}+ days old'
                                        + (f', excluding outlier {", ".join(td[1])}' if td[1] else '')),
         (f'Top denial reason  ·  {tc[0]}' if tc else 'Top denial reason',
          f'AED {fmt(tc[3])}' if tc else '—',
          _short(DENIAL_DESC.get(tc[0], '').split(' based on ')[0], 52) if tc else 'No denial detail yet')],
    ]
    for row_data in kpi_pairs:
        cells = []
        for item in row_data:
            if item is None: cells.append(''); continue
            lbl, val, sub = item
            inner = Table([[P(lbl,'kpi_lbl')],[P(val,'kpi_val')],[P(sub,'kpi_sub')]],
                          colWidths=[TW/2-0.3*cm])
            inner.setStyle(TableStyle([            # soft tinted card, no rules
                ('BACKGROUND',    (0,0), (-1,-1), C_LIGHT_BG),
                ('TOPPADDING',    (0,0), (-1,-1), 2),
                ('BOTTOMPADDING', (0,0), (-1,-1), 2),
                ('TOPPADDING',    (0,0), (-1,0),  7),
                ('BOTTOMPADDING', (0,-1),(-1,-1), 8),
                ('LEFTPADDING',   (0,0), (-1,-1), 12),
            ]))
            cells.append(inner)
        kt = Table([cells], colWidths=[TW/2]*2)
        kt.setStyle(TableStyle([('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0),
                                ('LEFTPADDING',(0,0),(-1,-1),0),('VALIGN',(0,0),(-1,-1),'TOP')]))
        story.append(kt)
        story.append(Sp(0.25*cm))
    if monthly:
        story.append(Sp(0.3*cm))
        story.append(chart_month_outcome(monthly))

    # Section 2: Monthly Breakdown (page 2)
    story.append(PageBreak())
    story.append(SecHead(2, 'Month-wise Breakdown'))
    if monthly:
        mh = ['Month', 'Claims', 'Submitted (AED)', 'RA Net (AED)', 'Paid (AED)', 'Denied (AED)', 'Outstanding (AED)']
        mrows = []
        tot_cnt = tot_sub = tot_ran = tot_paid = tot_den = tot_out = Decimal('0')
        for m in monthly:
            sub_m  = Decimal(str(m.submitted))
            ran_m  = Decimal(str(m.ra_net))
            paid_m = Decimal(str(m.paid))
            den_m  = Decimal(str(m.final_rejection)) + Decimal(str(m.resub_rejected))
            tot_cnt += int(m.cnt); tot_sub += sub_m; tot_ran += ran_m
            out_m  = Decimal(str(m.outstanding))
            tot_paid += paid_m; tot_den += den_m; tot_out += out_m
            mrows.append([m.month_label, f'{int(m.cnt):,}', fmt(sub_m), fmt(ran_m), fmt(paid_m), fmt(den_m), fmt(out_m)])
        mrows.append(['Total', f'{int(tot_cnt):,}', fmt(tot_sub), fmt(tot_ran), fmt(tot_paid), fmt(tot_den), fmt(tot_out)])
        cw_m = [TW*0.11, TW*0.10, TW*0.16, TW*0.16, TW*0.16, TW*0.15, TW*0.16]
        story.append(build_table(mh, mrows, cw_m, total_row=True))
        story.append(Sp(0.6*cm))
        if td_top:
            story.append(P('<b>Top denial reasons this quarter</b>', 'body'))
            story.append(P('From the latest remittance of each denied claim; recent months are not final yet.', 'small'))
            story.append(Sp(0.1*cm))
            trows = [[c, _short(d, 48) or '—', rm, f'{n:,}', fmt(a), f'{p:.0f}%']
                     for c, d, n, ln, a, p, rm in td_top['table']]
            story.append(build_table(['Code', 'Reason (DHA)', 'TPA remark with the largest denied amount', 'Claims', 'Denied (AED)', 'Share'],
                                     trows, [TW*0.12, TW*0.24, TW*0.32, TW*0.10, TW*0.12, TW*0.10],
                                     total_row=False, left_cols=(0, 1, 2)))
            story.append(Sp(0.25*cm))
            story.append(P(f'<b>Where the {td_top["code"]} denials are (AED {fmt(td_top["amt"])})</b>', 'body'))
            story.append(Sp(0.15*cm))
            story.append(build_table(['Breakdown', 'Item', 'Denied (AED)', f'Share of {td_top["code"]}'],
                                     insight_rows(td_top), [TW*0.16, TW*0.54, TW*0.15, TW*0.15],
                                     total_row=False, left_cols=(0, 1)))

    else:
        story.append(P('No monthly data available for this period.', 'italic'))

    if brk:
        cw_b = [TW*0.28, TW*0.09, TW*0.13, TW*0.12, TW*0.12, TW*0.12, TW*0.14]
        for num, (title, first, rows) in enumerate((('Receiver-wise Breakdown', 'Receiver (TPA)', brk[0]),
                                                    ('Clinician-wise Breakdown', 'Clinician', brk[1])), 3):
            story.append(PageBreak())
            story.append(SecHead(num, title))
            story.append(build_table([BRK_HEAD[0].format(first)] + BRK_HEAD[1:], _brk_rows(rows), cw_b, total_row=True))

    doc.build(story)
    print(f'  ✅ PDF  → {out_path}')

# ── Word builder ──────────────────────────────────────────────────────────────
def build_word(fcode, fname, summ, monthly, out_path, codes=None, brk=None):
    submitted   = Decimal(str(summ.net_submitted))
    ra_net      = Decimal(str(summ.ra_net_total))
    paid        = Decimal(str(summ.paid_total))
    denied      = Decimal(str(summ.final_rejection)) + Decimal(str(summ.resub_rejected))
    unsettled   = Decimal(str(summ.unsettled_ar))
    outstanding = Decimal(str(summ.outstanding))
    reconcilable = Decimal(str(summ.reconcilable))
    cnt         = int(summ.cnt)

    doc = Document()
    for sec in doc.sections:
        sec.left_margin = sec.right_margin = Cm(2.2)
        sec.top_margin  = sec.bottom_margin = Cm(2.0)
        if os.path.exists(LOGO):
            # Logo in the page header, top-right, on every page
            hp = sec.header.paragraphs[0]
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hp.add_run().add_picture(LOGO, width=Cm(1.6))

    title = doc.add_paragraph()
    run = title.add_run('Quarterly Claim Summary')
    run.bold = True; run.font.size = Pt(20); run.font.color.rgb = _rgb('144D56')

    sub = doc.add_paragraph()
    run2 = sub.add_run(fname)
    run2.bold = True; run2.font.size = Pt(13); run2.font.color.rgb = _rgb('1E6B75')

    meta = doc.add_paragraph(
        f'Period: {period_str} ({period_label})  |  {dispatch_note}  |  '
        f'Generated: {date.today().strftime("%-d %B %Y")}  |  All amounts in AED')
    meta.runs[0].italic = True; meta.runs[0].font.size = Pt(9)
    meta.runs[0].font.color.rgb = _rgb('666666')
    doc.add_paragraph()

    # Section 1: KPIs
    add_section_heading(doc, 1, 'Key Performance Indicators')
    kpi_tbl = doc.add_table(rows=1, cols=4)
    kpi_tbl.style = 'Table Grid'
    style_header_row(kpi_tbl.rows[0])
    for i, h in enumerate(['Metric', 'Amount (AED)', 'Claims', 'Rate']):
        kpi_tbl.rows[0].cells[i].paragraphs[0].clear()
        run = kpi_tbl.rows[0].cells[i].paragraphs[0].add_run(h)
        run.bold = True; run.font.color.rgb = RGBColor(255,255,255)

    kpi_data = [
        ('Submitted (Net)',   fmt(submitted), str(cnt), '—'),
        ('RA Net',            fmt(ra_net),    '—', pct(ra_net, submitted)),
        ('Paid',              fmt(paid),      '—', pct(paid, ra_net)),
        ('Denied',            fmt(denied),    '—', pct(denied, ra_net)),
        ('Outstanding',       fmt(outstanding), '—', pct(outstanding, submitted)),
        ('Reconcilable',      fmt(reconcilable), '—', pct(reconcilable, ra_net)),
        ('Typical denial rate', '—', '—', typical_denial(monthly)[0]),
        *([(f'Top denial reason ({_tc[0]})', '—', '—', f'AED {fmt(_tc[3])} denied')]
          if (_tc := top_denial_code(monthly, codes)) else []),
    ]
    for idx, (lbl, amt, cnt, rate) in enumerate(kpi_data):
        r = kpi_tbl.add_row()
        r.cells[0].text = lbl; r.cells[1].text = amt
        r.cells[2].text = cnt; r.cells[3].text = rate
        if idx % 2 == 1:
            for c in r.cells: set_cell_bg(c, 'F2F8F9')

    doc.add_paragraph()
    doc.add_paragraph()

    # Section 2: Monthly Breakdown (page 2)
    doc.add_page_break()
    add_section_heading(doc, 2, 'Month-wise Breakdown')
    if monthly:
        mtbl = doc.add_table(rows=1, cols=7)
        mtbl.style = 'Table Grid'
        style_header_row(mtbl.rows[0])
        for i, h in enumerate(['Month', 'Claims', 'Submitted (AED)', 'RA Net (AED)', 'Paid (AED)', 'Denied (AED)', 'Outstanding (AED)']):
            mtbl.rows[0].cells[i].paragraphs[0].clear()
            run = mtbl.rows[0].cells[i].paragraphs[0].add_run(h)
            run.bold = True; run.font.color.rgb = RGBColor(255,255,255)
        tot_cnt = tot_sub = tot_ran = tot_paid = tot_den = tot_out = Decimal('0')
        for idx, m in enumerate(monthly):
            sub_m  = Decimal(str(m.submitted))
            ran_m  = Decimal(str(m.ra_net))
            paid_m = Decimal(str(m.paid))
            den_m  = Decimal(str(m.final_rejection)) + Decimal(str(m.resub_rejected))
            tot_cnt += int(m.cnt); tot_sub += sub_m; tot_ran += ran_m
            out_m  = Decimal(str(m.outstanding))
            tot_paid += paid_m; tot_den += den_m; tot_out += out_m
            r = mtbl.add_row()
            r.cells[0].text = m.month_label; r.cells[1].text = f'{int(m.cnt):,}'
            r.cells[2].text = fmt(sub_m);    r.cells[3].text = fmt(ran_m)
            r.cells[4].text = fmt(paid_m);   r.cells[5].text = fmt(den_m)
            r.cells[6].text = fmt(out_m)
            if idx % 2 == 1:
                for c in r.cells: set_cell_bg(c, 'F2F8F9')
        tr = mtbl.add_row()
        tr.cells[0].text = 'Total'; tr.cells[1].text = f'{int(tot_cnt):,}'
        tr.cells[2].text = fmt(tot_sub); tr.cells[3].text = fmt(tot_ran)
        tr.cells[4].text = fmt(tot_paid); tr.cells[5].text = fmt(tot_den)
        tr.cells[6].text = fmt(tot_out)
        for c in tr.cells:
            set_cell_bg(c, 'E8F4F6')
            c.paragraphs[0].runs[0].bold = True
            c.paragraphs[0].runs[0].font.color.rgb = _rgb('144D56')
    else:
        doc.add_paragraph('No monthly data available for this period.').italic = True

    if brk:
        for num, (title, first, rows) in enumerate((('Receiver-wise Breakdown', 'Receiver (TPA)', brk[0]),
                                                    ('Clinician-wise Breakdown', 'Clinician', brk[1])), 3):
            doc.add_page_break()
            add_section_heading(doc, num, title)
            t = doc.add_table(rows=1, cols=7); t.style = 'Table Grid'; style_header_row(t.rows[0])
            for i, h in enumerate([BRK_HEAD[0].format(first)] + BRK_HEAD[1:]):
                t.rows[0].cells[i].paragraphs[0].clear()
                run = t.rows[0].cells[i].paragraphs[0].add_run(h.replace('<br/>', ' ')); run.bold = True; run.font.color.rgb = RGBColor(255,255,255)
            body = _brk_rows(rows)
            for idx, vals in enumerate(body):
                r = t.add_row()
                for i, v in enumerate(vals): r.cells[i].text = str(v)
                if idx == len(body) - 1:
                    for c in r.cells:
                        set_cell_bg(c, 'E8F4F6'); c.paragraphs[0].runs[0].bold = True
                        c.paragraphs[0].runs[0].font.color.rgb = _rgb('144D56')
                elif idx % 2 == 1:
                    for c in r.cells: set_cell_bg(c, 'F2F8F9')

    doc.add_paragraph()
    doc.save(out_path)
    print(f'  ✅ Word → {out_path}')


def main():
    print(f'\n{"="*60}')
    print(f'  Ghaf Quarterly Claim Summary — {quarter_label}')
    print(f'  Period: {period_str}')
    print(f'  Output: {OUT_DIR}')
    print(f'{"="*60}\n')

    with engine.connect() as conn:
        facilities = get_facilities(conn)
        if not facilities:
            print('⚠️  No active facilities found.'); return

        print(f'Found {len(facilities)} active facilities.\n')

        for fac in facilities:
            fid, fcode, fname = fac.id, fac.facility_code, fac.facility_name
            print(f'▶  {fname} ({fcode})')

            summ, monthly = get_period_data(conn, fid)

            if float(summ.net_submitted) == 0 and int(summ.cnt) == 0:
                print(f'   ⚠️  No submissions in this period — skipping.\n'); continue

            tag      = f'{FILE_NAME_OVERRIDES.get(fcode, fcode)}_{out_tag}'
            pdf_path = os.path.join(OUT_DIR, f'{tag}_report.pdf')
            doc_path = os.path.join(OUT_DIR, f'{tag}_report.docx')

            codes = get_denial_codes(conn, fid)
            brk = get_breakdowns(conn, fid)
            td_top = get_top_denials(conn, fid)
            try:  build_pdf(fcode, fname, summ, monthly, pdf_path, codes, brk, td_top)
            except Exception as e: import traceback; traceback.print_exc(); print(f"  ❌ PDF failed: {e}")
            if not os.environ.get('GHAF_NO_WORD'):
              try:  build_word(fcode, fname, summ, monthly, doc_path, codes, brk)
              except Exception as e: print(f'  ❌ Word failed: {e}')
            print()

    print(f'{"="*60}')
    print(f'  Reports saved to: {OUT_DIR}')
    print(f'{"="*60}\n')

if __name__ == '__main__':
    main()
