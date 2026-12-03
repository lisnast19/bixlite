#!/usr/bin/env python3
"""
Ghaf Half-Yearly Claim Summary Generator
Generates PDF + Word reports for all active facilities for a given half-year period.

Usage:
  python3 half_yearly_report_generator.py                  # auto-detect period from today
  python3 half_yearly_report_generator.py --period H1-2026
  python3 half_yearly_report_generator.py --period H2-2026
  python3 half_yearly_report_generator.py --period FY-2026

Period definitions & target dispatch dates:
  H1 = Jan–Jun   (dispatch by 15 Sep of same year)
  H2 = Jul–Dec   (dispatch by 15 Mar of following year)
  FY = Jan–Dec   (dispatch by 15 May of following year)
"""
import argparse, math, os, sys
import sys as _sys, os as _os; _sys.path.insert(0, _os.path.dirname(_os.path.abspath(__file__)))
from chart_fix import pad_bars
from datetime import date, timedelta
from decimal import Decimal

# ── CLI / period resolution ───────────────────────────────────────────────────
parser = argparse.ArgumentParser()
parser.add_argument('--period',   help='H1-YYYY | H2-YYYY | FY-YYYY')
parser.add_argument('--facility', help='Facility code or name substring to filter (e.g. APOLLO or DHA-F-0253862)')
args = parser.parse_args()

def resolve_period(spec):
    """Return (period_start, period_end, period_label, period_str, out_tag, dispatch_note)."""
    if spec:
        p = spec.lower()
        if p.startswith('h1-'):
            y = int(p.split('-')[1])
            return (date(y,1,1), date(y,6,30),
                    f'H1 {y}', f'Jan – Jun {y}', f'H1-{y}',
                    f'Dispatch by 15 Sep {y}')
        elif p.startswith('h2-'):
            y = int(p.split('-')[1])
            return (date(y,7,1), date(y,12,31),
                    f'H2 {y}', f'Jul – Dec {y}', f'H2-{y}',
                    f'Dispatch by 15 Mar {y+1}')
        elif p.startswith('fy-'):
            y = int(p.split('-')[1])
            return (date(y,1,1), date(y,12,31),
                    f'FY {y}', f'Jan – Dec {y}', f'FY-{y}',
                    f'Dispatch by 15 May {y+1}')
        else:
            sys.exit(f'Unknown period: {spec}. Use H1-YYYY, H2-YYYY or FY-YYYY')

    # Auto-detect from today's date
    today = date.today()
    m, y = today.month, today.year

    # H1 dispatch window: Sep 1–15
    if 9 <= m <= 9 and today.day <= 20:
        return (date(y,1,1), date(y,6,30),
                f'H1 {y}', f'Jan – Jun {y}', f'H1-{y}',
                f'Dispatch by 15 Sep {y}')
    # H2 dispatch window: Mar 1–15 next year
    elif m == 3 and today.day <= 20:
        return (date(y-1,7,1), date(y-1,12,31),
                f'H2 {y-1}', f'Jul – Dec {y-1}', f'H2-{y-1}',
                f'Dispatch by 15 Mar {y}')
    # FY dispatch window: May 1–20 next year
    elif m == 5 and today.day <= 20:
        return (date(y-1,1,1), date(y-1,12,31),
                f'FY {y-1}', f'Jan – Dec {y-1}', f'FY-{y-1}',
                f'Dispatch by 15 May {y}')
    else:
        # Fallback: most recently completed half-year
        if m <= 6:
            # We're in first half — most recently completed = H2 last year
            return (date(y-1,7,1), date(y-1,12,31),
                    f'H2 {y-1}', f'Jul – Dec {y-1}', f'H2-{y-1}',
                    f'Dispatch by 15 Mar {y}')
        else:
            # We're in second half — most recently completed = H1 this year
            return (date(y,1,1), date(y,6,30),
                    f'H1 {y}', f'Jan – Jun {y}', f'H1-{y}',
                    f'Dispatch by 15 Sep {y}')

period_start, period_end, period_label, period_str, out_tag, dispatch_note = resolve_period(args.period)

OUT_DIR = os.path.expanduser(f'~/ghaf_reports/half-yearly/{out_tag}')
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
    Table, TableStyle, PageBreak, NextPageTemplate, KeepTogether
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
        canv.drawImage(LOGO, W-MR-2.6*cm, H-4.3*cm, width=2.6*cm, height=2.6*cm,
                       mask='auto', preserveAspectRatio=True)
    canv.setFont('Helvetica-Bold', 7); canv.setFillColor(C_WHITE)
    canv.drawString(1.5*cm, 0.35*cm,
        'Ghaf Medical Billing Services EST  |  www.ghafservices.com  |  contact@ghafservices.com')
    canv.restoreState()

def make_interior_cb(fac_name, doc_title='Revenue Cycle Performance Report'):
    def draw_interior(canv, doc):
        canv.saveState()
        canv.setFillColor(C_TEAL_DARK); canv.rect(0, 0, 0.4*cm, H, fill=1, stroke=0)
        canv.setFillColor(C_LIME);      canv.rect(0.4*cm, 0, 0.12*cm, H*0.35, fill=1, stroke=0)
        canv.setFillColor(C_LIGHT_BG);  canv.rect(0, 0, W, 1.1*cm, fill=1, stroke=0)
        canv.setStrokeColor(C_TEAL); canv.setLineWidth(0.6); canv.line(0, 1.1*cm, W, 1.1*cm)
        if os.path.exists(LOGO):
            # Top-right corner, above the content frame (frame top = H-2.8cm)
            canv.drawImage(LOGO, W-MR-1.6*cm, H-2.4*cm, width=1.6*cm, height=1.6*cm,
                           mask='auto', preserveAspectRatio=True)
        canv.setFont('Helvetica-Bold', 7); canv.setFillColor(C_TEAL_DARK)
        canv.drawString(0.8*cm, 0.55*cm, 'Ghaf Medical Billing Services EST')
        canv.setFont('Helvetica', 7); canv.setFillColor(C_MID_GREY)
        canv.drawString(0.8*cm, 0.25*cm,
            f'{doc_title}  |  {fac_name}  |  {period_label}')
        canv.setFont('Helvetica', 7); canv.setFillColor(C_MID_GREY)
        canv.drawRightString(W-1.5*cm, 0.38*cm, f'Page {doc.page}')
        canv.restoreState()
    return draw_interior

# ── Table builder ─────────────────────────────────────────────────────────────
def build_table(headers, rows, col_widths, total_row=True):
    head = [P(h, 'th') for h in headers]
    data = [head]
    for i, row in enumerate(rows):
        is_total = total_row and i == len(rows)-1
        fmt_row = []
        for j, cell in enumerate(row):
            if is_total:
                fmt_row.append(P(cell, 'td_br') if j > 0 else P(cell, 'td_b'))
            else:
                fmt_row.append(P(cell, 'td_r') if j > 0 else P(cell, 'td'))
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
def get_facilities(conn, facility_filter=None):
    extra = ""
    params = {}
    if facility_filter:
        extra = " AND (facility_code ILIKE :filt OR facility_name ILIKE :filt)"
        params['filt'] = f'%{facility_filter}%'
    return conn.execute(text(f"""
        SELECT id, facility_code, facility_name
        FROM facilities
        WHERE is_active = true
          AND facility_code NOT IN ('GHAF-001')
          AND (   COALESCE(eclaimlink_username, '') NOT IN ('', 'N/A', 'demo_user', 'n/a')
               OR COALESCE(riayati_username, '')    NOT IN ('', 'N/A', 'n/a'))   -- Riayati-only facilities too
          {extra}
          {"AND id = :only_fid" if os.environ.get("GHAF_FACILITY_ID") else ""}
        ORDER BY facility_name
    """), {**params, **({"only_fid": int(os.environ["GHAF_FACILITY_ID"])} if os.environ.get("GHAF_FACILITY_ID") else {})}).fetchall()

# Per-claim financials (ClaimCycleV2 logic); params :fid, :s, :e (treatment-date range)
PER_CLAIM_CTES = """
        WITH initial AS (
            SELECT DISTINCT ON (c.facility_id, c.claim_id)
                c.facility_id, c.claim_id,
                c.net_amount                                                AS initial_net,
                DATE_TRUNC('month', c.encounter_start)::date               AS sub_month
            FROM claims c
            WHERE c.facility_id      = ANY(:fid)
              AND c.resubmission_key = ''
              AND c.encounter_start::date >= :s
              AND c.encounter_start::date <= :e
            ORDER BY c.facility_id, c.claim_id, c.id ASC
        ),
        resub AS (
            SELECT DISTINCT ON (c.facility_id, c.claim_id)
                c.facility_id, c.claim_id,
                c.net_amount AS resub_net
            FROM claims c
            JOIN initial i ON i.facility_id = c.facility_id
                           AND i.claim_id   = c.claim_id
            WHERE c.facility_id         = ANY(:fid)
              AND c.resubmission_key NOT IN ('', 'reconciliation')
            ORDER BY c.facility_id, c.claim_id, c.id DESC
        ),
        recons AS (
            -- Latest S3 reconciliation row (same as ClaimCycleV2 recons_sub)
            SELECT DISTINCT ON (c.facility_id, c.claim_id)
                c.facility_id, c.claim_id,
                c.net_amount AS recons_net
            FROM claims c
            JOIN initial i ON i.facility_id = c.facility_id
                           AND i.claim_id   = c.claim_id
            WHERE c.facility_id      = ANY(:fid)
              AND c.resubmission_key = 'reconciliation'
            ORDER BY c.facility_id, c.claim_id, c.id DESC
        ),
        ra_agg AS (
            -- All RAs for the claim: count + total paid (same as ClaimCycleV2 ra_all_agg)
            SELECT r.facility_id, r.claim_id,
                   COUNT(*)                         AS ra_count,
                   COALESCE(SUM(r.paid_amount), 0) AS total_paid
            FROM remittances r
            JOIN initial i ON i.facility_id = r.facility_id
                           AND i.claim_id   = r.claim_id
            WHERE r.facility_id = ANY(:fid)
            GROUP BY r.facility_id, r.claim_id
        ),
        latest_ra AS (
            -- Latest RA net_amount — only used as the zero-net fallback
            SELECT DISTINCT ON (r.facility_id, r.claim_id)
                r.facility_id, r.claim_id,
                r.net_amount AS latest_ra_net,
                r.remittance_date AS latest_ra_date
            FROM remittances r
            JOIN initial i ON i.facility_id = r.facility_id
                           AND i.claim_id   = r.claim_id
            WHERE r.facility_id = ANY(:fid)
            ORDER BY r.facility_id, r.claim_id, r.id DESC
        ),
        base AS (
            SELECT
                i.claim_id,
                i.sub_month,
                COALESCE(rs.resub_net,  0.0) AS resub_net,
                COALESCE(rn.recons_net, 0.0) AS recons_net,
                COALESCE(ra.ra_count,   0)   AS ra_count,
                COALESCE(ra.total_paid, 0.0) AS paid_amount,
                lr.latest_ra_date,
                -- Net Submitted fallbacks (ClaimCycleV2):
                --   1. S1 net = 0 (never backfilled) → latest RA net
                --   2. floor at total paid (PRCE-001 delta submissions)
                GREATEST(
                    CASE WHEN COALESCE(i.initial_net, 0) = 0
                              AND COALESCE(lr.latest_ra_net, 0) > 0
                         THEN lr.latest_ra_net
                         ELSE COALESCE(i.initial_net, 0) END,
                    COALESCE(ra.total_paid, 0)
                ) AS initial_net
            FROM initial i
            LEFT JOIN resub     rs USING (facility_id, claim_id)
            LEFT JOIN recons    rn USING (facility_id, claim_id)
            LEFT JOIN ra_agg    ra USING (facility_id, claim_id)
            LEFT JOIN latest_ra lr USING (facility_id, claim_id)
        ),
        per_claim AS (
            SELECT
                b.*,
                -- RA Net = Net Submitted when RA received (UAE DHA rule)
                CASE WHEN b.ra_count > 0 THEN b.initial_net ELSE 0.0 END AS ra_net,
                -- Denial = Net Submitted − total paid when RA received (≥ 0 after the floor)
                CASE WHEN b.ra_count > 0
                     THEN GREATEST(b.initial_net - b.paid_amount, 0.0)
                     ELSE 0.0 END AS denial
            FROM base b
        ),
        outcome AS (
            SELECT
                pc.*,
                -- Final Rejection: denied, no resub, 21-day window from the latest RA closed
                CASE WHEN resub_net = 0 AND denial > 0
                          AND NOT (latest_ra_date IS NOT NULL AND latest_ra_date::date > CURRENT_DATE - 21)
                     THEN denial ELSE 0 END                                       AS final_rejection,
                -- Resub Rejected: resub filed AND 2nd RA also denied
                CASE WHEN resub_net > 0 AND ra_count >= 2 AND denial > 0
                     THEN LEAST(resub_net, denial) ELSE 0 END                     AS resub_rejected,
                -- Reconcilable: Resub Rejected with no S3 reconciliation filed yet
                CASE WHEN resub_net > 0 AND ra_count >= 2 AND denial > 0 AND recons_net = 0
                     THEN LEAST(resub_net, denial) ELSE 0 END                     AS reconcilable,
                -- Denied, no resub, still inside the 21-day resubmission window
                CASE WHEN resub_net = 0 AND denial > 0 AND latest_ra_date IS NOT NULL
                          AND latest_ra_date::date > CURRENT_DATE - 21
                     THEN denial ELSE 0 END                                       AS window_open,
                -- Outstanding: ClaimCycleV2 4-scenario rule + denials inside the 21-day window (= AR Ageing)
                CASE
                    WHEN ra_count = 0 THEN initial_net
                    WHEN recons_net > 0 THEN GREATEST(LEAST(recons_net, denial), 0)
                    WHEN resub_net > 0 AND ra_count = 1 THEN GREATEST(LEAST(resub_net, denial), 0)
                    WHEN resub_net = 0 AND denial > 0 AND latest_ra_date IS NOT NULL
                         AND latest_ra_date::date > CURRENT_DATE - 21 THEN denial
                    ELSE 0
                END                                                               AS outstanding,
                CASE WHEN ra_count = 0 THEN initial_net ELSE 0 END                AS unsettled_ar
            FROM per_claim pc
        )
"""

def get_denial_codes(conn, fac_id):
    """Denied amount per treatment month and denial code, from the latest RA's denied service lines
    of claims counted as Denied (Final Rejection + Resub Rejected)."""
    return conn.execute(text(PER_CLAIM_CTES + """
        , den AS (SELECT claim_id, sub_month FROM outcome WHERE final_rejection + resub_rejected > 0),
        lr AS (SELECT DISTINCT ON (r.claim_id) r.claim_id, r.id AS rid
               FROM remittances r JOIN den USING (claim_id)
               WHERE r.facility_id = ANY(:fid) ORDER BY r.claim_id, r.id DESC)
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
    a dot for the submitted amount, and the denial % of submitted on the right axis."""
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
    rate = [d / s * 100 if s else 0 for d, s in zip(den, subm)]
    ax2.plot(x, rate, '-', color='#7A1F16', lw=1.4, marker='s', ms=3, label='Denial % of submitted')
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
    if not old: return '—', []
    cap = statistics.median(rate(m) for m in old) * OUTLIER_X
    keep = [m for m in old if rate(m) <= cap]
    den = sum(float(m.final_rejection) + float(m.resub_rejected) for m in keep)
    return (pct(den, sum(float(m.ra_net) for m in keep)), [m.month_label.split()[0] for m in old if rate(m) > cap],
            [m.month_dt for m in keep])

def top_denial_code(monthly, codes):
    """Largest denial code by denied amount over the typical-rate months.
    codes: rows (month_dt, code, amt). Returns (code, % of RA Net, % of denied, amount) or None."""
    keep = set(typical_denial(monthly)[2])
    if not keep or not codes: return None
    tot = {}
    for r in codes:
        if r.month_dt in keep: tot[r.code] = tot.get(r.code, 0.0) + float(r.amt)
    if not tot: return None
    code = max(tot, key=tot.get)
    ran = sum(float(m.ra_net) for m in monthly if m.month_dt in keep)
    return code, pct(tot[code], ran), pct(tot[code], sum(tot.values())), tot[code]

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

def build_pdf(fcode, fname, summ, monthly, out_path, codes=None):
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
    story.append(P('Revenue Cycle Performance Report', 'cov_title'))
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
        story.append(chart_month_rates(monthly))
        story.append(P('Recent months are still in the RA and resubmission cycle, so their rates are not final.', 'small'))
    else:
        story.append(P('No monthly data available for this period.', 'italic'))

    doc.build(story)
    print(f'  ✅ PDF  → {out_path}')

# ── Word builder ──────────────────────────────────────────────────────────────
def build_word(fcode, fname, summ, monthly, out_path, codes=None):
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
    run = title.add_run('Revenue Cycle Performance Report')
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

    doc.add_paragraph()
    doc.save(out_path)
    print(f'  ✅ Word → {out_path}')

# ── Denial Insight Addendum (only when Denied > 10% of RA Net) ────────────────
ADDENDUM_TITLE     = 'Denial Insight Addendum'
DENIAL_FLAG_PCT    = 10.0
# Facilities billed by a previous RCM provider for this period (Ghaf from Oct 2026)
BASELINE_FACILITIES = {'MOH', 'NAS-AJM-SHA'}
BASELINE_UNTIL      = date(2026, 9, 30)

BUCKETS = [
    ('contract', 'Contract & Tariff',
     'Claimed above the agreed tariff, not priced in the payer contract, included in another service, or '
     'payment recovered by the payer — for facility review of the price list and contract.'),
    ('elig', 'Eligibility, Approval & Coverage',
     'Eligibility, prior approval, coverage, benefit limits and co-pay — checked at registration.'),
    ('clinical', 'Medical Necessity & Clinical Justification',
     'Payer disputes the medical necessity of the service. Ghaf codes from the documentation, re-appeals '
     'with the documented findings and escalates unresolved claims for reconciliation. Includes CLAI-014 '
     'and tests denied as too frequent.'),
    ('consult', 'Consultation Visit Rules',
     'New consultation billed inside the payer\'s follow-up window: within 7 days = free follow-up '
     '(9.01/10.01); weeks 2–4 = repeat (9.02/10.02); same doctor, same day = not billable.'),
    ('other', 'Administrative & Other',
     'Same-day duplicates, provider recalls, time limits and other administrative reasons.'),
]
BUCKET_NAME = {k: n for k, n, _ in BUCKETS}

# ── reason-based category (BIX Lite services/denial_category) → report bucket ──
def _reason_bucket(reason, activity, code):
    """Bucket from the payer's own reason for this activity; None when the reason does not decide."""
    try:
        import sys as _s, os as _o
        _p = _o.path.expanduser('~/my_project/ghaf-app/backend')
        if _p not in _s.path: _s.path.insert(0, _p)
        from app.services.denial_category import classify
    except Exception:
        return None
    if not (reason or '').strip():
        return None
    cat, txt, elsewhere = classify(reason, activity or '', '', code or '')
    if elsewhere or not cat:
        return None
    if cat.startswith('Medical necessity') or cat in ('Coding', 'Coding — panel composition'):
        return 'clinical'
    if cat == 'Consultation visit rules':
        return 'consult'
    if cat in ('Contract & tariff', 'Contractual (CLAI-012)', 'Contractual (CLAI-012, no reason given)'):
        return 'contract'
    if cat in ('Prior approval', 'Coverage / eligibility', 'Patient share', 'Clinician licence', 'GP referral',
               'Inpatient overlap'):
        return 'elig'
    if cat in ('Duplicate — already paid', 'Duplicate', 'Late submission', 'Recalled by provider', 'Wrong receiver',
               'Resubmission type error', 'Documents'):
        return 'other'
    return None

def denial_bucket(code):
    c = (code or '').strip().upper()
    # PRCE split by meaning (same as the Resubmission Worklist playbook):
    #   001 claimed > agreed tariff · 002 inclusive · 003 recovery · 007 not priced  -> Contract & Tariff (facility)
    #   006 another consultation within follow-up period                             -> Consultation Visit Rules
    #   010 CPT bundling (coding) · 011 item not medically justified                -> Medical Necessity & Clinical
    if c in ('PRCE-001', 'PRCE-002', 'PRCE-003', 'PRCE-007', 'CLAI-012', 'CLAI-017', 'CLAI-023'):
        return 'contract'
    if c == 'PRCE-006':
        return 'consult'
    if c.startswith(('ELIG', 'AUTH', 'NCOV', 'COPY', 'BENX')):
        return 'elig'
    if c.startswith(('MNEC', 'CODE')) or c in ('CLAI-014', 'PRCE-008', 'PRCE-009', 'PRCE-010', 'PRCE-011'):
        return 'clinical'
    if c == 'CLAI-018' or c.startswith('DUPL'):
        return 'other'
    return 'other'

# Denial code descriptions — taken from the app's DHA denial-code map when available
try:
    sys.path.insert(0, os.path.expanduser('~/my_project/ghaf-app/backend'))
    from app.routers.reports import DENIAL_CODE_MAP as _DCM
    DENIAL_DESC = {k: v.get('description', '') for k, v in _DCM.items()}
except Exception:
    DENIAL_DESC = {}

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
    return '—'

def _short(s, n=110):
    s = ' '.join(str(s or '').split())
    return s if len(s) <= n else s[:n-1] + '…'

import re as _re
MED_NEC_RE = _re.compile(r'not\s+(medically|clinically)\s+(justified|indicated|necessary)|'
                         r'medical(ly)?\s+(necessity|indication|justif)|no\s+(medical|clinical)\s+indication|'
                         r'not\s+justified', _re.I)

def _load_clinician_names():
    """License -> (name, specialty). eClaimLink master list first, then facility lists sent by
    the user (assets/clinician_names.csv), which override it."""
    import csv
    base = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'assets')
    out = {}
    for fn in ('eclaimlink_clinicians.csv', 'clinician_names.csv'):
        try:
            with open(os.path.join(base, fn), newline='') as f:
                for r in csv.DictReader(f):
                    lic = r['license'].strip().upper()
                    out[lic] = (r['name'].strip(), (r.get('specialty') or '').strip() or out.get(lic, ('', ''))[1])
        except OSError:
            pass
    return out
CLINICIAN_NAMES = _load_clinician_names()

CONSULT_ALL = {'9', '10', '11', '12', '13', '14', '9.01', '10.01', '11.01', '9.02', '10.02', '11.02'}

def _norm_lic(x):
    k = str(x or '').strip().upper()
    return 'MOH' + k if _re.fullmatch(r'D\d+', k) else (k or '—')

def clinician_label(lic, with_spec=False):
    k = str(lic or '').strip().upper()
    n, sp = CLINICIAN_NAMES.get(k, ('', ''))
    if not n and _re.fullmatch(r'D\d+', k):   # Riayati files drop the MOH prefix
        n, sp = CLINICIAN_NAMES.get('MOH' + k, ('', ''))
    if not n: return str(lic)
    return f'{n} ({lic})' + (f' — {sp}' if with_spec and sp else '')

def _readable_tpa(s):
    """True for a TPA comment that explains the denial in words — skips empty
    values, raw 'Activity ID: n - CODE' strings and bare reference numbers."""
    import re
    s = ' '.join(str(s or '').split())
    if not s or s in ('--', '-'): return False
    if re.search(r'Activity ID:\s*\d+\s*-', s, re.I): return False
    words = [w for w in re.findall(r'[A-Za-z]{3,}', s) if w.lower() not in ('tag', 'auth', 'kindly')]
    return len(words) >= 4


# ── Charts (PDF only) ─────────────────────────────────────────────────────────
import tempfile
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from reportlab.platypus import Image as RLImage
_CH_TEAL, _CH_DARK, _CH_LIME, _CH_RED, _CH_GREY = '#1E6B75', '#144D56', '#8BC34A', '#9CC3C8', '#E3ECEE'
_CHART_DIR = tempfile.mkdtemp(prefix='ghaf_charts_')
plt.rcParams.update({'font.family': 'Helvetica', 'font.size': 8.5, 'axes.edgecolor': '#DDE7E9', 'text.color': '#3B5559', 'xtick.color': '#5F7579', 'ytick.color': '#5F7579', 'axes.labelcolor': '#5F7579',
                     'axes.spines.top': False, 'axes.spines.right': False})

def _img(fig, name, width_cm):
    path = os.path.join(_CHART_DIR, name + '.png')
    pad_bars(fig); fig.savefig(path, dpi=200, bbox_inches='tight', transparent=False, facecolor='white'); plt.close(fig)
    w, h = fig.get_size_inches()
    return RLImage(path, width=width_cm*cm, height=width_cm*cm*h/w)

def _k(v):
    v = float(v)
    return f'{v/1e6:.2f}M' if v >= 1e6 else (f'{v/1e3:.0f}K' if v >= 1e3 else f'{v:.0f}')

def chart_outcome(paid, denied, unsettled):
    """Where RA Net went: paid / denied / unsettled."""
    vals = [float(paid), float(denied), max(float(unsettled), 0)]
    labels = ['Paid', 'Denied', 'Unsettled / AR']
    fig, ax = plt.subplots(figsize=(6.2, 2.6))
    w, _ = ax.pie(vals, colors=[_CH_TEAL, _CH_RED, _CH_GREY], startangle=90, counterclock=False,
                  wedgeprops=dict(width=0.38, edgecolor='white'))
    tot = sum(vals) or 1
    ax.legend(w, [f'{l}  AED {_k(v)}  ({v / tot * 100:.1f}%)' for l, v in zip(labels, vals)],
              loc='center left', bbox_to_anchor=(1.0, 0.5), frameon=False, fontsize=9)
    ax.set_title('Outcome of submitted claims', fontsize=10, color=_CH_DARK, loc='left')
    return _img(fig, 'outcome', 15)


def chart_kpi(submitted, ra_net, paid, denied, unsettled):
    """Minimal KPI bar: where the submitted amount stands."""
    sub = float(submitted) or 1
    parts = [('Paid', float(paid), _CH_TEAL), ('Denied', float(denied), _CH_RED),
             ('Unsettled', max(float(unsettled), 0), _CH_GREY),
             ('Not remitted', max(sub - float(ra_net), 0), '#F4F7F8')]
    fig, ax = plt.subplots(figsize=(7.4, 1.25))
    left = 0
    for name, v, col in parts:
        w = v / sub * 100
        if w <= 0: continue
        ax.barh(0, w, left=left, color=col, height=0.5, edgecolor='white', linewidth=1.5)
        if w >= 4:
            ax.text(left + w / 2, 0, f'{w:.1f}%', ha='center', va='center', fontsize=8.5,
                    color='white' if col == _CH_TEAL else _CH_DARK)
        left += w
    import matplotlib.patches as mpatches
    hs = [mpatches.Patch(color=col, label=f'{name}  {v / sub * 100:.1f}%') for name, v, col in parts if v > 0]
    ax.legend(handles=hs, loc='upper center', bbox_to_anchor=(0.5, -0.05), ncol=len(hs), frameon=False,
              fontsize=8, handlelength=1.2, columnspacing=1.6, labelcolor='#5F7579')
    ax.set_xlim(0, 100); ax.set_ylim(-0.4, 0.4); ax.axis('off')
    ax.set_title('Submitted amount by outcome', fontsize=9.5, color=_CH_DARK, loc='left', pad=4)
    return _img(fig, 'kpi', 16)

def chart_month_amounts(monthly):
    """Minimal grouped bars: submitted vs paid per month (AED)."""
    lab = [m.month_label.split()[0][:3] for m in monthly]
    sub = [float(m.submitted) for m in monthly]; paid = [float(m.paid) for m in monthly]
    fig, ax = plt.subplots(figsize=(7.4, 2.6))
    x = range(len(lab)); bw = 0.36
    ax.bar([i - bw/2 for i in x], sub, bw, color=_CH_RED, label='Submitted')
    ax.bar([i + bw/2 for i in x], paid, bw, color=_CH_TEAL, label='Paid')
    ax.set_xticks(list(x)); ax.set_xticklabels(lab)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: _k(v)))
    ax.grid(axis='y', color='#EEF3F4', lw=0.8); ax.set_axisbelow(True)
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.1), ncol=2, frameon=False)
    ax.set_title('Submitted vs paid by treatment month (AED)', fontsize=9.5, color=_CH_DARK, loc='left')
    return _img(fig, 'month_amounts', 16)

def chart_monthly(monthly):
    """Per month: RA Net split into paid / denied / still unsettled (100% stacked)."""
    lab = [m.month_label.split()[0][:3] for m in monthly]
    ran = [float(m.ra_net) or 1 for m in monthly]
    paid = [float(m.paid) / r * 100 for m, r in zip(monthly, ran)]
    den = [(float(m.final_rejection) + float(m.resub_rejected)) / r * 100 for m, r in zip(monthly, ran)]
    uns = [max(100 - p_ - d_, 0) for p_, d_ in zip(paid, den)]
    fig, ax = plt.subplots(figsize=(7.4, 2.7))
    x = range(len(lab))
    ax.bar(x, paid, 0.6, color=_CH_TEAL, label='Paid')
    ax.bar(x, den, 0.6, bottom=paid, color=_CH_RED, label='Denied')
    ax.bar(x, uns, 0.6, bottom=[a + b for a, b in zip(paid, den)], color=_CH_GREY, label='Unsettled / in re-appeal')
    for i, (p_, d_) in enumerate(zip(paid, den)):
        ax.text(i, p_ / 2, f'{p_:.0f}%', ha='center', va='center', fontsize=8, color='white')
        ax.text(i, p_ + d_ / 2, f'{d_:.0f}%', ha='center', va='center', fontsize=8, color=_CH_DARK)
    ax.set_xticks(list(x)); ax.set_xticklabels(lab); ax.set_ylim(0, 100)
    ax.yaxis.set_major_formatter(matplotlib.ticker.PercentFormatter(decimals=0))
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.1), ncol=3, frameon=False)
    ax.set_title('Settlement status by treatment month (% of RA Net)', fontsize=9.5, color=_CH_DARK, loc='left')
    return _img(fig, 'monthly', 16)

def chart_categories(rows):
    """rows: (name, claims, amount, pct_ra, share)"""
    rows = sorted(rows, key=lambda r: r[2])
    fig, ax = plt.subplots(figsize=(7.4, 0.45 * len(rows) + 0.8))
    vals = [float(r[2]) for r in rows]
    cols = [_CH_TEAL if v == max(vals) else _CH_RED for v in vals]
    ax.barh([r[0] for r in rows], vals, color=cols)
    for i, (v, r) in enumerate(zip(vals, rows)):
        ax.text(v, i, f'  AED {_k(v)} · {r[4]}', va='center', fontsize=8.5, color=_CH_DARK)
    ax.set_xlim(0, max(vals) * 1.35); ax.xaxis.set_visible(False); ax.spines['bottom'].set_visible(False)
    ax.set_title('Denied amount by category (share of denials)', fontsize=10, color=_CH_DARK, loc='left')
    return _img(fig, 'categories', 16)

def chart_clinicians(clinicians, ctot):
    data = list(reversed(clinicians[:10]))
    names = [clinician_label(cn).split(' (')[0] if clinician_label(cn) != str(cn) else str(cn) for cn, *_ in data]
    share = [a / ctot * 100 for cn, t, n, r, a, code, ac in data]
    rate = [r for cn, t, n, r, a, code, ac in data]
    fig, ax = plt.subplots(figsize=(7.4, 0.36 * len(data) + 0.9))
    ax.barh(names, share, color=_CH_TEAL)
    for i, (sv, rv) in enumerate(zip(share, rate)):
        ax.text(sv, i, f'  {sv:.1f}%  (denial rate {rv:.0f}%)', va='center', fontsize=8, color=_CH_DARK)
    ax.set_xlim(0, max(share) * 1.6); ax.xaxis.set_visible(False); ax.spines['bottom'].set_visible(False)
    ax.set_title('Share of medical-necessity denials by clinician', fontsize=10, color=_CH_DARK, loc='left')
    return _img(fig, 'clinicians', 16)

def chart_recovery(recovery):
    data = list(reversed(recovery))
    names = [activity_desc(ac) if activity_desc(ac) != '—' else ac for ac, *_ in data]
    rate = [(c / r * 100) if r else 0 for ac, d, r, c in data]
    fig, ax = plt.subplots(figsize=(7.4, 0.4 * len(data) + 0.8))
    ax.barh(names, [100] * len(data), color='#F1F5F6')
    ax.barh(names, rate, color=[_CH_RED if v < 10 else _CH_TEAL for v in rate])
    for i, v in enumerate(rate): ax.text(v, i, f'  {v:.0f}%', va='center', fontsize=8.5, color=_CH_DARK)
    ax.set_xlim(0, 100); ax.xaxis.set_visible(False); ax.spines['bottom'].set_visible(False)
    ax.set_title('Recovery rate after re-appeal (light = under 10%)', fontsize=10, color=_CH_DARK, loc='left')
    return _img(fig, 'recovery', 16)

def get_denial_analysis(conn, fac_id):
    """Per-claim Denied on the same basis as the report (Final Rejection + Resub
    Rejected), grouped by responsibility bucket via the latest RA's first denial
    code; plus the top denial codes and denied services per bucket."""
    params = {'fid': fac_id, 's': period_start, 'e': period_end}
    rows = conn.execute(text("""
        WITH initial AS (
            SELECT DISTINCT ON (c.facility_id, c.claim_id) c.facility_id, c.claim_id, c.net_amount AS initial_net
            FROM claims c
            WHERE c.facility_id = ANY(:fid) AND c.resubmission_key = ''
              AND c.encounter_start::date >= :s AND c.encounter_start::date <= :e
            ORDER BY c.facility_id, c.claim_id, c.id ASC),
        resub AS (
            SELECT DISTINCT ON (c.facility_id, c.claim_id) c.facility_id, c.claim_id, c.net_amount AS resub_net
            FROM claims c JOIN initial i USING (facility_id, claim_id)
            WHERE c.resubmission_key NOT IN ('', 'reconciliation')
            ORDER BY c.facility_id, c.claim_id, c.id DESC),
        ra AS (
            SELECT r.facility_id, r.claim_id, COUNT(*) AS ra_count,
                   COALESCE(SUM(r.paid_amount), 0)                    AS paid,
                   (ARRAY_AGG(r.net_amount   ORDER BY r.id DESC))[1]  AS latest_ra_net,
                   (ARRAY_AGG(r.id           ORDER BY r.id DESC))[1]  AS last_ra_id,
                   (ARRAY_AGG(r.denial_code  ORDER BY r.id DESC))[1]  AS last_code,
                   (ARRAY_AGG(r.tpa_comments ORDER BY r.id DESC))[1]  AS last_tpa,
                   (ARRAY_AGG(r.remittance_date ORDER BY r.id DESC))[1] AS last_ra_date
            FROM remittances r JOIN initial i USING (facility_id, claim_id)
            WHERE r.facility_id = ANY(:fid)
            GROUP BY r.facility_id, r.claim_id),
        pc AS (
            SELECT i.claim_id, COALESCE(rs.resub_net, 0) AS resub_net, ra.ra_count, ra.paid,
                   ra.last_ra_id, ra.last_code, ra.last_tpa, ra.last_ra_date,
                   GREATEST(CASE WHEN COALESCE(i.initial_net, 0) = 0 AND COALESCE(ra.latest_ra_net, 0) > 0
                                 THEN ra.latest_ra_net ELSE COALESCE(i.initial_net, 0) END, ra.paid) AS eff_net
            FROM initial i JOIN ra USING (facility_id, claim_id)
            LEFT JOIN resub rs USING (facility_id, claim_id)),
        d AS (SELECT *, GREATEST(eff_net - paid, 0) AS denial FROM pc)
        SELECT claim_id, last_ra_id, last_code, last_tpa,
               CASE WHEN resub_net = 0 AND denial > 0
                         AND NOT (last_ra_date IS NOT NULL AND last_ra_date::date > CURRENT_DATE - 21) THEN denial
                    WHEN resub_net > 0 AND ra_count >= 2 AND denial > 0 THEN LEAST(resub_net, denial)
                    ELSE 0 END AS denied
        FROM d
    """), params).fetchall()

    from collections import defaultdict, Counter
    import re
    D = [(r, float(r.denied or 0)) for r in rows if float(r.denied or 0) > 0]
    ra_claim = {r.last_ra_id: r.claim_id for r, _ in D}
    claim_row = {r.claim_id: (r, amt) for r, amt in D}

    # Denied service lines on each claim's latest remittance
    lines = defaultdict(list)                       # claim_id -> [[activity, code, line_amt, bucket, tag]]
    if ra_claim:
        for a in conn.execute(text("""
            SELECT remittance_id_fk, activity_code, denial_code, COALESCE(denial_description, '') AS reason,
                   GREATEST(COALESCE(net, 0) - COALESCE(paid_amount, 0), 0) AS amt
            FROM remittance_activity_details
            WHERE remittance_id_fk = ANY(:ids) AND COALESCE(TRIM(denial_code), '') <> ''"""), {'ids': list(ra_claim)}):
            if float(a.amt or 0) <= 0: continue
            lines[ra_claim[a.remittance_id_fk]].append(
                [str(a.activity_code or '').strip(), (a.denial_code or '').split('|')[0].strip().upper(),
                 float(a.amt), None, None, a.reason])
    for r, amt in D:                                # no line detail -> whole claim on its first code
        if not lines[r.claim_id]:
            lines[r.claim_id].append(['', (r.last_code or '').split('|')[0].strip().upper() or '(no code)', amt, None, None])
        for ln in lines[r.claim_id]:
            b = denial_bucket(ln[1])
            # A TPA comment citing medical necessity makes it a clinical denial, whatever the code
            if b in ('contract', 'billing', 'other') and MED_NEC_RE.search(r.last_tpa or ''):
                b = 'clinical'
            # CLAI-012 with a referral comment is an approval issue, not a tariff one
            if ln[1] == 'CLAI-012' and _re.search(r'referral', r.last_tpa or '', _re.I):
                b = 'elig'
            # the payer's own reason for THIS activity decides when it says something specific
            rb = _reason_bucket((ln[5] if len(ln) > 5 else '') or r.last_tpa, ln[0], ln[1])
            if rb:
                b = rb
            ln[3] = b

    # Patient visit history (same facility) for the duplicate and consultation checks
    info, hist = {}, defaultdict(list)
    need = [c for c, ls in lines.items() if any(l[1].startswith('DUPL') or l[0] in CONSULT_ALL for l in ls)]
    if need:
        info = {x.claim_id: x for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, member_id, patient_id, clinician_id, encounter_start::date AS dt
            FROM claims WHERE facility_id = ANY(:fid) AND claim_id = ANY(:ids) AND resubmission_key = ''
            ORDER BY claim_id, id"""), {'fid': fac_id, 'ids': need})}
        mids = [x.member_id for x in info.values() if x.member_id]
        pids = [x.patient_id for x in info.values() if x.patient_id]
        for o in conn.execute(text("""
            SELECT DISTINCT c.claim_id, c.member_id, c.patient_id, c.encounter_start::date AS dt, a.activity_code
            FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
            WHERE c.facility_id = ANY(:fid) AND c.resubmission_key = ''
              AND (c.member_id = ANY(:m) OR c.patient_id = ANY(:p))"""), {'fid': fac_id, 'm': mids, 'p': pids}):
            ac = str(o.activity_code or '').strip()
            key_ac = 'CONSULT' if ac in CONSULT_ALL else ac
            if o.member_id: hist[('m', o.member_id, key_ac)].append((o.claim_id, o.dt))
            if o.patient_id: hist[('p', o.patient_id, key_ac)].append((o.claim_id, o.dt))
    def gaps(c, ac, earlier_only=False):
        x = info.get(c)
        if not x: return []
        out_g = []
        for key in (('m', x.member_id, ac), ('p', x.patient_id, ac)):
            for oc, dt in hist.get(key, []):
                if oc == c: continue
                g = (x.dt - dt).days
                if earlier_only and g < 0: continue
                out_g.append(abs(g))
        return out_g

    # DUPL: a duplicate only if the same service was billed for the same patient on the SAME day;
    # otherwise it is a test repeated too frequently -> medical necessity (clinical)
    near = far = none = 0; freq_claims = set()
    # Consultations denied as "alternative service" / "too frequent": check the payer's follow-up rules
    cons = Counter(); cons_claims = set()
    for c, ls in lines.items():
        for ln in ls:
            ac, code = ln[0], ln[1]
            if code.startswith('DUPL'):
                g = gaps(c, ac); g = min(g) if g else None
                if g == 0: ln[3] = 'other'
                else:
                    ln[3] = 'clinical'; freq_claims.add(c)
                    if g is None or g > 90: none += 1
                    elif g <= 30: near += 1
                    else: far += 1
            elif ac in CONSULT_ALL and (code == 'CLAI-012' or (ln[3] == 'clinical' and code in ('MNEC-006', 'MNEC-005'))):
                g = gaps(c, 'CONSULT', earlier_only=True); g = min(g) if g else None
                if g is not None and g <= 28:
                    ln[3] = 'consult'; cons_claims.add(c)
                    ln[4] = 'same day' if g == 0 else ('free follow-up' if g <= 6 else 'repeat')
                    cons[ln[4]] += 1

    # Aggregate: each claim's denied amount is split across its denied lines in proportion
    buckets = {k: {'amount': 0.0, 'claims': set()} for k, _, _ in BUCKETS}
    codes = defaultdict(lambda: {'amount': 0.0, 'claims': set(), 'tpa': Counter()})
    acts = defaultdict(lambda: {'amount': 0.0, 'claims': set()})
    clin = defaultdict(lambda: {'amt': 0.0, 'codes': Counter(), 'acts': Counter(), 'act_amt': Counter(), 'act_code': {}})
    for c, ls in lines.items():
        r, amt = claim_row[c]
        tot = sum(l[2] for l in ls) or 1.0
        tpa_done = set()
        for ac, code, lamt, b, _tag, *_ in ls:
            share = amt * lamt / tot
            buckets[b]['amount'] += share; buckets[b]['claims'].add(c)
            codes[(b, code)]['amount'] += share; codes[(b, code)]['claims'].add(c)
            # Only use the comment if it belongs to this code: the claim has no other denial
            # code, or the comment itself names this code
            _own = all(l[1] == code for l in ls) or code in (r.last_tpa or '').upper()
            if (b, code) not in tpa_done and _own and _readable_tpa(r.last_tpa):
                codes[(b, code)]['tpa'][_short(r.last_tpa, 140)] += 1; tpa_done.add((b, code))
            if ac:
                acts[(b, ac)]['amount'] += share; acts[(b, ac)]['claims'].add(c)
            if b == 'clinical':
                clin[c]['amt'] += share; clin[c]['codes'][code] += share
                if ac:
                    clin[c]['acts'][ac] += 1; clin[c]['act_amt'][ac] += share
                    clin[c]['act_code'].setdefault(ac, code)
    for b in buckets.values(): b['claims'] = len(b['claims'])

    out = {'buckets': buckets, 'codes': {}, 'acts': {}, 'findings': defaultdict(list), 'n_claims': len(D)}
    if freq_claims:
        out['findings']['clinical'].append(
            f'Repeat tests: {len(freq_claims)} claims had tests denied as duplicates that were repeats on another day '
            f'({near} within 30 days, {far} within 31–90 days here; {none} likely done at another provider).')
    if cons:
        n_c = sum(cons.values())
        used = conn.execute(text("""
            SELECT COUNT(*) FILTER (WHERE a.activity_code IN ('9.02','10.02','11.02')) AS rep,
                   COUNT(*) FILTER (WHERE a.activity_code IN ('9.01','10.01','11.01')) AS fu,
                   COUNT(*) FILTER (WHERE a.activity_code IN ('9','10','11')) AS new
            FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
            WHERE c.facility_id = ANY(:fid) AND c.resubmission_key = ''
              AND c.encounter_start::date >= :s AND c.encounter_start::date <= :e"""), params).fetchone()
        allc = (used.rep or 0) + (used.fu or 0) + (used.new or 0)
        use_txt = (f' Repeat codes were used on only {(used.rep or 0) / allc * 100:.1f}% of consultations '
                   f'({used.rep:,} of {allc:,}).') if allc else ''
        out['findings']['consult'].append(
            f'{n_c} consultations billed as new within 4 weeks of a previous visit: {cons["free follow-up"]} within '
            f'7 days, {cons["repeat"]} in weeks 2–4, {cons["same day"]} same day.{use_txt}')
    # CLAI-012: whole-claim rejections and any payer-month spike (contract / network gap)
    c12 = [c for c, ls in lines.items() if any(l[1] == 'CLAI-012' and l[3] == 'contract' for l in ls)]
    if c12:
        whole = sum(1 for c in c12 if all(l[1] == 'CLAI-012' for l in lines[c]))
        pm = Counter()
        for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, payer_id, to_char(encounter_start, 'Mon YYYY') AS m
            FROM claims WHERE facility_id = ANY(:fid) AND claim_id = ANY(:ids) AND resubmission_key = ''
            ORDER BY claim_id, id""".replace('ANY(:fid)', 'ANY(:fid)' if isinstance(fac_id, list) else ':fid')),
            {'fid': fac_id, 'ids': c12}):
            pm[(x.payer_id, x.m)] += 1
        txt = (f'CLAI-012: {len(c12)} claims; {whole} ({whole / len(c12) * 100:.0f}%) rejected as a whole claim, with no TPA comment'
               f'.')
        if pm:
            (py, mo), n = pm.most_common(1)[0]
            if n >= 0.15 * len(c12) and n >= 30:
                txt += (f' {n} of them are {py} in {mo} — a one-off spike that points to a contract or price-list gap '
                        f'with that payer; raise with {py} for reprocessing.')
        out['findings']['contract'].append(txt)
    clai = list({c for c, ls in lines.items() if any(l[1] == 'CLAI-014' for l in ls)})
    if clai:
        f = conn.execute(text("""
            WITH init AS (
                SELECT DISTINCT ON (c.claim_id) c.claim_id, c.id FROM claims c
                WHERE c.facility_id = ANY(:fid) AND c.claim_id = ANY(:ids) AND c.resubmission_key = ''
                ORDER BY c.claim_id, c.id),
            rs AS (
                SELECT DISTINCT ON (c.claim_id) c.claim_id, c.id, LOWER(c.resubmission_type) AS rtype FROM claims c
                WHERE c.facility_id = ANY(:fid) AND c.claim_id = ANY(:ids) AND c.resubmission_key NOT IN ('', 'reconciliation')
                ORDER BY c.claim_id, c.id DESC)
            SELECT COUNT(*) FILTER (WHERE rs.rtype = 'internal complaint'
                     AND (SELECT string_agg(diagnosis_code, ',' ORDER BY diagnosis_code) FROM claim_diagnoses WHERE claim_id_fk = init.id)
                      IS NOT DISTINCT FROM
                         (SELECT string_agg(diagnosis_code, ',' ORDER BY diagnosis_code) FROM claim_diagnoses WHERE claim_id_fk = rs.id)) AS ic_same
            FROM init LEFT JOIN rs USING (claim_id)
        """), {'fid': fac_id, 'ids': clai}).fetchone()
        n, ic = len(clai), int(f.ic_same or 0)
        if ic:
            out['findings']['clinical'].append(
                f'CLAI-014: {ic} of {n} claims ({ic / n * 100:.0f}%) were re-appealed as Internal Complaint '
                f'with the diagnosis unchanged.')

    # Clinical denials by clinician (consultation visit-rule lines are in their own category)
    out['clinicians'], out['clin_pairs'], out['clin_summary'], out['clin_pattern'] = [], [], None, None
    out['payer'], out['recovery'], out['recovery_note'] = [], [], None
    clin = {c: v for c, v in clin.items() if v['amt'] > 0}
    if clin:
        all_ids = [r.claim_id for r in rows]
        cmap = {x.claim_id: _norm_lic(x.cn) for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, COALESCE(NULLIF(TRIM(clinician_name), ''), clinician_id) AS cn
            FROM claims WHERE facility_id = ANY(:fid) AND claim_id = ANY(:ids) AND resubmission_key = ''
            ORDER BY claim_id, id"""), {'fid': fac_id, 'ids': all_ids})}
        tot_by = Counter(cmap.get(c, '—') for c in all_ids)
        agg = defaultdict(lambda: {'n': 0, 'amt': 0.0, 'codes': Counter(), 'acts': Counter()})
        pairs = defaultdict(lambda: {'n': 0, 'amt': 0.0, 'codes': Counter()})
        for c, v in clin.items():
            cn = cmap.get(c, '—'); g = agg[cn]
            top_code = v['codes'].most_common(1)[0][0]
            g['n'] += 1; g['amt'] += v['amt']; g['codes'].update(v['codes'])
            for ac in v['acts']:
                g['acts'][ac] += 1; pr = pairs[(cn, ac)]
                pr['n'] += 1; pr['amt'] += v['act_amt'][ac]; pr['codes'][v['act_code'].get(ac, top_code)] += 1
        ranked = sorted(agg.items(), key=lambda kv: -kv[1]['amt'])
        clin_total = sum(v['amt'] for v in agg.values())
        out['clinicians'] = [(cn, tot_by[cn], v['n'], v['n'] / tot_by[cn] * 100 if tot_by[cn] else 0, v['amt'],
                              v['codes'].most_common(1)[0][0], v['acts'].most_common(1)[0][0] if v['acts'] else '—')
                             for cn, v in ranked[:10]]
        top_pairs = sorted(pairs.items(), key=lambda kv: -kv[1]['amt'])[:8]
        out['clin_pairs_all'] = [(cn, ac, v['n'], v['amt'], v['codes'].most_common(1)[0][0])
                                 for (cn, ac), v in sorted(pairs.items(), key=lambda kv: -kv[1]['amt'])]
        out['clin_tot_by'] = dict(tot_by)
        # Ordering rate: share of the clinician's visits that included the service, vs the facility
        svc_set = list({ac for (cn, ac), _ in top_pairs})
        ordered = Counter()
        if svc_set:
            for o in conn.execute(text("""
                SELECT COALESCE(NULLIF(TRIM(c.clinician_name), ''), c.clinician_id) AS cn, a.activity_code,
                       COUNT(DISTINCT c.claim_id) AS n
                FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
                WHERE c.facility_id = ANY(:fid) AND c.resubmission_key = '' AND c.claim_id = ANY(:ids)
                  AND a.activity_code = ANY(:svc)
                GROUP BY 1, 2"""), {'fid': fac_id, 'ids': all_ids, 'svc': svc_set}):
                ordered[(_norm_lic(o.cn), str(o.activity_code).strip())] += o.n
        fac_ord = Counter()
        for (cn, ac), n in ordered.items(): fac_ord[ac] += n
        out['clin_pairs'] = [(cn, ac, v['n'], v['amt'], v['codes'].most_common(1)[0][0],
                              ordered[(cn, ac)] / tot_by[cn] * 100 if tot_by[cn] else 0,
                              fac_ord[ac] / len(all_ids) * 100 if all_ids else 0)
                             for (cn, ac), v in top_pairs]

        # Payer view: denial rate by receiver (TPA) for the top clinical services
        rmap = {x.claim_id: (x.rid or '—', x.rname or '') for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, receiver_id AS rid, receiver_name AS rname
            FROM claims WHERE facility_id = ANY(:fid) AND claim_id = ANY(:ids) AND resubmission_key = ''
            ORDER BY claim_id, id"""), {'fid': fac_id, 'ids': all_ids})}
        svc_amt = Counter()
        for v in clin.values():
            for ac, a in v['act_amt'].items():
                if ac not in CONSULT_ALL: svc_amt[ac] += a
        top_svc = [ac for ac, _ in svc_amt.most_common(4)]
        billed = Counter()
        if top_svc:
            for o in conn.execute(text("""
                SELECT DISTINCT c.claim_id, a.activity_code FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
                WHERE c.facility_id = ANY(:fid) AND c.claim_id = ANY(:ids)
                  AND a.activity_code = ANY(:svc)"""), {'fid': fac_id, 'ids': all_ids, 'svc': top_svc}):
                billed[(str(o.activity_code).strip(), rmap.get(o.claim_id, ('—', ''))[0])] += 1
        den = defaultdict(lambda: [0, 0.0])
        for c, v in clin.items():
            rid = rmap.get(c, ('—', ''))[0]
            for ac in top_svc:
                if v['act_amt'].get(ac): den[(ac, rid)][0] += 1; den[(ac, rid)][1] += v['act_amt'][ac]
        rname = {}
        for rid, nm in rmap.values():
            if nm: rname.setdefault(rid, nm)
        for x in conn.execute(text("""SELECT receiver_id, MAX(TRIM(receiver_name)) AS nm FROM claims
                WHERE COALESCE(TRIM(receiver_name), '') <> '' GROUP BY 1""")):
            rname.setdefault(x.receiver_id, x.nm)
        payer = []
        for ac in top_svc:
            rws = sorted([(rid, billed[(ac, rid)], d[0], d[1]) for (a2, rid), d in den.items()
                          if a2 == ac and billed[(ac, rid)] >= 10], key=lambda x: -x[3])[:3]
            for rid, b_, n_, amt_ in rws:
                b_ = max(b_, n_); payer.append((ac, rid, rname.get(rid, ''), b_, n_, n_ / b_ * 100 if b_ else 0, amt_))
        # Conclusion per service from the spread of denial rates across payers
        concl = {}
        for ac in top_svc:
            rr = [(r[1], r[5]) for r in payer if r[0] == ac]
            if not rr: continue
            hi = max(rr, key=lambda x: x[1]); lo = min(rr, key=lambda x: x[1])
            if hi[1] >= 80 and hi[1] - lo[1] >= 30:
                concl[ac] = f'Payer policy: {hi[0]} denies {hi[1]:.0f}% vs {lo[1]:.0f}% at {lo[0]}. Raise with {hi[0]}; reconcile.'
            elif lo[1] >= 60:
                concl[ac] = 'Denied by all payers. Documentation must show clear indication before ordering.'
            elif hi[1] - lo[1] <= 15:
                concl[ac] = 'Similar rate across payers: documentation gap. Facility feedback.'
            else:
                concl[ac] = f'Mixed: highest with {hi[0]} ({hi[1]:.0f}%). Documentation first, then payer review.'
        out['payer'] = payer; out['payer_concl'] = concl

        # Re-appeal recovery: services denied for medical necessity on the first remittance
        ra_lines = defaultdict(list)
        for o in conn.execute(text("""
            SELECT r.claim_id, r.id AS ra_id, rad.activity_code, rad.denial_code,
                   COALESCE(rad.net, 0) AS net, COALESCE(rad.paid_amount, 0) AS paid
            FROM remittances r JOIN remittance_activity_details rad ON rad.remittance_id_fk = r.id
            WHERE r.facility_id = ANY(:fid) AND r.claim_id = ANY(:ids)"""), {'fid': fac_id, 'ids': all_ids}):
            ra_lines[o.claim_id].append(o)
        rec = defaultdict(lambda: [0.0, 0.0, 0.0])          # service -> [denied, re-appealed, recovered]
        for c, ls in ra_lines.items():
            first = min(l.ra_id for l in ls)
            later_paid = Counter()
            for l in ls:
                if l.ra_id != first: later_paid[str(l.activity_code).strip()] += float(l.paid)
            multi = any(l.ra_id != first for l in ls)
            for l in ls:
                ac = str(l.activity_code).strip()
                d_amt = max(float(l.net) - float(l.paid), 0)
                if l.ra_id != first or d_amt <= 0 or ac in CONSULT_ALL: continue
                if denial_bucket((l.denial_code or '').split('|')[0]) != 'clinical': continue
                rec[ac][0] += d_amt
                if multi:
                    rec[ac][1] += d_amt; rec[ac][2] += min(later_paid[ac], d_amt)
        tot_d = sum(v[0] for v in rec.values()); tot_r = sum(v[1] for v in rec.values()); tot_c = sum(v[2] for v in rec.values())
        out['recovery'] = [(ac, v[0], v[1], v[2]) for ac, v in sorted(rec.items(), key=lambda kv: -kv[1][0])[:6]]
        out['recovery_note'] = (f'Of AED {fmt(tot_d)} first denied for medical necessity, {tot_r / tot_d * 100:.0f}% was '
                                f're-appealed and {tot_c / tot_r * 100:.0f}% of that was recovered.'
                                if tot_d and tot_r else None)
        top3 = sum(v['amt'] for _, v in ranked[:3])
        fac_rate = len(clin) / len(all_ids) * 100 if all_ids else 0
        spec_of = lambda cn: CLINICIAN_NAMES.get(str(cn).strip().upper(), ('', ''))[1] or 'Unknown'
        sp_amt, sp_n, sp_tot, sp_acts = Counter(), Counter(), Counter(), defaultdict(Counter)
        for cn, v in agg.items():
            sp = spec_of(cn); sp_amt[sp] += v['amt']; sp_n[sp] += v['n']; sp_acts[sp].update(v['acts'])
        for cn, t in tot_by.items(): sp_tot[spec_of(cn)] += t
        if sp_amt:
            top_sp, top_amt = sp_amt.most_common(1)[0]
            share = top_amt / clin_total * 100 if clin_total else 0
            if top_sp != 'Unknown' and share >= 50:
                rest_n = sum(sp_n.values()) - sp_n[top_sp]; rest_t = sum(sp_tot.values()) - sp_tot[top_sp]
                rate = sp_n[top_sp] / sp_tot[top_sp] * 100 if sp_tot[top_sp] else 0
                svc = ', '.join(activity_desc(a) for a, _ in sp_acts[top_sp].most_common(4))
                cmp_txt = f' vs {rest_n / rest_t * 100:.1f}% for other specialties' if rest_t else ''
                out['clin_pattern'] = (
                    f'Pattern: {top_sp} — {share:.0f}% of the amount; denial rate {rate:.1f}%{cmp_txt}. '
                    f'Main services: {svc}.')
        out['clin_summary'] = (
            f'{len(agg)} clinicians; the top 3 account for {top3 / clin_total * 100:.0f}% of the amount. '
            f'{len(clin):,} of {len(all_ids):,} remitted claims ({fac_rate:.1f}%) had a medical-necessity denial.')

    for b, _, _ in BUCKETS:
        out['codes'][b] = sorted(
            [(c, len(v['claims']), v['amount'], (v['tpa'].most_common(1)[0][0] if v['tpa'] else '—'))
             for (bb, c), v in codes.items() if bb == b and v['amount'] > 0.005], key=lambda x: -x[2])[:5]
        out['acts'][b] = sorted(
            [(c, len(v['claims']), v['amount']) for (bb, c), v in acts.items() if bb == b and v['amount'] > 0.005],
            key=lambda x: -x[2])[:5]
    return out

def _addendum_rows(da, ra_net, denied):
    """Bucket summary rows: (name, claims, amount, % of RA Net, share of denials)."""
    rows = []
    for k, name, _ in BUCKETS:
        b = da['buckets'][k]
        if b['amount'] <= 0: continue
        rows.append((name, b['claims'], b['amount'], pct(b['amount'], ra_net), pct(b['amount'], denied)))
    return rows

def _addendum_intro(fname, ra_net, denied, da):
    contract = da['buckets']['contract']['amount']
    return (f'Denied: AED {fmt(denied)} ({pct(denied, ra_net)} of RA Net), above the {DENIAL_FLAG_PCT:.0f}% review '
            f'threshold. Excluding contract & tariff: {pct(float(denied) - contract, ra_net)}.')

COMPLIANCE_NOTE = ('Ghaf codes strictly from documented clinical findings and never alters coding to secure payment; '
                   'unresolved denials go to payer reconciliation.')
METHOD_NOTE = ('Denied = Final Rejection + Resub Rejected. Amounts are split across the denied service lines on the '
               'latest remittance; a claim can appear in more than one category, the total counts it once.')

def _baseline_note(fcode):
    if fcode in BASELINE_FACILITIES and period_end <= BASELINE_UNTIL:
        return 'Baseline: billing in this period was handled by the previous RCM provider (Ghaf from Oct 2026).'
    return None

def build_addendum_pdf(fcode, fname, summ, da, out_path):
    ra_net = Decimal(str(summ.ra_net_total))
    denied = Decimal(str(summ.final_rejection)) + Decimal(str(summ.resub_rejected))
    doc = BaseDocTemplate(out_path, title=os.path.splitext(os.path.basename(out_path))[0].replace('_', ' '), author='Ghaf Business Services', pagesize=A4,
                          leftMargin=ML, rightMargin=MR, topMargin=MT, bottomMargin=MB)
    frame = Frame(ML+0.6*cm, MB+1.2*cm, W-ML-MR-0.6*cm, H-MT-MB-1.8*cm, id='add_f')
    doc.addPageTemplates([PageTemplate(id='add', frames=[frame],
                                       onPage=make_interior_cb(fname, ADDENDUM_TITLE))])
    story = [P(ADDENDUM_TITLE, 'cov_title'), LimeLine(ww=70, t=4),
             P(fname, 'cov_sub'),
             P(f'Period: {period_str} ({period_label})  |  Generated: {date.today().strftime("%-d %B %Y")}  |  All amounts in AED', 'cov_meta'),
             Sp(0.3*cm), P(_addendum_intro(fname, ra_net, denied, da))]
    note = _baseline_note(fcode)
    if note: story.append(P(note, 'italic'))

    story.append(SecHead(1, 'Denials by Category'))
    rows = [[n, str(c), fmt(a), p1, p2] for n, c, a, p1, p2 in _addendum_rows(da, ra_net, denied)]
    rows.append(['Total', str(da['n_claims']), fmt(denied), pct(denied, ra_net), '100.0%'])
    story.append(build_table(['Category', 'Claims', 'Denied (AED)', '% of RA Net', 'Share of Denials'],
                             rows, [TW*0.36, TW*0.11, TW*0.19, TW*0.16, TW*0.18], total_row=True))
    try: story += [Sp(0.3*cm), chart_categories(_addendum_rows(da, ra_net, denied))]
    except Exception as e: print(f'  ⚠️ category chart: {e}')

    tbl_style = [('BACKGROUND', (0,0), (-1,0), C_TEAL),
                 ('ROWBACKGROUNDS', (0,1), (-1,-1), [C_WHITE, C_LIGHT_BG]),
                 ('GRID', (0,0), (-1,-1), 0.4, HexColor('#CCDDDF')),
                 ('VALIGN', (0,0), (-1,-1), 'TOP'),
                 ('TOPPADDING', (0,0), (-1,-1), 3), ('BOTTOMPADDING', (0,0), (-1,-1), 3)]
    sec = 2
    for k, name, note_txt in BUCKETS:
        b = da['buckets'][k]
        if b['amount'] <= 0: continue
        block = [SecHead(sec, f'{name} — AED {fmt(b["amount"])} ({pct(b["amount"], ra_net)})'),
                 P(note_txt, 'small')]
        for f_txt in da['findings'].get(k, []):
            block.append(P(f"<b>{f_txt}</b>", 'small'))
        if da['codes'][k]:
            crow = [[P(c, 'td'), P(DENIAL_DESC.get(c, '') or '—', 'td'), P(str(n), 'td_r'),
                     P(fmt(a), 'td_r'), P(t, 'small')] for c, n, a, t in da['codes'][k]]
            t = Table([[P(h, 'th') for h in ['Denial Code', 'Description', 'Claims', 'Denied (AED)', 'Typical TPA comment']]] + crow,
                      colWidths=[TW*0.13, TW*0.27, TW*0.09, TW*0.14, TW*0.37], repeatRows=1)
            t.setStyle(TableStyle(tbl_style))
            block += [P('<b>Top denial reasons</b>', 'small'), t]
        # Keep the heading, note and first table on the same page
        story.append(KeepTogether(block))
        if da['acts'][k]:
            arow = [[P(a, 'td'), P(activity_desc(a), 'td'), P(str(n), 'td_r'), P(fmt(v), 'td_r')]
                    for a, n, v in da['acts'][k]]
            at = Table([[P(h, 'th') for h in ['Service (Activity)', 'Description', 'Claims', 'Denied (AED)']]] + arow,
                       colWidths=[TW*0.20, TW*0.48, TW*0.12, TW*0.20], repeatRows=1)
            at.setStyle(TableStyle(tbl_style))
            story.append(KeepTogether([Sp(0.15*cm), P('<b>Top denied services</b>', 'small'), at]))
        story.append(Sp(0.2*cm))
        sec += 1

    def mk(headers, data, widths):
        t_ = Table([[P(h, 'th') for h in headers]] + data, colWidths=[TW*w for w in widths], repeatRows=1)
        t_.setStyle(TableStyle(tbl_style)); return t_
    svc = lambda ac: P(f'{ac}<br/>{_short(activity_desc(ac), 34)}', 'small')
    if da.get('clinicians'):
        story.append(PageBreak())
        story.append(SecHead(sec, 'Clinician-Level Insights')); sec += 1
        story.append(P('<b>Medical necessity &amp; clinical justification denials by clinician</b>', 'small'))
        story.append(P(da['clin_summary'], 'small'))
        if da.get('clin_pattern'): story.append(P(f"<b>{da['clin_pattern']}</b>", 'small'))
        ctot = da['buckets']['clinical']['amount'] or 1
        story += [Sp(0.15*cm), mk(['Clinician', 'Denied (AED)', 'Share of clinical denials', 'Claims denied',
                                   'Claims remitted', 'Denial rate', 'Top service'],
            [[P(clinician_label(cn, True), 'td'), P(fmt(a), 'td_r'), P(f'<b>{a / ctot * 100:.1f}%</b>', 'td_r'),
              P(str(n), 'td_r'), P(str(t), 'td_r'), P(f'{r:.1f}%', 'td_r'), svc(ac)]
             for cn, t, n, r, a, code, ac in da['clinicians']],
            [0.25, 0.13, 0.11, 0.10, 0.11, 0.10, 0.20])]
        story.append(P('Share = part of the clinical denied amount. Denial rate = claims with a clinical denial '
                       '÷ remitted claims.', 'small'))
        try: story += [Sp(0.3*cm), chart_clinicians(da['clinicians'], ctot)]
        except Exception as e: print(f'  ⚠️ clinician chart: {e}')
        if da['clin_pairs']:
            story.append(KeepTogether([Sp(0.3*cm), P('<b>Most-denied services per clinician</b>', 'small'),
                P('Ranked by amount. Ordered = share of the clinician\'s visits that included the service, '
                  'against the facility average.', 'small'),
                mk(['Clinician', 'Service', 'Times denied', 'Denied (AED)', 'Ordered', 'Facility avg', 'Main code'],
                   [[P(clinician_label(cn), 'td'), svc(ac), P(str(n), 'td_r'), P(fmt(a), 'td_r'),
                     P(f'<b>{o:.0f}%</b>', 'td_r'), P(f'{fa:.0f}%', 'td_r'), P(code, 'td')]
                    for cn, ac, n, a, code, o, fa in da['clin_pairs']],
                   [0.22, 0.22, 0.10, 0.13, 0.10, 0.10, 0.13])]))
    if da.get('payer') or da.get('recovery'):
        story.append(PageBreak())
        story.append(SecHead(sec, 'Payer & Re-appeal Insights')); sec += 1
        if da.get('payer'):
            story.append(KeepTogether([P('<b>Denial rate by payer (TPA) — top medical-necessity services</b>', 'small'),
                P('A high rate with one payer points to that payer\'s policy; a spread across payers points to '
                  'documentation.', 'small'),
                mk(['Service', 'Receiver (TPA)', 'Billed', 'Denied', 'Denial rate', 'Denied (AED)'],
                   [[svc(ac), P(f'{rid}<br/>{_short(nm, 30)}' if nm else rid, 'small'), P(str(b_), 'td_r'), P(str(n_), 'td_r'),
                     P(f'<b>{rt:.0f}%</b>', 'td_r'), P(fmt(a_), 'td_r')] for ac, rid, nm, b_, n_, rt, a_ in da['payer']],
                   [0.26, 0.28, 0.10, 0.10, 0.11, 0.15])]))
            if da.get('payer_concl'):
                story.append(KeepTogether([Sp(0.3*cm), P('<b>Conclusion by service</b>', 'small'),
                    mk(['Service', 'Conclusion'],
                       [[svc(ac), P(t_, 'td')] for ac, t_ in da['payer_concl'].items()], [0.30, 0.70])]))
        if da.get('recovery'):
            story.append(KeepTogether([Sp(0.3*cm), P('<b>Recovery after re-appeal</b>', 'small'),
                P((da['recovery_note'] + ' ' if da.get('recovery_note') else '') +
                  'One re-appeal is allowed; unresolved claims go to payer reconciliation and are resubmitted as agreed.', 'small'),
                mk(['Service', 'First denied (AED)', 'Re-appealed (AED)', 'Recovered (AED)', 'Recovery rate'],
                   [[svc(ac), P(fmt(d_), 'td_r'), P(fmt(r_), 'td_r'), P(fmt(c_), 'td_r'),
                     P(f'<b>{(c_ / r_ * 100) if r_ else 0:.0f}%</b>', 'td_r')] for ac, d_, r_, c_ in da['recovery']],
                   [0.32, 0.17, 0.17, 0.17, 0.17])]))
            try: story += [Sp(0.3*cm), chart_recovery(da['recovery'])]
            except Exception as e: print(f'  ⚠️ recovery chart: {e}')

    story.append(Sp(0.3*cm)); story.append(HR())
    story.append(P(COMPLIANCE_NOTE, 'italic'))
    story.append(P(METHOD_NOTE, 'small'))
    doc.build(story)
    print(f'  ✅ Addendum PDF  → {out_path}')

def build_addendum_word(fcode, fname, summ, da, out_path):
    ra_net = Decimal(str(summ.ra_net_total))
    denied = Decimal(str(summ.final_rejection)) + Decimal(str(summ.resub_rejected))
    doc = Document()
    for sec_ in doc.sections:
        sec_.left_margin = sec_.right_margin = Cm(2.0)
        sec_.top_margin = sec_.bottom_margin = Cm(2.0)
        if os.path.exists(LOGO):
            hp = sec_.header.paragraphs[0]; hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            hp.add_run().add_picture(LOGO, width=Cm(1.6))
    t = doc.add_paragraph().add_run(ADDENDUM_TITLE); t.bold = True; t.font.size = Pt(20); t.font.color.rgb = _rgb('144D56')
    s_ = doc.add_paragraph().add_run(fname); s_.bold = True; s_.font.size = Pt(13); s_.font.color.rgb = _rgb('1E6B75')
    doc.add_paragraph(f'Period: {period_str} ({period_label})  |  Generated: {date.today().strftime("%-d %B %Y")}  |  All amounts in AED')
    doc.add_paragraph(_addendum_intro(fname, ra_net, denied, da))
    note = _baseline_note(fcode)
    if note: doc.add_paragraph(note).runs[0].italic = True

    def table(headers, data, total=False):
        tb = doc.add_table(rows=1, cols=len(headers)); tb.style = 'Table Grid'
        style_header_row(tb.rows[0])
        for i, h in enumerate(headers):
            tb.rows[0].cells[i].paragraphs[0].clear()
            r = tb.rows[0].cells[i].paragraphs[0].add_run(h); r.bold = True; r.font.color.rgb = RGBColor(255,255,255)
        for idx, row in enumerate(data):
            cells = tb.add_row().cells
            for i, v in enumerate(row): cells[i].text = str(v)
            last = total and idx == len(data) - 1
            if last or idx % 2 == 1:
                for c in cells: set_cell_bg(c, 'E8F4F6' if last else 'F2F8F9')
            if last:
                for c in cells:
                    if c.paragraphs[0].runs: c.paragraphs[0].runs[0].bold = True
        doc.add_paragraph()

    add_section_heading(doc, 1, 'Denials by Category')
    rows = [[n, c, fmt(a), p1, p2] for n, c, a, p1, p2 in _addendum_rows(da, ra_net, denied)]
    rows.append(['Total', da['n_claims'], fmt(denied), pct(denied, ra_net), '100.0%'])
    table(['Category', 'Claims', 'Denied (AED)', '% of RA Net', 'Share of Denials'], rows, total=True)

    num = 2
    for k, name, note_txt in BUCKETS:
        b = da['buckets'][k]
        if b['amount'] <= 0: continue
        add_section_heading(doc, num, f'{name} — AED {fmt(b["amount"])} ({pct(b["amount"], ra_net)})')
        doc.add_paragraph(note_txt)
        for f_txt in da['findings'].get(k, []):
            doc.add_paragraph(f_txt).runs[0].bold = True
        if da['codes'][k]:
            table(['Denial Code', 'Description', 'Claims', 'Denied (AED)', 'Typical TPA comment'],
                  [[c, DENIAL_DESC.get(c, '') or '—', n, fmt(a), t] for c, n, a, t in da['codes'][k]])
        if da['acts'][k]:
            table(['Service (Activity)', 'Description', 'Claims', 'Denied (AED)'],
                  [[a, activity_desc(a), n, fmt(v)] for a, n, v in da['acts'][k]])
        num += 1
    sv = lambda ac: f'{ac} {activity_desc(ac)}'
    if da.get('clinicians'):
        doc.add_page_break()
        add_section_heading(doc, num, 'Clinician-Level Insights'); num += 1
        doc.add_paragraph('Medical necessity & clinical justification denials by clinician').runs[0].bold = True
        doc.add_paragraph(da['clin_summary'])
        if da.get('clin_pattern'): doc.add_paragraph(da['clin_pattern']).runs[0].bold = True
        ctot = da['buckets']['clinical']['amount'] or 1
        table(['Clinician', 'Denied (AED)', 'Share of clinical denials', 'Claims denied', 'Claims remitted', 'Denial rate', 'Top service'],
              [[clinician_label(cn, True), fmt(a), f'{a / ctot * 100:.1f}%', n, t, f'{r:.1f}%', sv(ac)]
               for cn, t, n, r, a, code, ac in da['clinicians']])
        doc.add_paragraph('Share = part of the clinical denied amount. Denial rate = claims with a clinical denial ÷ remitted claims.')
        if da['clin_pairs']:
            doc.add_paragraph('Most-denied services per clinician').runs[0].bold = True
            doc.add_paragraph("Ranked by amount. Ordered = share of the clinician's visits that included the service, against the facility average.")
            table(['Clinician', 'Service', 'Times denied', 'Denied (AED)', 'Ordered', 'Facility avg', 'Main code'],
                  [[clinician_label(cn), sv(ac), n, fmt(a), f'{o:.0f}%', f'{fa:.0f}%', code]
                   for cn, ac, n, a, code, o, fa in da['clin_pairs']])
    if da.get('payer') or da.get('recovery'):
        doc.add_page_break()
        add_section_heading(doc, num, 'Payer & Re-appeal Insights'); num += 1
        if da.get('payer'):
            doc.add_paragraph('Denial rate by payer (TPA) — top medical-necessity services').runs[0].bold = True
            doc.add_paragraph("A high rate with one payer points to that payer's policy; a spread across payers points to documentation.")
            table(['Service', 'Receiver (TPA)', 'Billed', 'Denied', 'Denial rate', 'Denied (AED)'],
                  [[sv(ac), f'{rid} {nm}'.strip(), b_, n_, f'{rt:.0f}%', fmt(a_)] for ac, rid, nm, b_, n_, rt, a_ in da['payer']])
        if da.get('recovery'):
            doc.add_paragraph('Recovery after re-appeal').runs[0].bold = True
            doc.add_paragraph((da['recovery_note'] + ' ' if da.get('recovery_note') else '') +
                              'One re-appeal is allowed; unresolved claims go to payer reconciliation and are resubmitted as agreed.')
            table(['Service', 'First denied (AED)', 'Re-appealed (AED)', 'Recovered (AED)', 'Recovery rate'],
                  [[sv(ac), fmt(d_), fmt(r_), fmt(c_), f'{(c_ / r_ * 100) if r_ else 0:.0f}%'] for ac, d_, r_, c_ in da['recovery']])
    doc.add_paragraph(COMPLIANCE_NOTE).runs[0].italic = True
    doc.add_paragraph(METHOD_NOTE)
    doc.save(out_path)
    print(f'  ✅ Addendum Word → {out_path}')

# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    print(f'\n{"="*60}')
    print(f'  Ghaf Revenue Cycle Performance Report — {period_label}')
    print(f'  Period : {period_str}')
    print(f'  Dispatch: {dispatch_note}')
    print(f'  Output : {OUT_DIR}')
    print(f'{"="*60}\n')

    with engine.connect() as conn:
        from types import SimpleNamespace
        facilities = [SimpleNamespace(id=[f.id], facility_code=f.facility_code, facility_name=f.facility_name)
                      for f in get_facilities(conn, facility_filter=args.facility)]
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
            try:  build_pdf(fcode, fname, summ, monthly, pdf_path, codes)
            except Exception as e: print(f'  ❌ PDF failed: {e}')

            # Denial Insight Addendum — separate file, only when Denied > 10% of RA Net
            ra_net_v = float(summ.ra_net_total or 0)
            denied_v = float(summ.final_rejection or 0) + float(summ.resub_rejected or 0)
            if ra_net_v > 0 and denied_v / ra_net_v * 100 > DENIAL_FLAG_PCT:
                print(f'  ⚑ Denied {denied_v/ra_net_v*100:.1f}% of RA Net — building {ADDENDUM_TITLE}')
                try:
                    da = get_denial_analysis(conn, fid)
                    build_addendum_pdf(fcode, fname, summ, da, os.path.join(OUT_DIR, f'{tag}_addendum.pdf'))
                except Exception as e: print(f'  ❌ Addendum failed: {e}')
            print()

    print(f'{"="*60}')
    print(f'  Reports saved to: {OUT_DIR}')
    print(f'{"="*60}\n')

if __name__ == '__main__':
    main()
