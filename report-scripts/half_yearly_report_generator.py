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
parser.add_argument('--period',   help='H1-YYYY | H2-YYYY | FY-YYYY | YYYY-MM:YYYY-MM (one-off custom range)')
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
        elif ':' in p:
            # one-off custom month range, e.g. 2026-02:2026-09
            import calendar
            a, b = p.split(':')
            y1, m1 = map(int, a.split('-')); y2, m2 = map(int, b.split('-'))
            start, end = date(y1, m1, 1), date(y2, m2, calendar.monthrange(y2, m2)[1])
            mon = lambda d: d.strftime('%b')
            label = f"{mon(start)}–{mon(end)} {y2}" if y1 == y2 else f"{mon(start)} {y1}–{mon(end)} {y2}"
            return (start, end, label, f'{mon(start)} {y1} – {mon(end)} {y2}',
                    f'{y1}{m1:02d}-{y2}{m2:02d}', 'One-off report')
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
    'ex_body':   s('ex_body', fontSize=9.5, leading=14, textColor=C_GREY, spaceAfter=3),
    'ex_head':   s('ex_head', fontName='Helvetica-Bold', fontSize=10.5, textColor=C_TEAL_DARK, spaceAfter=4),
    'ex_act':    s('ex_act', fontSize=9, leading=13, textColor=C_GREY, leftIndent=10, spaceAfter=2),
    'takeaway':  s('takeaway', fontName='Helvetica-Oblique', fontSize=8.5, leading=12, textColor=C_TEAL_DARK, spaceAfter=4),
    'cov_big':   s('cov_big', fontName='Helvetica-Bold', fontSize=30, leading=36, textColor=C_TEAL_DARK, spaceAfter=6),
    'cov_fac':   s('cov_fac', fontName='Helvetica-Bold', fontSize=18, leading=24, textColor=C_TEAL, spaceAfter=4),
    'cov_period':s('cov_period', fontSize=12, leading=16, textColor=C_MID_GREY, spaceAfter=4),
    'cov_conf':  s('cov_conf', fontName='Helvetica-Oblique', fontSize=8.5, textColor=HexColor('#9A3B2E'), spaceAfter=0),
    'toc_head':  s('toc_head', fontName='Helvetica-Bold', fontSize=11, textColor=C_TEAL_DARK, spaceAfter=2),
    'toc':       s('toc', fontSize=10, textColor=C_GREY, spaceAfter=0),
    'toc_r':     s('toc_r', fontSize=10, textColor=C_TEAL_DARK, alignment=TA_RIGHT, spaceAfter=0),
    'kpi_big':   s('kpi_big', fontName='Helvetica-Bold', fontSize=20, leading=24, textColor=C_TEAL_DARK, spaceAfter=1),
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

SEC_PAGES = {}      # section title -> page (filled while the PDF is laid out)
PAGE_TOTAL = [None]  # total pages from the first layout pass, for "Page x of y"

class SecHead(Flowable):
    def __init__(self, num, title):
        super().__init__()
        self.num = str(num); self.title = title
        self.spaceAfter = 6; self.spaceBefore = 16
    def wrap(self, aw, ah): self._aw = aw; return (aw, 22)
    def draw(self):
        c = self.canv
        SEC_PAGES[self.title] = c.getPageNumber()
        c.setFillColor(C_LIME); c.rect(-10, 2, 4, 16, fill=1, stroke=0)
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
        canv.drawRightString(W-1.5*cm, 0.38*cm, f'Page {doc.page}' + (f' of {PAGE_TOTAL[0]}' if PAGE_TOTAL[0] else ''))
        canv.restoreState()
    return draw_interior

# ── Table builder ─────────────────────────────────────────────────────────────
RATE_AMBER, RATE_RED = 10.0, 15.0
def build_table(headers, rows, col_widths, total_row=True, rate_col=None, left_cols=()):
    """Teal header, light zebra rows, horizontal rules only, bold tinted total. rate_col: index of a '12.3%' column
    shaded amber above 10% and red above 15%."""
    head = [P(h, 'th') for h in headers]
    data = [head]
    for i, row in enumerate(rows):
        is_total = total_row and i == len(rows)-1
        fmt_row = []
        for j, cell in enumerate(row):
            if is_total:
                fmt_row.append(P(cell, 'td_br') if j > 0 else P(cell, 'td_b'))
            else:
                fmt_row.append(P(cell, 'td_r') if j > 0 and j not in left_cols else P(cell, 'td'))
        data.append(fmt_row)
    style = [
        ('BACKGROUND',     (0,0),  (-1,0),  C_TEAL),
        ('ROWBACKGROUNDS', (0,1),  (-1,-1), [C_WHITE, HexColor('#F7FBFB')]),
        ('LINEBELOW',      (0,1),  (-1,-1), 0.3, HexColor('#DDE8EA')),
        ('TOPPADDING',     (0,0),  (-1,-1), 3.5),
        ('BOTTOMPADDING',  (0,0),  (-1,-1), 3.5),
        ('LEFTPADDING',    (0,0),  (-1,-1), 6),
        ('RIGHTPADDING',   (0,0),  (-1,-1), 6),
        ('ALIGN',          (1,0),  (-1,-1), 'RIGHT'),
        ('VALIGN',         (0,0),  (-1,-1), 'MIDDLE'),
    ]
    if rate_col is not None:
        for i, row in enumerate(rows, 1):
            try:
                v = float(str(row[rate_col]).rstrip('%'))
            except (ValueError, IndexError):
                continue
            if total_row and i == len(rows):
                continue
            if v > RATE_RED:
                style += [('BACKGROUND', (rate_col, i), (rate_col, i), HexColor('#F6D5CF'))]
            elif v > RATE_AMBER:
                style += [('BACKGROUND', (rate_col, i), (rate_col, i), HexColor('#FBEBC8'))]
    if total_row and len(rows) > 0:
        last = len(data)-1
        style += [
            ('BACKGROUND', (0,last), (-1,last), HexColor('#E3F0F2')),
            ('LINEABOVE',  (0,last), (-1,last), 1.2, C_TEAL),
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
            WHERE c.facility_id      = :fid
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
            WHERE c.facility_id         = :fid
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
            WHERE c.facility_id      = :fid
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
            WHERE r.facility_id = :fid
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
            WHERE r.facility_id = :fid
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
                         COALESCE(NULLIF(TRIM(c.clinician_id), ''), NULLIF(TRIM(c.clinician_name), '')) AS cn,
                         date_trunc('month', c.encounter_start)::date AS mon
                  FROM claims c WHERE c.facility_id = :fid AND c.resubmission_key = ''
                    AND c.encounter_start::date BETWEEN :s AND :e ORDER BY c.claim_id, c.id)
        SELECT o.claim_id, o.initial_net AS submitted, o.ra_net, o.paid_amount AS paid,
               o.final_rejection + o.resub_rejected AS denied, o.outstanding,
               w.receiver_id, w.receiver_name, w.cn, w.mon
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
    rkey = lambda r: (r.receiver_id or '—', receiver_name(conn, r.receiver_id, r.receiver_name))
    rlab = lambda k: f'{_short(k[1], 40)} ({k[0]})' if k[1] else k[0]
    rec = group(rkey, rlab)
    cli = group(lambda r: r.cn or '—', clinician_label)
    def monthly_of(keyf, labelf):
        """label -> {month: [submitted, paid, denied, outstanding]} for the per-group month charts."""
        m = {}
        for r in rows:
            if not r.mon: continue
            v = m.setdefault(labelf(keyf(r)), {}).setdefault(r.mon, [0.0, 0.0, 0.0, 0.0])
            for i, fld in enumerate(('submitted', 'paid', 'denied', 'outstanding')):
                v[i] += float(getattr(r, fld) or 0)
        return m
    return rec, cli, monthly_of(rkey, rlab), monthly_of(lambda r: r.cn or '—', clinician_label)

BRK_HEAD = ['{}', 'Claims', 'Submitted<br/>(AED)', 'RA Net<br/>(AED)', 'Paid<br/>(AED)', 'Denied<br/>(AED)', 'Denial<br/>%',
            'Outst.<br/>(AED)']
TOP_ROWS = 10
def _brk_rows(rows, top=None):
    """Rows (Total last) -> table rows; with top, the rest is grouped as 'Others (n)'."""
    body, tot = rows[:-1], rows[-1:]
    if top and len(body) > top + 1:
        rest = body[top:]
        others = [f'Others ({len(rest)})', sum(r[1] for r in rest)] + [sum((r[i] for r in rest), Decimal('0')) for i in range(2, 7)]
        body = body[:top] + [others]
    f0 = lambda v: f'{float(v):,.0f}'
    return [[r[0], f'{int(r[1]):,}', f0(r[2]), f0(r[3]), f0(r[4]), f0(r[5]), pct(r[5], r[3]), f0(r[6])] for r in body + tot]

GROUP_CHART = os.environ.get('GHAF_GROUP_CHART', 'heatmap')   # quadrant | heatmap | both
TOP_QUAD = 15     # receivers / clinicians plotted in the priority quadrant
def chart_group_quadrant(rows, kind):
    """Priority quadrant: x = RA Net (volume), y = denial % of RA Net, bubble = denied AED.
    Top-right (high volume, above 10%) = act first."""
    import io, statistics, matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.ticker import FuncFormatter
    from reportlab.platypus import Image
    body = [r for r in rows[:-1] if float(r[3]) > 0 and not str(r[0]).startswith('Others')]
    body = sorted(body, key=lambda r: -float(r[3]))[:TOP_QUAD]
    if len(body) < 3: return None
    xs = [float(r[3]) for r in body]
    ys = [float(r[5]) / float(r[3]) * 100 for r in body]
    den = [float(r[5]) for r in body]
    mx = max(den) or 1
    sizes = [60 + 1400 * d / mx for d in den]
    xmed = statistics.median(xs)
    col = ['#B3412E' if y > 15 else '#E8A33D' if y > 10 else '#1E6B75' for y in ys]
    fig, ax = plt.subplots(figsize=(7.4, 4.0))
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((xmed, 10), max(xs) * 2, max(ys + [12]) * 2, color='#FDF1EE', zorder=0))
    ax.axhline(10, color='#B3412E', lw=0.9, ls='--', zorder=1)
    ax.axvline(xmed, color='#9AA9AC', lw=0.8, ls=':', zorder=1)
    ax.scatter(xs, ys, s=sizes, c=col, alpha=0.75, edgecolors='white', linewidths=1.2, zorder=3)
    # label the biggest denied amounts and everything in the act-first corner
    lab_idx = sorted(set(sorted(range(len(body)), key=lambda i: -den[i])[:6]) |
                     {i for i in range(len(body)) if xs[i] >= xmed and ys[i] > 10})
    ymax_ = max(ys + [12]) * 1.25; xmax_ = max(xs) * 1.18
    ax.set_ylim(0, ymax_); ax.set_xlim(0, xmax_)
    # numbered bubbles + a key on the right: no overlapping labels when bubbles cluster
    order = sorted(lab_idx, key=lambda i: -den[i])
    for n_, i in enumerate(order, 1):
        ax.text(xs[i], ys[i], str(n_), ha='center', va='center', fontsize=7, fontweight='bold', color='white', zorder=5)
    key = []
    for n_, i in enumerate(order, 1):
        nm = str(body[i][0]).split(' (')[0]
        nm = nm if len(nm) <= 24 else nm[:22] + '…'
        key.append(f'{n_}  {nm}\n     {ys[i]:.1f}% · AED {den[i]/1000:,.0f}k')
    fig.text(0.665, 0.88, '\n'.join(key), fontsize=6.4, color='#144D56', va='top', ha='left', linespacing=1.35)
    ymax = ymax_
    ax.text(xmax_ * 0.99, ymax * 0.97, 'Act first:\nhigh volume, above 10%', ha='right', va='top', fontsize=7.2,
            color='#B3412E', fontweight='bold')
    ax.text(xmax_ * 0.99, 10.3, '10% threshold', ha='right', va='bottom', fontsize=6.5, color='#B3412E')
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f'{v/1000:,.0f}k'))
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f'{v:.0f}%'))
    ax.tick_params(labelsize=7.5, colors='#5F7579')
    for sp in ('top', 'right'): ax.spines[sp].set_visible(False)
    ax.set_xlabel('RA Net (AED) — volume', fontsize=8, color='#5F7579')
    ax.set_ylabel('Denial % of RA Net', fontsize=8, color='#5F7579')
    ax.set_title(f'Priority quadrant — top {len(body)} {kind} (bubble size = denied AED)', fontsize=9, color='#144D56', loc='left')
    fig.tight_layout(rect=(0, 0, 0.655, 1))
    buf = io.BytesIO(); fig.savefig(buf, format='png', dpi=200)
    if os.environ.get('GHAF_CHART_DUMP'):
        fig.savefig(os.path.join(os.environ['GHAF_CHART_DUMP'], f'quadrant_{kind}.png'), dpi=110)
    plt.close(fig)
    buf.seek(0)
    w = 16*cm
    return Image(buf, width=w, height=w * 4.0 / 7.4)

def quadrant_takeaway(rows, kind):
    body = [r for r in rows[:-1] if float(r[3]) > 0 and not str(r[0]).startswith('Others')]
    body = sorted(body, key=lambda r: -float(r[3]))[:TOP_QUAD]
    if not body: return ''
    import statistics
    xmed = statistics.median(float(r[3]) for r in body)
    hot = sorted([r for r in body if float(r[3]) >= xmed and float(r[5]) / float(r[3]) * 100 > 10],
                 key=lambda r: -float(r[5]))
    if not hot:
        return f'No high-volume {kind} above the 10% denial threshold.'
    names = ', '.join(f'{str(r[0]).split(" (")[0]} ({float(r[5]) / float(r[3]) * 100:.1f}%, AED {fmt(r[5])})' for r in hot[:3])
    tot = sum(float(r[5]) for r in hot)
    return f'Act first — high volume and above 10%: {names}. Together AED {fmt(tot)} denied.'

TOP_GROUPS = 10   # receivers / clinicians shown in the month heat map (largest by submitted)
def chart_group_heatmap(rows, series, kind):
    """ONE chart per section: denial % of submitted by treatment month for the largest receivers / clinicians,
    as a heat map (cell = denial %, shaded; submitted amount below). 'All' row on top for reference."""
    import io, matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from matplotlib.colors import LinearSegmentedColormap
    from reportlab.platypus import Image
    months = sorted({m for v in series.values() for m in v})
    groups = [r[0] for r in rows[:-1] if r[0] in series][:TOP_GROUPS]
    if not months or not groups: return None
    def cell(g, m):
        v = series[g].get(m)
        return (v[2] / v[0] * 100 if v and v[0] else None), (v[0] if v else 0.0)
    tot = {m: [sum(series[g].get(m, [0, 0, 0, 0])[i] for g in series) for i in range(4)] for m in months}
    labels = ['All ' + kind] + [g if len(g) <= 38 else g[:36] + '…' for g in groups]
    data = [[(tot[m][2] / tot[m][0] * 100 if tot[m][0] else None, tot[m][0]) for m in months]] + \
           [[cell(g, m) for m in months] for g in groups]
    vals = [[c[0] if c[0] is not None else float('nan') for c in row] for row in data]
    cmap = LinearSegmentedColormap.from_list('den', ['#E8F4F1', '#F6E7B8', '#E8A33D', '#C0392B'])
    cmap.set_bad('#F4F6F6')
    h = 0.42 * len(labels) + 0.9
    fig, ax = plt.subplots(figsize=(7.4, h))
    ax.imshow(vals, aspect='auto', cmap=cmap, vmin=0, vmax=30)   # same scale in every report: 0% pale → 30%+ red
    for y, row in enumerate(data):
        for x, (r_, sub) in enumerate(row):
            if r_ is None:
                ax.text(x, y, '—', ha='center', va='center', fontsize=7, color='#9AA9AC'); continue
            dark = r_ >= 22
            ax.text(x, y - 0.13, f'{r_:.0f}%', ha='center', va='center', fontsize=8, fontweight='bold',
                    color='white' if dark else '#144D56')
            ax.text(x, y + 0.23, f'{sub/1000:,.0f}k' if sub >= 1000 else f'{sub:,.0f}', ha='center', va='center',
                    fontsize=6, color='white' if dark else '#5F7579')
    ax.set_xticks(range(len(months))); ax.set_xticklabels([m.strftime('%b %y') for m in months], fontsize=8)
    ax.set_yticks(range(len(labels))); ax.set_yticklabels(labels, fontsize=7.5)
    ax.get_yticklabels()[0].set_fontweight('bold')
    ax.axhline(0.5, color='white', lw=3)
    ax.xaxis.tick_top(); ax.tick_params(length=0)
    for sp in ax.spines.values(): sp.set_visible(False)
    ax.set_title(f'Denial % by treatment month — top {len(groups)} {kind}', fontsize=9, color='#144D56', loc='left', pad=20)
    buf = io.BytesIO(); fig.tight_layout(); fig.savefig(buf, format='png', dpi=200)
    if os.environ.get('GHAF_CHART_DUMP'):
        fig.savefig(os.path.join(os.environ['GHAF_CHART_DUMP'], f'heatmap_{kind}.png'), dpi=110)
    plt.close(fig)
    buf.seek(0)
    w = 16*cm
    return Image(buf, width=w, height=w * h / 7.4)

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
    if not old: return '—', [], []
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

def _rate(den, base):
    return float(den) / float(base) * 100 if base and float(base) else 0.0

def month_takeaway(monthly):
    """One line under the month chart / table."""
    rs = [(m.month_label.split()[0], _rate(float(m.final_rejection) + float(m.resub_rejected), m.ra_net)) for m in monthly if float(m.ra_net)]
    if not rs: return ''
    lo, hi = min(rs, key=lambda x: x[1]), max(rs, key=lambda x: x[1])
    out = float(monthly[-1].outstanding); last = monthly[-1].month_label.split()[0]
    steady = hi[1] - lo[1] <= 3
    txt = (f'Denial was steady at {lo[1]:.0f}–{hi[1]:.0f}% of RA Net across the period.' if steady else
           f'Denial ranged from {lo[1]:.0f}% ({lo[0]}) to {hi[1]:.0f}% ({hi[0]}) of RA Net.')
    if out > 0:
        txt += f' {last} still has AED {fmt(out)} outstanding in the RA cycle.'
    return txt

def group_takeaway(rows, series, kind):
    """One line under a heat map: the largest group with the highest denial, and any rising trend."""
    body = [r for r in rows[:-1] if r[0] in series][:TOP_GROUPS]
    if not body: return ''
    worst = max(body, key=lambda r: _rate(r[5], r[3]))
    months = sorted({m for v in series.values() for m in v})
    rising = None
    for r in body:
        ser = series[r[0]]
        vals = [(_rate(ser[m][2], ser[m][0]) if m in ser and ser[m][0] else None) for m in months]
        vals = [v for v in vals if v is not None]
        if len(vals) >= 3 and vals[-1] - vals[0] >= 5 and (rising is None or vals[-1] - vals[0] > rising[1]):
            rising = (r[0], vals[-1] - vals[0], vals[0], vals[-1])
    txt = f'Highest denial among the top {kind}s: {worst[0]} at {_rate(worst[5], worst[3]):.1f}% of RA Net.'
    if rising and rising[0] != worst[0]:
        txt += f' Rising: {rising[0]}, from {rising[2]:.0f}% to {rising[3]:.0f}%.'
    elif rising:
        txt += f' Its rate rose from {rising[2]:.0f}% to {rising[3]:.0f}% over the period.'
    return txt

def exec_summary(submitted, ra_net, paid, denied, outstanding, unsettled, reconcilable, cnt, tc, brk):
    """Executive summary box: the period in three sentences + 'What to act on'."""
    from reportlab.platypus import Table as _T
    paid_r, den_r = _rate(paid, ra_net), _rate(denied, ra_net)
    lines = [f'<b>AED {fmt(submitted)}</b> submitted on {cnt:,} claims; <b>{paid_r:.1f}% paid</b> and '
             f'<b>{den_r:.1f}% denied</b> of the RA Net (AED {fmt(ra_net)}).',
             f'AED {fmt(outstanding)} is still outstanding, of which AED {fmt(unsettled)} is awaiting the first remittance.']
    acts = []
    if float(reconcilable) > 0:
        acts.append(f'<b>Reconcile AED {fmt(reconcilable)}</b> of resubmissions the payers rejected again — take them up '
                    f'with the payers (reconciliation workbook).')
    if brk:
        body = [r for r in brk[0][:-1] if float(r[3]) > float(ra_net) * 0.03]
        if body:
            w = max(body, key=lambda r: _rate(r[5], r[3]))
            if _rate(w[5], w[3]) > RATE_AMBER:
                acts.append(f'<b>{w[0]}</b> denies {_rate(w[5], w[3]):.1f}% of its RA Net (AED {fmt(w[5])}) — review its '
                            f'top denial reasons and approval rules.')
    if tc:
        acts.append(f'Top denial reason <b>{tc[0]}</b> ({_short(DENIAL_DESC.get(tc[0], "").split(" based on ")[0], 48)}): '
                    f'AED {fmt(tc[3])}, {tc[2]} of denials — address it at documentation and coding.')
    if den_r > DENIAL_FLAG_PCT:
        lines.append(f'Denial is above the {DENIAL_FLAG_PCT:.0f}% review threshold; the Denial Insight Addendum explains the drivers.')
    rows = [[P('Executive summary', 'ex_head')]] + [[P(l, 'ex_body')] for l in lines]
    if acts:
        rows += [[P('What to act on', 'ex_head')]] + [[P(f'{i}. {a}', 'ex_act')] for i, a in enumerate(acts[:3], 1)]
    t = _T(rows, colWidths=[TW])
    t.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, -1), HexColor('#F2F8F9')),
                           ('LINEBEFORE', (0, 0), (0, -1), 3, C_TEAL),
                           ('LEFTPADDING', (0, 0), (-1, -1), 12), ('RIGHTPADDING', (0, 0), (-1, -1), 10),
                           ('TOPPADDING', (0, 0), (-1, -1), 1.5), ('BOTTOMPADDING', (0, 0), (-1, -1), 1.5),
                           ('TOPPADDING', (0, 0), (-1, 0), 8), ('BOTTOMPADDING', (0, -1), (-1, -1), 8)]))
    return t

def build_pdf(fcode, fname, summ, monthly, out_path, codes=None, brk=None):
    """Two layout passes: the first finds the total pages and section pages (contents, 'Page x of y')."""
    import io as _io
    SEC_PAGES.clear(); PAGE_TOTAL[0] = None
    buf = _io.BytesIO()
    n = _build_pdf_once(fcode, fname, summ, monthly, buf, codes, brk, quiet=True)
    PAGE_TOTAL[0] = n
    _build_pdf_once(fcode, fname, summ, monthly, out_path, codes, brk)
    PAGE_TOTAL[0] = None

def _build_pdf_once(fcode, fname, summ, monthly, out_path, codes=None, brk=None, quiet=False):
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
    _title = (os.path.splitext(os.path.basename(out_path))[0].replace('_', ' ') if isinstance(out_path, str)
              else f'{fname} report')
    doc = BaseDocTemplate(out_path, title=_title, author='Ghaf Business Services', pagesize=A4,
                          leftMargin=ML, rightMargin=MR, topMargin=MT, bottomMargin=MB)
    inter_f = Frame(ML+0.6*cm, MB+1.2*cm, W-ML-MR-0.6*cm, H-MT-MB-1.8*cm, id='inter_f')
    doc.addPageTemplates([PageTemplate(id='interior', frames=[inter_f], onPage=interior_cb)])

    story = []

    # ── Cover page ────────────────────────────────────────────────────────
    story.append(Sp(3.2*cm))
    story.append(P('Revenue Cycle Performance Report', 'cov_big'))
    story.append(LimeLine(ww=90, t=6))
    story.append(Sp(0.5*cm))
    story.append(P(fname, 'cov_fac'))
    story.append(P(f'{period_str}  ·  {period_label}', 'cov_period'))
    story.append(Sp(1.6*cm))
    secs = ['Key Performance Indicators', 'Month-wise Breakdown'] + (['Receiver-wise Breakdown', 'Clinician-wise Breakdown'] if brk else [])
    toc = [[P('Contents', 'toc_head'), '']] + [[P(f'{i}.  {t}', 'toc'), P(str(SEC_PAGES.get(t, '')), 'toc_r')]
                                             for i, t in enumerate(secs, 1)]
    tt = Table(toc, colWidths=[TW*0.6, TW*0.1])
    tt.setStyle(TableStyle([('LINEBELOW', (0, 1), (-1, -1), 0.3, HexColor('#DDE8EA')),
                            ('TOPPADDING', (0, 0), (-1, -1), 4), ('BOTTOMPADDING', (0, 0), (-1, -1), 4),
                            ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
    story.append(tt)
    story.append(Sp(2.4*cm))
    story.append(P(f'Prepared by Ghaf Business Services  ·  {date.today().strftime("%-d %B %Y")}', 'cov_meta'))
    story.append(P(f'{dispatch_note}  ·  All amounts in AED', 'cov_meta'))
    story.append(P('Confidential — prepared for the facility management.', 'cov_conf'))
    story.append(PageBreak())

    # Section 1: KPIs  (3 rows × 2)
    story.append(SecHead(1, 'Key Performance Indicators'))
    story.append(Sp(0.2*cm))
    den_r = float(denied) / float(ra_net) * 100 if float(ra_net) else 0.0
    status = lambda r: (HexColor('#2E7D5B'), 'Within target') if r < 8 else \
        ((HexColor('#C98A1B'), 'Near the 10% threshold') if r <= 10 else (HexColor('#B3412E'), 'Above the 10% threshold'))
    td_v = float(str(td[0]).rstrip('%')) if str(td[0]).rstrip('%').replace('.', '', 1).isdigit() else None
    kpis = [
        [('Submitted (Net)', f'AED {fmt(submitted)}', f'{cnt:,} claims  ·  RA Net AED {fmt(ra_net)} ({pct(ra_net, submitted)})', None),
         ('Paid', pct(paid, ra_net), f'AED {fmt(paid)} of RA Net', None)],
        [('Denied', pct(denied, ra_net), f'AED {fmt(denied)} of RA Net', status(den_r)),
         ('Typical denial rate', td[0], f'Months {TYPICAL_AGE_DAYS}+ days old'
                                        + (f', excluding outlier {", ".join(td[1])}' if td[1] else ''),
          status(td_v) if td_v is not None else None)],
        [('Outstanding', f'AED {fmt(outstanding)}', f'incl. AED {fmt(unsettled)} awaiting first RA', None),
         ('Reconcilable', f'AED {fmt(reconcilable)}', 'Resubmission rejected — eligible for reconciliation', None)],
        [(f'Top denial reason  ·  {tc[0]}' if tc else 'Top denial reason',
          f'AED {fmt(tc[3])}' if tc else '—',
          (_short(DENIAL_DESC.get(tc[0], '').split(' based on ')[0], 46) + f'  ·  {tc[2]} of denials') if tc else 'No denial detail yet',
          None), None],
    ]
    for row_data in kpis:
        cells = []
        for item in row_data:
            if item is None: cells.append(''); continue
            lbl, val, sub, st = item
            body = [[P(lbl, 'kpi_lbl')], [P(val, 'kpi_big')], [P(sub, 'kpi_sub')]]
            if st:
                body.append([P(f'<font color="{st[0].hexval().replace("0x", "#")}">● {st[1]}</font>', 'kpi_sub')])
            inner = Table(body, colWidths=[TW/2-0.35*cm])
            sty = [('BACKGROUND', (0, 0), (-1, -1), C_LIGHT_BG),
                   ('TOPPADDING', (0, 0), (-1, -1), 2), ('BOTTOMPADDING', (0, 0), (-1, -1), 2),
                   ('TOPPADDING', (0, 0), (-1, 0), 9), ('BOTTOMPADDING', (0, -1), (-1, -1), 10),
                   ('LEFTPADDING', (0, 0), (-1, -1), 14)]
            sty.append(('LINEBEFORE', (0, 0), (0, -1), 3.5, st[0] if st else C_TEAL))
            inner.setStyle(TableStyle(sty))
            cells.append(inner)
        kt = Table([cells], colWidths=[TW/2]*2)
        kt.setStyle(TableStyle([('TOPPADDING',(0,0),(-1,-1),0),('BOTTOMPADDING',(0,0),(-1,-1),0),
                                ('LEFTPADDING',(0,0),(-1,-1),0),('VALIGN',(0,0),(-1,-1),'TOP')]))
        story.append(kt)
        story.append(Sp(0.3*cm))

    # Section 2: Monthly Breakdown (page 2)
    story.append(PageBreak())
    story.append(SecHead(2, 'Month-wise Breakdown'))
    if monthly:
        mh = ['Month', 'Claims', 'Submitted (AED)', 'RA Net (AED)', 'Paid (AED)', 'Denied (AED)', 'Denial %', 'Outstanding (AED)']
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
            mrows.append([m.month_label, f'{int(m.cnt):,}', fmt(sub_m), fmt(ran_m), fmt(paid_m), fmt(den_m), pct(den_m, ran_m), fmt(out_m)])
        mrows.append(['Total', f'{int(tot_cnt):,}', fmt(tot_sub), fmt(tot_ran), fmt(tot_paid), fmt(tot_den), pct(tot_den, tot_ran), fmt(tot_out)])
        cw_m = [TW*0.11, TW*0.09, TW*0.14, TW*0.14, TW*0.14, TW*0.13, TW*0.10, TW*0.15]
        story.append(build_table(mh, mrows, cw_m, total_row=True, rate_col=6))
        story.append(Sp(0.5*cm))
        story.append(chart_month_outcome(monthly))
        story.append(P(month_takeaway(monthly), 'takeaway'))
        story.append(P('Recent months are still in the RA and resubmission cycle, so their rates are not final.', 'small'))
    else:
        story.append(P('No monthly data available for this period.', 'italic'))

    if brk:
        cw_b = [TW*0.255, TW*0.095, TW*0.115, TW*0.115, TW*0.115, TW*0.105, TW*0.09, TW*0.11]
        for num, (title, first, rows, ser) in enumerate((('Receiver-wise Breakdown', 'Receiver (TPA)', brk[0], brk[2] if len(brk) > 2 else {}),
                                                         ('Clinician-wise Breakdown', 'Clinician', brk[1], brk[3] if len(brk) > 3 else {})), 3):
            story.append(PageBreak())
            story.append(SecHead(num, title))
            story.append(build_table([BRK_HEAD[0].format(first)] + BRK_HEAD[1:], _brk_rows(rows, TOP_ROWS), cw_b,
                                     total_row=True, rate_col=6))
            if len(rows) - 1 > TOP_ROWS + 1:
                story.append(P(f'Top {TOP_ROWS} by submitted amount; the rest are grouped as Others (full list in the Word report).', 'small'))
            kind_ = 'receivers' if num == 3 else 'clinicians'
            if GROUP_CHART in ('quadrant', 'both'):
                qd = chart_group_quadrant(rows, kind_)
                if qd:
                    story.append(Sp(0.4*cm)); story.append(qd)
                    story.append(P(quadrant_takeaway(rows, kind_), 'takeaway'))
            hm = chart_group_heatmap(rows, ser, kind_) if GROUP_CHART in ('heatmap', 'both') else None
            if hm:
                story.append(Sp(0.4*cm)); story.append(hm)
                story.append(P(group_takeaway(rows, ser, 'receiver' if num == 3 else 'clinician'), 'takeaway'))
                story.append(P('Each cell: denial % of submitted for that treatment month (bold) and the submitted amount '
                               '(AED). Shading runs from pale (0%) to red (30% or more). Recent months are still in the '
                               'RA and resubmission cycle.', 'small'))

    doc.build(story)
    if not quiet:
        print(f'  ✅ PDF  → {out_path}')
    return doc.page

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

    if brk:
        for num, (title, first, rows) in enumerate((('Receiver-wise Breakdown', 'Receiver (TPA)', brk[0]),
                                                    ('Clinician-wise Breakdown', 'Clinician', brk[1])), 3):
            doc.add_page_break()
            add_section_heading(doc, num, title)
            t = doc.add_table(rows=1, cols=len(BRK_HEAD)); t.style = 'Table Grid'; style_header_row(t.rows[0])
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
     'Eligibility, prior approval, GP referral, clinician licence / network and benefit limits — checked at registration.'),
    ('patient', 'Patient Share (collect from member)',
     'Deductible / co-pay / co-insurance not collected or wrongly calculated — recoverable from the member, not the payer.'),
    ('clinical', 'Medical Necessity & Clinical Justification',
     'Payer disputes the medical necessity of the service. Ghaf codes from the documentation, re-appeals '
     'with the documented findings and escalates unresolved claims for reconciliation. Includes CLAI-014 '
     'and tests denied as too frequent.'),
    ('consult', 'Consultation Visit Rules',
     'New consultation billed inside the payer\'s follow-up window: within 7 days = free follow-up '
     '(9.01/10.01); weeks 2–4 = repeat (9.02/10.02); same doctor, same day = not billable.'),
    ('other', 'Administrative, Documents & Other',
     'Same-day duplicates, provider recalls, late submission, requested documents / information and other administrative reasons.'),
]
BUCKET_NAME = {k: n for k, n, _ in BUCKETS}

# ── reason-based category (BIX Lite services/denial_category) → report bucket ──
def _reason_cat(reason, activity, code):
    """(category, the payer's text for this activity) from services/denial_category, or (None, '')."""
    try:
        import sys as _s, os as _o
        _p = _o.path.expanduser('~/my_project/ghaf-app/backend')
        if _p not in _s.path: _s.path.insert(0, _p)
        from app.services.denial_category import classify
    except Exception:
        return None, ''
    cat, txt, elsewhere = classify(reason or '', activity or '', '', code or '')
    return (None if elsewhere else cat or None), (txt or '')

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
    if cat == 'Patient share':
        return 'patient'
    if cat in ('Prior approval', 'Coverage / eligibility', 'Clinician licence', 'GP referral', 'Inpatient overlap'):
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

def clinician_label(lic, with_spec=False):
    n, sp = CLINICIAN_NAMES.get(str(lic or '').strip().upper(), ('', ''))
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

ROUTES = [('Recover from payer', 'Reconcile / re-appeal with the payer'),
          ('Needs facility check', 'Recoverable only with evidence: approval, eligibility, referral, documents, coding check'),
          ('Recover from member', 'Patient share not collected'),
          ('Write-off', 'Payer reason holds: late submission, already paid, recalled, true follow-up')]

def recovery_route(bucket, cat, code, tag):
    """Indicative recovery route per denied line (same rules as the BIX Lite recoverability review)."""
    cat = cat or ''
    if bucket == 'patient' or cat == 'Patient share': return 'Recover from member'
    if cat in ('Late submission', 'Duplicate — already paid', 'Recalled by provider') or (code or '').startswith('TIME-001'):
        return 'Write-off'
    if bucket == 'consult':
        return 'Write-off' if tag in ('free follow-up', 'same day') else 'Recover from payer'
    if bucket == 'clinical':
        return 'Needs facility check' if cat.startswith('Coding') and cat != 'Coding — panel composition' else 'Recover from payer'
    if cat in ('Clinician licence', 'Contract & tariff', 'Duplicate'): return 'Recover from payer'
    if bucket == 'contract' and not cat.startswith('Contractual'): return 'Recover from payer'
    return 'Needs facility check'

CLIN_SUB = ['Not clinically indicated', 'Repeated too frequently', 'Alternative service (MNEC-006)',
            'Panel composition', 'Coding (MUE, Excludes-1, bundling)', 'Other clinical']
def clinical_subcat(cat, code):
    cat = cat or ''
    if cat == 'Medical necessity — frequency' or (code or '').startswith(('MNEC-005', 'DUPL')): return 'Repeated too frequently'
    if cat == 'Medical necessity — alternative service' or (code or '') == 'MNEC-006': return 'Alternative service (MNEC-006)'
    if cat == 'Coding — panel composition': return 'Panel composition'
    if cat.startswith('Coding'): return 'Coding (MUE, Excludes-1, bundling)'
    if cat == 'Medical necessity' or (code or '').startswith(('MNEC', 'PRCE-011')): return 'Not clinically indicated'
    return 'Other clinical'

def get_denial_analysis(conn, fac_id):
    """Per-claim Denied on the same basis as the report (Final Rejection + Resub
    Rejected), grouped by responsibility bucket via the latest RA's first denial
    code; plus the top denial codes and denied services per bucket."""
    params = {'fid': fac_id, 's': period_start, 'e': period_end}
    rows = conn.execute(text("""
        WITH initial AS (
            SELECT DISTINCT ON (c.facility_id, c.claim_id) c.facility_id, c.claim_id, c.net_amount AS initial_net
            FROM claims c
            WHERE c.facility_id = :fid AND c.resubmission_key = ''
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
            WHERE r.facility_id = :fid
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
            _own_rsn = (ln[5] if len(ln) > 5 else '') or ''
            # CLAI-012 with no reason of its own: contractual, never borrow another line's claim comment
            _rsn = _own_rsn if (_own_rsn.strip() or ln[1] == 'CLAI-012') else r.last_tpa
            rb = _reason_bucket(_rsn, ln[0], ln[1])
            if rb:
                b = rb
            ln[3] = b
            while len(ln) < 6: ln.append('')
            _cat, _txt = _reason_cat(_rsn, ln[0], ln[1])
            ln += [_cat, _txt]          # ln[6] category, ln[7] the payer's text for this activity

    # Patient visit history (same facility) for the duplicate and consultation checks
    info, hist = {}, defaultdict(list)
    need = [c for c, ls in lines.items() if any(l[1].startswith('DUPL') or l[0] in CONSULT_ALL for l in ls)]
    if need:
        info = {x.claim_id: x for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, member_id, patient_id, clinician_id, encounter_start::date AS dt
            FROM claims WHERE facility_id = :fid AND claim_id = ANY(:ids) AND resubmission_key = ''
            ORDER BY claim_id, id"""), {'fid': fac_id, 'ids': need})}
        mids = [x.member_id for x in info.values() if x.member_id]
        pids = [x.patient_id for x in info.values() if x.patient_id]
        for o in conn.execute(text("""
            SELECT DISTINCT c.claim_id, c.member_id, c.patient_id, c.encounter_start::date AS dt, a.activity_code
            FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
            WHERE c.facility_id = :fid AND c.resubmission_key = ''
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
    near, far, none = set(), set(), set(); freq_claims = set()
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
                    if g is None or g > 90: none.add(c)
                    elif g <= 30: near.add(c)
                    else: far.add(c)
            elif ac in CONSULT_ALL and (code == 'CLAI-012' or (ln[3] == 'clinical' and code in ('MNEC-006', 'MNEC-005'))):
                g = gaps(c, 'CONSULT', earlier_only=True); g = min(g) if g else None
                if g is not None and g <= 28:
                    ln[3] = 'consult'; cons_claims.add(c)
                    ln[4] = 'same day' if g == 0 else ('free follow-up' if g <= 6 else 'repeat')
                    cons[ln[4]] += 1

    # Aggregate: each claim's denied amount is split across its denied lines in proportion
    buckets = {k: {'amount': 0.0, 'claims': set()} for k, _, _ in BUCKETS}
    routes = defaultdict(lambda: {'amount': 0.0, 'claims': set()})
    subcats = defaultdict(lambda: {'amount': 0.0, 'claims': set()})
    codes = defaultdict(lambda: {'amount': 0.0, 'claims': set(), 'tpa': Counter()})
    acts = defaultdict(lambda: {'amount': 0.0, 'claims': set()})
    clin = defaultdict(lambda: {'amt': 0.0, 'codes': Counter(), 'acts': Counter(), 'act_amt': Counter(), 'act_code': {}})
    for c, ls in lines.items():
        r, amt = claim_row[c]
        tot = sum(l[2] for l in ls) or 1.0
        tpa_done = set()
        for _l in ls:
            ac, code, lamt, b, _tag = _l[:5]
            _lcat = _l[6] if len(_l) > 6 else None
            share = amt * lamt / tot
            buckets[b]['amount'] += share; buckets[b]['claims'].add(c)
            rt = recovery_route(b, _lcat, code, _tag)
            routes[rt]['amount'] += share; routes[rt]['claims'].add(c)
            if b == 'clinical':
                sc = clinical_subcat(_lcat, code)
                subcats[sc]['amount'] += share; subcats[sc]['claims'].add(c)
            codes[(b, code)]['amount'] += share; codes[(b, code)]['claims'].add(c)
            # Only use the comment if it belongs to this code: the claim has no other denial
            # code, or the comment itself names this code
            _ln = next((l for l in ls if l[0] == ac and l[1] == code), None)
            _ctext = (_ln[7] if _ln is not None and len(_ln) > 7 else '') or ''
            if not _ctext:   # no per-activity text: the claim comment, only when it can only be about this code
                _ctext = r.last_tpa if all(l[1] == code for l in ls) else ''
            _ctext = re.sub(r'\{\{|\}\}|\[\[|\]\]', '', _ctext or '').strip(' ~,')
            _codes_only = len(re.findall(r'[A-Za-z]{3,}', re.sub(r'[A-Z]{4}-\d{3}', '', _ctext))) < 4
            if (b, code) not in tpa_done and _ctext and not _codes_only and _readable_tpa(_ctext):
                codes[(b, code)]['tpa'][_short(_ctext, 140)] += 1; tpa_done.add((b, code))
            if ac:
                acts[(b, ac)]['amount'] += share; acts[(b, ac)]['claims'].add(c)
            if b == 'clinical':
                clin[c]['amt'] += share; clin[c]['codes'][code] += share
                if ac:
                    clin[c]['acts'][ac] += 1; clin[c]['act_amt'][ac] += share
                    clin[c]['act_code'].setdefault(ac, code)
    for b in buckets.values(): b['claims'] = len(b['claims'])

    out = {'buckets': buckets, 'codes': {}, 'acts': {}, 'findings': defaultdict(list), 'n_claims': len(D),
           'routes': {k: {'amount': v['amount'], 'claims': len(v['claims'])} for k, v in routes.items()},
           'subcats': {k: {'amount': v['amount'], 'claims': len(v['claims'])} for k, v in subcats.items()}}
    if freq_claims:
        out['findings']['clinical'].append(
            f'Repeat tests: {len(freq_claims)} claims had tests denied as duplicates that were repeats on another day — '
            f'{len(near)} with the same test here within 30 days, {len(far - near)} within 31–90 days, and '
            f'{len(none - near - far)} with no earlier test here (likely done at another provider).')
    if cons:
        n_c = sum(cons.values())
        used = conn.execute(text("""
            SELECT COUNT(*) FILTER (WHERE a.activity_code IN ('9.02','10.02','11.02')) AS rep,
                   COUNT(*) FILTER (WHERE a.activity_code IN ('9.01','10.01','11.01')) AS fu,
                   COUNT(*) FILTER (WHERE a.activity_code IN ('9','10','11')) AS new
            FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
            WHERE c.facility_id = :fid AND c.resubmission_key = ''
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
                WHERE c.facility_id = :fid AND c.claim_id = ANY(:ids) AND c.resubmission_key = ''
                ORDER BY c.claim_id, c.id),
            rs AS (
                SELECT DISTINCT ON (c.claim_id) c.claim_id, c.id, LOWER(c.resubmission_type) AS rtype FROM claims c
                WHERE c.facility_id = :fid AND c.claim_id = ANY(:ids) AND c.resubmission_key NOT IN ('', 'reconciliation')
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
        cmap = {x.claim_id: (x.cn or '—') for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, COALESCE(NULLIF(TRIM(clinician_name), ''), clinician_id) AS cn
            FROM claims WHERE facility_id = :fid AND claim_id = ANY(:ids) AND resubmission_key = ''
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
        # Ordering rate: share of the clinician's visits that included the service, vs the facility
        svc_set = list({ac for (cn, ac), _ in top_pairs})
        ordered = Counter()
        if svc_set:
            for o in conn.execute(text("""
                SELECT COALESCE(NULLIF(TRIM(c.clinician_name), ''), c.clinician_id) AS cn, a.activity_code,
                       COUNT(DISTINCT c.claim_id) AS n
                FROM claims c JOIN claim_activities a ON a.claim_id_fk = c.id
                WHERE c.facility_id = :fid AND c.resubmission_key = '' AND c.claim_id = ANY(:ids)
                  AND a.activity_code = ANY(:svc)
                GROUP BY 1, 2"""), {'fid': fac_id, 'ids': all_ids, 'svc': svc_set}):
                ordered[(o.cn or '—', str(o.activity_code).strip())] += o.n
        fac_ord = Counter()
        for (cn, ac), n in ordered.items(): fac_ord[ac] += n
        out['clin_pairs'] = [(cn, ac, v['n'], v['amt'], v['codes'].most_common(1)[0][0],
                              ordered[(cn, ac)] / tot_by[cn] * 100 if tot_by[cn] else 0,
                              fac_ord[ac] / len(all_ids) * 100 if all_ids else 0)
                             for (cn, ac), v in top_pairs]

        # Payer view: denial rate by receiver (TPA) for the top clinical services
        rmap = {x.claim_id: (x.rid or '—', x.rname or '') for x in conn.execute(text("""
            SELECT DISTINCT ON (claim_id) claim_id, receiver_id AS rid, receiver_name AS rname
            FROM claims WHERE facility_id = :fid AND claim_id = ANY(:ids) AND resubmission_key = ''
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
                WHERE c.facility_id = :fid AND c.resubmission_key = '' AND c.claim_id = ANY(:ids)
                  AND a.activity_code = ANY(:svc)"""), {'fid': fac_id, 'ids': all_ids, 'svc': top_svc}):
                billed[(str(o.activity_code).strip(), rmap.get(o.claim_id, ('—', ''))[0])] += 1
        den = defaultdict(lambda: [0, 0.0])
        for c, v in clin.items():
            rid = rmap.get(c, ('—', ''))[0]
            for ac in top_svc:
                if v['act_amt'].get(ac): den[(ac, rid)][0] += 1; den[(ac, rid)][1] += v['act_amt'][ac]
        rname = {}
        for rid, nm in rmap.values(): rname.setdefault(rid, nm)
        payer = []
        for ac in top_svc:
            rws = sorted([(rid, billed[(ac, rid)], d[0], d[1]) for (a2, rid), d in den.items()
                          if a2 == ac and billed[(ac, rid)] >= 10], key=lambda x: -x[3])[:3]
            for rid, b_, n_, amt_ in rws:
                payer.append((ac, rid, rname.get(rid, ''), b_, n_, n_ / b_ * 100 if b_ else 0, amt_))
        out['payer'] = payer

        # Re-appeal recovery: services denied for medical necessity on the first remittance
        ra_lines = defaultdict(list)
        for o in conn.execute(text("""
            SELECT r.claim_id, r.id AS ra_id, rad.activity_code, rad.denial_code,
                   COALESCE(rad.net, 0) AS net, COALESCE(rad.paid_amount, 0) AS paid
            FROM remittances r JOIN remittance_activity_details rad ON rad.remittance_id_fk = r.id
            WHERE r.facility_id = :fid AND r.claim_id = ANY(:ids)"""), {'fid': fac_id, 'ids': all_ids}):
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
    """Two passes for 'Page x of y'."""
    import io as _io
    PAGE_TOTAL[0] = None
    n = _build_addendum_once(fcode, fname, summ, da, _io.BytesIO(), quiet=True)
    PAGE_TOTAL[0] = n
    _build_addendum_once(fcode, fname, summ, da, out_path)
    PAGE_TOTAL[0] = None

def _build_addendum_once(fcode, fname, summ, da, out_path, quiet=False):
    ra_net = Decimal(str(summ.ra_net_total))
    denied = Decimal(str(summ.final_rejection)) + Decimal(str(summ.resub_rejected))
    _t = os.path.splitext(os.path.basename(out_path))[0].replace('_', ' ') if isinstance(out_path, str) else ADDENDUM_TITLE
    doc = BaseDocTemplate(out_path, title=_t, author='Ghaf Business Services', pagesize=A4,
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

    tbl_style = [('BACKGROUND', (0,0), (-1,0), C_TEAL),
                 ('ROWBACKGROUNDS', (0,1), (-1,-1), [C_WHITE, HexColor('#F7FBFB')]),
                 ('LINEBELOW', (0,1), (-1,-1), 0.3, HexColor('#DDE8EA')),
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
        if k == 'clinical' and da.get('subcats'):
            sc = da['subcats']
            srow = [[P(n, 'td'), P(str(sc[n]['claims']), 'td_r'), P(fmt(sc[n]['amount']), 'td_r'),
                     P(pct(sc[n]['amount'], b['amount']), 'td_r')] for n in CLIN_SUB if n in sc and sc[n]['amount'] > 0.005]
            st_ = Table([[P(h, 'th') for h in ['Type', 'Claims', 'Denied (AED)', 'Share']]] + srow,
                        colWidths=[TW*0.46, TW*0.14, TW*0.22, TW*0.18], repeatRows=1)
            st_.setStyle(TableStyle(tbl_style + [('ALIGN', (1, 0), (-1, -1), 'RIGHT')]))
            block += [P('<b>By type</b>', 'small'), st_, Sp(0.15*cm)]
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
                                   'Claims remitted', 'Claims-denied %', 'Top service'],
            [[P(clinician_label(cn, True), 'td'), P(fmt(a), 'td_r'), P(f'<b>{a / ctot * 100:.1f}%</b>', 'td_r'),
              P(str(n), 'td_r'), P(str(t), 'td_r'), P(f'{r:.1f}%', 'td_r'), svc(ac)]
             for cn, t, n, r, a, code, ac in da['clinicians']],
            [0.25, 0.13, 0.11, 0.10, 0.11, 0.10, 0.20])]
        story.append(P('Share = part of the clinical denied amount. Claims-denied % = claims with a clinical denial '
                       '÷ remitted claims (the report\'s Denial % is denied AED ÷ RA Net, so the two differ).', 'small'))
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
                   [[svc(ac), P(f'{_short(nm or (_RNAME or {}).get(str(rid).upper(), ""), 30)} ({rid})'
                                if (nm or (_RNAME or {}).get(str(rid).upper())) else rid, 'small'), P(str(b_), 'td_r'), P(str(n_), 'td_r'),
                     P(f'<b>{rt:.0f}%</b>', 'td_r'), P(fmt(a_), 'td_r')] for ac, rid, nm, b_, n_, rt, a_ in da['payer']],
                   [0.26, 0.28, 0.10, 0.10, 0.11, 0.15])]))
        if da.get('recovery'):
            story.append(KeepTogether([Sp(0.3*cm), P('<b>Recovery after re-appeal</b>', 'small'),
                P((da['recovery_note'] + ' ' if da.get('recovery_note') else '') +
                  'One re-appeal is allowed; unresolved claims go to payer reconciliation and are resubmitted as agreed.', 'small'),
                mk(['Service', 'First denied (AED)', 'Re-appealed (AED)', 'Recovered (AED)', 'Recovery rate'],
                   [[svc(ac), P(fmt(d_), 'td_r'), P(fmt(r_), 'td_r'), P(fmt(c_), 'td_r'),
                     P(f'<b>{(c_ / r_ * 100) if r_ else 0:.0f}%</b>', 'td_r')] for ac, d_, r_, c_ in da['recovery']],
                   [0.32, 0.17, 0.17, 0.17, 0.17])]))

    story.append(KeepTogether([Sp(0.2*cm)]))
    story.append(SecHead(sec, 'Recovery Route — where the denied amount can come back from')); sec += 1
    story.append(P('Where each denied dirham can come back from. Indicative — the same rules as the BIX Lite recoverability '
                   'review; write-off needs the facility\'s sign-off.', 'small'))
    rr = da.get('routes', {})
    rrows = [[n, str(rr.get(n, {}).get('claims', 0)), fmt(rr.get(n, {}).get('amount', 0)),
              pct(rr.get(n, {}).get('amount', 0), denied), d] for n, d in ROUTES]
    rrows.append(['Total', str(da['n_claims']), fmt(denied), '100.0%', ''])
    story.append(build_table(['Route', 'Claims', 'Denied (AED)', 'Share', 'What it means'],
                             rrows, [TW*0.22, TW*0.09, TW*0.15, TW*0.09, TW*0.45], total_row=True, left_cols=(4,)))
    story.append(Sp(0.3*cm)); story.append(HR())
    story.append(P(COMPLIANCE_NOTE, 'italic'))
    story.append(P(METHOD_NOTE, 'small'))
    doc.build(story)
    if not quiet:
        print(f'  ✅ Addendum PDF  → {out_path}')
    return doc.page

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
        facilities = get_facilities(conn, facility_filter=args.facility)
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
            try:  build_pdf(fcode, fname, summ, monthly, pdf_path, codes, brk)
            except Exception as e: print(f'  ❌ PDF failed: {e}')
            if os.environ.get('GHAF_WORD'):   # PDF only (2 Dec 2026); set GHAF_WORD=1 for Word
              try:  build_word(fcode, fname, summ, monthly, doc_path, codes, brk)
              except Exception as e: print(f'  ❌ Word failed: {e}')

            # Denial Insight Addendum — separate file, only when Denied > 10% of RA Net
            ra_net_v = float(summ.ra_net_total or 0)
            denied_v = float(summ.final_rejection or 0) + float(summ.resub_rejected or 0)
            if ra_net_v > 0 and denied_v / ra_net_v * 100 > DENIAL_FLAG_PCT:
                print(f'  ⚑ Denied {denied_v/ra_net_v*100:.1f}% of RA Net — building {ADDENDUM_TITLE}')
                try:
                    da = get_denial_analysis(conn, fid)
                    build_addendum_pdf(fcode, fname, summ, da, os.path.join(OUT_DIR, f'{tag}_addendum.pdf'))
                    if os.environ.get('GHAF_WORD'):
                        build_addendum_word(fcode, fname, summ, da, os.path.join(OUT_DIR, f'{tag}_addendum.docx'))
                except Exception as e: print(f'  ❌ Addendum failed: {e}')
            print()

    print(f'{"="*60}')
    print(f'  Reports saved to: {OUT_DIR}')
    print(f'{"="*60}\n')

if __name__ == '__main__':
    main()
