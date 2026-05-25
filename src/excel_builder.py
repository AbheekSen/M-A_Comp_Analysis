"""
M&A Comparable Company Analysis - Excel Report Generator
Produces a professional, color-coded workbook with valuation tables,
peer rankings, and football field summary.
"""

import math
import statistics
from typing import List
import openpyxl
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_PERCENTAGE_00
from src.data_engine import CompanyMetrics


# ── Color palette ──────────────────────────────────────────────────────────────
CLR = {
    "navy":      "1B2A4A",
    "blue_hdr":  "2E4F8C",
    "blue_sub":  "4472C4",
    "blue_light":"D9E1F2",
    "gold":      "C8A94A",
    "green_pos": "375623",
    "green_bg":  "E2EFDA",
    "red_neg":   "9C0006",
    "red_bg":    "FFC7CE",
    "yellow_bg": "FFEB9C",
    "white":     "FFFFFF",
    "gray_row":  "F2F2F2",
    "border":    "B8CCE4",
    "input_blue":"0070C0",
    "formula_blk":"000000",
}

THIN  = Side(style="thin",   color=CLR["border"])
THICK = Side(style="medium", color=CLR["navy"])


def _border(left=False, right=False, top=False, bottom=False, thick=False):
    s = THICK if thick else THIN
    return Border(
        left=s   if left   else Side(style=None),
        right=s  if right  else Side(style=None),
        top=s    if top    else Side(style=None),
        bottom=s if bottom else Side(style=None),
    )

def _fill(hex_color):
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)

def _font(bold=False, italic=False, color="000000", size=10, name="Arial"):
    return Font(bold=bold, italic=italic, color=color, size=size, name=name)

def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

def _fmt_multiple(ws, cell_ref, value):
    ws[cell_ref] = value if not math.isnan(value) else "N/A"
    if not isinstance(ws[cell_ref].value, str):
        ws[cell_ref].number_format = '0.0"x"'

def _fmt_pct(ws, cell_ref, value):
    ws[cell_ref] = value if not math.isnan(value) else "N/A"
    if not isinstance(ws[cell_ref].value, str):
        ws[cell_ref].number_format = "0.0%"

def _fmt_dollar(ws, cell_ref, value, unit="$M"):
    ws[cell_ref] = value if not math.isnan(value) else "N/A"
    if not isinstance(ws[cell_ref].value, str):
        ws[cell_ref].number_format = '#,##0'

def _safe(vals, fn):
    clean = [v for v in vals if not math.isnan(v)]
    return fn(clean) if clean else float("nan")

def _pct_rank(value, peer_values):
    """Return 1..N rank (1 = best) based on metric where higher = better."""
    vals = sorted(peer_values, reverse=True)
    try:
        return vals.index(value) + 1
    except ValueError:
        return len(vals)


# ── Sheet builders ─────────────────────────────────────────────────────────────

def _set_col_widths(ws, widths: dict):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

def _hdr_row(ws, row, cols_vals: dict, bg=CLR["navy"], fg=CLR["white"], bold=True, size=10):
    for col, val in cols_vals.items():
        c = ws[f"{col}{row}"]
        c.value = val
        c.font  = _font(bold=bold, color=fg, size=size)
        c.fill  = _fill(bg)
        c.alignment = _align("center")
        c.border = _border(left=True, right=True, top=True, bottom=True)


def build_cover(wb, peers: List[CompanyMetrics], target: CompanyMetrics | None):
    ws = wb.create_sheet("Cover", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = 18

    # Title block
    ws.merge_cells("B2:H3")
    ws["B2"].value = "M&A Comparable Company Analysis"
    ws["B2"].font  = _font(bold=True, size=22, color=CLR["white"])
    ws["B2"].fill  = _fill(CLR["navy"])
    ws["B2"].alignment = _align("center", "center")

    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 20

    ws.merge_cells("B4:H4")
    sector = peers[0].sector if peers else "—"
    ws["B4"].value = f"Sector: {sector}  |  Peer Group: {len(peers)} Companies  |  Date: {peers[0].as_of_date if peers else '—'}"
    ws["B4"].font  = _font(italic=True, size=11, color=CLR["white"])
    ws["B4"].fill  = _fill(CLR["blue_hdr"])
    ws["B4"].alignment = _align("center")

    # Quick stats box
    ev_ebitdas = [p.ev_ebitda for p in peers if not math.isnan(p.ev_ebitda)]
    pe_ratios  = [p.pe_ratio  for p in peers if not math.isnan(p.pe_ratio)]
    rev_growths= [p.revenue_growth for p in peers if not math.isnan(p.revenue_growth)]

    stats = [
        ("Median EV/EBITDA", f"{_safe(ev_ebitdas, statistics.median):.1f}x"),
        ("Median P/E",        f"{_safe(pe_ratios, statistics.median):.1f}x"),
        ("Avg Revenue Growth",f"{_safe(rev_growths, statistics.mean)*100:.1f}%"),
        ("Peer Count",        str(len(peers))),
    ]

    row = 6
    for label, val in stats:
        ws[f"B{row}"].value = label
        ws[f"B{row}"].font  = _font(bold=True, color=CLR["navy"])
        ws[f"B{row}"].fill  = _fill(CLR["blue_light"])
        ws[f"B{row}"].alignment = _align("left")
        ws[f"C{row}"].value = val
        ws[f"C{row}"].font  = _font(bold=True, color=CLR["gold"], size=12)
        ws[f"C{row}"].fill  = _fill(CLR["blue_light"])
        ws[f"C{row}"].alignment = _align("center")
        row += 1

    # Sheet index
    row += 1
    ws[f"B{row}"].value = "Contents"
    ws[f"B{row}"].font  = _font(bold=True, size=11, color=CLR["navy"])
    row += 1
    sheets = ["Valuation Table", "Peer Ranking", "Football Field", "Investment Rec"]
    for i, s in enumerate(sheets, 1):
        ws[f"B{row}"].value = f"  {i}. {s}"
        ws[f"B{row}"].font  = _font(size=10)
        row += 1


def build_valuation_table(wb, peers: List[CompanyMetrics]):
    ws = wb.create_sheet("Valuation Table")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B5"

    _set_col_widths(ws, {
        "A": 6, "B": 24, "C": 10, "D": 14, "E": 14,
        "F": 14, "G": 13, "H": 13, "I": 14, "J": 14,
    })
    ws.row_dimensions[1].height = 8
    ws.row_dimensions[2].height = 24
    ws.row_dimensions[3].height = 14
    ws.row_dimensions[4].height = 18

    # Title
    ws.merge_cells("B2:J2")
    ws["B2"].value = "COMPARABLE COMPANY VALUATION TABLE"
    ws["B2"].font  = _font(bold=True, size=14, color=CLR["white"])
    ws["B2"].fill  = _fill(CLR["navy"])
    ws["B2"].alignment = _align("center", "center")

    ws.merge_cells("B3:J3")
    ws["B3"].value = "All financial data in $M USD  |  TTM = Trailing Twelve Months  |  Source: Market data"
    ws["B3"].font  = _font(italic=True, size=9, color=CLR["white"])
    ws["B3"].fill  = _fill(CLR["blue_hdr"])
    ws["B3"].alignment = _align("center")

    headers = {
        "B": "Company", "C": "Ticker", "D": "Mkt Cap ($M)",
        "E": "EV ($M)", "F": "Revenue ($M)", "G": "EBITDA ($M)",
        "H": "EV/EBITDA", "I": "EV/Revenue", "J": "P/E Ratio",
    }
    _hdr_row(ws, 4, headers)

    # Compute peer-level stats for conditional formatting thresholds
    ev_ebitdas = [p.ev_ebitda   for p in peers if not math.isnan(p.ev_ebitda)]
    ev_revs    = [p.ev_revenue  for p in peers if not math.isnan(p.ev_revenue)]
    pes        = [p.pe_ratio    for p in peers if not math.isnan(p.pe_ratio)]

    med_ev_ebitda = _safe(ev_ebitdas, statistics.median)
    med_ev_rev    = _safe(ev_revs,    statistics.median)
    med_pe        = _safe(pes,        statistics.median)

    for i, p in enumerate(peers):
        row   = 5 + i
        bg    = CLR["white"] if i % 2 == 0 else CLR["gray_row"]
        cells = {
            "B": p.name, "C": p.ticker,
            "D": p.market_cap, "E": p.enterprise_value,
            "F": p.revenue_ttm, "G": p.ebitda_ttm,
        }
        for col, val in cells.items():
            c = ws[f"{col}{row}"]
            c.value = val
            c.font  = _font()
            c.fill  = _fill(bg)
            c.alignment = _align("left" if col in ("B", "C") else "right")
            if col in ("D", "E", "F", "G"):
                c.number_format = "#,##0"
            c.border = _border(left=(col == "B"), right=(col == "J"))

        # Multiples with conditional colouring
        multiples = [
            ("H", p.ev_ebitda,  med_ev_ebitda),
            ("I", p.ev_revenue, med_ev_rev),
            ("J", p.pe_ratio,   med_pe),
        ]
        for col, val, median in multiples:
            c = ws[f"{col}{row}"]
            c.value     = val if not math.isnan(val) else "N/A"
            c.alignment = _align("right")
            c.border    = _border(right=(col == "J"))
            if isinstance(c.value, float):
                c.number_format = '0.0"x"'
                # colour above/below median
                if val > median * 1.1:
                    c.fill = _fill(CLR["green_bg"])
                    c.font = _font(color=CLR["green_pos"])
                elif val < median * 0.9:
                    c.fill = _fill(CLR["red_bg"])
                    c.font = _font(color=CLR["red_neg"])
                else:
                    c.fill = _fill(bg)
                    c.font = _font()
            else:
                c.fill = _fill(bg)
                c.font = _font()

    # Stats rows
    stat_row = 5 + len(peers)
    stats_def = [
        ("Min",    lambda v: min(v) if v else float("nan")),
        ("Median", statistics.median),
        ("Mean",   statistics.mean),
        ("Max",    lambda v: max(v) if v else float("nan")),
    ]

    metric_cols = {
        "D": [p.market_cap      for p in peers],
        "E": [p.enterprise_value for p in peers],
        "F": [p.revenue_ttm     for p in peers],
        "G": [p.ebitda_ttm      for p in peers],
        "H": [p.ev_ebitda       for p in peers if not math.isnan(p.ev_ebitda)],
        "I": [p.ev_revenue      for p in peers if not math.isnan(p.ev_revenue)],
        "J": [p.pe_ratio        for p in peers if not math.isnan(p.pe_ratio)],
    }

    for j, (label, fn) in enumerate(stats_def):
        r = stat_row + j
        ws[f"B{r}"].value     = label
        ws[f"B{r}"].font      = _font(bold=True, color=CLR["white"])
        ws[f"B{r}"].fill      = _fill(CLR["blue_sub"])
        ws[f"B{r}"].alignment = _align("left")
        ws[f"C{r}"].fill      = _fill(CLR["blue_sub"])

        for col, vals in metric_cols.items():
            c = ws[f"{col}{r}"]
            clean = [v for v in vals if not math.isnan(v) and isinstance(v, (int, float))]
            val = fn(clean) if clean else "N/A"
            c.value     = val
            c.font      = _font(bold=True, color=CLR["white"])
            c.fill      = _fill(CLR["blue_sub"])
            c.alignment = _align("right")
            if isinstance(val, float) and col in ("H", "I", "J"):
                c.number_format = '0.0"x"'
            elif isinstance(val, float):
                c.number_format = "#,##0"


def build_peer_ranking(wb, peers: List[CompanyMetrics]):
    ws = wb.create_sheet("Peer Ranking")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B5"

    _set_col_widths(ws, {
        "A": 4, "B": 22, "C": 11, "D": 13, "E": 13,
        "F": 15, "G": 15, "H": 14, "I": 14,
    })

    ws.merge_cells("B2:I2")
    ws["B2"].value = "PEER GROUP RANKING & PERFORMANCE SCORECARD"
    ws["B2"].font  = _font(bold=True, size=14, color=CLR["white"])
    ws["B2"].fill  = _fill(CLR["navy"])
    ws["B2"].alignment = _align("center", "center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells("B3:I3")
    ws["B3"].value = "Rank 1 = Best in peer group  |  Green = Top third  |  Red = Bottom third"
    ws["B3"].font  = _font(italic=True, size=9, color=CLR["white"])
    ws["B3"].fill  = _fill(CLR["blue_hdr"])
    ws["B3"].alignment = _align("center")

    hdrs = {
        "B": "Company", "C": "Ticker",
        "D": "EV/EBITDA Rank", "E": "P/E Rank",
        "F": "Rev Growth Rank", "G": "EBITDA Margin Rank",
        "H": "Overall Score", "I": "Composite Rank",
    }
    _hdr_row(ws, 4, hdrs)

    n = len(peers)
    top_cut    = max(1, n // 3)
    bottom_cut = n - top_cut

    # rank helpers (lower multiple = cheaper = better rank)
    def rank_asc(vals, val):   # lower = better
        s = sorted(vals)
        return s.index(val) + 1 if val in s else n
    def rank_desc(vals, val):  # higher = better
        s = sorted(vals, reverse=True)
        return s.index(val) + 1 if val in s else n

    ev_ebitdas = [p.ev_ebitda      for p in peers]
    pes        = [p.pe_ratio       for p in peers]
    rev_grows  = [p.revenue_growth for p in peers]
    ebitda_mgs = [p.ebitda_margin  for p in peers]

    ranking_data = []
    for p in peers:
        r_ev  = rank_asc(ev_ebitdas, p.ev_ebitda)      if not math.isnan(p.ev_ebitda)      else n
        r_pe  = rank_asc(pes,        p.pe_ratio)        if not math.isnan(p.pe_ratio)        else n
        r_rg  = rank_desc(rev_grows, p.revenue_growth)  if not math.isnan(p.revenue_growth)  else n
        r_em  = rank_desc(ebitda_mgs,p.ebitda_margin)   if not math.isnan(p.ebitda_margin)   else n
        score = (r_ev + r_pe + r_rg + r_em) / 4
        ranking_data.append((p, r_ev, r_pe, r_rg, r_em, score))

    ranking_data.sort(key=lambda x: x[5])
    comp_ranks = {rd[0].ticker: i+1 for i, rd in enumerate(ranking_data)}

    for i, (p, r_ev, r_pe, r_rg, r_em, score) in enumerate(ranking_data):
        row = 5 + i
        bg  = CLR["white"] if i % 2 == 0 else CLR["gray_row"]

        ws[f"B{row}"].value     = p.name
        ws[f"B{row}"].font      = _font(bold=(i < top_cut))
        ws[f"B{row}"].fill      = _fill(bg)
        ws[f"B{row}"].alignment = _align("left")

        ws[f"C{row}"].value     = p.ticker
        ws[f"C{row}"].font      = _font()
        ws[f"C{row}"].fill      = _fill(bg)
        ws[f"C{row}"].alignment = _align("center")

        for col, rank_val in [("D", r_ev), ("E", r_pe), ("F", r_rg), ("G", r_em)]:
            c = ws[f"{col}{row}"]
            c.value     = rank_val
            c.alignment = _align("center")
            if rank_val <= top_cut:
                c.fill = _fill(CLR["green_bg"])
                c.font = _font(bold=True, color=CLR["green_pos"])
            elif rank_val > bottom_cut:
                c.fill = _fill(CLR["red_bg"])
                c.font = _font(bold=True, color=CLR["red_neg"])
            else:
                c.fill = _fill(CLR["yellow_bg"])
                c.font = _font()

        ws[f"H{row}"].value     = round(score, 2)
        ws[f"H{row}"].font      = _font(bold=True)
        ws[f"H{row}"].fill      = _fill(bg)
        ws[f"H{row}"].alignment = _align("center")
        ws[f"H{row}"].number_format = "0.00"

        comp_rank = i + 1
        ws[f"I{row}"].value     = f"#{comp_rank}"
        ws[f"I{row}"].alignment = _align("center")
        if comp_rank <= top_cut:
            ws[f"I{row}"].fill = _fill(CLR["green_bg"])
            ws[f"I{row}"].font = _font(bold=True, color=CLR["green_pos"])
        elif comp_rank > bottom_cut:
            ws[f"I{row}"].fill = _fill(CLR["red_bg"])
            ws[f"I{row}"].font = _font(bold=True, color=CLR["red_neg"])
        else:
            ws[f"I{row}"].fill = _fill(bg)
            ws[f"I{row}"].font = _font()

    # Metric details below
    detail_row = 5 + len(peers) + 2
    ws[f"B{detail_row}"].value = "Detailed Metrics (for reference)"
    ws[f"B{detail_row}"].font  = _font(bold=True, size=11, color=CLR["navy"])

    detail_hdrs = {
        "B": "Company", "C": "Ticker",
        "D": "EV/EBITDA", "E": "P/E",
        "F": "Rev Growth", "G": "EBITDA Margin",
        "H": "Net Margin", "I": "EV/Revenue",
    }
    _hdr_row(ws, detail_row + 1, detail_hdrs, bg=CLR["blue_sub"])

    for i, p in enumerate(peers):
        r = detail_row + 2 + i
        bg = CLR["white"] if i % 2 == 0 else CLR["gray_row"]
        ws[f"B{r}"] = p.name;   ws[f"B{r}"].font = _font(); ws[f"B{r}"].fill = _fill(bg)
        ws[f"C{r}"] = p.ticker; ws[f"C{r}"].font = _font(); ws[f"C{r}"].fill = _fill(bg)

        for col, val, fmt in [
            ("D", p.ev_ebitda,    '0.0"x"'),
            ("E", p.pe_ratio,     '0.0"x"'),
            ("F", p.revenue_growth, "0.0%"),
            ("G", p.ebitda_margin,  "0.0%"),
            ("H", p.net_margin,     "0.0%"),
            ("I", p.ev_revenue,   '0.0"x"'),
        ]:
            c = ws[f"{col}{r}"]
            c.value  = val if not math.isnan(val) else "N/A"
            c.fill   = _fill(bg)
            c.font   = _font()
            c.alignment = _align("right")
            if isinstance(c.value, float):
                c.number_format = fmt


def build_football_field(wb, peers: List[CompanyMetrics]):
    """Football field chart data sheet."""
    ws = wb.create_sheet("Football Field")
    ws.sheet_view.showGridLines = False

    _set_col_widths(ws, {
        "A": 4, "B": 22, "C": 14, "D": 14, "E": 14,
        "F": 14, "G": 14, "H": 14,
    })

    ws.merge_cells("B2:H2")
    ws["B2"].value = "FOOTBALL FIELD VALUATION SUMMARY"
    ws["B2"].font  = _font(bold=True, size=14, color=CLR["white"])
    ws["B2"].fill  = _fill(CLR["navy"])
    ws["B2"].alignment = _align("center", "center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells("B3:H3")
    ws["B3"].value = "Valuation range based on 25th–75th percentile of peer multiples applied to median financials"
    ws["B3"].font  = _font(italic=True, size=9, color=CLR["white"])
    ws["B3"].fill  = _fill(CLR["blue_hdr"])
    ws["B3"].alignment = _align("center")

    # Compute statistics
    def pct(vals, p):
        clean = sorted(v for v in vals if not math.isnan(v))
        if not clean:
            return float("nan")
        idx = (len(clean) - 1) * p / 100
        lo, hi = int(idx), min(int(idx) + 1, len(clean) - 1)
        return clean[lo] + (clean[hi] - clean[lo]) * (idx - lo)

    metrics = {
        "EV/EBITDA": [p.ev_ebitda   for p in peers],
        "EV/Revenue":[p.ev_revenue  for p in peers],
        "P/E Ratio": [p.pe_ratio    for p in peers],
    }

    med_ebitda  = _safe([p.ebitda_ttm    for p in peers], statistics.median)
    med_revenue = _safe([p.revenue_ttm   for p in peers], statistics.median)
    med_ni      = _safe([p.net_income_ttm for p in peers], statistics.median)

    ff_hdr = {
        "B": "Methodology", "C": "Multiple Low\n(25th pctile)",
        "D": "Multiple High\n(75th pctile)",
        "E": "EV Low ($M)", "F": "EV High ($M)",
        "G": "Implied EV\nMidpoint ($M)", "H": "Notes",
    }
    _hdr_row(ws, 5, ff_hdr)
    for col in ff_hdr:
        ws[f"{col}5"].alignment = _align("center", "center", wrap=True)
    ws.row_dimensions[5].height = 30

    rows_data = [
        (
            "EV/EBITDA", metrics["EV/EBITDA"],
            f"Applied to median EBITDA of ${med_ebitda:,.0f}M"
        ),
        (
            "EV/Revenue", metrics["EV/Revenue"],
            f"Applied to median Revenue of ${med_revenue:,.0f}M"
        ),
        (
            "P/E → Market Cap", metrics["P/E Ratio"],
            f"Applied to median Net Income of ${med_ni:,.0f}M (≈ Mkt Cap)"
        ),
    ]

    for i, (label, vals, note) in enumerate(rows_data):
        row = 6 + i
        bg  = CLR["white"] if i % 2 == 0 else CLR["gray_row"]

        lo_mult = pct(vals, 25)
        hi_mult = pct(vals, 75)

        if label == "EV/EBITDA":
            base = med_ebitda
        elif label == "EV/Revenue":
            base = med_revenue
        else:
            base = med_ni

        ev_lo  = lo_mult * base if not math.isnan(lo_mult) else float("nan")
        ev_hi  = hi_mult * base if not math.isnan(hi_mult) else float("nan")
        ev_mid = (ev_lo + ev_hi) / 2

        row_vals = [
            ("B", label,  None),
            ("C", lo_mult, '0.0"x"'),
            ("D", hi_mult, '0.0"x"'),
            ("E", ev_lo,  "#,##0"),
            ("F", ev_hi,  "#,##0"),
            ("G", ev_mid, "#,##0"),
            ("H", note,   None),
        ]
        for col, val, fmt in row_vals:
            c = ws[f"{col}{row}"]
            c.value = val if (isinstance(val, str) or not math.isnan(val)) else "N/A"
            c.fill  = _fill(bg)
            c.font  = _font(bold=(col == "B"))
            c.alignment = _align("left" if col in ("B", "H") else "right", "center")
            if fmt and isinstance(c.value, float):
                c.number_format = fmt

    # Grand summary range
    ev_lows  = []
    ev_highs = []
    for label, vals, _ in rows_data:
        lo_mult = pct(vals, 25)
        hi_mult = pct(vals, 75)
        base = med_ebitda if label == "EV/EBITDA" else (med_revenue if label == "EV/Revenue" else med_ni)
        if not math.isnan(lo_mult):
            ev_lows.append(lo_mult * base)
            ev_highs.append(hi_mult * base)

    summary_row = 10
    ws.merge_cells(f"B{summary_row}:D{summary_row}")
    ws[f"B{summary_row}"].value = "COMPOSITE VALUATION RANGE"
    ws[f"B{summary_row}"].font  = _font(bold=True, size=11, color=CLR["white"])
    ws[f"B{summary_row}"].fill  = _fill(CLR["navy"])
    ws[f"B{summary_row}"].alignment = _align("center")

    if ev_lows:
        ws[f"E{summary_row}"].value = min(ev_lows)
        ws[f"F{summary_row}"].value = max(ev_highs)
        ws[f"G{summary_row}"].value = (min(ev_lows) + max(ev_highs)) / 2
        for col in "EFG":
            ws[f"{col}{summary_row}"].number_format = "#,##0"
            ws[f"{col}{summary_row}"].font  = _font(bold=True, color=CLR["white"])
            ws[f"{col}{summary_row}"].fill  = _fill(CLR["gold"])
            ws[f"{col}{summary_row}"].alignment = _align("right")

    # Build embedded bar chart data for the chart builder
    ws[f"B{summary_row+2}"].value = "Chart Data (used by Football Field chart)"
    ws[f"B{summary_row+2}"].font  = _font(bold=True, color=CLR["navy"])

    chart_hdr = {"B": "Methodology", "C": "Low ($M)", "D": "Width ($M)", "E": "High ($M)"}
    _hdr_row(ws, summary_row + 3, chart_hdr, bg=CLR["blue_sub"])

    for i, (label, vals, _) in enumerate(rows_data):
        r = summary_row + 4 + i
        lo_m  = pct(vals, 25)
        hi_m  = pct(vals, 75)
        base  = med_ebitda if label == "EV/EBITDA" else (med_revenue if label == "EV/Revenue" else med_ni)
        ev_lo = lo_m * base if not math.isnan(lo_m) else 0
        ev_hi = hi_m * base if not math.isnan(hi_m) else 0
        ws[f"B{r}"].value = label
        ws[f"C{r}"].value = ev_lo;        ws[f"C{r}"].number_format = "#,##0"
        ws[f"D{r}"].value = ev_hi - ev_lo; ws[f"D{r}"].number_format = "#,##0"
        ws[f"E{r}"].value = ev_hi;        ws[f"E{r}"].number_format = "#,##0"
        for col in "BCDE":
            ws[f"{col}{r}"].font = _font()

    return ws


def build_investment_rec(wb, peers: List[CompanyMetrics]):
    ws = wb.create_sheet("Investment Rec")
    ws.sheet_view.showGridLines = False
    _set_col_widths(ws, {
        "A": 3, "B": 26, "C": 11, "D": 14, "E": 14,
        "F": 14, "G": 14, "H": 20,
    })

    ws.merge_cells("B2:H2")
    ws["B2"].value = "INVESTMENT RECOMMENDATION SUMMARY"
    ws["B2"].font  = _font(bold=True, size=14, color=CLR["white"])
    ws["B2"].fill  = _fill(CLR["navy"])
    ws["B2"].alignment = _align("center", "center")
    ws.row_dimensions[2].height = 24

    ws.merge_cells("B3:H3")
    ws["B3"].value = (
        "Based on valuation multiples vs. peer medians and fundamental momentum. "
        "Not investment advice — for analytical purposes only."
    )
    ws["B3"].font  = _font(italic=True, size=9, color=CLR["white"])
    ws["B3"].fill  = _fill(CLR["blue_hdr"])
    ws["B3"].alignment = _align("center", wrap=True)
    ws.row_dimensions[3].height = 20

    ev_ebitdas = [p.ev_ebitda for p in peers if not math.isnan(p.ev_ebitda)]
    pes        = [p.pe_ratio  for p in peers if not math.isnan(p.pe_ratio)]
    rev_grows  = [p.revenue_growth for p in peers if not math.isnan(p.revenue_growth)]

    med_ev = _safe(ev_ebitdas, statistics.median)
    med_pe = _safe(pes,        statistics.median)
    med_rg = _safe(rev_grows,  statistics.mean)

    hdrs = {
        "B": "Company", "C": "Ticker",
        "D": "EV/EBITDA vs Median", "E": "P/E vs Median",
        "F": "Rev Growth vs Avg", "G": "Recommendation", "H": "Rationale",
    }
    _hdr_row(ws, 5, hdrs)

    COLORS = {
        "Strong Buy":     CLR["green_pos"],
        "Buy":            "375623",
        "Hold / Neutral": "7F6000",
        "Avoid":          CLR["red_neg"],
    }
    BG_COLORS = {
        "Strong Buy":     "C6EFCE",
        "Buy":            CLR["green_bg"],
        "Hold / Neutral": CLR["yellow_bg"],
        "Avoid":          CLR["red_bg"],
    }

    for i, p in enumerate(peers):
        row = 6 + i
        bg  = CLR["white"] if i % 2 == 0 else CLR["gray_row"]

        ev_vs = ((p.ev_ebitda - med_ev) / med_ev) if not math.isnan(p.ev_ebitda) and med_ev else float("nan")
        pe_vs = ((p.pe_ratio  - med_pe) / med_pe)  if not math.isnan(p.pe_ratio)  and med_pe else float("nan")
        rg_vs = ((p.revenue_growth - med_rg) / abs(med_rg)) if not math.isnan(p.revenue_growth) and med_rg else float("nan")

        # Score: cheaper multiple (-) and stronger growth (+) = buy signal
        score = 0
        if not math.isnan(ev_vs): score -= ev_vs * 2   # cheap EV is good
        if not math.isnan(pe_vs): score -= pe_vs        # cheap P/E is good
        if not math.isnan(rg_vs): score += rg_vs * 1.5 # higher growth is good

        if score > 0.30:
            rec = "Strong Buy"
        elif score > 0.05:
            rec = "Buy"
        elif score > -0.15:
            rec = "Hold / Neutral"
        else:
            rec = "Avoid"

        rationale_parts = []
        if not math.isnan(ev_vs):
            dir_ = "below" if ev_vs < 0 else "above"
            rationale_parts.append(f"EV/EBITDA {abs(ev_vs)*100:.0f}% {dir_} median")
        if not math.isnan(rg_vs):
            dir_ = "above" if rg_vs > 0 else "below"
            rationale_parts.append(f"Rev growth {abs(rg_vs)*100:.0f}% {dir_} avg")
        rationale = "; ".join(rationale_parts) if rationale_parts else "Insufficient data"

        row_data = [
            ("B", p.name,   None, "left"),
            ("C", p.ticker, None, "center"),
            ("D", ev_vs,    "0.0%;(0.0%);-", "right"),
            ("E", pe_vs,    "0.0%;(0.0%);-", "right"),
            ("F", rg_vs,    "0.0%;(0.0%);-", "right"),
        ]
        for col, val, fmt, align in row_data:
            c = ws[f"{col}{row}"]
            c.value = val if (isinstance(val, str) or not math.isnan(val)) else "N/A"
            c.fill  = _fill(bg)
            c.font  = _font()
            c.alignment = _align(align)
            if fmt and isinstance(c.value, float):
                c.number_format = fmt
                if c.value < 0:
                    c.font = _font(color="C00000")
                elif c.value > 0.1:
                    c.font = _font(color=CLR["green_pos"])

        # Recommendation cell
        ws[f"G{row}"].value     = rec
        ws[f"G{row}"].font      = _font(bold=True, color=COLORS[rec])
        ws[f"G{row}"].fill      = _fill(BG_COLORS[rec])
        ws[f"G{row}"].alignment = _align("center")

        ws[f"H{row}"].value     = rationale
        ws[f"H{row}"].font      = _font(size=9)
        ws[f"H{row}"].fill      = _fill(bg)
        ws[f"H{row}"].alignment = _align("left", "center", wrap=True)
        ws.row_dimensions[row].height = 24

    # Legend
    leg_row = 6 + len(peers) + 2
    ws[f"B{leg_row}"].value = "Recommendation Framework"
    ws[f"B{leg_row}"].font  = _font(bold=True, size=11, color=CLR["navy"])

    legends = [
        ("Strong Buy", "Multiples significantly below median + strong growth momentum"),
        ("Buy",        "Attractive valuation + reasonable growth"),
        ("Hold / Neutral", "In-line with peers on key metrics"),
        ("Avoid",      "Expensive valuation + weak/declining growth"),
    ]
    for j, (lbl, desc) in enumerate(legends):
        r = leg_row + 1 + j
        ws[f"B{r}"].value = lbl
        ws[f"B{r}"].font  = _font(bold=True, color=COLORS[lbl])
        ws[f"B{r}"].fill  = _fill(BG_COLORS[lbl])
        ws[f"B{r}"].alignment = _align("center")
        ws[f"C{r}"].value = desc
        ws[f"C{r}"].font  = _font(italic=True)
        ws.merge_cells(f"C{r}:H{r}")


def generate_excel(peers: List[CompanyMetrics], output_path: str):
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    build_cover(wb, peers, target=None)
    build_valuation_table(wb, peers)
    build_peer_ranking(wb, peers)
    build_football_field(wb, peers)
    build_investment_rec(wb, peers)

    wb.save(output_path)
    print(f"  ✅ Excel report saved → {output_path}")
    return output_path
