"""
M&A Comparable Company Analysis - Chart Generator
Creates publication-quality matplotlib charts:
  • Football field chart
  • Peer multiples bar chart
  • EBITDA margin vs Revenue growth scatter
  • Valuation heatmap
"""

import math
import statistics
from pathlib import Path
from typing import List

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.ticker as mticker
import numpy as np

from src.data_engine import CompanyMetrics


# ── Colour palette (dark finance theme) ───────────────────────────────────────
PALETTE = {
    "bg":        "#0D1B2A",
    "panel":     "#1B2A4A",
    "grid":      "#2E4F8C",
    "gold":      "#C8A94A",
    "blue1":     "#4472C4",
    "blue2":     "#70A0D4",
    "green":     "#70AD47",
    "red":       "#FF5252",
    "text":      "#E8EDF2",
    "subtext":   "#8BA3C7",
    "bar_main":  "#4472C4",
    "bar_range": "#C8A94A",
}

def _style_axis(ax, title="", xlabel="", ylabel=""):
    ax.set_facecolor(PALETTE["panel"])
    ax.tick_params(colors=PALETTE["text"], labelsize=8)
    ax.xaxis.label.set_color(PALETTE["text"])
    ax.yaxis.label.set_color(PALETTE["text"])
    for spine in ax.spines.values():
        spine.set_color(PALETTE["grid"])
    ax.grid(axis="both", color=PALETTE["grid"], alpha=0.4, linewidth=0.6)
    ax.set_axisbelow(True)
    if title:
        ax.set_title(title, color=PALETTE["gold"], fontsize=10, fontweight="bold", pad=8)
    if xlabel:
        ax.set_xlabel(xlabel, color=PALETTE["subtext"], fontsize=9)
    if ylabel:
        ax.set_ylabel(ylabel, color=PALETTE["subtext"], fontsize=9)


def _safe_median(vals):
    clean = [v for v in vals if not math.isnan(v)]
    return statistics.median(clean) if clean else float("nan")

def _pct(vals, p):
    clean = sorted(v for v in vals if not math.isnan(v))
    if not clean:
        return float("nan")
    idx = (len(clean) - 1) * p / 100
    lo, hi = int(idx), min(int(idx) + 1, len(clean) - 1)
    return clean[lo] + (clean[hi] - clean[lo]) * (idx - lo)


# ── Chart 1: Football Field ────────────────────────────────────────────────────
def chart_football_field(peers: List[CompanyMetrics], out_path: str):
    med_ebitda  = _safe_median([p.ebitda_ttm     for p in peers])
    med_revenue = _safe_median([p.revenue_ttm    for p in peers])
    med_ni      = _safe_median([p.net_income_ttm for p in peers])

    methods = [
        ("EV/EBITDA",   [p.ev_ebitda  for p in peers], med_ebitda),
        ("EV/Revenue",  [p.ev_revenue for p in peers], med_revenue),
        ("P/E (→Mkt Cap)", [p.pe_ratio for p in peers], med_ni),
    ]

    bars = []  # (label, lo, hi, mid)
    for label, vals, base in methods:
        lo  = _pct(vals, 25) * base
        hi  = _pct(vals, 75) * base
        mid = (lo + hi) / 2
        bars.append((label, lo, hi, mid))

    fig, ax = plt.subplots(figsize=(11, 4.5))
    fig.patch.set_facecolor(PALETTE["bg"])
    _style_axis(ax, "Football Field — Implied Enterprise Value Range ($M)",
                xlabel="Enterprise Value ($M)")

    y_positions = range(len(bars))
    bar_h = 0.45

    for i, (label, lo, hi, mid) in enumerate(bars):
        width = hi - lo
        # bar stub (invisible — used for x offset)
        ax.barh(i, lo, height=bar_h, color="none")
        # range bar
        ax.barh(i, width, left=lo, height=bar_h, color=PALETTE["bar_range"],
                alpha=0.85, edgecolor=PALETTE["gold"], linewidth=1.2)
        # midpoint line
        ax.axvline(mid, color=PALETTE["blue1"], linewidth=1.2, alpha=0.6, linestyle="--")
        # labels
        ax.text(lo - width * 0.01, i, f"${lo:,.0f}M",
                ha="right", va="center", color=PALETTE["text"], fontsize=7.5)
        ax.text(hi + width * 0.01, i, f"${hi:,.0f}M",
                ha="left",  va="center", color=PALETTE["text"], fontsize=7.5)
        ax.text(mid, i + bar_h / 2 + 0.05, f"Mid: ${mid:,.0f}M",
                ha="center", va="bottom", color=PALETTE["gold"], fontsize=7, fontweight="bold")

    ax.set_yticks(list(y_positions))
    ax.set_yticklabels([b[0] for b in bars], color=PALETTE["text"], fontsize=9)
    ax.xaxis.set_major_formatter(mticker.FuncFormatter(lambda x, _: f"${x/1000:,.0f}K" if x < 1e6 else f"${x/1e6:,.1f}T"))

    # overall range
    all_lo = min(b[1] for b in bars)
    all_hi = max(b[2] for b in bars)
    ax.axvspan(all_lo, all_hi, alpha=0.06, color=PALETTE["gold"])

    fig.tight_layout(pad=1.5)
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor=PALETTE["bg"])
    plt.close(fig)
    print(f"  📊 Football field chart → {out_path}")


# ── Chart 2: Peer Multiples Comparison ────────────────────────────────────────
def chart_peer_multiples(peers: List[CompanyMetrics], out_path: str):
    tickers = [p.ticker for p in peers]
    ev_ebitdas = [p.ev_ebitda  if not math.isnan(p.ev_ebitda)  else 0 for p in peers]
    pe_ratios  = [p.pe_ratio   if not math.isnan(p.pe_ratio)   else 0 for p in peers]
    ev_revs    = [p.ev_revenue if not math.isnan(p.ev_revenue) else 0 for p in peers]

    x    = np.arange(len(tickers))
    w    = 0.28

    fig, axes = plt.subplots(1, 3, figsize=(14, 5))
    fig.patch.set_facecolor(PALETTE["bg"])
    fig.suptitle("Peer Group Valuation Multiples Comparison",
                 color=PALETTE["gold"], fontsize=13, fontweight="bold", y=1.01)

    datasets = [
        (axes[0], ev_ebitdas, "EV/EBITDA (x)", PALETTE["blue1"]),
        (axes[1], pe_ratios,  "P/E Ratio (x)",  PALETTE["green"]),
        (axes[2], ev_revs,    "EV/Revenue (x)", PALETTE["bar_range"]),
    ]

    for ax, vals, ylabel, color in datasets:
        _style_axis(ax, ylabel=ylabel)
        bars = ax.bar(tickers, vals, color=color, edgecolor=PALETTE["bg"],
                      linewidth=0.8, alpha=0.9, width=0.6)
        # median line
        med = _safe_median(vals)
        if not math.isnan(med):
            ax.axhline(med, color=PALETTE["gold"], linewidth=1.5, linestyle="--", label=f"Median: {med:.1f}x")
            ax.legend(fontsize=7, labelcolor=PALETTE["gold"],
                      facecolor=PALETTE["panel"], edgecolor=PALETTE["grid"])
        ax.set_xticks(range(len(tickers)))
        ax.set_xticklabels(tickers, rotation=40, ha="right", fontsize=7.5)
        # value labels
        for bar, v in zip(bars, vals):
            if v > 0:
                ax.text(bar.get_x() + bar.get_width()/2, bar.get_height() + 0.3,
                        f"{v:.1f}x", ha="center", va="bottom",
                        color=PALETTE["text"], fontsize=6.5)

    fig.tight_layout(pad=1.5)
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor=PALETTE["bg"])
    plt.close(fig)
    print(f"  📊 Peer multiples chart → {out_path}")


# ── Chart 3: Growth vs Margin Scatter ─────────────────────────────────────────
def chart_growth_margin_scatter(peers: List[CompanyMetrics], out_path: str):
    valid = [p for p in peers
             if not math.isnan(p.revenue_growth) and not math.isnan(p.ebitda_margin)]
    if not valid:
        return

    fig, ax = plt.subplots(figsize=(9, 6))
    fig.patch.set_facecolor(PALETTE["bg"])
    _style_axis(ax, "Growth vs. Profitability — Peer Positioning",
                xlabel="Revenue Growth (YoY %)", ylabel="EBITDA Margin (%)")

    # quadrant lines
    med_growth = _safe_median([p.revenue_growth for p in valid])
    med_margin = _safe_median([p.ebitda_margin  for p in valid])
    ax.axvline(med_growth, color=PALETTE["grid"], linewidth=1, linestyle=":")
    ax.axhline(med_margin, color=PALETTE["grid"], linewidth=1, linestyle=":")

    # quadrant labels
    for x_off, y_off, label, alpha in [
        (0.98, 0.98, "High Growth\nHigh Margin", 0.6),
        (0.02, 0.98, "Low Growth\nHigh Margin",  0.4),
        (0.98, 0.02, "High Growth\nLow Margin",  0.4),
        (0.02, 0.02, "Low Growth\nLow Margin",   0.3),
    ]:
        ax.text(x_off, y_off, label, transform=ax.transAxes,
                ha="right" if x_off > 0.5 else "left",
                va="top"   if y_off > 0.5 else "bottom",
                color=PALETTE["subtext"], fontsize=8, alpha=alpha,
                style="italic")

    # bubble size proportional to EV
    evs = [p.enterprise_value for p in valid]
    max_ev = max(evs) if evs else 1
    sizes = [max(80, (e / max_ev) * 1200) for e in evs]

    scatter = ax.scatter(
        [p.revenue_growth for p in valid],
        [p.ebitda_margin  for p in valid],
        s=sizes, alpha=0.8,
        c=[p.enterprise_value for p in valid],
        cmap="coolwarm", edgecolors=PALETTE["gold"], linewidths=0.8,
    )

    # labels
    for p in valid:
        ax.annotate(p.ticker,
                    xy=(p.revenue_growth, p.ebitda_margin),
                    xytext=(5, 4), textcoords="offset points",
                    color=PALETTE["text"], fontsize=7.5, fontweight="bold")

    ax.xaxis.set_major_formatter(mticker.PercentFormatter(xmax=1, decimals=0))
    ax.yaxis.set_major_formatter(mticker.PercentFormatter(xmax=1, decimals=0))

    cbar = fig.colorbar(scatter, ax=ax, pad=0.01)
    cbar.set_label("Enterprise Value ($M)", color=PALETTE["subtext"], fontsize=8)
    cbar.ax.yaxis.set_tick_params(color=PALETTE["text"])
    plt.setp(cbar.ax.yaxis.get_ticklabels(), color=PALETTE["text"], fontsize=7)

    ax.text(0.5, -0.13, "Bubble size ∝ Enterprise Value",
            transform=ax.transAxes, ha="center", fontsize=7.5,
            color=PALETTE["subtext"])

    fig.tight_layout(pad=1.5)
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor=PALETTE["bg"])
    plt.close(fig)
    print(f"  📊 Growth vs margin scatter → {out_path}")


# ── Chart 4: Valuation Heatmap ────────────────────────────────────────────────
def chart_valuation_heatmap(peers: List[CompanyMetrics], out_path: str):
    metrics = {
        "EV/EBITDA":     [p.ev_ebitda      for p in peers],
        "P/E Ratio":     [p.pe_ratio        for p in peers],
        "EV/Revenue":    [p.ev_revenue      for p in peers],
        "EBITDA Margin": [p.ebitda_margin   for p in peers],
        "Rev Growth":    [p.revenue_growth  for p in peers],
        "Net Margin":    [p.net_margin      for p in peers],
    }
    tickers = [p.ticker for p in peers]
    n_metrics = len(metrics)
    n_peers   = len(peers)

    # z-score normalise; for valuation metrics invert (lower is better)
    invert = {"EV/EBITDA", "P/E Ratio", "EV/Revenue"}
    matrix = []
    for metric, vals in metrics.items():
        clean = [v if not math.isnan(v) else 0 for v in vals]
        mu  = statistics.mean(clean) if clean else 0
        std = (statistics.stdev(clean) if len(clean) > 1 else 1) or 1
        z = [(v - mu) / std for v in clean]
        if metric in invert:
            z = [-zi for zi in z]
        matrix.append(z)

    data = np.array(matrix)   # (metrics × peers)

    fig, ax = plt.subplots(figsize=(max(8, n_peers * 0.9), 5))
    fig.patch.set_facecolor(PALETTE["bg"])
    _style_axis(ax, "Valuation Heatmap — Z-Score vs Peers (Green = Better)")

    im = ax.imshow(data, cmap="RdYlGn", aspect="auto", vmin=-2, vmax=2)

    ax.set_xticks(range(n_peers))
    ax.set_xticklabels(tickers, fontsize=8, color=PALETTE["text"], rotation=35, ha="right")
    ax.set_yticks(range(n_metrics))
    ax.set_yticklabels(list(metrics.keys()), fontsize=9, color=PALETTE["text"])

    for i in range(n_metrics):
        for j in range(n_peers):
            raw_val = list(metrics.values())[i][j]
            txt = f"{raw_val:.1f}x" if list(metrics.keys())[i] in ("EV/EBITDA", "P/E Ratio", "EV/Revenue") else f"{raw_val*100:.1f}%"
            if math.isnan(raw_val):
                txt = "N/A"
            ax.text(j, i, txt, ha="center", va="center",
                    color="black" if abs(data[i][j]) < 1 else "white",
                    fontsize=7, fontweight="bold")

    cbar = fig.colorbar(im, ax=ax, shrink=0.8, pad=0.02)
    cbar.set_label("Z-Score (relative attractiveness)", color=PALETTE["subtext"], fontsize=7)
    plt.setp(cbar.ax.yaxis.get_ticklabels(), color=PALETTE["text"], fontsize=7)

    fig.tight_layout(pad=1.5)
    fig.savefig(out_path, dpi=150, bbox_inches="tight", facecolor=PALETTE["bg"])
    plt.close(fig)
    print(f"  📊 Valuation heatmap → {out_path}")


def generate_all_charts(peers: List[CompanyMetrics], charts_dir: str) -> List[str]:
    Path(charts_dir).mkdir(parents=True, exist_ok=True)
    paths = []
    for fn, name in [
        (lambda p, o: chart_football_field(p, o),       "football_field.png"),
        (lambda p, o: chart_peer_multiples(p, o),       "peer_multiples.png"),
        (lambda p, o: chart_growth_margin_scatter(p, o),"growth_margin_scatter.png"),
        (lambda p, o: chart_valuation_heatmap(p, o),    "valuation_heatmap.png"),
    ]:
        path = str(Path(charts_dir) / name)
        fn(peers, path)
        paths.append(path)
    return paths
