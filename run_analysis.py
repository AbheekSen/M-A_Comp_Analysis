#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════════════════════════╗
║        M&A Comparable Company Analysis Tool                     ║
║        © 2025 — For analytical purposes only                    ║
╚══════════════════════════════════════════════════════════════════╝

Usage:
    python run_analysis.py                          # interactive mode
    python run_analysis.py MSFT GOOGL META AMZN    # direct tickers
    python run_analysis.py --sector tech            # preset peer group

Available preset sectors:
    tech, healthcare, financials, consumer, all
"""

import sys
import os
import shutil
import datetime
from pathlib import Path

# Ensure src/ is importable
sys.path.insert(0, str(Path(__file__).parent))

from src.data_engine import fetch_peer_group, AVAILABLE_TICKERS
from src.excel_builder import generate_excel
from src.chart_builder import generate_all_charts


# ── Preset peer groups ─────────────────────────────────────────────────────────
PRESETS = {
    "tech":       ["MSFT", "GOOGL", "META", "AMZN", "AAPL", "NVDA", "CRM", "ORCL"],
    "healthcare": ["JNJ", "UNH", "PFE"],
    "financials": ["JPM", "GS"],
    "consumer":   ["WMT", "TSLA"],
    "all":        AVAILABLE_TICKERS,
}

BANNER = """
╔══════════════════════════════════════════════════════════════════╗
║     M&A COMPARABLE COMPANY ANALYSIS TOOL                        ║
║     Pulls financial data → Computes multiples → Generates       ║
║     valuation tables, football fields & recommendations         ║
╚══════════════════════════════════════════════════════════════════╝
"""

def pick_tickers() -> list[str]:
    print(BANNER)
    print("Available tickers:", ", ".join(AVAILABLE_TICKERS))
    print()
    print("Preset groups:  --sector tech | healthcare | financials | consumer | all")
    print()
    raw = input("Enter tickers (space-separated) or press Enter for 'tech' preset: ").strip()
    if not raw:
        return PRESETS["tech"]
    return [t.upper() for t in raw.split()]


def print_summary_table(peers):
    import math
    hdr  = f"{'Company':<24} {'Ticker':<8} {'EV/EBITDA':>10} {'P/E':>8} {'EV/Rev':>8} {'EBITDA%':>9} {'RevGrowth':>10}"
    sep  = "─" * len(hdr)
    print("\n" + sep)
    print(hdr)
    print(sep)
    for p in sorted(peers, key=lambda x: x.ticker):
        ev_e  = f"{p.ev_ebitda:.1f}x"    if not math.isnan(p.ev_ebitda)     else "N/A"
        pe    = f"{p.pe_ratio:.1f}x"     if not math.isnan(p.pe_ratio)      else "N/A"
        ev_r  = f"{p.ev_revenue:.1f}x"   if not math.isnan(p.ev_revenue)    else "N/A"
        em    = f"{p.ebitda_margin*100:.1f}%" if not math.isnan(p.ebitda_margin) else "N/A"
        rg    = f"{p.revenue_growth*100:+.1f}%" if not math.isnan(p.revenue_growth) else "N/A"
        src   = "⚡" if "live" in p.data_source else "📦"
        print(f"{src} {p.name:<22} {p.ticker:<8} {ev_e:>10} {pe:>8} {ev_r:>8} {em:>9} {rg:>10}")
    print(sep)


def main():
    # Parse args
    args = sys.argv[1:]
    tickers = []

    if "--sector" in args:
        idx = args.index("--sector")
        sector = args[idx + 1].lower() if idx + 1 < len(args) else "tech"
        tickers = PRESETS.get(sector, PRESETS["tech"])
        print(f"\n🔍 Using preset: {sector} ({len(tickers)} tickers)")
    elif args:
        tickers = [a.upper() for a in args if not a.startswith("-")]
    else:
        tickers = pick_tickers()

    if not tickers:
        tickers = PRESETS["tech"]

    print(f"\n📡 Fetching data for: {', '.join(tickers)}")
    peers = fetch_peer_group(tickers)

    if not peers:
        print("❌ No valid data found. Check ticker symbols.")
        sys.exit(1)

    print(f"\n✅ Loaded {len(peers)} companies")
    print_summary_table(peers)

    # Output directories
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out_dir    = Path("output") / f"analysis_{timestamp}"
    charts_dir = out_dir / "charts"
    out_dir.mkdir(parents=True, exist_ok=True)

    # Excel report
    print("\n📊 Building Excel report…")
    excel_path = str(out_dir / "MA_Comps_Analysis.xlsx")
    generate_excel(peers, excel_path)

    # Charts
    print("\n🎨 Generating charts…")
    chart_paths = generate_all_charts(peers, str(charts_dir))

    # Summary
    print(f"""
╔══════════════════════════════════════════════════════╗
║  ✅  Analysis Complete!                              ║
╠══════════════════════════════════════════════════════╣
║  📁  Output folder : {str(out_dir):<30}║
║  📊  Excel report  : MA_Comps_Analysis.xlsx          ║
║  🖼   Charts        : {len(chart_paths)} PNG files in charts/           ║
╚══════════════════════════════════════════════════════╝
""")
    return str(out_dir)


if __name__ == "__main__":
    main()
