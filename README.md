# M&A Comparable Company Analysis Tool

A professional-grade Python tool for M&A / investment banking comparable company analysis.  
Pulls financial data automatically, computes valuation multiples, and generates polished Excel reports and charts.

---

## Features

| Category | What's Included |
|---|---|
| **Data** | Auto-fetches live data via `yfinance`; falls back to curated Q1 2025 dataset (15 companies) |
| **Multiples** | EV/EBITDA, P/E, EV/Revenue, EBITDA Margin, Revenue Growth, Net Margin |
| **Excel** | 5-tab workbook: Cover, Valuation Table, Peer Ranking, Football Field, Investment Rec |
| **Charts** | Football field, peer multiples comparison, growth vs margin scatter, valuation heatmap |
| **Recommendations** | Algorithmic Strong Buy / Buy / Hold / Avoid based on peer-relative multiples |

---

## Quick Start

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Run interactively
```bash
python run_analysis.py
```

### 3. Pass tickers directly
```bash
python run_analysis.py MSFT GOOGL META AMZN NVDA
```

### 4. Use a preset sector group
```bash
python run_analysis.py --sector tech
python run_analysis.py --sector healthcare
python run_analysis.py --sector financials
python run_analysis.py --sector all
```

---

## Available Tickers (Curated Dataset)

| Ticker | Company | Sector |
|---|---|---|
| AAPL | Apple Inc. | Technology |
| AMZN | Amazon.com Inc. | Technology |
| CRM | Salesforce Inc. | Technology |
| GS | Goldman Sachs Group | Financials |
| GOOGL | Alphabet Inc. | Technology |
| JNJ | Johnson & Johnson | Healthcare |
| JPM | JPMorgan Chase & Co. | Financials |
| META | Meta Platforms Inc. | Technology |
| MSFT | Microsoft Corporation | Technology |
| NVDA | NVIDIA Corporation | Technology |
| ORCL | Oracle Corporation | Technology |
| PFE | Pfizer Inc. | Healthcare |
| TSLA | Tesla Inc. | Consumer Discretionary |
| UNH | UnitedHealth Group | Healthcare |
| WMT | Walmart Inc. | Consumer Staples |

**Any valid Yahoo Finance ticker** can also be passed when `yfinance` is installed.

---

## Output Structure

```
output/
└── analysis_YYYYMMDD_HHMMSS/
    ├── MA_Comps_Analysis.xlsx          ← 5-tab Excel workbook
    └── charts/
        ├── football_field.png          ← EV range by methodology
        ├── peer_multiples.png          ← EV/EBITDA, P/E, EV/Revenue bars
        ├── growth_margin_scatter.png   ← Revenue growth vs EBITDA margin
        └── valuation_heatmap.png       ← Z-score heatmap across all metrics
```

---

## Excel Workbook Tabs

### 1. Cover
Executive summary — peer count, median multiples, contents index.

### 2. Valuation Table
Full comps table with:
- Market Cap, EV, Revenue, EBITDA (in $M)
- EV/EBITDA, EV/Revenue, P/E multiples
- Color-coded above/below median (green = cheaper, red = richer)
- Min / Median / Mean / Max statistics rows

### 3. Peer Ranking
Scorecard ranking each company on all four key metrics:
- EV/EBITDA rank (lower multiple = better)
- P/E rank
- Revenue Growth rank (higher = better)
- EBITDA Margin rank
- Composite score and overall rank
- Green / Yellow / Red conditional formatting

### 4. Football Field
Valuation range table (25th–75th percentile multiples applied to median financials):
- EV/EBITDA methodology
- EV/Revenue methodology
- P/E → Market Cap methodology
- Composite implied EV range

### 5. Investment Rec
Algorithmic buy/sell recommendation:
- Each company vs. peer median on EV/EBITDA, P/E, Revenue Growth
- **Strong Buy** / **Buy** / **Hold** / **Avoid** label with rationale
- Color-coded recommendation cells

---

## Color Coding (Excel)

| Color | Meaning |
|---|---|
| 🟢 Green | Above median / attractive / top-ranked |
| 🟡 Yellow | In-line with peers |
| 🔴 Red | Below median / expensive / bottom-ranked |
| 🔵 Blue text | Hardcoded inputs |
| ⚫ Black text | Formulas |

---

## Data Sources

- **Live (preferred):** Yahoo Finance via `yfinance` library (TTM financials, real-time prices)
- **Fallback:** Curated dataset as of Q1 2025 from public filings and market data

> ⚠️ **Disclaimer:** This tool is for educational and analytical purposes only. It does not constitute investment advice. Always verify financial data independently.

---

## Architecture

```
ma_comps_tool/
├── run_analysis.py          ← Main entry point (CLI)
├── requirements.txt
├── README.md
└── src/
    ├── __init__.py
    ├── data_engine.py       ← Data fetching (yfinance + fallback)
    ├── excel_builder.py     ← 5-tab Excel workbook generator
    └── chart_builder.py     ← 4 matplotlib charts
```
