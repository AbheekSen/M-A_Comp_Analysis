"""
M&A Comparable Company Analysis - Data Engine
Pulls financial data via yfinance (live) with curated fallback dataset.
"""

import json
import datetime
from dataclasses import dataclass, field
from typing import Optional

try:
    import yfinance as yf
    YFINANCE_AVAILABLE = True
except ImportError:
    YFINANCE_AVAILABLE = False


# ── Curated fallback dataset (as of Q1 2025) ─────────────────────────────────
FALLBACK_DATA = {
    # Tech sector
    "MSFT": {
        "name": "Microsoft Corporation", "sector": "Technology", "ticker": "MSFT",
        "market_cap": 3_100_000,   # $M
        "enterprise_value": 3_130_000,
        "revenue_ttm": 245_122,
        "revenue_1y_ago": 211_915,
        "ebitda_ttm": 126_049,
        "net_income_ttm": 88_136,
        "price": 415.32,
        "shares_outstanding": 7_432,  # M shares
        "total_debt": 89_000,
        "cash": 59_000,
    },
    "GOOGL": {
        "name": "Alphabet Inc.", "sector": "Technology", "ticker": "GOOGL",
        "market_cap": 2_050_000,
        "enterprise_value": 1_980_000,
        "revenue_ttm": 350_018,
        "revenue_1y_ago": 307_394,
        "ebitda_ttm": 115_500,
        "net_income_ttm": 94_300,
        "price": 165.40,
        "shares_outstanding": 12_400,
        "total_debt": 28_000,
        "cash": 108_000,
    },
    "META": {
        "name": "Meta Platforms Inc.", "sector": "Technology", "ticker": "META",
        "market_cap": 1_420_000,
        "enterprise_value": 1_390_000,
        "revenue_ttm": 164_501,
        "revenue_1y_ago": 134_902,
        "ebitda_ttm": 73_490,
        "net_income_ttm": 56_460,
        "price": 558.25,
        "shares_outstanding": 2_544,
        "total_debt": 38_800,
        "cash": 68_300,
    },
    "AMZN": {
        "name": "Amazon.com Inc.", "sector": "Technology", "ticker": "AMZN",
        "market_cap": 2_250_000,
        "enterprise_value": 2_340_000,
        "revenue_ttm": 637_959,
        "revenue_1y_ago": 574_785,
        "ebitda_ttm": 133_420,
        "net_income_ttm": 59_248,
        "price": 215.86,
        "shares_outstanding": 10_422,
        "total_debt": 157_000,
        "cash": 67_000,
    },
    "AAPL": {
        "name": "Apple Inc.", "sector": "Technology", "ticker": "AAPL",
        "market_cap": 3_450_000,
        "enterprise_value": 3_530_000,
        "revenue_ttm": 395_760,
        "revenue_1y_ago": 383_285,
        "ebitda_ttm": 130_900,
        "net_income_ttm": 97_150,
        "price": 225.00,
        "shares_outstanding": 15_334,
        "total_debt": 105_000,
        "cash": 25_000,
    },
    # Healthcare
    "JNJ": {
        "name": "Johnson & Johnson", "sector": "Healthcare", "ticker": "JNJ",
        "market_cap": 390_000,
        "enterprise_value": 415_000,
        "revenue_ttm": 88_820,
        "revenue_1y_ago": 85_159,
        "ebitda_ttm": 27_100,
        "net_income_ttm": 14_066,
        "price": 163.75,
        "shares_outstanding": 2_382,
        "total_debt": 35_000,
        "cash": 10_000,
    },
    "UNH": {
        "name": "UnitedHealth Group", "sector": "Healthcare", "ticker": "UNH",
        "market_cap": 480_000,
        "enterprise_value": 520_000,
        "revenue_ttm": 400_278,
        "revenue_1y_ago": 371_622,
        "ebitda_ttm": 34_050,
        "net_income_ttm": 22_380,
        "price": 520.00,
        "shares_outstanding": 924,
        "total_debt": 52_000,
        "cash": 12_000,
    },
    "PFE": {
        "name": "Pfizer Inc.", "sector": "Healthcare", "ticker": "PFE",
        "market_cap": 148_000,
        "enterprise_value": 185_000,
        "revenue_ttm": 63_625,
        "revenue_1y_ago": 58_496,
        "ebitda_ttm": 15_400,
        "net_income_ttm": 8_030,
        "price": 26.25,
        "shares_outstanding": 5_638,
        "total_debt": 62_000,
        "cash": 25_000,
    },
    # Financials
    "JPM": {
        "name": "JPMorgan Chase & Co.", "sector": "Financials", "ticker": "JPM",
        "market_cap": 730_000,
        "enterprise_value": 730_000,  # EV less meaningful for banks
        "revenue_ttm": 211_925,
        "revenue_1y_ago": 162_388,
        "ebitda_ttm": 84_500,
        "net_income_ttm": 58_470,
        "price": 250.10,
        "shares_outstanding": 2_918,
        "total_debt": 0,
        "cash": 0,
    },
    "GS": {
        "name": "Goldman Sachs Group", "sector": "Financials", "ticker": "GS",
        "market_cap": 185_000,
        "enterprise_value": 185_000,
        "revenue_ttm": 53_508,
        "revenue_1y_ago": 45_985,
        "ebitda_ttm": 18_800,
        "net_income_ttm": 14_282,
        "price": 540.25,
        "shares_outstanding": 342,
        "total_debt": 0,
        "cash": 0,
    },
    # Consumer / Retail
    "WMT": {
        "name": "Walmart Inc.", "sector": "Consumer Staples", "ticker": "WMT",
        "market_cap": 720_000,
        "enterprise_value": 780_000,
        "revenue_ttm": 680_993,
        "revenue_1y_ago": 648_125,
        "ebitda_ttm": 47_600,
        "net_income_ttm": 19_440,
        "price": 90.10,
        "shares_outstanding": 7_990,
        "total_debt": 72_000,
        "cash": 12_000,
    },
    "TSLA": {
        "name": "Tesla Inc.", "sector": "Consumer Discretionary", "ticker": "TSLA",
        "market_cap": 870_000,
        "enterprise_value": 855_000,
        "revenue_ttm": 97_690,
        "revenue_1y_ago": 96_773,
        "ebitda_ttm": 14_070,
        "net_income_ttm": 7_090,
        "price": 271.40,
        "shares_outstanding": 3_207,
        "total_debt": 9_600,
        "cash": 25_000,
    },
    "NVDA": {
        "name": "NVIDIA Corporation", "sector": "Technology", "ticker": "NVDA",
        "market_cap": 2_850_000,
        "enterprise_value": 2_840_000,
        "revenue_ttm": 130_497,
        "revenue_1y_ago": 60_922,
        "ebitda_ttm": 83_400,
        "net_income_ttm": 72_880,
        "price": 115.80,
        "shares_outstanding": 24_610,
        "total_debt": 8_462,
        "cash": 18_892,
    },
    "CRM": {
        "name": "Salesforce Inc.", "sector": "Technology", "ticker": "CRM",
        "market_cap": 290_000,
        "enterprise_value": 300_000,
        "revenue_ttm": 34_857,
        "revenue_1y_ago": 31_352,
        "ebitda_ttm": 10_285,
        "net_income_ttm": 6_198,
        "price": 300.50,
        "shares_outstanding": 965,
        "total_debt": 14_500,
        "cash": 4_500,
    },
    "ORCL": {
        "name": "Oracle Corporation", "sector": "Technology", "ticker": "ORCL",
        "market_cap": 450_000,
        "enterprise_value": 510_000,
        "revenue_ttm": 56_894,
        "revenue_1y_ago": 49_954,
        "ebitda_ttm": 22_400,
        "net_income_ttm": 11_800,
        "price": 160.25,
        "shares_outstanding": 2_809,
        "total_debt": 97_000,
        "cash": 37_000,
    },
}


@dataclass
class CompanyMetrics:
    ticker: str
    name: str
    sector: str
    market_cap: float          # $M
    enterprise_value: float    # $M
    revenue_ttm: float         # $M
    revenue_1y_ago: float      # $M
    ebitda_ttm: float          # $M
    net_income_ttm: float      # $M
    price: float
    shares_outstanding: float  # M shares
    data_source: str = "Fallback"
    as_of_date: str = ""

    # Computed on __post_init__
    ev_ebitda: float = field(init=False)
    ev_revenue: float = field(init=False)
    pe_ratio: float = field(init=False)
    ebitda_margin: float = field(init=False)
    revenue_growth: float = field(init=False)
    net_margin: float = field(init=False)

    def __post_init__(self):
        self.as_of_date = self.as_of_date or datetime.date.today().isoformat()
        self.ev_ebitda     = self.enterprise_value / self.ebitda_ttm if self.ebitda_ttm > 0 else float("nan")
        self.ev_revenue    = self.enterprise_value / self.revenue_ttm if self.revenue_ttm > 0 else float("nan")
        self.pe_ratio      = self.market_cap / self.net_income_ttm if self.net_income_ttm > 0 else float("nan")
        self.ebitda_margin = self.ebitda_ttm / self.revenue_ttm if self.revenue_ttm > 0 else float("nan")
        self.revenue_growth = (self.revenue_ttm - self.revenue_1y_ago) / self.revenue_1y_ago if self.revenue_1y_ago > 0 else float("nan")
        self.net_margin    = self.net_income_ttm / self.revenue_ttm if self.revenue_ttm > 0 else float("nan")


def _fetch_live(ticker: str) -> Optional[CompanyMetrics]:
    """Try to pull live data via yfinance."""
    if not YFINANCE_AVAILABLE:
        return None
    try:
        t = yf.Ticker(ticker)
        info = t.info
        financials = t.financials
        if not info or info.get("quoteType") is None:
            return None

        def safe(key, default=0):
            v = info.get(key)
            return v if v is not None else default

        revenue_ttm   = safe("totalRevenue") / 1e6
        ebitda_ttm    = safe("ebitda") / 1e6
        net_income    = safe("netIncomeToCommon") / 1e6
        market_cap    = safe("marketCap") / 1e6
        total_debt    = safe("totalDebt") / 1e6
        cash          = safe("totalCash") / 1e6
        ev            = market_cap + total_debt - cash
        price         = safe("currentPrice") or safe("regularMarketPrice")
        shares        = safe("sharesOutstanding") / 1e6

        # prior year revenue
        rev_prior = 0
        if financials is not None and not financials.empty and "Total Revenue" in financials.index:
            cols = financials.columns.tolist()
            if len(cols) >= 2:
                rev_prior = float(financials.loc["Total Revenue", cols[1]]) / 1e6

        return CompanyMetrics(
            ticker=ticker.upper(),
            name=safe("longName") or safe("shortName") or ticker,
            sector=safe("sector") or "Unknown",
            market_cap=market_cap,
            enterprise_value=ev,
            revenue_ttm=revenue_ttm,
            revenue_1y_ago=rev_prior or revenue_ttm * 0.88,
            ebitda_ttm=ebitda_ttm,
            net_income_ttm=net_income,
            price=price,
            shares_outstanding=shares,
            data_source="yfinance (live)",
        )
    except Exception:
        return None


def _from_fallback(ticker: str) -> Optional[CompanyMetrics]:
    d = FALLBACK_DATA.get(ticker.upper())
    if not d:
        return None
    return CompanyMetrics(
        ticker=d["ticker"],
        name=d["name"],
        sector=d["sector"],
        market_cap=d["market_cap"],
        enterprise_value=d["enterprise_value"],
        revenue_ttm=d["revenue_ttm"],
        revenue_1y_ago=d["revenue_1y_ago"],
        ebitda_ttm=d["ebitda_ttm"],
        net_income_ttm=d["net_income_ttm"],
        price=d["price"],
        shares_outstanding=d["shares_outstanding"],
        data_source="Curated dataset (Q1 2025)",
    )


def fetch_company(ticker: str) -> CompanyMetrics:
    """Return CompanyMetrics — live if possible, else curated fallback."""
    live = _fetch_live(ticker)
    if live:
        return live
    fb = _from_fallback(ticker)
    if fb:
        return fb
    raise ValueError(f"No data available for ticker '{ticker}'. "
                     f"Available tickers: {', '.join(sorted(FALLBACK_DATA.keys()))}")


def fetch_peer_group(tickers: list[str]) -> list[CompanyMetrics]:
    results, errors = [], []
    for t in tickers:
        try:
            results.append(fetch_company(t.upper()))
        except ValueError as e:
            errors.append(str(e))
    if errors:
        print("\n⚠️  Skipped tickers:")
        for e in errors:
            print(f"   • {e}")
    return results


AVAILABLE_TICKERS = sorted(FALLBACK_DATA.keys())
