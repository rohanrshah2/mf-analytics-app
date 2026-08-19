"""
Mutual Fund Analytics - yfinance Edition
==========================================
Reads fund tickers + benchmark tickers from JM Financial scorecard,
fetches 3Y daily NAV/price data via yfinance, computes risk-adjusted
performance metrics, outputs formatted Excel per category.

Methodology:
- Beta: Covariance-based (Cov(Rf, Rb) / Var(Rb))
- Annualisation: 252 trading days
- CAGR: Point-to-point
- Risk-free rate: 7% (91-day T-bill proxy)
- All risk metrics: 3-year window
- Small Cap: category average as benchmark

Usage:
    python mf_analytics.py --category "LARGE CAP FUND"
    python mf_analytics.py --all
"""

import argparse
import resource
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd
import yfinance as yf
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Raise the open-file-descriptor limit to avoid EMFILE errors when
# fetching many tickers across multiple categories.
try:
    _soft, _hard = resource.getrlimit(resource.RLIMIT_NOFILE)
    resource.setrlimit(resource.RLIMIT_NOFILE, (min(_hard, 4096), _hard))
except Exception:
    pass

# ============================================================
# CONFIGURATION
# ============================================================

RISK_FREE_RATE = 0.07
TRADING_DAYS = 252
LOOKBACK_YEARS = 3
INPUT_EXCEL = "jm-financial-regular-scorecard_11-may-2026.xlsx"
OUTPUT_DIR = Path("analytics_output")

# Scoring weights (must sum to 1.0)
SCORE_WEIGHTS = {
    "ret_1m":           0.000,
    "ret_3m":           0.025,
    "ret_6m":           0.025,
    "cagr_1y":          0.050,
    "cagr_3y":          0.200,
    "jensens_alpha":    0.125,
    "information_ratio":0.125,
    "sortino_ratio":    0.150,
    "treynor_ratio":    0.000,
    "std_dev":          0.100,
    "max_drawdown":     0.125,
    "expense_ratio":    0.075,
}
# Metrics where a lower value is better (rank ascending)
SCORE_LOWER_IS_BETTER = {"std_dev", "expense_ratio"}

CATEGORIES = {
    "LARGE CAP FUND": {
        "benchmark_name": "Nifty 100",
        "benchmark_ticker": "^CNX100",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "LARGE & MID CAP FUND": {
        "benchmark_name": "Category Average",
        "benchmark_ticker": "CATEGORY_AVG",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "FLEXI CAP FUND": {
        "benchmark_name": "Nifty 500",
        "benchmark_ticker": "^CRSLDX",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "MULTI CAP FUND": {
        "benchmark_name": "Category Average",
        "benchmark_ticker": "CATEGORY_AVG",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "FOCUSED FUND": {
        "benchmark_name": "Nifty 500",
        "benchmark_ticker": "^CRSLDX",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "MID CAP FUND": {
        "benchmark_name": "Nifty Midcap 150",
        "benchmark_ticker": "NIFTYMIDCAP150.NS",
        "data_start_row": 5,
        "exp_ratio_col": 34,
        "corpus_col": 7,
        "col_offset": 0,
    },
    "SMALL CAP FUND": {
        "benchmark_name": "Category Average",
        "benchmark_ticker": "CATEGORY_AVG",
        "data_start_row": 5,
        "exp_ratio_col": 35,
        "corpus_col": 8,
        "col_offset": 1,
    },
}


# ============================================================
# DATA EXTRACTION
# ============================================================

def extract_funds(excel_path, sheet_name, cfg):
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws = wb[sheet_name]
    funds = []
    for row in range(cfg["data_start_row"], ws.max_row + 1):
        name = ws.cell(row=row, column=1).value
        ticker = ws.cell(row=row, column=2).value
        if not name or not ticker or ".BO" not in str(ticker):
            continue
        ticker = str(ticker).strip().lstrip("(").rstrip(")")
        exp = ws.cell(row=row, column=cfg["exp_ratio_col"]).value
        corp = ws.cell(row=row, column=cfg["corpus_col"]).value
        funds.append({
            "name": str(name).strip(),
            "ticker": ticker,
            "expense_ratio": float(exp) if exp and exp != "--" else None,
            "corpus": float(corp) if corp and corp != "--" else None,
        })
    wb.close()
    return funds


# ============================================================
# NAV FETCHING
# ============================================================

def clean_nav(nav):
    """Remove days where the price jumped or dropped by more than 25% in a single session.
    These are data artefacts (face-value rebasing, split misadjustments) not real returns."""
    returns = nav.pct_change().abs()
    bad = returns[returns > 0.25].index
    if len(bad):
        nav = nav.drop(bad)
        nav = nav.interpolate(method="time")
    return nav


def fetch_nav(ticker, years=LOOKBACK_YEARS, retries=3, end_date=None):
    end = end_date if end_date else datetime.now()
    start = end - timedelta(days=years * 365 + 30)
    for attempt in range(retries):
        try:
            data = yf.download(ticker, start=start.strftime("%Y-%m-%d"),
                               end=end.strftime("%Y-%m-%d"), progress=False, auto_adjust=True)
            if data is not None and not data.empty:
                if isinstance(data.columns, pd.MultiIndex):
                    data.columns = data.columns.get_level_values(0)
                return clean_nav(data["Close"].dropna())
        except Exception as e:
            if attempt < retries - 1:
                time.sleep(2 ** attempt)
            else:
                print(f"  [WARN] {ticker}: {e}")
    return None


def fetch_all(funds, benchmark_ticker, max_workers=8, end_date=None):
    tickers = [f["ticker"] for f in funds]
    if benchmark_ticker and benchmark_ticker != "CATEGORY_AVG":
        tickers.append(benchmark_ticker)
    navs = {}
    total = len(tickers)
    completed = 0
    with ThreadPoolExecutor(max_workers=max_workers) as pool:
        futures = {pool.submit(fetch_nav, t, end_date=end_date): t for t in tickers}
        for fut in as_completed(futures):
            t = futures[fut]
            completed += 1
            nav = fut.result()
            if nav is not None and len(nav) > 0:
                navs[t] = nav
                print(f"  [{completed}/{total}] {t}... {len(nav)} days")
            else:
                print(f"  [{completed}/{total}] {t}... FAILED")
    return navs


# ============================================================
# ANALYTICS
# ============================================================

def cagr(nav, years):
    if nav is None or len(nav) < 2:
        return None
    end_date = nav.index[-1]
    target = end_date - timedelta(days=int(years * 365))
    available = nav.index[nav.index <= target]
    if len(available) == 0:
        return None
    start_date = available[-1]
    v0, v1 = nav.loc[start_date], nav.iloc[-1]
    if v0 <= 0:
        return None
    t = (end_date - start_date).days / 365.25
    if t < 0.5:
        return None
    return (v1 / v0) ** (1 / t) - 1


def point_return(nav, months):
    """Simple point-to-point return over the trailing `months` months (not annualised)."""
    if nav is None or len(nav) < 2:
        return None
    end_date = nav.index[-1]
    target = end_date - timedelta(days=int(round(months * 30.4375)))
    available = nav.index[nav.index <= target]
    if len(available) == 0:
        return None
    v0, v1 = nav.loc[available[-1]], nav.iloc[-1]
    if v0 <= 0:
        return None
    return v1 / v0 - 1


def daily_returns(nav):
    if nav is None or len(nav) < 2:
        return None
    return nav.pct_change().dropna()


def beta_cov(fr, br):
    aligned = pd.concat([fr, br], axis=1, join="inner").dropna()
    if len(aligned) < 60:
        return None
    c = aligned.cov()
    var_b = c.iloc[1, 1]
    return c.iloc[0, 1] / var_b if var_b != 0 else None


def jensens_alpha(rp, rm, b, rf=RISK_FREE_RATE):
    if any(v is None for v in [rp, rm, b]):
        return None
    return rp - (rf + b * (rm - rf))


def sortino(fr, rf=RISK_FREE_RATE):
    if fr is None or len(fr) < 60:
        return None
    daily_rf = (1 + rf) ** (1 / TRADING_DAYS) - 1
    excess = fr - daily_rf
    down = excess[excess < 0]
    if len(down) == 0:
        return None
    dd = np.sqrt(np.mean(down ** 2)) * np.sqrt(TRADING_DAYS)
    ar = fr.mean() * TRADING_DAYS
    return (ar - rf) / dd if dd != 0 else None


def info_ratio(fr, br):
    aligned = pd.concat([fr, br], axis=1, join="inner").dropna()
    if len(aligned) < 60:
        return None
    active = aligned.iloc[:, 0] - aligned.iloc[:, 1]
    te = active.std() * np.sqrt(TRADING_DAYS)
    return (active.mean() * TRADING_DAYS) / te if te != 0 else None


def treynor(rp, b, rf=RISK_FREE_RATE):
    if any(v is None for v in [rp, b]) or b == 0:
        return None
    return (rp - rf) / b


def max_drawdown(nav):
    if nav is None or len(nav) < 2:
        return None
    peak = nav.expanding(min_periods=1).max()
    return ((nav - peak) / peak).min()


def std_dev(fr):
    if fr is None or len(fr) < 60:
        return None
    return fr.std() * np.sqrt(TRADING_DAYS)


def trim_3y(nav):
    if nav is None or len(nav) == 0:
        return nav
    cutoff = nav.index[-1] - timedelta(days=LOOKBACK_YEARS * 365 + 10)
    return nav[nav.index >= cutoff]


def compute_metrics(fund, fund_nav, bench_nav):
    fn = trim_3y(fund_nav)
    bn = trim_3y(bench_nav) if bench_nav is not None else None
    fr = daily_returns(fn)
    br = daily_returns(bn) if bn is not None else None

    c1 = cagr(fund_nav, 1)
    c3 = cagr(fund_nav, 3)
    c5 = cagr(fund_nav, 5)
    bc3 = cagr(bench_nav, 3) if bench_nav is not None else None
    b = beta_cov(fr, br) if br is not None else None

    return {
        "name": fund["name"],
        "ticker": fund["ticker"],
        "expense_ratio": fund.get("expense_ratio"),
        "corpus": fund.get("corpus"),
        "ret_1m": point_return(fund_nav, 1),
        "ret_3m": point_return(fund_nav, 3),
        "ret_6m": point_return(fund_nav, 6),
        "cagr_1y": c1,
        "cagr_3y": c3,
        "cagr_5y": c5,
        "excess_return_3y": (c3 - bc3) if c3 is not None and bc3 is not None else None,
        "jensens_alpha": jensens_alpha(c3, bc3, b),
        "sortino_ratio": sortino(fr),
        "information_ratio": info_ratio(fr, br) if br is not None else None,
        "treynor_ratio": treynor(c3, b),
        "std_dev": std_dev(fr),
        "max_drawdown": max_drawdown(fn),
        "nav_days": len(fn) if fn is not None else 0,
    }


def category_average_nav(navs, fund_tickers):
    fund_navs = {t: navs[t] for t in fund_tickers if t in navs}
    if not fund_navs:
        return None
    df = pd.DataFrame(fund_navs)
    df_norm = df.div(df.iloc[0]) * 100
    return df_norm.mean(axis=1)


# ============================================================
# SCORING
# ============================================================

def compute_scores(results):
    """Add a 'score' key to each result dict. Score = 100 / weighted_avg_rank."""
    df = pd.DataFrame(results)
    n = len(df)
    weighted_ranks = pd.Series(0.0, index=df.index)
    total_weight = pd.Series(0.0, index=df.index)

    for metric, weight in SCORE_WEIGHTS.items():
        if metric not in df.columns:
            continue
        col = pd.to_numeric(df[metric], errors="coerce")
        if col.isna().all():
            continue
        ascending = metric in SCORE_LOWER_IS_BETTER
        ranks = col.rank(ascending=ascending, method="average", na_option="bottom")
        valid = col.notna()
        weighted_ranks += ranks * weight
        total_weight += valid * weight

    # Normalise by actual weight coverage per fund (handles missing metrics)
    total_weight = total_weight.replace(0, np.nan)
    avg_rank = weighted_ranks / total_weight
    scores = (100 / avg_rank).round(2)

    for i, res in enumerate(results):
        res["score"] = scores.iloc[i] if pd.notna(scores.iloc[i]) else None
    return results


# ============================================================
# EXCEL OUTPUT
# ============================================================

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Arial", bold=True, color="FFFFFF", size=10)
DATA_FONT = Font(name="Arial", size=10)
THIN_BORDER = Border(bottom=Side(style="thin", color="D9D9D9"))
ALT_FILL = PatternFill("solid", fgColor="F2F7FB")


def write_excel(results, category, benchmark, path, as_of=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Analytics Dashboard"

    ws.merge_cells("A1:Q1")
    ws["A1"] = f"{category} - Analytics Dashboard"
    ws["A1"].font = Font(name="Arial", bold=True, size=14, color="1F4E79")
    date_label = as_of.strftime("%d-%b-%Y") if as_of else datetime.now().strftime("%d-%b-%Y")
    ws["A2"] = f"Benchmark: {benchmark} | Rf: {RISK_FREE_RATE:.0%} | As of: {date_label}"
    ws["A2"].font = Font(name="Arial", size=9, color="808080")

    headers = ["Fund Name", "Score", "1M", "3M", "6M",
               "1Y CAGR", "3Y CAGR", "5Y CAGR", "Excess Return",
               "Jensen's Alpha", "Sortino", "Info Ratio", "Treynor",
               "Std Dev", "Max Drawdown", "Exp Ratio", "AUM (Cr)"]
    widths = [45, 9, 9, 9, 9, 10, 10, 10, 12, 13, 10, 11, 11, 10, 13, 10, 12]

    SCORE_FILL = PatternFill("solid", fgColor="FFF2CC")

    for ci, (h, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=4, column=ci, value=h)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[4].height = 30

    sorted_res = sorted(results, key=lambda x: x.get("score") or -999, reverse=True)

    for ri, fund in enumerate(sorted_res):
        row = 5 + ri
        alt = ri % 2 == 1
        vals = [
            fund["name"], fund.get("score"),
            fund.get("ret_1m"), fund.get("ret_3m"), fund.get("ret_6m"),
            fund["cagr_1y"], fund["cagr_3y"], fund["cagr_5y"],
            fund["excess_return_3y"], fund["jensens_alpha"], fund["sortino_ratio"],
            fund["information_ratio"], fund["treynor_ratio"], fund["std_dev"],
            fund["max_drawdown"],
            fund["expense_ratio"] / 100 if fund["expense_ratio"] else None,
            fund["corpus"],
        ]
        pct_cols = (3, 4, 5, 6, 7, 8, 9, 10, 14, 15, 16)
        num_cols = (11, 12, 13)
        for ci, v in enumerate(vals, 1):
            cell = ws.cell(row=row, column=ci, value=v)
            cell.font = DATA_FONT
            cell.border = THIN_BORDER
            if ci == 2:
                cell.fill = SCORE_FILL
                cell.font = Font(name="Arial", size=10, bold=True)
                cell.number_format = "0.00"
            elif alt:
                cell.fill = ALT_FILL
            cell.alignment = Alignment(horizontal="left" if ci == 1 else "center")
            if ci in pct_cols:
                cell.number_format = "0.00%"
            elif ci in num_cols:
                cell.number_format = "0.00"
            elif ci == 17:
                cell.number_format = "#,##0"

    ws.freeze_panes = "B5"
    last = get_column_letter(len(headers))
    ws.auto_filter.ref = f"A4:{last}{4 + len(sorted_res)}"
    wb.save(path)


# ============================================================
# MAIN
# ============================================================

def run_category(cat, cfg, excel_path, as_of=None):
    print(f"\n{'='*60}")
    print(f"  {cat}")
    print(f"{'='*60}")

    print(f"\n[1] Extracting funds...")
    funds = extract_funds(excel_path, cat, cfg)
    print(f"  {len(funds)} funds found")

    print(f"\n[2] Fetching NAV data...")
    navs = fetch_all(funds, cfg["benchmark_ticker"], end_date=as_of)
    print(f"  {len(navs)} series fetched")

    bench_nav = None
    if cfg["benchmark_ticker"] == "CATEGORY_AVG":
        print(f"\n[3] Computing category average benchmark...")
        bench_nav = category_average_nav(navs, [f["ticker"] for f in funds])
        if bench_nav is not None:
            print(f"  {len(bench_nav)} days")
    elif cfg["benchmark_ticker"] in navs:
        bench_nav = navs[cfg["benchmark_ticker"]]
        print(f"\n[3] Benchmark: {cfg['benchmark_name']} ({len(bench_nav)} days)")
    else:
        print(f"\n[3] WARNING: Benchmark not available")

    print(f"\n[4] Computing analytics...")
    results = []
    for fund in funds:
        if fund["ticker"] not in navs:
            print(f"  [SKIP] {fund['name']}")
            continue
        m = compute_metrics(fund, navs[fund["ticker"]], bench_nav)
        results.append(m)
        c3 = f"{m['cagr_3y']:.2%}" if m["cagr_3y"] else "N/A"
        print(f"  [OK] {fund['name']}: 3Y CAGR={c3}")

    OUTPUT_DIR.mkdir(exist_ok=True)
    safe = cat.lower().replace(" ", "_").replace("&", "and")
    out = OUTPUT_DIR / f"{safe}_analytics_3yr.xlsx"

    compute_scores(results)

    print(f"\n[5] Writing Excel...")
    write_excel(results, cat, cfg["benchmark_name"], out, as_of=as_of)
    print(f"  {out} ({len(results)} funds)")

    import pickle
    nav_fund_only = {t: s for t, s in navs.items()
                     if t != cfg["benchmark_ticker"]}
    with open(OUTPUT_DIR / f"{safe}_navs.pkl", "wb") as f:
        pickle.dump({"navs": nav_fund_only, "funds": funds}, f)

    return results


def main():
    parser = argparse.ArgumentParser(description="MF Analytics (yfinance)")
    parser.add_argument("--category", type=str)
    parser.add_argument("--all", action="store_true")
    parser.add_argument("--excel", type=str, default=INPUT_EXCEL)
    parser.add_argument("--as-of", type=str, default=None,
                        help="Compute metrics as of this date (YYYY-MM-DD). Defaults to today.")
    args = parser.parse_args()

    if not Path(args.excel).exists():
        print(f"ERROR: {args.excel} not found")
        sys.exit(1)

    as_of = None
    if args.as_of:
        try:
            as_of = datetime.strptime(args.as_of, "%Y-%m-%d")
        except ValueError:
            print(f"ERROR: --as-of must be YYYY-MM-DD, got: {args.as_of}")
            sys.exit(1)

    if args.category:
        if args.category not in CATEGORIES:
            print(f"Unknown category. Available: {list(CATEGORIES.keys())}")
            sys.exit(1)
        cats = [args.category]
    elif args.all:
        cats = list(CATEGORIES.keys())
    else:
        print("MF Analytics - yfinance Edition\n")
        for i, c in enumerate(CATEGORIES, 1):
            cfg = CATEGORIES[c]
            print(f"  {i}. {c} (benchmark: {cfg['benchmark_name']} / {cfg['benchmark_ticker']})")
        print(f'\npython {sys.argv[0]} --category "LARGE CAP FUND"')
        print(f"python {sys.argv[0]} --all")
        print(f'python {sys.argv[0]} --all --as-of 2024-01-01')
        sys.exit(0)

    as_of_label = as_of.strftime("%d-%b-%Y") if as_of else "today"
    print(f"MF Analytics | {LOOKBACK_YEARS}Y window | Rf={RISK_FREE_RATE:.0%} | {TRADING_DAYS} trading days | as-of: {as_of_label}\n")

    for cat in cats:
        run_category(cat, CATEGORIES[cat], args.excel, as_of=as_of)

    print(f"\nDone. Output: {OUTPUT_DIR.resolve()}")


if __name__ == "__main__":
    main()
