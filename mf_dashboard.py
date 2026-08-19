"""
Mutual Fund Analytics Dashboard
Run: streamlit run mf_dashboard.py
"""

import datetime
import io
import pickle
import subprocess
import sys
from pathlib import Path

import pandas as pd
import plotly.graph_objects as go
import streamlit as st

OUTPUT_DIR = Path("analytics_output")
ANALYTICS_SCRIPT = Path(__file__).parent / "mf_analytics.py"

CATEGORY_FILES = {
    "Large Cap": "large_cap_fund_analytics_3yr.xlsx",
    "Large & Mid Cap": "large_and_mid_cap_fund_analytics_3yr.xlsx",
    "Flexi Cap": "flexi_cap_fund_analytics_3yr.xlsx",
    "Multi Cap": "multi_cap_fund_analytics_3yr.xlsx",
    "Focused": "focused_fund_analytics_3yr.xlsx",
    "Mid Cap": "mid_cap_fund_analytics_3yr.xlsx",
    "Small Cap": "small_cap_fund_analytics_3yr.xlsx",
}

COLUMNS = [
    "Fund Name", "Score", "1M", "3M", "6M",
    "1Y CAGR", "3Y CAGR", "5Y CAGR", "Excess Return",
    "Jensen's Alpha", "Sortino", "Info Ratio", "Treynor",
    "Std Dev", "Max Drawdown", "Exp Ratio", "AUM (Cr)",
]

PCT_COLS = {"1M", "3M", "6M", "1Y CAGR", "3Y CAGR", "5Y CAGR", "Excess Return",
            "Jensen's Alpha", "Std Dev", "Max Drawdown", "Exp Ratio"}

METRIC_COLS = ["1M", "3M", "6M",
               "1Y CAGR", "3Y CAGR", "5Y CAGR", "Excess Return",
               "Jensen's Alpha", "Sortino", "Info Ratio", "Treynor",
               "Std Dev", "Max Drawdown", "Exp Ratio", "AUM (Cr)"]

DEFAULT_WEIGHTS = {
    "1M":               0.000,
    "3M":               0.025,
    "6M":               0.025,
    "1Y CAGR":          0.050,
    "3Y CAGR":          0.200,
    "Jensen's Alpha":   0.125,
    "Info Ratio":       0.125,
    "Sortino":          0.150,
    "Treynor":          0.000,
    "Std Dev":          0.100,
    "Max Drawdown":     0.125,
    "Exp Ratio":        0.075,
}  # sums to 1.000
SCORE_LOWER_IS_BETTER = {"Std Dev", "Exp Ratio"}


def add_scores(df, weights=None):
    if weights is None:
        weights = DEFAULT_WEIGHTS
    weighted_ranks = pd.Series(0.0, index=df.index)
    total_weight = pd.Series(0.0, index=df.index)
    for col, weight in weights.items():
        if col not in df.columns or weight == 0:
            continue
        series = pd.to_numeric(df[col], errors="coerce")
        if series.isna().all():
            continue
        ascending = col in SCORE_LOWER_IS_BETTER
        ranks = series.rank(ascending=ascending, method="average", na_option="bottom")
        weighted_ranks += ranks * weight
        total_weight += series.notna() * weight
    total_weight = total_weight.replace(0, float("nan"))
    avg_rank = weighted_ranks / total_weight
    df = df.copy()
    df["Score"] = (100 / avg_rank).round(2)
    return df

GREEN_RED = ["#d73027", "#fee08b", "#1a9850"]


@st.cache_data
def load_category(filename):
    path = OUTPUT_DIR / filename
    if not path.exists():
        return None
    df = pd.read_excel(path, header=3, engine="openpyxl")
    # Match by header name so older Excel files (without 1M/3M/6M) still load.
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(subset=["Fund Name"])
    df["Fund Name"] = df["Fund Name"].astype(str).str.strip()
    df = df[df["Fund Name"].str.len() > 0]
    for col in COLUMNS:
        if col not in df.columns:
            df[col] = pd.NA
        if col != "Fund Name":
            df[col] = pd.to_numeric(df[col], errors="coerce")
    return df[COLUMNS].reset_index(drop=True)


def augment_short_returns(df, navs, funds):
    """Fill 1M/3M/6M returns from pickled NAVs if the Excel didn't include them."""
    if navs is None or funds is None:
        return df
    needed = [c for c in ("1M", "3M", "6M") if c in df.columns and df[c].isna().all()]
    if not needed:
        return df
    ticker_by_name = {f["name"]: f["ticker"] for f in funds}
    months = {"1M": 1, "3M": 3, "6M": 6}
    df = df.copy()
    for col in needed:
        vals = []
        for name in df["Fund Name"]:
            t = ticker_by_name.get(name)
            nav = navs.get(t) if t else None
            vals.append(_point_return(nav, months[col]))
        df[col] = vals
    return df


def _point_return(nav, months):
    from datetime import timedelta
    if nav is None or len(nav) < 2:
        return None
    end = nav.index[-1]
    target = end - timedelta(days=int(round(months * 30.4375)))
    avail = nav.index[nav.index <= target]
    if len(avail) == 0:
        return None
    v0, v1 = nav.loc[avail[-1]], nav.iloc[-1]
    if v0 <= 0:
        return None
    return v1 / v0 - 1


RISK_FREE_RATE = 0.07
TRADING_DAYS = 252
LOOKBACK_YEARS = 3


def load_navs(category_key):
    safe = category_key.lower().replace(" ", "_").replace("&", "and").replace(" ", "_")
    # match the file naming used in mf_analytics.py
    safe = CATEGORY_FILES[category_key].replace("_analytics_3yr.xlsx", "")
    pkl = OUTPUT_DIR / f"{safe}_navs.pkl"
    if not pkl.exists():
        return None, None
    with open(pkl, "rb") as f:
        data = pickle.load(f)
    return data["navs"], data["funds"]


def parse_benchmark_csv(uploaded_file):
    """Parse uploaded CSV into a daily NAV Series indexed by date."""
    df = pd.read_csv(io.StringIO(uploaded_file.getvalue().decode("utf-8")))
    date_col = next((c for c in df.columns if "date" in c.lower()), df.columns[0])
    nav_col = next((c for c in df.columns if c != date_col), df.columns[1])
    df[date_col] = pd.to_datetime(df[date_col], dayfirst=True, errors="coerce")
    df = df.dropna(subset=[date_col])
    df = df.set_index(date_col).sort_index()
    return pd.to_numeric(df[nav_col], errors="coerce").dropna()


def _cagr(nav, years):
    from datetime import timedelta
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
    return None if t < 0.5 else (v1 / v0) ** (1 / t) - 1


def _beta(fr, br):
    aligned = pd.concat([fr, br], axis=1, join="inner").dropna()
    if len(aligned) < 60:
        return None
    c = aligned.cov()
    vb = c.iloc[1, 1]
    return c.iloc[0, 1] / vb if vb != 0 else None


def recompute_metrics(navs, funds, bench_nav):
    from datetime import timedelta
    results = []
    for fund in funds:
        t = fund["ticker"]
        if t not in navs:
            continue
        fn = navs[t]
        end = fn.index[-1]
        start3 = end - timedelta(days=LOOKBACK_YEARS * 365 + 30)
        fn3 = fn[fn.index >= start3]
        fr = fn3.pct_change().dropna()

        br, bc3 = None, None
        b = None
        if bench_nav is not None:
            bn3 = bench_nav[bench_nav.index >= start3]
            br = bn3.pct_change().dropna()
            bc3 = _cagr(bn3, LOOKBACK_YEARS)
            b = _beta(fr, br)

        c3 = _cagr(fn3, LOOKBACK_YEARS)
        daily_rf = (1 + RISK_FREE_RATE) ** (1 / TRADING_DAYS) - 1

        # Sortino
        sortino = None
        if fr is not None and len(fr) >= 60:
            excess = fr - daily_rf
            down = excess[excess < 0]
            if len(down) > 0:
                dd = (down ** 2).mean() ** 0.5 * TRADING_DAYS ** 0.5
                ar = fr.mean() * TRADING_DAYS
                sortino = (ar - RISK_FREE_RATE) / dd if dd != 0 else None

        # Info ratio
        ir = None
        if br is not None:
            aligned = pd.concat([fr, br], axis=1, join="inner").dropna()
            if len(aligned) >= 60:
                active = aligned.iloc[:, 0] - aligned.iloc[:, 1]
                te = active.std() * TRADING_DAYS ** 0.5
                ir = (active.mean() * TRADING_DAYS) / te if te != 0 else None

        # Std dev / max drawdown
        std = fr.std() * TRADING_DAYS ** 0.5 if fr is not None and len(fr) >= 60 else None
        peak = fn3.expanding(min_periods=1).max()
        mdd = ((fn3 - peak) / peak).min() if len(fn3) >= 2 else None

        results.append({
            "Fund Name": fund["name"],
            "1M": _point_return(fn, 1),
            "3M": _point_return(fn, 3),
            "6M": _point_return(fn, 6),
            "1Y CAGR": _cagr(fn, 1),
            "3Y CAGR": c3,
            "5Y CAGR": _cagr(fn, 5),
            "Excess Return": (c3 - bc3) if c3 is not None and bc3 is not None else None,
            "Jensen's Alpha": (c3 - (RISK_FREE_RATE + b * (bc3 - RISK_FREE_RATE)))
                              if all(v is not None for v in [c3, bc3, b]) else None,
            "Sortino": sortino,
            "Info Ratio": ir,
            "Treynor": (c3 - RISK_FREE_RATE) / b if c3 is not None and b not in (None, 0) else None,
            "Std Dev": std,
            "Max Drawdown": mdd,
            "Exp Ratio": fund.get("expense_ratio", None),
            "AUM (Cr)": fund.get("corpus", None),
        })
    return add_scores(pd.DataFrame(results), st.session_state.get("weights"))


def fmt_pct(v):
    return f"{v:.2%}" if pd.notna(v) else "—"

def fmt_2f(v):
    return f"{v:.2f}" if pd.notna(v) else "—"

def fmt_aum(v):
    return f"₹{v:,.0f} Cr" if pd.notna(v) else "—"

def col_fmt(col):
    return fmt_pct if col in PCT_COLS else (fmt_aum if col == "AUM (Cr)" else fmt_2f)


def display_table(df):
    """Render the fund table with numeric values + column_config formatting so
    Streamlit's built-in column sort works numerically. Passing pre-stringified
    values causes an alphabetical sort ("21.99%" lands next to "2.72%")."""
    disp = df.copy().set_index("Fund Name")
    col_config = {}
    for col in disp.columns:
        if col == "Score":
            col_config[col] = st.column_config.NumberColumn(format="%.2f")
        elif col in PCT_COLS:
            # scale 0.0678 -> 6.78 for display + correct numeric sort
            disp[col] = pd.to_numeric(disp[col], errors="coerce") * 100
            col_config[col] = st.column_config.NumberColumn(format="%.2f%%")
        elif col == "AUM (Cr)":
            col_config[col] = st.column_config.NumberColumn(format="₹%.0f Cr")
        elif col in METRIC_COLS:
            col_config[col] = st.column_config.NumberColumn(format="%.2f")
    st.dataframe(disp, column_config=col_config, width="stretch", height=440)


def colorscale_colors(values, n=None):
    """Return hex colors mapped from low (red) → mid (yellow) → high (green)."""
    vals = list(values)
    if not vals:
        return []
    lo, hi = min(v for v in vals if pd.notna(v)), max(v for v in vals if pd.notna(v))
    colors = []
    for v in vals:
        if pd.isna(v) or hi == lo:
            colors.append("#aaaaaa")
            continue
        t = (v - lo) / (hi - lo)
        if t < 0.5:
            r = int(215 + (254 - 215) * t * 2)
            g = int(57 + (224 - 57) * t * 2)
            b = int(39 + (139 - 39) * t * 2)
        else:
            r = int(254 + (26 - 254) * (t - 0.5) * 2)
            g = int(224 + (152 - 224) * (t - 0.5) * 2)
            b = int(139 + (80 - 139) * (t - 0.5) * 2)
        colors.append(f"rgb({r},{g},{b})")
    return colors


def bar_chart(df, metric):
    sub = df[["Fund Name", metric]].dropna().sort_values(metric)
    fmt = col_fmt(metric)
    colors = colorscale_colors(sub[metric])
    tick_fmt = ".1%" if metric in PCT_COLS else ".2f"

    fig = go.Figure(go.Bar(
        x=sub[metric], y=sub["Fund Name"],
        orientation="h",
        marker_color=colors,
        text=[fmt(v) for v in sub[metric]],
        textposition="outside",
        hovertemplate="%{y}<br>" + metric + ": %{text}<extra></extra>",
    ))
    fig.update_layout(
        title=metric,
        height=max(380, len(sub) * 22),
        xaxis=dict(tickformat=tick_fmt),
        yaxis_title=None,
        xaxis_title=None,
        margin=dict(l=0, r=60, t=40, b=0),
        plot_bgcolor="white",
    )
    st.plotly_chart(fig, width="stretch")


def scatter_chart(df, x_col, y_col):
    sub = df[["Fund Name", x_col, y_col]].dropna()
    colors = colorscale_colors(sub[y_col])
    x_fmt = ".1%" if x_col in PCT_COLS else ".2f"
    y_fmt = ".1%" if y_col in PCT_COLS else ".2f"

    fig = go.Figure(go.Scatter(
        x=sub[x_col], y=sub[y_col],
        mode="markers+text",
        text=sub["Fund Name"],
        textposition="top center",
        marker=dict(size=10, color=colors, line=dict(width=1, color="white")),
        hovertemplate="%{text}<br>" + x_col + ": %{x}<br>" + y_col + ": %{y}<extra></extra>",
    ))
    fig.update_layout(
        title=f"{y_col} vs {x_col}",
        height=500,
        xaxis=dict(tickformat=x_fmt, title=x_col),
        yaxis=dict(tickformat=y_fmt, title=y_col),
        margin=dict(l=0, r=0, t=40, b=0),
        plot_bgcolor="white",
    )
    st.plotly_chart(fig, width="stretch")


def compare_tab(df):
    st.subheader("Compare Funds")
    options = df["Fund Name"].tolist()
    selected = st.multiselect("Select 2–4 funds to compare", options, max_selections=4)
    if len(selected) < 2:
        st.info("Select at least 2 funds.")
        return

    sub = df[df["Fund Name"].isin(selected)].set_index("Fund Name")
    radar_metrics = [c for c in METRIC_COLS if c != "AUM (Cr)"]

    # Normalise each metric 0–1 for radar
    norm = sub[radar_metrics].copy()
    for col in radar_metrics:
        lo, hi = norm[col].min(), norm[col].max()
        norm[col] = (norm[col] - lo) / (hi - lo) if hi != lo else 0.5

    fig = go.Figure()
    for fund in selected:
        vals = norm.loc[fund, radar_metrics].tolist()
        vals += [vals[0]]
        labels = radar_metrics + [radar_metrics[0]]
        fig.add_trace(go.Scatterpolar(r=vals, theta=labels, fill="toself", name=fund))
    fig.update_layout(
        polar=dict(radialaxis=dict(visible=True, range=[0, 1])),
        title="Normalised metric comparison",
        height=480,
        legend=dict(orientation="h", y=-0.15),
    )
    st.plotly_chart(fig, width="stretch")

    # Side-by-side comparison. Uses st.table (not st.dataframe) so there is no
    # header-click sort — each fund column mixes % / ratios / currency values,
    # so a numeric sort has no meaningful interpretation here.
    rows = []
    for m in METRIC_COLS:
        fmt = col_fmt(m)
        row = {"Metric": m}
        for fund in selected:
            row[fund] = fmt(sub.loc[fund, m]) if m in sub.columns else "—"
        rows.append(row)
    st.table(pd.DataFrame(rows).set_index("Metric"))


def weights_sidebar():
    """Sidebar sliders — one per scoring metric. Auto-normalises to sum to 1.
    Result is stored in st.session_state['weights'] and used everywhere scoring is done."""
    st.subheader("Score Weights")
    st.caption("Tweak to change fund ranking. Sliders are auto-normalised so the total is 1.0.")

    if st.button("Reset to defaults", use_container_width=True):
        for k in DEFAULT_WEIGHTS:
            st.session_state[f"w_{k}"] = DEFAULT_WEIGHTS[k]

    raw = {}
    for metric, default in DEFAULT_WEIGHTS.items():
        key = f"w_{metric}"
        val = st.slider(metric, 0.0, 0.30,
                        value=st.session_state.get(key, default),
                        step=0.005, format="%.3f", key=key)
        raw[metric] = val

    total = sum(raw.values())
    if total > 0:
        weights = {k: v / total for k, v in raw.items()}
    else:
        weights = {k: 0 for k in raw}
    st.session_state["weights"] = weights
    st.caption(f"Raw sum: **{total:.3f}** → normalised to 1.000")
    return weights


def rerun_tab():
    st.subheader("Re-run Analytics")
    st.write("Fetches fresh NAV data and regenerates all Excel files.")
    input_excel = st.text_input("Input Excel path",
                                value="jm-financial-regular-scorecard_11-may-2026.xlsx")
    _today = datetime.date.today()
    rerun_as_of = st.date_input(
        "As-of date (leave as today for current data)",
        value=_today,
        max_value=_today,
        min_value=_today - datetime.timedelta(days=5 * 365),
        key="rerun_as_of",
    )
    if st.button("Run Analytics", type="primary"):
        if not Path(input_excel).exists():
            st.error(f"File not found: {input_excel}")
            return
        cmd = [sys.executable, str(ANALYTICS_SCRIPT), "--all", "--excel", input_excel]
        if rerun_as_of < _today:
            cmd += ["--as-of", rerun_as_of.strftime("%Y-%m-%d")]
        with st.spinner("Running… this takes 3–5 minutes."):
            result = subprocess.run(
                cmd,
                capture_output=True, text=True,
                cwd=str(ANALYTICS_SCRIPT.parent),
            )
        if result.returncode == 0:
            st.success("Done! Refresh the page to load updated data.")
            st.cache_data.clear()
            st.code(result.stdout[-3000:] if len(result.stdout) > 3000 else result.stdout)
        else:
            st.error("Failed.")
            st.code(result.stderr[-2000:])


# ── Layout ────────────────────────────────────────────────────

st.set_page_config(page_title="MF Analytics", layout="wide", page_icon="📊")
st.title("📊 Mutual Fund Analytics Dashboard")
st.caption("3Y risk-adjusted performance | Rf = 7% | Source: Yahoo Finance | Benchmarks are price-return indices (not TRI) — absolute alpha/excess return overstated by ~1%/yr")

if not OUTPUT_DIR.exists() or not any(OUTPUT_DIR.glob("*.xlsx")):
    st.error(f"No output files in `{OUTPUT_DIR}/`. Run `python mf_analytics.py --all` first.")
    st.stop()

tab_explore, tab_charts, tab_compare, tab_rerun = st.tabs(
    ["📋 Explore", "📈 Charts", "⚖️ Compare", "🔄 Re-run"]
)

with st.sidebar:
    st.header("Category")
    available = {k: v for k, v in CATEGORY_FILES.items() if (OUTPUT_DIR / v).exists()}
    category = st.radio("", list(available.keys()), label_visibility="collapsed")
    st.divider()
    st.subheader("Custom Benchmark")
    st.caption("CSV with Date + NAV columns. Replaces the stored benchmark and recalculates all metrics live.")
    uploaded = st.file_uploader("Drop CSV here", type="csv", label_visibility="collapsed")
    st.divider()
    st.subheader("As-of Date")
    st.caption("Recompute metrics using NAV data up to this date.")
    _today = datetime.date.today()
    as_of = st.date_input(
        "As of",
        value=_today,
        max_value=_today,
        min_value=_today - datetime.timedelta(days=5 * 365),
        label_visibility="collapsed",
    )
    as_of_active = as_of is not None and as_of < _today
    st.divider()
    with st.expander("⚖️ Score Weights", expanded=False):
        weights_sidebar()
    st.divider()
    st.caption(f"{len(available)}/7 categories loaded")

df = load_category(available[category])
if df is None or df.empty:
    st.warning("No data for this category.")
    st.stop()

navs, funds = load_navs(category)

# Parse custom benchmark CSV if uploaded
bench_nav = None
custom_benchmark_name = None
if uploaded is not None:
    if navs is None:
        st.sidebar.warning("NAV data not found — re-run analytics to enable custom benchmarks.")
    else:
        try:
            bench_nav = parse_benchmark_csv(uploaded)
            custom_benchmark_name = uploaded.name
            st.sidebar.success(f"Using: {uploaded.name}")
        except Exception as e:
            st.sidebar.error(f"Could not parse CSV: {e}")

# Apply as-of date (live recompute from pickled NAVs sliced to that date)
# or fall back to custom benchmark / Excel data
if as_of_active:
    if navs is None:
        st.sidebar.warning("NAV data not found — re-run analytics to enable as-of date queries.")
    else:
        as_of_ts = pd.Timestamp(as_of)
        sliced_navs = {t: s[s.index <= as_of_ts] for t, s in navs.items()}
        bench_sliced = bench_nav[bench_nav.index <= as_of_ts] if bench_nav is not None else None
        df = recompute_metrics(sliced_navs, funds, bench_sliced)
elif bench_nav is not None:
    df = recompute_metrics(navs, funds, bench_nav)
else:
    # Fill 1M/3M/6M from pkl NAVs if the Excel is from before those columns existed.
    df = augment_short_returns(df, navs, funds)

# Always recompute scores using the current slider weights (overrides stored Score).
df = add_scores(df, st.session_state.get("weights"))

with tab_explore:
    if as_of_active:
        label = f"**As-of {as_of.strftime('%d %b %Y')}** — metrics recomputed from historical NAV data."
        if custom_benchmark_name:
            label += f" Custom benchmark: {custom_benchmark_name}."
        st.info(label)
    elif custom_benchmark_name:
        st.info(f"**Custom benchmark active:** {custom_benchmark_name} — all metrics recalculated live.")
    c1, c2, c3, c4 = st.columns(4)
    top3y = df["3Y CAGR"].dropna()
    c1.metric("Funds", len(df))
    c2.metric("Avg 3Y CAGR", fmt_pct(top3y.mean()) if not top3y.empty else "—")
    c3.metric("Best 3Y CAGR", fmt_pct(top3y.max()) if not top3y.empty else "—")
    c4.metric("Avg Std Dev", fmt_pct(df["Std Dev"].dropna().mean()))
    st.divider()

    with st.expander("Filters", expanded=False):
        fc1, fc2 = st.columns(2)
        min_cagr_pct = fc1.slider("Min 3Y CAGR", -20, 50, -20, 1, format="%d%%")
        max_er_pct = fc2.slider("Max Expense Ratio", 0.0, 3.0, 3.0, 0.1, format="%.1f%%")
        search = st.text_input("Search fund name")

    min_cagr = min_cagr_pct / 100
    max_er = max_er_pct / 100
    filtered = df.copy()
    if min_cagr > -0.2:
        filtered = filtered[filtered["3Y CAGR"].fillna(-99) >= min_cagr]
    if max_er < 0.03:
        filtered = filtered[filtered["Exp Ratio"].fillna(99) <= max_er]
    if search:
        filtered = filtered[filtered["Fund Name"].str.contains(search, case=False, na=False)]

    sort_col = "Score" if "Score" in filtered.columns else "3Y CAGR"
    st.write(f"**{len(filtered)} funds** — sorted by {sort_col} ↓")
    display_table(filtered.sort_values(sort_col, ascending=False, na_position="last"))

with tab_charts:
    chart_cols = (["Score"] if "Score" in df.columns else []) + METRIC_COLS
    c1, c2 = st.columns(2)
    metric_bar = c1.selectbox("Bar chart metric", chart_cols, index=0)
    c2.write("")
    x_axis = c2.selectbox("Scatter X", chart_cols, index=chart_cols.index("Std Dev") if "Std Dev" in chart_cols else 1)
    y_axis = c2.selectbox("Scatter Y", chart_cols, index=chart_cols.index("3Y CAGR") if "3Y CAGR" in chart_cols else 0)
    bar_chart(df, metric_bar)
    st.divider()
    scatter_chart(df, x_axis, y_axis)

with tab_compare:
    compare_tab(df)

with tab_rerun:
    rerun_tab()
