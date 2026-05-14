"""
Generate a self-contained HTML report from analytics_output Excel files.
Run: python export_html.py
Output: mf_analytics_report.html  (single file, share via email/Drive/WhatsApp)
"""

from pathlib import Path
import openpyxl
import pandas as pd
import json

OUTPUT_DIR = Path("analytics_output")

CATEGORY_FILES = {
    "Large Cap":       "large_cap_fund_analytics_3yr.xlsx",
    "Large & Mid Cap": "large_and_mid_cap_fund_analytics_3yr.xlsx",
    "Flexi Cap":       "flexi_cap_fund_analytics_3yr.xlsx",
    "Multi Cap":       "multi_cap_fund_analytics_3yr.xlsx",
    "Focused":         "focused_fund_analytics_3yr.xlsx",
    "Mid Cap":         "mid_cap_fund_analytics_3yr.xlsx",
    "Small Cap":       "small_cap_fund_analytics_3yr.xlsx",
}

COLUMNS = ["Fund Name", "Score", "1Y CAGR", "3Y CAGR", "5Y CAGR",
           "Excess Return", "Jensen's Alpha", "Sortino", "Info Ratio",
           "Treynor", "Std Dev", "Max Drawdown", "Exp Ratio", "AUM (Cr)"]

PCT_COLS = {"1Y CAGR","3Y CAGR","5Y CAGR","Excess Return",
            "Jensen's Alpha","Std Dev","Max Drawdown","Exp Ratio"}


def load(filename):
    path = OUTPUT_DIR / filename
    if not path.exists():
        return None
    df = pd.read_excel(path, header=3, engine="openpyxl")
    df.columns = COLUMNS
    df = df.dropna(subset=["Fund Name"])
    df["Fund Name"] = df["Fund Name"].astype(str).str.strip()
    df = df[df["Fund Name"].str.len() > 0]
    for col in COLUMNS[1:]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df.sort_values("Score", ascending=False, na_position="last").reset_index(drop=True)


def fmt(val, col):
    if pd.isna(val):
        return "—"
    if col in PCT_COLS:
        return f"{val:.2%}"
    if col == "Score":
        return f"{val:.2f}"
    if col == "AUM (Cr)":
        return f"₹{val:,.0f}"
    return f"{val:.2f}"


def score_color(score):
    if pd.isna(score):
        return "#e0e0e0"
    if score >= 20:
        return "#1a9850"
    if score >= 12:
        return "#fee08b"
    return "#d73027"


def df_to_html(df):
    rows_html = ""
    for _, row in df.iterrows():
        score = row["Score"]
        sc = score_color(score)
        cells = f'<td class="fname" data-val="{row["Fund Name"]}">{row["Fund Name"]}</td>'
        dv = score if pd.notna(score) else ""
        cells += f'<td data-val="{dv}" style="background:{sc};color:{"#fff" if pd.notna(score) and (score >= 20 or score < 10) else "#333"};font-weight:700">{fmt(score, "Score")}</td>'
        for col in COLUMNS[2:]:
            val = row[col]
            cls = ""
            if col in PCT_COLS and pd.notna(val):
                cls = "pos" if val >= 0 else "neg"
            dv = val if pd.notna(val) else ""
            cells += f'<td class="{cls}" data-val="{dv}">{fmt(val, col)}</td>'
        rows_html += f"<tr>{cells}</tr>\n"
    return rows_html


# Build all category tables
categories_data = {}
for cat, fname in CATEGORY_FILES.items():
    df = load(fname)
    if df is not None:
        categories_data[cat] = df

# First category shown by default
first_cat = list(categories_data.keys())[0]

# Build tab buttons and panels
tab_buttons = ""
tab_panels = ""
for i, (cat, df) in enumerate(categories_data.items()):
    active = "active" if i == 0 else ""
    tab_buttons += f'<button class="tab-btn {active}" onclick="showTab(\'{cat}\')" id="btn-{cat}">{cat}</button>\n'

    rows = df_to_html(df)
    avg3y = df["3Y CAGR"].mean()
    top_fund = df.iloc[0]["Fund Name"] if len(df) > 0 else "—"
    top_score = df.iloc[0]["Score"] if len(df) > 0 else float("nan")

    header_cells = "".join(
        f'<th onclick="sortTable(this,\'tbl-{cat}\',{i})">{c}</th>'
        for i, c in enumerate(COLUMNS)
    )

    tab_panels += f"""
<div class="tab-panel {'active' if i == 0 else ''}" id="panel-{cat}">
  <div class="stats-bar">
    <div class="stat"><span class="stat-label">Funds</span><span class="stat-val">{len(df)}</span></div>
    <div class="stat"><span class="stat-label">Avg 3Y CAGR</span><span class="stat-val">{avg3y:.2%}</span></div>
    <div class="stat"><span class="stat-label">Top Fund</span><span class="stat-val small">{top_fund.split(" - ")[0]}</span></div>
    <div class="stat"><span class="stat-label">Top Score</span><span class="stat-val">{fmt(top_score, "Score")}</span></div>
  </div>
  <div class="search-wrap"><input type="text" placeholder="Search fund..." oninput="filterTable(this, '{cat}')"></div>
  <div class="table-wrap">
    <table id="tbl-{cat}">
      <thead><tr>{header_cells}</tr></thead>
      <tbody>{rows}</tbody>
    </table>
  </div>
</div>
"""

html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>MF Analytics Dashboard</title>
<style>
  * {{ box-sizing: border-box; margin: 0; padding: 0; }}
  body {{ font-family: Arial, sans-serif; background: #f4f6f9; color: #333; }}
  header {{ background: #1F4E79; color: #fff; padding: 18px 28px; }}
  header h1 {{ font-size: 22px; font-weight: 700; }}
  header p {{ font-size: 12px; opacity: .7; margin-top: 4px; }}
  .tabs {{ display: flex; flex-wrap: wrap; gap: 6px; padding: 16px 28px 0; background: #fff; border-bottom: 2px solid #e0e0e0; }}
  .tab-btn {{ padding: 8px 16px; border: none; border-radius: 6px 6px 0 0; background: #e8eef4; cursor: pointer; font-size: 13px; font-weight: 600; color: #555; }}
  .tab-btn.active {{ background: #1F4E79; color: #fff; }}
  .tab-panel {{ display: none; padding: 20px 28px; }}
  .tab-panel.active {{ display: block; }}
  .stats-bar {{ display: flex; gap: 16px; margin-bottom: 16px; flex-wrap: wrap; }}
  .stat {{ background: #fff; border-radius: 8px; padding: 12px 20px; box-shadow: 0 1px 4px rgba(0,0,0,.08); min-width: 130px; }}
  .stat-label {{ display: block; font-size: 11px; color: #888; text-transform: uppercase; letter-spacing: .5px; }}
  .stat-val {{ display: block; font-size: 20px; font-weight: 700; color: #1F4E79; margin-top: 2px; }}
  .stat-val.small {{ font-size: 13px; }}
  .search-wrap {{ margin-bottom: 10px; }}
  .search-wrap input {{ padding: 8px 14px; border: 1px solid #ccc; border-radius: 6px; width: 320px; font-size: 13px; }}
  .table-wrap {{ overflow-x: auto; border-radius: 8px; box-shadow: 0 1px 6px rgba(0,0,0,.08); }}
  table {{ border-collapse: collapse; width: 100%; background: #fff; font-size: 12.5px; }}
  thead tr {{ background: #1F4E79; color: #fff; }}
  th {{ padding: 10px 8px; text-align: center; font-size: 11px; white-space: nowrap; cursor: pointer; user-select: none; }}
  th:hover {{ background: #2e6da4; }}
  th.sort-asc::after {{ content: " ▲"; font-size: 9px; }}
  th.sort-desc::after {{ content: " ▼"; font-size: 9px; }}
  td {{ padding: 8px 8px; text-align: center; border-bottom: 1px solid #f0f0f0; }}
  td.fname {{ text-align: left; min-width: 220px; max-width: 320px; font-weight: 500; }}
  tr:nth-child(even) td:not(:nth-child(2)) {{ background: #f7fafd; }}
  tr:hover td {{ background: #eaf2fb !important; }}
  td.pos {{ color: #1a9850; }}
  td.neg {{ color: #d73027; }}
  .hidden {{ display: none; }}
</style>
</head>
<body>
<header>
  <h1>📊 Mutual Fund Analytics Dashboard</h1>
  <p>3Y risk-adjusted performance · Rf = 7% · Score = 100 ÷ weighted avg rank · Source: Yahoo Finance</p>
</header>
<div class="tabs">
{tab_buttons}
</div>
{tab_panels}
<script>
function showTab(cat) {{
  document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.tab-btn').forEach(b => b.classList.remove('active'));
  document.getElementById('panel-' + cat).classList.add('active');
  document.getElementById('btn-' + cat).classList.add('active');
}}
function filterTable(input, cat) {{
  const q = input.value.toLowerCase();
  document.querySelectorAll('#tbl-' + cat + ' tbody tr').forEach(row => {{
    const name = row.cells[0].textContent.toLowerCase();
    row.classList.toggle('hidden', !name.includes(q));
  }});
}}

const sortState = {{}};
function sortTable(th, tblId, colIdx) {{
  const tbl = document.getElementById(tblId);
  const key = tblId + '_' + colIdx;
  const asc = sortState[key] !== true;
  sortState[key] = asc;
  tbl.querySelectorAll('th').forEach(t => t.classList.remove('sort-asc','sort-desc'));
  th.classList.add(asc ? 'sort-asc' : 'sort-desc');
  const rows = Array.from(tbl.tBodies[0].rows);
  rows.sort((a, b) => {{
    const av = a.cells[colIdx].getAttribute('data-val');
    const bv = b.cells[colIdx].getAttribute('data-val');
    const an = parseFloat(av), bn = parseFloat(bv);
    if (!isNaN(an) && !isNaN(bn)) return asc ? an - bn : bn - an;
    if (av === '—' && bv !== '—') return 1;
    if (bv === '—' && av !== '—') return -1;
    return asc ? av.localeCompare(bv) : bv.localeCompare(av);
  }});
  rows.forEach(r => tbl.tBodies[0].appendChild(r));
}}
</script>
</body>
</html>
"""

out = Path("mf_analytics_report.html")
out.write_text(html, encoding="utf-8")
print(f"Done → {out.resolve()}")
print(f"File size: {out.stat().st_size / 1024:.0f} KB")
