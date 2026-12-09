"""Bareilly City Vidhan Sabha - Data Analysis Dashboard.
Run:  streamlit run app.py

Folder layout (next to this file):
    Both_Data/Both_Main.xlsx            sheets: Both_Master, People
        -> used ONLY by "Booth Analysis"
    Ward_Data/main_form.xlsx            sheets: Ward_Master, ward_caste,
                                        Ward_Election, Ward_Influential_Persons,
                                        all_booths  (Ward_Number, Both_Number, Male, Femal, Total_Vote)
    Ward_Data/survey_google_form.xlsx   sheet : Sheet1 (public survey)
        -> used ONLY by "Ward Analysis" and "Ward Overview"

Needs: streamlit, pandas, openpyxl
"""
import html
import warnings
import numbers
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

import sys

warnings.filterwarnings("ignore", message="Parsing dates in")

sys.path.insert(0, str(Path(__file__).resolve().parent))  # find pdf_export.py next to this file
PDF_ERROR = ""
try:
    import pdf_export  # needs: pip install reportlab
except Exception as _pdf_exc:  # noqa: BLE001
    pdf_export = None
    PDF_ERROR = f"{type(_pdf_exc).__name__}: {_pdf_exc}"

st.set_page_config(
    page_title="Bareilly City Vidhan Sabha - Data Analysis Dashboard",
    page_icon="🗳️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

BASE = Path(__file__).resolve().parent
BOOTH_FILE = BASE / "Both_Data" / "Both_Main.xlsx"          # Booth Analysis
WARD_FILE = BASE / "Ward_Data" / "main_form.xlsx"           # Ward Analysis
SURVEY_FILE = BASE / "Ward_Data" / "survey_google_form.xlsx"  # Ward Analysis

PER_PAGE = 24
GRID = 4
NA = "Not Available"

# ------------------------------------------------------------------
# Styling
# ------------------------------------------------------------------
CSS = """
<style>
@import url('https://fonts.googleapis.com/css2?family=Hind:wght@400;500;600;700&display=swap');

:root{
  --ink:#0F1B2D; --muted:#5B6778; --line:#DCE3EC; --bg:#EEF2F8;
  --card:#FFFFFF; --accent:#C2570C; --accent2:#F08A3C; --accent-soft:#FCEBDD;
  --blue:#1F4E79; --blue2:#3B82C4; --teal:#0E7C66; --violet:#6D3FD0;
  --shadow:0 1px 2px rgba(15,27,45,.06), 0 6px 18px rgba(15,27,45,.06);
  --shadow-lg:0 4px 8px rgba(15,27,45,.08), 0 14px 30px rgba(15,27,45,.12);
}
.stApp{ background:linear-gradient(180deg,#E6ECF6 0%, #F2F5FA 260px, #F2F5FA 100%); }
.stApp, .stApp p, .stApp label, .stApp button, .stApp input,
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp td, .stApp th{
  font-family:'Hind', system-ui, sans-serif;
}
[data-testid="stToolbar"], #MainMenu, footer{ display:none !important; }
header[data-testid="stHeader"]{ background:transparent; height:0; }
.block-container{ padding-top:1.2rem; padding-bottom:3rem; max-width:1280px; }
::-webkit-scrollbar{ width:9px; height:9px; }
::-webkit-scrollbar-thumb{ background:#C5CEDA; border-radius:6px; }
::-webkit-scrollbar-thumb:hover{ background:#9FACBD; }

/* Banner */
.banner{
  position:relative; overflow:hidden; color:#fff; border-radius:16px;
  padding:26px 32px 24px; margin-bottom:16px;
  background:linear-gradient(115deg,#0A1630 0%, #14325A 55%, #1F4E79 100%);
  box-shadow:var(--shadow-lg);
}
.banner::before{
  content:""; position:absolute; right:-70px; top:-90px; width:300px; height:300px; border-radius:50%;
  background:radial-gradient(circle at 35% 35%, rgba(240,138,60,.55), rgba(240,138,60,0) 68%);
}
.banner::after{
  content:""; position:absolute; left:0; right:0; bottom:0; height:5px;
  background:linear-gradient(90deg,var(--accent),var(--accent2) 45%, var(--blue2));
}
.banner h1{ position:relative; color:#fff; font-size:1.85rem; margin:0; padding:0; font-weight:700; letter-spacing:-.015em; }
.banner p{ position:relative; margin:6px 0 0; color:#C3CFE0; font-size:1rem; }

/* Generic text */
.muted{ color:var(--muted); }
.page-title{ font-size:1.65rem; font-weight:700; color:var(--ink); margin:2px 0 6px; letter-spacing:-.01em; }
.section-h{ font-size:1.15rem; font-weight:700; color:var(--ink); margin:26px 0 12px; display:flex; align-items:center; gap:10px; }
.section-h::before{ content:""; width:6px; height:1.15em; border-radius:3px; background:linear-gradient(180deg,var(--accent2),var(--accent)); }
.crumbs{ color:var(--muted); font-size:.9rem; margin:10px 0 6px; }
.crumbs b{ color:var(--ink); font-weight:600; }

/* Tiles: each one gets its own colour */
.tile{
  position:relative; background:var(--card); border:1px solid var(--line); border-radius:14px;
  padding:16px 18px 14px; box-shadow:var(--shadow); overflow:hidden; transition:transform .15s, box-shadow .15s;
}
.tile::before{ content:""; position:absolute; left:0; top:0; right:0; height:4px; background:var(--tc,var(--accent)); }
.tile:hover{ transform:translateY(-2px); box-shadow:var(--shadow-lg); }
.tile .v{ font-size:2rem; font-weight:700; color:var(--ink); line-height:1.1; letter-spacing:-.02em; }
.tile .l{ color:var(--muted); font-size:.88rem; margin-top:3px; text-transform:uppercase; letter-spacing:.04em; font-weight:500; }
.tile.t0{ --tc:#C2570C; } .tile.t1{ --tc:#1F4E79; } .tile.t2{ --tc:#0E7C66; }
.tile.t3{ --tc:#6D3FD0; } .tile.t4{ --tc:#B45309; } .tile.t5{ --tc:#0369A1; }

/* Panels */
.panel{
  background:var(--card); border:1px solid var(--line); border-radius:14px;
  padding:16px 20px; margin-bottom:16px; box-shadow:var(--shadow);
}
.panel h3{
  margin:0 0 12px; padding:0 0 0 10px; font-size:1.05rem; font-weight:700; color:var(--ink);
  border-left:4px solid var(--accent); line-height:1.25;
}
.kv{ display:flex; justify-content:space-between; gap:14px; padding:8px 0; border-bottom:1px solid #EDF1F6; font-size:.95rem; }
.kv:last-child{ border-bottom:0; }
.kv span:first-child{ color:var(--muted); }
.kv span:last-child{ color:var(--ink); font-weight:600; text-align:right; }

.problem{ border-left:4px solid var(--accent); background:linear-gradient(90deg,#FFF3E8,#FFFAF5); padding:10px 14px; border-radius:0 10px 10px 0; margin-bottom:8px; }
.problem small{ color:var(--muted); display:block; text-transform:uppercase; letter-spacing:.04em; font-size:.72rem; }
.problem div{ font-weight:600; color:var(--ink); }

.comment{ background:linear-gradient(135deg,#FFF1E3,#FCEBDD); border:1px solid #F3C9A6; border-left:6px solid var(--accent);
  border-radius:14px; padding:16px 20px; margin-bottom:16px; box-shadow:var(--shadow); }
.comment h3{ margin:0 0 6px; padding:0; font-size:1.05rem; color:#7A3606; }
.comment p{ margin:0; color:var(--ink); font-size:1.02rem; }

.chip{ display:inline-flex; align-items:center; gap:8px; border:1px solid var(--line); border-radius:999px;
  padding:5px 16px; font-weight:700; font-size:1.05rem; background:#fff; color:var(--ink); box-shadow:0 1px 3px rgba(15,27,45,.08); }
.chip i{ width:11px; height:11px; border-radius:50%; display:inline-block; box-shadow:0 0 0 3px rgba(15,27,45,.06); }
.chip.sm{ font-size:.88rem; padding:2px 11px; }

/* Tables */
.tbl-wrap{ overflow-x:auto; }
.tbl{ width:100%; border-collapse:separate; border-spacing:0; font-size:.93rem; }
.tbl th{
  text-align:left; color:var(--muted); font-weight:600; font-size:.78rem; text-transform:uppercase; letter-spacing:.05em;
  background:#F4F7FB; border-bottom:2px solid var(--line); padding:9px 10px; white-space:nowrap;
}
.tbl th:first-child{ border-radius:8px 0 0 0; } .tbl th:last-child{ border-radius:0 8px 0 0; }
.tbl td{ padding:9px 10px; border-bottom:1px solid #EDF1F6; color:var(--ink); vertical-align:top; transition:background .1s; }
.tbl tr:nth-child(even) td{ background:#FAFBFD; }
.tbl tr:hover td{ background:#FFF4EA; }
.tbl td.rank{ font-weight:700; color:var(--accent); width:56px; }
.tbl tr.total td{ font-weight:700; background:#FCEBDD; border-top:2px solid var(--accent); }

/* Bars */
.bar-row{ display:grid; grid-template-columns:minmax(110px,42%) 1fr 70px; gap:12px; align-items:center; margin:9px 0; font-size:.93rem; color:var(--ink); }
.bar{ height:11px; background:#E8EDF4; border-radius:6px; overflow:hidden; }
.bar > div{ height:100%; border-radius:6px; background:linear-gradient(90deg,var(--blue),var(--blue2)); }
.panel .bar-row:first-of-type .bar > div{ background:linear-gradient(90deg,var(--accent),var(--accent2)); }
.bar-row b{ text-align:right; }

.scroll{ max-height:560px; overflow:auto; border-radius:10px; }
.scroll .tbl th{ position:sticky; top:0; z-index:1; }
.tbl.wrap td{ min-width:120px; }
.tbl td.nw{ white-space:nowrap; }
.tbl td.num{ text-align:right; font-variant-numeric:tabular-nums; white-space:nowrap; }
.tbl th.num{ text-align:right; }
.tbl .bar{ min-width:90px; }
.empty{ background:#fff; border:2px dashed var(--line); border-radius:14px; padding:30px; text-align:center; color:var(--muted); }

/* Buttons: base = card style */
div[data-testid="stButton"] > button{
  border-radius:12px; border:1px solid var(--line); border-left:4px solid var(--blue2); background:#fff; color:var(--ink);
  padding:12px 16px; min-height:90px; height:auto; line-height:1.45; box-shadow:var(--shadow);
  white-space:pre-line; justify-content:flex-start; text-align:left;
  transition:border-color .15s, box-shadow .15s, transform .15s;
}
div[data-testid="stButton"] > button > div{ justify-content:flex-start; width:100%; }
div[data-testid="stButton"] > button p{ text-align:left; margin:0; white-space:pre-line; }
div[data-testid="stButton"] > button:hover{
  border-color:var(--accent); border-left-color:var(--accent); color:var(--ink);
  box-shadow:var(--shadow-lg); transform:translateY(-2px);
}
div[data-testid="stButton"] > button:focus-visible{ outline:3px solid var(--blue); outline-offset:2px; }
div[data-testid="stButton"] > button:disabled{ opacity:.45; transform:none; }

/* Primary = active nav */
div[data-testid="stButton"] > button[kind="primary"],
div[data-testid="stButton"] > button[data-testid="stBaseButton-primary"]{
  background:linear-gradient(135deg,#0F1B2D,#1F4E79); border-color:#0F1B2D; border-left-color:var(--accent2); color:#fff;
}
div[data-testid="stButton"] > button[kind="primary"] p,
div[data-testid="stButton"] > button[data-testid="stBaseButton-primary"] p{ color:#fff; }

/* Nav / control buttons: compact pills */
[class*="st-key-nav_"] button, [class*="st-key-ctl_"] button{
  min-height:44px; justify-content:center; text-align:center; border-left-width:1px; border-radius:999px; box-shadow:none;
  font-weight:600;
}
[class*="st-key-nav_"] button > div, [class*="st-key-ctl_"] button > div{ justify-content:center; }
[class*="st-key-nav_"] button p, [class*="st-key-ctl_"] button p{ text-align:center; }
[class*="st-key-nav_"] button:hover, [class*="st-key-ctl_"] button:hover{ border-left-color:var(--accent); }

/* Home action cards */
[class*="st-key-card_"] button{
  min-height:180px; padding:26px 28px; border-left:8px solid var(--accent);
  background:linear-gradient(135deg,#FFFFFF 55%,#FFF4EA);
}
.st-key-card_wards button{ border-left-color:var(--blue); background:linear-gradient(135deg,#FFFFFF 55%,#EAF2FB); }
.st-key-card_overview button{ border-left-color:var(--teal); background:linear-gradient(135deg,#FFFFFF 55%,#E7F6F2); }
[class*="st-key-card_"] button p::first-line{ font-size:1.55rem; font-weight:700; }

/* Download (PDF) buttons */
div[data-testid="stDownloadButton"] > button{
  border:0; border-radius:999px; min-height:44px; padding:8px 20px; font-weight:700; color:#fff;
  background:linear-gradient(135deg,var(--accent),var(--accent2)); box-shadow:0 4px 12px rgba(194,87,12,.35);
  transition:transform .15s, box-shadow .15s;
}
div[data-testid="stDownloadButton"] > button p{ color:#fff; font-weight:700; }
div[data-testid="stDownloadButton"] > button:hover{ transform:translateY(-2px); box-shadow:0 8px 18px rgba(194,87,12,.45); color:#fff; }
[class*="st-key-sv_dl_"] button{ background:linear-gradient(135deg,var(--blue),var(--blue2)); box-shadow:0 4px 12px rgba(31,78,121,.35); }

/* Inputs, expanders, checkboxes */
div[data-testid="stTextInput"] input{
  border-radius:999px; border:1px solid var(--line); background:#fff; min-height:44px; font-size:1rem; padding-left:16px;
  box-shadow:var(--shadow);
}
div[data-testid="stTextInput"] input:focus{ border-color:var(--blue); box-shadow:0 0 0 3px rgba(31,78,121,.18); }
div[data-testid="stSelectbox"] > div > div{ border-radius:10px; }
div[data-testid="stExpander"]{ border:1px solid var(--line); border-radius:14px; background:#fff; box-shadow:var(--shadow); overflow:hidden; }
div[data-testid="stExpander"] summary{ font-weight:600; }
div[data-testid="stCheckbox"] label p{ font-weight:600; }
div[data-testid="stVegaLiteChart"], div[data-testid="stArrowVegaLiteChart"]{
  background:#fff; border:1px solid var(--line); border-radius:14px; padding:12px; box-shadow:var(--shadow);
}

@media (max-width:900px){
  .banner{ padding:20px 20px 18px; } .banner h1{ font-size:1.4rem; }
  .tile .v{ font-size:1.5rem; } .page-title{ font-size:1.3rem; }
}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)


# ------------------------------------------------------------------
# Small helpers
# ------------------------------------------------------------------
def txt(value, default=NA):
    """Plain text for any cell; blanks/NaN become `default`."""
    if value is None:
        return default
    try:
        if pd.isna(value):
            return default
    except (TypeError, ValueError):
        pass
    s = str(value).strip()
    return default if s.lower() in ("", "nan", "none", "nat") else s


def esc(value, default=NA):
    return html.escape(txt(value, default))


def md_escape(s):
    """Escape markdown characters so names can't turn into bold/italic/LaTeX."""
    return re.sub(r"([*_`\[\]~$#<>])", r"\\\1", str(s))


def clean_id(v):
    """101.0 -> '101'."""
    return re.sub(r"\.0+$", "", txt(v, ""))


def norm(s):
    """'Booth_Number' / 'booth number' -> 'boothnumber'."""
    return re.sub(r"[\s_]+", "", str(s).lower())


def pretty(col):
    s = re.sub(r"[_\s]+", " ", str(col)).strip()
    return s[:1].upper() + s[1:]


def to_num(v):
    s = txt(v, "").replace(",", "")
    try:
        return float(s) if s else None
    except ValueError:
        return None


def fmt_num(v, default=NA):
    n = to_num(v)
    return default if n is None else f"{int(round(n)):,}"


def fmt_n(v):
    """Number (or None) -> '1,234' or a dash."""
    return "—" if v is None else f"{int(round(v)):,}"


def sum_col(df, col):
    return sum(int(to_num(v) or 0) for v in df[col]) if col and len(df) else 0


def clean_mobile(v):
    """7.02E+09 / 9568815555.0 -> '9568815555'; masked text like '98xxxx' is kept as is."""
    s = txt(v, "")
    if s and re.fullmatch(r"[\d.]+(e\+?\d+)?", s.lower()):
        n = to_num(s)
        if n is not None:
            return str(int(round(n)))
    return s


def sort_key(value):
    """Never raises TypeError: 101 < 101A < 102 < alphabetic ids."""
    s = str(value).strip()
    m = re.match(r"^(\d+)(.*)$", s)
    if m:
        return (0, int(m.group(1)), m.group(2).lower())
    return (1, 0, s.lower())


def ward_parts(ward):
    """'49 Shastri Nagar' or 'Ward 49 Shastri Nagar' -> ('49', 'Shastri Nagar')."""
    m = re.match(r"^\s*(?:ward\s*[-:.]?\s*)?(\d+)\s*[-:.]?\s*(.*)$", ward, re.I)
    if m:
        return m.group(1), (m.group(2).strip() or NA)
    return "", ward


def ward_sort(ward):
    num, _ = ward_parts(ward)
    return (0, int(num), ward.lower()) if num else (1, 0, ward.lower())


def ward_key(v):
    """'Ward 37', 37, 37.0, '37' -> '37' (used to link the Ward_Data sheets)."""
    s = txt(v, "")
    m = re.search(r"\d+", s)
    return str(int(m.group())) if m else s.lower()


def parse_dates(series):
    """Handles real dates, text dates (dd-mm-yyyy) and Excel serial numbers like 46063."""
    base = pd.Timestamp("1899-12-30")

    def one(v):
        if v is None:
            return pd.NaT
        if isinstance(v, datetime):
            return pd.Timestamp(v)
        if isinstance(v, numbers.Real) and not isinstance(v, bool):
            return pd.NaT if pd.isna(v) else base + pd.Timedelta(days=float(v))
        s = str(v).strip()
        if re.fullmatch(r"\d{5}(\.0+)?", s):
            return base + pd.Timedelta(days=float(s))
        return pd.to_datetime(s, errors="coerce", dayfirst=True)

    return pd.to_datetime(series.map(one), errors="coerce")


def fmt_date(value):
    d = pd.to_datetime(value, errors="coerce")
    return NA if pd.isna(d) else d.strftime("%d-%m-%Y")


PARTY_COLORS = {
    "bjp": "#E8741E", "sp": "#C62828", "bsp": "#1D4ED8",
    "inc": "#0E7C66", "congress": "#0E7C66",
}


def party_chip(party, small=False):
    tokens = set(re.split(r"[^a-z]+", str(party).lower()))
    color = next((c for k, c in PARTY_COLORS.items() if k in tokens), "#64748B")
    cls = "chip sm" if small else "chip"
    return f'<span class="{cls}"><i style="background:{color}"></i>{esc(party)}</span>'


def bars_html(series, limit=8):
    if series is None or len(series) == 0:
        return '<p class="muted">Data not available</p>'
    top = series.head(limit)
    peak = max(int(top.iloc[0]), 1)
    rows = []
    for label, n in top.items():
        rows.append(
            f'<div class="bar-row"><span>{esc(label)}</span>'
            f'<div class="bar"><div style="width:{int(n) / peak * 100:.0f}%"></div></div>'
            f"<b>{int(n):,}</b></div>"
        )
    return "".join(rows)


def share_table(head, series, extra_head=None, extra=None):
    """Ranked table: label, votes, % share and a bar. `extra` = {label: text} adds one more column."""
    total = max(int(series.sum()), 1)
    peak = max(int(series.max()), 1)
    rows = ""
    for n, (label, v) in enumerate(series.items(), 1):
        ex = f"<td class='num'>{esc(extra.get(label, '-'))}</td>" if extra is not None else ""
        rows += (
            f"<tr><td class='rank'>{n}</td><td>{esc(label)}</td><td class='num'>{int(v):,}</td>"
            f"<td class='num'>{v / total * 100:.1f}%</td>{ex}"
            f"<td><div class='bar'><div style='width:{v / peak * 100:.0f}%'></div></div></td></tr>"
        )
    exh = f"<th class='num'>{html.escape(extra_head)}</th>" if extra is not None else ""
    return (
        f'<div class="tbl-wrap"><table class="tbl"><tr><th>#</th><th>{html.escape(head)}</th>'
        f'<th class="num">Votes</th><th class="num">Share</th>{exh}<th></th></tr>{rows}</table></div>'
    )


def kv_html(pairs):
    return "".join(
        f'<div class="kv"><span>{esc(k)}</span><span>{esc(v)}</span></div>' for k, v in pairs
    )


def panel(title, body_html):
    st.markdown(f'<div class="panel"><h3>{html.escape(title)}</h3>{body_html}</div>', unsafe_allow_html=True)


def empty_state(message):
    st.markdown(f'<div class="empty">{html.escape(message)}</div>', unsafe_allow_html=True)


def crumbs(parts):
    items = [f"<b>{html.escape(p)}</b>" if i == len(parts) - 1 else html.escape(p) for i, p in enumerate(parts)]
    st.markdown(f'<div class="crumbs">{" / ".join(items)}</div>', unsafe_allow_html=True)


def tiles(stats):
    for i, (col, (label, value)) in enumerate(zip(st.columns(len(stats)), stats)):
        shown = f"{value:,}" if isinstance(value, int) else html.escape(str(value))
        col.markdown(f'<div class="tile t{i % 6}"><div class="v">{shown}</div><div class="l">{html.escape(label)}</div></div>',
                     unsafe_allow_html=True)


def tally(df, columns):
    """Count how often each non-blank value appears across the given columns."""
    values = []
    for col in columns:
        values += [txt(v, "") for v in df[col]]
    values = [v for v in values if v]
    return pd.Series(values, dtype=object).value_counts() if values else pd.Series(dtype=int)


def dist(df, col, split=False):
    """Value counts of one column. split=True counts each comma-separated choice separately."""
    if not col or col not in df.columns:
        return pd.Series(dtype=int)
    vals = []
    for v in df[col]:
        t = txt(v, "")
        if not t:
            continue
        vals += [p.strip() for p in t.split(",") if p.strip()] if split else [t]
    return pd.Series(vals, dtype=object).value_counts() if vals else pd.Series(dtype=int)


def mval(row, col, default=NA):
    """Cell of a (possibly missing) row/column as text."""
    if row is None or not col:
        return default
    return txt(row[col], default)


# ------------------------------------------------------------------
# Excel reading
# ------------------------------------------------------------------
def stamp(path):
    """File modified-time: editing the Excel file automatically refreshes the cache."""
    try:
        return path.stat().st_mtime
    except OSError:
        return 0


def read_sheet(path, sheet, required=True):
    if not path.exists():
        if required:
            raise FileNotFoundError(f"File not found: {path}")
        return pd.DataFrame()
    xl = pd.ExcelFile(path)
    match = next((n for n in xl.sheet_names if norm(n) == norm(sheet)), None)
    if match is None:
        if required:
            raise ValueError(f"Sheet '{sheet}' not found in {path.name} (found: {', '.join(xl.sheet_names)})")
        return pd.DataFrame()
    df = xl.parse(match, dtype=object)
    df.columns = df.columns.astype(str).str.strip()
    return df.dropna(how="all").reset_index(drop=True)


def pick(df, names):
    """First column whose name matches (ignoring case, spaces and underscores)."""
    lookup = {norm(c): c for c in df.columns}
    for n in names:
        if norm(n) in lookup:
            return lookup[norm(n)]
    return None


def pick_prefix(df, prefixes):
    """First column whose name STARTS with one of the prefixes (for long/truncated headers)."""
    for p in prefixes:
        for c in df.columns:
            if norm(c).startswith(norm(p)):
                return c
    return None


# ------------------------------------------------------------------
# BOOTH data  (Both_Data/Both_Main.xlsx)
# ------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def _load_booths(_stamp):
    booths = read_sheet(BOOTH_FILE, "Both_Master")
    team = read_sheet(BOOTH_FILE, "People", required=False)

    cols = {
        "booth": pick(booths, ["Booth Number"]),
        "zone": pick(booths, ["Zone"]),
        "ward": pick(booths, ["Ward"]),
        "party": pick(booths, ["Influnlce", "Influence", "Party Influence"]),
        "remark": pick(booths, ["Important", "Special Comment", "Remarks"]),
        "exec": pick(booths, ["Survey Executive"]),
        "date": pick(booths, ["Date"]),
        "name": pick(booths, ["Booth Name", "Booth Location", "Location", "Booth Address", "Address"]),
        "assembly": pick(booths, ["Vidhan Sabha"]),
        "problems": [c for c in booths.columns if re.match(r"^problem\s*_?\d*$", c, re.I)],
        "castes": sorted(
            [c for c in booths.columns if re.match(r"^caste\s*_?\d+$", c, re.I)],
            key=lambda c: int(re.sub(r"\D", "", c)),
        ),
        "t_booth": pick(team, ["Booth Number"]),
        "t_name": pick(team, ["Name"]),
        "t_role": pick(team, ["Role"]),
        "t_caste": pick(team, ["Caste"]),
        "t_addr": pick(team, ["Address"]),
        "t_mobile": pick(team, ["Mobile Number", "Mobile"]),
    }
    if not cols["booth"]:
        raise ValueError("Sheet 'Both_Master' needs a 'Booth Number' column.")

    booths = booths[booths[cols["booth"]].map(lambda v: txt(v, "") != "")].reset_index(drop=True)
    booths["_booth"] = booths[cols["booth"]].map(clean_id)
    booths["_zone"] = booths[cols["zone"]].map(lambda v: txt(v, "Zone not specified")) if cols["zone"] else "Zone not specified"
    booths["_ward"] = booths[cols["ward"]].map(lambda v: txt(v, "Ward not specified")) if cols["ward"] else "Ward not specified"
    booths["_party"] = booths[cols["party"]].map(txt) if cols["party"] else NA
    booths["_date"] = parse_dates(booths[cols["date"]]) if cols["date"] else pd.NaT
    booths["_name"] = booths[cols["name"]].map(lambda v: txt(v, "")) if cols["name"] else ""
    booths["_search"] = (
        booths["_booth"] + " " + booths["_ward"] + " " + booths["_zone"] + " " + booths["_name"]
    ).str.lower()

    if cols["t_booth"]:
        team = team[team[cols["t_booth"]].map(lambda v: txt(v, "") != "")].reset_index(drop=True)
        team["_booth"] = team[cols["t_booth"]].map(clean_id)
    else:
        team["_booth"] = ""
    if cols["t_mobile"]:
        team[cols["t_mobile"]] = team[cols["t_mobile"]].map(clean_id)

    return booths, team, cols


def booth_data():
    return _load_booths(stamp(BOOTH_FILE))


# ------------------------------------------------------------------
# WARD data  (Ward_Data/main_form.xlsx + Ward_Data/survey_google_form.xlsx)
# ------------------------------------------------------------------
@st.cache_resource(show_spinner=False)
def _load_wards(_stamp_main, _stamp_survey):
    master = read_sheet(WARD_FILE, "Ward_Master")
    caste = read_sheet(WARD_FILE, "ward_caste", required=False)
    election = read_sheet(WARD_FILE, "Ward_Election", required=False)
    persons = read_sheet(WARD_FILE, "Ward_Influential_Persons", required=False)
    wbooths = read_sheet(WARD_FILE, "all_booths", required=False)
    survey = read_sheet(SURVEY_FILE, "Sheet1", required=False)

    cols = {
        "no": pick(master, ["Ward_No", "Ward Number"]),
        "name": pick(master, ["Ward_Name", "Ward Name"]),
        "zone": pick(master, ["Mandal_Zone", "Zone", "Mandal"]),
        "district": pick(master, ["District"]),
        "assembly": pick(master, ["Vidhan_Sabha"]),
        "booths": pick(master, ["Total_Booth", "Total_Booths"]),
        "female": pick(master, ["Female_Voters"]),
        "male": pick(master, ["Male_Voters"]),
        "total": pick(master, ["Total_Voters"]),
        "party": pick(master, ["Current_Party"]),
        "problems": pick(master, ["Main_Problems", "Main_Problem"]),
        "date": pick(master, ["Survey_Date"]),
        "exec": pick(master, ["Survey_Executive"]),
        "c_no": pick(caste, ["Ward_Number", "Ward_No"]),
        "c_religion": pick(caste, ["Religion"]),
        "c_caste": pick(caste, ["Caste"]),
        "c_total": pick(caste, ["Total"]),
        "e_no": pick(election, ["Ward_No", "Ward_Number"]),
        "e_party": pick(election, ["Party"]),
        "e_votes": pick_prefix(election, ["Vote_Count", "Votes"]),
        "p_no": pick(persons, ["Ward_No", "Ward_Number"]),
        "p_name": pick(persons, ["Name"]),
        "p_desig": pick(persons, ["Designation"]),
        "p_mobile": pick(persons, ["Mobile", "Mobile Number"]),
        "p_comm": pick(persons, ["Community", "Caste"]),
        "p_party": pick(persons, ["Party"]),
        # all_booths sheet (booth-wise voters of every ward)
        "b_no": pick(wbooths, ["Ward_Number", "Ward_No"]),
        "b_booth": pick(wbooths, ["Both_Number", "Booth_Number", "Booth_No", "Booth Number"]),
        "b_male": pick(wbooths, ["Male", "Male_Voters"]),
        "b_female": pick(wbooths, ["Femal", "Female", "Female_Voters"]),
        "b_total": pick(wbooths, ["Total_Vote", "Total_Votes", "Total_Voters", "Total"]),
    }
    if not cols["no"]:
        raise ValueError("Sheet 'Ward_Master' needs a 'Ward_No' column.")

    def keyed(df, col):
        df["_no"] = df[col].map(ward_key) if col else ""
        return df[df["_no"] != ""].reset_index(drop=True)

    master = keyed(master, cols["no"])
    master["_date"] = parse_dates(master[cols["date"]]) if cols["date"] else pd.NaT
    caste = keyed(caste, cols["c_no"])
    election = keyed(election, cols["e_no"])
    persons = keyed(persons, cols["p_no"])
    wbooths = keyed(wbooths, cols["b_no"])

    # Public survey (Google Form) - header names are long, so match by prefix
    scols = {
        "ward": pick(survey, ["Ward"]),
        "name": pick(survey, ["Name"]),
        "mobile": pick(survey, ["Number", "Mobile", "Mobile Number", "Phone"]),
        "booth": pick_prefix(survey, ["Booth_Num", "Booth"]),
        "sat": pick_prefix(survey, ["satisfied"]),
        "know": pick_prefix(survey, ["anupam"]),
        "how": pick_prefix(survey, ["how_ap"]),
        "issue": pick_prefix(survey, ["most_critical"]),
        "dev": pick_prefix(survey, ["development"]),
        "resolved": pick_prefix(survey, ["resolved"]),
        "sugg": pick_prefix(survey, ["suggest"]),
        "caste": pick(survey, ["Caste"]),
        "exec": pick_prefix(survey, ["Survey_Exec"]),
    }
    survey = keyed(survey, scols["ward"])

    return dict(
        master=master, m_idx=master.drop_duplicates("_no").set_index("_no", drop=False),
        caste=caste, election=election, persons=persons, booths=wbooths, survey=survey,
        cols=cols, scols=scols,
    )


def ward_data():
    return _load_wards(stamp(WARD_FILE), stamp(SURVEY_FILE))


def ward_numbers(WD, key):
    """(male, female, total) voters of a ward. Ward_Master first, all_booths sheet as a fallback."""
    c = WD["cols"]
    row = WD["m_idx"].loc[key] if key in WD["m_idx"].index else None
    male, female, total = (to_num(mval(row, c[k], "")) for k in ("male", "female", "total"))
    bs = WD["booths"][WD["booths"]["_no"] == key]
    if len(bs):
        if male is None and c["b_male"]:
            male = sum_col(bs, c["b_male"])
        if female is None and c["b_female"]:
            female = sum_col(bs, c["b_female"])
        if total is None and c["b_total"]:
            total = sum_col(bs, c["b_total"])
    if total is None and (male is not None or female is not None):
        total = (male or 0) + (female or 0)
    return male, female, total


def ward_catalog():
    """One summary dict per ward (Ward_Master, all_booths or survey)."""
    WD = ward_data()
    c, m_idx, S = WD["cols"], WD["m_idx"], WD["survey"]
    counts = S["_no"].value_counts()
    bcount = WD["booths"]["_no"].value_counts()
    keys = {k for k in list(m_idx.index) + list(S["_no"]) + list(WD["booths"]["_no"]) if k}
    out = []
    for k in keys:
        row = m_idx.loc[k] if k in m_idx.index else None
        name = mval(row, c["name"])
        booths = fmt_num(mval(row, c["booths"]))
        if booths == NA and k in bcount.index:
            booths = f"{int(bcount[k]):,}"
        out.append(dict(
            key=k,
            label=f"Ward {k}" if k.isdigit() else k,
            name=name,
            booths=booths,
            party=mval(row, c["party"]),
            responses=int(counts.get(k, 0)),
            search=f"ward {k} {name} {mval(row, c['zone'], '')}".lower(),
        ))
    return sorted(out, key=lambda w: (0, int(w["key"]), "") if w["key"].isdigit() else (1, 0, w["key"]))


# ------------------------------------------------------------------
# PDF export (pdf_export.py, needs: pip install reportlab)
# ------------------------------------------------------------------
@st.cache_data(show_spinner=False, max_entries=64)
def _pdf(kind, payload):
    return getattr(pdf_export, kind)(payload)


def pdf_button(label, kind, make_payload, filename, key):
    if pdf_export is None:
        st.warning(
            "PDF download is not available because pdf_export could not be loaded.\n\n"
            f"Error: {PDF_ERROR}\n\n"
            f"Fix: stop the app, run  \"{sys.executable}\" -m pip install reportlab  "
            "and make sure pdf_export.py is in the same folder as app.py, then start the app again."
        )
        return
    try:
        data = _pdf(kind, make_payload())
    except Exception as exc:  # noqa: BLE001
        st.error(f"Could not create the PDF: {exc}")
        return
    st.download_button(label, data, file_name=filename, mime="application/pdf", key=key, use_container_width=True)
    if not pdf_export.SHAPING_OK:
        st.warning(
            "Hindi letters in this PDF will be mis-joined (matras in the wrong place). Fix: stop the app and run\n\n"
            f"`\"{sys.executable}\" -m pip install -U reportlab uharfbuzz`\n\n"
            f"then start the app again. (reportlab {pdf_export.RL_VERSION})"
        )
    elif not pdf_export.HINDI_OK:
        st.caption("No Hindi font found for the PDF. Put regular.ttf and bold.ttf (e.g. Noto Sans Devanagari) in a 'fonts' folder next to app.py.")


def booth_payload(r, B, T, C):
    used = {C[k] for k in ("booth", "zone", "ward", "party", "remark", "exec", "date", "name", "assembly") if C[k]}
    used |= set(C["problems"]) | set(C["castes"])
    basic = [("Booth Number", str(r["_booth"]))]
    if C["name"]:
        basic.append((C["name"], txt(r[C["name"]])))
    basic += [("Ward", str(r["_ward"])), ("Zone", str(r["_zone"]))]
    basic += [(c, txt(r[c])) for c in B.columns if not c.startswith("_") and c not in used and txt(r[c], "")]

    team = []
    team_df = T[T["_booth"] == r["_booth"]]
    if C["t_name"]:
        for _, row in team_df.iterrows():
            team.append(dict(
                role=txt(row[C["t_role"]], "Role not specified") if C["t_role"] else "Role not specified",
                name=txt(row[C["t_name"]]),
                caste=txt(row[C["t_caste"]]) if C["t_caste"] else NA,
                address=txt(row[C["t_addr"]]) if C["t_addr"] else NA,
                mobile=txt(row[C["t_mobile"]]) if C["t_mobile"] else NA,
            ))
    lead_words = ("adhyak", "adhayak", "अध्यक्ष", "president")
    is_lead = lambda m: any(k in m["role"].lower() for k in lead_words)  # noqa: E731
    team.sort(key=lambda m: 0 if is_lead(m) else 1)

    survey = [("Data Filled On", fmt_date(r["_date"]) if C["date"] else NA),
              ("Survey Executive", txt(r[C["exec"]]) if C["exec"] else NA)]
    if C["assembly"]:
        survey.append(("Assembly", txt(r[C["assembly"]])))
    return dict(
        title=f"Booth {r['_booth']}", subtitle=f"{r['_ward']}   |   {r['_zone']}",
        basic=basic,
        problems=[p for p in (txt(r[c], "") for c in C["problems"]) if p],
        party=str(r["_party"]),
        castes=[c for c in (txt(r[c], "") for c in C["castes"]) if c][:5],
        remark=txt(r[C["remark"]], "") if C["remark"] else "",
        team=team, has_lead=bool(team and is_lead(team[0])), survey=survey,
    )


def booth_list_payload(B, C, ids, zone, ward, party, q):
    rows = []
    for i in ids:
        r = B.loc[i]
        probs = " | ".join(p for p in (txt(r[c], "") for c in C["problems"]) if p)
        castes = ", ".join(c for c in (txt(r[c], "") for c in C["castes"][:3]) if c)
        rows.append((str(r["_booth"]), str(r["_name"]), str(r["_ward"]), str(r["_zone"]), str(r["_party"]), probs, castes))
    filters = [f"Zone: {zone}" if zone != "All zones" else "", f"Ward: {ward}" if ward != "All wards" else "",
               f"Party: {party}" if party != "All parties" else "", f"Search: {q.strip()}" if q.strip() else ""]
    filters = ", ".join(f for f in filters if f) or "All booths"
    return dict(title="Booth-wise list", subtitle=f"{len(rows):,} booths   |   {filters}", rows=rows)


def ward_payload(WD, key):
    c, sc = WD["cols"], WD["scols"]
    row = WD["m_idx"].loc[key] if key in WD["m_idx"].index else None
    sd = WD["survey"][WD["survey"]["_no"] == key]
    bs = WD["booths"][WD["booths"]["_no"] == key]
    label = f"Ward {key}" if key.isdigit() else key
    name = mval(row, c["name"])
    male, female, total = ward_numbers(WD, key)
    n_booths = fmt_num(mval(row, c["booths"]), "") or (f"{len(bs):,}" if len(bs) else "—")

    # election
    el = WD["election"][WD["election"]["_no"] == key]
    election = []
    if c["e_party"] and c["e_votes"] and len(el):
        v = pd.Series([int(to_num(x) or 0) for x in el[c["e_votes"]]], index=[txt(p) for p in el[c["e_party"]]])
        election = [(str(p), int(n)) for p, n in v.groupby(level=0).sum().sort_values(ascending=False).items()]

    # castes + religion
    castes, religion = [], []
    ca = WD["caste"][WD["caste"]["_no"] == key]
    if c["c_caste"] and c["c_total"] and len(ca):
        dfc = pd.DataFrame({
            "caste": [txt(x) for x in ca[c["c_caste"]]],
            "religion": [txt(v, "") for v in ca[c["c_religion"]]] if c["c_religion"] else [""] * len(ca),
            "total": [int(to_num(v) or 0) for v in ca[c["c_total"]]],
        }).groupby(["caste", "religion"], as_index=False)["total"].sum().sort_values("total", ascending=False)
        castes = [(str(a), str(b), int(t)) for a, b, t in zip(dfc["caste"], dfc["religion"], dfc["total"])]
        rel = dfc[dfc["religion"] != ""].groupby("religion")["total"].sum().sort_values(ascending=False)
        religion = [(str(k), int(v)) for k, v in rel.items()]

    # persons
    persons = []
    pe = WD["persons"][WD["persons"]["_no"] == key]
    if len(pe) and c["p_name"]:
        for _, p in pe.iterrows():
            persons.append((txt(p[c["p_name"]]), txt(p[c["p_desig"]]) if c["p_desig"] else NA,
                            txt(p[c["p_comm"]]) if c["p_comm"] else NA, txt(p[c["p_party"]]) if c["p_party"] else NA,
                            clean_mobile(p[c["p_mobile"]]) if c["p_mobile"] else NA))

    # booths
    items = []
    if len(bs) and c["b_booth"]:
        for _, b in bs.iterrows():
            m_ = to_num(b[c["b_male"]]) if c["b_male"] else None
            f_ = to_num(b[c["b_female"]]) if c["b_female"] else None
            t_ = to_num(b[c["b_total"]]) if c["b_total"] else None
            if t_ is None and (m_ is not None or f_ is not None):
                t_ = (m_ or 0) + (f_ or 0)
            items.append((clean_id(b[c["b_booth"]]), int(m_ or 0), int(f_ or 0), int(t_ or 0)))
        items.sort(key=lambda x: sort_key(x[0]))

    return dict(
        title=f"{label}" + (f"  -  {name}" if name != NA else ""),
        subtitle=f"{mval(row, c['zone'])}   |   {mval(row, c['assembly'])}",
        tiles=[("Total booths", n_booths), ("Total voters", fmt_n(total)), ("Female voters", fmt_n(female)),
               ("Male voters", fmt_n(male)), ("Survey responses", f"{len(sd):,}")],
        basic=[("Ward number", key), ("Ward name", name), ("Mandal / Zone", mval(row, c["zone"])),
               ("District", mval(row, c["district"])), ("Vidhan Sabha", mval(row, c["assembly"])),
               ("Survey date", fmt_date(row["_date"]) if row is not None else NA),
               ("Survey executive", mval(row, c["exec"]))],
        party=mval(row, c["party"]),
        problems=[p.strip() for p in re.split(r"[;\n|]+", mval(row, c["problems"], "")) if p.strip()],
        election=election, religion=religion, castes=castes, persons=persons,
        booths=[(b, f"{m:,}", f"{f:,}", f"{t:,}") for b, m, f, t in items],
        booth_total=(sum(x[1] for x in items), sum(x[2] for x in items), sum(x[3] for x in items)),
        survey_n=len(sd),
        survey_sat=[(str(k), int(v)) for k, v in dist(sd, sc["sat"]).head(6).items()],
    )


def require(loader, what):
    """Run a loader; on failure show a clear message for just that section."""
    try:
        return loader()
    except Exception as exc:  # noqa: BLE001
        st.error(f"Could not load the {what} data: {exc}")
        return None


# ------------------------------------------------------------------
# Navigation state
# ------------------------------------------------------------------
def init_state():
    defaults = dict(page="home", ward=None, booth=None, origin="home", show_survey=False, bpage=1, q="")
    for k, v in defaults.items():
        st.session_state.setdefault(k, v)
    # Keep filter widget values alive while their widgets are not on screen
    for k in ("f_zone", "f_ward", "f_party"):
        if k in st.session_state:
            st.session_state[k] = st.session_state[k]


def nav(page, ward=None, booth=None, origin=None, keep_q=False):
    s = st.session_state
    s.page, s.ward, s.booth, s.show_survey = page, ward, booth, False
    if origin is not None:
        s.origin = origin
    if not keep_q:
        s.q = ""


def menu(page):
    nav(page)
    st.session_state.bpage = 1


def reset_page():
    st.session_state.bpage = 1


def set_page(n):
    st.session_state.bpage = n


def toggle_survey():
    st.session_state.show_survey = not st.session_state.show_survey


def on_search():
    s = st.session_state
    s.bpage = 1
    q = s.q.strip()
    if q and s.page not in ("booths", "wards"):
        s.page, s.booth, s.ward = "search", None, None
    elif not q and s.page == "search":
        s.page = "home"


def render_grid(items, columns, draw):
    for start in range(0, len(items), columns):
        cols = st.columns(columns)
        for col, item in zip(cols, items[start:start + columns]):
            with col:
                draw(item)


init_state()


# ------------------------------------------------------------------
# Reusable cards
# ------------------------------------------------------------------
def booth_card(idx, origin):
    B, _, _ = booth_data()
    r = B.loc[idx]
    lines = [f"**Booth {md_escape(r['_booth'])}**"]
    if r["_name"]:
        lines.append(md_escape(r["_name"]))
    num, name = ward_parts(r["_ward"])
    lines.append(md_escape(f"Ward {num} {name}") if num else md_escape(r["_ward"]))
    lines.append(f"Influence: {md_escape(r['_party'])}")
    st.button(
        "\n".join(lines),
        key=f"{origin}_bc_{idx}",
        on_click=nav,
        args=("booth",),
        kwargs=dict(booth=int(idx), origin=origin, keep_q=True),
        use_container_width=True,
    )


def ward_card(info, origin="wards"):
    head = f"**{md_escape(info['label'])}**\n{md_escape(info['name'])}"
    booths = f"{info['booths']} booths" if info["booths"] != NA else "Booths: Not Available"
    st.button(
        f"{head}\n{booths}\nCurrent party: {md_escape(info['party'])}\n{info['responses']} survey responses",
        key=f"{origin}_ward_{info['key']}",
        on_click=nav,
        args=("ward_detail",),
        kwargs=dict(ward=info["key"], origin=origin, keep_q=True),
        use_container_width=True,
    )


def match_booths(df, q):
    q = q.strip().lower()
    return df[df["_search"].str.contains(re.escape(q), na=False)] if q else df


def pager_range(n_items):
    pages = max(1, -(-n_items // PER_PAGE))
    st.session_state.bpage = min(max(1, st.session_state.bpage), pages)
    start = (st.session_state.bpage - 1) * PER_PAGE
    return start, start + PER_PAGE


def pager(n_items):
    s = st.session_state
    pages = max(1, -(-n_items // PER_PAGE))
    left, mid, right = st.columns([1, 2, 1])
    left.button("← Previous", key="ctl_prev", disabled=s.bpage <= 1,
                on_click=set_page, args=(s.bpage - 1,), use_container_width=True)
    mid.markdown(f'<p class="muted" style="text-align:center;margin-top:10px">Page {s.bpage} of {pages}</p>',
                 unsafe_allow_html=True)
    right.button("Next →", key="ctl_next", disabled=s.bpage >= pages,
                 on_click=set_page, args=(s.bpage + 1,), use_container_width=True)


# ------------------------------------------------------------------
# Header: banner, menu, search
# ------------------------------------------------------------------
def render_header():
    st.markdown(
        """<div class="banner">
        <h1>🗳️ Bareilly City Vidhan Sabha</h1>
        <p>Data Analysis Dashboard: booth-wise and ward-wise analysis</p></div>""",
        unsafe_allow_html=True,
    )
    s = st.session_state
    active = {"home": "home", "booths": "booths", "booth": "booths",
              "wards": "wards", "ward_detail": "wards", "overview": "overview"}.get(s.page, "")

    c1, c2, c3, c4, c5 = st.columns([1, 1.3, 1.3, 1.4, 3.2])
    for col, key, label, page in (
        (c1, "nav_home", "Home", "home"),
        (c2, "nav_booths", "Booth Analysis", "booths"),
        (c3, "nav_wards", "Ward Analysis", "wards"),
        (c4, "nav_overview", "Ward Overview", "overview"),
    ):
        col.button(label, key=key, on_click=menu, args=(page,), use_container_width=True,
                   type="primary" if active == page else "secondary")
    c5.text_input(
        "Search", key="q", on_change=on_search, label_visibility="collapsed",
        placeholder="Search by booth number, ward or zone, then press Enter",
    )


# ------------------------------------------------------------------
# Pages
# ------------------------------------------------------------------
def page_home():
    booth = require(booth_data, "booth (Both_Data)")
    ward = require(ward_data, "ward (Ward_Data)")

    st.markdown('<div class="section-h">Constituency overview</div>', unsafe_allow_html=True)
    stats = []
    if booth:
        B, T, _ = booth
        stats += [
            ("Booths", len(B[["_zone", "_booth"]].drop_duplicates())),
            ("Zones", int(B.loc[B["_zone"] != "Zone not specified", "_zone"].nunique())),
            ("Committee members", len(T)),
        ]
    n_wards = 0
    if ward:
        cat = ward_catalog()
        n_wards = len(cat)
        stats += [("Wards", n_wards), ("Public survey responses", len(ward["survey"]))]
    if stats:
        tiles(stats)

    st.markdown('<div class="section-h">Analysis</div>', unsafe_allow_html=True)
    a, b, o = st.columns(3)
    n_booths = len(booth[0][["_zone", "_booth"]].drop_duplicates()) if booth else 0
    a.button(
        f"**Booth-wise Analysis**\n{n_booths:,} booths\n"
        "Booth-level information, problems, influence, caste composition, "
        "booth committee and survey details.",
        key="card_booths", on_click=menu, args=("booths",), use_container_width=True,
    )
    b.button(
        f"**Ward-wise Analysis**\n{n_wards:,} wards\n"
        "Ward voters, booth details, caste and religion, 2022 election votes, "
        "influential persons and public survey.",
        key="card_wards", on_click=menu, args=("wards",), use_container_width=True,
    )
    o.button(
        f"**Ward Overview**\nAll wards together\n"
        "Total voters, male / female, Hindu / Muslim, top 10 castes "
        "and 2022 election result of every ward in graphs.",
        key="card_overview", on_click=menu, args=("overview",), use_container_width=True,
    )

    left, right = st.columns(2)
    if booth:
        known = booth[0]["_party"][booth[0]["_party"] != NA].value_counts()
        with left:
            st.markdown('<div class="section-h">Party influence across booths</div>', unsafe_allow_html=True)
            panel("Booths by influential party", bars_html(known, limit=10))
    if ward and n_wards:
        c = ward["cols"]
        parties = pd.Series([txt(v, "") for v in ward["master"][c["party"]]] if c["party"] else [], dtype=object)
        parties = parties[parties != ""].value_counts()
        with right:
            st.markdown('<div class="section-h">Current party across wards</div>', unsafe_allow_html=True)
            panel("Wards by current party", bars_html(parties, limit=10))


def page_booths():
    s = st.session_state
    data = require(booth_data, "booth (Both_Data)")
    if data is None:
        return
    B, _, C = data
    crumbs(["Home", "Booth Analysis"])
    st.markdown('<div class="page-title">Booth-wise Analysis</div>', unsafe_allow_html=True)

    zones = ["All zones"] + sorted(B["_zone"].unique(), key=sort_key)
    wards = ["All wards"] + sorted(B["_ward"].unique(), key=ward_sort)
    parties = ["All parties"] + sorted([p for p in B["_party"].unique() if p != NA], key=str.lower)
    f1, f2, f3 = st.columns(3)
    zone = f1.selectbox("Zone", zones, key="f_zone", on_change=reset_page)
    ward = f2.selectbox("Ward", wards, key="f_ward", on_change=reset_page)
    party = f3.selectbox("Party influence", parties, key="f_party", on_change=reset_page)

    df = match_booths(B, s.q)
    if zone != "All zones":
        df = df[df["_zone"] == zone]
    if ward != "All wards":
        df = df[df["_ward"] == ward]
    if party != "All parties":
        df = df[df["_party"] == party]

    ids = sorted(df.index, key=lambda i: (sort_key(B.at[i, "_booth"]), sort_key(B.at[i, "_zone"])))
    if not ids:
        empty_state("No booths match your search and filters. Clear the search box or change a filter.")
        return

    start, end = pager_range(len(ids))
    st.markdown(
        f'<p class="muted">Showing {start + 1}-{min(end, len(ids))} of {len(ids):,} booths</p>',
        unsafe_allow_html=True,
    )
    d1, _ = st.columns([1.4, 3])
    with d1:
        pdf_button("⬇  Download this list (PDF)", "booth_list_pdf",
                   lambda: booth_list_payload(B, C, ids, zone, ward, party, s.q), "booth_list.pdf", "dl_booth_list")
    render_grid(ids[start:end], GRID, lambda i: booth_card(i, "booths"))
    pager(len(ids))


def page_wards():
    s = st.session_state
    if require(ward_data, "ward (Ward_Data)") is None:
        return
    crumbs(["Home", "Ward Analysis"])
    st.markdown('<div class="page-title">Ward-wise Analysis</div>', unsafe_allow_html=True)
    infos = ward_catalog()
    q = s.q.strip().lower()
    if q:
        infos = [i for i in infos if q in i["search"]]
    if not infos:
        empty_state("No wards match your search. Clear the search box to see all wards.")
        return
    st.markdown(f'<p class="muted">{len(infos)} wards</p>', unsafe_allow_html=True)
    render_grid(infos, GRID, ward_card)


def page_overview():
    """All wards together, shown graphically."""
    WD = require(ward_data, "ward (Ward_Data)")
    if WD is None:
        return
    c = WD["cols"]
    crumbs(["Home", "Ward Overview"])
    st.markdown('<div class="page-title">Ward Overview - all wards together</div>', unsafe_allow_html=True)
    dl_slot = st.container()

    cat = ward_catalog()
    if not cat:
        empty_state("No ward data found.")
        return

    # ---- per-ward numbers ----
    rows = []
    for w in cat:
        male, female, total = ward_numbers(WD, w["key"])
        rows.append(dict(w=w, male=int(male or 0), female=int(female or 0), total=int(total or 0)))
    tot_male = sum(r["male"] for r in rows)
    tot_female = sum(r["female"] for r in rows)
    tot_voters = sum(r["total"] for r in rows)
    tot_booths = sum(int(to_num(r["w"]["booths"]) or 0) for r in rows)

    # ---- religion ----
    ca = WD["caste"]
    religion = {}
    if c["c_religion"] and c["c_total"] and len(ca):
        for rel, t in zip(ca[c["c_religion"]], ca[c["c_total"]]):
            name = txt(rel, "Not stated").strip().title()
            religion[name] = religion.get(name, 0) + int(to_num(t) or 0)
    hindu = sum(v for k, v in religion.items() if "hindu" in k.lower())
    muslim = sum(v for k, v in religion.items() if "muslim" in k.lower() or "islam" in k.lower())

    stats1 = [
        ("Total wards", len(cat)),
        ("Total booths", tot_booths),
        ("Total voters", tot_voters),
        ("Male voters", tot_male),
        ("Female voters", tot_female),
    ]
    stats2 = [
        ("Hindu voters", hindu if religion else "—"),
        ("Muslim voters", muslim if religion else "—"),
        ("Hindu share", f"{hindu / max(sum(religion.values()), 1) * 100:.1f}%" if religion else "—"),
        ("Muslim share", f"{muslim / max(sum(religion.values()), 1) * 100:.1f}%" if religion else "—"),
        ("Survey responses", len(WD["survey"])),
    ]
    tiles(stats1)
    st.write("")
    tiles(stats2)

    # ---- gender and religion ----
    st.markdown('<div class="section-h">Voters: gender and religion</div>', unsafe_allow_html=True)
    g1, g2 = st.columns(2)
    with g1:
        body = bars_html(pd.Series({"Male": tot_male, "Female": tot_female}).sort_values(ascending=False))
        if tot_male:
            body += kv_html([("Females per 1,000 males", f"{tot_female / tot_male * 1000:,.0f}")])
        panel("Male vs female voters", body)
    with g2:
        rel_series = pd.Series(religion, dtype="int64").sort_values(ascending=False) if religion else None
        panel("Religion-wise voters", bars_html(rel_series, limit=8))

    # ---- castes and current party ----
    st.markdown('<div class="section-h">Top 10 castes / communities by voters</div>', unsafe_allow_html=True)
    t1, t2 = st.columns([2, 1])
    caste_tot, caste_label = {}, {}
    if c["c_caste"] and c["c_total"] and len(ca):
        for cn, t in zip(ca[c["c_caste"]], ca[c["c_total"]]):
            name = txt(cn, "")
            if not name:
                continue
            k = re.sub(r"\s+", " ", name.lower())
            caste_label.setdefault(k, re.sub(r"\s+", " ", name))
            caste_tot[k] = caste_tot.get(k, 0) + int(to_num(t) or 0)
    with t1:
        if caste_tot:
            top = pd.Series({caste_label[k]: v for k, v in caste_tot.items()}).sort_values(ascending=False).head(10)
            panel("Top 10 castes (all wards)", share_table("Caste / Community", top))
        else:
            panel("Top 10 castes (all wards)", '<p class="muted">Data not available</p>')
    with t2:
        parties = pd.Series([w["party"] for w in cat if w["party"] != NA], dtype=object).value_counts()
        panel("Wards by current party", bars_html(parties, limit=10))

    # ---- election 2022 ----
    st.markdown('<div class="section-h">Election 2022 - all wards</div>', unsafe_allow_html=True)
    election_rows = []
    el = WD["election"]
    if c["e_party"] and c["e_votes"] and len(el):
        pv, per_ward = {}, {}
        for no, p, v in zip(el["_no"], el[c["e_party"]], el[c["e_votes"]]):
            p, n = txt(p), int(to_num(v) or 0)
            pv[p] = pv.get(p, 0) + n
            d = per_ward.setdefault(no, {})
            d[p] = d.get(p, 0) + n
        wins = {}
        for d in per_ward.values():
            top_p = max(d, key=d.get)
            wins[top_p] = wins.get(top_p, 0) + 1
        votes = pd.Series(pv).sort_values(ascending=False)
        election_rows = [(str(p), int(v), int(wins.get(p, 0))) for p, v in votes.items()]
        e1, e2 = st.columns([2, 1])
        with e1:
            panel(f"Votes by party ({len(per_ward)} wards)",
                  share_table("Party", votes, "Wards won", {p: str(wins.get(p, 0)) for p in votes.index}))
        with e2:
            panel("Wards won in 2022", bars_html(pd.Series(wins, dtype="int64").sort_values(ascending=False), limit=10))
    else:
        panel("Election 2022", '<p class="muted">Data not available</p>')

    # ---- ward-wise chart and table ----
    st.markdown('<div class="section-h">Ward-wise voters</div>', unsafe_allow_html=True)
    chart_rows = [r for r in rows if r["male"] or r["female"]]
    if chart_rows:
        labels = [f"W{r['w']['key'].zfill(2)}" if r["w"]["key"].isdigit() else r["w"]["key"] for r in chart_rows]
        chart = pd.DataFrame({"Male": [r["male"] for r in chart_rows],
                              "Female": [r["female"] for r in chart_rows]}, index=labels)
        st.bar_chart(chart, color=["#1F4E79", "#C2570C"], height=360)
    else:
        empty_state("Male / female voter numbers are not available.")

    top_w = pd.Series({f"{r['w']['label']} {r['w']['name'] if r['w']['name'] != NA else ''}".strip(): r["total"]
                       for r in rows if r["total"]}).sort_values(ascending=False)
    w1, w2 = st.columns([1, 2])
    with w1:
        panel("Top 10 wards by voters", bars_html(top_w, limit=10))
    with w2:
        body = ""
        for r in rows:
            w = r["w"]
            body += (
                f"<tr><td class='rank'>{esc(w['key'])}</td><td>{esc(w['name'])}</td>"
                f"<td class='num'>{esc(w['booths'])}</td><td class='num'>{r['male']:,}</td>"
                f"<td class='num'>{r['female']:,}</td><td class='num'>{r['total']:,}</td>"
                f"<td>{party_chip(w['party'], True)}</td></tr>"
            )
        panel("All wards", (
            '<div class="tbl-wrap scroll"><table class="tbl"><tr><th>Ward</th><th>Name</th>'
            '<th class="num">Booths</th><th class="num">Male</th><th class="num">Female</th>'
            f'<th class="num">Total</th><th>Current party</th></tr>{body}</table></div>'
        ))
    st.caption("Open Ward Analysis to see the full detail of one ward.")

    def overview_payload():
        stat = lambda v: f"{v:,}" if isinstance(v, int) else str(v)  # noqa: E731
        return dict(
            title="Ward Overview - all wards",
            subtitle=f"{len(cat)} wards   |   {tot_booths:,} booths   |   {tot_voters:,} voters",
            tiles1=[(l, stat(v)) for l, v in stats1], tiles2=[(l, stat(v)) for l, v in stats2],
            gender=[("Male", tot_male), ("Female", tot_female)],
            religion=sorted(((k, int(v)) for k, v in religion.items()), key=lambda x: -x[1]),
            castes=sorted(((caste_label[k], int(v)) for k, v in caste_tot.items()), key=lambda x: -x[1])[:10],
            parties=[(str(k), int(v)) for k, v in parties.items()],
            election=election_rows,
            top_wards=[(str(k), int(v)) for k, v in top_w.head(10).items()],
            wards=[(w["key"], w["name"], w["booths"], f"{r['male']:,}", f"{r['female']:,}", f"{r['total']:,}", w["party"])
                   for r in rows for w in [r["w"]]],
        )

    with dl_slot:
        d1, _ = st.columns([1.4, 3])
        with d1:
            pdf_button("⬇  Download overview (PDF)", "overview_pdf", overview_payload, "ward_overview.pdf", "dl_overview")


def page_search():
    q = st.session_state.q.strip()
    crumbs(["Home", "Search"])
    st.markdown(f'<div class="page-title">Results for "{html.escape(q)}"</div>', unsafe_allow_html=True)

    # Wards come from Ward_Data, booths come from Both_Data
    wards = []
    if require(ward_data, "ward (Ward_Data)") is not None:
        wards = [w for w in ward_catalog() if q.lower() in w["search"]]
    ids = []
    if require(booth_data, "booth (Both_Data)") is not None:
        B, _, _ = booth_data()
        ids = sorted(match_booths(B, q).index, key=lambda i: sort_key(B.at[i, "_booth"]))

    if not wards and not ids:
        empty_state("Nothing matched. Try a booth number, a ward name or a zone name.")
        return
    if wards:
        st.markdown(f'<div class="section-h">Wards ({len(wards)})</div>', unsafe_allow_html=True)
        render_grid(wards[:8], GRID, lambda w: ward_card(w, "search"))
    if ids:
        st.markdown(f'<div class="section-h">Booths ({len(ids):,})</div>', unsafe_allow_html=True)
        render_grid(ids[:PER_PAGE], GRID, lambda i: booth_card(i, "search"))
        if len(ids) > PER_PAGE:
            st.caption(f"Showing the first {PER_PAGE}. Type more of the booth number or ward name to narrow it down.")
            st.button("See all in Booth Analysis", key="ctl_seeall", on_click=nav, args=("booths",),
                      kwargs=dict(keep_q=True))


def page_booth():
    s = st.session_state
    data = require(booth_data, "booth (Both_Data)")
    if data is None:
        return
    B, T, C = data
    if s.booth is None or s.booth not in B.index:
        empty_state("That booth could not be found.")
        return
    r = B.loc[s.booth]

    if s.origin == "search":
        back_label, back_page = "← Back to search results", "search"
        trail = ["Home", "Search", f"Booth {r['_booth']}"]
    else:
        back_label, back_page = "← Back to booths", "booths"
        trail = ["Home", "Booth Analysis", f"Booth {r['_booth']}"]
    crumbs(trail)
    bc, dc, _ = st.columns([1.4, 1.6, 3])
    with dc:
        pdf_button("⬇  Download booth (PDF)", "booth_pdf", lambda: booth_payload(r, B, T, C),
                   f"booth_{re.sub(r'[^A-Za-z0-9_-]+', '_', str(r['_booth']))}.pdf", "dl_booth")
    bc.button(back_label, key="ctl_back", on_click=nav, args=(back_page,), kwargs=dict(keep_q=True),
              use_container_width=True)

    st.markdown(
        f'<div class="page-title">Booth {esc(r["_booth"])}</div>'
        f'<p class="muted" style="margin:0 0 12px">{esc(r["_ward"])} &nbsp;|&nbsp; {esc(r["_zone"])}</p>',
        unsafe_allow_html=True,
    )

    # A. Basic information
    used = {C[k] for k in ("booth", "zone", "ward", "party", "remark", "exec", "date", "name", "assembly") if C[k]}
    used |= set(C["problems"]) | set(C["castes"])
    basic = [("Booth Number", r["_booth"])]
    if C["name"]:
        basic.append((C["name"], r[C["name"]]))
    basic += [("Ward", r["_ward"]), ("Zone", r["_zone"])]
    basic += [(c, r[c]) for c in B.columns if not c.startswith("_") and c not in used and txt(r[c], "")]

    left, right = st.columns(2)
    with left:
        panel("Basic booth information", kv_html(basic))
        probs = [txt(r[c], "") for c in C["problems"]]
        probs = [p for p in probs if p]
        if probs:
            body = "".join(
                f'<div class="problem"><small>Main Problem {i}</small><div>{html.escape(p)}</div></div>'
                for i, p in enumerate(probs, 1)
            )
        else:
            body = '<p class="muted">Data not available</p>'
        panel("Main problems", body)
    with right:
        panel("Party influence", party_chip(r["_party"]))
        castes = [txt(r[c], "") for c in C["castes"]]
        castes = [c for c in castes if c][:5]
        if castes:
            rows = "".join(
                f'<tr><td class="rank">{n}</td><td>{html.escape(c)}</td></tr>' for n, c in enumerate(castes, 1)
            )
            body = f'<div class="tbl-wrap"><table class="tbl"><tr><th>Rank</th><th>Caste / Community</th></tr>{rows}</table></div>'
        else:
            body = '<p class="muted">Data not available</p>'
        panel("Top 5 caste / community", body)

    # Special comment
    remark = txt(r[C["remark"]]) if C["remark"] else NA
    st.markdown(
        f'<div class="comment"><h3>Special comment</h3><p>{html.escape(remark if remark != NA else "No special comment recorded.")}</p></div>',
        unsafe_allow_html=True,
    )

    # Booth team (mobile numbers appear only on this page)
    team = T[T["_booth"] == r["_booth"]].copy()
    if team.empty or not C["t_name"]:
        panel("Booth team", '<p class="muted">Data not available</p>')
    else:
        def role_of(row):
            return txt(row[C["t_role"]], "Role not specified") if C["t_role"] else "Role not specified"

        # Handles the spellings Adhyaksh / Adhayaksh / Adhyaksha / अध्यक्ष / President
        is_lead = team.apply(
            lambda row: any(k in role_of(row).lower() for k in ("adhyak", "adhayak", "अध्यक्ष", "president")),
            axis=1,
        )
        lead = team[is_lead]
        team = pd.concat([lead, team[~is_lead]])

        if len(lead):
            row = lead.iloc[0]
            panel("Booth Adhyaksh", kv_html([
                ("Name", row[C["t_name"]]),
                ("Role", role_of(row)),
                ("Caste / Community", row[C["t_caste"]] if C["t_caste"] else NA),
                ("Address", row[C["t_addr"]] if C["t_addr"] else NA),
                ("Mobile", row[C["t_mobile"]] if C["t_mobile"] else NA),
            ]))

        body_rows = ""
        for n, (_, row) in enumerate(team.iterrows(), 1):
            body_rows += (
                f"<tr><td class='rank'>{n}</td><td>{esc(role_of(row))}</td><td>{esc(row[C['t_name']])}</td>"
                f"<td>{esc(row[C['t_caste']]) if C['t_caste'] else NA}</td>"
                f"<td>{esc(row[C['t_addr']]) if C['t_addr'] else NA}</td>"
                f"<td>{esc(row[C['t_mobile']]) if C['t_mobile'] else NA}</td></tr>"
            )
        panel("Booth team", (
            '<div class="tbl-wrap"><table class="tbl"><tr><th>#</th><th>Role</th><th>Name</th>'
            f"<th>Caste / Community</th><th>Address</th><th>Mobile</th></tr>{body_rows}</table></div>"
        ))

    # Survey details
    st.button("Hide Survey Details" if s.show_survey else "View Survey Details", key="ctl_survey",
              on_click=toggle_survey)
    if s.show_survey:
        pairs = [
            ("Data Filled On", fmt_date(r["_date"]) if C["date"] else NA),
            ("Survey Executive", r[C["exec"]] if C["exec"] else NA),
        ]
        if C["assembly"]:
            pairs.append(("Assembly", r[C["assembly"]]))
        panel("Survey details", kv_html(pairs))


def page_ward():
    s = st.session_state
    WD = require(ward_data, "ward (Ward_Data)")
    if WD is None:
        return
    key = s.ward
    if key is None:
        empty_state("Data not available for this ward.")
        return
    c, sc = WD["cols"], WD["scols"]
    row = WD["m_idx"].loc[key] if key in WD["m_idx"].index else None
    sd = WD["survey"][WD["survey"]["_no"] == key].reset_index(drop=True)
    bs = WD["booths"][WD["booths"]["_no"] == key]
    label = f"Ward {key}" if key.isdigit() else key
    name = mval(row, c["name"])

    if s.origin == "search":
        back_label, back_page = "← Back to search results", "search"
        trail = ["Home", "Search", label]
    else:
        back_label, back_page = "← Back to wards", "wards"
        trail = ["Home", "Ward Analysis", label]
    crumbs(trail)
    bc, dc, _ = st.columns([1.4, 1.6, 3])
    with dc:
        pdf_button("⬇  Download ward (PDF)", "ward_pdf", lambda: ward_payload(WD, key),
                   f"ward_{re.sub(r'[^A-Za-z0-9_-]+', '_', str(key))}.pdf", "dl_ward")
    bc.button(back_label, key="ctl_back", on_click=nav, args=(back_page,), kwargs=dict(keep_q=True),
              use_container_width=True)

    st.markdown(f'<div class="page-title">{html.escape(label)}{" · " + html.escape(name) if name != NA else ""}</div>',
                unsafe_allow_html=True)
    if row is None:
        st.caption("This ward is not listed in Ward_Master; only the other available data is shown.")

    male, female, total = ward_numbers(WD, key)
    n_booths = fmt_num(mval(row, c["booths"]), "")
    if not n_booths and len(bs):
        n_booths = f"{len(bs):,}"
    tiles([
        ("Total booths", n_booths or "—"),
        ("Total voters", fmt_n(total)),
        ("Female voters", fmt_n(female)),
        ("Male voters", fmt_n(male)),
        ("Survey responses", len(sd)),
    ])
    st.write("")

    left, right = st.columns(2)

    # ---------- left: basic info, problems ----------
    with left:
        panel("Basic information", kv_html([
            ("Ward number", key),
            ("Ward name", name),
            ("Mandal / Zone", mval(row, c["zone"])),
            ("District", mval(row, c["district"])),
            ("Vidhan Sabha", mval(row, c["assembly"])),
            ("Survey date", fmt_date(row["_date"]) if row is not None else NA),
            ("Survey executive", mval(row, c["exec"])),
        ]))
        panel("Current party", party_chip(mval(row, c["party"])))
        plist = [p.strip() for p in re.split(r"[;\n|]+", mval(row, c["problems"], "")) if p.strip()]
        if plist:
            body = "".join(
                f'<div class="problem"><small>Main Problem {i}</small><div>{html.escape(p)}</div></div>'
                for i, p in enumerate(plist, 1)
            )
        else:
            body = '<p class="muted">Data not available</p>'
        panel("Main problems", body)

    # ---------- right: election ----------
    with right:
        el = WD["election"][WD["election"]["_no"] == key]
        if c["e_party"] and c["e_votes"] and len(el):
            votes = pd.Series([int(to_num(v) or 0) for v in el[c["e_votes"]]],
                              index=[txt(p) for p in el[c["e_party"]]])
            votes = votes.groupby(level=0).sum().sort_values(ascending=False)
            body = bars_html(votes, limit=10) + kv_html([
                ("Total votes", f"{int(votes.sum()):,}"),
                ("Most votes", votes.index[0]),
            ])
        else:
            body = '<p class="muted">Data not available</p>'
        panel("Election 2022 - votes by party", body)

    # ---------- booth details (all_booths sheet) ----------
    st.markdown('<div class="section-h">Booth details</div>', unsafe_allow_html=True)
    if len(bs) and c["b_booth"]:
        items = []
        for _, b in bs.iterrows():
            m_ = to_num(b[c["b_male"]]) if c["b_male"] else None
            f_ = to_num(b[c["b_female"]]) if c["b_female"] else None
            t_ = to_num(b[c["b_total"]]) if c["b_total"] else None
            if t_ is None and (m_ is not None or f_ is not None):
                t_ = (m_ or 0) + (f_ or 0)
            items.append((clean_id(b[c["b_booth"]]), m_, f_, t_))
        items.sort(key=lambda x: sort_key(x[0]))
        peak = max([int(x[3] or 0) for x in items] + [1])
        body = ""
        for n, (bn, m_, f_, t_) in enumerate(items, 1):
            body += (
                f"<tr><td class='rank'>{n}</td><td class='nw'>Booth {esc(bn)}</td>"
                f"<td class='num'>{fmt_n(m_)}</td><td class='num'>{fmt_n(f_)}</td>"
                f"<td class='num'>{fmt_n(t_)}</td>"
                f"<td><div class='bar'><div style='width:{int(t_ or 0) / peak * 100:.0f}%'></div></div></td></tr>"
            )
        body += (
            "<tr class='total'><td></td><td>Total</td>"
            f"<td class='num'>{sum(int(x[1] or 0) for x in items):,}</td>"
            f"<td class='num'>{sum(int(x[2] or 0) for x in items):,}</td>"
            f"<td class='num'>{sum(int(x[3] or 0) for x in items):,}</td><td></td></tr>"
        )
        panel(f"All booths in this ward ({len(items)})", (
            '<div class="tbl-wrap scroll"><table class="tbl"><tr><th>#</th><th>Booth</th>'
            '<th class="num">Male</th><th class="num">Female</th><th class="num">Total voters</th><th></th></tr>'
            f"{body}</table></div>"
        ))
    else:
        panel("Booth details", '<p class="muted">Data not available (sheet all_booths has no rows for this ward)</p>')

    # ---------- caste / community: full width, handles 20+ castes ----------
    st.markdown('<div class="section-h">Caste / community composition</div>', unsafe_allow_html=True)
    ca = WD["caste"][WD["caste"]["_no"] == key]
    if c["c_caste"] and c["c_total"] and len(ca):
        rel = [txt(v, "") for v in ca[c["c_religion"]]] if c["c_religion"] else [""] * len(ca)
        dfc = pd.DataFrame({
            "caste": [txt(x) for x in ca[c["c_caste"]]],
            "religion": rel,
            "total": [int(to_num(v) or 0) for v in ca[c["c_total"]]],
        })
        dfc = dfc.groupby(["caste", "religion"], as_index=False)["total"].sum().sort_values("total", ascending=False)
        grand = max(int(dfc["total"].sum()), 1)
        peak = max(int(dfc["total"].max()), 1)
        rows = ""
        for n, (_, r_) in enumerate(dfc.iterrows(), 1):
            rows += (
                f"<tr><td class='rank'>{n}</td><td>{esc(r_['caste'])}</td><td>{esc(r_['religion'], '-')}</td>"
                f"<td class='num'>{int(r_['total']):,}</td><td class='num'>{r_['total'] / grand * 100:.1f}%</td>"
                f"<td><div class='bar'><div style='width:{r_['total'] / peak * 100:.0f}%'></div></div></td></tr>"
            )
        t_col, r_col = st.columns([2, 1])
        with t_col:
            panel(f"All castes / communities ({len(dfc)})", (
                '<div class="tbl-wrap scroll"><table class="tbl"><tr><th>#</th><th>Caste / Community</th><th>Religion</th>'
                f'<th class="num">Voters</th><th class="num">Share</th><th></th></tr>{rows}</table></div>'
            ))
        with r_col:
            by_rel = dfc[dfc["religion"] != ""].groupby("religion")["total"].sum().sort_values(ascending=False)
            panel("Religion (voters)", bars_html(by_rel) + kv_html([("Total listed voters", f"{grand:,}")]))
    else:
        panel("Caste / community", '<p class="muted">Data not available</p>')

    # ---------- influential persons ----------
    st.markdown('<div class="section-h">Influential persons</div>', unsafe_allow_html=True)
    pe = WD["persons"][WD["persons"]["_no"] == key]
    if len(pe) and c["p_name"]:
        rows = ""
        for n, (_, p) in enumerate(pe.iterrows(), 1):
            rows += (
                f"<tr><td class='rank'>{n}</td><td>{esc(p[c['p_name']])}</td>"
                f"<td>{esc(p[c['p_desig']]) if c['p_desig'] else NA}</td>"
                f"<td>{esc(p[c['p_comm']]) if c['p_comm'] else NA}</td>"
                f"<td>{party_chip(p[c['p_party']], True) if c['p_party'] else NA}</td>"
                f"<td class='nw'>{esc(clean_mobile(p[c['p_mobile']])) if c['p_mobile'] else NA}</td></tr>"
            )
        panel("Persons with influence in this ward", (
            '<div class="tbl-wrap"><table class="tbl"><tr><th>#</th><th>Name</th><th>Designation</th>'
            f"<th>Community</th><th>Party</th><th>Mobile</th></tr>{rows}</table></div>"
        ))
    else:
        panel("Persons with influence in this ward", '<p class="muted">Data not available</p>')

    # ---------- public survey (Google Form) ----------
    st.markdown('<div class="section-h">Public survey (Google Form)</div>', unsafe_allow_html=True)
    if sd.empty:
        empty_state("No public survey responses recorded for this ward.")
        return

    # Survey charts stay hidden until the person opens them
    with st.expander("Survey analysis charts (click to open)"):
        booth_counts = dist(sd, sc["booth"])
        booth_counts.index = [f"Booth {clean_id(b)}" for b in booth_counts.index]
        st.caption(f"{len(sd)} responses from {len(booth_counts)} booth(s). "
                   "Choices that allow several answers are counted separately.")
        charts = [
            (pretty(sc["sat"]) if sc["sat"] else "Satisfaction", dist(sd, sc["sat"]), 6),
            (pretty(sc["issue"]) if sc["issue"] else "Most critical issue", dist(sd, sc["issue"], True), 8),
            (pretty(sc["know"]) if sc["know"] else "Knows the MLA", dist(sd, sc["know"]), 6),
            (pretty(sc["dev"]) if sc["dev"] else "Development priority", dist(sd, sc["dev"], True), 8),
            (pretty(sc["how"]) if sc["how"] else "How", dist(sd, sc["how"]), 6),
            ("Respondent caste / community", dist(sd, sc["caste"]), 8),
            ("Responses by booth", booth_counts, 8),
            ("Survey executives (responses collected)", dist(sd, sc["exec"]), 8),
        ]
        charts = [ch for ch in charts if len(ch[1])]
        a, b = st.columns(2)
        for i, (title, series, limit) in enumerate(charts):
            with (a if i % 2 == 0 else b):
                panel(title, bars_html(series, limit=limit))

    # ---------- survey responses as a table ----------
    st.markdown('<div class="section-h">Survey responses</div>', unsafe_allow_html=True)

    def col_of(col, fn=lambda v: txt(v, "")):
        return [fn(v) for v in sd[col]] if col else [""] * len(sd)

    tbl = pd.DataFrame({
        "Name": col_of(sc["name"]),
        "Mobile": col_of(sc["mobile"], clean_mobile),
        "Caste": col_of(sc["caste"]),
        "Ward": [v or label for v in col_of(sc["ward"])],
        "Booth": col_of(sc["booth"], clean_id),
        "Satisfied with MLA": col_of(sc["sat"]),
        "Knows MLA": col_of(sc["know"]),
        "Most critical issue": col_of(sc["issue"]),
        "Development priority": col_of(sc["dev"]),
        "Resolved immediately": col_of(sc["resolved"]),
        "Suggestions": col_of(sc["sugg"]),
        "Survey executive": col_of(sc["exec"]),
    })
    tbl = tbl.loc[:, (tbl != "").any()]                     # hide columns that are empty in this ward
    tbl = tbl.iloc[sorted(range(len(tbl)), key=lambda i: sort_key(tbl["Booth"].iloc[i]) if "Booth" in tbl else (0, i, ""))]
    tbl = tbl.reset_index(drop=True)

    BASIC = [h for h in ("Name", "Mobile", "Caste", "Ward") if h in tbl.columns]

    f1, f2, f3 = st.columns([2, 1, 1])
    text = f1.text_input("Search responses", key=f"sv_q_{key}", placeholder="Search name, mobile, caste, issue...")
    booth_opts = ["All booths"] + (sorted(tbl["Booth"].unique(), key=sort_key) if "Booth" in tbl else [])
    booth_f = f2.selectbox("Booth", booth_opts, key=f"sv_b_{key}")
    sat_opts = ["All answers"] + (sorted(v for v in tbl["Satisfied with MLA"].unique() if v) if "Satisfied with MLA" in tbl else [])
    sat_f = f3.selectbox("Satisfied with MLA", sat_opts, key=f"sv_s_{key}")

    view = tbl
    if text.strip():
        hay = view.astype(str).agg(" ".join, axis=1).str.lower()
        view = view[hay.str.contains(re.escape(text.strip().lower()), na=False)]
    if booth_f != "All booths":
        view = view[view["Booth"] == booth_f]
    if sat_f != "All answers":
        view = view[view["Satisfied with MLA"] == sat_f]
    view = view.reset_index(drop=True)

    if view.empty:
        empty_state("No responses match the search and filters.")
        return

    full = st.checkbox("Show all details (every column)", key=f"sv_full_{key}")
    cols_shown = list(view.columns) if full else BASIC

    shown = view.head(300)
    head = "".join(f"<th>{html.escape(h)}</th>" for h in cols_shown)
    body = ""
    for n, (_, r_) in enumerate(shown.iterrows(), 1):
        cells = ""
        for h in cols_shown:
            cls = " class='nw'" if h in ("Mobile", "Booth") else ""
            cells += f"<td{cls}>{html.escape(r_[h]) if r_[h] else '-'}</td>"
        body += f"<tr><td class='rank'>{n}</td>{cells}</tr>"
    st.caption(f"Showing {len(shown)} of {len(view)} responses" + (" (first 300; use the filters or download for all)" if len(view) > 300 else ""))
    st.markdown(
        f'<div class="panel"><div class="tbl-wrap scroll"><table class="tbl wrap"><tr><th>#</th>{head}</tr>{body}</table></div></div>',
        unsafe_allow_html=True,
    )

    # Full details of ONE respondent on request
    def who(i):
        if i < 0:
            return "Select a respondent..."
        r_ = shown.iloc[i]
        return f"{i + 1}. {r_.get('Name', '') or 'No name'} - {r_.get('Mobile', '') or 'no number'}"

    chosen = st.selectbox("See full details of one respondent", list(range(-1, len(shown))),
                          format_func=who, key=f"sv_d_{key}")
    if chosen >= 0:
        r_ = shown.iloc[chosen]
        panel("Respondent details", kv_html([(h, r_[h] or NA) for h in shown.columns]))

    st.download_button("Download these responses (CSV, all columns)", view.to_csv(index=False).encode("utf-8-sig"),
                       file_name=f"ward_{key}_survey_responses.csv", mime="text/csv", key=f"sv_dl_{key}")


# ------------------------------------------------------------------
# Router
# ------------------------------------------------------------------
render_header()
PAGES = {
    "home": page_home, "booths": page_booths, "wards": page_wards, "search": page_search,
    "booth": page_booth, "ward_detail": page_ward, "overview": page_overview,
}
PAGES.get(st.session_state.page, page_home)()