import io
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from zoneinfo import ZoneInfo

import requests
import streamlit as st
from openpyxl import load_workbook

REFRESH_SECONDS = 1
TIMEZONE = "America/Chicago"
URL = st.secrets["EXCEL_URL"]          # set in the app's Secrets, not in code

# location of data in excel 'Totals' worksheet
fwd_pct_loc = "D2"
mid_pct_loc = "D3"
aft_pct_loc = "D4"
tot_pct_loc = "D5"
flts_compl_loc = "B5"
flts_req_loc = "C5"
flts_pos_loc = "A7:B19" # number of completed flights for each location

st.set_page_config(page_title="Data Collection", layout="wide")
st.markdown("""
<style>
#MainMenu, header, footer, [data-testid="stToolbar"], [data-testid="stDecoration"],
[data-testid="stStatusWidget"] { display: none !important; }
.stApp { background: #fff; }
.block-container { max-width: 100%; padding: 1rem 2rem 0.5rem 2rem; }
.title { background:#1f3a5f; color:#fff; text-align:center; font-size:2.2rem; font-weight:700; padding:.6rem; }
.label { text-align:center; color:#595959; font-weight:700; font-size:1.3rem; margin-top:.8rem; }
.big   { text-align:center; color:#1f3a5f; font-weight:800; font-size:6rem; line-height:1.1; }
.mid   { text-align:center; color:#1f3a5f; font-weight:800; font-size:3rem; line-height:1.1; }
.sub   { text-align:center; color:#000; font-size:1.1rem; margin-bottom:.4rem; }
.bar   { display:flex; gap:3px; height:2.6rem; }
.seg   { flex:1; background:#d9d9d9; }
.tiles { display:grid; grid-template-columns:repeat(4,1fr); gap:6px; margin-top:.6rem; }
.tile  { background:#f2f2f2; text-align:center; padding:.3rem; }
.tile .k { color:#595959; font-weight:700; font-size:.85rem; }
.tile .v { color:#1f3a5f; font-weight:800; font-size:2rem; }
.tests { display:grid; grid-template-columns: 1fr 1fr 3fr; gap:4px; margin-top:.3rem; }
.test  { text-align:center; font-weight:700; padding:.55rem; background:#f2f2f2; color:#595959; }
.test.part { background:#ffeb9c; color:#9c5700; }
.test.done { background:#c6efce; color:#006100; }
.status { text-align:right; color:#888; font-size:.8rem; margin-top:.3rem; }
.err    { text-align:right; color:#e74c3c; font-size:.9rem; font-weight:700; }
</style>
""", unsafe_allow_html=True)


@st.cache_data(ttl=REFRESH_SECONDS, show_spinner=False)
def load():
    r = requests.get(URL, timeout=30, allow_redirects=True)
    r.raise_for_status()
    if r.content[:2] != b"PK":
        raise ValueError("Link did not return an Excel file")
    wb = load_workbook(io.BytesIO(r.content), data_only=True)
    ws = wb["Totals"]
    # When the file was last saved: workbook property first, HTTP header as backup
    tz = ZoneInfo(TIMEZONE)
    saved = wb.properties.modified
    if saved is not None:
        saved = saved.replace(tzinfo=timezone.utc)
    elif r.headers.get("Last-Modified"):
        saved = parsedate_to_datetime(r.headers["Last-Modified"])
    changed = saved.astimezone(tz).strftime("%b %-d, %-I:%M %p") if saved else "unknown"
    for cell in (fwd_pct_loc, mid_pct_loc, aft_pct_loc, tot_pct_loc, flts_compl_loc, flts_req_loc):
        if not isinstance(ws[cell].value, (int, float)):
            raise ValueError(f"Totals!{cell} is not a number")
    return {
        "fwd_pct": float(ws[fwd_pct_loc].value),
        "mid_pct": float(ws[mid_pct_loc].value),
        "aft_pct": float(ws[aft_pct_loc].value),
        "tot_pct": float(ws[tot_pct_loc].value),
        "flts_completed": float(ws[flts_compl_loc].value),
        "flts_req": float(ws[flts_req_loc].value),
        "flts_pos": ws[flts_pos_loc],
        "changed": changed,
        "fetched": datetime.now(tz).strftime("%-I:%M:%S %p"),
    }


def color(p):
    return "#e74c3c" if p < 0.33 else "#f1c40f" if p < 0.66 else "#2ecc71"


def bar(p, n):
    c = color(p)
    segs = "".join(
        f'<div class="seg" style="background:{c}"></div>' if p * n >= i + 0.5
        else '<div class="seg"></div>' for i in range(n))
    return f'<div class="bar">{segs}</div>'


@st.fragment(run_every=REFRESH_SECONDS)
def dashboard():
    error = False
    try:
        data = load()
        st.session_state["last"] = data
    except Exception as e:
        st.error(f"{type(e).__name__}: {e}")
        data = st.session_state.get("last")
        error = True
    if data is None:
        st.markdown('<div class="big">Can\'t reach file</div>', unsafe_allow_html=True)
        return

    flts_completed, flts_req = data["flts_completed"], data["flts_req"]

    h = '<div class="title">DYNAMIC CENTER OF GRAVITY \u2014 DATA COLLECTION</div>'
    h += '<div class="label">TOTAL DATA COLLECTED</div>'
    h += f'<div class="big">{data["tot_pct"]:.1%}</div>' + bar(data["tot_pct"], 20)
    h += f'<div class="sub">{flts_completed:g} of {flts_req:g} flights complete</div>'

    h += '<div class="label">CG POSITIONS</div>'
    rows = '<div class=label>Position</div>' + '<div class=label>Number of Flights</div>' + '<div class=label>Progress</div>'
    for pos, num in data["flts_pos"]:
        #print(f"{pos.value}: {num.value}") # debug
        rows += f'<div class="test">{pos.value}</div>' + f'<div class="test">{num.value:g}</div>' + bar(num.value/10, 10)
    h += f'<div class="tests">{rows}</div>'

    if error:
        h += f'<div class="err">Connection lost \u2014 showing data from {data["changed"]}</div>'
    else:
        h += (f'<div class="status">Data last changed {data["changed"]} '
              f'&nbsp;\u00b7&nbsp; checked {data["fetched"]}</div>')
    st.markdown(h, unsafe_allow_html=True)


dashboard()