import io
import json
import html
import re
import time
import xml.etree.ElementTree as ET
from email.utils import parsedate_to_datetime
from urllib.parse import quote_plus
import requests
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from pathlib import Path
from datetime import date, datetime, timezone

st.set_page_config(
    page_title="Gentari PS KLIA 2 Monitor",
    page_icon="⚡",
    layout="wide",
)

# Dark-mode + neon green styling
st.markdown("""
    <style>
    .stApp { background-color: #050505; color: #e6ffe6; }
    [data-testid="stMetric"] {
        background-color: #0d140d;
        border: 1px solid #8dffb0;
        border-radius: 10px;
        padding: 12px 16px;
    }
    [data-testid="stMetricValue"] { color: #8dffb0; font-weight: 700; }
    [data-testid="stMetricLabel"] { color: #b8ccb8; }
    .last-updated-value {
        color: #00ff66;
        font-weight: 700;
        font-size: 1.15rem;
        line-height: 1.6;
        margin-top: 0.25rem;
    }

    /* ---- Multi-line KPI card (Total User) ---- */
    .multi-metric {
        background-color: #0d140d;
        border: 1px solid #8dffb0;
        border-radius: 10px;
        padding: 10px 16px;
        min-height: 101px;
        box-sizing: border-box;
        display: flex;
        flex-direction: row;
        align-items: center;
        justify-content: space-around;
        gap: 8px;
    }
    .multi-metric .mm-col {
        display: flex;
        flex-direction: column;
        align-items: center;
        justify-content: center;
        text-align: center;
        flex: 1;
    }
    .multi-metric .mm-value { color: #8dffb0; font-weight: 700; font-size: 2.5rem; line-height: 1.1; }
    .multi-metric .mm-label { color: #b8ccb8; font-size: 0.8rem; margin-top: 4px; white-space: nowrap; display: inline-flex; align-items: center; gap: 3px; }
    .multi-metric .mm-frac { display: inline-flex; flex-direction: column; align-items: center; line-height: 1.2; }
    .multi-metric .mm-top { border-bottom: 1px solid #b8ccb8; padding: 0 4px 1px 4px; }
    .multi-metric .mm-bottom { padding-top: 1px; }

    /* ---- Compact, neon-styled Excel upload box ---- */
    [data-testid="stFileUploader"] { width: 100%; }
    [data-testid="stFileUploaderDropzone"] {
        background-color: #0d140d;
        border: none;
        border-radius: 10px;
        padding: 0;
        min-height: 0;
        display: flex;
        align-items: center;
        justify-content: center;
        transition: all 0.2s ease;
    }
    [data-testid="stFileUploaderDropzone"]:hover {
        background-color: #0d140d;
        border: none;
        box-shadow: none;
    }
    /* hide the "Drag and drop" text and the "200MB per file" hint */
    [data-testid="stFileUploaderDropzoneInstructions"] { display: none; }
    /* Upload button */
    [data-testid="stFileUploaderDropzone"] button {
        width: 100%;
        background-color: transparent;
        color: #9a9a9a;
        border: 1px solid #90ee90;
        border-radius: 8px;
        font-weight: 600;
        padding: 0.35rem 0.9rem;
    }
    [data-testid="stFileUploaderDropzone"] button:hover {
        background-color: #1a1a1a;
        color: #cfcfcf;
        border-color: #b6f5b6;
    }
    /* uploaded file chip */
    [data-testid="stFileUploaderFile"] {
        background-color: #0d140d;
        border: 1px solid #90ee90;
        border-radius: 8px;
        padding: 2px 8px;
        margin-top: 6px;
    }
    [data-testid="stFileUploaderFileName"] { color: #e6ffe6; }
    [data-testid="stFileUploaderFile"] small { color: #b8ccb8; }

    /* ---- Page title size (default is about 2.75rem). Change 2rem to make it bigger / smaller ---- */
    .stApp h1, [data-testid="stHeading"] h1 { font-size: 2rem !important; line-height: 1.25 !important; }
    </style>
""", unsafe_allow_html=True)

EXCEL_PATH = Path(__file__).resolve().parent / "gentari_charging_log.xlsx"

# Auto-sync: local file written by capture_gentari.py (works when the dashboard runs on that PC)
LOCAL_EXCEL_PATH = Path(r"C:\Users\Hello\Documents\pythonTEST\gentari_charging_log.xlsx")
AUTO_REFRESH_SECONDS = 60  # 1 minute

# Sessions shorter than this are not valid (detection glitches / not a real charge) and are ignored everywhere
MIN_VALID_DURATION_MINS = 3.0
# Sessions longer than this are still COUNTED, but their duration is cut at this value
# (e.g. a charger shown grey in the system while it was still charging)
MAX_DURATION_CAP_MINS = 50.0

# Price per kWh shown in the KPI box (checked 30 Dec 2026). There is no live price feed, so edit here
# when Gentari changes it, and confirm in the Gentari Go app.
# Station name contains -> normal price, promo price, promo first day, promo last day
STATION_PRICES = {
    "KLIA 2": {"normal": 1.60, "promo": 1.20, "from": date(2026, 12, 8), "to": date(2027, 1, 8)},
}

# Remember when this full run started (used by the auto-refresh timer below)
st.session_state["_last_full_run"] = time.time()

# Title follows the selected Station (filled in again below, once the station list is known)
def _page_title(station: str) -> str:
    # "All Stations" is shown without the word Gentari
    if station == "All Stations":
        name = station
    elif station.startswith("HCK"):   # SkyVolt station
        name = f"SkyVolt {station}"
    else:
        name = f"Gentari {station}"
    return f"⚡ {name} — Live Charging Monitor"


_title_slot = st.empty()
_title_slot.title(_page_title(st.session_state.get("station_sel", "PS KLIA 2")))

@st.cache_data(ttl=60)
def load_excel_from_bytes(file_bytes: bytes, file_name: str):
    bio = io.BytesIO(file_bytes)
    summary = pd.read_excel(bio, sheet_name="Summary")
    bio.seek(0)
    bays = pd.read_excel(bio, sheet_name="Bay_Details")
    bio.seek(0)
    sessions = pd.read_excel(bio, sheet_name="Sessions")
    return summary, bays, sessions

@st.cache_data(ttl=60)
def load_excel_from_path(path_str: str, mtime: float):
    path = Path(path_str)
    # Read the bytes first (and retry) in case the capture script is saving the file right now
    last_exc = None
    for _ in range(3):
        try:
            file_bytes = path.read_bytes()
            bio = io.BytesIO(file_bytes)
            summary = pd.read_excel(bio, sheet_name="Summary")
            bio.seek(0)
            bays = pd.read_excel(bio, sheet_name="Bay_Details")
            bio.seek(0)
            sessions = pd.read_excel(bio, sheet_name="Sessions")
            return summary, bays, sessions
        except Exception as exc:
            last_exc = exc
            time.sleep(1.0)
    raise last_exc

# Live data: Excel file pushed by the Ubuntu server to the "data" branch of your GitHub repo
GITHUB_REPO = "imran1991899/EVCS-Monitor"


@st.cache_data(ttl=300, show_spinner=False)
def load_excel_from_github():
    try:
        token = st.secrets.get("GITHUB_TOKEN", "")
    except Exception:
        token = ""
    if token:  # needed for a private repo
        url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/gentari_charging_log.xlsx?ref=data"
        headers = {"Accept": "application/vnd.github.raw+json", "Authorization": f"Bearer {token}"}
    else:  # public repo
        url = f"https://raw.githubusercontent.com/{GITHUB_REPO}/data/gentari_charging_log.xlsx"
        headers = {}
    resp = requests.get(url, headers=headers, timeout=30)
    resp.raise_for_status()
    return load_excel_from_bytes(resp.content, "gentari_charging_log.xlsx")


# ---------------------------------------------------------------------------
# Station news (Google News RSS - no API key needed)
# ---------------------------------------------------------------------------
NEWS_REFRESH_SECONDS = 600   # look for new news every 10 minutes (cached)
NEWS_MAX_AGE_DAYS = 30       # only news from the last N days
NEWS_MAX_PER_QUERY = 4       # max headlines taken from each search
NEWS_SCROLL_SPEED = 55       # text speed in pixels per second (bigger = faster, smaller = slower)
NEWS_FONT_SIZE = 12          # text size in px for the news bar (e.g. 11, 12, 13, 14). 0 = same size as the app buttons


def _news_tag(title: str) -> str:
    """Standard tag for a headline: ISSUE / PRICE / PROMO / UPGRADE / UPDATE."""
    t = title.lower()
    rules = [
        ("ISSUE", ["outage", "out of order", "breakdown", "fault", "down ", "disruption", "maintenance",
                   "glitch", "offline", "complaint", "issue", "problem", "fire", "recall"]),
        ("PRICE", ["price", "pricing", "tariff", "rate hike", "fee", "per kwh", "/kwh", "cost", "charges"]),
        ("PROMO", ["promo", "discount", "free", "rebate", "voucher", "cashback", "offer", "deal", "reward"]),
        ("UPGRADE", ["upgrade", "new charger", "new station", "launch", "expand", "opens", "open ", "install",
                     "adds", "added", "ultra-fast", "fast charging", "partnership", "kw"]),
    ]
    for tag, words in rules:
        if any(w in t for w in words):
            return tag
    return "UPDATE"


def _station_search_term(station: str) -> str:
    return re.sub(r"^\s*(PS|PETRONAS)\s+", "", str(station), flags=re.I).strip()


def _parse_news_rss(xml_text: str, scope: str, max_age_days: int) -> list:
    items = []
    root = ET.fromstring(xml_text)
    now_utc = datetime.now(timezone.utc)
    for it in root.iter("item"):
        title = (it.findtext("title") or "").strip()
        link = (it.findtext("link") or "").strip()
        source = (it.findtext("source") or "").strip()
        pub_raw = (it.findtext("pubDate") or "").strip()
        if not title:
            continue
        try:
            pub_dt = parsedate_to_datetime(pub_raw)
            if pub_dt.tzinfo is None:
                pub_dt = pub_dt.replace(tzinfo=timezone.utc)
        except Exception:
            pub_dt = None
        if pub_dt is not None and (now_utc - pub_dt).days > max_age_days:
            continue
        # Standardise the text: remove the " - Source" suffix, collapse spaces, cap the length
        if source and title.endswith(" - " + source):
            title = title[: -(len(source) + 3)].strip()
        elif " - " in title:
            head, _, tail = title.rpartition(" - ")
            if not source and head:
                title, source = head.strip(), tail.strip()
        title = re.sub(r"\s+", " ", title)
        if len(title) > 110:
            title = title[:107].rstrip() + "..."
        items.append({
            "tag": _news_tag(title),
            "title": title,
            "source": source or "News",
            "date": pub_dt.strftime("%d %b") if pub_dt else "",
            "ts": pub_dt.timestamp() if pub_dt else 0.0,
            "link": link,
            "scope": scope,
        })
    items.sort(key=lambda x: x["ts"], reverse=True)
    return items[:NEWS_MAX_PER_QUERY]


@st.cache_data(ttl=NEWS_REFRESH_SECONDS, show_spinner=False)
def fetch_station_news(station: str):
    """Recent news for the selected station: promo / price change / upgrade / issue / other updates."""
    term = _station_search_term(station)
    queries = []
    if station and station != "All Stations" and term:
        queries.append(("station", f'Gentari "{term}" EV charging'))
    queries.append(("gentari", "Gentari EV charging (promo OR price OR tariff OR upgrade OR outage OR new)"))
    queries.append(("market", "EV charging Malaysia (price OR tariff OR promo OR outage)"))

    all_items, errors = [], 0
    for scope, q in queries:
        url = (
            "https://news.google.com/rss/search?q="
            + quote_plus(f"{q} when:{NEWS_MAX_AGE_DAYS}d")
            + "&hl=en-MY&gl=MY&ceid=MY:en"
        )
        try:
            resp = requests.get(url, timeout=8, headers={"User-Agent": "Mozilla/5.0 (GentariMonitor)"})
            resp.raise_for_status()
            all_items.extend(_parse_news_rss(resp.text, scope, NEWS_MAX_AGE_DAYS))
        except Exception:
            errors += 1
    if errors == len(queries):
        raise RuntimeError("news sources unreachable")

    # De-duplicate; station news first, then Gentari, then market (newest first inside each group)
    order = {"station": 0, "gentari": 1, "market": 2}
    all_items.sort(key=lambda x: (order.get(x["scope"], 9), -x["ts"]))
    seen, unique = set(), []
    for itm in all_items:
        key = re.sub(r"\W+", "", itm["title"].lower())
        if key in seen:
            continue
        seen.add(key)
        unique.append(itm)
    return unique[:8], datetime.now().strftime("%H:%M")


def render_news_box(station: str) -> None:
    """Red-bordered news bar: scrolls when the text is long, with a Copy button."""
    label = f"News {station}:"
    try:
        items, checked_at = fetch_station_news(station)
    except Exception:
        items, checked_at = None, ""

    if items is None:
        links_html = '<span class="it">Unable to load news right now (check internet connection).</span>'
        copy_text = f"{label} Unable to load news right now."
    elif not items:
        links_html = f'<span class="it">No recent news found (checked {html.escape(checked_at)}).</span>'
        copy_text = f"{label} No recent news found (checked {checked_at})."
    else:
        pieces, lines = [], [label]
        for itm in items:
            line = f"[{itm['tag']}] {itm['title']} - {itm['source']}" + (f" ({itm['date']})" if itm["date"] else "")
            lines.append(f"- {line}" + (f"\n  {itm['link']}" if itm["link"] else ""))
            safe = html.escape(line)
            if itm["link"]:
                pieces.append(f'<a class="it" href="{html.escape(itm["link"], quote=True)}" target="_blank" rel="noopener noreferrer">{safe}</a>')
            else:
                pieces.append(f'<span class="it">{safe}</span>')
        links_html = '<span class="sep">&bull;</span>'.join(pieces)
        copy_text = "\n".join(lines)

    page = """
<style>
  @import url('https://fonts.googleapis.com/css2?family=Source+Sans+3:wght@400;600&display=swap');
  html, body { margin: 0; padding: 0; height: 100%; overflow: hidden; background: transparent;
               font-family: "Source Sans Pro", "Source Sans 3", "Source Sans", sans-serif; font-size: 14px; font-weight: 400;
               color: #fafafa; -webkit-font-smoothing: antialiased; }
  .box { display: flex; align-items: center; gap: 10px; height: 100%; box-sizing: border-box; padding: 0 8px 0 12px;
         background: #1a0a10; border: 1px solid #a3294a; border-radius: 8px; color: inherit; }
  .label { white-space: nowrap; font-weight: 600; color: #ffffff; }
  .vp { flex: 1; overflow: hidden; white-space: nowrap; }
  .tx { display: inline-block; will-change: transform; }
  .tx.scroll { animation: mv linear infinite; }
  .box:hover .tx.scroll { animation-play-state: paused; }
  @keyframes mv { from { transform: translateX(0); } to { transform: translateX(var(--shift, -100%)); } }
  .it { color: inherit; text-decoration: none; }
  a.it:hover { text-decoration: underline; color: #ffffff; }
  .sep { margin: 0 14px; color: #a3294a; }
  .cp { cursor: pointer; background: transparent; color: inherit; border: 1px solid #a3294a; border-radius: 6px;
        font-family: inherit; font-weight: 400; font-size: 0.9em; padding: 3px 9px; white-space: nowrap; }
  .cp:hover { background: #2a1219; }
</style>
<div class="box">
  <span class="label">__LABEL__</span>
  <div class="vp" id="vp"><span class="tx" id="tx">__LINKS__</span></div>
  <button class="cp" id="cp" title="Copy news text">Copy</button>
</div>
<script>
  var COPY_TEXT = __COPY__;
  var BASE_HTML = __LINKSJSON__;
  var vp = document.getElementById('vp'), tx = document.getElementById('tx'), cp = document.getElementById('cp');

  // Match the app theme: copy font family / size / colour from the Streamlit buttons, and load the same @font-face rules
  (function syncTheme() {
    try {
      var pdoc = window.parent.document;
      var ref = pdoc.querySelector('[data-testid="stButton"] button') || pdoc.querySelector('button');
      if (ref) {
        var cs = window.parent.getComputedStyle(ref);
        document.body.style.fontFamily = cs.fontFamily + ', "Source Sans 3", "Source Sans Pro", sans-serif';
        document.body.style.fontSize = cs.fontSize;
        document.body.style.fontWeight = cs.fontWeight;
        document.body.style.color = cs.color;
      }
      var css = '';
      for (var i = 0; i < pdoc.styleSheets.length; i++) {
        try {
          var rules = pdoc.styleSheets[i].cssRules;
          for (var j = 0; j < rules.length; j++) {
            if (rules[j].type === 5) { css += rules[j].cssText + '\\n'; }   // @font-face
          }
        } catch (e) {}
      }
      if (css) { var st = document.createElement('style'); st.textContent = css; document.head.appendChild(st); }
    } catch (e) {}
  })();

  var CUSTOM_SIZE = __FONTSIZE__;
  if (CUSTOM_SIZE > 0) { document.body.style.fontSize = CUSTOM_SIZE + 'px'; }

  function setup() {
    tx.classList.remove('scroll');
    tx.innerHTML = '<span class="seg">' + BASE_HTML + '</span>';
    if (tx.scrollWidth > vp.clientWidth) {
      // Long text: repeat it with a "|" separator at the end, so the last headline is followed
      // straight away by the first one (no big empty gap) and the loop is seamless.
      var seg = '<span class="seg">' + BASE_HTML + '<span class="sep">|</span></span>';
      tx.innerHTML = seg + seg;
      var oneWidth = tx.firstChild.getBoundingClientRect().width;
      tx.style.setProperty('--shift', '-' + oneWidth + 'px');
      tx.classList.add('scroll');
      tx.style.animationDuration = Math.max(oneWidth / __SPEED__, 10) + 's';
    }
  }
  function fallbackCopy(t) {
    var ta = document.createElement('textarea');
    ta.value = t; ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.focus(); ta.select();
    try { document.execCommand('copy'); } catch (e) {}
    document.body.removeChild(ta);
  }
  cp.addEventListener('click', function () {
    if (navigator.clipboard && window.isSecureContext) {
      navigator.clipboard.writeText(COPY_TEXT).catch(function () { fallbackCopy(COPY_TEXT); });
    } else { fallbackCopy(COPY_TEXT); }
    cp.textContent = 'Copied \\u2713';
    setTimeout(function () { cp.textContent = 'Copy'; }, 1500);
  });
  window.addEventListener('load', setup);
  if (document.fonts && document.fonts.ready) { document.fonts.ready.then(setup); }
  window.addEventListener('resize', setup);
  setup();
</script>
"""
    page = (
        page.replace("__LABEL__", html.escape(label))
        .replace("__LINKSJSON__", json.dumps(links_html).replace("</", "<\\/"))
        .replace("__LINKS__", links_html)
        .replace("__COPY__", json.dumps(copy_text).replace("</", "<\\/"))
        .replace("__SPEED__", str(max(float(NEWS_SCROLL_SPEED), 1.0)))
        .replace("__FONTSIZE__", str(max(float(NEWS_FONT_SIZE), 0.0)))
    )
    components.html(page, height=40)   # same height as the Refresh / Upload buttons


# Clean, native, side-by-side button layout
ctrl_col1, ctrl_col2, ctrl_spacer = st.columns([1.5, 2.5, 8.0], vertical_alignment="center")
with ctrl_col1:
    if st.button("🔄 Refresh Data", use_container_width=True):
        st.cache_data.clear()
        st.rerun()
with ctrl_col2:
    uploaded_file = st.file_uploader(
        "Upload Excel",
        type=["xlsx", "xls"],
        label_visibility="collapsed",
        key="manual_excel_uploader",
    )

if uploaded_file is not None:
    file_bytes = uploaded_file.getvalue()
    summary_df, bays_df, sessions_df = load_excel_from_bytes(file_bytes, uploaded_file.name)
    st.caption(f"Source: Manual upload — `{uploaded_file.name}` ({len(sessions_df)} sessions)")
else:
    summary_df = None

    # 1) Auto-sync from the local PC path (re-read every minute)
    try:
        _local_ok = LOCAL_EXCEL_PATH.exists()
    except Exception:
        _local_ok = False
    if _local_ok:
        try:
            _local_stat = LOCAL_EXCEL_PATH.stat()
            summary_df, bays_df, sessions_df = load_excel_from_path(str(LOCAL_EXCEL_PATH), _local_stat.st_mtime)
            _local_mtime = datetime.fromtimestamp(_local_stat.st_mtime).strftime("%d %b %Y %H:%M:%S")
            st.caption(
                f"Source: Auto-sync local file — `{LOCAL_EXCEL_PATH}` ({len(sessions_df)} sessions) · "
                f"file saved {_local_mtime} · auto-refresh every {AUTO_REFRESH_SECONDS}s"
            )
        except Exception as exc:
            summary_df = None
            st.warning(f"Could not read the local file right now ({exc}). Falling back to the repo file / manual upload.")

    # Server data from the GitHub "data" branch
    if summary_df is None:
        try:
            summary_df, bays_df, sessions_df = load_excel_from_github()
            st.caption(f"Source: Ubuntu server via GitHub ({len(sessions_df)} sessions)")
        except Exception as exc:
            summary_df = None
            st.warning(f"Could not load the server data ({type(exc).__name__}). Showing the repo file.")

    # 2) Fallback: file in the repo next to app.py (or manual upload above)
    if summary_df is None:
        if not EXCEL_PATH.exists():
            st.error(
                f"Excel file not found at `{LOCAL_EXCEL_PATH}` or `{EXCEL_PATH}`. "
                "Upload `gentari_charging_log.xlsx` to your GitHub repo next to `app.py` or use the Excel upload control above."
            )
            st.stop()
        mtime = EXCEL_PATH.stat().st_mtime
        summary_df, bays_df, sessions_df = load_excel_from_path(str(EXCEL_PATH), mtime)
        st.caption(f"Source: Repo / GitHub file — `{EXCEL_PATH.name}` ({len(sessions_df)} sessions)")

# --- Auto refresh every minute (only when no manual file is uploaded) ---
if uploaded_file is None and AUTO_REFRESH_SECONDS and hasattr(st, "fragment"):
    @st.fragment(run_every=AUTO_REFRESH_SECONDS)
    def _auto_refresh_tick():
        # The timer reruns only this fragment; rerun the whole app once a minute has passed
        if time.time() - st.session_state.get("_last_full_run", 0) >= AUTO_REFRESH_SECONDS - 1:
            st.rerun(scope="app")

    _auto_refresh_tick()

# ---------------------------------------------------------------------------
# SkyVolt data (written by capture_skyvolt.py), added to the Gentari data
# ---------------------------------------------------------------------------
SKYVOLT_FILE = "skyvolt_charging_log.xlsx"
SKYVOLT_LOCAL_PATH = LOCAL_EXCEL_PATH.parent / SKYVOLT_FILE
SKYVOLT_MAX_GAP_MINS = 15.0   # a longer pause between captures starts a new session


@st.cache_data(ttl=60, show_spinner=False)
def load_skyvolt():
    """Returns (summary, bays): local file first, then GitHub "data" branch, then repo file."""
    def read(data: bytes):
        sheets = pd.read_excel(io.BytesIO(data), sheet_name=["Summary", "Bay_Details"])
        return sheets["Summary"], sheets["Bay_Details"]

    try:
        if SKYVOLT_LOCAL_PATH.exists():
            return read(SKYVOLT_LOCAL_PATH.read_bytes())
    except Exception:
        pass
    try:
        try:
            token = st.secrets.get("GITHUB_TOKEN", "")
        except Exception:
            token = ""
        if token:
            url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{SKYVOLT_FILE}?ref=data"
            headers = {"Accept": "application/vnd.github.raw+json", "Authorization": f"Bearer {token}"}
        else:
            url = f"https://raw.githubusercontent.com/{GITHUB_REPO}/data/{SKYVOLT_FILE}"
            headers = {}
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        return read(resp.content)
    except Exception:
        return read((EXCEL_PATH.parent / SKYVOLT_FILE).read_bytes())


def skyvolt_sessions(bays: pd.DataFrame) -> pd.DataFrame:
    """One session = consecutive IN_USE captures of the same bay and connector."""
    df = bays.assign(_ts=pd.to_datetime(bays["Capture_Timestamp"], errors="coerce"))
    df = df.dropna(subset=["_ts"]).sort_values("_ts")
    rows = []
    for (station, bay, conn), group in df.groupby(["Station", "Bay", "Connector"]):
        current, last_ts = None, None
        for ts, status in zip(group["_ts"], group["Status"]):
            gap = last_ts is not None and (ts - last_ts).total_seconds() > SKYVOLT_MAX_GAP_MINS * 60
            if current and gap:
                current["Status"] = "ENDED (NO DATA)"
                current = None
            if status == "IN_USE":
                if current is None:
                    start = ts.strftime("%Y-%m-%d %H:%M:%S")
                    current = {
                        "User_ID": f"SKY-{bay}{conn}-{ts:%Y%m%d%H%M%S}", "Station": station,
                        "Bay": bay, "Connector": conn, "Status": "CHARGING",
                        "Start_Charge": start, "End_Charge": None, "Duration_Mins": 0.0,
                        "_start_ts": ts,
                    }
                    rows.append(current)
                current["Duration_Mins"] = round((ts - current["_start_ts"]).total_seconds() / 60.0, 1)
            elif current:
                current["Status"] = f"ENDED ({status})"
                current["End_Charge"] = ts.strftime("%Y-%m-%d %H:%M:%S")
                current["Duration_Mins"] = round((ts - current["_start_ts"]).total_seconds() / 60.0, 1)
                current = None
            last_ts = ts
    return pd.DataFrame(rows).drop(columns="_start_ts", errors="ignore")


def _join(a: pd.DataFrame, b: pd.DataFrame, sort_col: str) -> pd.DataFrame:
    """Stacks both apps' rows in time order, so the last row is the newest."""
    out = pd.concat([a, b], ignore_index=True)
    if sort_col in out.columns:
        order = pd.to_datetime(out[sort_col], errors="coerce").sort_values(kind="stable").index
        out = out.loc[order].reset_index(drop=True)
    return out


if uploaded_file is None:
    try:
        sky_summary, sky_bays = load_skyvolt()
        sky_sessions = skyvolt_sessions(sky_bays)
        sky_summary = sky_summary.rename(columns={
            "In_Use": "Charging_Bays", "Available": "Available_Bays", "Offline": "Offline_Bays",
            "Unknown": "Unknown_Bays", "Total": "Total_Bays",
        })
        sky_bays = sky_bays.assign(Status=sky_bays["Status"].replace("IN_USE", "CHARGING"))
        summary_df = _join(summary_df, sky_summary, "Capture_Timestamp")
        bays_df = _join(bays_df, sky_bays, "Capture_Timestamp")
        sessions_df = _join(sessions_df, sky_sessions, "Start_Charge")
        st.caption(f"SkyVolt data added ({len(sky_sessions)} sessions)")
    except Exception as exc:
        st.caption(f"SkyVolt data not available ({type(exc).__name__})")

# --- Remove invalid sessions (duration below MIN_VALID_DURATION_MINS); cap long durations at MAX_DURATION_CAP_MINS ---
# Done once here, so the KPI cards, the chart and the Sessions table never see them.
_dur_col_valid = next((c for c in ["Duration_Mins", "Est_Duration_Mins", "Duration"] if c in sessions_df.columns), None)
_removed_short_sessions = 0
_removed_long_sessions = 0
if _dur_col_valid and not sessions_df.empty:
    _dur_numeric = pd.to_numeric(sessions_df[_dur_col_valid], errors="coerce")
    _too_short_mask = ~(_dur_numeric >= MIN_VALID_DURATION_MINS)   # also catches blank / invalid durations
    _removed_short_sessions = int(_too_short_mask.sum())
    sessions_df = sessions_df[~_too_short_mask].copy()
    # Long sessions stay in the data (still counted); only their duration is cut at the cap
    _dur_kept = pd.to_numeric(sessions_df[_dur_col_valid], errors="coerce")
    _capped_mask = _dur_kept > MAX_DURATION_CAP_MINS
    _removed_long_sessions = int(_capped_mask.sum())   # number of sessions whose duration was capped
    sessions_df[_dur_col_valid] = _dur_kept.clip(upper=MAX_DURATION_CAP_MINS)
    # One single line, e.g.  Ignored 206 session(s) shorter than 3 min | 7 session(s) duration capped at 50 min
    _ignored_parts = []
    if _removed_short_sessions:
        _ignored_parts.append(f"Ignored {_removed_short_sessions:,} session(s) shorter than {MIN_VALID_DURATION_MINS:g} min")
    if _removed_long_sessions:
        _ignored_parts.append(f"{_removed_long_sessions:,} session(s) duration capped at {MAX_DURATION_CAP_MINS:g} min")
    if _ignored_parts:
        st.caption(" | ".join(_ignored_parts))

# --- Top KPIs from latest Summary row ---
latest = summary_df.iloc[-1] if not summary_df.empty else pd.Series()

# ---------------------------------------------------------------------------
# Shared filter logic: Date Range 1 + Station.
# The KPI cards (above the tabs) and the chart (inside tab 1) both use these
# helpers, so every number follows the same filtered data.
# ---------------------------------------------------------------------------
# Avg. User / Day = total users in the selected range / (calendar days in that range - NO_DATA_DAYS)
NO_DATA_DAYS = 3   # days when no data was captured
CAP_HOURS_AT_LAST_UPDATE = True  # today is only partly elapsed -> count hours only up to the last capture

_sess_start_col = next((c for c in ["Start_Charge", "Start_Time", "Start"] if c in sessions_df.columns), None)
_valid_sessions = pd.DataFrame()
if _sess_start_col and not sessions_df.empty:
    _valid_sessions = sessions_df.copy()
    _valid_sessions["_start"] = pd.to_datetime(_valid_sessions[_sess_start_col], errors="coerce")
    _valid_sessions = _valid_sessions.dropna(subset=["_start"])

_station_options = []
if "Station" in sessions_df.columns:
    _station_options = sorted(sessions_df["Station"].dropna().unique().tolist())
if "Station" in summary_df.columns:   # list a station even before its first session
    _station_options = sorted(set(_station_options) | set(summary_df["Station"].dropna().astype(str)))
if "All Stations" not in _station_options:
    _station_options = ["All Stations"] + _station_options
_default_station_idx = 0
for _i, _opt in enumerate(_station_options):
    if "PS KLIA 2" in str(_opt).upper() or "KLIA 2" in str(_opt).upper():
        _default_station_idx = _i
        break

_default_range_start = date(2026, 12, 18)
_default_range_end = _valid_sessions["_start"].max().date() if not _valid_sessions.empty else _default_range_start

# Latest data timestamp (Summary capture time, or the latest session start)
_ts_candidates = []
if "Capture_Timestamp" in summary_df.columns:
    _ts_candidates.append(pd.to_datetime(summary_df["Capture_Timestamp"], errors="coerce").max())
if not _valid_sessions.empty:
    _ts_candidates.append(_valid_sessions["_start"].max())
_ts_candidates = [t for t in _ts_candidates if pd.notna(t)]
_last_data_ts = max(_ts_candidates) if _ts_candidates else None


def apply_filters(df, dr, station):
    """Filter sessions by Date Range (inclusive of the end day) and Station."""
    if df is None or df.empty or "_start" not in df.columns:
        return df.copy() if df is not None else pd.DataFrame()
    out = df
    if isinstance(dr, (list, tuple)) and len(dr) == 2:
        s_dt = pd.to_datetime(dr[0])
        e_dt = pd.to_datetime(dr[1]) + pd.Timedelta(days=1) - pd.Timedelta(seconds=1)
        out = out[(out["_start"] >= s_dt) & (out["_start"] <= e_dt)]
    if "Station" in out.columns and station != "All Stations":
        out = out[out["Station"] == station]
    return out.copy()


def range_bounds(dr):
    """(start, end) of the selected range; end is capped at the last captured time."""
    if isinstance(dr, (list, tuple)) and len(dr) == 2:
        r_start = pd.to_datetime(dr[0])
        r_end = pd.to_datetime(dr[1]) + pd.Timedelta(days=1)
    elif not _valid_sessions.empty:
        r_start = _valid_sessions["_start"].min().normalize()
        r_end = _valid_sessions["_start"].max().normalize() + pd.Timedelta(days=1)
    else:
        return None, None
    if CAP_HOURS_AT_LAST_UPDATE and _last_data_ts is not None and _last_data_ts < r_end:
        r_end = _last_data_ts
    return r_start, r_end


def range_hours(dr):
    """Hours covered by the selected range (end capped at the last captured time)."""
    r_start, r_end = range_bounds(dr)
    if r_start is None:
        return 0.0
    return max((r_end - r_start).total_seconds() / 3600.0, 0.0)


def range_days(dr):
    """Number of calendar days in the selected range (at least 1; today counts as a day)."""
    r_start, r_end = range_bounds(dr)
    if r_start is None or r_end < r_start:
        return 1
    last = r_end - pd.Timedelta(seconds=1) if r_end > r_start else r_end
    return max((last.date() - r_start.date()).days + 1, 1)


# Current widget values (Streamlit keeps them in session_state between reruns)
_sel_dr = st.session_state.get("date_range_1", [_default_range_start, _default_range_end])
_sel_station = st.session_state.get("station_sel", _station_options[_default_station_idx])
if _sel_station not in _station_options:
    _sel_station = _station_options[_default_station_idx]

_title_slot.title(_page_title(_sel_station))

# News bar (top row, right of the Upload button) - follows the selected Station
with ctrl_spacer:
    render_news_box(_sel_station)

kpi_sessions_df = apply_filters(_valid_sessions, _sel_dr, _sel_station) if not _valid_sessions.empty else sessions_df.iloc[0:0]
kpi_hours = range_hours(_sel_dr)
kpi_total_users = len(kpi_sessions_df)
kpi_avg_per_hour = (kpi_total_users / kpi_hours) if kpi_hours > 0 else None   # users per real hour
kpi_avg_per_day = (kpi_total_users / max(range_days(_sel_dr) - NO_DATA_DAYS, 1)) if kpi_hours > 0 else None

c1, c2, c3, c4, c5 = st.columns([1, 1, 1.2, 1, 1])

with c1:
    last_updated_raw = latest.get("Capture_Timestamp", latest.get("Timestamp", latest.get("Date", "N/A")))
    try:
        _ts = pd.to_datetime(last_updated_raw)
        lu_label = f"Last Updated ({_ts.strftime('%d %b %Y')})"
        lu_value = _ts.strftime("%H:%M:%S")
    except Exception:
        lu_label = "Last Updated"
        lu_value = str(last_updated_raw)
    st.metric(lu_label, lu_value)
with c2:
    dur_col = next((c for c in ["Duration_Mins", "Est_Duration_Mins", "Duration"] if c in kpi_sessions_df.columns), None)
    if dur_col and not kpi_sessions_df.empty:
        dur_series = pd.to_numeric(kpi_sessions_df[dur_col], errors="coerce")
        if "User_ID" in kpi_sessions_df.columns:
            avg_dur = kpi_sessions_df.assign(_dur=dur_series).groupby("User_ID", dropna=False)["_dur"].mean().mean()
        else:
            avg_dur = dur_series.mean()
        avg_dur_text = f"{avg_dur:,.1f} min" if not pd.isna(avg_dur) else "0.0 min"
    else:
        avg_dur_text = "0.0 min"
    st.metric("Avg. Duration / Customer", avg_dur_text)
with c3:
    total_sessions = kpi_total_users
    avg_hour_text = f"{int(kpi_avg_per_hour + 0.5):,}" if kpi_avg_per_hour is not None else "N/A"
    avg_day_text = f"{int(kpi_avg_per_day + 0.5):,}" if kpi_avg_per_day is not None else "N/A"
    st.markdown(
        f"""
        <div class="multi-metric">
            <div class="mm-col"><span class="mm-value">{avg_hour_text}</span><span class="mm-label"><span class="mm-frac"><span class="mm-top">Avg. User</span><span class="mm-bottom">Hours</span></span>:</span></div>
            <div class="mm-col"><span class="mm-value">{avg_day_text}</span><span class="mm-label"><span class="mm-frac"><span class="mm-top">Avg. User</span><span class="mm-bottom">Day</span></span>:</span></div>
            <div class="mm-col"><span class="mm-value">{total_sessions:,}</span><span class="mm-label">Total User :</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with c4:
    price_label, price_text = "Current Price / kWh", "N/A"   # N/A = no checked price for this station
    _price = next((p for key, p in STATION_PRICES.items() if key in str(_sel_station).upper()), None)
    if _price:
        _today_my = (datetime.now(timezone.utc) + pd.Timedelta(hours=8)).date()   # Malaysia date
        if _price["from"] <= _today_my <= _price["to"]:
            price_label = f"Price / kWh (Promo till {_price['to']:%d %b})"
            price_text = f"RM {_price['promo']:.2f}"
        else:
            price_text = f"RM {_price['normal']:.2f}"
    st.metric(price_label, price_text)
with c5:
    active_count = 0
    # Newest Summary row of each station (follows the Station filter), added together
    if {"Station", "Charging_Bays"}.issubset(summary_df.columns):
        _newest = summary_df.dropna(subset=["Station"]).groupby("Station").tail(1)
        if _sel_station != "All Stations":
            _newest = _newest[_newest["Station"] == _sel_station]
        active_count = int(pd.to_numeric(_newest["Charging_Bays"], errors="coerce").fillna(0).sum())
    elif not latest.empty:
        for col in ["Charging_Bays", "Status_Summary", "Bays_Status"]:
            if col in latest and pd.notna(latest[col]):
                m = re.search(r"charging\s*[:\-]?\s*(\d+)", str(latest[col]), flags=re.I)
                if m:
                    active_count = int(m.group(1))
                    break
                try:
                    active_count = int(float(latest[col]))
                    break
                except (ValueError, TypeError):
                    pass
    if active_count == 0 and "Station" not in summary_df.columns and not bays_df.empty:
        ts_col = next((c for c in ["Capture_Timestamp", "Timestamp", "Date"] if c in bays_df.columns), None)
        latest_bays = bays_df[bays_df[ts_col] == bays_df[ts_col].iloc[-1]] if ts_col else bays_df.iloc[-1:]
        status_col = next((c for c in ["Status", "Bay_Status", "State"] if c in latest_bays.columns), None)
        if status_col:
            active_count = int(latest_bays[status_col].astype(str).str.contains(r"\bCHARGING\b", case=False, na=False).sum())
        else:
            active_count = int(latest_bays.astype(str).apply(lambda r: r.str.contains(r"\bCHARGING\b", case=False, na=False).any(), axis=1).sum())
    st.metric("Active Charging (Latest)", str(active_count))

# --- Tabs for the 3 Excel Sheets ---
tab1, tab2, tab3 = st.tabs(["📊 Summary", "🔌 Bay Details", "🧾 Sessions"])

with tab1:
    st.subheader("Charging Session")
    
    start_col = next((c for c in ["Start_Charge", "Start_Time", "Start"] if c in sessions_df.columns), None)
    if start_col and not sessions_df.empty:
        s_df = sessions_df.copy()
        s_df["_start"] = pd.to_datetime(s_df[start_col], errors="coerce")
        s_df = s_df.dropna(subset=["_start"])
        
        if not s_df.empty:
            max_date = s_df["_start"].max()
            
            # Default start date: 2026-12-18, default end date: most recent date from data
            
            filt_col1, filt_col2, filt_col3 = st.columns([2, 2, 1.5], vertical_alignment="bottom")
            with filt_col1:
                dr1 = st.date_input("Date Range 1", [_default_range_start, _default_range_end], key="date_range_1")
            with filt_col2:
                # Default Station set to PS KLIA 2 if present
                station_options = _station_options
                default_idx = _default_station_idx
                station_sel = st.selectbox("Station", station_options, index=default_idx, key="station_sel")
            with filt_col3:
                search_btn = st.button("Search", type="primary", use_container_width=True)
            
            # Filter by date range
            # (same helper as the KPI cards, so all numbers match)
            filtered_s_df = apply_filters(s_df, dr1, station_sel)
            total_customers_filtered = len(filtered_s_df)
            
            # Aggregation into hourly sessions (00:00 to 23:00)
            filtered_s_df["_hour"] = filtered_s_df["_start"].dt.hour
            hourly_counts = filtered_s_df.groupby("_hour").size().reindex(range(24), fill_value=0)
            
            # Avg. customer / 1 hour = total / real hours in range (same value as the KPI card)
            _chart_hours = range_hours(dr1)
            avg_cust_per_hour = (total_customers_filtered / _chart_hours) if _chart_hours > 0 else 0.0
            # Dashed line = average height of the 24 bars (total / 24 hour-slots)
            avg_per_slot = total_customers_filtered / 24.0
            
            hour_labels = [f"{h:02d}:00 - {h+1:02d}:00" for h in range(24)]
            dr_label = f"{dr1[0].strftime('%Y-%m-%d')} - {dr1[1].strftime('%Y-%m-%d')}" if isinstance(dr1, (list, tuple)) and len(dr1) == 2 else "Selected Period"
            
            # Text values above chart
            st.markdown(
                f"""
                <div style='margin-bottom: 12px; line-height: 1.4;'>
                    <p style='color: #b8ccb8; font-size: 0.9rem; margin: 0; font-weight: 500;'>Total Customer: <strong style='color: #00ff66;'>{total_customers_filtered:,}</strong></p>
                    <p style='color: #b8ccb8; font-size: 0.85rem; margin: 0; font-weight: 500;'>Avg. Customer / 1 Hour: <strong style='color: #ff9900;'>{avg_cust_per_hour:.1f}</strong></p>
                </div>
                """, 
                unsafe_allow_html=True
            )
            
            # Plotly Bar Chart
            fig = go.Figure()
            
            # Charging session bars
            fig.add_trace(
                go.Bar(
                    x=hour_labels,
                    y=hourly_counts.values,
                    name=dr_label,
                    marker_color="#00A896",
                    hovertemplate="%{x}<br><b>%{y} sessions</b><extra></extra>",
                    width=0.45,
                )
            )
            
            # Orange small dashed line for average hourly customers
            fig.add_trace(
                go.Scatter(
                    x=hour_labels,
                    y=[avg_per_slot] * 24,
                    mode="lines",
                    name=f"Avg. per hour slot ({avg_per_slot:.1f})",
                    line=dict(color="#FF9900", width=1.5, dash="dash"),
                    hovertemplate=f"Avg. per hour slot: {avg_per_slot:.1f}<extra></extra>",
                )
            )
            
            fig.update_layout(
                template="plotly_dark",
                plot_bgcolor="#050505",
                paper_bgcolor="#050505",
                bargap=0.3,
                legend=dict(
                    orientation="h",
                    yanchor="bottom",
                    y=-0.2,
                    xanchor="center",
                    x=0.5,
                    font=dict(color="#b8ccb8", size=12)
                ),
                margin=dict(l=50, r=20, t=10, b=50),
                height=450,
                hovermode="x unified",
            )
            
            fig.update_xaxes(
                tickmode="array",
                tickvals=hour_labels[::2],
                tickfont=dict(color="#b8ccb8", size=11),
                gridcolor="#1a1a1a",
                showgrid=False,
            )
            
            fig.update_yaxes(
                tickfont=dict(color="#b8ccb8", size=11),
                gridcolor="#222222",
                showgrid=True,
                zeroline=True,
                zerolinecolor="#333333",
            )
            
            st.plotly_chart(fig, use_container_width=True)

            # --- Daily pattern: total users per day, 18 Dec to latest data (follows Station) ---
            st.subheader("Daily Total User Pattern")

            day_start = pd.Timestamp(_default_range_start)
            day_end = max(_last_data_ts.normalize(), day_start)
            all_days = pd.date_range(day_start, day_end, freq="D")

            day_sessions = s_df
            day_captures = summary_df
            if station_sel != "All Stations":
                if "Station" in day_sessions.columns:
                    day_sessions = day_sessions[day_sessions["Station"] == station_sel]
                if "Station" in day_captures.columns:
                    day_captures = day_captures[day_captures["Station"] == station_sel]

            daily_counts = day_sessions.groupby(day_sessions["_start"].dt.normalize()).size().reindex(all_days, fill_value=0)

            # A day with no session AND no capture means no data: leave a gap instead of showing 0
            if "Capture_Timestamp" in day_captures.columns:
                captured_days = pd.to_datetime(day_captures["Capture_Timestamp"], errors="coerce").dt.normalize()
                daily_counts = daily_counts.where((daily_counts > 0) | daily_counts.index.isin(captured_days))

            day_fig = go.Figure(
                go.Scatter(
                    x=all_days,
                    y=daily_counts.values,
                    mode="lines+markers+text",
                    name="Total users per day",
                    line=dict(color="#00ff66", width=2.5),
                    marker=dict(size=7),
                    text=["" if pd.isna(v) else f"{int(v):,}" for v in daily_counts.values],
                    textposition="top center",
                    textfont=dict(color="#b8ccb8", size=11),
                    connectgaps=False,
                    cliponaxis=False,
                    hovertemplate="%{x|%a, %d %b %Y}<br><b>%{y} users</b><extra></extra>",
                )
            )
            day_fig.update_layout(
                template="plotly_dark",
                plot_bgcolor="#050505",
                paper_bgcolor="#050505",
                margin=dict(l=50, r=20, t=30, b=50),
                height=380,
                showlegend=False,
            )
            day_fig.update_xaxes(
                tickformat="%d %b<br>%a",
                dtick=86400000 if len(all_days) <= 20 else None,
                tickfont=dict(color="#b8ccb8", size=11),
                showgrid=False,
            )
            day_fig.update_yaxes(
                rangemode="tozero",
                tickfont=dict(color="#b8ccb8", size=11),
                gridcolor="#222222",
            )
            st.plotly_chart(day_fig, use_container_width=True)
            st.caption(f"{day_end:%d %b} is counted up to the last capture, so it may still increase.")
            
        else:
            st.info("No valid session data found to build the charging sessions chart.")
    else:
        st.info("Sessions sheet has no start-time column to build the charging sessions chart.")
        
    st.dataframe(summary_df.iloc[::-1], use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Bay Details Log")
    search_bay = st.text_input("Filter Bay / Status", "")
    view_bays = bays_df.copy()
    if search_bay:
        mask = view_bays.astype(str).apply(lambda col: col.str.contains(search_bay, case=False, na=False)).any(axis=1)
        view_bays = view_bays[mask]
    st.dataframe(view_bays.iloc[::-1], use_container_width=True, hide_index=True)

with tab3:
    st.subheader("Sessions (Revenue, Duration & User_ID)")
    search_sess = st.text_input("Filter Session / Bay / User_ID", "")
    view_sess = sessions_df.copy()
    if search_sess:
        mask = view_sess.astype(str).apply(lambda col: col.str.contains(search_sess, case=False, na=False)).any(axis=1)
        view_sess = view_sess[mask]
    st.dataframe(view_sess.iloc[::-1], use_container_width=True, hide_index=True)
