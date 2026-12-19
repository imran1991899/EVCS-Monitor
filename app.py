import io
import re
import time
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from pathlib import Path
from datetime import date, datetime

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
    </style>
""", unsafe_allow_html=True)

EXCEL_PATH = Path(__file__).resolve().parent / "gentari_charging_log.xlsx"

# Auto-sync: local file written by capture_gentari.py (works when the dashboard runs on that PC)
LOCAL_EXCEL_PATH = Path(r"C:\Users\Hello\Documents\pythonTEST\gentari_charging_log.xlsx")
AUTO_REFRESH_SECONDS = 60  # 1 minute

# Sessions shorter than this are not valid (detection glitches / not a real charge) and are ignored everywhere
MIN_VALID_DURATION_MINS = 4.0

# Remember when this full run started (used by the auto-refresh timer below)
st.session_state["_last_full_run"] = time.time()

st.title("⚡ Gentari PS KLIA 2 — Live Charging Monitor")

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

# --- Remove invalid sessions (duration below MIN_VALID_DURATION_MINS) ---
# Done once here, so the KPI cards, the chart and the Sessions table never see them.
_dur_col_valid = next((c for c in ["Duration_Mins", "Est_Duration_Mins", "Duration"] if c in sessions_df.columns), None)
_removed_short_sessions = 0
if _dur_col_valid and not sessions_df.empty:
    _dur_numeric = pd.to_numeric(sessions_df[_dur_col_valid], errors="coerce")
    _valid_mask = _dur_numeric >= MIN_VALID_DURATION_MINS
    _removed_short_sessions = int((~_valid_mask).sum())
    sessions_df = sessions_df[_valid_mask].copy()
    if _removed_short_sessions:
        st.caption(f"Ignored {_removed_short_sessions:,} session(s) shorter than {MIN_VALID_DURATION_MINS:g} min (not counted as valid data).")

# --- Top KPIs from latest Summary row ---
latest = summary_df.iloc[-1] if not summary_df.empty else pd.Series()

# ---------------------------------------------------------------------------
# Shared filter logic: Date Range 1 + Station.
# The KPI cards (above the tabs) and the chart (inside tab 1) both use these
# helpers, so every number follows the same filtered data.
# ---------------------------------------------------------------------------
# Avg. User / Month mode:
#   "actual"    -> total users in the selected range / number of calendar months in that range (no guessing)
#   "projected" -> hourly rate x 24 x DAYS_PER_MONTH (a forecast; unreliable when only 1-2 days of data exist)
MONTH_MODE = "actual"
DAYS_PER_MONTH = "projected"            # only used when MONTH_MODE = "projected"/"30"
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


def range_months(dr):
    """Number of calendar months touched by the selected range (at least 1)."""
    r_start, r_end = range_bounds(dr)
    if r_start is None or r_end < r_start:
        return 1
    last = r_end - pd.Timedelta(seconds=1) if r_end > r_start else r_end
    return max((last.year - r_start.year) * 12 + (last.month - r_start.month) + 1, 1)


# Current widget values (Streamlit keeps them in session_state between reruns)
_sel_dr = st.session_state.get("date_range_1", [_default_range_start, _default_range_end])
_sel_station = st.session_state.get("station_sel", _station_options[_default_station_idx])
if _sel_station not in _station_options:
    _sel_station = _station_options[_default_station_idx]

kpi_sessions_df = apply_filters(_valid_sessions, _sel_dr, _sel_station) if not _valid_sessions.empty else sessions_df.iloc[0:0]
kpi_hours = range_hours(_sel_dr)
kpi_total_users = len(kpi_sessions_df)
kpi_avg_per_hour = (kpi_total_users / kpi_hours) if kpi_hours > 0 else None   # users per real hour
if MONTH_MODE == "projected":
    kpi_avg_per_month = (kpi_avg_per_hour * 24 * DAYS_PER_MONTH) if kpi_avg_per_hour is not None else None
else:
    kpi_avg_per_month = (kpi_total_users / range_months(_sel_dr)) if kpi_hours > 0 else None

c1, c2, c3, c4 = st.columns(4)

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
    avg_hour_text = f"{kpi_avg_per_hour:.1f}" if kpi_avg_per_hour is not None else "N/A"
    avg_month_text = f"{kpi_avg_per_month:,.0f}" if kpi_avg_per_month is not None else "N/A"
    st.markdown(
        f"""
        <div class="multi-metric">
            <div class="mm-col"><span class="mm-value">{avg_hour_text}</span><span class="mm-label"><span class="mm-frac"><span class="mm-top">Avg. User</span><span class="mm-bottom">Hours</span></span>:</span></div>
            <div class="mm-col"><span class="mm-value">{avg_month_text}</span><span class="mm-label"><span class="mm-frac"><span class="mm-top">Avg. User</span><span class="mm-bottom">Month</span></span>:</span></div>
            <div class="mm-col"><span class="mm-value">{total_sessions:,}</span><span class="mm-label">Total User :</span></div>
        </div>
        """,
        unsafe_allow_html=True,
    )
with c4:
    active_count = 0
    if not latest.empty:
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
    if active_count == 0 and not bays_df.empty:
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
