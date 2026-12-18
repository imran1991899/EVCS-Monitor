import io
import re
import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from plotly.subplots import make_subplots
from pathlib import Path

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
        border: 1px solid #00ff66;
        border-radius: 10px;
        padding: 12px 16px;
    }
    [data-testid="stMetricValue"] { color: #00ff66; font-weight: 700; }
    [data-testid="stMetricLabel"] { color: #b8ccb8; }
    .last-updated-value {
        color: #00ff66;
        font-weight: 700;
        font-size: 1.15rem;
        line-height: 1.6;
        margin-top: 0.25rem;
    }
    .multi-metric {
        background-color: #0d140d;
        border: 1px solid #00ff66;
        border-radius: 10px;
        padding: 12px 16px;
        min-height: 106px;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 8px;
        box-sizing: border-box;
    }
    .multi-metric .mm-item { flex: 1; text-align: center; }
    .multi-metric .mm-value {
        color: #00ff66;
        font-weight: 700;
        font-size: 2rem;
        line-height: 1.2;
    }
    .multi-metric .mm-label {
        color: #b8ccb8;
        font-size: 0.8rem;
        margin-top: 2px;
    }
    </style>
""", unsafe_allow_html=True)

EXCEL_PATH = Path(__file__).resolve().parent / "gentari_charging_log.xlsx"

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
    summary = pd.read_excel(path, sheet_name="Summary")
    bays = pd.read_excel(path, sheet_name="Bay_Details")
    sessions = pd.read_excel(path, sheet_name="Sessions")
    return summary, bays, sessions

ctrl_col1, ctrl_col2 = st.columns([1, 4], vertical_alignment="center")
with ctrl_col1:
    if st.button("🔄 Refresh Data"):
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
    if not EXCEL_PATH.exists():
        st.error(f"Excel file not found at `{EXCEL_PATH}`. Upload `gentari_charging_log.xlsx` to your GitHub repo next to `app.py` or use the Excel upload control above.")
        st.stop()
    mtime = EXCEL_PATH.stat().st_mtime
    summary_df, bays_df, sessions_df = load_excel_from_path(str(EXCEL_PATH), mtime)
    st.caption(f"Source: Repo / GitHub file — `{EXCEL_PATH.name}` ({len(sessions_df)} sessions)")

# --- Top KPIs from latest Summary row ---
latest = summary_df.iloc[-1] if not summary_df.empty else pd.Series()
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
    dur_col = next((c for c in ["Duration_Mins", "Est_Duration_Mins", "Duration"] if c in sessions_df.columns), None)
    if dur_col and not sessions_df.empty:
        dur_series = pd.to_numeric(sessions_df[dur_col], errors="coerce")
        if "User_ID" in sessions_df.columns:
            avg_dur = sessions_df.assign(_dur=dur_series).groupby("User_ID", dropna=False)["_dur"].mean().mean()
        else:
            avg_dur = dur_series.mean()
        avg_dur_text = f"{avg_dur:,.1f} min" if not pd.isna(avg_dur) else "0.0 min"
    else:
        avg_dur_text = "0.0 min"
    st.metric("Avg. Duration / Customer", avg_dur_text)
with c3:
    total_sessions = len(sessions_df)
    avg_hr_text = "0.0"
    avg_mo_text = f"{total_sessions:,}"
    _s_col = next((c for c in ["Start_Charge", "Start_Time", "Start"] if c in sessions_df.columns), None)
    _e_col = next((c for c in ["End_Charge", "End_Time", "End"] if c in sessions_df.columns), None)
    if _s_col and total_sessions:
        _starts = pd.to_datetime(sessions_df[_s_col], errors="coerce").dropna()
        if not _starts.empty:
            _t_start = _starts.min()
            _cands = [_starts.max()]
            if _e_col:
                _ends = pd.to_datetime(sessions_df[_e_col], errors="coerce").dropna()
                if not _ends.empty:
                    _cands.append(_ends.max())
            try:
                _cands.append(pd.to_datetime(last_updated_raw))
            except Exception:
                pass
            _t_end = max(_cands)
            _hours = max((_t_end - _t_start).total_seconds() / 3600, 1.0)
            _months = max((_t_end.year - _t_start.year) * 12 + (_t_end.month - _t_start.month) + 1, 1)
            avg_hr_text = f"{total_sessions / _hours:,.1f}"
            avg_mo_text = f"{total_sessions / _months:,.0f}"
    st.markdown(
        f"""
<div class="multi-metric">
<div class="mm-item"><div class="mm-value">{avg_hr_text}</div><div class="mm-label">Avg. Hours :</div></div>
<div class="mm-item"><div class="mm-value">{avg_mo_text}</div><div class="mm-label">Avg. Month :</div></div>
<div class="mm-item"><div class="mm-value">{total_sessions}</div><div class="mm-label">Total User :</div></div>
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
    st.subheader("Summary History")
    start_col = next((c for c in ["Start_Charge", "Start_Time", "Start"] if c in sessions_df.columns), None)
    if start_col and not sessions_df.empty:
        s_df = sessions_df.copy()
        s_df["_start"] = pd.to_datetime(s_df[start_col], errors="coerce")
        s_df["_dur"] = pd.to_numeric(s_df[dur_col], errors="coerce") if dur_col else float("nan")
        s_df["_uid"] = s_df["User_ID"].astype(str) if "User_ID" in s_df.columns else s_df.index.astype(str)
        s_df = s_df.dropna(subset=["_start"])
        if not s_df.empty:
            gran = st.radio("Group by", ["Hourly", "Daily"], horizontal=True)
            freq = "60min" if gran == "Hourly" else "D"
            s_df["_bucket"] = s_df["_start"].dt.floor(freq)

            first_seen = s_df.sort_values("_start").drop_duplicates("_uid")
            new_cust = first_seen.groupby("_bucket").size()
            avg_dur_b = s_df.groupby("_bucket")["_dur"].mean()

            full_idx = pd.date_range(s_df["_bucket"].min(), s_df["_bucket"].max(), freq=freq)
            trend = pd.DataFrame(index=full_idx)
            trend["New_Customers"] = new_cust.reindex(full_idx).fillna(0)
            trend["Total_Customers"] = trend["New_Customers"].cumsum()
            trend["Avg_Duration"] = avg_dur_b.reindex(full_idx)
            trend = trend.reset_index().rename(columns={"index": "Time"})

            fig = make_subplots(specs=[[{"secondary_y": True}]])
            fig.add_trace(
                go.Scatter(
                    x=trend["Time"], y=trend["Total_Customers"],
                    mode="lines+markers", name="Total Customers",
                    line=dict(color="#00ff66", width=3),
                    hovertemplate="%{x|%d %b %Y %H:%M}<br>Total customers: %{y}<extra></extra>",
                ),
                secondary_y=False,
            )
            fig.add_trace(
                go.Scatter(
                    x=trend["Time"], y=trend["Avg_Duration"],
                    mode="lines+markers", name="Avg. Duration Charge (min)",
                    line=dict(color="#00c8ff", width=3, dash="dot"),
                    connectgaps=True,
                    hovertemplate="%{x|%d %b %Y %H:%M}<br>Avg duration: %{y:.1f} min<extra></extra>",
                ),
                secondary_y=True,
            )
            fig.update_layout(
                template="plotly_dark",
                plot_bgcolor="#050505",
                paper_bgcolor="#050505",
                legend=dict(orientation="h", y=1.12, x=0),
                hovermode="x unified",
            )
            fig.update_xaxes(title_text="Time @ Date", tickformat="%H:%M\n%d %b %Y")
            fig.update_yaxes(title_text="Total Customers", secondary_y=False)
            fig.update_yaxes(title_text="Duration Charge (min)", secondary_y=True, showgrid=False)
            st.plotly_chart(fig, use_container_width=True)
        else:
            st.info("No valid start times found in Sessions to build the chart.")
    else:
        st.info("Sessions sheet has no start-time column (e.g. Start_Charge) to build the chart.")

    # --- Pattern chart: Start_Charge (y) vs End_Charge (x), one point per User_ID ---
    st.subheader("Charging Pattern — Start vs End per User")
    end_col = next((c for c in ["End_Charge", "End_Time", "End"] if c in sessions_df.columns), None)
    if start_col and end_col and not sessions_df.empty:
        p_df = sessions_df.copy()
        p_df["_start"] = pd.to_datetime(p_df[start_col], errors="coerce")
        p_df["_end"] = pd.to_datetime(p_df[end_col], errors="coerce")
        p_df["_dur"] = pd.to_numeric(p_df[dur_col], errors="coerce") if dur_col else float("nan")
        p_df["_uid"] = p_df["User_ID"].astype(str) if "User_ID" in p_df.columns else p_df.index.astype(str)
        p_df["_bay"] = p_df["Bay"].astype(str) if "Bay" in p_df.columns else "-"
        p_df = p_df.dropna(subset=["_start"])

        if not p_df.empty:
            # Sessions still charging have no End_Charge yet -> use latest capture time as provisional end
            try:
                now_ts = pd.to_datetime(last_updated_raw)
            except Exception:
                now_ts = pd.NaT
            if pd.isna(now_ts):
                now_ts = p_df["_start"].max()
            ongoing = p_df["_end"].isna()
            p_df.loc[ongoing, "_end"] = now_ts

            done_df = p_df[~ongoing]
            live_df = p_df[ongoing]

            dur_min = float(p_df["_dur"].min()) if p_df["_dur"].notna().any() else 0.0
            dur_max = float(p_df["_dur"].max()) if p_df["_dur"].notna().any() else 1.0

            fig2 = go.Figure()
            hover = (
                "<b>%{customdata[0]}</b><br>Bay: %{customdata[1]}"
                "<br>Start: %{y|%d %b %Y %H:%M:%S}<br>End: %{x|%d %b %Y %H:%M:%S}"
                "<br>Duration: %{customdata[2]:.1f} min<extra></extra>"
            )
            if not done_df.empty:
                fig2.add_trace(
                    go.Scatter(
                        x=done_df["_end"], y=done_df["_start"],
                        mode="markers", name="Completed",
                        marker=dict(
                            size=9, symbol="circle",
                            color=done_df["_dur"], coloraxis="coloraxis",
                            line=dict(width=0.5, color="#050505"),
                        ),
                        customdata=done_df[["_uid", "_bay", "_dur"]].values,
                        hovertemplate=hover,
                    )
                )
            if not live_df.empty:
                fig2.add_trace(
                    go.Scatter(
                        x=live_df["_end"], y=live_df["_start"],
                        mode="markers", name="Still charging (end = last update)",
                        marker=dict(
                            size=11, symbol="diamond-open",
                            color=live_df["_dur"], coloraxis="coloraxis",
                            line=dict(width=2),
                        ),
                        customdata=live_df[["_uid", "_bay", "_dur"]].values,
                        hovertemplate=hover,
                    )
                )
            fig2.update_layout(
                template="plotly_dark",
                plot_bgcolor="#050505",
                paper_bgcolor="#050505",
                legend=dict(orientation="h", y=1.12, x=0),
                coloraxis=dict(
                    colorscale="Viridis", cmin=dur_min, cmax=dur_max,
                    colorbar=dict(title="Duration (min)"),
                ),
                height=520,
            )
            fig2.update_xaxes(title_text="End Charge", tickformat="%H:%M\n%d %b %Y")
            fig2.update_yaxes(title_text="Start Charge", tickformat="%H:%M\n%d %b %Y")
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("No valid start times found in Sessions to build the pattern chart.")
    else:
        st.info("Sessions sheet needs both Start_Charge and End_Charge columns to build the pattern chart.")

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
