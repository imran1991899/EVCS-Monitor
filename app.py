import io
import re
import streamlit as st
import pandas as pd
import plotly.express as px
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
    last_updated = str(latest.get("Capture_Timestamp", latest.get("Timestamp", latest.get("Date", "N/A"))))
    st.markdown(
        f"""
        <div data-testid="stMetric">
            <div data-testid="stMetricLabel">Last Updated</div>
            <div class="last-updated-value">{last_updated}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )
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
    st.metric("Total User", f"{total_sessions}")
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
    if not summary_df.empty:
        num_cols = summary_df.select_dtypes(include="number").columns.tolist()
        if num_cols and summary_df.columns[0] != num_cols[0]:
            selected_col = st.selectbox("Select metric to chart", num_cols)
            fig = px.line(
                summary_df,
                x=summary_df.columns[0],
                y=selected_col,
                template="plotly_dark",
                color_discrete_sequence=["#00ff66"],
            )
            fig.update_layout(plot_bgcolor="#050505", paper_bgcolor="#050505")
            st.plotly_chart(fig, use_container_width=True)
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
