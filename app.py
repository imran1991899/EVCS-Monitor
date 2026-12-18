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
    </style>
""", unsafe_allow_html=True)

CANDIDATE_EXCEL_PATHS = [
    Path("gentariMonitor/gentari_charging_log.xlsx"),
    Path("gentari_charging_log.xlsx"),
    Path(__file__).resolve().parent / "gentariMonitor/gentari_charging_log.xlsx",
    Path(__file__).resolve().parent.parent / "gentari_charging_log.xlsx",
    Path(__file__).resolve().parent / "gentari_charging_log.xlsx",
    Path(r"C:\Users\Admin\Downloads\EVCS Monitor lattop\gentari_charging_log.xlsx"),
]
existing_paths = [p for p in CANDIDATE_EXCEL_PATHS if p.exists()]
EXCEL_PATH = (
    max(existing_paths, key=lambda p: p.stat().st_mtime)
    if existing_paths
    else CANDIDATE_EXCEL_PATHS[0]
)

st.title("⚡ Gentari PS KLIA 2 — Live Charging Monitor")

if not EXCEL_PATH.exists():
    st.error(f"Excel file not found at `{EXCEL_PATH}`. Push your latest file from the laptop to GitHub.")
    st.stop()

@st.cache_data(ttl=60)
def load_excel_data(path: Path):
    summary = pd.read_excel(path, sheet_name="Summary")
    bays = pd.read_excel(path, sheet_name="Bay_Details")
    sessions = pd.read_excel(path, sheet_name="Sessions")
    return summary, bays, sessions

if st.button("🔄 Refresh Data"):
    st.cache_data.clear()

summary_df, bays_df, sessions_df = load_excel_data(EXCEL_PATH)

# --- Top KPIs from latest Summary row ---
latest = summary_df.iloc[-1] if not summary_df.empty else pd.Series()
c1, c2, c3, c4 = st.columns(4)

with c1:
    st.metric("Last Updated", str(latest.get("Capture_Timestamp", latest.get("Timestamp", latest.get("Date", "N/A")))))
with c2:
    rev_col = next((c for c in ["Est_Total_Charge_RM", "Est_Revenue", "Total_Cost"] if c in sessions_df.columns), None)
    est_rev = pd.to_numeric(sessions_df[rev_col], errors="coerce").sum() if rev_col else 0.0
    st.metric("Total Est. Revenue (RM)", f"{est_rev:,.2f}" if not pd.isna(est_rev) else "0.00")
with c3:
    total_sessions = len(sessions_df)
    st.metric("Tracked Sessions", f"{total_sessions}")
with c4:
    active_count = int(latest.get("Charging_Bays", 0)) if not latest.empty and "Charging_Bays" in latest else (
        int((bays_df.iloc[-1:].astype(str).apply(lambda r: r.str.contains("CHARGING", case=False).any(), axis=1)).sum()) if not bays_df.empty else 0
    )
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
