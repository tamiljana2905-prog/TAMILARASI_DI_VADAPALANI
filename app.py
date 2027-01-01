import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import date, datetime, timedelta
from io import BytesIO
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os

st.set_page_config(
    page_title="Drug Inspection Management Portal",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# Google Sheet ID
DEFAULT_SHEET_ID = "1RYYZZjta9aoCUNDuwztj7HODVLHEm0628KK2Iv-KETQ"

# --- Modern Monochrome Navy Blue UI Styling ---
st.markdown("""
    <style>
        /* Hide Sidebar */
        [data-testid="collapsedControl"] { display: none; }
        section[data-testid="stSidebar"] { display: none; }

        /* Page Background */
        .stApp {
            background-color: #F4F7FA;
        }

        /* Header Banner */
        .main-header {
            background: linear-gradient(135deg, #0F2544 0%, #1B365D 100%);
            padding: 1.4rem 1.8rem;
            border-radius: 10px;
            color: #FFFFFF;
            box-shadow: 0 4px 12px rgba(15, 37, 68, 0.15);
            margin-bottom: 1.2rem;
        }
        .main-header h2 {
            margin: 0;
            color: #FFFFFF;
            font-size: 1.65rem;
            font-weight: 700;
            letter-spacing: 0.3px;
        }
        .main-header p {
            margin: 0.3rem 0 0 0;
            color: #CBD5E1;
            font-size: 0.92rem;
        }

        /* Metric Cards */
        div[data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #DCE3EC;
            border-top: 4px solid #1B365D;
            padding: 16px 18px;
            border-radius: 8px;
            box-shadow: 0 2px 6px rgba(27, 54, 93, 0.06);
        }
        div[data-testid="stMetricLabel"] {
            color: #475569;
            font-weight: 600;
            font-size: 0.9rem;
        }
        div[data-testid="stMetricValue"] {
            color: #0F2544;
            font-weight: 700;
        }

        /* Top Navigation Tabs */
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            background-color: #E2E8F0;
            padding: 6px;
            border-radius: 10px;
        }
        .stTabs [data-baseweb="tab"] {
            height: 44px;
            padding: 0 20px;
            border-radius: 8px;
            font-weight: 600;
            color: #1B365D;
            background-color: transparent;
        }
        .stTabs [aria-selected="true"] {
            background-color: #1B365D !important;
            color: #FFFFFF !important;
            box-shadow: 0 2px 6px rgba(27, 54, 93, 0.2);
        }

        /* Firm Summary Card */
        .firm-card {
            background-color: #FFFFFF;
            border: 1px solid #DCE3EC;
            border-left: 5px solid #1B365D;
            border-radius: 8px;
            padding: 14px 18px;
            margin: 10px 0 16px 0;
            box-shadow: 0 2px 6px rgba(27, 54, 93, 0.05);
            color: #1E293B;
            line-height: 1.6;
        }
        .firm-card .firm-title {
            font-size: 1.1rem;
            font-weight: 700;
            color: #0F2544;
            margin-bottom: 4px;
        }
        .firm-card .firm-badge {
            display: inline-block;
            background-color: #EBF0F5;
            color: #1B365D;
            padding: 2px 10px;
            border-radius: 12px;
            font-size: 0.8rem;
            font-weight: 600;
            margin-left: 8px;
        }

        /* Section Sub-headers inside Forms */
        .section-label {
            color: #1B365D;
            font-size: 0.95rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.5px;
            border-bottom: 2px solid #E2E8F0;
            padding-bottom: 4px;
            margin: 14px 0 10px 0;
        }

        /* Expander Styling */
        div[data-testid="stExpander"] {
            background-color: #FFFFFF;
            border: 1px solid #DCE3EC;
            border-radius: 8px;
            box-shadow: 0 1px 4px rgba(27, 54, 93, 0.04);
        }

        /* Form Container */
        div[data-testid="stForm"] {
            background-color: #FFFFFF;
            border: 1px solid #DCE3EC;
            border-radius: 10px;
            padding: 20px;
            box-shadow: 0 2px 8px rgba(27, 54, 93, 0.05);
        }

        /* Progress Bar Navy Color */
        .stProgress > div > div > div > div {
            background-color: #1B365D;
        }
    </style>
""", unsafe_allow_html=True)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SHOP_COLS = [
    "S.NO", "form20_license", "form21_license", "form20b_license",
    "form21b_license", "firm_name", "address", "pin_code",
    "ret_done_date", "ret_exp_date", "business_licence_type"
]

LOG_COLS = [
    "Log_ID", "Inspection_Date", "Time_From", "Time_To", "S.NO", "firm_name",
    "business_licence_type", "pin_code", "Licenses", "Inspection_Type",
    "Pharmacist_or_Competent_Person_Present",
    "Schedule_H1_Register_OK", "H1_Register_Filled_Upto",
    "Sample_Drawn", "Sample_Number",
    "Status", "Remarks", "Follow_Up_Date"
]

# --- Google Sheets Connection ---
@st.cache_resource
def get_gspread_client():
    if os.path.exists("service_account.json"):
        creds = Credentials.from_service_account_file("service_account.json", scopes=SCOPES)
    elif "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=SCOPES)
    else:
        raise FileNotFoundError("Streamlit Secrets or `service_account.json` not found.")
    return gspread.authorize(creds)

def get_workbook():
    client = get_gspread_client()
    sheet_id = st.secrets.get("SHEET_ID", DEFAULT_SHEET_ID) if hasattr(st, "secrets") else DEFAULT_SHEET_ID
    return client.open_by_key(sheet_id)

def ws_to_df(ws, expected_cols):
    values = ws.get_all_values()
    if not values or len(values) < 2:
        return pd.DataFrame(columns=expected_cols)
    headers = [h.strip() for h in values[0]]
    df = pd.DataFrame(values[1:], columns=headers)
    df = df.loc[:, df.columns != ""]
    for c in expected_cols:
        if c not in df.columns:
            df[c] = ""
    return df[expected_cols].fillna("")

@st.cache_data(ttl=60)
def load_data():
    wb = get_workbook()

    # 1. Load Master Sheet (first tab)
    shops_ws = wb.get_worksheet(0)
    shops_df = ws_to_df(shops_ws, SHOP_COLS)

    # 2. Load or Auto-Create Inspection_Logs
    try:
        logs_ws = wb.worksheet("Inspection_Logs")
    except gspread.WorksheetNotFound:
        logs_ws = wb.add_worksheet(title="Inspection_Logs", rows="2000", cols="20")
        logs_ws.append_row(LOG_COLS)

    logs_df = ws_to_df(logs_ws, LOG_COLS)

    # Compute Last_Inspected_Date & Last_Status (excluding Grant & Surrender)
    if not logs_df.empty and not shops_df.empty:
        non_excluded_logs = logs_df[
            ~logs_df["Inspection_Type"].str.strip().str.lower().isin(["grant", "surrender"])
        ]
        if not non_excluded_logs.empty:
            latest_logs = (
                non_excluded_logs.sort_values("Inspection_Date")
                .groupby("S.NO", as_index=False)
                .last()[["S.NO", "Inspection_Date", "Status"]]
                .rename(columns={"Inspection_Date": "Last_Inspected_Date", "Status": "Last_Status"})
            )
            shops_df = shops_df.merge(latest_logs, on="S.NO", how="left").fillna("")
        else:
            shops_df["Last_Inspected_Date"] = ""
            shops_df["Last_Status"] = ""
    else:
        shops_df["Last_Inspected_Date"] = ""
        shops_df["Last_Status"] = ""

    return shops_df, logs_df

def save_inspection_to_sheet(log_row):
    wb = get_workbook()
    logs_ws = wb.worksheet("Inspection_Logs")
    logs_ws.append_row(log_row, value_input_option="USER_ENTERED")
    st.cache_data.clear()

def delete_inspection_from_sheet(log_id):
    wb = get_workbook()
    logs_ws = wb.worksheet("Inspection_Logs")
    cell = logs_ws.find(log_id)
    if cell:
        logs_ws.delete_rows(cell.row)
        st.cache_data.clear()
        return True
    return False

def add_shop_to_sheet(shop_row):
    wb = get_workbook()
    shops_ws = wb.get_worksheet(0)
    shops_ws.append_row(shop_row, value_input_option="USER_ENTERED")
    st.cache_data.clear()

def format_licenses(row):
    lics = []
    if str(row["form20_license"]).strip(): lics.append(f"20: {row['form20_license']}")
    if str(row["form21_license"]).strip(): lics.append(f"21: {row['form21_license']}")
    if str(row["form20b_license"]).strip(): lics.append(f"20B: {row['form20b_license']}")
    if str(row["form21b_license"]).strip(): lics.append(f"21B: {row['form21b_license']}")
    return " | ".join(lics) if lics else "N/A"

# --- Fortnightly Diary Word (.docx) Generator ---
def generate_fortnightly_docx(start_dt, end_dt, inspector_name, range_name, logs_df, shops_df):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.5)
        section.right_margin = Inches(0.5)

    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"
    style.font.size = Pt(11)

    p_start = f"{start_dt.day}.{start_dt.month}.{start_dt.year}"
    p_end = f"{end_dt.day}.{end_dt.month}.{end_dt.year}"
    title_text = (
        f"Fortnightly Diary of {inspector_name}, Drugs Inspector, "
        f"{range_name} for the Period from {p_start} to {p_end}."
    )
    heading = doc.add_paragraph()
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = heading.add_run(title_text)
    run.bold = True
    run.font.size = Pt(12)
    run.font.name = "Times New Roman"

    addr_map = {}
    if not shops_df.empty:
        for _, r in shops_df.iterrows():
            sno_key = str(r["S.NO"]).strip()
            addr_map[sno_key] = f"{r['address']} - {r['pin_code']}".strip(" -")

    headers = [
        "S.No", "Date", "TIME", "Name and address of\nthe firm",
        "Retail/\nwholesale", "purpose", "Remarks"
    ]
    table = doc.add_table(rows=1, cols=7)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    hdr_cells = table.rows[0].cells
    for idx, text in enumerate(headers):
        hdr_cells[idx].text = text
        for p in hdr_cells[idx].paragraphs:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            for r in p.runs:
                r.bold = True
                r.font.name = "Times New Roman"
                r.font.size = Pt(10.5)

    curr_dt = start_dt
    serial_no = 1
    while curr_dt <= end_dt:
        curr_str = curr_dt.strftime("%Y-%m-%d")
        disp_date = f"{curr_dt.day}.{curr_dt.month}.{curr_dt.strftime('%y')}"

        day_logs = logs_df[logs_df["Inspection_Date"] == curr_str] if not logs_df.empty else pd.DataFrame()

        if not day_logs.empty:
            start_row_idx = len(table.rows)

            for row_i, (_, log) in enumerate(day_logs.iterrows()):
                row_cells = table.add_row().cells
                t_from = str(log.get("Time_From", "")).strip()
                t_to = str(log.get("Time_To", "")).strip()
                time_str = f"{t_from} -\n{t_to}" if (t_from or t_to) else ""

                sno_key = str(log.get("S.NO", "")).strip()
                full_addr = addr_map.get(sno_key, str(log.get("pin_code", "")))
                firm_display = f"{log['firm_name']},\n{full_addr}" if full_addr else str(log["firm_name"])

                row_values = [
                    str(serial_no),
                    disp_date if row_i == 0 else "",
                    time_str,
                    firm_display,
                    str(log.get("business_licence_type", "")),
                    str(log.get("Inspection_Type", "")),
                    str(log.get("Remarks", ""))
                ]
                for idx, val in enumerate(row_values):
                    row_cells[idx].text = val
                    for p in row_cells[idx].paragraphs:
                        for r in p.runs:
                            r.font.name = "Times New Roman"
                            r.font.size = Pt(10)
                serial_no += 1

            # Merge Date column vertically for multiple inspections on the same day
            if len(day_logs) > 1:
                end_row_idx = len(table.rows) - 1
                table.cell(start_row_idx, 1).merge(table.cell(end_row_idx, 1))
        else:
            weekday = curr_dt.weekday()
            if weekday == 5:
                note = "Saturday Holiday"
            elif weekday == 6:
                note = "Sunday Holiday"
            else:
                note = ""

            row_cells = table.add_row().cells
            row_values = [str(serial_no), disp_date, "", note, "", "", ""]
            for idx, val in enumerate(row_values):
                row_cells[idx].text = val
                for p in row_cells[idx].paragraphs:
                    for r in p.runs:
                        r.font.name = "Times New Roman"
                        r.font.size = Pt(10)
            serial_no += 1

        curr_dt += timedelta(days=1)

    col_widths = [Inches(0.45), Inches(0.8), Inches(0.95), Inches(2.2), Inches(0.85), Inches(1.0), Inches(1.25)]
    for row in table.rows:
        for idx, width in enumerate(col_widths):
            row.cells[idx].width = width

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf

# --- Header ---
col_h1, col_h2 = st.columns([5, 1])
with col_h1:
    st.markdown("""
        <div class="main-header">
            <h2>🏥 Drug Inspection Management Portal</h2>
            <p>Live Google Sheets Sync • Daily Inspections, License Tracking & Fortnightly Diary</p>
        </div>
    """, unsafe_allow_html=True)
with col_h2:
    st.write("")
    st.write("")
    if st.button("🔄 Sync Sheet", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

# --- Load Data ---
try:
    shops_df, logs_df = load_data()
except Exception as e:
    st.error(f"Google Sheet connection error: {e}")
    st.stop()

# --- Rearranged User-Friendly Navigation Tabs ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 Dashboard",
    "📝 New Inspection",
    "📑 Reports & Diary",
    "⏳ Pending Shops",
    "➕ Add Firm"
])

# ==========================================
# TAB 1: DASHBOARD
# ==========================================
with tab1:
    total_shops = len(shops_df)
    inspected_df = shops_df[shops_df["Last_Inspected_Date"].str.strip() != ""]
    pending_df_dash = shops_df[shops_df["Last_Inspected_Date"].str.strip() == ""]
    inspected_shops = len(inspected_df)
    pending_shops = len(pending_df_dash)

    today_str = date.today().strftime("%Y-%m-%d")
    tomorrow_str = (date.today() + timedelta(days=1)).strftime("%Y-%m-%d")
    day_after_str = (date.today() + timedelta(days=2)).strftime("%Y-%m-%d")

    today_logs_df = logs_df[logs_df["Inspection_Date"] == today_str]
    today_count = len(today_logs_df)

    # Overall Inspection Progress Bar
    completion_pct = (inspected_shops / total_shops) if total_shops > 0 else 0.0
    st.markdown(f"**Overall Inspection Coverage:** {inspected_shops} / {total_shops} Firms ({completion_pct * 100:.1f}%)")
    st.progress(completion_pct)

    st.write("")

    if "dash_view" not in st.session_state:
        st.session_state.dash_view = None

    def toggle_dash_view(view_name):
        if st.session_state.dash_view == view_name:
            st.session_state.dash_view = None
        else:
            st.session_state.dash_view = view_name

    # 4 Interactive KPI Cards
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.metric("Total Firms", total_shops)
        lbl = "▲ Hide List" if st.session_state.dash_view == "total" else "▼ View List"
        if st.button(lbl, key="btn_total", use_container_width=True):
            toggle_dash_view("total")
            st.rerun()

    with c2:
        st.metric("Today's Inspections", today_count)
        lbl = "▲ Hide Today" if st.session_state.dash_view == "today" else "▼ View Today"
        if st.button(lbl, key="btn_today", use_container_width=True):
            toggle_dash_view("today")
            st.rerun()

    with c3:
        st.metric("Inspected Firms", inspected_shops)
        lbl = "▲ Hide Inspected" if st.session_state.dash_view == "inspected" else "▼ View Inspected"
        if st.button(lbl, key="btn_inspected", use_container_width=True):
            toggle_dash_view("inspected")
            st.rerun()

    with c4:
        st.metric("Pending Firms", pending_shops)
        lbl = "▲ Hide Pending" if st.session_state.dash_view == "pending" else "▼ View Pending"
        if st.button(lbl, key="btn_pending", use_container_width=True):
            toggle_dash_view("pending")
            st.rerun()

    # Display Selected KPI Table
    if st.session_state.dash_view == "total":
        st.markdown(f"#### All Registered Firms ({total_shops})")
        st.dataframe(shops_df[SHOP_COLS], use_container_width=True, hide_index=True)

    elif st.session_state.dash_view == "today":
        st.markdown(f"#### Today's Inspections — {today_str} ({today_count})")
        if not today_logs_df.empty:
            st.dataframe(today_logs_df.iloc[::-1], use_container_width=True, hide_index=True)
        else:
            st.info("No inspections logged today.")

    elif st.session_state.dash_view == "inspected":
        st.markdown(f"#### Inspected Firms ({inspected_shops})")
        if not inspected_df.empty:
            insp_cols = ["S.NO", "firm_name", "business_licence_type", "pin_code", "Last_Inspected_Date", "Last_Status"]
            st.dataframe(inspected_df[insp_cols], use_container_width=True, hide_index=True)
        else:
            st.info("No firms inspected yet.")

    elif st.session_state.dash_view == "pending":
        st.markdown(f"#### Pending Firms ({pending_shops})")
        if not pending_df_dash.empty:
            st.dataframe(pending_df_dash[SHOP_COLS], use_container_width=True, hide_index=True)
        else:
            st.success("All firms have been inspected!")

    st.write("")

    # Follow-Up Schedule (Collapsed by Default)
    if not logs_df.empty:
        fu_df = logs_df[logs_df["Follow_Up_Date"].str.strip() != ""].copy()
        today_fu = fu_df[fu_df["Follow_Up_Date"] == today_str]
        tomorrow_fu = fu_df[fu_df["Follow_Up_Date"] == tomorrow_str]
        day_after_fu = fu_df[fu_df["Follow_Up_Date"] == day_after_str]
        total_fu_count = len(today_fu) + len(tomorrow_fu) + len(day_after_fu)
    else:
        today_fu = tomorrow_fu = day_after_fu = pd.DataFrame()
        total_fu_count = 0

    fu_cols = ["Follow_Up_Date", "firm_name", "pin_code", "Status", "Remarks"]

    with st.expander(f"📅 Follow-Up Schedule — Today / Tomorrow / Day After Tomorrow ({total_fu_count})", expanded=False):
        if total_fu_count == 0:
            st.info("No follow-up inspections scheduled for today, tomorrow, or the day after tomorrow.")
        else:
            if not today_fu.empty:
                st.warning(f"🔔 Due Today ({today_str}): {len(today_fu)} firm(s)")
                st.dataframe(today_fu[fu_cols], use_container_width=True, hide_index=True)

            if not tomorrow_fu.empty:
                st.info(f"📌 Due Tomorrow ({tomorrow_str}): {len(tomorrow_fu)} firm(s)")
                st.dataframe(tomorrow_fu[fu_cols], use_container_width=True, hide_index=True)

            if not day_after_fu.empty:
                st.success(f"🗓️ Due Day After Tomorrow ({day_after_str}): {len(day_after_fu)} firm(s)")
                st.dataframe(day_after_fu[fu_cols], use_container_width=True, hide_index=True)

# ==========================================
# TAB 2: NEW INSPECTION ENTRY
# ==========================================
with tab2:
    if shops_df.empty:
        st.warning("No firms found in the Google Sheet.")
    else:
        st.markdown('<div class="section-label">Step 1: Select Firm</div>', unsafe_allow_html=True)
        f1, f2, f3 = st.columns([1, 1, 2])
        pins = ["All Pin Codes"] + sorted([p for p in shops_df["pin_code"].unique().tolist() if p.strip() != ""])
        types = ["All Types"] + sorted([t for t in shops_df["business_licence_type"].unique().tolist() if t.strip() != ""])

        sel_pin = f1.selectbox("Filter by Pin Code", pins)
        sel_type = f2.selectbox("Filter by Licence Type", types)

        filtered = shops_df.copy()
        if sel_pin != "All Pin Codes":
            filtered = filtered[filtered["pin_code"] == sel_pin]
        if sel_type != "All Types":
            filtered = filtered[filtered["business_licence_type"] == sel_type]

        if filtered.empty:
            st.warning("No firms match the selected filters.")
        else:
            shop_options = filtered.apply(
                lambda r: f"{r['S.NO']} | {r['firm_name']} ({r['pin_code']})", axis=1
            ).tolist()

            selected_label = f3.selectbox("Choose Firm", shop_options)
            selected_sno = selected_label.split(" | ")[0]
            shop_row = filtered[filtered["S.NO"] == selected_sno].iloc[0]
            lic_summary = format_licenses(shop_row)

            # Clean Navy-Accented Firm Summary Card
            st.markdown(f"""
                <div class="firm-card">
                    <div class="firm-title">
                        {shop_row['firm_name']}
                        <span class="firm-badge">{shop_row['business_licence_type']}</span>
                    </div>
                    <div><strong>Address:</strong> {shop_row['address']} - {shop_row['pin_code']}</div>
                    <div><strong>Licenses:</strong> {lic_summary}</div>
                    <div>
                        <strong>Retention:</strong> Done: <code>{shop_row['ret_done_date'] or '-'}</code> |
                        Expiry: <code>{shop_row['ret_exp_date'] or '-'}</code> &nbsp;•&nbsp;
                        <strong>Last Inspected:</strong> <code>{shop_row['Last_Inspected_Date'] or 'Never'}</code>
                    </div>
                </div>
            """, unsafe_allow_html=True)

            with st.form("inspection_form", clear_on_submit=True):
                st.markdown('<div class="section-label">Step 2: Date, Time & Inspection Type</div>', unsafe_allow_html=True)

                dt_c1, dt_c2 = st.columns([1, 2])
                insp_date = dt_c1.date_input("Inspection Date", value=date.today())
                insp_type = dt_c2.selectbox(
                    "Inspection Type",
                    [
                        "Statutory",
                        "Statutory and Sampling",
                        "Complaint",
                        "Suspension of License",
                        "Cancellation of License",
                        "Sampling",
                        "Grant",
                        "Change of Technical Staff",
                        "Change in Constitution",
                        "Minor Changes",
                        "Change of Premises",
                        "Surrender"
                    ]
                )

                hours = [f"{h:02d}" for h in range(1, 13)]
                minutes = [f"{m:02d}" for m in range(0, 60)]
                ampm_opts = ["AM", "PM"]

                t_col1, t_col2 = st.columns(2)
                with t_col1:
                    st.markdown("**Time From**")
                    tf1, tf2, tf3 = st.columns(3)
                    tf_hr = tf1.selectbox("Hour", hours, index=9, key="tf_hr")
                    tf_min = tf2.selectbox("Min", minutes, index=0, key="tf_min")
                    tf_ap = tf3.selectbox("AM/PM", ampm_opts, index=0, key="tf_ap")

                with t_col2:
                    st.markdown("**Time To**")
                    tt1, tt2, tt3 = st.columns(3)
                    tt_hr = tt1.selectbox("Hour", hours, index=10, key="tt_hr")
                    tt_min = tt2.selectbox("Min", minutes, index=0, key="tt_min")
                    tt_ap = tt3.selectbox("AM/PM", ampm_opts, index=0, key="tt_ap")

                st.markdown('<div class="section-label">Step 3: Inspection Checklist</div>', unsafe_allow_html=True)

                pharmacist_ok = st.checkbox("Pharmacist or Competent Person Present", value=True)

                chk_h1_col1, chk_h1_col2 = st.columns([1, 1])
                with chk_h1_col1:
                    st.write("")
                    schedule_h1_ok = st.checkbox("Schedule H1 Register OK", value=True)
                with chk_h1_col2:
                    h1_filled_date = st.date_input("H1 Register Filled Up To (Date)", value=None)

                chk_s_col1, chk_s_col2 = st.columns([1, 1])
                with chk_s_col1:
                    st.write("")
                    sample_drawn = st.checkbox("Sample Drawn", value=False)
                with chk_s_col2:
                    sample_no = st.text_input("Sample Number", placeholder="Enter Sample No. (if drawn)")

                st.markdown('<div class="section-label">Step 4: Action, Follow-Up & Remarks</div>', unsafe_allow_html=True)

                c4, c5 = st.columns(2)
                status = c4.selectbox(
                    "Action / Status",
                    ["Satisfactory", "Verbal Warning", "Stop Sale / Seizure", "Case Initiated", "Grant"]
                )
                follow_up = c5.date_input("Follow-Up Date (Optional)", value=None)

                remarks = st.text_area("Remarks", height=110, placeholder="Enter inspection observations or notes...")

                if st.form_submit_button("✅ Save Inspection to Google Sheet", type="primary", use_container_width=True):
                    log_id = f"INSP-{datetime.now().strftime('%Y%m%d%H%M%S')}"
                    insp_date_str = insp_date.strftime("%Y-%m-%d")
                    time_from_str = f"{tf_hr}:{tf_min} {tf_ap}"
                    time_to_str = f"{tt_hr}:{tt_min} {tt_ap}"
                    h1_date_str = h1_filled_date.strftime("%Y-%m-%d") if h1_filled_date else ""
                    follow_up_str = follow_up.strftime("%Y-%m-%d") if follow_up else ""

                    new_row = [
                        log_id,
                        insp_date_str,
                        time_from_str,
                        time_to_str,
                        shop_row["S.NO"],
                        shop_row["firm_name"],
                        shop_row["business_licence_type"],
                        shop_row["pin_code"],
                        lic_summary,
                        insp_type,
                        "Yes" if pharmacist_ok else "No",
                        "Yes" if schedule_h1_ok else "No",
                        h1_date_str,
                        "Yes" if sample_drawn else "No",
                        sample_no.strip(),
                        status,
                        remarks.strip(),
                        follow_up_str
                    ]

                    with st.spinner("Saving to Google Sheet..."):
                        save_inspection_to_sheet(new_row)
                    st.success(f"Inspection saved successfully! (Log ID: {log_id})")
                    st.rerun()

# ==========================================
# TAB 3: REPORTS & DIARY (Organized Sub-Tabs)
# ==========================================
with tab3:
    sub_diary, sub_logs, sub_delete = st.tabs([
        "📄 Fortnightly Diary (.docx)",
        "📋 Inspection Logs & CSV",
        "🗑️ Delete Entry"
    ])

    # --- Sub-Tab 1: Fortnightly Diary ---
    with sub_diary:
        st.markdown('<div class="section-label">Generate 15-Day Fortnightly Diary (Word Format)</div>', unsafe_allow_html=True)
        today_d = date.today()
        default_start = today_d.replace(day=1) if today_d.day <= 15 else today_d.replace(day=16)
        default_end = today_d.replace(day=15) if today_d.day <= 15 else today_d

        fd1, fd2, fd3, fd4 = st.columns(4)
        f_start = fd1.date_input("From Date", value=default_start, key="fd_start")
        f_end = fd2.date_input("To Date", value=default_end, key="fd_end")
        insp_name = fd3.text_input("Inspector Name", value="J. Tamilarasi")
        rng_name = fd4.text_input("Range Name", value="Vadapalani Range")

        st.write("")
        if f_start <= f_end:
            docx_file = generate_fortnightly_docx(f_start, f_end, insp_name, rng_name, logs_df, shops_df)
            st.download_button(
                "📥 Download Fortnightly Diary (.docx Word File)",
                data=docx_file,
                file_name=f"Fortnightly_Diary_{f_start.strftime('%d-%m-%Y')}_to_{f_end.strftime('%d-%m-%Y')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                type="primary"
            )
        else:
            st.error("'From Date' must be on or before 'To Date'.")

    # --- Sub-Tab 2: Inspection Logs & Date-Wise CSV ---
    with sub_logs:
        st.markdown('<div class="section-label">Filter & Export Inspection Logs</div>', unsafe_allow_html=True)
        if logs_df.empty:
            st.info("No inspection records found.")
        else:
            h1, h2 = st.columns([2, 1])
            search = h1.text_input("Search Firm Name / License / Pin Code / Sample No")
            status_f = h2.multiselect("Filter by Status", sorted(logs_df["Status"].unique().tolist()))

            d1, d2 = st.columns(2)
            hist_from = d1.date_input("Filter From Date (Optional)", value=None, key="hist_from")
            hist_to = d2.date_input("Filter To Date (Optional)", value=None, key="hist_to")

            filtered_logs = logs_df.copy()

            if search:
                mask = (
                    filtered_logs["firm_name"].str.contains(search, case=False) |
                    filtered_logs["Licenses"].str.contains(search, case=False) |
                    filtered_logs["pin_code"].str.contains(search, case=False) |
                    filtered_logs["Sample_Number"].str.contains(search, case=False)
                )
                filtered_logs = filtered_logs[mask]

            if status_f:
                filtered_logs = filtered_logs[filtered_logs["Status"].isin(status_f)]

            if hist_from:
                filtered_logs = filtered_logs[filtered_logs["Inspection_Date"] >= hist_from.strftime("%Y-%m-%d")]
            if hist_to:
                filtered_logs = filtered_logs[filtered_logs["Inspection_Date"] <= hist_to.strftime("%Y-%m-%d")]

            st.write(f"Showing **{len(filtered_logs)}** record(s)")
            st.dataframe(filtered_logs.iloc[::-1], use_container_width=True, hide_index=True)

            if hist_from and hist_to:
                csv_filename = f"Inspection_Report_{hist_from.strftime('%d-%m-%Y')}_to_{hist_to.strftime('%d-%m-%Y')}.csv"
            elif hist_from:
                csv_filename = f"Inspection_Report_from_{hist_from.strftime('%d-%m-%Y')}.csv"
            elif hist_to:
                csv_filename = f"Inspection_Report_upto_{hist_to.strftime('%d-%m-%Y')}.csv"
            else:
                csv_filename = f"Inspection_Report_{date.today().strftime('%d-%m-%Y')}.csv"

            csv_data = filtered_logs.to_csv(index=False).encode("utf-8-sig")
            st.download_button(
                "📥 Download Filtered Report (CSV / Excel Ready)",
                data=csv_data,
                file_name=csv_filename,
                mime="text/csv",
                type="primary"
            )

    # --- Sub-Tab 3: Delete Wrong / Duplicate Entry ---
    with sub_delete:
        st.markdown('<div class="section-label">Remove Wrong or Duplicate Entry</div>', unsafe_allow_html=True)
        if logs_df.empty:
            st.info("No inspection records available to delete.")
        else:
            del_options = logs_df.iloc[::-1].apply(
                lambda r: f"{r['Log_ID']} | {r['Inspection_Date']} | {r['firm_name']} ({r['Time_From']} - {r['Time_To']})",
                axis=1
            ).tolist()

            selected_del = st.selectbox("Select entry to permanently delete:", del_options)
            if st.button("🗑️ Delete Selected Entry from Google Sheet", type="secondary"):
                del_log_id = selected_del.split(" | ")[0]
                with st.spinner("Deleting from Google Sheet..."):
                    ok = delete_inspection_from_sheet(del_log_id)
                if ok:
                    st.success(f"Entry ({del_log_id}) deleted from Google Sheet!")
                    st.rerun()
                else:
                    st.error("Could not find the selected entry.")

# ==========================================
# TAB 4: PENDING SHOPS
# ==========================================
with tab4:
    st.markdown('<div class="section-label">Pending Firms (Not Yet Inspected)</div>', unsafe_allow_html=True)
    pending_df = shops_df[shops_df["Last_Inspected_Date"].str.strip() == ""]

    p1, p2, p3 = st.columns([2, 1, 1])
    pend_search = p1.text_input("Search Pending Firm Name / Address")
    pin_f = p2.multiselect("Filter by Pin Code", sorted([p for p in pending_df["pin_code"].unique() if p.strip()]))
    type_f = p3.multiselect("Filter by Licence Type", sorted([t for t in pending_df["business_licence_type"].unique() if t.strip()]))

    if pend_search:
        pending_df = pending_df[
            pending_df["firm_name"].str.contains(pend_search, case=False) |
            pending_df["address"].str.contains(pend_search, case=False)
        ]
    if pin_f:
        pending_df = pending_df[pending_df["pin_code"].isin(pin_f)]
    if type_f:
        pending_df = pending_df[pending_df["business_licence_type"].isin(type_f)]

    st.write(f"Total Pending Firms: **{len(pending_df)}**")
    st.dataframe(pending_df[SHOP_COLS], use_container_width=True, hide_index=True)

# ==========================================
# TAB 5: ADD NEW FIRM
# ==========================================
with tab5:
    next_sno = str(len(shops_df) + 1)

    with st.form("add_shop_form", clear_on_submit=True):
        st.markdown('<div class="section-label">Basic Firm Details</div>', unsafe_allow_html=True)
        r1c1, r1c2, r1c3 = st.columns([1, 2, 1])
        sno = r1c1.text_input("S.NO*", value=next_sno)
        firm_name = r1c2.text_input("Firm Name*")
        lic_type = r1c3.selectbox("Business Licence Type*", ["Retail", "Wholesale", "Retail & Wholesale", "Other"])

        st.markdown('<div class="section-label">License Numbers</div>', unsafe_allow_html=True)
        r2c1, r2c2, r2c3, r2c4 = st.columns(4)
        f20 = r2c1.text_input("Form 20 License")
        f21 = r2c2.text_input("Form 21 License")
        f20b = r2c3.text_input("Form 20B License")
        f21b = r2c4.text_input("Form 21B License")

        st.markdown('<div class="section-label">Location & Retention Dates</div>', unsafe_allow_html=True)
        r3c1, r3c2 = st.columns([3, 1])
        address = r3c1.text_input("Address*")
        pin_code = r3c2.text_input("Pin Code*")

        r4c1, r4c2 = st.columns(2)
        ret_done = r4c1.date_input("Retention Done Date (Optional)", value=None)
        ret_exp = r4c2.date_input("Retention Expiry Date (Optional)", value=None)

        st.write("")
        if st.form_submit_button("➕ Add Firm to Google Sheet", type="primary", use_container_width=True):
            if sno.strip() and firm_name.strip() and address.strip():
                new_shop_row = [
                    sno.strip(),
                    f20.strip(),
                    f21.strip(),
                    f20b.strip(),
                    f21b.strip(),
                    firm_name.strip(),
                    address.strip(),
                    pin_code.strip(),
                    ret_done.strftime("%Y-%m-%d") if ret_done else "",
                    ret_exp.strftime("%Y-%m-%d") if ret_exp else "",
                    lic_type
                ]
                with st.spinner("Adding firm to Google Sheet..."):
                    add_shop_to_sheet(new_shop_row)
                st.success(f"{firm_name} (S.NO: {sno}) added to Google Sheet successfully!")
                st.rerun()
            else:
                st.error("S.NO, Firm Name, and Address are required.")
