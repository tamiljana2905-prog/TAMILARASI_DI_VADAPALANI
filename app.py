import streamlit as st
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from datetime import date, datetime
import os

st.set_page_config(
    page_title="Drug Inspection Tracker",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ==========================================
# உங்கள் GOOGLE SHEET ID-ஐ இங்கே பேஸ்ட் செய்யவும்
# ==========================================
DEFAULT_SHEET_ID = "1RYYZZjta9aoCUNDuwztj7HODVLHEm0628KK2Iv-KETQே"

# --- Navy Blue Styling & Hide Sidebar ---
st.markdown("""
    <style>
        [data-testid="collapsedControl"] { display: none; }
        section[data-testid="stSidebar"] { display: none; }
        .main-header {
            background-color: #1B365D;
            padding: 1.2rem 1.5rem;
            border-radius: 8px;
            color: white;
            margin-bottom: 1.2rem;
        }
        .main-header h2 { margin: 0; color: white; font-size: 1.6rem; }
        .main-header p { margin: 0.2rem 0 0 0; color: #CBD5E1; font-size: 0.9rem; }
        div[data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #DCE3EC;
            border-left: 4px solid #1B365D;
            padding: 12px 16px;
            border-radius: 6px;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            background-color: #EBF0F5;
            padding: 6px;
            border-radius: 8px;
        }
        .stTabs [data-baseweb="tab"] {
            height: 42px;
            padding: 0 18px;
            border-radius: 6px;
            font-weight: 600;
            color: #1B365D;
        }
        .stTabs [aria-selected="true"] {
            background-color: #1B365D !important;
            color: white !important;
        }
    </style>
""", unsafe_allow_html=True)

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive"
]

SHOP_COLS = [
    "Shop_ID", "Shop_Name", "License_No", "Area",
    "Owner_Name", "Phone", "Last_Inspected_Date", "Last_Status"
]

LOG_COLS = [
    "Log_ID", "Inspection_Date", "Shop_ID", "Shop_Name", "License_No", "Area",
    "Inspection_Type", "Pharmacist_Present", "License_Valid", "Schedule_H_H1_OK",
    "Cold_Storage_OK", "No_Expired_Drugs", "Status", "Remarks", "Follow_Up_Date"
]

# --- Google Sheets Connection (Local JSON + Cloud Secrets Support) ---
@st.cache_resource
def get_gspread_client():
    if os.path.exists("service_account.json"):
        creds = Credentials.from_service_account_file("service_account.json", scopes=SCOPES)
    elif "gcp_service_account" in st.secrets:
        creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=SCOPES)
    else:
        raise FileNotFoundError("`service_account.json` ஃபைல் இந்த ஃபோல்டரில் இல்லை.")
    return gspread.authorize(creds)

def get_workbook():
    client = get_gspread_client()
    sheet_id = st.secrets.get("SHEET_ID", DEFAULT_SHEET_ID) if hasattr(st, "secrets") else DEFAULT_SHEET_ID
    return client.open_by_key(sheet_id)

@st.cache_data(ttl=60)
def load_data():
    wb = get_workbook()

    # 1. Load Shops_Master (or first sheet)
    try:
        shops_ws = wb.worksheet("Shops_Master")
    except gspread.WorksheetNotFound:
        shops_ws = wb.get_worksheet(0)

    shops_records = shops_ws.get_all_records()
    shops_df = pd.DataFrame(shops_records).astype(str) if shops_records else pd.DataFrame(columns=SHOP_COLS)
    for c in SHOP_COLS:
        if c not in shops_df.columns:
            shops_df[c] = ""
    shops_df = shops_df[SHOP_COLS].fillna("")

    # 2. Load or Auto-Create Inspection_Logs
    try:
        logs_ws = wb.worksheet("Inspection_Logs")
    except gspread.WorksheetNotFound:
        logs_ws = wb.add_worksheet(title="Inspection_Logs", rows="2000", cols="20")
        logs_ws.append_row(LOG_COLS)

    logs_records = logs_ws.get_all_records()
    logs_df = pd.DataFrame(logs_records).astype(str) if logs_records else pd.DataFrame(columns=LOG_COLS)
    for c in LOG_COLS:
        if c not in logs_df.columns:
            logs_df[c] = ""
    logs_df = logs_df[LOG_COLS].fillna("")

    return shops_df, logs_df

def save_inspection_to_sheet(log_row, shop_id, insp_date_str, status):
    wb = get_workbook()
    logs_ws = wb.worksheet("Inspection_Logs")
    logs_ws.append_row(log_row, value_input_option="USER_ENTERED")

    try:
        shops_ws = wb.worksheet("Shops_Master")
    except gspread.WorksheetNotFound:
        shops_ws = wb.get_worksheet(0)

    headers = shops_ws.row_values(1)
    if "Shop_ID" in headers and "Last_Inspected_Date" in headers and "Last_Status" in headers:
        id_col = headers.index("Shop_ID") + 1
        date_col = headers.index("Last_Inspected_Date") + 1
        status_col = headers.index("Last_Status") + 1
        cell = shops_ws.find(str(shop_id), in_column=id_col)
        if cell:
            shops_ws.update_cell(cell.row, date_col, insp_date_str)
            shops_ws.update_cell(cell.row, status_col, status)

    st.cache_data.clear()

def add_shop_to_sheet(shop_row):
    wb = get_workbook()
    try:
        shops_ws = wb.worksheet("Shops_Master")
    except gspread.WorksheetNotFound:
        shops_ws = wb.get_worksheet(0)
    shops_ws.append_row(shop_row, value_input_option="USER_ENTERED")
    st.cache_data.clear()

# --- Header ---
col_h1, col_h2 = st.columns([5, 1])
with col_h1:
    st.markdown("""
        <div class="main-header">
            <h2>Drug Inspection Management Portal</h2>
            <p>Live Google Sheets Sync • Daily Inspections, Checklist & Remarks</p>
        </div>
    """, unsafe_allow_html=True)
with col_h2:
    st.write("")
    if st.button("🔄 Refresh Sheet", use_container_width=True):
        st.cache_data.clear()
        st.rerun()

# --- Load Live Data ---
try:
    shops_df, logs_df = load_data()
except Exception as e:
    st.error(f"Google Sheet இணைப்பில் பிழை: {e}")
    st.info(
        "சரிபார்க்க வேண்டியவை:\n"
        "1. `service_account.json` ஃபைல் `TAMIL DRUG INSPECTOR` ஃபோல்டரில் உள்ளதா?\n"
        "2. `app.py`-ல் உள்ள `DEFAULT_SHEET_ID` சரியாக உள்ளதா?\n"
        "3. Google Sheet-ல் `client_email` முகவரிக்கு **Editor** அனுமதி கொடுத்துள்ளீர்களா?"
    )
    st.stop()

# --- Top Desktop Navigation Tabs ---
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 Dashboard",
    "📝 New Inspection",
    "⏳ Pending Shops",
    "📑 History & Reports",
    "➕ Add Shop"
])

# ==========================================
# TAB 1: DASHBOARD
# ==========================================
with tab1:
    total_shops = len(shops_df)
    inspected_shops = len(shops_df[shops_df["Last_Inspected_Date"].str.strip() != ""])
    pending_shops = total_shops - inspected_shops
    today_str = date.today().strftime("%Y-%m-%d")
    today_count = len(logs_df[logs_df["Inspection_Date"] == today_str])

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("மொத்த கடைகள் (Total)", total_shops)
    c2.metric("இன்றைய ஆய்வுகள் (Today)", today_count)
    c3.metric("முடிந்த கடைகள் (Inspected)", inspected_shops)
    c4.metric("நிலுவையில் உள்ளவை (Pending)", pending_shops)

    st.subheader("சமீபத்திய ஆய்வுகள் (Recent Inspections)")
    if not logs_df.empty:
        st.dataframe(logs_df.tail(15).iloc[::-1], use_container_width=True, hide_index=True)
    else:
        st.info("இன்னும் எந்த ஆய்வும் பதிவு செய்யப்படவில்லை.")

# ==========================================
# TAB 2: NEW INSPECTION ENTRY
# ==========================================
with tab2:
    st.subheader("புதிய ஆய்வுப் பதிவு (Log Daily Inspection)")

    if shops_df.empty:
        st.warning("Google Sheet-ல் கடைகளின் விவரம் இல்லை.")
    else:
        areas = ["All Areas"] + sorted([a for a in shops_df["Area"].unique().tolist() if a.strip() != ""])
        col_a, col_b = st.columns([1, 2])
        selected_area = col_a.selectbox("ஏரியா தேர்வு (Area)", areas)

        filtered = shops_df if selected_area == "All Areas" else shops_df[shops_df["Area"] == selected_area]
        shop_options = filtered.apply(
            lambda r: f"{r['Shop_ID']} | {r['Shop_Name']} ({r['License_No']})", axis=1
        ).tolist()

        selected_label = col_b.selectbox("கடையைத் தேர்ந்தெடுக்கவும் (Select Shop)", shop_options)
        selected_id = selected_label.split(" | ")[0]
        shop_row = filtered[filtered["Shop_ID"] == selected_id].iloc[0]

        st.info(
            f"**Shop:** {shop_row['Shop_Name']} | **License:** {shop_row['License_No']} | "
            f"**Owner:** {shop_row['Owner_Name']} ({shop_row['Phone']}) | "
            f"**Last Inspected:** {shop_row['Last_Inspected_Date'] or 'Never'}"
        )

        with st.form("inspection_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            insp_date = c1.date_input("ஆய்வு தேதி (Date)", value=date.today())
            insp_type = c2.selectbox("ஆய்வு வகை (Type)", ["Routine", "Surprise", "Complaint-Based", "Follow-Up"])

            st.markdown("**அடிப்படை சரிபார்ப்புப் பட்டியல் (Checklist)**")
            k1, k2, k3 = st.columns(3)
            pharmacist_ok = k1.checkbox("Pharmacist Present", value=True)
            license_ok = k2.checkbox("Valid License Displayed", value=True)
            schedule_ok = k3.checkbox("Schedule H / H1 Register OK", value=True)

            k4, k5 = st.columns(2)
            cold_ok = k4.checkbox("Cold Storage / Fridge Temp OK", value=True)
            no_expired = k5.checkbox("No Expired Drugs Found", value=True)

            c3, c4 = st.columns(2)
            status = c3.selectbox(
                "நடவடிக்கை / நிலை (Status)",
                ["Satisfactory", "Verbal Warning", "Show Cause Notice", "Sample Drawn", "Stop Sale / Seizure"]
            )
            follow_up = c4.date_input("மறு ஆய்வு தேதி (Follow-Up - Optional)", value=None)

            remarks = st.text_area("விரிவான குறிப்புகள் (Remarks)", height=120)

            if st.form_submit_button("✅ Save to Google Sheet", type="primary"):
                log_id = f"INSP-{datetime.now().strftime('%Y%m%d%H%M%S')}"
                insp_date_str = insp_date.strftime("%Y-%m-%d")
                follow_up_str = follow_up.strftime("%Y-%m-%d") if follow_up else ""

                new_row = [
                    log_id,
                    insp_date_str,
                    shop_row["Shop_ID"],
                    shop_row["Shop_Name"],
                    shop_row["License_No"],
                    shop_row["Area"],
                    insp_type,
                    "Yes" if pharmacist_ok else "No",
                    "Yes" if license_ok else "No",
                    "Yes" if schedule_ok else "No",
                    "Yes" if cold_ok else "No",
                    "Yes" if no_expired else "No",
                    status,
                    remarks.strip(),
                    follow_up_str
                ]

                with st.spinner("Google Sheet-ல் சேமிக்கப்படுகிறது..."):
                    save_inspection_to_sheet(new_row, shop_row["Shop_ID"], insp_date_str, status)
                st.success(f"பதிவு Google Sheet-ல் சேமிக்கப்பட்டது! (Log ID: {log_id})")
                st.rerun()

# ==========================================
# TAB 3: PENDING SHOPS
# ==========================================
with tab3:
    st.subheader("இன்னும் ஆய்வு செய்யப்படாத கடைகள் (Pending Shops)")
    pending_df = shops_df[shops_df["Last_Inspected_Date"].str.strip() == ""]
    st.write(f"மொத்த நிலுவைக் கடைகள்: **{len(pending_df)}**")
    st.dataframe(pending_df, use_container_width=True, hide_index=True)

# ==========================================
# TAB 4: HISTORY & REPORTS
# ==========================================
with tab4:
    st.subheader("ஆய்வு வரலாறு & ரிப்போர்ட் (History & Download)")
    if logs_df.empty:
        st.info("பதிவுகள் எதுவும் இல்லை.")
    else:
        f1, f2 = st.columns([2, 1])
        search = f1.text_input("கடை பெயர் / License No தேடு")
        status_f = f2.multiselect("Status வடிகட்டி", sorted(logs_df["Status"].unique().tolist()))

        filtered_logs = logs_df.copy()
        if search:
            mask = (
                filtered_logs["Shop_Name"].str.contains(search, case=False) |
                filtered_logs["License_No"].str.contains(search, case=False)
            )
            filtered_logs = filtered_logs[mask]
        if status_f:
            filtered_logs = filtered_logs[filtered_logs["Status"].isin(status_f)]

        st.dataframe(filtered_logs.iloc[::-1], use_container_width=True, hide_index=True)

        csv_data = filtered_logs.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "📥 Download Report (CSV / Excel Ready)",
            data=csv_data,
            file_name=f"Inspection_Report_{date.today()}.csv",
            mime="text/csv"
        )

# ==========================================
# TAB 5: ADD NEW SHOP
# ==========================================
with tab5:
    st.subheader("புதிய கடை சேர்க்க (Add Shop to Google Sheet)")
    with st.form("add_shop_form", clear_on_submit=True):
        c1, c2 = st.columns(2)
        s_name = c1.text_input("Shop Name*")
        s_lic = c2.text_input("License No*")
        c3, c4, c5 = st.columns(3)
        s_area = c3.text_input("Area*")
        s_owner = c4.text_input("Owner Name")
        s_phone = c5.text_input("Phone")

        if st.form_submit_button("➕ Add Shop", type="primary"):
            if s_name and s_lic and s_area:
                new_id = f"SH{len(shops_df) + 1:03d}"
                new_shop_row = [new_id, s_name, s_lic, s_area, s_owner, s_phone, "", ""]
                with st.spinner("Google Sheet-ல் சேர்க்கப்படுகிறது..."):
                    add_shop_to_sheet(new_shop_row)
                st.success(f"{s_name} ({new_id}) Google Sheet-ல் சேர்க்கப்பட்டது!")
                st.rerun()
            else:
                st.error("Shop Name, License No, மற்றும் Area கட்டாயம்.")
