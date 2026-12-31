import streamlit as st
import pandas as pd
import os
import re
import json
from datetime import date, datetime

st.set_page_config(
    page_title="Drug Inspection Tracker",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed"
)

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

SHOPS_FILE = "shops_master.csv"
LOGS_FILE = "inspection_logs.csv"
CONFIG_FILE = "sync_config.json"

SHOP_COLS = [
    "Shop_ID", "Shop_Name", "License_No", "Area",
    "Owner_Name", "Phone", "Last_Inspected_Date", "Last_Status"
]

LOG_COLS = [
    "Log_ID", "Inspection_Date", "Shop_ID", "Shop_Name", "License_No", "Area",
    "Inspection_Type", "Pharmacist_Present", "License_Valid", "Schedule_H_H1_OK",
    "Cold_Storage_OK", "No_Expired_Drugs", "Status", "Remarks", "Follow_Up_Date"
]

# --- Local CSV Storage (Clean, No Sample Data) ---
def init_files():
    if not os.path.exists(SHOPS_FILE):
        pd.DataFrame(columns=SHOP_COLS).to_csv(SHOPS_FILE, index=False)
    if not os.path.exists(LOGS_FILE):
        pd.DataFrame(columns=LOG_COLS).to_csv(LOGS_FILE, index=False)

def load_data():
    init_files()
    shops_df = pd.read_csv(SHOPS_FILE, dtype=str).fillna("")
    logs_df = pd.read_csv(LOGS_FILE, dtype=str).fillna("")
    for c in SHOP_COLS:
        if c not in shops_df.columns:
            shops_df[c] = ""
    for c in LOG_COLS:
        if c not in logs_df.columns:
            logs_df[c] = ""
    return shops_df[SHOP_COLS], logs_df[LOG_COLS]

def save_data(shops_df, logs_df):
    shops_df.to_csv(SHOPS_FILE, index=False)
    logs_df.to_csv(LOGS_FILE, index=False)

def load_sync_config():
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r") as f:
            return json.load(f)
    return {"sheet_url": "", "gid": "0"}

def save_sync_config(cfg):
    with open(CONFIG_FILE, "w") as f:
        json.dump(cfg, f)

def extract_sheet_id(url):
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9-_]+)", url)
    return match.group(1) if match else url.strip()

# --- Header ---
st.markdown("""
    <div class="main-header">
        <h2>Drug Inspection Management Portal</h2>
        <p>Daily Shop Inspections, Compliance Checklist, Remarks & Google Sheet Sync</p>
    </div>
""", unsafe_allow_html=True)

shops_df, logs_df = load_data()

# --- Top Desktop Navigation Tabs ---
tab1, tab2, tab3, tab4, tab5, tab6 = st.tabs([
    "📊 Dashboard",
    "📝 New Inspection",
    "⏳ Pending Shops",
    "📑 History & Reports",
    "➕ Add Shop",
    "🔄 Google Sheet Sync"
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

    if total_shops == 0:
        st.warning("தற்போது கடைகள் எதுவும் இல்லை. மேலே உள்ள **'🔄 Google Sheet Sync'** டேபிற்குச் சென்று உங்கள் Google Sheet-ஐ இணைக்கவும்.")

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
        st.warning("முதலில் **'🔄 Google Sheet Sync'** அல்லது **'➕ Add Shop'** வழியாக கடைகளைச் சேர்க்கவும்.")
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

            if st.form_submit_button("✅ Save Inspection", type="primary"):
                log_id = f"INSP-{datetime.now().strftime('%Y%m%d%H%M%S')}"
                insp_date_str = insp_date.strftime("%Y-%m-%d")
                follow_up_str = follow_up.strftime("%Y-%m-%d") if follow_up else ""

                new_log = pd.DataFrame([{
                    "Log_ID": log_id,
                    "Inspection_Date": insp_date_str,
                    "Shop_ID": shop_row["Shop_ID"],
                    "Shop_Name": shop_row["Shop_Name"],
                    "License_No": shop_row["License_No"],
                    "Area": shop_row["Area"],
                    "Inspection_Type": insp_type,
                    "Pharmacist_Present": "Yes" if pharmacist_ok else "No",
                    "License_Valid": "Yes" if license_ok else "No",
                    "Schedule_H_H1_OK": "Yes" if schedule_ok else "No",
                    "Cold_Storage_OK": "Yes" if cold_ok else "No",
                    "No_Expired_Drugs": "Yes" if no_expired else "No",
                    "Status": status,
                    "Remarks": remarks.strip(),
                    "Follow_Up_Date": follow_up_str
                }])

                logs_df = pd.concat([logs_df, new_log], ignore_index=True)
                shops_df.loc[shops_df["Shop_ID"] == selected_id, "Last_Inspected_Date"] = insp_date_str
                shops_df.loc[shops_df["Shop_ID"] == selected_id, "Last_Status"] = status

                save_data(shops_df, logs_df)
                st.success(f"பதிவு சேமிக்கப்பட்டது! (Log ID: {log_id})")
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
    st.subheader("புதிய கடை சேர்க்க (Add Shop)")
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
                new_shop = pd.DataFrame([{
                    "Shop_ID": new_id, "Shop_Name": s_name, "License_No": s_lic,
                    "Area": s_area, "Owner_Name": s_owner, "Phone": s_phone,
                    "Last_Inspected_Date": "", "Last_Status": ""
                }])
                shops_df = pd.concat([shops_df, new_shop], ignore_index=True)
                save_data(shops_df, logs_df)
                st.success(f"{s_name} ({new_id}) சேர்க்கப்பட்டது!")
                st.rerun()
            else:
                st.error("Shop Name, License No, மற்றும் Area கட்டாயம்.")

# ==========================================
# TAB 6: GOOGLE SHEET MERGE & SYNC
# ==========================================
with tab6:
    st.subheader("🔄 Google Sheet Merge & Sync")

    cfg = load_sync_config()

    st.markdown("### 1. Quick Import / Merge (Google Sheet Link மூலம்)")
    st.caption("உங்கள் Google Sheet-ல் Share → 'Anyone with the link' (Viewer) என மாற்றிவிட்டு, அதன் URL-ஐ கீழே பேஸ்ட் செய்யவும்.")

    col_u1, col_u2 = st.columns([3, 1])
    sheet_url = col_u1.text_input("Google Sheet URL", value=cfg.get("sheet_url", ""), placeholder="https://docs.google.com/spreadsheets/d/...")
    gid = col_u2.text_input("Sheet GID (Default: 0)", value=cfg.get("gid", "0"))

    if st.button("⬇️ Fetch & Merge Shops from Google Sheet", type="primary"):
        if not sheet_url.strip():
            st.error("Google Sheet URL-ஐ உள்ளிடவும்.")
        else:
            try:
                sheet_id = extract_sheet_id(sheet_url)
                csv_export_url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"
                incoming_df = pd.read_csv(csv_export_url, dtype=str).fillna("")

                # Save URL for next time
                save_sync_config({"sheet_url": sheet_url, "gid": gid})

                # Map or ensure required columns
                for col in SHOP_COLS:
                    if col not in incoming_df.columns:
                        incoming_df[col] = ""

                # Auto-generate Shop_ID if empty
                for idx, row in incoming_df.iterrows():
                    if not str(row["Shop_ID"]).strip():
                        incoming_df.at[idx, "Shop_ID"] = f"SH{idx + 1:03d}"

                incoming_df = incoming_df[SHOP_COLS]

                # Merge without overwriting existing Last_Inspected_Date
                if not shops_df.empty:
                    existing_dates = shops_df.set_index("Shop_ID")[["Last_Inspected_Date", "Last_Status"]].to_dict("index")
                    for idx, row in incoming_df.iterrows():
                        sid = row["Shop_ID"]
                        if sid in existing_dates and existing_dates[sid]["Last_Inspected_Date"]:
                            incoming_df.at[idx, "Last_Inspected_Date"] = existing_dates[sid]["Last_Inspected_Date"]
                            incoming_df.at[idx, "Last_Status"] = existing_dates[sid]["Last_Status"]

                save_data(incoming_df, logs_df)
                st.success(f"வெற்றி! மொத்தம் {len(incoming_df)} கடைகள் Google Sheet-லிருந்து Merge செய்யப்பட்டுவிட்டன.")
                st.rerun()
            except Exception as e:
                st.error(f"Google Sheet-ஐப் படிப்பதில் பிழை: {e}")
                st.info("உங்கள் Sheet 'Anyone with the link (Viewer)' என Share செய்யப்பட்டுள்ளதா எனச் சரிபார்க்கவும்.")

    st.divider()

    st.markdown("### 2. Full 2-Way Sync (Push Logs back to Google Sheet)")
    st.caption("தினசரி Inspection Logs-ஐ நேரடியாக Google Sheet-க்கு அப்டேட் செய்ய, Google Cloud Service Account JSON ஃபைலை அப்லோட் செய்யவும்.")

    json_file = st.file_uploader("Upload Service Account JSON Key", type=["json"])
    if st.button("⬆️ Push Local Data & Logs to Google Sheet"):
        if not json_file or not sheet_url.strip():
            st.error("Google Sheet URL மற்றும் Service Account JSON இரண்டும் தேவை.")
        else:
            try:
                import gspread
                from google.oauth2.service_account import Credentials

                creds_dict = json.load(json_file)
                scopes = [
                    "https://www.googleapis.com/auth/spreadsheets",
                    "https://www.googleapis.com/auth/drive"
                ]
                creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
                client = gspread.authorize(creds)
                wb = client.open_by_key(extract_sheet_id(sheet_url))

                # Update Shops_Master
                try:
                    ws_shops = wb.worksheet("Shops_Master")
                except Exception:
                    ws_shops = wb.add_worksheet(title="Shops_Master", rows="1000", cols="20")
                ws_shops.clear()
                ws_shops.update([shops_df.columns.values.tolist()] + shops_df.values.tolist())

                # Update Inspection_Logs
                try:
                    ws_logs = wb.worksheet("Inspection_Logs")
                except Exception:
                    ws_logs = wb.add_worksheet(title="Inspection_Logs", rows="2000", cols="20")
                ws_logs.clear()
                ws_logs.update([logs_df.columns.values.tolist()] + logs_df.values.tolist())

                st.success("Shops_Master மற்றும் Inspection_Logs இரண்டும் Google Sheet-ல் வெற்றிகரமாக Sync ஆகிவிட்டன!")
            except ImportError:
                st.error("2-Way Sync-க்கு `gspread` மற்றும் `google-auth` தேவை. CMD-ல் `pip install gspread google-auth` ரன் செய்யவும்.")
            except Exception as e:
                st.error(f"Sync பிழை: {e}")

