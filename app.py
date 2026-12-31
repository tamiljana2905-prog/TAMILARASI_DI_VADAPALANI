import streamlit as st
import pandas as pd
import os
from datetime import date, datetime
import io

st.set_page_config(
    page_title="Drug Inspection Tracker",
    page_icon="🏥",
    layout="wide"
)

# --- Navy Blue Styling ---
st.markdown("""
    <style>
        .main-header {
            background-color: #1B365D;
            padding: 1.2rem 1.5rem;
            border-radius: 8px;
            color: white;
            margin-bottom: 1.5rem;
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
    </style>
""", unsafe_allow_html=True)

DATA_FILE = "inspection_data.xlsx"

# --- Auto-create sample Excel file if not exists ---
def init_data():
    if not os.path.exists(DATA_FILE):
        sample_shops = pd.DataFrame([
            {"Shop_ID": "SH001", "Shop_Name": "Sri Murugan Medicals", "License_No": "TN-CBE-20-1001", "Area": "Gandhipuram", "Owner_Name": "Ramesh", "Phone": "9842211111", "Last_Inspected_Date": "", "Last_Status": ""},
            {"Shop_ID": "SH002", "Shop_Name": "Apollo Pharmacy", "License_No": "TN-CBE-20-1002", "Area": "RS Puram", "Owner_Name": "Karthik", "Phone": "9842222222", "Last_Inspected_Date": "", "Last_Status": ""},
            {"Shop_ID": "SH003", "Shop_Name": "Lakshmi Pharma", "License_No": "TN-CBE-20-1003", "Area": "Peelamedu", "Owner_Name": "Suresh", "Phone": "9842233333", "Last_Inspected_Date": "", "Last_Status": ""},
        ])
        empty_logs = pd.DataFrame(columns=[
            "Log_ID", "Inspection_Date", "Shop_ID", "Shop_Name", "License_No", "Area",
            "Inspection_Type", "Pharmacist_Present", "License_Valid", "Schedule_H_H1_OK",
            "Cold_Storage_OK", "No_Expired_Drugs", "Status", "Remarks", "Follow_Up_Date"
        ])
        with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
            sample_shops.to_excel(writer, sheet_name="Shops_Master", index=False)
            empty_logs.to_excel(writer, sheet_name="Inspection_Logs", index=False)

def load_data():
    init_data()
    shops_df = pd.read_excel(DATA_FILE, sheet_name="Shops_Master", dtype=str).fillna("")
    logs_df = pd.read_excel(DATA_FILE, sheet_name="Inspection_Logs", dtype=str).fillna("")
    return shops_df, logs_df

def save_data(shops_df, logs_df):
    with pd.ExcelWriter(DATA_FILE, engine="openpyxl") as writer:
        shops_df.to_excel(writer, sheet_name="Shops_Master", index=False)
        logs_df.to_excel(writer, sheet_name="Inspection_Logs", index=False)

# --- Header ---
st.markdown("""
    <div class="main-header">
        <h2>Drug Inspection Management Portal (Local)</h2>
        <p>Daily Shop Inspections, Compliance Checklist & Remarks Tracker</p>
    </div>
""", unsafe_allow_html=True)

shops_df, logs_df = load_data()

# --- Sidebar ---
menu = st.sidebar.radio(
    "பிரிவுகள் (Menu)",
    ["Dashboard", "New Inspection Entry", "Pending Shops", "Inspection History & Reports", "Add New Shop"]
)

# ==========================================
# 1. DASHBOARD
# ==========================================
if menu == "Dashboard":
    total_shops = len(shops_df)
    inspected_shops = len(shops_df[shops_df["Last_Inspected_Date"].str.strip() != ""])
    pending_shops = total_shops - inspected_shops
    today_str = date.today().strftime("%Y-%m-%d")
    today_count = len(logs_df[logs_df["Inspection_Date"] == today_str])

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("மொத்த கடைகள்", total_shops)
    c2.metric("இன்றைய ஆய்வுகள்", today_count)
    c3.metric("முடிந்த கடைகள்", inspected_shops)
    c4.metric("நிலுவையில் உள்ளவை", pending_shops)

    st.subheader("சமீபத்திய ஆய்வுகள் (Recent Inspections)")
    if not logs_df.empty:
        st.dataframe(logs_df.tail(10).iloc[::-1], use_container_width=True, hide_index=True)
    else:
        st.info("இன்னும் எந்த ஆய்வும் பதிவு செய்யப்படவில்லை.")

# ==========================================
# 2. NEW INSPECTION ENTRY
# ==========================================
elif menu == "New Inspection Entry":
    st.subheader("புதிய ஆய்வுப் பதிவு (Log Daily Inspection)")

    areas = ["All Areas"] + sorted(shops_df["Area"].unique().tolist())
    selected_area = st.selectbox("ஏரியா தேர்வு (Area)", areas)

    filtered = shops_df if selected_area == "All Areas" else shops_df[shops_df["Area"] == selected_area]
    shop_options = filtered.apply(lambda r: f"{r['Shop_ID']} | {r['Shop_Name']} ({r['License_No']})", axis=1).tolist()

    selected_label = st.selectbox("கடையைத் தேர்ந்தெடுக்கவும்", shop_options)
    selected_id = selected_label.split(" | ")[0]
    shop_row = filtered[filtered["Shop_ID"] == selected_id].iloc[0]

    st.info(
        f"**Shop:** {shop_row['Shop_Name']} | **License:** {shop_row['License_No']} | "
        f"**Owner:** {shop_row['Owner_Name']} ({shop_row['Phone']}) | "
        f"**Last Inspected:** {shop_row['Last_Inspected_Date'] or 'Never'}"
    )

    with st.form("inspection_form", clear_on_submit=True):
        c1, c2 = st.columns(2)
        insp_date = c1.date_input("ஆய்வு தேதி", value=date.today())
        insp_type = c2.selectbox("ஆய்வு வகை", ["Routine", "Surprise", "Complaint-Based", "Follow-Up"])

        st.markdown("**அடிப்படை சரிபார்ப்புப் பட்டியல் (Checklist)**")
        k1, k2, k3 = st.columns(3)
        pharmacist_ok = k1.checkbox("Pharmacist Present", value=True)
        license_ok = k2.checkbox("Valid License Displayed", value=True)
        schedule_ok = k3.checkbox("Schedule H / H1 Register OK", value=True)

        k4, k5 = st.columns(2)
        cold_ok = k4.checkbox("Cold Storage / Fridge Temp OK", value=True)
        no_expired = k5.checkbox("No Expired Drugs Found", value=True)

        c3, c4 = st.columns(2)
        status = c3.selectbox("நடவடிக்கை / நிலை", ["Satisfactory", "Verbal Warning", "Show Cause Notice", "Sample Drawn", "Stop Sale / Seizure"])
        follow_up = c4.date_input("மறு ஆய்வு தேதி (Optional)", value=None)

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

# ==========================================
# 3. PENDING SHOPS
# ==========================================
elif menu == "Pending Shops":
    st.subheader("இன்னும் ஆய்வு செய்யப்படாத கடைகள் (Pending Shops)")
    pending_df = shops_df[shops_df["Last_Inspected_Date"].str.strip() == ""]
    st.write(f"மொத்த நிலுவைக் கடைகள்: **{len(pending_df)}**")
    st.dataframe(pending_df, use_container_width=True, hide_index=True)

# ==========================================
# 4. HISTORY & REPORTS
# ==========================================
elif menu == "Inspection History & Reports":
    st.subheader("ஆய்வு வரலாறு & Excel ரிப்போர்ட்")
    if logs_df.empty:
        st.info("பதிவுகள் எதுவும் இல்லை.")
    else:
        search = st.text_input("கடை பெயர் / License No தேடு")
        filtered_logs = logs_df.copy()
        if search:
            mask = (
                filtered_logs["Shop_Name"].str.contains(search, case=False) |
                filtered_logs["License_No"].str.contains(search, case=False)
            )
            filtered_logs = filtered_logs[mask]

        st.dataframe(filtered_logs.iloc[::-1], use_container_width=True, hide_index=True)

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            filtered_logs.to_excel(writer, index=False, sheet_name="Report")
        st.download_button(
            "📥 Download Excel Report",
            data=buffer.getvalue(),
            file_name=f"Inspection_Report_{date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ==========================================
# 5. ADD NEW SHOP
# ==========================================
elif menu == "Add New Shop":
    st.subheader("புதிய கடை சேர்க்க (Add Shop to Master List)")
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
                st.success(f"{s_name} ({new_id}) வெற்றிகரமாகச் சேர்க்கப்பட்டது!")
            else:
                st.error("Shop Name, License No, மற்றும் Area கட்டாயம்.")
