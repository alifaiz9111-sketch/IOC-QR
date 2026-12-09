import io
import os
import re
import time
from pathlib import Path
import smtplib
from datetime import datetime, timedelta
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
import streamlit as st
from supabase import create_client, Client
import pandas as pd

from PIL import Image

# Load logo for browser tab favicon
logo_img = "Indian_Oil_Logo.png" if os.path.exists("Indian_Oil_Logo.png") else "⛽"

st.set_page_config(page_title="IOCL Portal", page_icon=logo_img, layout="wide")

# IndianOil Theme CSS Injection (#f37022)
st.markdown(
    """
    <style>
    div.stButton > button:first-child,
    div.stDownloadButton > button:first-child {
        background-color: #f37022 !important;
        color: white !important;
        border: none !important;
        border-radius: 6px !important;
        font-weight: 600 !important;
    }
    div.stButton > button:first-child:hover,
    div.stDownloadButton > button:first-child:hover {
        background-color: #d85c14 !important;
        color: white !important;
    }
    div[data-testid="stFormSubmitButton"] > button {
        background-color: #f37022 !important;
        color: white !important;
        border: none !important;
        font-weight: 600 !important;
    }
    div[data-testid="stFormSubmitButton"] > button:hover {
        background-color: #d85c14 !important;
        color: white !important;
    }
    div[data-testid="stMetricValue"] {
        color: #f37022 !important;
        font-weight: 700 !important;
    }
    div[data-testid="stMetric"] {
        background: transparent !important;
        border: none !important;
        border-left: 4px solid #f37022 !important;
        padding: 6px 14px !important;
        border-radius: 0px !important;
    }
    h2, h3, h4, h5, h6 {
        color: #1e293b;
    }
    button[data-baseweb="tab"][aria-selected="true"] {
        color: #f37022 !important;
        border-bottom-color: #f37022 !important;
    }
    div[data-baseweb="checkbox"] input:checked + div {
        background-color: #f37022 !important;
        border-color: #f37022 !important;
    }
    </style>
    """,
    unsafe_allow_html=True
)

@st.cache_resource
def init_supabase() -> Client:
    return create_client(st.secrets["SUPABASE_URL"], st.secrets["SUPABASE_KEY"])

db = init_supabase()

def to_excel_bytes(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Report")
    return output.getvalue()

def send_custom_report(recipient_email: str):
    today = datetime.now()
    seven_days_ago = (today - timedelta(days=7)).strftime("%Y-%m-%dT00:00:00")

    entries_res = db.table("campaign_entries").select("*").gte("created_at", seven_days_ago).execute()
    outlets_res = db.table("retail_outlets").select("ro_code, ro_name, district, sales_area").execute()
    vouchers_res = db.table("voucher_vault").select("ro_code, denomination, status").execute()

    df_e = pd.DataFrame(entries_res.data or [])
    df_o = pd.DataFrame(outlets_res.data or [])
    df_v = pd.DataFrame(vouchers_res.data or [])

    if not df_e.empty and not df_o.empty:
        df_e = df_e.merge(df_o, on="ro_code", how="left")
        ro_summary = df_e.groupby(["ro_code", "ro_name", "district"]).agg(
            Total_Scans=("bill_number", "count"),
            Total_Sales_Value=("amount", "sum"),
            Vouchers_Won=("outcome", lambda x: (x.astype(str).str.lower() == "won").sum()),
            Unique_Customers=("phone_number", "nunique")
        ).reset_index().sort_values(by="Total_Scans", ascending=False)
    else:
        ro_summary = pd.DataFrame({"Status": ["No scans in the last 7 days"]})

    vault_summary = df_v.groupby(["ro_code", "status"]).size().unstack(fill_value=0).reset_index() if not df_v.empty else pd.DataFrame({"Status": ["No voucher data"]})

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine="openpyxl") as writer:
        ro_summary.to_excel(writer, sheet_name="RO_Weekly_Performance", index=False)
        vault_summary.to_excel(writer, sheet_name="Voucher_Inventory", index=False)
        if not df_e.empty:
            df_e.to_excel(writer, sheet_name="Transaction_Audit", index=False)
        else:
            pd.DataFrame({"Status": ["No transactions logged"]}).to_excel(writer, sheet_name="Transaction_Audit", index=False)

    excel_buffer.seek(0)
    date_str = today.strftime("%d-%b-%Y")
    scan_count = len(df_e)
    total_sales = float(df_e["amount"].sum()) if not df_e.empty and "amount" in df_e.columns else 0.0

    sender_email = st.secrets["SMTP_SENDER_EMAIL"]
    sender_password = st.secrets["SMTP_SENDER_PASSWORD"]

    msg = MIMEMultipart()
    msg["From"] = sender_email
    msg["To"] = recipient_email
    msg["Subject"] = f"IOCL Kolkata DO - Weekly Campaign MIS Report ({date_str})"

    body = f"""Dear Sir,

Please find attached the Weekly Campaign MIS Report for the QR Sales Promotion Campaign (MS/XP95/XP100) under Kolkata Divisional Office.

Weekly Summary:
- Total Scans/Entries: {scan_count:,}
- Total Fuel Sales Value Recorded: ₹{total_sales:,.2f}

Detailed outlet-wise breakups, voucher vault statuses, and audit transactions are included in the attached spreadsheet.

Warm regards,
Adnet Advertising Campaign Operations Team
"""
    msg.attach(MIMEText(body, "plain"))

    part = MIMEBase("application", "octet-stream")
    part.set_payload(excel_buffer.getvalue())
    encoders.encode_base64(part)
    part.add_header("Content-Disposition", f"attachment; filename=IOCL_Weekly_MIS_{date_str}.xlsx")
    msg.attach(part)

    with smtplib.SMTP("smtp.gmail.com", 587) as server:
        server.starttls()
        server.login(sender_email, sender_password)
        server.sendmail(sender_email, [recipient_email], msg.as_string())

for key, default in [
    ("authenticated", False),
    ("user_role", None),
    ("ro_code", None),
    ("ro_name", None),
    ("login_error", None)
]:
    if key not in st.session_state:
        st.session_state[key] = default

def login(username, password):
    dev_user = st.secrets.get("DEV_USER", "dev")
    dev_pass = st.secrets.get("DEV_PASSWORD", "devpassword")
    admin_user = st.secrets.get("ADMIN_USER", "admin")
    admin_pass = st.secrets.get("ADMIN_PASSWORD", "IOCL@Admin2026")

    # 1. Developer Login
    if username == dev_user and password == dev_pass:
        st.session_state.authenticated = True
        st.session_state.user_role = "dev"
        st.session_state.ro_code = None
        st.session_state.ro_name = "Developer Console"
        st.session_state.login_error = None
        st.rerun()

    # 2. Executive Admin Login
    if username == admin_user and password == admin_pass:
        st.session_state.authenticated = True
        st.session_state.user_role = "admin"
        st.session_state.ro_code = None
        st.session_state.ro_name = "Divisional Office"
        st.session_state.login_error = None
        st.rerun()

    # 3. Retail Outlet Dealer Login
    try:
        res = db.table("retail_outlets").select("ro_code, ro_name, password").eq("ro_code", username).execute()
        if res.data:
            ro_row = res.data[0]
            stored_password = ro_row.get("password") or ro_row["ro_code"]
            if password == stored_password:
                st.session_state.authenticated = True
                st.session_state.user_role = "ro"
                st.session_state.ro_code = row_val if (row_val := ro_row.get("ro_code")) else ro_row["ro_code"]
                st.session_state.ro_name = ro_row["ro_name"]
                st.session_state.login_error = None
                st.rerun()
    except Exception as e:
        st.session_state.login_error = f"Database error: {e}"
        return

    st.session_state.login_error = "Invalid Username or Password. Please try again."

def logout():
    st.session_state.authenticated = False
    st.session_state.user_role = None
    st.session_state.ro_code = None
    st.session_state.ro_name = None
    st.session_state.login_error = None
    st.cache_data.clear()
    st.rerun()

LOCAL_LOGO_PATH = "Indian_Oil_Logo.png"
PROD_FALLBACK_URL = "https://images.seeklogo.com/logo-png/19/1/indian-oil-logo-png_seeklogo-198933.png"

# ----------------- LOGIN SCREEN -----------------
if not st.session_state.authenticated:
    _, col, _ = st.columns([1, 1.1, 1])
    with col:
        sub_c1, sub_c2, sub_c3 = st.columns([1, 1.2, 1])
        with sub_c2:
            if os.path.exists(LOCAL_LOGO_PATH):
                st.image(LOCAL_LOGO_PATH, use_container_width=True)
            else:
                st.image(PROD_FALLBACK_URL, use_container_width=True)

        st.markdown("<h3 style='text-align: center; margin-top: -35px; margin-left: 25px;'>IndianOil</h3>", unsafe_allow_html=True)
        st.markdown("<p style='text-align: center; color: gray; margin-bottom: 20px;'>Retail Campaign Management Portal</p>", unsafe_allow_html=True)

        if st.session_state.login_error:
            st.error(st.session_state.login_error)

        with st.form("login_form"):
            user_input = st.text_input("Login ID / RO Code", placeholder="e.g. dev, admin or 360126")
            pass_input = st.text_input("Password", type="password", placeholder="Enter your password")
            submit_btn = st.form_submit_button("Sign In", use_container_width=True)
            if submit_btn:
                login(user_input.strip(), pass_input.strip())

    st.stop()

# ==============================================================================
# EXECUTIVE ADMIN DASHBOARD ONLY (HARDCODED 60-CANDIDATE DATA • TWO-STAGE FLOW)
# ==============================================================================
if st.session_state.user_role == "admin":
    SHORTLISTED_60_DATA = [
        {'group_no': 1, 'group_name': 'A', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138019', 'ro_name': 'GOURIPUR SERVICE STN(I-460)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '2879', 'customer_name': 'MD RABIUL ISLAM', 'phone_number': '8240164510', 'bill_number': '213379', 'fuel_grade': 'XP95', 'amount': '2,000.00', 'scan_timestamp_ist': '2026-10-22 20:40:50.620223'},
        {'group_no': 1, 'group_name': 'A', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138078', 'ro_name': 'ROY SERVICE STATION (I-515)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '12217', 'customer_name': 'Pritam Sur', 'phone_number': '8215233031', 'bill_number': '679939', 'fuel_grade': 'XP95', 'amount': '517.00', 'scan_timestamp_ist': '2026-10-27 11:22:33'},
        {'group_no': 1, 'group_name': 'A', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138854', 'ro_name': 'TRINATH SERVICE STATION (I-548)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '28376', 'customer_name': 'Tirthankar Banerjee', 'phone_number': '9759029619', 'bill_number': '668001', 'fuel_grade': 'MS', 'amount': '644.00', 'scan_timestamp_ist': '2026-11-12 08:40:53'},
        {'group_no': 2, 'group_name': 'B', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '191111', 'ro_name': 'THE JANATA S/STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '22760', 'customer_name': 'Ahana Bose', 'phone_number': '8210862600', 'bill_number': '541366', 'fuel_grade': 'MS', 'amount': '651.00', 'scan_timestamp_ist': '2026-11-07 21:07:01'},
        {'group_no': 2, 'group_name': 'B', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '191111', 'ro_name': 'THE JANATA S/STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '26084', 'customer_name': 'Aniruddh Murmu', 'phone_number': '8921728690', 'bill_number': '593048', 'fuel_grade': 'MS', 'amount': '626.00', 'scan_timestamp_ist': '2026-11-05 08:56:08'},
        {'group_no': 2, 'group_name': 'B', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '191111', 'ro_name': 'THE JANATA S/STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '1329', 'customer_name': 'JULFIKKER SARDER', 'phone_number': '9933723818', 'bill_number': '-DUPLT', 'fuel_grade': 'MS', 'amount': '550.00', 'scan_timestamp_ist': '2026-10-21 12:10:27.14488'},
        {'group_no': 3, 'group_name': 'C', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '190654', 'ro_name': 'PRASADPUR SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '22207', 'customer_name': 'Aditi Bose', 'phone_number': '8192991626', 'bill_number': '236611', 'fuel_grade': 'XP100', 'amount': '551.00', 'scan_timestamp_ist': '2026-11-07 20:35:50'},
        {'group_no': 3, 'group_name': 'C', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '190654', 'ro_name': 'PRASADPUR SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '8619', 'customer_name': 'Anwesha Sikdar', 'phone_number': '9788384873', 'bill_number': '683202', 'fuel_grade': 'XP100', 'amount': '618.00', 'scan_timestamp_ist': '2026-10-25 13:39:24'},
        {'group_no': 3, 'group_name': 'C', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '190654', 'ro_name': 'PRASADPUR SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '15067', 'customer_name': 'Rakesh Pandya', 'phone_number': '8185003595', 'bill_number': '854107', 'fuel_grade': 'XP100', 'amount': '681.00', 'scan_timestamp_ist': '2026-11-01 21:07:07'},
        {'group_no': 4, 'group_name': 'D', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '277345', 'ro_name': 'KANUNGO CARFILLS', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '31620', 'customer_name': 'Rohan saha', 'phone_number': '9679424054', 'bill_number': 'K2638', 'fuel_grade': 'MS', 'amount': '784.15', 'scan_timestamp_ist': '2026-11-14 19:29:27.779576'},
        {'group_no': 4, 'group_name': 'D', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '247189', 'ro_name': 'KRISHNA SATHI', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '10120', 'customer_name': 'Debolina Verma', 'phone_number': '9083349914', 'bill_number': '484815', 'fuel_grade': 'MS', 'amount': '648.00', 'scan_timestamp_ist': '2026-10-28 08:07:36'},
        {'group_no': 4, 'group_name': 'D', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '247189', 'ro_name': 'KRISHNA SATHI', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '10126', 'customer_name': 'Debayan Mahato', 'phone_number': '9894004194', 'bill_number': '505896', 'fuel_grade': 'MS', 'amount': '577.00', 'scan_timestamp_ist': '2026-10-27 10:31:39'},
        {'group_no': 5, 'group_name': 'E', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '191100', 'ro_name': 'MANMATHA SERVICE CENTRE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '14490', 'customer_name': 'Binod Roy', 'phone_number': '9748308166', 'bill_number': '201039', 'fuel_grade': 'MS', 'amount': '570.00', 'scan_timestamp_ist': '2026-11-02 15:42:24.07106'},
        {'group_no': 5, 'group_name': 'E', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '191100', 'ro_name': 'MANMATHA SERVICE CENTRE', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '14247', 'customer_name': 'Amit kumar Malakar', 'phone_number': '7602267673', 'bill_number': '200338', 'fuel_grade': 'MS', 'amount': '1,239.07', 'scan_timestamp_ist': '2026-11-01 15:38:10.247154'},
        {'group_no': 5, 'group_name': 'E', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '191100', 'ro_name': 'MANMATHA SERVICE CENTRE', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '27609', 'customer_name': 'Debabrata Bandyopadhyay', 'phone_number': '9425215768', 'bill_number': '470098', 'fuel_grade': 'XP95', 'amount': '747.00', 'scan_timestamp_ist': '2026-11-10 21:10:39'},
        {'group_no': 6, 'group_name': 'F', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '138817', 'ro_name': 'SWATI AUTO SERVICE(I-545)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '28345', 'customer_name': 'Rupam Saha', 'phone_number': '8120087883', 'bill_number': '612345', 'fuel_grade': 'MS', 'amount': '579.00', 'scan_timestamp_ist': '2026-11-12 05:01:57'},
        {'group_no': 6, 'group_name': 'F', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '138817', 'ro_name': 'SWATI AUTO SERVICE(I-545)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '28340', 'customer_name': 'Pooja Jaiswal', 'phone_number': '9772123672', 'bill_number': '701132', 'fuel_grade': 'XP100', 'amount': '659.00', 'scan_timestamp_ist': '2026-11-12 11:25:23'},
        {'group_no': 6, 'group_name': 'F', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '119941', 'ro_name': 'PRINCE SERVICE STATION((I-504)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '25291', 'customer_name': 'Subham Bose', 'phone_number': '9703580086', 'bill_number': '976688', 'fuel_grade': 'XP100', 'amount': '568.00', 'scan_timestamp_ist': '2026-11-09 01:52:27'},
        {'group_no': 7, 'group_name': 'G', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '138847', 'ro_name': 'SHANTANU CARFIL (11023-93482)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '21750', 'customer_name': 'Hanruei', 'phone_number': '9020527538', 'bill_number': '275S37', 'fuel_grade': 'MS', 'amount': '500.00', 'scan_timestamp_ist': '2026-11-07 12:36:56.616322'},
        {'group_no': 7, 'group_name': 'G', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '189017', 'ro_name': 'JAY-JAGANNATH SER STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '30948', 'customer_name': 'Pijush', 'phone_number': '8965510638', 'bill_number': '256369', 'fuel_grade': 'XP95', 'amount': '700.00', 'scan_timestamp_ist': '2026-11-14 03:06:48'},
        {'group_no': 7, 'group_name': 'G', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '138847', 'ro_name': 'SHANTANU CARFIL (11023-93482)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '23766', 'customer_name': 'Pari Sardar', 'phone_number': '9693019344', 'bill_number': '780648', 'fuel_grade': 'MS', 'amount': '663.00', 'scan_timestamp_ist': '2026-11-08 09:03:33'},
        {'group_no': 8, 'group_name': 'H', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '251933', 'ro_name': 'LOKNATH SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '4913', 'customer_name': 'Akash thakur', 'phone_number': '8017407398', 'bill_number': '305565', 'fuel_grade': 'MS', 'amount': '1,010.00', 'scan_timestamp_ist': '2026-10-24 23:55:16.950127'},
        {'group_no': 8, 'group_name': 'H', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '234210', 'ro_name': 'NEW TOWN FILLING STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '27715', 'customer_name': 'Rukmini Bandyopadhyay', 'phone_number': '9826181319', 'bill_number': '219594', 'fuel_grade': 'MS', 'amount': '684.00', 'scan_timestamp_ist': '2026-11-11 00:54:33'},
        {'group_no': 8, 'group_name': 'H', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '251933', 'ro_name': 'LOKNATH SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '11684', 'customer_name': 'Subhendu Samanta', 'phone_number': '8100415715', 'bill_number': '184569', 'fuel_grade': 'XP95', 'amount': '541.00', 'scan_timestamp_ist': '2026-10-28 19:11:58'},
        {'group_no': 9, 'group_name': 'I', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '331989', 'ro_name': 'AGNIV SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '18539', 'customer_name': 'Hridaan Parmar', 'phone_number': '9141304380', 'bill_number': '562710', 'fuel_grade': 'MS', 'amount': '530.00', 'scan_timestamp_ist': '2026-10-30 20:49:27'},
        {'group_no': 9, 'group_name': 'I', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '331989', 'ro_name': 'AGNIV SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '4697', 'customer_name': 'Hdhet usue', 'phone_number': '8920282728', 'bill_number': '728215', 'fuel_grade': 'XP95', 'amount': '3,200.00', 'scan_timestamp_ist': '2026-10-24 17:47:13.14235'},
        {'group_no': 9, 'group_name': 'I', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '328658', 'ro_name': 'MATRI MONDIR FUEL STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '24564', 'customer_name': 'Indranil Porel', 'phone_number': '9193267466', 'bill_number': '843977', 'fuel_grade': 'MS', 'amount': '626.00', 'scan_timestamp_ist': '2026-11-08 15:48:19'},
        {'group_no': 10, 'group_name': 'J', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '137978', 'ro_name': 'BINNU ENTERPRISES', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '9231', 'customer_name': 'Debayan Purkait', 'phone_number': '9769494644', 'bill_number': '743280', 'fuel_grade': 'XP95', 'amount': '674.00', 'scan_timestamp_ist': '2026-10-29 12:29:51'},
        {'group_no': 10, 'group_name': 'J', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138637', 'ro_name': 'FILL IN CENTRE', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '27126', 'customer_name': 'Debanjali Samanta', 'phone_number': '9068683693', 'bill_number': '706494', 'fuel_grade': 'XP95', 'amount': '537.00', 'scan_timestamp_ist': '2026-11-11 14:29:44'},
        {'group_no': 10, 'group_name': 'J', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138633', 'ro_name': 'ENGINEERS AUTOMOBILE SER STN', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '28232', 'customer_name': 'Debarshi Dutta', 'phone_number': '8964960491', 'bill_number': '721584', 'fuel_grade': 'MS', 'amount': '514.00', 'scan_timestamp_ist': '2026-11-12 05:54:31'},
        {'group_no': 11, 'group_name': 'K', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138708', 'ro_name': 'LANSDOWNE SER. STN(I-714)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '15637', 'customer_name': 'Alok Pawar', 'phone_number': '9870268241', 'bill_number': '791144', 'fuel_grade': 'XP100', 'amount': '500.00', 'scan_timestamp_ist': '2026-10-31 16:57:07'},
        {'group_no': 11, 'group_name': 'K', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138706', 'ro_name': 'LILA SERVICE STATION (I-449)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '21789', 'customer_name': 'Ajay Pandey', 'phone_number': '9088287240', 'bill_number': '401783', 'fuel_grade': 'MS', 'amount': '600.00', 'scan_timestamp_ist': '2026-11-07 14:01:53.853979'},
        {'group_no': 11, 'group_name': 'K', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138706', 'ro_name': 'LILA SERVICE STATION (I-449)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '13000', 'customer_name': 'Omkar Chauhan', 'phone_number': '8906370324', 'bill_number': '826251', 'fuel_grade': 'XP95', 'amount': '635.00', 'scan_timestamp_ist': '2026-10-29 17:10:23'},
        {'group_no': 12, 'group_name': 'L', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '240739', 'ro_name': 'G.Q.MONDAL SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '334', 'customer_name': 'Subhankar Roy', 'phone_number': '9875548863', 'bill_number': '106136', 'fuel_grade': 'XP95', 'amount': '850.00', 'scan_timestamp_ist': '2026-10-18 18:52:22.342799'},
        {'group_no': 12, 'group_name': 'L', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '190512', 'ro_name': 'SREE AUTOMOBILES STORES', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '20197', 'customer_name': 'Kabir Bose', 'phone_number': '9091524546', 'bill_number': '376200', 'fuel_grade': 'XP95', 'amount': '604.00', 'scan_timestamp_ist': '2026-11-06 06:04:43'},
        {'group_no': 12, 'group_name': 'L', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '190512', 'ro_name': 'SREE AUTOMOBILES STORES', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '26285', 'customer_name': 'Sandipan Hemram', 'phone_number': '9483043451', 'bill_number': '928773', 'fuel_grade': 'XP95', 'amount': '539.00', 'scan_timestamp_ist': '2026-11-05 07:41:30'},
        {'group_no': 13, 'group_name': 'M', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '359700', 'ro_name': 'COCO DUMAYUNE AVENUE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '27910', 'customer_name': 'Bikash Bandyopadhyay', 'phone_number': '9438507801', 'bill_number': '296930', 'fuel_grade': 'MS', 'amount': '551.00', 'scan_timestamp_ist': '2026-11-11 01:41:34'},
        {'group_no': 13, 'group_name': 'M', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '360126', 'ro_name': 'COCO NATURE PARK', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '27922', 'customer_name': 'Tanumoy Bandyopadhyay', 'phone_number': '9090422110', 'bill_number': '342121', 'fuel_grade': 'XP100', 'amount': '733.00', 'scan_timestamp_ist': '2026-11-11 10:39:26'},
        {'group_no': 13, 'group_name': 'M', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '350562', 'ro_name': 'ARYA FUELS', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '27886', 'customer_name': 'Sutapa Mukhopadhyay', 'phone_number': '9897162554', 'bill_number': '339024', 'fuel_grade': 'MS', 'amount': '717.00', 'scan_timestamp_ist': '2026-11-11 12:32:29'},
        {'group_no': 14, 'group_name': 'N', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '137980', 'ro_name': 'DRIVE IN', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '9295', 'customer_name': 'Dola Santra', 'phone_number': '8124047448', 'bill_number': '751126', 'fuel_grade': 'XP100', 'amount': '563.00', 'scan_timestamp_ist': '2026-10-27 17:55:20'},
        {'group_no': 14, 'group_name': 'N', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138044', 'ro_name': 'JALH INDOREWALLA& SONS', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '24717', 'customer_name': 'Samrat Sinha', 'phone_number': '6291436420', 'bill_number': '304133', 'fuel_grade': 'MS', 'amount': '701.00', 'scan_timestamp_ist': '2026-11-09 09:13:35.873896'},
        {'group_no': 14, 'group_name': 'N', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138007', 'ro_name': 'DWARAKA SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '2973', 'customer_name': 'Ayush Singhal', 'phone_number': '9836954977', 'bill_number': '308243', 'fuel_grade': 'MS', 'amount': '3,435.95', 'scan_timestamp_ist': '2026-10-22 21:22:57.869341'},
        {'group_no': 15, 'group_name': 'O', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138709', 'ro_name': 'LUXMI NARAYAN SER. STN (I-484)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '944', 'customer_name': 'Sumit nandi', 'phone_number': '8617242866', 'bill_number': '308376', 'fuel_grade': 'MS', 'amount': '600.00', 'scan_timestamp_ist': '2026-10-20 14:24:19.384746'},
        {'group_no': 15, 'group_name': 'O', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138709', 'ro_name': 'LUXMI NARAYAN SER. STN (I-484)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '6660', 'customer_name': 'Rakesh Karmakar', 'phone_number': '9804593489', 'bill_number': '312204', 'fuel_grade': 'MS', 'amount': '567.35', 'scan_timestamp_ist': '2026-10-28 18:06:02.834969'},
        {'group_no': 15, 'group_name': 'O', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138709', 'ro_name': 'LUXMI NARAYAN SER. STN (I-484)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '4731', 'customer_name': 'Mita jana', 'phone_number': '9477620897', 'bill_number': '107067', 'fuel_grade': 'MS', 'amount': '500.00', 'scan_timestamp_ist': '2026-10-24 18:40:48.300618'},
        {'group_no': 16, 'group_name': 'P', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '149681', 'ro_name': 'SRI RAMKRISHNA SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '30851', 'customer_name': 'Pratyusha', 'phone_number': '8998704902', 'bill_number': '973248', 'fuel_grade': 'MS', 'amount': '738.00', 'scan_timestamp_ist': '2026-11-14 08:49:13'},
        {'group_no': 16, 'group_name': 'P', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '190499', 'ro_name': 'K.C.DAW & BROS (P) LTD.(CPG)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '28439', 'customer_name': 'Tannistha Dutta', 'phone_number': '8123843713', 'bill_number': '938496', 'fuel_grade': 'MS', 'amount': '509.00', 'scan_timestamp_ist': '2026-11-12 12:28:57'},
        {'group_no': 16, 'group_name': 'P', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '150065', 'ro_name': 'RIKTA AUTO SERVICE (I-514)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '19724', 'customer_name': 'Shivansh Mitra', 'phone_number': '8475396252', 'bill_number': '602888', 'fuel_grade': 'XP95', 'amount': '509.00', 'scan_timestamp_ist': '2026-10-21 06:26:42'},
        {'group_no': 17, 'group_name': 'Q', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '196643', 'ro_name': 'PAUL CHOWDHURY ENTERP(I-1031)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '22249', 'customer_name': 'Myra Mitra', 'phone_number': '9736232658', 'bill_number': '132853', 'fuel_grade': 'XP95', 'amount': '565.00', 'scan_timestamp_ist': '2026-11-07 21:23:40'},
        {'group_no': 17, 'group_name': 'Q', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '196643', 'ro_name': 'PAUL CHOWDHURY ENTERP(I-1031)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '11385', 'customer_name': 'Santanu Samui', 'phone_number': '9717234815', 'bill_number': '425173', 'fuel_grade': 'XP100', 'amount': '591.00', 'scan_timestamp_ist': '2026-10-29 12:04:21'},
        {'group_no': 17, 'group_name': 'Q', 'group_type': 'Pure Group (5 ROs)', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '212196', 'ro_name': 'M/S SINGH & RANJAN FUEL CENTRE', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '29939', 'customer_name': 'Nadia Mughal', 'phone_number': '9495220411', 'bill_number': '926593', 'fuel_grade': 'XP100', 'amount': '580.00', 'scan_timestamp_ist': '2026-11-13 00:54:32'},
        {'group_no': 18, 'group_name': 'R', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '229444', 'ro_name': 'OMNI AGENCY PVT. LTD', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '15537', 'customer_name': 'Anita Reddy', 'phone_number': '8988063989', 'bill_number': '234198', 'fuel_grade': 'XP100', 'amount': '575.00', 'scan_timestamp_ist': '2026-11-01 11:42:57'},
        {'group_no': 18, 'group_name': 'R', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '219257', 'ro_name': 'MAYA FUELS & SERVICES COMPANY', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '26465', 'customer_name': 'Himadri Pakhira', 'phone_number': '8901024206', 'bill_number': '378317', 'fuel_grade': 'XP100', 'amount': '600.00', 'scan_timestamp_ist': '2026-11-05 03:21:26'},
        {'group_no': 18, 'group_name': 'R', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '219257', 'ro_name': 'MAYA FUELS & SERVICES COMPANY', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '16225', 'customer_name': 'Israil ali', 'phone_number': '7003194453', 'bill_number': '305165', 'fuel_grade': 'XP95', 'amount': '555.00', 'scan_timestamp_ist': '2026-11-02 21:36:04.447743'},
        {'group_no': 19, 'group_name': 'S', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '372795', 'ro_name': 'SM RAPID REFUELS', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '4292', 'customer_name': 'সামসের আলি মোল্লা', 'phone_number': '7550903872', 'bill_number': '279281', 'fuel_grade': 'MS', 'amount': '510.00', 'scan_timestamp_ist': '2026-10-24 04:10:19.44598'},
        {'group_no': 19, 'group_name': 'S', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '391116', 'ro_name': 'ADHOC JAY-JAGANNATH SER STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '27962', 'customer_name': 'Madhurima Bandyopadhyay', 'phone_number': '9753753909', 'bill_number': '154155', 'fuel_grade': 'XP95', 'amount': '613.00', 'scan_timestamp_ist': '2026-11-11 06:11:03'},
        {'group_no': 19, 'group_name': 'S', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '372795', 'ro_name': 'SM RAPID REFUELS', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '5164', 'customer_name': 'Md Sabnur Rana', 'phone_number': '7872086418', 'bill_number': '280313', 'fuel_grade': 'MS', 'amount': '510.00', 'scan_timestamp_ist': '2026-10-25 16:05:12.462033'},
        {'group_no': 20, 'group_name': 'T', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '151172', 'ro_name': 'MA DURGA FUEL STN(I-1057)', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '534', 'customer_name': 'Sujit shikari', 'phone_number': '6297862713', 'bill_number': '308751', 'fuel_grade': 'MS', 'amount': '1,060.00', 'scan_timestamp_ist': '2026-10-19 14:54:28.708418'},
        {'group_no': 20, 'group_name': 'T', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '151172', 'ro_name': 'MA DURGA FUEL STN(I-1057)', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '7399', 'customer_name': 'Amitava Maji', 'phone_number': '9497656625', 'bill_number': '580736', 'fuel_grade': 'XP100', 'amount': '622.96', 'scan_timestamp_ist': '2026-10-26 11:53:44'},
        {'group_no': 20, 'group_name': 'T', 'group_type': 'Merged Group (4 ROs)', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '151172', 'ro_name': 'MA DURGA FUEL STN(I-1057)', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '339', 'customer_name': 'Sagar bin', 'phone_number': '9832161379', 'bill_number': '308280', 'fuel_grade': 'MS', 'amount': '500.00', 'scan_timestamp_ist': '2026-10-18 18:59:16.49186'},
    ]

    st.markdown(
        """
        <style>
        .stApp, [data-testid="stAppViewContainer"], [data-testid="stHeader"], .main {
            background-color: #0e1117 !important;
            color: #fafafa !important;
        }
        [data-testid="stSidebar"] {
            background-color: #262730 !important;
            border-right: 1px solid #31333f !important;
        }
        [data-testid="stSidebar"] * {
            color: #fafafa !important;
        }
        .block-container {
            max-width: 1240px !important;
            padding-top: 2rem !important;
            padding-bottom: 3rem !important;
        }
        h1 {
            color: #ffffff !important;
            font-size: 36px !important;
            font-weight: 700 !important;
            letter-spacing: -0.5px !important;
            margin-bottom: 4px !important;
        }
        h2, h3, h4 {
            color: #ffffff !important;
            font-weight: 700 !important;
        }
        [data-testid="stCaptionContainer"], .stCaption {
            color: #808495 !important;
            font-size: 13px !important;
        }
        hr {
            border-color: #262730 !important;
            margin-top: 1.2rem !important;
            margin-bottom: 1.4rem !important;
        }
        div.stButton > button {
            background-color: #f37022 !important;
            color: #ffffff !important;
            border: none !important;
            border-radius: 8px !important;
            font-weight: 600 !important;
            font-size: 14px !important;
            padding: 10px 18px !important;
            transition: background-color 0.2s ease !important;
        }
        div.stButton > button:hover {
            background-color: #d85c14 !important;
            color: #ffffff !important;
        }
        div[data-testid="stTextInput"] input,
        div[data-testid="stSelectbox"] > div > div {
            background-color: #161a23 !important;
            color: #fafafa !important;
            border: 1px solid #31333f !important;
            border-radius: 8px !important;
            font-size: 14px !important;
        }
        div[data-testid="stMetric"] {
            background: transparent !important;
            border: none !important;
            border-left: 4px solid #f37022 !important;
            padding: 4px 14px !important;
            border-radius: 0px !important;
        }
        div[data-testid="stMetricLabel"] p {
            color: #cbd5e1 !important;
            font-size: 13px !important;
            font-weight: 500 !important;
        }
        div[data-testid="stMetricValue"] {
            color: #f37022 !important;
            font-size: 30px !important;
            font-weight: 700 !important;
        }
        .dark-box {
            background-color: #0e1117;
            border: 1px solid #262730;
            border-radius: 10px;
            padding: 20px 22px;
            margin-bottom: 16px;
        }
        .dark-box-header {
            display: flex;
            justify-content: space-between;
            align-items: center;
            margin-bottom: 14px;
        }
        .dark-box-title {
            font-size: 16px;
            font-weight: 700;
            color: #ffffff;
        }
        .dark-pill {
            background-color: #161a23;
            color: #f37022;
            border: 1px solid #31333f;
            font-size: 12px;
            font-weight: 600;
            padding: 4px 10px;
            border-radius: 6px;
        }
        .winner-detail-grid {
            display: grid;
            grid-template-columns: repeat(3, 1fr);
            gap: 12px;
            margin-top: 14px;
        }
        .winner-detail-cell {
            background-color: #161a23;
            border: 1px solid #262730;
            border-left: 3px solid #f37022;
            border-radius: 8px;
            padding: 12px 14px;
        }
        .winner-detail-lbl {
            font-size: 11px;
            color: #808495;
            text-transform: uppercase;
            font-weight: 600;
        }
        .winner-detail-val {
            font-size: 14px;
            color: #fafafa;
            font-weight: 700;
            margin-top: 3px;
        }
        .area-bar-chart {
            display: grid;
            grid-template-columns: repeat(8, 1fr);
            gap: 10px;
            align-items: end;
            height: 205px;
            padding-top: 10px;
        }
        .area-bar-col {
            display: flex;
            flex-direction: column;
            align-items: center;
            justify-content: flex-end;
            height: 100%;
        }
        .area-bar-num {
            font-size: 12px;
            font-weight: 700;
            color: #fafafa;
            margin-bottom: 6px;
        }
        .area-bar-track {
            width: 24px;
            height: 145px;
            background-color: #161a23;
            border: 1px solid #262730;
            border-radius: 6px;
            display: flex;
            align-items: flex-end;
            justify-content: center;
        }
        .area-bar-fill {
            width: 22px;
            background-color: #f37022;
            border-radius: 5px;
        }
        .area-bar-label {
            font-size: 11px;
            font-weight: 500;
            color: #808495;
            margin-top: 8px;
            text-align: center;
            white-space: nowrap;
        }
        .iphone-inner-box {
            background-color: #161a23;
            border: 1px solid #262730;
            border-left: 4px solid #f37022;
            border-radius: 8px;
            padding: 12px 14px;
            margin-top: 12px;
        }
        @keyframes fadeSlideUp {
            from { opacity: 0; transform: translateY(8px); }
            to { opacity: 1; transform: translateY(0); }
        }
        .dark-winners-table {
            width: 100%;
            border-collapse: collapse;
            font-size: 14px;
            background-color: #0e1117;
            border: 1px solid #262730;
            border-radius: 10px;
            overflow: hidden;
        }
        .dark-winners-table thead th {
            text-align: left;
            font-size: 12px;
            font-weight: 600;
            color: #808495;
            background-color: #161a23;
            padding: 12px 14px;
            border-bottom: 1px solid #262730;
        }
        .dark-winners-table tbody tr {
            border-bottom: 1px solid #262730;
            animation: fadeSlideUp 0.35s ease both;
        }
        .dark-winners-table tbody tr:hover {
            background-color: #161a23;
        }
        .dark-winners-table tbody tr.first-prize-row {
            background-color: #1f1712;
            border-top: 1px solid #f37022;
            border-bottom: 1px solid #f37022;
        }
        .dark-winners-table td {
            padding: 12px 14px;
            color: #fafafa;
            vertical-align: middle;
        }
        @media (max-width: 768px) {
            .winner-detail-grid {
                grid-template-columns: 1fr;
            }
        }

        @keyframes winnerCardPop {
            0% {
                opacity: 0;
                transform: translateY(16px) scale(0.98);
            }
            100% {
                opacity: 1;
                transform: translateY(0) scale(1);
            }
        }
        .pre-reveal-box {
            background-color: #0e1117;
            border: 1px solid #f37022;
            border-radius: 10px;
            padding: 34px 24px;
            max-width: 860px;
            margin: 10px auto 18px auto;
            text-align: center;
        }
        .pre-reveal-bar-wrap {
            width: 100%;
            max-width: 440px;
            height: 6px;
            background-color: #161a23;
            border: 1px solid #262730;
            border-radius: 999px;
            margin: 14px auto 0 auto;
            overflow: hidden;
        }
        .pre-reveal-bar-fill {
            height: 100%;
            background-color: #f37022;
            border-radius: 999px;
            transition: width 0.12s ease-out;
        }
        .winner-card-anim {
            animation: winnerCardPop 0.42s cubic-bezier(0.16, 1, 0.3, 1) both;
        }


        @keyframes fireworkBurst {
            0% {
                transform: translate(0, 0) scale(0.3);
                opacity: 1;
            }
            70% {
                opacity: 1;
            }
            100% {
                transform: translate(var(--tx), var(--ty)) scale(1.15);
                opacity: 0;
            }
        }
        @keyframes fireworkFlash {
            0% {
                opacity: 0;
                transform: scale(0.4);
            }
            35% {
                opacity: 0.95;
                transform: scale(1.1);
            }
            100% {
                opacity: 0;
                transform: scale(1.5);
            }
        }
        .fireworks-overlay {
            position: relative;
            width: 100%;
            height: 0;
            overflow: visible;
            pointer-events: none;
            z-index: 25;
        }
        .fw-spark {
            position: absolute;
            top: 24px;
            width: 7px;
            height: 7px;
            border-radius: 50%;
            animation: fireworkBurst 1.35s cubic-bezier(0.16, 1, 0.3, 1) forwards;
        }
        .fw-ring {
            position: absolute;
            top: -4px;
            width: 60px;
            height: 60px;
            border-radius: 50%;
            border: 2px solid #f37022;
            animation: fireworkFlash 1.1s ease-out forwards;
        }

        </style>
        """,
        unsafe_allow_html=True
    )

    def ordinal_label(n: int) -> str:
        if 11 <= (n % 100) <= 13:
            suffix = "th"
        else:
            suffix = {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
        return f"{n}{suffix}"

    grouped_candidates = {}
    for item in SHORTLISTED_60_DATA:
        g_no = int(item["group_no"])
        grouped_candidates.setdefault(g_no, []).append(item)
    for g_no in grouped_candidates:
        grouped_candidates[g_no].sort(key=lambda x: int(x["rank_in_group"]))

    if "admin_step" not in st.session_state:
        st.session_state.admin_step = None
    if "admin_stage_finished" not in st.session_state:
        st.session_state.admin_stage_finished = False
    if "admin_group_choice_idx" not in st.session_state:
        st.session_state.admin_group_choice_idx = {g: 0 for g in range(1, 21)}

    def get_active_winner_for_group(g_no: int) -> dict:
        pool = grouped_candidates[g_no]
        idx = st.session_state.admin_group_choice_idx.get(g_no, 0) % len(pool)
        return pool[idx]

    with st.sidebar:
        sb_c1, sb_c2, sb_c3 = st.columns([0.8, 1.8, 0.8])
        with sb_c2:
            if os.path.exists(LOCAL_LOGO_PATH):
                st.image(LOCAL_LOGO_PATH, use_container_width=True)
            else:
                st.image(PROD_FALLBACK_URL, use_container_width=True)
        st.markdown(
            '<div style="text-align:center;font-size:16px;font-weight:700;color:#ffffff;margin-top:-8px;">IndianOil</div>'
            '<div style="text-align:center;font-size:12px;color:#808495;margin-top:4px;margin-bottom:14px;">Retail Campaign Management Portal</div>',
            unsafe_allow_html=True
        )
        st.divider()
        st.markdown('<div style="font-size:16px;font-weight:700;color:#ffffff;margin-bottom:10px;">Filters &amp; Controls</div>', unsafe_allow_html=True)

        if st.button("Refresh / Reset Reveal", use_container_width=True, key="admin_sb_reset"):
            st.session_state.admin_step = None
            st.session_state.admin_stage_finished = False
            st.session_state.admin_group_choice_idx = {g: 0 for g in range(1, 21)}
            st.rerun()

        if st.session_state.admin_stage_finished:
            search_q = st.text_input(
                "Search Bill / Winner / Phone",
                value="",
                placeholder="Type keyword...",
                key="admin_winner_search"
            ).strip().lower()
        else:
            search_q = ""

    hdr_l, hdr_r = st.columns([3.2, 1])
    with hdr_l:
        st.title("Executive Dashboard")
        st.caption("Divisional Office Master View • Mega Lucky Draw Winners (19 + 1)")
    with hdr_r:
        st.markdown(
            f'<div style="text-align:right;font-size:14px;color:#fafafa;margin-bottom:8px;">Logged in: <strong>{st.session_state.ro_name}</strong></div>',
            unsafe_allow_html=True
        )
        if st.button("Logout", use_container_width=True, key="admin_top_logout"):
            st.session_state.admin_step = None
            st.session_state.admin_stage_finished = False
            st.session_state.admin_group_choice_idx = {g: 0 for g in range(1, 21)}
            logout()

    st.divider()

    # ==========================================================================
    # STAGE 1: STEP-BY-STEP COUNTDOWN REVEAL (20TH -> 1ST) WITH ANIMATION
    # ==========================================================================
    if "admin_reveal_anim_mode" not in st.session_state:
        st.session_state.admin_reveal_anim_mode = None

    def play_pre_reveal_animation(target_pos: int, reroll: bool = False):
        pos_lbl = ordinal_label(target_pos)
        grp_let = grouped_candidates[target_pos][0]["group_name"]
        heading_txt = (
            f"Selecting Alternate Winner — {pos_lbl} Position (Group {grp_let})"
            if reroll
            else f"Drawing Winner — {pos_lbl} Position (Group {grp_let})"
        )
        sequence = [
            ("Reward Draw in Progress...", 1, 16),
            ("Finding the Lucky Customer...", 1.5, 42),
            ("Reward Draw in Progress...", 1, 58),
            ("Finding the Lucky Customer...", 1.5, 82),
            ("The Winning Entry Has Been Selected!", 1, 95),
            ("Congratulations!", 1, 100),
        ]
        placeholder = st.empty()
        for anim_txt, dur_sec, pct in sequence:
            placeholder.markdown(
                f'<div class="pre-reveal-box">'
                f'<div style="font-size:12px;font-weight:700;letter-spacing:1.2px;text-transform:uppercase;color:#f37022;margin-bottom:10px;">{heading_txt}</div>'
                f'<div style="font-size:25px;font-weight:700;color:#ffffff;margin-bottom:6px;">{anim_txt}</div>'
                f'<div style="font-size:13px;color:#808495;">Group {grp_let} • {pct}%</div>'
                f'<div class="pre-reveal-bar-wrap"><div class="pre-reveal-bar-fill" style="width:{pct}%;"></div></div>'
                f'</div>',
                unsafe_allow_html=True
            )
            time.sleep(dur_sec)
        placeholder.empty()

    def build_fireworks_html(is_grand: bool = False) -> str:
        # Multi-point bursts using IndianOil saffron (#f37022), gold (#fbbf24), cyan (#38bdf8), emerald (#34d399), and white (#ffffff)
        sparks = []
        centers = ["18%", "50%", "82%"] if is_grand else ["25%", "75%"]
        colors = ["#f37022", "#fbbf24", "#38bdf8", "#34d399", "#ffffff", "#fb923c"]
        angles_xy = [
            ("0px", "-58px"), ("42px", "-42px"), ("58px", "0px"), ("42px", "42px"),
            ("0px", "58px"), ("-42px", "42px"), ("-58px", "0px"), ("-42px", "-42px"),
            ("26px", "-52px"), ("52px", "-24px"), ("-26px", "-52px"), ("-52px", "-24px"),
        ]
        for c_idx, cx in enumerate(centers):
            ring_color = "#f37022" if c_idx % 2 == 0 else "#fbbf24"
            sparks.append(f'<div class="fw-ring" style="left:calc({cx} - 30px);border-color:{ring_color};"></div>')
            for s_idx, (tx, ty) in enumerate(angles_xy):
                col = colors[(c_idx * 3 + s_idx) % len(colors)]
                delay = round(0.04 * (s_idx % 4), 2)
                sparks.append(
                    f'<div class="fw-spark" style="left:{cx};background-color:{col};'
                    f'box-shadow:0 0 8px {col};--tx:{tx};--ty:{ty};animation-delay:{delay}s;"></div>'
                )
        return f'<div class="fireworks-overlay">{"".join(sparks)}</div>'

    if not st.session_state.admin_stage_finished:
        if st.session_state.admin_step is None:
            st.markdown(
               '<div class="dark-box" style="text-align:center;padding:42px 24px;max-width:720px;margin:16px auto;">'
                '<div style="font-size:27px;font-weight:700;color:#ffffff;margin-bottom:8px;">Ready to Reveal Winners<br></div>'
                '<div style="font-size:14px;color:#808495;margin-bottom:10px;">Official Mega Lucky Draw Countdown <br></div>'
                '<div style="font-size:16px;color:#ff8423;margin-bottom:22px;">Click below to display the 20 winners from - Position #20 down to Position #1</div>'
                '</div>',
                unsafe_allow_html=True
            )
            c_l, c_m, c_r = st.columns([1.3, 1.6, 1.3])
            with c_m:
                if st.button("Reveal the 20th Winner..!", use_container_width=True, key="btn_reveal_20th_start"):
                    st.session_state.admin_step = 20
                    st.session_state.admin_reveal_anim_mode = "draw"
                    st.rerun()
        else:
            step_no = int(st.session_state.admin_step)

            if st.session_state.admin_reveal_anim_mode:
                is_reroll = (st.session_state.admin_reveal_anim_mode == "reroll")
                st.session_state.admin_reveal_anim_mode = None
                play_pre_reveal_animation(step_no, reroll=is_reroll)

            w = get_active_winner_for_group(step_no)
            ord_txt = ordinal_label(step_no)
            prize_title = "Apple iPhone 17 Pro Max (1st Prize)" if step_no == 1 else "vivo 5G Smartphone"
            pool_size = len(grouped_candidates[step_no])
            choice_num = (st.session_state.admin_group_choice_idx.get(step_no, 0) % pool_size) + 1

            fw_burst_html = build_fireworks_html(is_grand=(step_no == 1))
            st.markdown(
                f'{fw_burst_html}'
                f'<div class="dark-box winner-card-anim" style="max-width:860px;margin:10px auto 18px auto;">'
                f'<div class="dark-box-header">'
                f'<span class="dark-box-title">{ord_txt} Winner — Group {w["group_name"]}</span>'
                f'<span class="dark-pill">Candidate {choice_num} of {pool_size} in Group {w["group_name"]}</span>'
                f'</div>'
                f'<div style="font-size:26px;font-weight:700;color:#ffffff;margin-bottom:4px;">{w["customer_name"]}</div>'
                f'<div style="font-size:14px;font-weight:600;color:#f37022;margin-bottom:10px;">{prize_title}</div>'
                f'<div class="winner-detail-grid">'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">Retail Outlet</div><div class="winner-detail-val">{w["ro_name"]} ({w["ro_code"]})</div></div>'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">Sales Area</div><div class="winner-detail-val">{w["sales_area"]}</div></div>'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">District</div><div class="winner-detail-val">{w["district"]}</div></div>'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">Mobile Number</div><div class="winner-detail-val">{w["phone_number"]}</div></div>'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">Bill / Amount</div><div class="winner-detail-val">Bill {w["bill_number"]} • Rs. {w["amount"]}</div></div>'
                f'<div class="winner-detail-cell"><div class="winner-detail-lbl">Fuel / Entry ID</div><div class="winner-detail-val">{w["fuel_grade"]} • #{w["entry_id"]}</div></div>'
                f'</div>'
                f'</div>',
                unsafe_allow_html=True
            )

            btn_c1, btn_c2 = st.columns([1, 1], gap="medium")
            with btn_c1:
                if st.button("Choose Another", use_container_width=True, key=f"btn_choose_another_{step_no}"):
                    st.session_state.admin_group_choice_idx[step_no] = (
                        st.session_state.admin_group_choice_idx.get(step_no, 0) + 1
                    ) % pool_size
                    st.session_state.admin_reveal_anim_mode = "reroll"
                    st.rerun()

            with btn_c2:
                if step_no > 1:
                    next_ord = ordinal_label(step_no - 1)
                    if st.button(f"Reveal {next_ord} Winner", use_container_width=True, key=f"btn_reveal_next_{step_no}"):
                        st.session_state.admin_step = step_no - 1
                        st.session_state.admin_reveal_anim_mode = "draw"
                        st.rerun()
                else:
                    if st.button("Finish", use_container_width=True, key="btn_finish_reveal"):
                        st.session_state.admin_stage_finished = True
                        st.rerun()

        st.stop()

    # ==========================================================================
    # STAGE 2: EXECUTIVE DASHBOARD & FINAL WINNERS LIST (20TH TO 1ST)
    # ==========================================================================
    final_20_records = []
    for g_no in range(20, 0, -1):
        w = get_active_winner_for_group(g_no)
        final_20_records.append({
            "position": g_no,
            "prize": "Apple iPhone 17 Pro Max" if g_no == 1 else "vivo 5G Smartphone",
            **w
        })

    df_final_20 = pd.DataFrame(final_20_records)

    with st.sidebar:
        area_opts = ["All Sales Areas"] + sorted(df_final_20["sales_area"].unique().tolist())
        area_sel = st.selectbox("Filter Sales Area", area_opts, index=0, key="admin_winner_area_filter")

        ro_opts = ["All Retail Outlets"] + sorted(
            [f"{r['ro_code']} - {r['ro_name']}" for _, r in df_final_20[["ro_code", "ro_name"]].drop_duplicates().iterrows()]
        )
        ro_sel = st.selectbox("Filter Retail Outlet", ro_opts, index=0, key="admin_winner_ro_filter")

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Total Winners", "20")
    k2.metric("Smartphone Winners", "19")
    k3.metric("Grand Prize (iPhone)", "1")
    k4.metric("Sales Areas Represented", f"{df_final_20['sales_area'].nunique()}")

    st.divider()

    mid_left, mid_right = st.columns([1.85, 1.15], gap="medium")

    with mid_left:
        area_counts = (
            df_final_20.groupby("sales_area")
            .size()
            .reset_index(name="winners")
            .sort_values(by=["winners", "sales_area"], ascending=[False, True])
        )
        max_w = max(int(area_counts["winners"].max()), 1)

        short_labels = {
            "Kolkata South RSA": "Kol South",
            "Kolkata-North RSA": "Kol North",
            "Garia RSA": "Garia",
            "Kolkata New Town RSA": "New Town",
            "Barasat RSA": "Barasat",
            "Kalyani RSA": "Kalyani",
            "Krishnanagar RSA": "Krishnanagar",
            "24 Parganas(S) RSA": "24 Pgs (S)",
        }

        bars_html = ""
        for _, r in area_counts.iterrows():
            area_full = r["sales_area"]
            cnt = int(r["winners"])
            height_px = int(round((cnt / max_w) * 138))
            lbl = short_labels.get(area_full, area_full.replace(" RSA", ""))
            bars_html += (
                f'<div class="area-bar-col" title="{area_full}: {cnt} Winners">'
                f'<div class="area-bar-num">{cnt}</div>'
                f'<div class="area-bar-track"><div class="area-bar-fill" style="height: {height_px}px;"></div></div>'
                f'<div class="area-bar-label">{lbl}</div>'
                f'</div>'
            )

        st.markdown(
            f'<div class="dark-box">'
            f'<div class="dark-box-header">'
            f'<span class="dark-box-title">Sales Area Winners Distribution</span>'
            f'<span class="dark-pill">20 Final Winners</span>'
            f'</div>'
            f'<div class="area-bar-chart">{bars_html}</div>'
            f'</div>',
            unsafe_allow_html=True
        )

    with mid_right:
        gw = get_active_winner_for_group(1)
        st.markdown(
            f'<div class="dark-box" style="border-color:#f37022;">'
            f'<div class="dark-box-header">'
            f'<span class="dark-box-title" style="color:#f37022;">1st Prize Grand Winner</span>'
            f'<span class="dark-pill">Rank #1</span>'
            f'</div>'
            f'<div style="font-size:22px;font-weight:700;color:#ffffff;margin-bottom:2px;">{gw["customer_name"]}</div>'
            f'<div style="font-size:13px;font-weight:600;color:#f37022;margin-bottom:8px;">Apple iPhone 17 Pro Max</div>'
            f'<div class="iphone-inner-box">'
            f'<div style="font-size:13px;color:#fafafa;"><strong>Mobile:</strong> {gw["phone_number"]} | <strong>Bill:</strong> {gw["bill_number"]}</div>'
            f'<div style="font-size:13px;color:#cbd5e1;margin-top:4px;"><strong>Outlet:</strong> {gw["ro_name"]} ({gw["ro_code"]})</div>'
            f'<div style="font-size:13px;color:#cbd5e1;margin-top:2px;"><strong>Sales Area:</strong> {gw["sales_area"]}</div>'
            f'</div>'
            f'</div>',
            unsafe_allow_html=True
        )

    st.divider()

    st.subheader("Winners List (20th to 1st)")

    filtered_rows = []
    for w in final_20_records:
        if area_sel != "All Sales Areas" and w["sales_area"] != area_sel:
            continue
        if ro_sel != "All Retail Outlets":
            ro_code_filter = ro_sel.split(" - ")[0]
            if w["ro_code"] != ro_code_filter:
                continue
        if search_q:
            blob = f"{w['position']} {w['customer_name']} {w['ro_code']} {w['ro_name']} {w['sales_area']} {w['bill_number']} {{w['phone_number']}}".lower()
            if search_q not in blob:
                continue
        filtered_rows.append(w)

    table_rows_html = ""
    for idx, w in enumerate(filtered_rows):
        is_first = (w["position"] == 1)
        row_cls = "first-prize-row" if is_first else ""
        prize_color = "#f37022" if is_first else "#fafafa"
        table_rows_html += (
            f'<tr class="{row_cls}" style="animation-delay: {round(idx * 0.025, 3)}s;">'
            f'<td style="font-weight:700;color:#f37022;">#{w["position"]}</td>'
            f'<td style="font-weight:700;color:#ffffff;">{w["customer_name"]}</td>'
            f'<td style="color:#cbd5e1;">{w["ro_name"]} ({w["ro_code"]})</td>'
            f'<td style="color:#cbd5e1;">{w["sales_area"]}</td>'
            f'<td style="font-weight:700;color:{prize_color};">{w["prize"]}</td>'
            f'<td style="color:#808495;">{w["phone_number"]} | Bill: {w["bill_number"]}</td>'
            f'</tr>'
        )

    if not table_rows_html:
        table_rows_html = '<tr><td colspan="6" style="text-align:center;color:#808495;padding:18px;">No matching winners found.</td></tr>'

    st.markdown(
        f'<div style="overflow-x:auto;">'
        f'<table class="dark-winners-table">'
        f'<thead><tr><th>Position</th><th>Winner Name</th><th>Retail Outlet</th><th>Sales Area</th><th>Prize</th><th>Mobile &amp; Bill No.</th></tr></thead>'
        f'<tbody>{table_rows_html}</tbody>'
        f'</table>'
        f'</div>',
        unsafe_allow_html=True
    )

    st.stop()

# ----------------- LOGGED IN HEADER -----------------
top_col1, top_col2 = st.columns([3, 1])
is_admin_or_dev = st.session_state.user_role in ["admin", "dev"]

if st.session_state.user_role == "dev":
    top_col1.title("🛠️ Developer Dashboard")
    top_col1.caption("System Diagnostics • Outlet Activation Control • Live Voucher Vault Tracking")
elif st.session_state.user_role == "admin":
    top_col1.title("⛽ Executive Dashboard")
    top_col1.caption("Divisional Office Master View • Cross-network monitoring & exports")
else:
    top_col1.title(f"⛽ RO Dashboard — {st.session_state.ro_name} ({st.session_state.ro_code})")

with top_col2:
    st.write(f"Logged in: **{st.session_state.ro_name}**")
    if st.button("🚪 Logout", use_container_width=True):
        logout()

if st.session_state.user_role == "ro":
    with st.expander("🔑 Change Outlet Password"):
        with st.form("change_password_form"):
            new_pass = st.text_input("New Password", type="password")
            confirm_pass = st.text_input("Confirm New Password", type="password")
            if st.form_submit_button("Update Password"):
                if not new_pass or len(new_pass) < 4:
                    st.error("Password must be at least 4 characters long.")
                elif new_pass != confirm_pass:
                    st.error("Passwords do not match.")
                else:
                    db.table("retail_outlets").update({"password": new_pass}).eq("ro_code", st.session_state.ro_code).execute()
                    st.cache_data.clear()
                    st.success("Password updated successfully!")

st.divider()

# ----------------- DATA LOADER -----------------
@st.cache_data(ttl=15)
def load_data(role: str, ro_code: str = None):
    # Retrieve check_5580 alongside outlet details
    outlets_res = db.table("retail_outlets").select("ro_code, ro_name, district, is_active, check_5580").execute()
    
    # Fetch ALL campaign entries using pagination to bypass Supabase's 1000-row limit
    all_entries = []
    page_size = 1000
    start = 0
    while True:
        query = db.table("campaign_entries").select("*").order("created_at", desc=True).range(start, start + page_size - 1)
        if role not in ["admin", "dev"] and ro_code:
            query = query.eq("ro_code", ro_code)
        
        batch = query.execute()
        if not batch.data:
            break
        all_entries.extend(batch.data)
        if len(batch.data) < page_size:
            break
        start += page_size

    all_vouchers = []
    v_start = 0
    v_page_size = 1000
    while True:
        v_query = db.table("voucher_vault").select("ro_code, denomination, status, claimed_by_phone").range(v_start, v_start + v_page_size - 1)
        if role not in ["admin", "dev"] and ro_code:
            v_query = v_query.eq("ro_code", ro_code)
        
        v_batch = v_query.execute()
        if not v_batch.data:
            break
        all_vouchers.extend(v_batch.data)
        if len(v_batch.data) < v_page_size:
            break
        v_start += v_page_size

    return all_entries, outlets_res.data, all_vouchers

entries, outlets, vouchers = load_data(st.session_state.user_role, st.session_state.ro_code)

df_entries = pd.DataFrame(entries) if entries else pd.DataFrame()
df_outlets = pd.DataFrame(outlets) if outlets else pd.DataFrame()
df_vouchers = pd.DataFrame(vouchers) if vouchers else pd.DataFrame()
if not df_vouchers.empty:
    df_vouchers["denomination"] = pd.to_numeric(df_vouchers["denomination"], errors="coerce").fillna(0)
    df_vouchers["status_clean"] = df_vouchers["status"].astype(str).str.strip().str.title()

if not df_entries.empty:
    df_entries["amount"] = pd.to_numeric(df_entries["amount"], errors="coerce").fillna(0.0)
    
    # 1. Parse UTC timestamp and convert directly to Indian Standard Time (IST)
    df_entries["created_at"] = pd.to_datetime(df_entries["created_at"], errors="coerce", utc=True).dt.tz_convert("Asia/Kolkata")
    
    # 2. Extract IST Date and Time
    df_entries["Date"] = df_entries["created_at"].dt.strftime("%d-%m-%Y")
    df_entries["Time"] = df_entries["created_at"].dt.strftime("%I:%M:%S %p")
    if not df_outlets.empty:
        df_entries = df_entries.merge(df_outlets[["ro_code", "ro_name", "district"]], on="ro_code", how="left")

# ----------------- DEVELOPER CONTROL PANEL -----------------
if st.session_state.user_role == "dev":
    with st.expander("⚙️ Developer Controls: RO Activation & Live Voucher Vault", expanded=True):
        dev_tab1, dev_tab2, dev_tab3 = st.tabs([
            "🚦 Turn ROs Active / Inactive", 
            "🎟️ Live Voucher Vault Inventory",
            "📨 Manual MIS Dispatcher"
        ])

        with dev_tab1:
            st.markdown("##### Outlet Campaign Status")
            st.caption("Toggle the checkbox to activate/deactivate an outlet.")
            if not df_outlets.empty:
                # Include check_5580 mapped as Total Sum
                ro_display = df_outlets[["ro_code", "ro_name", "district", "check_5580", "is_active"]].copy()
                ro_display["check_5580"] = pd.to_numeric(ro_display["check_5580"], errors="coerce").fillna(0).astype(int)
                ro_display["is_active"] = ro_display["is_active"].fillna(True).astype(bool)

                edited_ro = st.data_editor(
                    ro_display,
                    column_config={
                        "ro_code": st.column_config.TextColumn("RO Code", disabled=True),
                        "ro_name": st.column_config.TextColumn("RO Name", disabled=True),
                        "district": st.column_config.TextColumn("District", disabled=True),
                        "check_5580": st.column_config.NumberColumn(
                            "Total Sum", 
                            help="Cumulative disbursed amount tracked against ₹5,580",
                            format="₹%d",
                            disabled=True
                        ),
                        "is_active": st.column_config.CheckboxColumn("Active in Campaign?", default=True)
                    },
                    hide_index=True,
                    use_container_width=True,
                    key="ro_activation_editor"
                )

                if st.button("💾 Save RO Activation Changes", type="primary"):
                    try:
                        for _, row in edited_ro.iterrows():
                            db.table("retail_outlets").update({"is_active": bool(row["is_active"])}).eq("ro_code", row["ro_code"]).execute()
                        st.cache_data.clear()
                        st.success("Outlet statuses updated successfully!")
                        st.rerun()
                    except Exception as e:
                        st.error(f"Update failed: {e}")

        with dev_tab2:
            st.markdown("##### Detailed Voucher Vault Breakdown (3-Stage Tracking)")
            if not df_vouchers.empty:
                v_avail = df_vouchers[df_vouchers["status"] == "Available"]
                v_won = df_vouchers[df_vouchers["status"] == "Won"]
                v_claimed = df_vouchers[df_vouchers["status"] == "Claimed"]

                vc1, vc2, vc3, vc4 = st.columns(4)
                vc1.metric("Total Vouchers Seeded", len(df_vouchers))
                vc2.metric("Available Pool", len(v_avail))
                vc3.metric("Won (Unclaimed)", len(v_won))
                vc4.metric("Claimed / Delivered", len(v_claimed))

                st.markdown("###### By Denomination")
                denom_summary = df_vouchers.groupby("denomination").agg(
                    Total=("status", "count"),
                    Available=("status", lambda x: (x == "Available").sum()),
                    Won=("status", lambda x: (x == "Won").sum()),
                    Claimed=("status", lambda x: (x == "Claimed").sum())
                ).reset_index()
                st.dataframe(denom_summary, use_container_width=True, hide_index=True)

                st.markdown("###### Customers Who Won but Haven't Claimed (For Manual Outreach)")
                unclaimed_winners = df_vouchers[df_vouchers["status"] == "Won"][["ro_code", "denomination", "claimed_by_phone"]].dropna()
                st.dataframe(unclaimed_winners, use_container_width=True, hide_index=True)

        with dev_tab3:
            st.markdown("##### 📨 Manual Campaign MIS Report Dispatcher")
            st.caption("Sends records from **Day Before 5:30 PM IST** to **Selected Date 5:30 PM IST**.")

            from datetime import date
            from daily_report_runner import send_campaign_report

            col_d1, col_d2 = st.columns([1, 2])
            with col_d1:
                manual_date = st.date_input(
                    "Select Date *",
                    value=date.today(),
                    key="dev_manual_report_date"
                )
            with col_d2:
                manual_recipient = st.text_input(
                    "Recipient Email Address *",
                    value="mehedihassan@indianoil.in",
                    placeholder="Enter email address (comma-separated for multiple)",
                    key="dev_manual_report_email"
                ).strip()

            if st.button("🚀 Send Daily MIS Report", type="primary", use_container_width=True, key="btn_send_dev_manual_report"):
                if not manual_recipient:
                    st.error("Please enter a valid recipient email address.")
                else:
                    with st.spinner(f"Compiling MIS report for {manual_date} and dispatching..."):
                        ok, msg = send_campaign_report(
                            selected_date=manual_date,
                            recipient_email=manual_recipient,
                            report_type="Daily"
                        )
                        if ok:
                            st.success(msg)
                        else:
                            st.error(msg)

    st.divider()

# ----------------- SIDEBAR CONTROLS & FILTERS -----------------
with st.sidebar:
    sb_c1, sb_c2, sb_c3 = st.columns([1, 2, 1])
    with sb_c2:
        if os.path.exists(LOCAL_LOGO_PATH):
            st.image(LOCAL_LOGO_PATH, use_container_width=True)
        else:
            st.image(PROD_FALLBACK_URL, use_container_width=True)
    st.markdown("<h4 style='text-align: center; margin-top: -25px;'>IndianOil</h4>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: gray; margin-bottom: 20px;'>Retail Campaign Management Portal</p>", unsafe_allow_html=True)

st.sidebar.header("🔍 Filters & Controls")

# Calendar Date Picker (Single Date or Range of Dates)
selected_dates = st.sidebar.date_input(
    "📅 Select Date or Date Range",
    value=(),
    help="Pick a single date, or select two dates to filter by a range. Leave blank to show All-Time data."
)

if st.sidebar.button("🔄 Refresh Data", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

filtered_df = df_entries.copy()

# Apply Calendar Filter
if not filtered_df.empty and selected_dates:
    # Ensure entry timestamps have IST dates available for filtering
    entry_dates = filtered_df["created_at"].dt.date
    if isinstance(selected_dates, tuple) or isinstance(selected_dates, list):
        if len(selected_dates) == 1:
            # Single individual date selected
            filtered_df = filtered_df[entry_dates == selected_dates[0]]
        elif len(selected_dates) == 2:
            # Group / range of dates selected (start to end)
            start_date, end_date = selected_dates
            filtered_df = filtered_df[(entry_dates >= start_date) & (entry_dates <= end_date)]
    else:
        filtered_df = filtered_df[entry_dates == selected_dates]

search_query = st.sidebar.text_input("🔎 Search Bill / Customer / Phone", placeholder="Type keyword...").strip()

if not filtered_df.empty:
    if search_query:
        mask = (
            filtered_df["customer_name"].astype(str).str.contains(search_query, case=False, na=False) |
            filtered_df["phone_number"].astype(str).str.contains(search_query, case=False, na=False) |
            filtered_df["bill_number"].astype(str).str.contains(search_query, case=False, na=False)
        )
        filtered_df = filtered_df[mask]

    if is_admin_or_dev:
        if "district" in filtered_df.columns:
            districts = ["All Districts"] + sorted([str(d) for d in filtered_df["district"].dropna().unique().tolist()])
            selected_dist = st.sidebar.selectbox("Filter District", districts, index=0)
            if selected_dist != "All Districts":
                filtered_df = filtered_df[filtered_df["district"] == selected_dist]

        outlet_pairs = filtered_df[["ro_code", "ro_name"]].drop_duplicates().dropna()
        outlets_list = ["All Retail Outlets"] + sorted([f"{r.ro_code} - {r.ro_name}" for _, r in outlet_pairs.iterrows()])
        selected_ro = st.sidebar.selectbox("Filter Retail Outlet", outlets_list, index=0)
        if selected_ro != "All Retail Outlets":
            ro_code_val = selected_ro.split(" - ")[0]
            filtered_df = filtered_df[filtered_df["ro_code"] == ro_code_val]

    outcomes = ["All Outcomes"] + sorted([str(o) for o in filtered_df["outcome"].dropna().unique().tolist()])
    selected_outcome = st.sidebar.selectbox("Filter Outcome", outcomes, index=0)
    if selected_outcome != "All Outcomes":
        filtered_df = filtered_df[filtered_df["outcome"] == selected_outcome]

    fuel_grades = ["All Fuel Grades"] + sorted([str(f) for f in filtered_df["fuel_grade"].dropna().unique().tolist()])
    selected_fuel = st.sidebar.selectbox("Filter Fuel Grade", fuel_grades, index=0)
    if selected_fuel != "All Fuel Grades":
        filtered_df = filtered_df[filtered_df["fuel_grade"] == selected_fuel]

# ----------------- 1. KPI SUMMARY CARDS -----------------
col1, col2, col3, col4 = st.columns(4)

total_scans = len(filtered_df)
won_vouchers = len(df_vouchers[df_vouchers["status"].isin(["Won", "Claimed"])]) if not df_vouchers.empty else 0
total_sales_value = filtered_df["amount"].sum() if not filtered_df.empty else 0.0

col1.metric("Scans Recorded", f"{total_scans:,}")
col2.metric("Vouchers Won/Issued", f"{won_vouchers:,}")
col3.metric("Fuel Sales Recorded", f"₹{total_sales_value:,.2f}")

if is_admin_or_dev:
    active_outlets = filtered_df["ro_code"].nunique() if not filtered_df.empty else 0
    col4.metric("Active Outlets", f"{active_outlets} / 112")
else:
    available_vouchers = len(df_vouchers[df_vouchers["status"] == "Available"]) if not df_vouchers.empty else 0
    col4.metric("Vouchers Remaining", f"{available_vouchers}")

st.divider()

# ----------------- EMAIL DISPATCH SECTION (DEV ONLY) -----------------
if st.session_state.user_role == "dev":
    st.subheader("📧 Developer MIS Dispatcher")
    c_mail1, c_mail2 = st.columns([3, 1])

    with c_mail1:
        target_email = st.text_input(
            "Send Report To Any Email",
            value="",
            placeholder="e.g. client@example.com, official@indianoil.in",
            key="dev_custom_email_input"
        )

    with c_mail2:
        st.write("")
        st.write("")
        send_btn = st.button("🚀 Send MIS Report", use_container_width=True, key="dev_send_mis_btn")

    if send_btn:
        if not target_email or "@" not in target_email:
            st.error("Please enter a valid email address.")
        else:
            with st.spinner(f"Generating Excel report and sending to {target_email}..."):
                try:
                    send_custom_report(target_email.strip())
                    st.success(f"✅ Report successfully dispatched to {target_email}!")
                except Exception as e:
                    st.error(f"❌ Failed to send email: {e}")

    st.divider()

# ----------------- 2. LEADERBOARD & FUEL BREAKDOWN -----------------
left_col, right_col = st.columns([1, 1])

with left_col:
    st.subheader("🏆 Performance Summary")
    if not filtered_df.empty:
        if is_admin_or_dev:
            # Ensure ro_name is present and count winners using 'outcome'
            if "ro_name" not in filtered_df.columns:
                filtered_df["ro_name"] = filtered_df["ro_code"]

            outlet_agg = filtered_df.groupby(["ro_code", "ro_name"]).agg(
                Scans=("bill_number", "count"),
                Total_Sales=("amount", "sum"),
                Avg_Bill=("amount", "mean"),
                Winners=("outcome", lambda x: (x.astype(str).str.lower() == "won").sum())
            ).reset_index().sort_values(by="Scans", ascending=False)
            st.dataframe(outlet_agg, use_container_width=True, hide_index=True)
        else:
            outlet_summary = filtered_df.groupby("fuel_grade").agg(
                Transactions=("bill_number", "count"),
                Total_Revenue=("amount", "sum"),
                Average_Bill=("amount", "mean")
            ).reset_index()
            st.dataframe(outlet_summary, use_container_width=True, hide_index=True)
    else:
        st.info("No matching performance data.")

with right_col:
    st.subheader("⛽ Fuel Grade Breakdown")
    if not filtered_df.empty and "fuel_grade" in filtered_df.columns:
        fuel_agg = filtered_df.groupby("fuel_grade").agg(
            Count=("bill_number", "count"),
            Total_Value=("amount", "sum")
        ).reset_index().sort_values(by="Count", ascending=False)
        st.dataframe(fuel_agg, use_container_width=True, hide_index=True)
    else:
        st.info("No fuel transaction records available.")

    # KPI Card: Total Claimed + Allocated (Developer Dashboard Only)
    if st.session_state.user_role == "dev":
        st.write("")
        if not df_vouchers.empty:
            # Match status case-insensitively
            disbursed_df = df_vouchers[df_vouchers["status_clean"].isin(["Claimed", "Allocated", "Won"])]
            total_disbursed_amt = disbursed_df["denomination"].sum()
            total_disbursed_count = len(disbursed_df)
            
            claimed_df = df_vouchers[df_vouchers["status_clean"] == "Claimed"]
            allocated_df = df_vouchers[df_vouchers["status_clean"].isin(["Allocated", "Won"])]
            
            claimed_amt = claimed_df["denomination"].sum()
            allocated_amt = allocated_df["denomination"].sum()

            st.markdown("##### 💰 Voucher Value Disbursed (Allocated + Claimed)")
            kpi_c1, kpi_c2 = st.columns(2)
            kpi_c1.metric(
                label="Total Value Disbursed",
                value=f"₹{total_disbursed_amt:,.0f}",
                help=f"Claimed: ₹{claimed_amt:,.0f} | Allocated: ₹{allocated_amt:,.0f}"
            )
            kpi_c2.metric(
                label="Total Count",
                value=f"{total_disbursed_count:,} Vouchers",
                help=f"Claimed: {len(claimed_df)} | Allocated: {len(allocated_df)}"
            )
        else:
            st.metric("Total Value Disbursed", "₹0")

st.divider()

# ----------------- 3. TRANSACTION AUDIT FEED -----------------
st.subheader("📋 Transaction Audit Feed")

if not filtered_df.empty:
    ctrl_col1, ctrl_col2 = st.columns([3, 1])

    audit_sort_options = {
        "Timestamp (Newest First)": ("created_at", False),
        "Timestamp (Oldest First)": ("created_at", True),
        "Amount (Highest First)": ("amount", False),
        "Customer Name (A to Z)": ("customer_name", True)
    }

    chosen_sort = ctrl_col1.selectbox("Sort Transactions", list(audit_sort_options.keys()), index=0)
    if st.session_state.user_role == "dev":
        limit_options = ["25 Rows", "50 Rows", "100 Rows", "All Rows"]
    else:
        limit_options = ["25 Rows", "50 Rows", "100 Rows"]

    chosen_limit = ctrl_col2.selectbox("Display Limit", limit_options, index=0)

    sort_col, is_asc = audit_sort_options[chosen_sort]
    sorted_feed = filtered_df.sort_values(by=sort_col, ascending=is_asc)

    if st.session_state.user_role == "admin":
        display_cols = [
            "Date", "Time", "ro_code", "ro_name", 
            "customer_name", "phone_number", "bill_number", 
            "fuel_grade", "amount"
        ]
    else:
        display_cols = [
            "Date", "Time", "ro_code", "ro_name", 
            "customer_name", "phone_number", "bill_number", 
            "fuel_grade", "amount", "outcome", "claim_link"
        ]

    available_cols = [c for c in display_cols if c in sorted_feed.columns]

    num_rows = len(sorted_feed) if chosen_limit == "All Rows" else int(chosen_limit.replace(" Rows", ""))
    st.dataframe(sorted_feed.head(num_rows)[available_cols], use_container_width=True, hide_index=True)

    dl_c1, dl_c2 = st.columns(2)
    export_feed = sorted_feed[available_cols].copy()
    dl_c1.download_button(
        "📥 Download Audit (CSV)",
        data=export_feed.to_csv(index=False).encode("utf-8"),
        file_name=f"iocl_transactions_{st.session_state.ro_code or 'admin'}.csv",
        mime="text/csv",
        use_container_width=True
    )
    dl_c2.download_button(
        "📊 Download Audit (Excel)",
        data=to_excel_bytes(export_feed),
        file_name=f"iocl_transactions_{st.session_state.ro_code or 'admin'}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
else:
    st.info("No transaction entries found.")