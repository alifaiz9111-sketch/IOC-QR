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
        {'group_no': 3, 'group_code': 'G03', 'group_name': 'Group 03', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '138817', 'ro_name': 'SWATI AUTO SERVICE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '6464', 'customer_name': 'Rizwan Alam', 'phone_number': '8100273888', 'bill_number': '414871', 'fuel_grade': 'MS', 'amount': '500.00'},
        {'group_no': 3, 'group_code': 'G03', 'group_name': 'Group 03', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '138818', 'ro_name': 'START-WELL', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '23285', 'customer_name': 'Rupak Bose', 'phone_number': '9681111041', 'bill_number': '311997', 'fuel_grade': 'MS', 'amount': '700.36'},
        {'group_no': 3, 'group_code': 'G03', 'group_name': 'Group 03', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'KOLKATA', 'ro_code': '138868', 'ro_name': 'UMA SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '7', 'customer_name': 'Namrata Mitra', 'phone_number': '7083399218', 'bill_number': '548521', 'fuel_grade': 'MS', 'amount': '500.00'},
        {'group_no': 2, 'group_code': 'G02', 'group_name': 'Group 02', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138056', 'ro_name': 'LAUHATI SERVICE STN', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '29287', 'customer_name': 'Khyati Chopra', 'phone_number': '8433264168', 'bill_number': '206886', 'fuel_grade': 'XP95', 'amount': '647.00'},
        {'group_no': 2, 'group_code': 'G02', 'group_name': 'Group 02', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '191053', 'ro_name': 'GOPAL TRADERS', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '27570', 'customer_name': 'Sandipan Adhikary', 'phone_number': '8262215647', 'bill_number': '685780', 'fuel_grade': 'MS', 'amount': '592.00'},
        {'group_no': 2, 'group_code': 'G02', 'group_name': 'Group 02', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138059', 'ro_name': 'MIRA SERVICE STAT.', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '35', 'customer_name': 'Ali Hossain Mondal', 'phone_number': '8017276317', 'bill_number': '404534', 'fuel_grade': 'MS', 'amount': '2,000.00'},
        {'group_no': 1, 'group_code': 'G01', 'group_name': 'Group 01', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '193424', 'ro_name': 'JOY SANTOSHI MA SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '130', 'customer_name': 'Arnab Chatterjee', 'phone_number': '9874304535', 'bill_number': '432423', 'fuel_grade': 'MS', 'amount': '508.00'},
        {'group_no': 1, 'group_code': 'G01', 'group_name': 'Group 01', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '287151', 'ro_name': 'NEWTOWN SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '20997', 'customer_name': 'Ira Bhowmick', 'phone_number': '8065049514', 'bill_number': '884007', 'fuel_grade': 'MS', 'amount': '586.00'},
        {'group_no': 1, 'group_code': 'G01', 'group_name': 'Group 01', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '266450', 'ro_name': 'CHAMPIAN HUB', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '145', 'customer_name': 'S.k.roul', 'phone_number': '9123665880', 'bill_number': '305051', 'fuel_grade': 'MS', 'amount': '4,115.56'},
        {'group_no': 4, 'group_code': 'G04', 'group_name': 'Group 04', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '331989', 'ro_name': 'AGNIV SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '1989', 'customer_name': 'Uma mondal', 'phone_number': '9004115784', 'bill_number': '688346', 'fuel_grade': 'MS', 'amount': '2,500.00'},
        {'group_no': 4, 'group_code': 'G04', 'group_name': 'Group 04', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '331989', 'ro_name': 'AGNIV SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '2297', 'customer_name': 'Durga das', 'phone_number': '9004627689', 'bill_number': '949470', 'fuel_grade': 'XP95', 'amount': '900.00'},
        {'group_no': 4, 'group_code': 'G04', 'group_name': 'Group 04', 'group_type': 'Pure', 'sales_area': 'Kolkata New Town RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '328658', 'ro_name': 'MATRI MONDIR FUEL STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '3', 'customer_name': 'Prosanta das', 'phone_number': '8910459709', 'bill_number': '305012', 'fuel_grade': 'MS', 'amount': '3,997.82'},
        {'group_no': 5, 'group_code': 'G05', 'group_name': 'Group 05', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138621', 'ro_name': 'DELUXE SERVICE STN', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '13725', 'customer_name': 'Shaswat Goswami', 'phone_number': '7585074853', 'bill_number': '407120', 'fuel_grade': 'MS', 'amount': '1,500.00'},
        {'group_no': 5, 'group_code': 'G05', 'group_name': 'Group 05', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138661', 'ro_name': 'HIRJEE AUTO CENTRE', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '28266', 'customer_name': 'Pooja Verma', 'phone_number': '8632118345', 'bill_number': '489947', 'fuel_grade': 'XP100', 'amount': '740.00'},
        {'group_no': 5, 'group_code': 'G05', 'group_name': 'Group 05', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138709', 'ro_name': 'LUXMI NARAYAN SER. STN', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '6538', 'customer_name': 'Jadunathchauhan', 'phone_number': '9433329299', 'bill_number': '109073', 'fuel_grade': 'MS', 'amount': '500.00'},
        {'group_no': 6, 'group_code': 'G06', 'group_name': 'Group 06', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '149681', 'ro_name': 'SRI RAMKRISHNA SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '750', 'customer_name': 'Jai Kumar Singh', 'phone_number': '7086083897', 'bill_number': '646554', 'fuel_grade': 'MS', 'amount': '798.83'},
        {'group_no': 6, 'group_code': 'G06', 'group_name': 'Group 06', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138819', 'ro_name': 'SARBANI AUTOMOBILES', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '10237', 'customer_name': 'Sanjib Kole', 'phone_number': '8109022653', 'bill_number': '276197', 'fuel_grade': 'XP95', 'amount': '602.00'},
        {'group_no': 6, 'group_code': 'G06', 'group_name': 'Group 06', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '138814', 'ro_name': 'SUPER STAR SER. STN', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '4282', 'customer_name': 'Manu saha', 'phone_number': '8420631011', 'bill_number': '644337', 'fuel_grade': 'MS', 'amount': '500.00'},
        {'group_no': 7, 'group_code': 'G07', 'group_name': 'Group 07', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138007', 'ro_name': 'DWARAKA SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '10348', 'customer_name': 'Debasish Chatterjee', 'phone_number': '9055094927', 'bill_number': '936340', 'fuel_grade': 'MS', 'amount': '594.00'},
        {'group_no': 7, 'group_code': 'G07', 'group_name': 'Group 07', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '137977', 'ro_name': 'B C DUTTA & BROTHERS', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '28097', 'customer_name': 'Saptarshi Dasgupta', 'phone_number': '8921292597', 'bill_number': '808822', 'fuel_grade': 'MS', 'amount': '566.00'},
        {'group_no': 7, 'group_code': 'G07', 'group_name': 'Group 07', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'KOLKATA', 'ro_code': '190517', 'ro_name': 'ENCLAVE SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '10086', 'customer_name': 'Aniket Soren', 'phone_number': '9035389863', 'bill_number': '307578', 'fuel_grade': 'XP95', 'amount': '657.00'},
        {'group_no': 8, 'group_code': 'G08', 'group_name': 'Group 08', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '196643', 'ro_name': 'PAUL CHOWDHURY ENTERP', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '12800', 'customer_name': 'Mamta Shenoy', 'phone_number': '8435992821', 'bill_number': '935139', 'fuel_grade': 'XP100', 'amount': '591.00'},
        {'group_no': 8, 'group_code': 'G08', 'group_name': 'Group 08', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '196643', 'ro_name': 'PAUL CHOWDHURY ENTERP', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '6080', 'customer_name': 'Rio das', 'phone_number': '6234254145', 'bill_number': '207725', 'fuel_grade': 'MS', 'amount': '1,003.00'},
        {'group_no': 8, 'group_code': 'G08', 'group_name': 'Group 08', 'group_type': 'Pure', 'sales_area': 'Kolkata-North RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '224256', 'ro_name': 'LAKSHMI SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '209', 'customer_name': 'Goutam Biswas', 'phone_number': '9330830097', 'bill_number': '414784', 'fuel_grade': 'MS', 'amount': '550.00'},
        {'group_no': 9, 'group_code': 'G09', 'group_name': 'Group 09', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138577', 'ro_name': 'AUTO FILL IN', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '17802', 'customer_name': 'Akanksha G', 'phone_number': '7363813713', 'bill_number': '464721', 'fuel_grade': 'XP95', 'amount': '546.00'},
        {'group_no': 9, 'group_code': 'G09', 'group_name': 'Group 09', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '137978', 'ro_name': 'BINNU ENTERPRISES', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '11549', 'customer_name': 'Ananya Ray', 'phone_number': '9061799479', 'bill_number': '503931', 'fuel_grade': 'MS', 'amount': '678.00'},
        {'group_no': 9, 'group_code': 'G09', 'group_name': 'Group 09', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '137978', 'ro_name': 'BINNU ENTERPRISES', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '26354', 'customer_name': 'Rupayan Karmakar', 'phone_number': '9702889522', 'bill_number': '815764', 'fuel_grade': 'XP95', 'amount': '621.00'},
        {'group_no': 10, 'group_code': 'G10', 'group_name': 'Group 10', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '190519', 'ro_name': 'JEET SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '13481', 'customer_name': 'Rishika', 'phone_number': '7478158713', 'bill_number': '295240', 'fuel_grade': 'MS', 'amount': '532.00'},
        {'group_no': 10, 'group_code': 'G10', 'group_name': 'Group 10', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138708', 'ro_name': 'LANSDOWNE SER. STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '11854', 'customer_name': 'Rumpa Nandi', 'phone_number': '8196824313', 'bill_number': '649179', 'fuel_grade': 'XP100', 'amount': '536.00'},
        {'group_no': 10, 'group_code': 'G10', 'group_name': 'Group 10', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '138706', 'ro_name': 'LILA SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '20252', 'customer_name': 'Daksh Mitra', 'phone_number': '6729031556', 'bill_number': '812998', 'fuel_grade': 'MS', 'amount': '523.00'},
        {'group_no': 11, 'group_code': 'G11', 'group_name': 'Group 11', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '222551', 'ro_name': 'SHILPOSHRI FILLING STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '15996', 'customer_name': 'Kulsum', 'phone_number': '62606 91144', 'bill_number': '887498', 'fuel_grade': 'MS', 'amount': '642.00'},
        {'group_no': 11, 'group_code': 'G11', 'group_name': 'Group 11', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '190523', 'ro_name': 'OM AUTO SERVICE CORPORATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '19502', 'customer_name': 'Tushar Pujara', 'phone_number': '9148907213', 'bill_number': '994231', 'fuel_grade': 'XP100', 'amount': '593.00'},
        {'group_no': 11, 'group_code': 'G11', 'group_name': 'Group 11', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'KOLKATA', 'ro_code': '222551', 'ro_name': 'SHILPOSHRI FILLING STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '32128', 'customer_name': 'Ajay Barman', 'phone_number': '9016280301', 'bill_number': '270906', 'fuel_grade': 'XP100', 'amount': '609.00'},
        {'group_no': 12, 'group_code': 'G12', 'group_name': 'Group 12', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '138807', 'ro_name': 'SOUTHEND OIL AGENCY', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '26753', 'customer_name': 'Chandrima Besra', 'phone_number': '9761139774', 'bill_number': '535481', 'fuel_grade': 'XP100', 'amount': '681.00'},
        {'group_no': 12, 'group_code': 'G12', 'group_name': 'Group 12', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '138624', 'ro_name': 'DIAMOND SERVICE', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '23847', 'customer_name': 'Ayaan Choudhury', 'phone_number': '8945839970', 'bill_number': '331702', 'fuel_grade': 'XP95', 'amount': '544.00'},
        {'group_no': 12, 'group_code': 'G12', 'group_name': 'Group 12', 'group_type': 'Pure', 'sales_area': 'Kolkata South RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '240739', 'ro_name': 'G.Q.MONDAL SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '7036', 'customer_name': 'Priyanka Dutta', 'phone_number': '9427516972', 'bill_number': '546568', 'fuel_grade': 'XP95', 'amount': '926.83'},
        {'group_no': 13, 'group_code': 'G13', 'group_name': 'Group 13', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '138842', 'ro_name': 'SARVOTTAM SERVICE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '17813', 'customer_name': 'Aditi Chandrani', 'phone_number': '9844900011', 'bill_number': '647206', 'fuel_grade': 'MS', 'amount': '697.00'},
        {'group_no': 13, 'group_code': 'G13', 'group_name': 'Group 13', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '164774', 'ro_name': 'MADHABI SERVICE STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '30912', 'customer_name': 'Ruma Barat', 'phone_number': '9793887829', 'bill_number': '534165', 'fuel_grade': 'MS', 'amount': '532.00'},
        {'group_no': 13, 'group_code': 'G13', 'group_name': 'Group 13', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '190654', 'ro_name': 'PRASADPUR SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '8543', 'customer_name': 'Anupam Mukhopadhyay', 'phone_number': '8982648987', 'bill_number': '340068', 'fuel_grade': 'MS', 'amount': '529.00'},
        {'group_no': 14, 'group_code': 'G14', 'group_name': 'Group 14', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '234980', 'ro_name': 'ARJUN SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '12237', 'customer_name': 'Prasenjit Swarnakar', 'phone_number': '9838751908', 'bill_number': '321003', 'fuel_grade': 'MS', 'amount': '570.00'},
        {'group_no': 14, 'group_code': 'G14', 'group_name': 'Group 14', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '247189', 'ro_name': 'KRISHNA SATHI', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '31312', 'customer_name': 'Rukhsar Imam', 'phone_number': '9076337399', 'bill_number': '724749', 'fuel_grade': 'MS', 'amount': '680.00'},
        {'group_no': 14, 'group_code': 'G14', 'group_name': 'Group 14', 'group_type': 'Pure', 'sales_area': 'Garia RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '277345', 'ro_name': 'KANUNGO CARFILLS', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '27826', 'customer_name': 'Tanusree Bandyopadhyay', 'phone_number': '8989543441', 'bill_number': '546019', 'fuel_grade': 'XP100', 'amount': '745.00'},
        {'group_no': 15, 'group_code': 'G15', 'group_name': 'Group 15', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '137983', 'ro_name': 'BELIAGHATA SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '22544', 'customer_name': 'Pari Saha', 'phone_number': '9022575337', 'bill_number': '898173', 'fuel_grade': 'MS', 'amount': '600.00'},
        {'group_no': 15, 'group_code': 'G15', 'group_name': 'Group 15', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138019', 'ro_name': 'GOURIPUR SERVICE STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '26746', 'customer_name': 'Arkadev Gain', 'phone_number': '9885884606', 'bill_number': '682724', 'fuel_grade': 'MS', 'amount': '655.00'},
        {'group_no': 15, 'group_code': 'G15', 'group_name': 'Group 15', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '138854', 'ro_name': 'TRINATH SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '28931', 'customer_name': 'Akshat Bhardwaj', 'phone_number': '8936869956', 'bill_number': '587940', 'fuel_grade': 'MS', 'amount': '690.00'},
        {'group_no': 16, 'group_code': 'G16', 'group_name': 'Group 16', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '189016', 'ro_name': 'HAPPY SERVICE STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '10530', 'customer_name': 'Monali Paswan', 'phone_number': '9804590269', 'bill_number': '962116', 'fuel_grade': 'MS', 'amount': '502.00'},
        {'group_no': 16, 'group_code': 'G16', 'group_name': 'Group 16', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '189016', 'ro_name': 'HAPPY SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '20471', 'customer_name': 'Rudra Pal', 'phone_number': '8474570111', 'bill_number': '713122', 'fuel_grade': 'XP100', 'amount': '567.00'},
        {'group_no': 16, 'group_code': 'G16', 'group_name': 'Group 16', 'group_type': 'Pure', 'sales_area': 'Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '189016', 'ro_name': 'HAPPY SERVICE STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '29582', 'customer_name': 'Madhurima Dalui', 'phone_number': '9646336633', 'bill_number': '145947', 'fuel_grade': 'XP100', 'amount': '543.00'},
        {'group_no': 17, 'group_code': 'G17', 'group_name': 'Group 17', 'group_type': 'Pure', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '191100', 'ro_name': 'MANMATHA SERVICE CENTRE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '21911', 'customer_name': 'Hirak Mukherjee', 'phone_number': '7003432240', 'bill_number': '55566', 'fuel_grade': 'MS', 'amount': '500.00'},
        {'group_no': 17, 'group_code': 'G17', 'group_name': 'Group 17', 'group_type': 'Pure', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '191110', 'ro_name': 'UMA SERVICE STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '29869', 'customer_name': 'Gaurav Gairola', 'phone_number': '9663849684', 'bill_number': '443641', 'fuel_grade': 'MS', 'amount': '689.00'},
        {'group_no': 17, 'group_code': 'G17', 'group_name': 'Group 17', 'group_type': 'Pure', 'sales_area': 'Kalyani RSA', 'district': 'NADIA', 'ro_code': '215141', 'ro_name': 'JOY LOKENATH SERVICE STN.', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '19277', 'customer_name': 'Anaya Saha', 'phone_number': '8213066482', 'bill_number': '983529', 'fuel_grade': 'MS', 'amount': '522.00'},
        {'group_no': 18, 'group_code': 'G18', 'group_name': 'Group 18', 'group_type': 'Pure', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '151172', 'ro_name': 'MA DURGA FUEL STN', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '24434', 'customer_name': 'Madhurima Midya', 'phone_number': '9602078692', 'bill_number': '138810', 'fuel_grade': 'MS', 'amount': '502.00'},
        {'group_no': 18, 'group_code': 'G18', 'group_name': 'Group 18', 'group_type': 'Pure', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '151172', 'ro_name': 'MA DURGA FUEL STN', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '11513', 'customer_name': 'Tirthankar Das', 'phone_number': '8986424093', 'bill_number': '583250', 'fuel_grade': 'XP100', 'amount': '529.00'},
        {'group_no': 18, 'group_code': 'G18', 'group_name': 'Group 18', 'group_type': 'Pure', 'sales_area': 'Krishnanagar RSA', 'district': 'NADIA', 'ro_code': '191090', 'ro_name': 'SHYAMALI FUELS', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '1397', 'customer_name': 'Raja Mondal', 'phone_number': '8927016879', 'bill_number': '416532', 'fuel_grade': 'MS', 'amount': '800.00'},
        {'group_no': 19, 'group_code': 'G19', 'group_name': 'Group 19', 'group_type': 'Mixed', 'sales_area': 'Garia RSA / Barasat RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '338777', 'ro_name': 'SOUTHERN FUEL SERVICE', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '30181', 'customer_name': 'Kartikeya Kanda', 'phone_number': '9740525796', 'bill_number': '774842', 'fuel_grade': 'MS', 'amount': '632.00'},
        {'group_no': 19, 'group_code': 'G19', 'group_name': 'Group 19', 'group_type': 'Mixed', 'sales_area': 'Garia RSA / Barasat RSA', 'district': 'NORTH 24 PARGANAS', 'ro_code': '219257', 'ro_name': 'MAYA FUELS & SERVICES COMPANY', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '16765', 'customer_name': 'Dhruv Awasthi', 'phone_number': '8235263166', 'bill_number': '103075', 'fuel_grade': 'XP100', 'amount': '538.00'},
        {'group_no': 19, 'group_code': 'G19', 'group_name': 'Group 19', 'group_type': 'Mixed', 'sales_area': 'Garia RSA / Barasat RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '338777', 'ro_name': 'SOUTHERN FUEL SERVICE', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '7482', 'customer_name': 'Amitava Pal', 'phone_number': '8164374776', 'bill_number': '222530', 'fuel_grade': 'MS', 'amount': '944.18'},
        {'group_no': 20, 'group_code': 'G20', 'group_name': 'Group 20', 'group_type': 'Mixed', 'sales_area': 'Kolkata New Town RSA / Kolkata-North RSA / 24 Parganas(S) RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '385566', 'ro_name': 'ADHOC MATRI MONDIR FUEL STATION', 'rank_in_group': 1, 'selection_status': 'FINAL WINNER (1 of 20)', 'entry_id': '30301', 'customer_name': 'Debolina Basu Nandi', 'phone_number': '9150500390', 'bill_number': '232039', 'fuel_grade': 'XP100', 'amount': '658.00'},
        {'group_no': 20, 'group_code': 'G20', 'group_name': 'Group 20', 'group_type': 'Mixed', 'sales_area': 'Kolkata New Town RSA / Kolkata-North RSA / 24 Parganas(S) RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '385566', 'ro_name': 'ADHOC MATRI MONDIR FUEL STATION', 'rank_in_group': 2, 'selection_status': 'Backup Candidate #1 (2 of 3)', 'entry_id': '21774', 'customer_name': 'Prasanta Chatterjee', 'phone_number': '9830708432', 'bill_number': '304048', 'fuel_grade': 'MS', 'amount': '3,840.96'},
        {'group_no': 20, 'group_code': 'G20', 'group_name': 'Group 20', 'group_type': 'Mixed', 'sales_area': 'Kolkata New Town RSA / Kolkata-North RSA / 24 Parganas(S) RSA', 'district': 'SOUTH 24 PARGANAS', 'ro_code': '385566', 'ro_name': 'ADHOC MATRI MONDIR FUEL STATION', 'rank_in_group': 3, 'selection_status': 'Backup Candidate #2 (3 of 3)', 'entry_id': '29103', 'customer_name': 'Kakoli De-Sarkar', 'phone_number': '9495881919', 'bill_number': '169743', 'fuel_grade': 'XP100', 'amount': '571.00'},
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

            balloon_bursts = 3 if step_no == 1 else 2
            for _ in range(balloon_bursts):
                st.balloons()
            st.markdown(
                f'<div class="dark-box winner-card-anim" style="max-width:860px;margin:10px auto 18px auto;">'
                f'<div class="dark-box-header">'
                f'<div style="font-size:30px;font-weight:700;color:#ffffff;margin:0;">{w["customer_name"]}</div>'
                f'<span class="dark-pill" style="font-size:15px;">{ord_txt} Winner — {w["group_name"]}</span>'
                f'</div>'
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