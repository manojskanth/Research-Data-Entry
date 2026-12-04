import streamlit as st
import datetime
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseUpload
import io
import json
import base64
import os
import html
import pandas as pd
from docx import Document
from docx.shared import Pt

# --- 1. CORE SYSTEM CONFIGURATION ---
MASTER_SHEET_ID = st.secrets["MASTER_SHEET_ID"]

RESEARCH_EVENTS_FOLDER_ID = "1UZxcyKw3RgmjyNV7eyIgwhzOkovB5fhF"
CAMPUS_ACTIVITIES_FOLDER_ID = "1EvUOvAqGD_aLCcCiuD3rHU0ra-ZZiKnS"
COMMITTEE_FOLDER_ID = "1pzrbGsViKtzsQYBPt-p9ZqQ5WXbzdHcW"

DEPARTMENTS = [
    "English & Languages", 
    "Social Sciences & Humanities", 
    "Sciences", 
    "Management", 
    "Commerce", 
    "IQAC", 
    "Research & Innovation", 
    "Physical Education"
]
COMMITTEES_CELLS_CLUBS = [
    "Alumni", "Anti-Ragging", "Disciplinary", "Equal Opportunity", 
    "Grievance Redressal", "Internal Complaints", "Scholarship", 
    "Library", "Placement", "Public Relations", "Women Empowerment", 
    "Student Activity Clubs", "IIC"
]
ACADEMIC_YEARS = ["2024-25", "2025-26", "2026-27", "2027-28", "2028-29", "2029-30"]
MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"]

DEPT_SORT_ORDER = {dept: index for index, dept in enumerate(DEPARTMENTS)}

# Dedicated Formal / Muted Academic Colors (Distinct Commerce vs. Management)
UNIT_COLORS = {
    # Departments
    "English & Languages":          {"bg": "#F3E8FF", "text": "#4C1D95", "border": "#6D28D9"},
    "Social Sciences & Humanities": {"bg": "#FFEDD5", "text": "#7C2D12", "border": "#C2410C"},
    "Sciences":                     {"bg": "#DCFCE7", "text": "#14532D", "border": "#15803D"},
    "Management":                   {"bg": "#E0E7FF", "text": "#1E3A8A", "border": "#3730A3"},
    "Commerce":                     {"bg": "#FEF3C7", "text": "#78350F", "border": "#B45309"},
    "IQAC":                         {"bg": "#FCE7F3", "text": "#831843", "border": "#BE185D"},
    "Research & Innovation":        {"bg": "#CCFBF1", "text": "#134E4A", "border": "#0F766E"},
    "Physical Education":           {"bg": "#FEE2E2", "text": "#7F1D1D", "border": "#B91C1C"},

    # Committees / Cells / Clubs
    "Alumni":                       {"bg": "#EDE9FE", "text": "#5B21B6", "border": "#7C3AED"},
    "Anti-Ragging":                 {"bg": "#FEE2E2", "text": "#7F1D1D", "border": "#B91C1C"},
    "Disciplinary":                 {"bg": "#E2E8F0", "text": "#1E293B", "border": "#475569"},
    "Equal Opportunity":            {"bg": "#CCFBF1", "text": "#134E4A", "border": "#0F766E"},
    "Grievance Redressal":          {"bg": "#FEF9C3", "text": "#713F12", "border": "#A16207"},
    "Internal Complaints":          {"bg": "#FFE4E6", "text": "#881337", "border": "#BE123C"},
    "Scholarship":                  {"bg": "#D1FAE5", "text": "#064E3B", "border": "#047857"},
    "Library":                      {"bg": "#F1F5F9", "text": "#0F172A", "border": "#334155"},
    "Placement":                    {"bg": "#DBEAFE", "text": "#172554", "border": "#1E40AF"},
    "Public Relations":             {"bg": "#F5D0FE", "text": "#701A75", "border": "#A21CAF"},
    "Women Empowerment":            {"bg": "#FCE7F3", "text": "#9D174D", "border": "#DB2777"},
    "Student Activity Clubs":       {"bg": "#E0F7FA", "text": "#164E63", "border": "#0E7490"},
    "IIC":                          {"bg": "#E8EAF6", "text": "#1A237E", "border": "#283593"},
}

CATEGORY_COLORS = {
    "📖 FULL BOOK": "#78350F",
    "Full Book": "#78350F",
    "Scopus": "#9A3412",
    "Web of Science": "#1E3A8A",
    "SCIE": "#14532D",
    "ABDC": "#4C1D95",
    "UGC Care Listed": "#881337",
    "PubMed": "#115E59",
    "DOAJ": "#3730A3",
    "Embase": "#0F766E",
    "Peer Reviewed": "#334155",
    "Book Chapter": "#5B21B6",
    "Paper Presentation": "#1D4ED8",
    "FDP": "#047857",
    "Workshop": "#B45309"
}

DEPARTMENT_FOLDERS = {
    "Commerce": "1HMBoNkhksNpaitlBaGfq3JeoHsb_jmo-",
    "English & Languages": "14Nhs3qve5vDBbIT6GmzaRue51hvTzAOG",
    "IQAC": "19XsVcpJZRMyS0YlQ0RpShUfpUoCzeJb-",
    "Management": "1VG3xY_SmhqmQ9BvSh6KvDXOptO3kHhsj",
    "Physical Education": "1DA71KvpfSrltvv5io7gaeVN0v8CAix1w",
    "Research & Innovation": "1mRwg3vXDIZkTEkxBVDkJ-ruOsCsYsYnY",
    "Sciences": "1u_KRBhdZhcWQ55CyVI0v042bIpC5FQfs",
    "Social Sciences & Humanities": "1m0xEcv-WKQr8CWfHlZ5AuCWIFXAm1H5g"
}

FACULTY_DIRECTORY = {
    "saikiran@stmaryscollege.in": {"name": "Dr. Saikiran", "secret_key": "saikiran_pass"},
    "sangeetha@stmaryscollege.in": {"name": "Dr. Sangeetha", "secret_key": "sangeetha_pass"},
    "aditijuyal@stmaryscollege.in": {"name": "Ms. Aditi Juyal", "secret_key": "aditijuyal_pass"},
    "maithry@stmaryscollege.in": {"name": "Dr. Maithry Shinde", "secret_key": "maithry_pass"},
    "soumya@stmaryscollege.in": {"name": "Dr. Soumya K", "secret_key": "soumya_pass"},
    "rajita@stmaryscollege.in": {"name": "Dr. Rajita Anand Singh", "secret_key": "rajita_pass"},
    "manojkanth@stmaryscollege.in": {"name": "Dr. Manoj Kanth", "secret_key": "manojkanth_pass"},
    "swathi@stmaryscollege.in": {"name": "Dr. Swathi", "secret_key": "swathi_pass"},
    "padmaleela@stmaryscollege.in": {"name": "Dr. Padmaleela", "secret_key": "padmaleela_pass"},
    "sowjanya@stmaryscollege.in": {"name": "Ms. D. Sowjanya", "secret_key": "sowjanya_pass"},
    "sandhyarani@stmaryscollege.in": {"name": "Ms. A. Sandhya Rani", "secret_key": "sandhyarani_pass"},
    "ragasudha@stmaryscollege.in": {"name": "Ms. Raga Sudha Jonnada", "secret_key": "ragasudha_pass"},
    "rajyalakshmi@stmaryscollege.in": {"name": "Ms. Rajyalakshmi", "secret_key": "rajyalakshmi_pass"},
    "mahanta@stmaryscollege.in": {"name": "Ms. Mahanta Chauhan", "secret_key": "mahanta_pass"},
    "sharol@stmaryscollege.in": {"name": "Dr. Sharol Sebastian", "secret_key": "sharol_pass"},
    "govindaraju@stmaryscollege.in": {"name": "Dr. Govindaraju", "secret_key": "govind_pass"},
    "deepthipriya@stmaryscollege.in": {"name": "Dr. Deepthi Priya", "secret_key": "deepthipriya_pass"},
    "satabdi@stmaryscollege.in": {"name": "Dr. Satabdi Roy", "secret_key": "satabdi_pass"},
    "shima@stmaryscollege.in": {"name": "Ms. Shima A.N", "secret_key": "shima_pass"},
    "anuvictor@stmaryscollege.in": {"name": "Ms. Anu Victor", "secret_key": "anuvictor_pass"},
    "sadbhavana@stmaryscollege.in": {"name": "Ms. Sadbhavana Sharat", "secret_key": "sadbhavana_pass"},
    "sriveda@stmaryscollege.in": {"name": "Ms. Sriveda Baswapoor", "secret_key": "sriveda_pass"},
    "rameshk@stmaryscollege.in": {"name": "Dr. Ramesh Kumar", "secret_key": "rameshk_pass"},
    "shivakumar@stmaryscollege.in": {"name": "Mr. Shiva Kumar Reddy", "secret_key": "shivakumar_pass"},
    "anamika@stmaryscollege.in": {"name": "Dr. Anamika Sukul", "secret_key": "anamika_pass"},
    "arunjose@stmaryscollege.in": {"name": "Mr. Arun B Jose", "secret_key": "arunjose_pass"},
    "elisheba@stmaryscollege.in": {"name": "Ms. P. Elisheba", "secret_key": "elisheba_pass"},
    "debanjalee@stmaryscollege.in": {"name": "Dr. Debanjalee Bose", "secret_key": "debanjalee_pass"},
    "kirtibdnr@stmaryscollege.in": {"name": "Dr. Kirti", "secret_key": "kirti_pass"},
    "shikhasharma@stmaryscollege.in": {"name": "Dr. Shikha Sharma", "secret_key": "shikha_pass"},
    "himani@stmaryscollege.in": {"name": "Dr. Himani", "secret_key": "himani_pass"},
    "roy@stmaryscollege.in": {"name": "Mr. MSS Roy", "secret_key": "roy_pass"},
    "phebi@stmaryscollege.in": {"name": "Ms. Phebi", "secret_key": "phebi_pass"},
    "vigneshwari@stmaryscollege.in": {"name": "Dr. Vigneshwari", "secret_key": "vigneshwari_pass"},
    "nagarjuna@stmaryscollege.in": {"name": "Dr. Nagarjuna", "secret_key": "nagarjuna_pass"},
    "pavitrambika@stmaryscollege.in": {"name": "Dr. Pavitrambika", "secret_key": "pavitrambika_pass"},
    "anuradhaemani@stmaryscollege.in": {"name": "Dr. Anuradha", "secret_key": "anuradha_pass"},
    "kanthi@stmaryscollege.in": {"name": "Dr. Kanthi Sree", "secret_key": "kanthi_pass"},
    "timee@stmaryscollege.in": {"name": "Dr. Timee Ronra Shimray", "secret_key": "timee_pass"},
    "ismail@stmaryscollege.in": {"name": "Mr. Ismail C", "secret_key": "ismail_pass"},
    "aksharasingh@stmaryscollege.in": {"name": "Dr. Akshara Singh", "secret_key": "akshara_pass"},
    "vasantharao@stmaryscollege.in": {"name": "Mr. Vasantha Rao B", "secret_key": "vasantharao_pass"},
    "gisageorge@stmaryscollege.in": {"name": "Ms. Gisa George", "secret_key": "gisageorge_pass"},
    "research@stmaryscollege.in": {"name": "Research Admin", "secret_key": "research_pass"},
    "iqac@stmaryscollege.in": {"name": "Head, IQAC", "secret_key": "iqac_pass"},
    "harini@stmaryscollege.in": {"name": "Ms. Harini", "secret_key": "harini_pass"},
    "jayalakshmi@stmaryscollege.in": {"name": "Ms. Jayalakshmi D", "secret_key": "jayalakshmi_pass"},
    "rupini@stmaryscollege.in": {"name": "Ms. B. Rupini", "secret_key": "rupini_pass"},
    "manali@stmaryscollege.in": {"name": "Ms. Manali Manoj Manwadkar", "secret_key": "manali_pass"},
    "kusuma@stmaryscollege.in": {"name": "Dr. Kusuma C", "secret_key": "kusuma_pass"},
    "bikshapathi@stmaryscollege.in": {"name": "Mr. Bikshapathi M", "secret_key": "bikshapathi_pass"},
    "vijaybhaskar@stmaryscollege.in": {"name": "Mr. Vijay Bhaskar Reddy", "secret_key": "vijaybhaskar_pass"},
    "poojasharma@stmaryscollege.in": {"name": "Ms. Pooja Sharma", "secret_key": "poojasharma_pass"},
    "kavithathakur@stmaryscollege.in": {"name": "Dr. Kavitha Thakur", "secret_key": "kavithathakur_pass"},
    "priyamishra@stmaryscollege.in": {"name": "Dr. Priya Mishra", "secret_key": "priyamishra_pass"},
    "deepa@stmaryscollege.in": {"name": "Ms. Deepa Agraval", "secret_key": "deepaagraval_pass"},
    "nsrinath@stmaryscollege.in": {"name": "Dr. Srinath Naganathan", "secret_key": "nsrinath_pass"},
    "chrislenina@stmaryscollege.in": {"name": "Dr. Chris Lenina", "secret_key": "chrislenina_pass"},
    "ksirisha@stmaryscollege.in": {"name": "Ms. Sirisha K", "secret_key": "sirishak_pass"},
    "sciences@stmaryscollege.in": {"name": "Department of Sciences", "secret_key": "sciences_pass"},
    "languages@stmaryscollege.in": {"name": "Department of English & Languages", "secret_key": "languages_pass"},
    "businessmanagement@stmaryscollege.in": {"name": "Department of Management", "secret_key": "businessmanagement_pass"},
    "commerce@stmaryscollege.in": {"name": "Department of Commerce", "secret_key": "commerce_pass"},
    "socialsciences@stmaryscollege.in": {"name": "Department of Social Sciences & Humanities", "secret_key": "socialsciences_pass"}
}

# --- 2. GLOBAL FORMAL THEME & CSS STYLING ---
# Tabs: 22px | "Welcome back, name" & Dropdown Titles / Headers: 18px | Remaining Text: 16px
def inject_formal_css():
    st.markdown("""
    <style>
        /* Base Remaining Text: 16px */
        html, body, .stApp, .main, .block-container,
        [data-testid="stAppViewContainer"], [data-testid="stMarkdownContainer"],
        .stMarkdown, .stMarkdown p, .stMarkdown li, .stMarkdown span, .stMarkdown div,
        .stTextInput input,
        .stSelectbox div[data-baseweb="select"] > div,
        .stTextArea textarea,
        .stDateInput input,
        .stRadio div[role="radiogroup"] label,
        .stCheckbox label, .stCheckbox span,
        .stFileUploader label, .stFileUploader section, .stFileUploader small,
        .stButton button, [data-testid="stFormSubmitButton"] button,
        [data-testid="stMetricLabel"], [data-testid="stMetricValue"],
        [data-testid="stCaptionContainer"], [data-testid="stAlert"] p, [data-testid="stAlert"] div {
            font-size: 16px !important;
        }

        /* Dropdown Titles / Field Labels: 18px */
        .stSelectbox label, .stSelectbox label *,
        .stTextInput label, .stTextInput label *,
        .stTextArea label, .stTextArea label *,
        .stDateInput label, .stDateInput label *,
        .stRadio > label, .stRadio > label * {
            font-size: 18px !important;
            font-weight: 600 !important;
            color: #0F172A !important;
        }

        /* Section Headers: 18px */
        h1, h2, h3, h4,
        .section-title-18, .section-title-18 * {
            font-size: 18px !important;
            font-weight: 700 !important;
            color: #0F172A;
        }

        /* Welcome Back Greeting: 18px */
        .welcome-banner-18, .welcome-banner-18 * {
            font-size: 18px !important;
            font-weight: 700 !important;
            color: #1E3A8A !important;
        }

        .stApp {
            background-color: #F4F6F9;
            color: #1E293B;
        }
        
        /* All 5 Navigation Tabs: 22px */
        button[data-baseweb="tab"],
        .stTabs [data-baseweb="tab"],
        .stTabs [data-baseweb="tab"] *,
        [data-testid="stTab"] * {
            font-size: 22px !important;
            font-weight: 600 !important;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 8px;
            background-color: #E2E8F0;
            padding: 8px 10px;
            border-radius: 10px;
            border: 1px solid #CBD5E1;
        }
        .stTabs [data-baseweb="tab"] {
            height: 54px;
            background-color: #F8FAFC;
            border-radius: 7px;
            color: #334155;
            padding: 0 20px;
            border: 1px solid #CBD5E1;
            transition: all 0.2s ease;
        }
        .stTabs [data-baseweb="tab"]:hover {
            background-color: #EFF6FF;
            color: #1E3A8A;
            border-color: #93C5FD;
        }
        .stTabs [aria-selected="true"] {
            background: linear-gradient(135deg, #1E3A8A 0%, #2B4C7E 100%) !important;
            color: #FFFFFF !important;
            border-color: #1E3A8A !important;
            box-shadow: 0 3px 8px rgba(30, 58, 138, 0.2);
        }
        .stTabs [aria-selected="true"] * {
            color: #FFFFFF !important;
        }

        /* Metric Cards */
        [data-testid="stMetric"] {
            background-color: #FFFFFF;
            border: 1px solid #E2E8F0;
            border-left: 5px solid #1E3A8A;
            padding: 15px 18px;
            border-radius: 8px;
            box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
        }

        /* Form Containers */
        [data-testid="stForm"] {
            background-color: #FFFFFF;
            padding: 24px;
            border-radius: 10px;
            border: 1px solid #CBD5E1;
            box-shadow: 0 4px 12px rgba(15, 23, 42, 0.04);
        }

        /* Primary Buttons */
        .stButton > button[kind="primary"], [data-testid="stFormSubmitButton"] > button {
            background: linear-gradient(135deg, #1E3A8A 0%, #1D4ED8 100%);
            color: #FFFFFF;
            border: none;
            border-radius: 6px;
            font-weight: 600;
            padding: 0.5rem 1.2rem;
            box-shadow: 0 2px 5px rgba(30, 58, 138, 0.2);
        }
        .stButton > button[kind="primary"]:hover, [data-testid="stFormSubmitButton"] > button:hover {
            background: linear-gradient(135deg, #172554 0%, #1E40AF 100%);
        }
    </style>
    """, unsafe_allow_html=True)

def render_footer():
    st.markdown("---")
    st.markdown("""
    <div style='text-align: center; padding: 12px 0; font-size: 16px; font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;'>
        <div style='color: #3F6212; font-weight: 600; font-size: 16px; margin-bottom: 4px;'>
            Developed by Research Committee @ St. Mary's College
        </div>
        <div style='color: #475569; font-size: 16px;'>
            For technical support reach out to <a href='mailto:research@stmaryscollege.in' style='color: #1E3A8A; font-weight: 600; text-decoration: none; font-size: 16px;'>research@stmaryscollege.in</a>
        </div>
    </div>
    """, unsafe_allow_html=True)

# --- 3. GOOGLE SERVICE INTEGRATION HANDSHAKE ---
def get_google_credentials():
    try:
        if "gcp_service_account" in st.secrets:
            info = dict(st.secrets["gcp_service_account"])
        elif "GCP_COMPLETE_B64" in st.secrets:
            raw_secret = str(st.secrets["GCP_COMPLETE_B64"]).strip()
            if raw_secret.startswith("{") and raw_secret.endswith("}"):
                info = json.loads(raw_secret)
            else:
                padded_b64 = raw_secret + "=" * (-len(raw_secret) % 4)
                decoded_bytes = base64.b64decode(padded_b64)
                info = json.loads(decoded_bytes.decode('utf-8', errors='ignore'))
        else:
            st.error("Credentials configuration missing in Streamlit Secrets.")
            st.stop()

        return service_account.Credentials.from_service_account_info(
            info, 
            scopes=["https://www.googleapis.com/auth/spreadsheets", "https://www.googleapis.com/auth/drive"]
        )
    except Exception as e:
        st.error(f"Ecosystem Verification Error: {str(e)}")
        st.stop()

def get_or_create_drive_folder(folder_name, parent_folder_id, creds):
    try:
        drive_service = build('drive', 'v3', credentials=creds)
        query = (
            f"name = '{folder_name}' and "
            f"'{parent_folder_id}' in parents and "
            f"mimeType = 'application/vnd.google-apps.folder' and "
            f"trashed = false"
        )
        results = drive_service.files().list(
            q=query, fields="files(id, name)", 
            supportsAllDrives=True, includeItemsFromAllDrives=True
        ).execute()
        
        files = results.get('files', [])
        if files:
            return files[0]['id']
            
        folder_metadata = {
            'name': folder_name,
            'mimeType': 'application/vnd.google-apps.folder',
            'parents': [parent_folder_id]
        }
        created_folder = drive_service.files().create(
            body=folder_metadata, fields='id', supportsAllDrives=True
        ).execute()
        
        try:
            drive_service.permissions().create(
                fileId=created_folder.get('id'), 
                body={'type': 'anyone', 'role': 'reader'}, 
                supportsAllDrives=True
            ).execute()
        except Exception:
            pass
            
        return created_folder.get('id')
    except Exception as e:
        st.warning(f"Drive folder setup fallback: {e}")
        return parent_folder_id

def upload_file_to_drive(file_bytes, file_name, mime_type, parent_ids, creds):
    try:
        drive_service = build('drive', 'v3', credentials=creds)
        links = []
        for p_id in parent_ids:
            file_metadata = {'name': file_name, 'parents': [p_id]}
            media = MediaIoBaseUpload(io.BytesIO(file_bytes), mimetype=mime_type, resumable=True)
            uploaded = drive_service.files().create(body=file_metadata, media_body=media, fields='id, webViewLink, webContentLink', supportsAllDrives=True).execute()
            try:
                drive_service.permissions().create(fileId=uploaded.get('id'), body={'type': 'anyone', 'role': 'reader'}, supportsAllDrives=True).execute()
            except:
                pass
            links.append(uploaded.get('webViewLink', ""))
        return links[0] if links else "Drive Error"
    except Exception as e:
        st.warning("Drive Sync Notification: Written cleanly to spreadsheet layout.")
        return "Pending Folder Permissions Link"

def append_and_sort_sheet_by_department(sheet_name, new_row, dept_column_index, creds):
    try:
        sheets_service = build('sheets', 'v4', credentials=creds)
        result = sheets_service.spreadsheets().values().get(spreadsheetId=MASTER_SHEET_ID, range=f"'{sheet_name}'!A1:N2000").execute()
        rows = result.get('values', [])
        
        if not rows:
            sheets_service.spreadsheets().values().update(
                spreadsheetId=MASTER_SHEET_ID, range=f"'{sheet_name}'!A1",
                valueInputOption="USER_ENTERED", body={"values": [new_row]}
            ).execute()
            return

        header, data_rows = rows[0], rows[1:]
        data_rows.append(new_row)
        
        if sheet_name in ["Research_Database", "Faculty_Achievements", "Student_Activities"]:
            data_rows.sort(key=lambda r: DEPT_SORT_ORDER.get(r[dept_column_index], len(DEPARTMENTS)) if len(r) > dept_column_index else len(DEPARTMENTS))
        else:
            data_rows.sort(key=lambda r: r[dept_column_index] if len(r) > dept_column_index else "")
            
        sorted_matrix = [header] + data_rows
        
        sheets_service.spreadsheets().values().clear(spreadsheetId=MASTER_SHEET_ID, range=f"'{sheet_name}'!A1:N2000").execute()
        sheets_service.spreadsheets().values().update(
            spreadsheetId=MASTER_SHEET_ID, range=f"'{sheet_name}'!A1",
            valueInputOption="USER_ENTERED", body={"values": sorted_matrix}
        ).execute()
    except Exception as e:
        st.error(f"Sorting Error: {str(e)}")

def fetch_sheet_records(sheet_name, creds):
    try:
        sheets_service = build('sheets', 'v4', credentials=creds)
        res = sheets_service.spreadsheets().values().get(
            spreadsheetId=MASTER_SHEET_ID, 
            range=f"'{sheet_name}'!A1:Z2000"
        ).execute()
        rows = res.get('values', [])
        if not rows or len(rows) < 2:
            return pd.DataFrame()
        
        headers = rows[0]
        max_cols = len(headers)
        data = [r + [""] * (max_cols - len(r)) if len(r) < max_cols else r[:max_cols] for r in rows[1:]]
        df = pd.DataFrame(data, columns=headers)
        
        def extract_row_datetime(row):
            for val in row:
                try:
                    dt = pd.to_datetime(str(val), errors='raise')
                    if pd.notnull(dt) and dt.year >= 2024:
                        return dt
                except Exception:
                    pass
            return pd.Timestamp.min

        try:
            df['__parsed_ts'] = df.apply(extract_row_datetime, axis=1)
            df = df.sort_values(by='__parsed_ts', ascending=False, na_position='last').drop(columns=['__parsed_ts'])
        except Exception:
            df = df.iloc[::-1].reset_index(drop=True)
            
        return df.reset_index(drop=True)
    except Exception:
        return pd.DataFrame()

def highlight_units_in_dataframe(df):
    """Applies dedicated colors per row based on Department or Committee/Cell/Club column."""
    unit_col = None
    for col in df.columns:
        col_low = str(col).strip().lower()
        if any(k in col_low for k in ["department", "committee", "cell", "club", "focus", "unit"]):
            unit_col = col
            break

    def style_row(row):
        val = str(row[unit_col]).strip() if unit_col else ""
        matched_style = UNIT_COLORS.get(val)
        if not matched_style and val:
            for unit_name, palette in UNIT_COLORS.items():
                if unit_name.lower() in val.lower():
                    matched_style = palette
                    break
        if matched_style:
            css = f"background-color: {matched_style['bg']}; color: {matched_style['text']}; font-weight: 500; font-size: 16px;"
            return [css] * len(row)
        return ["font-size: 16px;"] * len(row)

    return df.style.apply(style_row, axis=1)

# --- 4. THE WORD DOCUMENT NARRATIVE COMPILER ENGINE ---
def build_monthly_word_document(name_focus, active_month, active_year, creds):
    doc = Document()
    doc.styles['Normal'].font.name = 'Times New Roman'
    doc.styles['Normal'].font.size = Pt(12)
    
    title_p = doc.add_paragraph()
    title_p.add_run(f"Monthly Achievements Summary Report: {active_month}, {active_year}\n").bold = True
    title_p.runs[0].font.size = Pt(14)
    
    scope_p = doc.add_paragraph()
    
    sheets_service = build('sheets', 'v4', credentials=creds)
    month_map = {"jan": "january", "feb": "february", "mar": "march", "apr": "april", "may": "may", "jun": "june", "jul": "july", "aug": "august", "sep": "september", "oct": "october", "nov": "november", "dec": "december"}
    target_month_clean = str(active_month).strip().lower()

    if name_focus == "Committees / Cells / Clubs":
        scope_p.add_run("COMMITTEES / CELLS / CLUBS MASTER DOSSIER\n").bold = True
        scope_p.runs[0].font.size = Pt(13)
        
        doc.add_paragraph().add_run("I. Consolidated Committee Activity Logs & Event Narratives").bold = True
        doc.add_paragraph().add_run("Chronological record of organized events, initiatives, and execution statements across all campus cells.").font.italic = True
        
        try:
            res = sheets_service.spreadsheets().values().get(spreadsheetId=MASTER_SHEET_ID, range="'Committees_Cells_Clubs'!A1:F1000").execute()
            rows = res.get('values', [])
        except:
            rows = []
            
        has_data = False
        if len(rows) > 1:
            for row in rows[1:]:
                if len(row) >= 5:
                    row_comm, row_faculty, row_month, row_year, row_narrative = row[0], row[1], row[2], row[3], row[4]
                    normalized_row_month = str(row_month).strip().lower()
                    
                    month_match = (target_month_clean == normalized_row_month) or \
                                  (target_month_clean[:3] in normalized_row_month) or \
                                  (normalized_row_month in month_map and month_map[normalized_row_month] == target_month_clean)
                    
                    if month_match and str(row_year).strip() == str(active_year).strip():
                        p = doc.add_paragraph(style='List Bullet')
                        p.add_run(f"[{row_comm}] ").bold = True
                        p.add_run(f"{row_narrative} (In-charge: {row_faculty})")
                        has_data = True
                        
        if not has_data:
            doc.add_paragraph().add_run("\t- Nil -")
            
        doc_stream = io.BytesIO()
        doc.save(doc_stream)
        return doc_stream.getvalue()

    scope_p.add_run(f"DEPARTMENT OF {name_focus.upper()}\n").bold = True
    scope_p.runs[0].font.size = Pt(13)
    
    sections = [
        {"title": "I. Research Publications & Paper Presentations", "sheet": "Research_Database", "filter": ["Paper Publication", "Book Chapter", "Full Book", "Paper Presentation"], "desc": "Include journal articles, book chapters, full books, or papers presented at conferences."},
        {"title": "II. Faculty Development Programs (FDPs) & Workshops", "sheet": "Research_Database", "filter": ["FDP", "Workshop"], "desc": "Include training programs attended or successfully completed."},
        {"title": "III. Professional Certifications & Training", "sheet": "Faculty_Achievements", "filter": ["Certification/Course"], "desc": "Include NPTEL courses, Innovation Ambassador training, or other professional certifications."},
        {"title": "IV. Resource Person Roles & Invited Lectures", "sheet": "Faculty_Achievements", "filter": ["Presentation/Resource Person"], "desc": "Include acting as a Judge, Guest Speaker, Keynote Facilitator, or Resource Person for academic colloquiums."},
        {"title": "V. Research Milestones (For Doctoral Scholars)", "sheet": "Faculty_Achievements", "filter": ["Doctoral Milestone"], "desc": "Include milestones such as Synopsis Seminars, Pre-Ph.D. exams, or Thesis submission."},
        {"title": "VI. Awards, Honors, & Recognitions", "sheet": "Faculty_Achievements", "filter": ["Award/Honor"], "desc": "Include any special awards, titles, or professional recognitions."},
        {"title": "VII. Departmental & Student Contribution", "sheet": "Student_Activities", "filter": ["Institutional Contribution"], "desc": "Include organized events, Institutional Social Responsibility (ISR) activities, or specialized student activities."}
    ]
    
    def pad_row(target_row, required_length=15):
        return target_row + [""] * (required_length - len(target_row))

    for sec in sections:
        doc.add_paragraph().add_run(sec["title"]).bold = True
        doc.add_paragraph().add_run(sec["desc"]).font.italic = True
        
        try:
            res = sheets_service.spreadsheets().values().get(spreadsheetId=MASTER_SHEET_ID, range=f"'{sec['sheet']}'!A1:N1000").execute()
            rows = res.get('values', [])
        except: 
            rows = []
            
        has_data = False
        if len(rows) > 1:
            for row in rows[1:]:
                if len(row) >= 2:
                    padded = pad_row(row, required_length=15)
                    
                    if sec["sheet"] == "Research_Database":
                        row_faculty, row_dept, row_cat, row_month = padded[0], padded[1], padded[2], padded[13]
                    elif sec["sheet"] == "Faculty_Achievements":
                        row_faculty, row_dept, row_cat, row_month = padded[1], padded[2], padded[4], padded[2]
                    elif sec["sheet"] == "Student_Activities":
                        row_faculty, row_dept, row_cat, row_month = padded[1], padded[2], padded[4], padded[2]
                    else:
                        row_faculty, row_dept, row_cat, row_month = padded[1], padded[0], padded[4], padded[2]
                    
                    normalized_row_month = str(row_month).strip().lower()
                    
                    month_match = (target_month_clean == normalized_row_month) or \
                                  (target_month_clean[:3] in normalized_row_month) or \
                                  (normalized_row_month in month_map and month_map[normalized_row_month] == target_month_clean)
                    
                    if str(row_dept).strip().lower() == str(name_focus).strip().lower() and month_match and \
                       any(str(row_cat).strip().lower() == str(f).strip().lower() for f in sec["filter"]):
                        
                        p = doc.add_paragraph(style='List Bullet')
                        if sec["sheet"] == "Research_Database":
                            f_name, f_dept, f_cat, j_type, title_text, pub_url, pub_name, pub_scope, conf_scope, org_body, isbn_issn, duration_dates = \
                                padded[0], padded[1], padded[2], padded[3], padded[4], padded[7], padded[8], padded[9], padded[10], padded[11], padded[12], padded[6]
                            
                            if f_cat in ["Paper Publication", "Book Chapter", "Full Book"]:
                                narr = f'{f_name} published a {f_cat} titled "{title_text}" in {pub_name}. Journal Type: {j_type}, ISSN/ISBN: [{isbn_issn}], Scope: {pub_scope}. URL: {pub_url}'
                            elif f_cat == "Paper Presentation":
                                narr = f'{f_name} presented a research paper titled "{title_text}" at the conference organized by {org_body or pub_name} ({duration_dates or "NA"}). Scope: {conf_scope}.'
                            else:
                                duration_text = f" from {duration_dates}" if duration_dates and duration_dates != "NA" else ""
                                scope_text = f"{conf_scope} " if conf_scope and conf_scope != "NA" else "Institutional "
                                narr = f'{f_name} attended a {scope_text}{f_cat} on "{title_text}"{duration_text}, organized by {org_body}.'
                        elif sec["sheet"] == "Faculty_Achievements":
                            f_name, f_subtype, f_narrative = padded[1], padded[4], padded[5]
                            narr = f'{f_narrative}'
                        else:
                            narr = padded[5]
                        
                        p.add_run(narr)
                        has_data = True
                        
        if not has_data:
            doc.add_paragraph().add_run("\t- Nil -")
        doc.add_paragraph()
        
    doc_stream = io.BytesIO()
    doc.save(doc_stream)
    return doc_stream.getvalue()

def styled_block(format_text, example_text):
    html_string = f"""<div style="background-color: #FFFFFF; padding: 16px; border-radius: 8px; box-shadow: 0 4px 12px rgba(0,0,0,0.04); border: 1px solid #CBD5E1; margin-bottom: 20px; font-size: 16px; font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif;"><div style="display: flex; align-items: flex-start; margin-bottom: 14px;"><div style="background-color: #E0E7FF; color: #1E3A8A; font-weight: 700; font-size: 16px; text-transform: uppercase; letter-spacing: 0.6px; padding: 4px 10px; border-radius: 4px; margin-right: 12px; min-width: 95px; text-align: center; border-left: 3px solid #1E3A8A;">Format</div><div style="color: #1E293B; font-size: 16px; line-height: 1.5; font-weight: 500;">{format_text}</div></div><div style="height: 1px; background-color: #E2E8F0; margin: 12px 0;"></div><div style="display: flex; align-items: flex-start;"><div style="background-color: #DCFCE7; color: #14532D; font-weight: 700; font-size: 16px; text-transform: uppercase; letter-spacing: 0.6px; padding: 4px 10px; border-radius: 4px; margin-right: 12px; min-width: 95px; text-align: center; border-left: 3px solid #15803D;">Example</div><div style="color: #334155; font-size: 16px; line-height: 1.5; font-style: italic; font-weight: 500;">{example_text}</div></div></div>"""
    st.markdown(html_string, unsafe_allow_html=True)

# --- 5. WEBSITE FRONT-PAGE & ACHIEVER CARDS ---
def render_scrolling_ticker(announcements):
    ticker_text = " &nbsp;&nbsp;&nbsp; ✦ &nbsp;&nbsp;&nbsp; ".join(announcements)
    ticker_html = f"""<div style="background: linear-gradient(90deg, #0F172A 0%, #1E3A8A 50%, #0F172A 100%); color: #F8FAFC; padding: 12px 16px; border-radius: 8px; margin-bottom: 24px; box-shadow: 0 3px 10px rgba(15, 23, 42, 0.12); border: 1px solid #334155; font-size: 16px; font-weight: 500;"><marquee behavior="scroll" direction="left" scrollamount="6">📢 <b>LATEST RESEARCH HIGHLIGHTS & INDEXED PUBLICATIONS:</b> &nbsp;&nbsp;&nbsp; {ticker_text}</marquee></div>"""
    st.markdown(ticker_html, unsafe_allow_html=True)

def render_publication_achiever_card(author, dept, title, journal, indexing, link_url):
    badge_bg = CATEGORY_COLORS.get(indexing, "#1E3A8A")
    unit_theme = UNIT_COLORS.get(dept, {"bg": "#F1F5F9", "text": "#334155", "border": "#94A3B8"})
    
    is_book = indexing == "📖 FULL BOOK"
    border_style = f"2px solid {unit_theme['border']}" if is_book else f"1px solid #CBD5E1; border-top: 4px solid {unit_theme['border']}"
    
    link_html = f"<a href='{link_url}' target='_blank' style='color:#1E3A8A; font-weight:600; text-decoration:none; font-size:16px;'>🔗 View Verification Document</a>" if link_url and link_url not in ["Pending Folder Permissions Link", "NA", ""] else "<span style='color:#94A3B8; font-size:16px;'>Document Archived</span>"

    card_html = f"""
    <div style="background-color: #FFFFFF; border-radius: 10px; padding: 18px; box-shadow: 0 3px 10px rgba(15, 23, 42, 0.05); border: {border_style}; margin-bottom: 20px; height: 100%; display: flex; flex-direction: column; justify-content: space-between; font-size: 16px;">
        <div>
            <div style="display:flex; justify-content:space-between; align-items:center; gap: 8px; margin-bottom:12px; flex-wrap: wrap;">
                <span style="background-color:{badge_bg}; color:#FFFFFF; font-size:16px; font-weight:700; padding:3px 9px; border-radius:4px;">{html.escape(str(indexing))}</span>
                <span style="background-color:{unit_theme['bg']}; color:{unit_theme['text']}; border: 1px solid {unit_theme['border']}; font-size:16px; font-weight:600; padding:3px 8px; border-radius:4px;">{html.escape(str(dept))}</span>
            </div>
            <div class="section-title-18" style="margin: 0 0 10px 0; color: #0F172A; line-height: 1.45;">{html.escape(str(title))}</div>
            <p style="margin: 0 0 6px 0; color: #334155; font-size: 16px; font-weight: 600;">✍️ {html.escape(str(author))}</p>
            <p style="margin: 0 0 10px 0; color: #64748B; font-size: 16px; font-style: italic;">📖 {html.escape(str(journal))}</p>
        </div>
        <div style="padding-top:10px; border-top:1px solid #F1F5F9; font-size:16px;">{link_html}</div>
    </div>
    """
    st.markdown(card_html, unsafe_allow_html=True)

# --- 6. STREAMLIT FRAMEWORK DESK ---
if "authenticated" not in st.session_state: st.session_state.authenticated = False
if "logged_email" not in st.session_state: st.session_state.logged_email = ""
if "admin_enabled" not in st.session_state: st.session_state.admin_enabled = True

st.set_page_config(page_title="St. Mary's Integrated Portal", page_icon="🏫", layout="wide")
inject_formal_css()

if not st.session_state.authenticated:
    _, img_col, _ = st.columns([2, 1, 2])
    with img_col:
        if os.path.exists("logo.png"):
            st.image("logo.png", use_container_width=True)
        else:
            st.markdown("<div class='section-title-18' style='text-align:center;'>🏫</div>", unsafe_allow_html=True)
        
    st.markdown("<div class='section-title-18' style='text-align: center; color: #1E3A8A; margin-top: 8px;'>St. Mary's Central Achievements Portal</div>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #475569; font-size: 16px; margin-bottom: 20px;'>Institutional Research, Faculty Milestones & Departmental Repository</p>", unsafe_allow_html=True)
    _, col_l2, _ = st.columns([1, 1.5, 1])
    with col_l2:
        st.markdown(
            "<p style='color: #1E3A8A; font-size: 16px; font-weight: 500; margin-bottom: 8px;'>"
            "For departmental entries, please sign in using your department's official email ID."
            "</p>",
            unsafe_allow_html=True
        )
        input_email = st.text_input("College Email Address").strip().lower()
        input_password = st.text_input("Password", type="password")
        if st.button("Sign In", type="primary", use_container_width=True):
            if input_email in FACULTY_DIRECTORY:
                if input_password == st.secrets.get(FACULTY_DIRECTORY[input_email]["secret_key"], "welcome@2026"):
                    st.session_state.authenticated, st.session_state.logged_email = True, input_email
                    st.rerun()
                else:
                    st.error("Invalid credentials entry.")
            else:
                st.error("Email address not authorized inside profile system.")
    render_footer()
    st.stop()

# --- HEADER WORKSPACE WITH LOGOUT TOOL ---
current_faculty_name = FACULTY_DIRECTORY[st.session_state.logged_email]["name"]
creds = get_google_credentials()

logo_col, header_col, logout_col = st.columns([1, 7, 1.5])
with logo_col:
    if os.path.exists("logo.png"):
        st.image("logo.png", width=65)
    else:
        st.markdown("<div class='section-title-18'>🏫</div>", unsafe_allow_html=True)
with header_col:
    st.markdown(f"<div class='welcome-banner-18' style='margin-bottom:2px;'>Welcome back, {html.escape(current_faculty_name)}</div><span style='color:#475569; font-size:16px;'>St. Mary's College • Research & IQAC Integrated Portal</span>", unsafe_allow_html=True)
with logout_col:
    if st.button("🚪 Log Out", type="secondary", use_container_width=True):
        st.session_state.authenticated = False
        st.session_state.logged_email = ""
        st.rerun()

st.markdown("<div style='margin-bottom: 12px;'></div>", unsafe_allow_html=True)

# --- EXTRACT DATA FROM ALL MASTER SHEETS ---
res_df = fetch_sheet_records("Research_Database", creds)
fac_df = fetch_sheet_records("Faculty_Achievements", creds)
stu_df = fetch_sheet_records("Student_Activities", creds)
comm_df = fetch_sheet_records("Committees_Cells_Clubs", creds)

# --- TAB NAVIGATION (5 TABS IN 22px) ---
tab_gallery, tab_submit, tab_explorer, tab_document, tab_admin = st.tabs([
    "🌐 Research Hall of Fame",
    "📝 Enter Research/Activities Data", 
    "📋 Master Database Explorer",
    "📊 Monthly Achievement Generator", 
    "🔒 Admin Control"
])

# --- TAB 1: RESEARCH HALL OF FAME ---
with tab_gallery:
    valid_publications = []
    if not res_df.empty and len(res_df) > 0:
        for _, r in res_df.iterrows():
            valid_publications.append(r)

    if valid_publications:
        ticker_items = []
        for row in valid_publications[:10]:
            f_auth = row.iloc[0] if len(row) > 0 else "Faculty"
            f_type = row.iloc[2] if len(row) > 2 else "Publication"
            f_idx = row.iloc[3] if len(row) > 3 else "Indexed"
            f_title = row.iloc[4] if len(row) > 4 else "Research Work"
            f_jour = row.iloc[8] if len(row) > 8 else "Publisher"
            tag = "🌟 FULL BOOK" if "full book" in str(f_type).lower() else f"[{f_idx}]"
            ticker_items.append(f"{f_auth} {tag}: '{f_title}' ({f_jour})")
        render_scrolling_ticker(ticker_items)
    else:
        render_scrolling_ticker([
            "Dr. Srinath Naganathan [Scopus]: 'Bioremediation Kinetics' in Environmental Science",
            "Dr. Manoj Kanth [ABDC]: 'Strategic Corporate Governance' in Journal of Financial Studies",
            "Dr. Rajita Anand Singh [UGC Care Listed]: 'Modern Commonwealth Fiction'"
        ])

    def get_impact_rank(row):
        pub_type = str(row.iloc[2]).strip().lower() if len(row) > 2 else ""
        indexing = str(row.iloc[3]).strip().lower() if len(row) > 3 else ""
        if "full book" in pub_type: return 1
        elif any(k in indexing for k in ["scopus", "web of science", "scie"]): return 2
        elif any(k in indexing for k in ["abdc", "pubmed", "doaj", "embase"]): return 3
        elif "ugc care" in indexing: return 4
        elif "book chapter" in pub_type or "proceeding" in indexing: return 5
        elif "peer reviewed" in indexing: return 6
        return 99

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("🔬 Total Research Logged", len(res_df) if not res_df.empty else 0)
    m2.metric("🏆 Faculty Milestones", len(fac_df) if not fac_df.empty else 0)
    m3.metric("👥 Department Initiatives", len(stu_df) if not stu_df.empty else 0)
    m4.metric("🏛️ Committee Activities", len(comm_df) if not comm_df.empty else 0)

    st.markdown("<br>", unsafe_allow_html=True)
    
    legend_badges = "".join([
        f"<span style='background-color:{c['bg']}; color:{c['text']}; border:1px solid {c['border']}; font-size:16px; font-weight:600; padding:3px 9px; border-radius:4px; margin-right:6px; margin-bottom:6px; display:inline-block;'>{d}</span>"
        for d, c in UNIT_COLORS.items()
    ])
    
    st.markdown(f"""
    <div style="background-color:#FFFFFF; border-left: 5px solid #1E3A8A; border-top: 1px solid #CBD5E1; border-right: 1px solid #CBD5E1; border-bottom: 1px solid #CBD5E1; padding:18px 22px; border-radius:8px; margin-bottom:20px; font-size:16px;">
        <div class="section-title-18" style="margin:0 0 6px 0; color:#1E3A8A;">🏆 Faculty Research Achievers Gallery</div>
        <p style="margin:0 0 12px 0; color:#475569; font-size:16px;">Ranked in order of impact: <b>Authored Books, Scopus, Web of Science / SCIE, ABDC, and UGC-CARE</b> publications.</p>
        <div>{legend_badges}</div>
    </div>
    """, unsafe_allow_html=True)

    if valid_publications:
        valid_publications.sort(key=get_impact_rank)
        cols = st.columns(3)
        for i, row in enumerate(valid_publications):
            author = row.iloc[0] if len(row) > 0 else "Faculty Member"
            dept = row.iloc[1] if len(row) > 1 else "Department"
            pub_type = row.iloc[2] if len(row) > 2 else "Publication"
            indexing = row.iloc[3] if len(row) > 3 else "Peer Reviewed"
            title = row.iloc[4] if len(row) > 4 else "Research Publication"
            link_url = row.iloc[5] if len(row) > 5 else ""
            journal = row.iloc[8] if len(row) > 8 else "Publisher"
            display_badge = "📖 FULL BOOK" if "full book" in pub_type.lower() else indexing
            with cols[i % 3]:
                render_publication_achiever_card(author, dept, title, journal, display_badge, link_url)
    else:
        st.info("No research records found. Add your publications under the 'Enter Research/Activities Data' tab!")

# --- TAB 2: DATA ENTRY WORKSPACE ---
with tab_submit:
    is_locked = not st.session_state.get("admin_enabled", True)
    is_admin = st.session_state.get("logged_email") in ["research@stmaryscollege.in", "iqac@stmaryscollege.in"]

    if is_locked and not is_admin:
        st.error("🔒 Data entry is currently disabled by the Administrator.")
    else:
        st.markdown("""
        <div style="background-color:#FFFFFF; border-left: 5px solid #1E3A8A; padding:14px 20px; border-radius:6px; border-top:1px solid #CBD5E1; border-right:1px solid #CBD5E1; border-bottom:1px solid #CBD5E1; margin-bottom:18px; font-size:16px;">
            <div class="section-title-18" style="margin:0; color:#1E3A8A;">Add Monthly Achievement Entry</div>
            <p style="margin:4px 0 0 0; color:#475569; font-size:16px;">Select your reporting scope, department/unit, month, and academic year before submitting records.</p>
        </div>
        """, unsafe_allow_html=True)
        
        scope_type = st.radio("Select Reporting Scope*", ["Department", "Committee / Cell / Club"], horizontal=True, index=0, key="sub_scope_v4")
        col1, col2, col3 = st.columns(3)
        with col1:
            if scope_type == "Department":
                form_focus = st.selectbox(
                    "Department Focus*", 
                    ["--- Select Department ---"] + DEPARTMENTS, 
                    index=0,
                    key="sub_f1_v4"
                )
            else:
                form_focus = st.selectbox(
                    "Committees / Cells / Clubs Focus*", 
                    ["--- Select Committee / Cell / Club ---"] + COMMITTEES_CELLS_CLUBS, 
                    index=0,
                    key="sub_f2_v4"
                )
        with col2: 
            form_month = st.selectbox(
                "Reporting Month*", 
                ["--- Select Month ---"] + MONTHS, 
                index=0,
                key="sub_m_v4"
            )
        with col3: 
            form_year = st.selectbox(
                "Academic Year*", 
                ["--- Select Academic Year ---"] + ACADEMIC_YEARS, 
                index=0,
                key="sub_y_v4"
            )
            
        st.markdown("---")
        
        scope_selected = not form_focus.startswith("---") and not form_month.startswith("---") and not form_year.startswith("---")
        
        if not scope_selected:
            st.info("👆 Please select **--- Select Department ---** (or Committee), **--- Select Month ---**, and **--- Select Academic Year ---** above to proceed.")
        else:
            if form_focus in UNIT_COLORS:
                uc = UNIT_COLORS[form_focus]
                st.markdown(f"<div style='background-color:{uc['bg']}; color:{uc['text']}; border-left:4px solid {uc['border']}; padding:8px 14px; border-radius:5px; font-weight:600; font-size:16px; margin-bottom:15px;'>Active Scope: {form_focus} ({form_month} {form_year})</div>", unsafe_allow_html=True)

            if scope_type == "Department":
                classification = st.selectbox("Select Classification", [
                    "--- Select Category ---", 
                    "🔬 Research Database", 
                    "🏆 Faculty Profiles & Milestones", 
                    "👥 Departmental & Student Contributions"
                ], index=0, key="sub_cls_v4")

                if classification != "--- Select Category ---":
                    if classification == "🔬 Research Database":
                        r_type = st.selectbox("Research Type", ["Paper Publication", "Book Chapter", "Full Book", "Paper Presentation", "FDP", "Workshop"], index=0, key="sub_rtype_v4")
                        
                        cat_badge_color = CATEGORY_COLORS.get(r_type, "#1E3A8A")
                        st.markdown(f"<span style='background-color:{cat_badge_color}; color:#FFFFFF; font-size:16px; font-weight:600; padding:4px 10px; border-radius:4px; display:inline-block; margin-bottom:10px;'>Category: {r_type}</span>", unsafe_allow_html=True)
                        
                        collab_check = st.checkbox("Collaboration involved?", key="collab_box_v4")
                        
                        with st.form("research_db_form", clear_on_submit=True):
                            title = st.text_input("Title*")
                            org = st.text_input("Organised By/Journal Name*")
                            
                            if r_type in ["Paper Publication", "Book Chapter", "Full Book"]:
                                index_type = st.selectbox("Indexing/Journal Type*", ["UGC Care Listed", "Scopus", "Web of Science", "SCIE", "ABDC", "PubMed", "Peer Reviewed", "DOAJ", "Embase"])
                                issn = st.text_input("ISSN/ISBN Number*")
                                url = st.text_input("URL*")
                                date_span, scope = "NA", "NA"
                            elif r_type in ["Paper Presentation", "FDP", "Workshop"]:
                                date_span = st.text_input("Date Span*")
                                scope = st.selectbox("Scope*", ["International", "National", "State", "Institutional"])
                                index_type, issn, url = "NA", "NA", "NA"
                            
                            collab_names = st.text_input("Enter Collaborator Name(s) (comma-separated)*") if st.session_state.collab_box_v4 else ""
                            upload = st.file_uploader("Upload Verification Document (Mandatory)*")
                            
                            if st.form_submit_button("Commit Entry"):
                                if not st.session_state.get("admin_enabled", True) and not is_admin:
                                    st.error("Submission rejected: Data entry is currently disabled.")
                                elif not upload: 
                                    st.error("Verification mandatory!")
                                elif st.session_state.collab_box_v4 and not collab_names.strip(): 
                                    st.error("Collaboration names mandatory!")
                                elif not title or not org: 
                                    st.error("Title and Organisation are mandatory!")
                                else:
                                    dept_base_folder = DEPARTMENT_FOLDERS.get(form_focus, "1HMBoNkhksNpaitlBaGfq3JeoHsb_jmo-")
                                    logged_in_email = st.session_state.logged_email
                                    if logged_in_email in [
                                        "sciences@stmaryscollege.in", "languages@stmaryscollege.in",
                                        "businessmanagement@stmaryscollege.in", "commerce@stmaryscollege.in",
                                        "socialsciences@stmaryscollege.in"
                                    ]:
                                        target_folder = get_or_create_drive_folder("Department Activities", dept_base_folder, creds)
                                    else:
                                        target_folder = get_or_create_drive_folder(current_faculty_name, dept_base_folder, creds)
                                    
                                    drive_link = upload_file_to_drive(upload.read(), upload.name, upload.type, [target_folder], creds)
                                    recorded_researchers = f"{current_faculty_name}, {collab_names.strip()}" if st.session_state.collab_box_v4 and collab_names.strip() else current_faculty_name
                                    
                                    new_row = [
                                        recorded_researchers, 
                                        form_focus, 
                                        r_type, 
                                        index_type, 
                                        title, 
                                        drive_link, 
                                        date_span, 
                                        url, 
                                        org, 
                                        scope, 
                                        scope, 
                                        org, 
                                        issn, 
                                        form_month
                                    ]
                                    append_and_sort_sheet_by_department("Research_Database", new_row, 1, creds)
                                    st.success("🎉 Research entry written and sorted in Master Sheet successfully! Please verify your entry in Master Database Explorer.")

                    elif classification == "🏆 Faculty Profiles & Milestones":
                        target_sheet = "Faculty_Achievements"
                        subtype = st.selectbox("Select Profile Subtype", ["Certification/Course", "Presentation/Resource Person", "Doctoral Milestone", "Award/Honor"])
                        if subtype == "Certification/Course": 
                            styled_block("[Name], [Certification Title/Course Name], [Issuing Body], [Result/Grade/Medal if applicable].", "Mr. MSS Roy successfully completed an 8-week NPTEL certification course in 'Advanced Corporate Governance' with an Elite Silver Medal, organized by IIT Madras.")
                        elif subtype == "Presentation/Resource Person": 
                            styled_block("[Name], [Role: Guest Speaker/Judge/Facilitator], '[Topic/Title],' [Organizing Event Name/Department/Institution], [Date].", "Dr. Rajita Anand Singh acted as a Resource Person and delivered an invited lecture on 'Emerging Trends in Literary Criticism' for the National Colloquium organized by the Department of English, St. Mary's College on June 15, 2026.")
                        elif subtype == "Doctoral Milestone": 
                            styled_block("[Name], [Milestone Achieved], '[Research Topic],' [University/Institution], [Date].", "Ms. Shima A.N successfully completed her Ph.D. Viva-Voce examination for her doctoral thesis titled 'A Comprehensive Evaluation of Cloud Workloads' at Osmania University.")
                        elif subtype == "Award/Honor": 
                            styled_block("[Name], [Title of Award/Recognition], [Awarding Body/Organization], [Date].", "Dr. Deepthi Priya was conferred with the 'Best Faculty Researcher Award 2026' by the Institute of Scholar Recognitions on May 12, 2026.")
                        
                        with st.form("faculty_form", clear_on_submit=True):
                            narrative_input = st.text_area("Achievement Narrative*")
                            upload = st.file_uploader("Upload Verification Document (Mandatory)*")
                            if st.form_submit_button("Submit Profile"):
                                if not st.session_state.get("admin_enabled", True) and not is_admin:
                                    st.error("Submission rejected: Data entry is currently disabled.")
                                elif not upload or not narrative_input.strip(): 
                                    st.error("Verification and narrative statement mandatory!")
                                else:
                                    dept_base_folder = DEPARTMENT_FOLDERS.get(form_focus, "1HMBoNkhksNpaitlBaGfq3JeoHsb_jmo-")
                                    logged_in_email = st.session_state.logged_email
                                    if logged_in_email in [
                                        "sciences@stmaryscollege.in", "languages@stmaryscollege.in",
                                        "businessmanagement@stmaryscollege.in", "commerce@stmaryscollege.in",
                                        "socialsciences@stmaryscollege.in"
                                    ]:
                                        target_folder = get_or_create_drive_folder("Department Activities", dept_base_folder, creds)
                                    else:
                                        target_folder = get_or_create_drive_folder(current_faculty_name, dept_base_folder, creds)
                                    
                                    drive_link = upload_file_to_drive(upload.read(), upload.name, upload.type, [target_folder], creds)
                                    new_row = [datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), form_focus, form_month, form_year, subtype, narrative_input.strip(), current_faculty_name, drive_link]
                                    append_and_sort_sheet_by_department(target_sheet, new_row, 1, creds)
                                    st.success("🎉 Profile entry written and sorted in Master Sheet! Please verify your entry in Master Database Explorer.")

                    elif classification == "👥 Departmental & Student Contributions":
                        target_sheet = "Student_Activities"
                        styled_block("[Coordinator/Dept], [Type of Event/Activity], [Beneficiaries/Location], [Date].", "The Department of Sciences hosted an Inter-Collegiate Science Exhibition titled 'Eco-Innovate 2026' for undergraduate students of regional colleges on April 22, 2026.")
                        with st.form("student_form", clear_on_submit=True):
                            description = st.text_area("Description*")
                            upload = st.file_uploader("Upload Verification Document (Mandatory)*")
                            if st.form_submit_button("Submit Contribution"):
                                if not st.session_state.get("admin_enabled", True) and not is_admin:
                                    st.error("Submission rejected: Data entry is currently disabled.")
                                elif not upload or not description.strip(): 
                                    st.error("Verification and description mandatory!")
                                else:
                                    dept_base_folder = DEPARTMENT_FOLDERS.get(form_focus, "1HMBoNkhksNpaitlBaGfq3JeoHsb_jmo-")
                                    logged_in_email = st.session_state.logged_email
                                    if logged_in_email in [
                                        "sciences@stmaryscollege.in", "languages@stmaryscollege.in",
                                        "businessmanagement@stmaryscollege.in", "commerce@stmaryscollege.in",
                                        "socialsciences@stmaryscollege.in"
                                    ]:
                                        target_folder = get_or_create_drive_folder("Department Activities", dept_base_folder, creds)
                                    else:
                                        target_folder = get_or_create_drive_folder(current_faculty_name, dept_base_folder, creds)
                                    
                                    drive_link = upload_file_to_drive(upload.read(), upload.name, upload.type, [target_folder], creds)
                                    new_row = [datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), form_focus, form_month, form_year, "Institutional Contribution", description.strip(), current_faculty_name, drive_link]
                                    append_and_sort_sheet_by_department(target_sheet, new_row, 1, creds)
                                    st.success("🎉 Contribution entry written and sorted in Master Sheet! Please verify your entry in Master Database Explorer.")

            else:
                target_sheet = "Committees_Cells_Clubs"
                styled_block("[Committee Name], organized [Event Type/Activity Details] on [Date].", "The Placement Cell coordinated a campus recruitment drive with Deloitte for final year commerce students on May 18, 2026.")
                
                with st.form("committees_ledger_form", clear_on_submit=True):
                    narrative_input = st.text_area("Narrative Log Description*")
                    event_date = st.date_input("Date of Event Activity*", value=datetime.date.today())
                    upload = st.file_uploader("Upload Verification Document (Mandatory)*")
                    
                    if st.form_submit_button("Commit Committee Record"):
                        if not st.session_state.get("admin_enabled", True) and not is_admin:
                            st.error("Submission rejected: Data entry is currently disabled.")
                        elif not upload or not narrative_input.strip(): 
                            st.error("Log Description and verification attachment are strictly mandatory fields!")
                        else:
                            target_folder = get_or_create_drive_folder(current_faculty_name, COMMITTEE_FOLDER_ID, creds)
                            drive_link = upload_file_to_drive(upload.read(), upload.name, upload.type, [target_folder], creds)
                            new_row = [
                                form_focus, 
                                current_faculty_name, 
                                form_month, 
                                form_year, 
                                narrative_input.strip(), 
                                str(event_date)
                            ]
                            append_and_sort_sheet_by_department(target_sheet, new_row, 0, creds)
                            st.success(f"🎉 Structured Activity Log written to '{target_sheet}' sheet successfully! Please verify your entry in Master Database Explorer.")

# --- TAB 3: LIVE MASTER DATABASE EXPLORER ---
with tab_explorer:
    st.markdown("""
    <div style="background-color:#FFFFFF; border-left: 5px solid #1E3A8A; padding:14px 20px; border-radius:6px; border-top:1px solid #CBD5E1; border-right:1px solid #CBD5E1; border-bottom:1px solid #CBD5E1; margin-bottom:14px; font-size:16px;">
        <div class="section-title-18" style="margin:0; color:#1E3A8A;">📋 Master Google Sheet Live Explorer</div>
        <p style="margin:4px 0 0 0; color:#475569; font-size:16px;">Rows are color-coded by Department, IQAC, Research & Innovation, and Committees/Cells/Clubs so unit contributions are clear at a glance.</p>
    </div>
    """, unsafe_allow_html=True)

    color_key_html = "".join([
        f"<span style='background-color:{c['bg']}; color:{c['text']}; border:1px solid {c['border']}; font-size:16px; font-weight:600; padding:3px 9px; border-radius:4px; margin-right:6px; margin-bottom:6px; display:inline-block;'>{u}</span>"
        for u, c in UNIT_COLORS.items()
    ])
    st.markdown(f"<div style='background:#FFFFFF; padding:10px 14px; border-radius:8px; border:1px solid #CBD5E1; margin-bottom:16px;'>{color_key_html}</div>", unsafe_allow_html=True)
    
    sheet_choice = st.selectbox("Select Master Sheet Tab to View:", [
        "🔬 Research_Database", 
        "🏆 Faculty_Achievements", 
        "👥 Student_Activities", 
        "🏛️ Committees_Cells_Clubs"
    ], index=0, key="expl_sheet_v4")
    
    target_tab_map = {
        "🔬 Research_Database": res_df,
        "🏆 Faculty_Achievements": fac_df,
        "👥 Student_Activities": stu_df,
        "🏛️ Committees_Cells_Clubs": comm_df
    }
    selected_df = target_tab_map[sheet_choice]
    
    if not selected_df.empty:
        search_query = st.text_input("🔍 Search within this sheet (filter by Faculty Name, Collaborator, Department, Committee, or Title):", "", key="expl_srch_v4").strip().lower()
        
        display_df = selected_df.copy()
        
        if len(display_df.columns) > 0 and ('Timestamp' in str(display_df.columns[0]) or (':' in str(display_df.iloc[0,0]) and '-' in str(display_df.iloc[0,0]))):
             display_df = display_df.drop(display_df.columns[0], axis=1)

        display_df.insert(0, "SL No", range(1, 1 + len(display_df)))

        if search_query:
            display_df = display_df[display_df.apply(lambda row: row.astype(str).str.lower().str.contains(search_query).any(), axis=1)]

        styled_display_df = highlight_units_in_dataframe(display_df)
        st.dataframe(styled_display_df, use_container_width=True, height=430, hide_index=True)
        st.caption(f"Showing {len(display_df)} of {len(selected_df)} records")
        
        csv_data = display_df.to_csv(index=False).encode('utf-8')
        st.download_button(
            label="📥 Export Filtered View as CSV",
            data=csv_data,
            file_name=f"{sheet_choice.split()[-1]}_extracted.csv",
            mime="text/csv"
        )
    else:
        st.info(f"The `{sheet_choice}` tab is currently empty or contains no records in the Master Sheet.")

# --- TAB 4: MONTHLY ACHIEVEMENT GENERATOR ---
with tab_document:
    st.markdown("""
    <div style="background-color:#FFFFFF; border-left: 5px solid #1E3A8A; padding:14px 20px; border-radius:6px; border-top:1px solid #CBD5E1; border-right:1px solid #CBD5E1; border-bottom:1px solid #CBD5E1; margin-bottom:18px; font-size:16px;">
        <div class="section-title-18" style="margin:0; color:#1E3A8A;">📊 Central Document Engine Dashboard Workspace</div>
        <p style="margin:4px 0 0 0; color:#475569; font-size:16px;">Compile and export formatted monthly achievement dossiers directly to Google Drive and Word (.docx).</p>
    </div>
    """, unsafe_allow_html=True)
    
    col_d1, col_d2, col_d3 = st.columns(3)
    with col_d1:
        view_focus = st.selectbox(
            "Target Department / Scope", 
            ["--- Select Department ---"] + DEPARTMENTS + ["Committees / Cells / Clubs"], 
            index=0,
            key="vd2_v4"
        )
    with col_d2: 
        view_month = st.selectbox(
            "Target Month Scope", 
            ["--- Select Month ---"] + MONTHS, 
            index=0,
            key="vm2_v4"
        )
    with col_d3: 
        view_year = st.selectbox(
            "Target Academic Year Scope", 
            ["--- Select Academic Year ---"] + ACADEMIC_YEARS, 
            index=0,
            key="vy2_v4"
        )
        
    if st.button("🏗️ Construct Automated Monthly Document Package", use_container_width=True, type="primary"):
        if view_focus.startswith("---") or view_month.startswith("---") or view_year.startswith("---"):
            st.warning("⚠️ Please select a valid **--- Select Department ---**, **--- Select Month ---**, and **--- Select Academic Year ---** before constructing the report.")
        else:
            with st.spinner("Assembling structured records from sheets..."):
                docx_bytes = build_monthly_word_document(view_focus, view_month, view_year, creds)
                file_name_string = f"Monthly_Achievements_Report_{view_focus.replace(' ', '_')}_{view_month}_{view_year}.docx"
                
                target_folder = DEPARTMENT_FOLDERS.get(view_focus, COMMITTEE_FOLDER_ID) if view_focus != "Committees / Cells / Clubs" else COMMITTEE_FOLDER_ID
                upload_file_to_drive(docx_bytes, file_name_string, "application/vnd.openxmlformats-officedocument.wordprocessingml.document", [target_folder], creds)
                
                st.success("🎯 Document synchronized into your Drive repository folder automatically!")
                st.download_button(label="📥 Download Report File Asset Directly", data=docx_bytes, file_name=file_name_string, mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)

# --- TAB 5: ADMIN CONTROL ---
with tab_admin:
    st.markdown("""
    <div style="background-color:#FFFFFF; border-left: 5px solid #881337; padding:14px 20px; border-radius:6px; border-top:1px solid #CBD5E1; border-right:1px solid #CBD5E1; border-bottom:1px solid #CBD5E1; margin-bottom:18px; font-size:16px;">
        <div class="section-title-18" style="margin:0; color:#881337;">🔒 Institutional Portal Administration</div>
        <p style="margin:4px 0 0 0; color:#475569; font-size:16px;">Manage portal submission windows for Research & IQAC compliance cycles.</p>
    </div>
    """, unsafe_allow_html=True)
    if st.session_state.logged_email in ["research@stmaryscollege.in", "iqac@stmaryscollege.in"]:
        st.toggle(
            "Enable Data Entry for Users", 
            key="admin_toggle_widget", 
            value=st.session_state.get("admin_enabled", True)
        )
        st.session_state.admin_enabled = st.session_state.admin_toggle_widget
    else: 
        st.warning("Unauthorized access. Admin privileges restricted to Research & IQAC accounts.")

render_footer()
