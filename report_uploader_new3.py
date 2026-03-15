import os
import io
import zipfile
import base64
import pickle
import re

import pandas as pd
import requests
import gspread
from googleapiclient.discovery import build
from google.oauth2 import service_account
from google_auth_oauthlib.flow import InstalledAppFlow


# ─────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────

TOKEN_PATH           = 'token.pickle'
CREDENTIALS_PATH     = 'credentials.json'
SERVICE_ACCOUNT_PATH = 'service_account.json'

SPREADSHEET_ID  = '18D1RZGfBAjsqVJgxPm_ye5QccFNW51YtEqlDrbgMrWQ'
OUTPUT_TAB_NAME = 'Improve_Data'

# Restrict output to specific dates (YYYY-MM-DD). Set to None or [] for all dates.
FILTER_TO_DATE = ["2026-03-14"]

GMAIL_SCOPES  = ['https://www.googleapis.com/auth/gmail.readonly']
SHEETS_SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

# Improve seats — label auto-generated from seat name string
_IMPROVE_SEATS = [
    '260_Improve___Science__1341__Daily_Report',
    '140_Improve___MMG__1210__Daily_Report',
    '258_Improve___Widgets.ai__2162__Daily_Report',
    '261_Improve___Results__1221__Daily_Report',
    '262_Improve___Casitfy__1662__Daily_Report',
    '259_Improve___Mediafy.io__2163__Daily_Report',
    '272_Improve___mars.audio__2181__Daily_Report',
    '265_Improve___Mobilda__2178__Daily_Report',
    '271_Improve___apprize__2180__Daily_Report',
    '266_Improve___Cubepile__2177__Daily_Report',
    '273_Improve___marsnative__1664__Daily_Report',
]
IMPROVE_SUBJECT_MAP = {
    f'Scheduled report generated: "{s}"':
    f'{s.split("_")[0]} Improve | {s.split("__")[1].strip("_")} [{s.split("__")[2].strip("_")}]'
    for s in _IMPROVE_SEATS
}

# Standard seats: (gmail_query, report_label)
STANDARD_SEATS = [
    ('subject:("395 MMG | TripleLift | oRTB")',                         '395 MMG | TripleLift | oRTB'),
    ('subject:("251 MMG | TripleLift | Prebid")',                        '251 MMG | TripleLift | Prebid'),
    ('subject:("289 MMG | ShareThrough")',                               '289 MMG | ShareThrough'),
    ('subject:"[Magnite Report] Magnite Mars-Last30-LA Timezone-USD"',   '387 OCM | Magnite'),
    ('subject:"408 Axis" subject:"Magnite Daily Discrepancy Report"',    '408 Axis | Magnite'),
    ('subject:("419 Axis | Pubmatic")',                                  '419 Axis | Pubmatic'),
    ('subject:("[Magnite Report] 354 MMG - MediaVerse | Magnite")',      '354 MMG - MediaVerse | Magnite'),
    ('subject:"[Magnite Report] 421 MMG | Inception"',                  '421 MMG | Inception.ai | Magnite'),
]


# ─────────────────────────────────────────────────────────────
# AUTH
# ─────────────────────────────────────────────────────────────

def get_gmail_service():
    creds = None
    if os.path.exists(TOKEN_PATH):
        with open(TOKEN_PATH, 'rb') as f:
            creds = pickle.load(f)
    if not creds or not creds.valid:
        flow = InstalledAppFlow.from_client_secrets_file(CREDENTIALS_PATH, GMAIL_SCOPES)
        creds = flow.run_local_server(port=0)
        with open(TOKEN_PATH, 'wb') as f:
            pickle.dump(creds, f)
    return build('gmail', 'v1', credentials=creds)

def get_sheets_service():
    from google.auth.transport.requests import Request
    creds = service_account.Credentials.from_service_account_file(
        SERVICE_ACCOUNT_PATH
    ).with_scopes(SHEETS_SCOPES)
    creds.refresh(Request())
    return gspread.authorize(creds)


# ─────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────

def extract_excel_from_zip(zip_bytes):
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as z:
        for name in z.namelist():
            if name.endswith('.xlsx'):
                with z.open(name) as f:
                    return pd.read_excel(f, sheet_name='Report')
    return None

def normalize_columns(df, report_label):
    """Detect and rename the date/revenue columns to Day / Revenue (USD)."""
    df.columns = df.columns.str.strip().str.replace(r'\s+', ' ', regex=True)
    print(f"🧾 Columns in {report_label}: {df.columns.tolist()}")

    mappings = [
        ('YMD',    'REVENUE',                'Day',  'Revenue (USD)'),
        ('Day',    'Estimated Net Revenue',   'Day',  'Revenue (USD)'),
        ('Date',   'Earnings',                'Day',  'Revenue (USD)'),
        ('Date',   'Publisher Net Revenue',   'Day',  'Revenue (USD)'),
        ('Date',   'Revenue (Publisher)',      'Day',  'Revenue (USD)'),
        ('"Date"', '"Publisher Net Revenue"', 'Day',  'Revenue (USD)'),
        ('Date',   'Revenue($)',              'Day',  'Revenue (USD)'),
    ]
    for date_col, rev_col, date_out, rev_out in mappings:
        if date_col in df.columns and rev_col in df.columns:
            df = df[[date_col, rev_col]].rename(columns={date_col: date_out, rev_col: rev_out})
            if rev_col == 'Revenue($)':  # Pubmatic has a "Total" footer row
                df = df[~df['Day'].astype(str).str.contains("Total", case=False, na=False)]
            return df
    return df

def filter_by_date(df):
    """Keep only rows matching FILTER_TO_DATE (if set)."""
    if df is None or not FILTER_TO_DATE:
        return df
    df = df.copy()
    df['Day'] = pd.to_datetime(df['Day']).dt.date
    targets = [pd.to_datetime(d).date() for d in
               (FILTER_TO_DATE if isinstance(FILTER_TO_DATE, list) else [FILTER_TO_DATE])]
    return df[df['Day'].isin(targets)]

def _get_plain_body(msg):
    """Return the plain-text body of a Gmail message."""
    for part in (msg['payload'].get('parts', []) or [msg['payload']]):
        if part.get('mimeType') == 'text/plain':
            data = part.get('body', {}).get('data', '')
            if data:
                return base64.urlsafe_b64decode(data).decode('utf-8', errors='replace')
    return ''


# ─────────────────────────────────────────────────────────────
# FETCH FUNCTIONS
# ─────────────────────────────────────────────────────────────

def fetch_report(service, query, report_label):
    """Generic fetch: finds the latest email matching query, parses its attachment."""
    results = service.users().messages().list(userId='me', q=query).execute()
    messages = results.get('messages', [])
    print(f"🔍 Found {len(messages)} messages for query: {query}")
    if not messages:
        print(f"⚠️  No email found for: {report_label}")
        return None

    msg_id = messages[0]['id']
    msg = service.users().messages().get(userId='me', id=msg_id, format='full').execute()

    for part in (msg['payload'].get('parts', []) or [msg['payload']]):
        filename = part.get('filename', '')
        print(f"📌 Found attachment: {filename}")
        attachment_id = part.get('body', {}).get('attachmentId')
        if not attachment_id:
            continue

        att = service.users().messages().attachments().get(
            userId='me', messageId=msg_id, id=attachment_id
        ).execute()
        data = base64.urlsafe_b64decode(att['data'])

        if   filename.endswith('.zip'):  df = extract_excel_from_zip(data)
        elif filename.endswith('.xlsx'): df = pd.read_excel(io.BytesIO(data))
        elif filename.endswith('.csv'):  df = pd.read_csv(io.BytesIO(data))
        elif filename.endswith('.xls'):  df = pd.read_excel(io.BytesIO(data), engine='xlrd', header=1)
        else: continue

        if df is None:
            continue

        df = normalize_columns(df, report_label)
        df['Report Source'] = report_label
        # Some Magnite/Pubmatic reports need explicit date normalisation
        if report_label in ('408 Axis | Magnite', '387 OCM | Magnite', '419 Axis | Pubmatic',
                            '354 MMG - MediaVerse | Magnite', '421 MMG | Inception.ai | Magnite'):
            df['Day'] = pd.to_datetime(df['Day']).dt.date
            df = df.sort_values(by='Day')
        print(f"✅ Processed {len(df)} rows for: {report_label}")
        return df

    print(f"⚠️  No supported attachment for: {report_label}")
    return None


def fetch_9dots_report(service):
    """445 MMG | 9Dots | Adform — xlsx with non-standard header (data starts row 3)."""
    results = service.users().messages().list(
        userId='me', q='subject:"MMG-9dots" has:attachment'
    ).execute()
    messages = results.get('messages', [])
    print(f"🔍 Found {len(messages)} messages for: MMG | 9dots")
    if not messages:
        print("⚠️  No email found for: MMG | 9dots")
        return None

    msg_id = messages[0]['id']
    msg = service.users().messages().get(userId='me', id=msg_id, format='full').execute()

    for part in (msg['payload'].get('parts', []) or [msg['payload']]):
        attachment_id = part.get('body', {}).get('attachmentId')
        if not attachment_id or not part.get('filename', '').endswith('.xlsx'):
            continue
        att = service.users().messages().attachments().get(
            userId='me', messageId=msg_id, id=attachment_id
        ).execute()
        data = base64.urlsafe_b64decode(att['data'])
        df = pd.read_excel(io.BytesIO(data), sheet_name='Sheet', header=2)
        df.columns = df.columns.str.strip()
        print(f"🧾 Columns in MMG | 9dots: {df.columns.tolist()}")
        df = df[['Date', 'Revenue (Net)']].rename(columns={'Date': 'Day', 'Revenue (Net)': 'Revenue (USD)'})
        df['Day'] = pd.to_datetime(df['Day'], dayfirst=False).dt.date
        df = df.dropna(subset=['Day', 'Revenue (USD)'])
        df['Report Source'] = '445 MMG | 9Dots | Adform'
        df = df.sort_values(by='Day')
        print(f"✅ Processed {len(df)} rows for: MMG | 9dots")
        return df

    print("⚠️  No xlsx attachment found for: MMG | 9dots")
    return None


def fetch_equativ_report(service, filename_id, label):
    """Equativ seats — report delivered as a signed GCS download link in the email body."""
    results = service.users().messages().list(
        userId='me',
        q='from:report@smartadserver.com subject:"Your report is available"'
    ).execute()
    messages = results.get('messages', [])
    print(f"🔍 Found {len(messages)} messages for: {label}")
    if not messages:
        print(f"⚠️  No email found for: {label}")
        return None

    for message in messages:
        msg = service.users().messages().get(userId='me', id=message['id'], format='full').execute()
        body = _get_plain_body(msg)
        if filename_id not in body:
            continue
        match = re.search(r'https://storage\.googleapis\.com/[^\s\]]+', body)
        if not match:
            continue
        print(f"📌 Found download link for: {filename_id}")
        resp = requests.get(match.group(0))
        if resp.status_code != 200:
            print(f"⚠️  Download failed (HTTP {resp.status_code})")
            continue
        df = pd.read_excel(io.BytesIO(resp.content))
        df.columns = df.columns.str.strip()
        print(f"🧾 Columns in {label}: {df.columns.tolist()}")
        df = df[['Day', 'Estimated Net Revenue']]
        df['Day'] = pd.to_datetime(df['Day']).dt.date
        df = df.dropna(subset=['Day', 'Estimated Net Revenue'])
        df = df.groupby('Day', as_index=False)['Estimated Net Revenue'].sum()
        df = df.rename(columns={'Estimated Net Revenue': 'Revenue (USD)'})
        df['Report Source'] = label
        df = df.sort_values(by='Day')
        print(f"✅ Processed {len(df)} rows for: {label}")
        return df

    print(f"⚠️  No matching email for {filename_id}")
    return None


# ─────────────────────────────────────────────────────────────
# UPLOAD
# ─────────────────────────────────────────────────────────────

def upload_to_sheet(df):
    """Overwrite OUTPUT_TAB_NAME with the combined dataframe."""
    gc = get_sheets_service()
    sh = gc.open_by_key(SPREADSHEET_ID)
    df = df[['Day', 'Revenue (USD)', 'Report Source']]
    try:
        ws = sh.worksheet(OUTPUT_TAB_NAME)
        ws.clear()
    except Exception:
        ws = sh.add_worksheet(title=OUTPUT_TAB_NAME, rows="2000", cols="10")
    ws.update([df.columns.tolist()] + df.astype(str).values.tolist())
    print(f"✅ Uploaded to tab: {OUTPUT_TAB_NAME}")


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────

def run():
    service = get_gmail_service()
    all_data = []

    def collect(df):
        df = filter_by_date(df)
        if df is not None and not df.empty:
            all_data.append(df)

    # Improve seats
    for subject, label in IMPROVE_SUBJECT_MAP.items():
        collect(fetch_report(service, subject, label))

    # Standard seats
    for query, label in STANDARD_SEATS:
        collect(fetch_report(service, query, label))

    # Special-format seats
    collect(fetch_9dots_report(service))
    collect(fetch_equativ_report(service, 'Reporting_Equativ_OCM_Mars',                  '389 OCM | Smartadserver (Equativ)'))
    collect(fetch_equativ_report(service, 'Reporting_Equativ_MA_Mars_last30_UTC_dollars', '436 Markapp | Equativ'))

    if not all_data:
        print("❌ No reports processed.")
        return

    combined_df = pd.concat(all_data, ignore_index=True)
    print(f"📦 Total rows combined: {len(combined_df)}")
    upload_to_sheet(combined_df)

run()


# ═════════════════════════════════════════════════════════════
# ARCHIVE — seats no longer active
# ═════════════════════════════════════════════════════════════

# ── 428 Markapp | Magnite ──
# collect(fetch_report(service, 'subject:("Magnite Mars-Last30-UTC-USD")', '428 Markapp | Magnite'))

# ── 435 Markapp | Magnite 2 ──
# collect(fetch_report(service, 'subject:"[Magnite Report] Magnite MA Mars Last30-UTC-USD - Europe/London"', '435 Markapp | Magnite 2'))

# ── 239 MMG | SmartAdServer | Prebid  &  417 MMG | SmartAdServer | oRTB ──
# def fetch_equativ_xlsx_from_link(service, subject_keyword, report_label):
#     results = service.users().messages().list(userId='me', q=f'subject:"{subject_keyword}"').execute()
#     messages = results.get('messages', [])
#     if not messages:
#         print(f"⚠️ No Equativ email found for: {report_label}")
#         return None
#     msg_id = messages[0]['id']
#     msg = service.users().messages().get(userId='me', id=msg_id, format='full').execute()
#     body_data = ''
#     if 'parts' in msg['payload']:
#         for part in msg['payload']['parts']:
#             if part['mimeType'] == 'text/html':
#                 body_data = base64.urlsafe_b64decode(part['body']['data']).decode('utf-8')
#                 break
#     match = re.search(r'https://redirm\.smartadserver\.com[^\s"<>]+', body_data)
#     if not match:
#         print("⚠️ No download link found in Equativ email.")
#         return None
#     url = match.group(0)
#     try:
#         response = requests.get(url)
#         if response.status_code != 200:
#             print(f"⚠️ Download failed with status {response.status_code}")
#             return None
#         df = pd.read_excel(io.BytesIO(response.content), sheet_name='Equativ Report')
#         df = df[['Day', 'Estimated Net Revenue', 'Server-Side Bidding Caller Name']].rename(columns={
#             'Estimated Net Revenue': 'Revenue (USD)',
#             'Server-Side Bidding Caller Name': 'Caller Name'
#         })
#         caller_to_seat = {
#             'PrebidServer': '239 MMG | SmartAdServer | Prebid',
#             'Mars Technology': '417 MMG | SmartAdServer | oRTB'
#         }
#         df['Report Source'] = df['Caller Name'].map(caller_to_seat)
#         df = df.drop(columns=['Caller Name'])
#         df['Day'] = pd.to_datetime(df['Day']).dt.date
#         df = df.sort_values(by='Day')
#         print(f"✅ Downloaded and processed Equativ report with {len(df)} rows")
#         return df
#     except Exception as e:
#         print(f"⚠️ Error downloading or reading Equativ Excel: {e}")
#         return None
# collect(fetch_equativ_xlsx_from_link(service, 'Your report is available', 'SmartAdServer Combined (239 & 417)'))

# ── 382 OCM | Adform  &  390 OCM | Unruly (combined xlsx) ──
# def fetch_ocm_combined_xlsx(service, subject_keyword, report_label):
#     results = service.users().messages().list(userId='me', q=f'subject:"{subject_keyword}"').execute()
#     messages = results.get('messages', [])
#     if not messages:
#         print(f"⚠️ No OCM email found for: {report_label}")
#         return None
#     msg_id = messages[0]['id']
#     msg = service.users().messages().get(userId='me', id=msg_id, format='full').execute()
#     parts = msg['payload'].get('parts', []) or [msg['payload']]
#     for part in parts:
#         filename = part.get('filename', '')
#         attachment_id = part.get('body', {}).get('attachmentId')
#         if not attachment_id:
#             continue
#         att = service.users().messages().attachments().get(
#             userId='me', messageId=msg_id, id=attachment_id
#         ).execute()
#         data = base64.urlsafe_b64decode(att['data'])
#         df = pd.read_excel(io.BytesIO(data), skiprows=10)
#         df.columns = df.columns.str.strip()
#         df = df[['Days', 'Bidder', 'Estimated revenue']].rename(columns={
#             'Days': 'Day', 'Estimated revenue': 'Revenue (USD)'
#         })
#         df['Day'] = pd.to_datetime(df['Day']).dt.date
#         df = df[~df['Bidder'].isna()]
#         bidder_map = {'unrully': '390 OCM | Unruly', 'adform': '382 OCM | Adform'}
#         df['Report Source'] = df['Bidder'].str.lower().map(bidder_map)
#         df = df.dropna(subset=['Report Source'])
#         return df[['Day', 'Revenue (USD)', 'Report Source']]
# collect(fetch_ocm_combined_xlsx(service, 'Your report is ready!', 'OCM Combined Report'))
