import os
import base64
import pickle
import pandas as pd
import io
import zipfile

from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

import gspread
from oauth2client.service_account import ServiceAccountCredentials

# -------- Gmail API Setup -------- #
GMAIL_SCOPES = ['https://www.googleapis.com/auth/gmail.readonly']
GMAIL_QUERIES = {
    '251 MMG | TripleLift | Prebid': 'subject:"251 MMG" subject:TripleLift subject:Prebid',
}

def get_gmail_service():
    if os.path.exists('token.pickle'):
        with open('token.pickle', 'rb') as token:
            creds = pickle.load(token)
    else:
        flow = InstalledAppFlow.from_client_secrets_file('credentials.json', GMAIL_SCOPES)
        creds = flow.run_local_server(port=0)
        with open('token.pickle', 'wb') as token:
            pickle.dump(creds, token)
    return build('gmail', 'v1', credentials=creds)

def extract_csv_attachment(service, message_id):
    msg = service.users().messages().get(userId='me', id=message_id).execute()
    parts = msg['payload']['parts']
    for part in parts:
        if 'filename' in part and part['filename'].endswith('.csv'):
            attachment_id = part['body']['attachmentId']
            attachment = service.users().messages().attachments().get(userId='me', messageId=message_id, id=attachment_id).execute()
            data = base64.urlsafe_b64decode(attachment['data'])
            return io.StringIO(data.decode('utf-8'))
    return None

# -------- Google Sheets Setup -------- #
SHEET_NAME = 'DSP Platforms (Tal)'
TAB_NAME = 'Improve_Data'

def get_sheets_client():
    scope = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
    creds = ServiceAccountCredentials.from_json_keyfile_name("service_account.json", scope)
    return gspread.authorize(creds)

def append_to_sheet(df):
    client = get_sheets_client()
    sheet = client.open(SHEET_NAME).worksheet(TAB_NAME)
    existing = sheet.get_all_values()
    start_row = len(existing) + 1
    rows = df.values.tolist()
    sheet.update(values=rows, range_name=f"A{start_row}")

# -------- Main Logic -------- #
def main():
    gmail = get_gmail_service()
    final_data = []

    for label, query in GMAIL_QUERIES.items():
        results = gmail.users().messages().list(userId='me', q=query, maxResults=1).execute()
        messages = results.get('messages', [])
        if not messages:
            print(f"No email found for: {label}")
            continue

        msg_id = messages[0]['id']
        file_stream = extract_csv_attachment(gmail, msg_id)
        if file_stream is None:
            print(f"No attachment found for: {label}")
            continue

        df = pd.read_csv(file_stream)
        df = df[['YMD', 'REVENUE']]
        df.columns = ['Day', 'Revenue (USD)']
        df['Report Source'] = label
        final_data.append(df)

    if final_data:
        result_df = pd.concat(final_data)
        append_to_sheet(result_df)
        print("Upload complete.")
    else:
        print("No data extracted.")

if __name__ == '__main__':
    main()
