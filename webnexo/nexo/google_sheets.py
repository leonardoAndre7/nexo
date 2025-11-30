import gspread
from google.oauth2.service_account import Credentials
import os
from django.conf import settings

# Tu JSON
SERVICE_ACCOUNT_FILE = 'nexo/credentials/nexo/asesores-service.json'

# Scopes de Sheets
SCOPES = ['https://www.googleapis.com/auth/spreadsheets']

creds = Credentials.from_service_account_file(
    SERVICE_ACCOUNT_FILE,
    scopes=SCOPES
)


client = gspread.authorize(creds)

# ID de tu hoja de cálculo
SPREADSHEET_ID = '1QOD_3Pkb-rk7HbrG4mfr567Xt43gMnIq-m6fJA6piWA'

sheet = client.open_by_key(SPREADSHEET_ID).sheet1
