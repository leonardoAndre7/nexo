import os
import pickle
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload   # <--- IMPORT FALTANTE

# === RUTA DE ARCHIVOS ===
BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CREDENTIALS_FILE = os.path.join(BASE_DIR, 'nexo', 'credentials', 'nexo', 'oauth-client.json')
TOKEN_FILE = os.path.join(BASE_DIR, 'nexo', 'credentials', 'token.pickle')

# === PERMISOS: acceso total a tu Drive personal ===
SCOPES = ["https://www.googleapis.com/auth/drive.file"]


def obtener_servicio():
    """Obtiene el servicio de Google Drive con OAuth (solo pide permiso una vez)"""

    creds = None

    # Si ya existe token guardado, úsalo
    if os.path.exists(TOKEN_FILE):
        with open(TOKEN_FILE, 'rb') as token:
            creds = pickle.load(token)

    # Si no hay token o expiró, pedir autorización
    if not creds:
        flow = InstalledAppFlow.from_client_secrets_file(
            CREDENTIALS_FILE, SCOPES
        )

        creds = flow.run_local_server(port=8002)


        # Guardar token para NO volver a pedir permiso
        with open(TOKEN_FILE, 'wb') as token:
            pickle.dump(creds, token)

    # Crear servicio
    service = build("drive", "v3", credentials=creds)
    return service


def subir_archivo_a_drive(filepath, filename, folder_id=None):
    service = obtener_servicio()

    metadata = {"name": filename}
    if folder_id:
        metadata["parents"] = ["1ng7jm6GY5OkKDBT6_0l-_2cuGGmIVIHy"]

    media = MediaFileUpload(filepath, resumable=True)

    archivo = service.files().create(
        body=metadata,
        media_body=media,
        fields="id, webViewLink"
    ).execute()

    return archivo["id"], archivo["webViewLink"]
