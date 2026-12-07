from __future__ import annotations

import io
from pathlib import Path
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaFileUpload, MediaIoBaseDownload

SCOPES = ["https://www.googleapis.com/auth/drive"]
GOOGLE_SHEET_MIME = "application/vnd.google-apps.spreadsheet"
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def _get_drive_service(credentials_path: Path):
    creds = service_account.Credentials.from_service_account_file(
        str(credentials_path), scopes=SCOPES
    )
    return build("drive", "v3", credentials=creds, cache_discovery=False)


def baixar_planilha_drive(file_id: str, destino_local: Path, credentials_path: Path) -> str:
    service = _get_drive_service(credentials_path)
    meta = service.files().get(fileId=file_id, fields="id, name, mimeType").execute()
    mime_type = meta.get("mimeType", "")
    nome = meta.get("name", file_id)

    destino_local.parent.mkdir(parents=True, exist_ok=True)

    if mime_type == GOOGLE_SHEET_MIME:
        request = service.files().export_media(fileId=file_id, mimeType=XLSX_MIME)
    else:
        request = service.files().get_media(fileId=file_id)

    fh = io.BytesIO()
    downloader = MediaIoBaseDownload(fh, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()

    destino_local.write_bytes(fh.getvalue())
    print(f"[DRIVE] Baixado '{nome}' para '{destino_local}'.")
    return mime_type


def enviar_planilha_drive(
    file_id: str,
    arquivo_local: Path,
    credentials_path: Path,
    mime_type_original: str | None = None,
) -> None:
    service = _get_drive_service(credentials_path)
    if not mime_type_original:
        meta = service.files().get(fileId=file_id, fields="mimeType").execute()
        mime_type_original = meta.get("mimeType", XLSX_MIME)

    media = MediaFileUpload(
        str(arquivo_local),
        mimetype=XLSX_MIME,
        resumable=True,
    )
    service.files().update(
        fileId=file_id,
        media_body=media,
    ).execute()
    print(f"[DRIVE] Arquivo '{arquivo_local.name}' sincronizado de volta ao Google Drive.")
