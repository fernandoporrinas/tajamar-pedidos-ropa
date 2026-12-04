#!/usr/bin/env python3
"""Acceso a Google Drive/Sheets usando token OAuth ya guardado."""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import requests
from openpyxl import Workbook

SECRETS_PATH = Path("/home/ubuntu/.config/abacusai_auth_secrets.json")
DRIVE_FILES_URL = "https://www.googleapis.com/drive/v3/files"
SHEETS_URL = "https://sheets.googleapis.com/v4/spreadsheets"


class DriveAccessError(RuntimeError):
    """Error de acceso a Google Drive/Sheets."""


class GoogleDriveSheetsClient:
    def __init__(self, secrets_path: Path = SECRETS_PATH) -> None:
        self.secrets_path = secrets_path
        self._token = self._load_access_token()

    def _load_access_token(self) -> str:
        if not self.secrets_path.exists():
            raise DriveAccessError(f"No existe el archivo de secretos OAuth: {self.secrets_path}")

        with self.secrets_path.open("r", encoding="utf-8") as fh:
            data = json.load(fh)

        servicio = data.get("googledriveuser", {})
        token = (
            servicio.get("secrets", {})
            .get("access_token", {})
            .get("value", "")
        )
        if not token:
            raise DriveAccessError("No se encontró access_token para googledriveuser.")
        return token

    def _headers(self) -> Dict[str, str]:
        return {"Authorization": f"Bearer {self._token}"}

    def _request(self, method: str, url: str, **kwargs: Any) -> requests.Response:
        response = requests.request(method, url, headers=self._headers(), timeout=45, **kwargs)
        if response.status_code == 401:
            raise DriveAccessError("Token de Google Drive caducado o no autorizado (401).")
        if response.status_code >= 400:
            detalle = response.text[:500]
            raise DriveAccessError(f"Error Google API ({response.status_code}) en {url}: {detalle}")
        return response

    def list_recent_spreadsheets(self, limit: int = 25) -> List[Dict[str, Any]]:
        params = {
            "q": "mimeType='application/vnd.google-apps.spreadsheet' and trashed=false",
            "orderBy": "modifiedTime desc",
            "pageSize": max(1, min(limit, 100)),
            "fields": "files(id,name,modifiedTime,webViewLink)",
        }
        resp = self._request("GET", DRIVE_FILES_URL, params=params)
        files = resp.json().get("files", [])
        return files

    def search_files_by_name(self, name_query: str, limit: int = 10) -> List[Dict[str, Any]]:
        query_clean = (name_query or "").replace("'", "\\'").strip()
        if not query_clean:
            return []

        params = {
            "q": (
                "mimeType='application/vnd.google-apps.spreadsheet' "
                "and trashed=false "
                f"and name contains '{query_clean}'"
            ),
            "orderBy": "modifiedTime desc",
            "pageSize": max(1, min(limit, 100)),
            "fields": "files(id,name,modifiedTime,webViewLink)",
        }
        resp = self._request("GET", DRIVE_FILES_URL, params=params)
        return resp.json().get("files", [])

    def list_sheets(self, spreadsheet_id: str) -> List[Dict[str, Any]]:
        fields = "sheets(properties(sheetId,title,index))"
        resp = self._request("GET", f"{SHEETS_URL}/{spreadsheet_id}", params={"fields": fields})
        sheets = resp.json().get("sheets", [])
        out: List[Dict[str, Any]] = []
        for sh in sheets:
            p = sh.get("properties", {})
            out.append(
                {
                    "sheetId": p.get("sheetId"),
                    "title": p.get("title"),
                    "index": p.get("index"),
                }
            )
        return out

    def _sheet_values(self, spreadsheet_id: str, sheet_name: str) -> List[List[Any]]:
        range_name = f"'{sheet_name}'"
        url = f"{SHEETS_URL}/{spreadsheet_id}/values/{range_name}"
        resp = self._request("GET", url, params={"majorDimension": "ROWS"})
        return resp.json().get("values", [])

    def update_values(
        self,
        spreadsheet_id: str,
        updates: List[Dict[str, Any]],
        value_input_option: str = "USER_ENTERED",
    ) -> Dict[str, Any]:
        """Escribe celdas sueltas con values.batchUpdate.

        `updates` es una lista de {"range": "ESTADO7", "values": [["PEDIDO"]]}.
        """
        if not updates:
            return {"totalUpdatedCells": 0}
        url = f"{SHEETS_URL}/{spreadsheet_id}/values:batchUpdate"
        body = {"valueInputOption": value_input_option, "data": updates}
        resp = self._request("POST", url, json=body)
        return resp.json()

    def ensure_folder(self, name: str, parent_id: str = "") -> str:
        """Devuelve el id de la carpeta `name` dentro de `parent_id`, creándola si no existe."""
        nombre_esc = (name or "").replace("'", "\\'")
        q = (
            f"mimeType='application/vnd.google-apps.folder' and trashed=false "
            f"and name='{nombre_esc}'"
        )
        if parent_id:
            q += f" and '{parent_id}' in parents"
        resp = self._request(
            "GET",
            DRIVE_FILES_URL,
            params={"q": q, "fields": "files(id,name)", "pageSize": 10, "supportsAllDrives": "true"},
        )
        existentes = resp.json().get("files", [])
        if existentes:
            return existentes[0]["id"]

        metadatos: Dict[str, Any] = {
            "name": name,
            "mimeType": "application/vnd.google-apps.folder",
        }
        if parent_id:
            metadatos["parents"] = [parent_id]
        creada = self._request(
            "POST",
            DRIVE_FILES_URL,
            params={"fields": "id,name", "supportsAllDrives": "true"},
            json=metadatos,
        )
        return creada.json()["id"]

    def find_file_in_folder(self, name: str, parent_id: str) -> Optional[Dict[str, Any]]:
        nombre_esc = (name or "").replace("'", "\\'")
        q = f"name='{nombre_esc}' and trashed=false and '{parent_id}' in parents"
        resp = self._request(
            "GET",
            DRIVE_FILES_URL,
            params={"q": q, "fields": "files(id,name,webViewLink)", "pageSize": 5, "supportsAllDrives": "true"},
        )
        encontrados = resp.json().get("files", [])
        return encontrados[0] if encontrados else None

    def upload_file(
        self,
        contenido: bytes,
        nombre: str,
        parent_id: str,
        mime_type: str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ) -> Dict[str, Any]:
        """Sube un fichero a `parent_id`. Si ya existe con ese nombre, actualiza su contenido."""
        existente = self.find_file_in_folder(nombre, parent_id)
        if existente:
            url = f"https://www.googleapis.com/upload/drive/v3/files/{existente['id']}"
            resp = self._request(
                "PATCH",
                url,
                params={"uploadType": "media", "supportsAllDrives": "true", "fields": "id,name,webViewLink"},
                data=contenido,
                headers={**self._headers(), "Content-Type": mime_type},
            )
            datos = resp.json()
            datos["actualizado"] = True
            return datos

        metadatos = {"name": nombre, "parents": [parent_id]}
        frontera = "----tajamar" + str(abs(hash((nombre, len(contenido)))))
        cuerpo = (
            f"--{frontera}\r\n"
            f"Content-Type: application/json; charset=UTF-8\r\n\r\n"
            f"{json.dumps(metadatos)}\r\n"
            f"--{frontera}\r\n"
            f"Content-Type: {mime_type}\r\n\r\n"
        ).encode("utf-8") + contenido + f"\r\n--{frontera}--\r\n".encode("utf-8")

        resp = self._request(
            "POST",
            "https://www.googleapis.com/upload/drive/v3/files",
            params={"uploadType": "multipart", "supportsAllDrives": "true", "fields": "id,name,webViewLink"},
            data=cuerpo,
            headers={**self._headers(), "Content-Type": f"multipart/related; boundary={frontera}"},
        )
        datos = resp.json()
        datos["actualizado"] = False
        return datos

    def download_sheet_as_xlsx(
        self,
        spreadsheet_id: str,
        sheet_name: str,
        tmp_dir: Path,
    ) -> Path:
        tmp_dir.mkdir(parents=True, exist_ok=True)
        values = self._sheet_values(spreadsheet_id, sheet_name)

        wb = Workbook()
        ws = wb.active
        ws.title = sheet_name[:31] if sheet_name else "Hoja"
        for row in values:
            ws.append(row)

        safe_name = "".join(c if c.isalnum() or c in "-_" else "_" for c in sheet_name)[:40] or "hoja"
        out_path = tmp_dir / f"drive_{spreadsheet_id}_{safe_name}.xlsx"
        wb.save(out_path)
        return out_path


def parse_iso_datetime(iso_text: str) -> Optional[datetime]:
    if not iso_text:
        return None
    try:
        return datetime.fromisoformat(iso_text.replace("Z", "+00:00"))
    except ValueError:
        return None
