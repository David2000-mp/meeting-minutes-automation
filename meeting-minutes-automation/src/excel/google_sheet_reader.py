import gspread
from google.oauth2.service_account import Credentials
import pandas as pd

class GoogleSheetReader:
    def __init__(self, creds_json_path, sheet_url):
        self.creds_json_path = creds_json_path
        self.sheet_url = sheet_url

    def read_pending_items_by_priority(self):
        scope = [
            "https://spreadsheets.google.com/feeds",
            "https://www.googleapis.com/auth/drive"
        ]
        creds = Credentials.from_service_account_file(self.creds_json_path, scopes=scope)
        client = gspread.authorize(creds)
        sheet = client.open_by_url(self.sheet_url)

        # Buscar la hoja que tenga las columnas requeridas
        worksheet = None
        estado_idx = None
        idea_idx = None
        for ws in sheet.worksheets():
            all_rows = ws.get_all_values()
            if not all_rows or len(all_rows[0]) < 3:
                continue
            header = all_rows[0]
            for i, col in enumerate(header):
                if col.strip().lower().startswith("estado de la tarea"):
                    estado_idx = i
                if col.strip().lower().startswith("describe brevemente la idea"):
                    idea_idx = i
            if estado_idx is not None and idea_idx is not None:
                worksheet = ws
                break

        if worksheet is None or estado_idx is None or idea_idx is None:
            raise Exception("No se encontró ninguna hoja con las columnas 'Estado de la tarea' y 'Describe brevemente la idea.'")

        all_rows = worksheet.get_all_values()
        prioridad_1 = []
        prioridad_2 = []
        seguimiento = []
        for row in all_rows[1:]:
            if len(row) <= max(estado_idx, idea_idx):
                continue
            estado = row[estado_idx].strip().lower()
            idea = row[idea_idx].strip()
            if not idea:
                continue
            if estado == "sin revisar":
                prioridad_1.append(idea)
            elif estado == "en espera":
                prioridad_2.append(idea)
            elif estado == "en proceso":
                seguimiento.append(idea)
        return {
            "prioridad_1": prioridad_1,
            "prioridad_2": prioridad_2,
            "seguimiento": seguimiento
        }
