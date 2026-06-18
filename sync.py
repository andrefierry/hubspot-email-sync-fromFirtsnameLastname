import openpyxl
import requests
import time
import re

API_KEY_FILE = "API_KEY.md"
INPUT_FILE = "import.xlsx"
OUTPUT_FILE = "import_completed.xlsx"
REPORT_FILE = "sync_report.md"


def read_api_key(path: str) -> str:
    with open(path, "r") as f:
        return f.readline().strip()


def parse_name(partecipante: str) -> tuple[str, str] | None:
    """Estrae firstName e lastName da 'Nome Cognome (Azienda)'."""
    match = re.match(r"^\s*(\S+)\s+(\S+)", partecipante)
    if not match:
        return None
    return match.group(1), match.group(2)


def read_participants(path: str) -> list[dict]:
    wb = openpyxl.load_workbook(path)
    ws = wb.active

    header = [cell.value for cell in ws[1]]

    # Mappa colonna per nome (con fallback per variazioni di whitespace)
    col_map = {}
    for i, h in enumerate(header):
        if h:
            clean = h.strip().replace('\xa0', '').replace('&#xa0;', '')
            col_map[clean] = i

    col_compilatore = col_map.get("Compilatore", col_map.get("Compilatore ", 0))
    col_partecipante = col_map.get("Partecipante", 1)
    col_email = col_map.get("Email", 2)

    rows = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        rows.append({
            "row_index": i,
            "compilatore": row[col_compilatore],
            "partecipante": row[col_partecipante],
            "email_cell": row[col_email],
        })
    return rows
