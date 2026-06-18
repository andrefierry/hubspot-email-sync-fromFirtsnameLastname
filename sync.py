import openpyxl
import requests
import time
import re

API_KEY_FILE = "API_KEY.md"
INPUT_FILE = "import.xlsx"
OUTPUT_FILE = "import_completed.xlsx"
REPORT_FILE = "sync_report.md"
HUBSPOT_SEARCH_URL = "https://api.hubapi.com/crm/v3/objects/contacts/search"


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


def search_contact(api_key: str, first_name: str, last_name: str) -> dict:
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
    }
    body = {
        "filterGroups": [
            {
                "filters": [
                    {"propertyName": "firstname", "operator": "EQ", "value": first_name},
                    {"propertyName": "lastname", "operator": "EQ", "value": last_name},
                ]
            }
        ],
        "properties": ["email", "firstname", "lastname"],
        "limit": 100,
    }
    try:
        resp = requests.post(HUBSPOT_SEARCH_URL, json=body, headers=headers, timeout=10)
        resp.raise_for_status()
        data = resp.json()
        total = data.get("total", 0)
        if total == 0:
            return {"status": "NOT_FOUND", "email": None, "error": None}
        if total > 1:
            return {"status": "MULTIPLE_FOUND", "email": None, "error": None}
        email = data["results"][0].get("properties", {}).get("email")
        return {"status": "FOUND", "email": email, "error": None}
    except requests.HTTPError as e:
        return {"status": "ERROR", "email": None, "error": str(e)}
    except Exception as e:
        return {"status": "ERROR", "email": None, "error": str(e)}


def write_report(stats: dict, not_found: list, multiple: list, errors: list) -> None:
    lines = [
        "# HubSpot Email Sync — Report\n",
        f"**Totale righe elaborate:** {stats['total']}",
        f"**Email trovate:** {stats['found']}",
        f"**Non trovate (NOT_FOUND):** {stats['not_found']}",
        f"**Multipli trovati (MULTIPLE_FOUND):** {stats['multiple']}",
        f"**Errori API:** {stats['errors']}",
        f"**Formato non valido:** {stats['invalid']}",
        "",
        "## Non trovati",
    ]
    for item in not_found:
        lines.append(f"- Riga {item['row']}: {item['partecipante']}")
    lines += ["", "## Multipli trovati"]
    for item in multiple:
        lines.append(f"- Riga {item['row']}: {item['partecipante']}")
    lines += ["", "## Errori"]
    for item in errors:
        lines.append(f"- Riga {item['row']}: {item['partecipante']} — {item['error']}")

    with open(REPORT_FILE, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main():
    api_key = read_api_key(API_KEY_FILE)
    rows = read_participants(INPUT_FILE)

    wb = openpyxl.load_workbook(INPUT_FILE)
    ws = wb.active
    header = [cell.value for cell in ws[1]]
    col_email = header.index("Email") + 1  # openpyxl è 1-based

    stats = {"total": len(rows), "found": 0, "not_found": 0, "multiple": 0, "errors": 0, "invalid": 0}
    not_found_list, multiple_list, error_list = [], [], []

    request_count = 0
    for row in rows:
        partecipante = row["partecipante"] or ""
        parsed = parse_name(str(partecipante))
        if not parsed:
            print(f"[WARN] Riga {row['row_index']}: formato non valido — '{partecipante}'")
            stats["invalid"] += 1
            continue

        first_name, last_name = parsed
        result = search_contact(api_key, first_name, last_name)
        request_count += 1

        if request_count % 10 == 0:
            time.sleep(1)

        if result["status"] == "FOUND":
            ws.cell(row=row["row_index"], column=col_email).value = result["email"]
            stats["found"] += 1
            print(f"[OK] {first_name} {last_name} → {result['email']}")
        elif result["status"] == "NOT_FOUND":
            stats["not_found"] += 1
            not_found_list.append({"row": row["row_index"], "partecipante": partecipante})
            print(f"[NOT_FOUND] {first_name} {last_name}")
        elif result["status"] == "MULTIPLE_FOUND":
            stats["multiple"] += 1
            multiple_list.append({"row": row["row_index"], "partecipante": partecipante})
            print(f"[MULTIPLE] {first_name} {last_name}")
        else:
            stats["errors"] += 1
            error_list.append({"row": row["row_index"], "partecipante": partecipante, "error": result["error"]})
            print(f"[ERROR] {first_name} {last_name} — {result['error']}")

    wb.save(OUTPUT_FILE)
    write_report(stats, not_found_list, multiple_list, error_list)
    print(f"\nDone. Output: {OUTPUT_FILE}, {REPORT_FILE}")
    print(f"Trovate: {stats['found']} | Not found: {stats['not_found']} | Multiple: {stats['multiple']} | Errori: {stats['errors']}")


if __name__ == "__main__":
    main()
