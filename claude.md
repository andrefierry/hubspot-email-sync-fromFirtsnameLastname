# Prompt per Claude Code: HubSpot Contact Email Sync

## Obiettivo
Leggere il file `import.xlsx`, estrarre Nome e Cognome dalla colonna "Partecipante", cercarlo su HubSpot tramite REST API, recuperare l'email e popolare la colonna "Email" con i risultati. Output: file completed + report markdown.

---

## Input
- **File:** `import.xlsx` (nella cartella root del progetto)
- **Colonne:** "Compilatore", "Partecipante", "Email"
- **Formato Partecipante:** `Nome Cognome (Azienda)` — es. "Mario Rossi (Acme Corp)"

---

## Logica di Estrazione

### 1. Parse del file XLSX
- Leggi `import.xlsx`
- Estrai tutte le righe (salta header)
- Per ogni riga, ricava:
  - `compilatore` = valore colonna "Compilatore"
  - `partecipante` = valore colonna "Partecipante"
  - `email_cell` = valore colonna "Email" (probabilmente vuota)

### 2. Parsing Nome/Cognome
Dal campo **Partecipante** estrai:
- **firstName** = primo token prima dello spazio
- **lastName** = secondo token dopo il primo spazio
- Scarta tutto dopo la parentesi `(...)` (azienda)

**Esempio:**
- Input: `"Marco Bianchi (TechCorp)"`
- Output: firstName=`"Marco"`, lastName=`"Bianchi"`

---

## Query HubSpot

### 3. Ricerca Contatto
Usa **HubSpot REST API** (v3) per cercare il contatto:

**Endpoint:** `POST /crm/v3/objects/contacts/search`

**Body della richiesta:**
```json
{
  "filterGroups": [
    {
      "filters": [
        {
          "propertyName": "firstname",
          "operator": "EQ",
          "value": "<firstName>"
        },
        {
          "propertyName": "lastname",
          "operator": "EQ",
          "value": "<lastName>"
        }
      ]
    }
  ],
  "properties": ["email", "firstname", "lastname"],
  "limit": 100
}
```

**Headers:**
```
Authorization: Bearer <API_KEY>
Content-Type: application/json
```

### 4. Logica dei Risultati
- **0 risultati:** Lascia la cella Email vuota, log "NOT_FOUND"
- **1 risultato:** Estrai il campo `email` e popola la cella
- **Multipli risultati (>1):** Salta la riga, log "MULTIPLE_FOUND"

---

## Rate Limiting
- **Max 10 richieste consecutive** senza pausa
- **Dopo 10 richieste:** Sleep 1 secondo
- **Poi ricomincia** da 0

---

## Output

### File di Output
1. **`import_completed.xlsx`**
   - Copia di `import.xlsx`
   - Colonna "Email" popolata con i risultati
   - Stesso formato, stesso numero di righe

2. **`sync_report.md`**
   - Report markdown con statistiche dettagliate (trovate, non trovate, saltate)

---

## API Key
Leggi la chiave API dal file **`.env.md`** o **`API_KEY.md`** nella cartella progetto.
- Chiave: `HUBSPOT_API_KEY`
- Non committa chiavi nel codice

---

## Gestione Errori
- **Errori API:** Log l'errore, salta la riga, aggiungi a sezione "Errori" nel report
- **File non trovato:** Messaggio di errore esplicito
- **Formato Partecipante non valido:** Log warning, salta quella riga

---

**Tecnologie consigliate:** Node.js (`xlsx`, `axios`) o Python (`openpyxl`, `requests`)
