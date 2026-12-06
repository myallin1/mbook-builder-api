# Civil M-Book & Working Sheet Generator API 🚀

Government & Municipal Corporation (PWD / EMC) Measurement Book (M-Book) மற்றும் Working Sheet-ஐ மொபைல் ஆப்பில் இருந்து ஒரே கிளிக்கில் Excel (.xlsx) ஆக ஜெனரேட் செய்யும் Backend API Engine.

---

## 📂 கோப்புகள் (Files)
* [mbook_api/schema.json](file:///c:/Projects/Hussain%20Project/mbook_api/schema.json) - Mobile App-க்கான JSON டேட்டா Schema.
* [mbook_api/sample_project.json](file:///c:/Projects/Hussain%20Project/mbook_api/sample_project.json) - 15 Items மற்றும் 24 Pages கொண்ட முழு மாதிரி JSON டேட்டா.
* [mbook_api/excel_engine.py](file:///c:/Projects/Hussain%20Project/mbook_api/excel_engine.py) - Excel Generation Engine (Book Antiqua Font, Borders, Formulas, Average Handling).
* [mbook_api/server.py](file:///c:/Projects/Hussain%20Project/mbook_api/server.py) - FastAPI Web Server & Export Endpoints.

---

## ⚡ சர்வரை இயக்குவது எப்படி? (Run Server)

```bash
cd "c:\Projects\Hussain Project\mbook_api"
python server.py
# அல்லது
uvicorn server:app --reload --port 8000
```

சர்வர் தொடங்கியதும்:
* **Swagger API Docs**: `http://127.0.0.1:8000/docs`
* **Download Sample Excel Live**: `http://127.0.0.1:8000/api/v1/download-sample`

---

## 📱 Mobile App Integration (Flutter / React Native)

மொபைல் ஆப்பிலிருந்து டேட்டாவை இந்த API-க்கு அனுப்பினால், சில மில்லி வினாடிகளில் அரசு அலுவலக அப்ரூவலுக்குத் தகுந்த Excel ஃபைல் டவுன்லோட் ஆகிவிடும்:

```dart
// Flutter Example
final response = await http.post(
  Uri.parse('http://YOUR_SERVER_IP:8000/api/v1/export-excel'),
  headers: {'Content-Type': 'application/json'},
  body: jsonEncode(projectData),
);

// Save or Share file via WhatsApp
final file = File('$downloadsPath/Work_Estimate.xlsx');
await file.writeAsBytes(response.bodyBytes);
```

# Civil M-Book Web App

Local browser application for entering measurement-book data and exporting the official Excel working sheet.

## Run

```powershell
cd "C:\Projects\Hussain Project\mbook_api"
python server.py
```

Open `http://127.0.0.1:8000` in Chrome or Edge. If an older copy is already running, stop it with `Ctrl+C` and start it again so the updated Excel engine is loaded.

## Included sample

- 15 items
- 24 named page sections
- 184 measurement rows
- Item 8 contains the Schedule of Rates UPVC Window specification
- Item 1 rate: 282.15

## Features

- Live quantity and item-total calculation
- Arithmetic depth entries such as `(3.65+5.50)/2`
- D/F positive/negative toggle
- Item rate entry
- Collapse/expand controls for long sheets
- Local browser draft saving
- Photo/PDF extraction preview with explicit approval before rows are added
- Official `.xlsx` export with merged specification rows, formulas, Book Antiqua formatting, A:P borders and print setup

## AI extraction setup

Set a Gemini API key before starting the server:

```powershell
$env:GEMINI_API_KEY = "your-key"
python server.py
```

The upload endpoint returns preview JSON only; it does not edit the workbook until the user clicks **Approve & Add to Excel**. Never commit the API key to source control.

## Verification

```powershell
python -m unittest -v test_app.py
```

The app is intended for localhost use. Add authentication and explicit deployment settings before exposing it to a network or the internet.
