# Massar Grade Assistant (Paper → Massar Excel)

A simple local web app to help teachers transfer handwritten grades from paper into **Massar `.xlsx`** files without breaking Massar's formatting.

## Features
1. **100% Massar-Safe Excel Handling**: Reads your exported `.xlsx` file, auto-detects student names, Massar codes, and grade columns, and writes only the grade cells back into a copy of your exact original file.
2. **📷 Photo Scanner (AI)**: Upload a photo of your handwritten grade sheet. Uses Gemini Vision API (optional, free API key from [Google AI Studio](https://aistudio.google.com/apikey)) to read handwriting (Arabic/French) and match grades to the Massar student list with confidence badges for quick review.
3. **⌨️ Fast Numpad & Voice Entry (Offline)**: Big one-student-at-a-time card with touch numpad, keyboard shortcuts (`Enter` = next), quick decimals (`.25`, `.5`, `.75`), `ABS`, and **Voice Input** (supports Arabic/Darija, French, and English in Chrome/Edge).
4. **📋 Full Table View**: Searchable table of all students with missing-grade filtering.

## How to Run (Windows)
Double-click **`start.bat`** — it starts the local server and opens the app in your browser at `http://127.0.0.1:8000`.

Or run manually from PowerShell:
```powershell
.\.venv\Scripts\python.exe -m uvicorn server:app --host 127.0.0.1 --port 8000
```
