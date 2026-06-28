# Sales Order Form Web Prototype

This project turns the Google Sheets SOF interface into a browser-based web form.

## What It Does

- Generates a new `SOFYYYY0001` style SOF number.
- Saves records to the Google Sheet datastore after the Apps Script Web App URL is configured.
- Searches existing SOF records by SOF number.
- Edits and deletes saved records.
- Calculates line totals, subtotal, 12% VAT, and grand total.
- Keeps the Apps Script workflow shape: `NEW`, `SAVE`, `EDIT`, and `SUBMIT`.

## Google Sheet Datastore

Datastore spreadsheet:

```text
https://docs.google.com/spreadsheets/d/1wfnkDGz8KABGxCx4njkNX0cR3H2hvarSn0bFh5VtQFI/edit
```

The backend writes to the `Database` sheet using the same column positions as the original Apps Script.

## Connect Save To Sheet

1. Open the datastore Google Sheet.
2. Go to `Extensions > Apps Script`.
3. Paste `google-apps-script/Code.gs` into the Apps Script editor.
4. Run `setupDatabaseSheet` once to create/fill the `Database` headers.
5. Deploy via `Deploy > New deployment > Web app`.
6. Use these deployment settings:
   - Execute as: `Me`
   - Who has access: `Anyone with the link`
7. Copy the Web App URL.
8. Paste it into `config.js` as `appsScriptWebAppUrl`.

## Run

Open with a local server:

```powershell
python -m http.server 8080
```

Then visit `http://localhost:8080`.

## Local Fallback

If `appsScriptWebAppUrl` is blank in `config.js`, the app falls back to browser `localStorage` for testing only.
