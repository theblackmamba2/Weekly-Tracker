# Outstanding Items Tracker (Google Sheets Sync)

A lightweight tracker for outstanding items, synced with a Google Sheet via Apps Script. Built with React + Vite + Tailwind.

## Deploy to Vercel (fastest)

1. Create a new project on Vercel and **Import** this repository (or upload after pushing to GitHub).
2. In **Project → Settings → Environment Variables**, add:
   - `VITE_SHEETS_ENDPOINT` = your Apps Script Web App URL (must end with `/exec`).
3. Deploy. Open the URL and click **Refresh** in the app. The sync badge should show **Synced**.

## Local dev

```bash
npm install
npm run dev
```

Then open the local URL printed in your terminal.

## Google Apps Script (backend)

Create or open a Google Sheet with a tab named `Items`. Put this header row in A1:H1:

```
Item | Importance | Priority | Status | Date Requested | Date of Event | MN Notes | RS Notes
```

In **Extensions → Apps Script**, paste this script and deploy as a **Web App** (Execute as **Me**, access: **Anyone with the link** or **Anyone in your domain**).

```js
const SHEET_ID = "PASTE_YOUR_SHEET_ID";
const SHEET_NAME = "Items";

function _getSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  return ss.getSheetByName(SHEET_NAME);
}

function doGet() {
  const sheet = _getSheet();
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const rows = values.slice(1).map(r => Object.fromEntries(headers.map((h, i) => [h, r[i] ?? ""])));
  return ContentService.createTextOutput(JSON.stringify({ headers, rows }))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader('Access-Control-Allow-Origin', '*');
}

function doPost(e) {
  const sheet = _getSheet();
  const body = JSON.parse(e.postData.contents || '{}');
  const action = body.action || 'replace';
  const headers = body.headers || [];
  const rows = body.rows || [];

  if (action === 'replace') {
    sheet.clearContents();
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    if (rows.length) {
      const matrix = rows.map(r => headers.map(h => r[h] ?? ''));
      sheet.getRange(2,1,matrix.length,headers.length).setValues(matrix);
    }
  }

  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON)
    .setHeader('Access-Control-Allow-Origin', '*');
}
```

## Notes
- Saves are debounced; give it ~1s to push to Sheets.
- The app replaces all rows in the `Items` tab on save.
- Keep other data in separate tabs if needed.
