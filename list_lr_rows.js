const { google } = require('googleapis');
const creds = require('./google-credentials.json');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const SHEET = 'Laba Rugi Konsolidasi';

async function main() {
  const auth = new google.auth.GoogleAuth({
    credentials: creds,
    scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'],
  });
  const sheets = google.sheets({ version: 'v4', auth });

  const range = `'${SHEET}'!A1:AA200`;
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range,
    valueRenderOption: 'FORMATTED_VALUE',
  });

  const rows = res.data.values || [];
  // Find header row containing 'Deskripsi'
  let headerRowIdx = -1;
  let descCol = -1;
  for (let r = 0; r < Math.min(rows.length, 30); r++) {
    const row = rows[r] || [];
    const c = row.findIndex((v) => v && String(v).toLowerCase().includes('deskripsi'));
    if (c >= 0) {
      headerRowIdx = r;
      descCol = c;
      break;
    }
  }

  console.log('HeaderRowIdx:', headerRowIdx, 'descCol:', descCol);

  const patterns = [
    /hpp/i,
    /harga\s*pokok/i,
    /beban/i,
    /biaya/i,
    /laba/i,
  ];

  for (let r = Math.max(0, headerRowIdx + 1); r < rows.length; r++) {
    const cell = (rows[r] || [])[descCol];
    if (!cell) continue;
    const s = String(cell);
    if (patterns.some((re) => re.test(s))) {
      console.log(String(r).padStart(3, ' '), '-> sheetRow', String(r + 1).padStart(3, ' '), ':', s);
    }
  }
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
