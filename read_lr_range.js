const { google } = require('googleapis');
const creds = require('./google-credentials.json');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const RANGES = [
  "'Laba Rugi Konsolidasi'!C6:AA9",
  "'Laba Rugi Konsolidasi'!D7:H9", // sekitar baris pendapatan (lihat posisi angka)
  "'Laba Rugi Konsolidasi'!G7:G7", // Februari untuk Mesin (Pendapatan Mesin)
  "'Laba Rugi Konsolidasi'!E8:E8", // Januari untuk Instalasi & Maintenance (Garansi)
  "'Laba Rugi Konsolidasi'!G8:G8", // Februari untuk Instalasi & Maintenance (Garansi)
  "'Laba Rugi Konsolidasi'!E26:E26", // Januari untuk Gaji
  "'Laba Rugi Konsolidasi'!G26:G26", // Februari untuk Gaji
];

async function main() {
  const auth = new google.auth.GoogleAuth({
    credentials: creds,
    scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'],
  });

  const sheets = google.sheets({ version: 'v4', auth });
  const res = await sheets.spreadsheets.values.batchGet({
    spreadsheetId: SPREADSHEET_ID,
    ranges: RANGES,
    valueRenderOption: 'UNFORMATTED_VALUE',
  });

  for (const vr of res.data.valueRanges || []) {
    console.log('Read range:', vr.range);
    console.log(JSON.stringify(vr.values || [], null, 2));
  }
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
