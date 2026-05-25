const { google } = require('googleapis');
const creds = require('./google-credentials.json');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const RANGE = "'Laba Rugi Konsolidasi'!E8";
const VALUE = 75300000;

async function main() {
  const auth = new google.auth.GoogleAuth({
    credentials: creds,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });

  const sheets = google.sheets({ version: 'v4', auth });

  await sheets.spreadsheets.values.update({
    spreadsheetId: SPREADSHEET_ID,
    range: RANGE,
    valueInputOption: 'RAW',
    requestBody: { values: [[VALUE]] },
  });

  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    range: RANGE,
    valueRenderOption: 'UNFORMATTED_VALUE',
  });

  console.log('Wrote', VALUE, 'to', RANGE);
  console.log('Readback:', JSON.stringify(res.data.values || [], null, 2));
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
