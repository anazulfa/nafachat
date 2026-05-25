const { google } = require('googleapis');
const fs = require('fs');
const path = require('path');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const CRED = JSON.parse(fs.readFileSync(path.join(__dirname,'google-credentials.json')));
const auth = new google.auth.GoogleAuth({ credentials: CRED, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
(async ()=>{
  const sheets = google.sheets({ version: 'v4', auth });
  for (const sheetName of ['Laba Rugi Konsolidasi','Neraca Konsolidasi']){
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `'${sheetName}'!A1:Z200` });
    const rows = res.data.values || [];
    fs.writeFileSync(path.join(__dirname, `${sheetName.replace(/\s+/g,'_')}.json`), JSON.stringify(rows, null, 2), 'utf8');
    console.log('Wrote', sheetName);
  }
})();