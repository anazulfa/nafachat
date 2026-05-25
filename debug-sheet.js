const { google } = require('googleapis');
const fs = require('fs');
const path = require('path');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const CRED = JSON.parse(fs.readFileSync(path.join(__dirname,'google-credentials.json')));
const auth = new google.auth.GoogleAuth({ credentials: CRED, scopes: ['https://www.googleapis.com/auth/spreadsheets.readonly'] });
(async ()=>{
  const sheets = google.sheets({ version: 'v4', auth });
  for (const sheetName of ['Laba Rugi Konsolidasi','Neraca Konsolidasi']){
    console.log('\n--- SHEET:',sheetName,'---');
    const res = await sheets.spreadsheets.values.get({ spreadsheetId: SPREADSHEET_ID, range: `'${sheetName}'!A1:Z80` });
    const rows = res.data.values || [];
    for (let i=0;i<Math.min(rows.length,40);i++){
      console.log(i+1, rows[i]);
    }
  }
})();