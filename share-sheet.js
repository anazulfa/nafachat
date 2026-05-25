// share-sheet.js — Tambah permission editor ke Google Sheet untuk service account
// Usage: set env GOOGLE_CREDENTIALS_PATH atau letakkan google-credentials.json di folder yang sama

const { google } = require('googleapis');
const fs = require('fs');
const path = require('path');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const TARGET_EMAIL = process.argv[2]; // email service account sebagai argumen

if (!TARGET_EMAIL) {
  console.error('Usage: node share-sheet.js <service-account-email>');
  process.exit(1);
}

function getAuthClient() {
  const credPath = process.env.GOOGLE_CREDENTIALS_PATH || path.join(__dirname, 'google-credentials.json');
  if (!fs.existsSync(credPath)) throw new Error(`File credentials tidak ditemukan: ${credPath}`);
  const credentials = JSON.parse(fs.readFileSync(credPath, 'utf8'));
  return new google.auth.GoogleAuth({
    credentials,
    scopes: ['https://www.googleapis.com/auth/drive'],
  });
}

(async () => {
  try {
    const auth = getAuthClient();
    const drive = google.drive({ version: 'v3', auth });

    // Create permission
    const res = await drive.permissions.create({
      fileId: SPREADSHEET_ID,
      requestBody: {
        type: 'user',
        role: 'writer',
        emailAddress: TARGET_EMAIL,
      },
      sendNotificationEmail: false,
    });

    console.log('Permission created:', res.data);
  } catch (err) {
    console.error('Gagal membuat permission:', err.message);
    process.exit(1);
  }
})();
