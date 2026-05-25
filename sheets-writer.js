// ============================================================
// sheets-writer.js — Tulis hasil konsolidasi ke Google Sheets template
// ============================================================

const { google } = require('googleapis');
const path = require('path');
const fs   = require('fs');

const SPREADSHEET_ID = '1wyHnyXmgOEtyniQIubDthN51SZ1Y89k4_8lLkJHBDJk';
const SHEET_LR       = 'Laba Rugi Konsolidasi';
const SHEET_NR       = 'Neraca Konsolidasi';

const BULAN = ['Januari','Februari','Maret','April','Mei','Juni',
               'Juli','Agustus','September','Oktober','November','Desember'];

// ─── Autentikasi via Service Account ─────────────────────────
function getAuth() {
  const credPath = process.env.GOOGLE_CREDENTIALS_PATH || path.join(__dirname, 'google-credentials.json');
  if (!fs.existsSync(credPath)) {
    throw new Error(`File credentials tidak ditemukan: ${credPath}\nIsi GOOGLE_CREDENTIALS_PATH di .env`);
  }
  const credentials = JSON.parse(fs.readFileSync(credPath, 'utf8'));
  return new google.auth.GoogleAuth({
    credentials,
    scopes: ['https://www.googleapis.com/auth/spreadsheets'],
  });
}

// ─── Baca seluruh isi satu sheet ──────────────────────────────
async function readSheet(sheets, sheetName) {
  // Request a fixed larger range to avoid Sheets API trimming trailing empty columns
  const res = await sheets.spreadsheets.values.get({
    spreadsheetId: SPREADSHEET_ID,
    // Use a wider range so month columns beyond Z (AA, AB, ...) are included
    range: `'${sheetName}'!A1:AZ200`,
  });
  return res.data.values || [];
}

// ─── Helpers: deteksi header tanggal/bulan di baris header ───
function headerCellToMonth(cell) {
  if (!cell) return null;
  // Jika sudah berupa Date
  if (Object.prototype.toString.call(cell) === '[object Date]' || cell instanceof Date) {
    const m = cell.getMonth();
    return ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'][m];
  }
  const s = String(cell).trim();
  const lower = s.toLowerCase();

  // Nama bulan lengkap (Indonesia / English)
  const fullMap = {
    'januari': 'Januari',
    'februari': 'Februari',
    'maret': 'Maret',
    'april': 'April',
    'mei': 'Mei',
    'juni': 'Juni',
    'juli': 'Juli',
    'agustus': 'Agustus',
    'september': 'September',
    'oktober': 'Oktober',
    'november': 'November',
    'desember': 'Desember',
    'january': 'Januari',
    'february': 'Februari',
    'march': 'Maret',
    'april': 'April',
    'may': 'Mei',
    'june': 'Juni',
    'july': 'Juli',
    'august': 'Agustus',
    'september': 'September',
    'october': 'Oktober',
    'november': 'November',
    'december': 'Desember',
  };
  if (fullMap[lower]) return fullMap[lower];
  // Coba cari month abbreviation (Jan, Feb, Mar, Apr, Mei, Jun, Jul, Aug/Agu, Sep, Oct/Okt, Nov, Dec/Des)
  const map = {
    jan: 'Januari', feb: 'Februari', mar: 'Maret', apr: 'April', may: 'Mei', mei: 'Mei',
    jun: 'Juni', jul: 'Juli', aug: 'Agustus', agu: 'Agustus', sep: 'September', oct: 'Oktober', okt: 'Oktober',
    nov: 'November', dec: 'Desember', des: 'Desember'
  };
  const m = s.match(/\b(Jan|Feb|Mar|Apr|May|Mei|Jun|Jul|Aug|Agu|Sep|Oct|Okt|Nov|Dec|Des)\b/i);
  if (m) {
    const key = m[0].toLowerCase();
    return map[key] || null;
  }
  // Coba parse format angka seperti '31-01-25' atau '31/01/2025'
  const m2 = s.match(/\b(0?[1-9]|[12][0-9]|3[01])[\-\/]?(0?[1-9]|1[012])[\-\/]?(\d{2,4})\b/);
  if (m2) {
    const monthIndex = Number(m2[2]) - 1;
    return ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'][monthIndex];
  }
  return null;
}

function detectDateColumns(rows, startRow = 0) {
  for (let i = startRow; i < Math.min(startRow + 10, rows.length); i++) {
    const row = rows[i] || [];
    const colMap = {};
    for (let c = 0; c < row.length; c++) {
      const mon = headerCellToMonth(row[c]);
      if (mon) colMap[mon] = c;
    }
    if (Object.keys(colMap).length > 0) return { headerRowIdx: i, colMap };
  }
  return { headerRowIdx: -1, colMap: {} };
}

function colLetter(n) {
  let s = '';
  n += 1; // 1-based
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function findRowForName(rowMap, targetName) {
  if (!targetName) return undefined;
  const key = targetName.trim().toLowerCase().replace(/\s+/g, ' ');
  if (rowMap[key] !== undefined) return rowMap[key];

  // contains
  for (const k of Object.keys(rowMap)) {
    if (k.includes(key) || key.includes(k)) return rowMap[k];
  }

  // token overlap
  const targetTokens = new Set(key.split(' '));
  let best = { score: 0, row: undefined };
  for (const k of Object.keys(rowMap)) {
    const tokens = k.split(' ');
    let score = 0;
    for (const t of tokens) if (targetTokens.has(t)) score++;
    if (score > best.score) best = { score, row: rowMap[k] };
  }
  return best.score > 0 ? best.row : undefined;
}

function findRowForNameVerbose(rowMap, targetName) {
  if (!targetName) return { row: undefined, method: null, matchedKey: null };
  const key = targetName.trim().toLowerCase().replace(/\s+/g, ' ');
  if (rowMap[key] !== undefined) return { row: rowMap[key], method: 'exact', matchedKey: key };

  for (const k of Object.keys(rowMap)) {
    if (k.includes(key) || key.includes(k)) return { row: rowMap[k], method: 'contains', matchedKey: k };
  }

  const targetTokens = new Set(key.split(' '));
  let best = { score: 0, row: undefined, matchedKey: null };
  for (const k of Object.keys(rowMap)) {
    const tokens = k.split(' ');
    let score = 0;
    for (const t of tokens) if (targetTokens.has(t)) score++;
    if (score > best.score) best = { score, row: rowMap[k], matchedKey: k };
  }
  return best.score > 0 ? { row: best.row, method: 'token', matchedKey: best.matchedKey } : { row: undefined, method: null, matchedKey: null };
}

// ─── Tulis Laba Rugi ke Google Sheets ────────────────────────
async function writeLabaRugi(sheets, labaRugiData, bulanLabel) {
  const rows = await readSheet(sheets, SHEET_LR);

  // Temukan baris header yang berisi tanggal/bulan
  const { headerRowIdx, colMap } = detectDateColumns(rows);
  if (headerRowIdx < 0 || Object.keys(colMap).length === 0) {
    throw new Error(`Header bulan (tanggal seperti 31-Jan-25) tidak ditemukan di sheet "${SHEET_LR}".\nPastikan template memiliki baris header tanggal/bulan.`);
  }
  console.log('[DEBUG][LR] headerRowIdx=', headerRowIdx, 'colMapKeys=', Object.keys(colMap));
  console.log('[DEBUG][LR] first10rows=', JSON.stringify(rows.slice(0,10))); 

  // Temukan kolom deskripsi akun: cari header 'Deskripsi', fallback ke kolom sebelum bulan pertama
  const headerRow   = rows[headerRowIdx] || [];
  let namaColIdx = headerRow.findIndex(cell => cell && String(cell).toLowerCase().includes('deskripsi'));
  if (namaColIdx < 0) {
    const minMonthIdx = Math.min(...Object.values(colMap));
    namaColIdx = Math.max(0, minMonthIdx - 1);
  }

  // Bangun map { normalisasiNamaAkun -> rowIndex (0-based) }
  const rowMap = {};
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const cell = rows[r]?.[namaColIdx];
    if (!cell) continue;
    const key = String(cell).trim().toLowerCase().replace(/\s+/g, ' ');
    rowMap[key] = r;
  }

  // Load existing mapping jika ada (mapping.json)
  let mapping = {};
  try {
    const mpath = path.join(__dirname, 'mapping.json');
    if (fs.existsSync(mpath)) mapping = JSON.parse(fs.readFileSync(mpath, 'utf8'))?.laba_rugi || {};
  } catch (e) { mapping = {}; }

  // Buat daftar update
  const updates = [];


  for (const [kode, d] of Object.entries(labaRugiData)) {
    const namaTarget = d.nama.toLowerCase().replace(/\s+/g, ' ');
    // cek mapping eksplisit dulu
    let rowIdx = mapping[kode];
    if (rowIdx === undefined) {
      const match = findRowForNameVerbose(rowMap, namaTarget);
      rowIdx = match.row;
      if (rowIdx === undefined) {
        console.warn(`[Sheets][LR] Tidak menemukan baris untuk akun: "${d.nama}"`);
        continue;
      } else {
        console.log(`[Sheets][LR] Cocokkan "${d.nama}" -> row ${rowIdx} (method: ${match.method}, key: ${match.matchedKey})`);
      }
    } else {
      console.log(`[Sheets][LR] Menggunakan mapping eksplisit untuk "${d.nama}" -> row ${rowIdx}`);
    }

    for (const [bln, colIdx] of Object.entries(colMap)) {
      // Pastikan nilai yang dikirim adalah Number (Sheets menerima angka lebih konsisten)
      let nilai = d.nilaiPerBulan?.[bln] ?? 0;
      if (typeof nilai === 'string') {
        nilai = Number(String(nilai).replace(/\./g, '').replace(/,/g, '.')) || 0;
      }
      nilai = Number(nilai) || 0;
      const cell  = `'${SHEET_LR}'!${colLetter(colIdx)}${rowIdx + 1}`;

      if (process.env.DEBUG_LR_WRITE === '1' && (kode === 'P002' || kode === 'P003' || kode === 'P001') && (bln === 'Januari' || bln === 'Februari')) {
        console.log(`[DEBUG][LR][WRITE] kode=${kode} nama="${d.nama}" bln=${bln} -> ${cell} nilai=${nilai}`);
      }

      updates.push({ range: cell, values: [[nilai]] });
    }
  }

  if (updates.length === 0) {
    console.warn('[Sheets] Tidak ada baris Laba Rugi yang cocok dengan template. Cek nama akun di template.');
    return 0;
  }
  console.log(`[DEBUG][LR] codes=${Object.keys(labaRugiData).length} months=${Object.keys(colMap).length} updates=${updates.length}`);

  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      valueInputOption: 'USER_ENTERED',
      data: updates,
    },
  });

  console.log(`[Sheets] Laba Rugi: ${updates.length} sel diperbarui`);
  return updates.length;
}

// ─── Tulis Neraca ke Google Sheets ───────────────────────────
async function writeNeraca(sheets, neracaData, bulanLabel) {
  const rows = await readSheet(sheets, SHEET_NR);

  // Deteksi kolom tanggal di template neraca (kita tulis ke kolom bulan saat ini)
  const { headerRowIdx, colMap } = detectDateColumns(rows);
  if (headerRowIdx < 0 || Object.keys(colMap).length === 0) {
    throw new Error(`Header tanggal tidak ditemukan di sheet "${SHEET_NR}". Pastikan template neraca memiliki header tanggal.`);
  }

  // Temukan kolom deskripsi akun untuk neraca juga
  const headerRowN = rows[headerRowIdx] || [];
  let namaColIdx = headerRowN.findIndex(cell => cell && String(cell).toLowerCase().includes('deskripsi'));
  if (namaColIdx < 0) {
    const minMonthIdx = Math.min(...Object.values(colMap));
    namaColIdx = Math.max(0, minMonthIdx - 1);
  }

  // Bangun rowMap
  const rowMap = {};
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const cell = rows[r]?.[namaColIdx];
    if (!cell) continue;
    const key = String(cell).trim().toLowerCase().replace(/\s+/g, ' ');
    rowMap[key] = r;
  }

  const updates = [];

  // Kita akan menulis nilai per-bulan: colMap adalah mapping { 'Januari': idx, ... }
  const monthCols = Object.entries(colMap).map(([bln, idx]) => ({ bln, idx }));

  // Load existing mapping jika ada
  let mapping = {};
  try {
    const mpath = path.join(__dirname, 'mapping.json');
    if (fs.existsSync(mpath)) mapping = JSON.parse(fs.readFileSync(mpath, 'utf8'))?.neraca || {};
  } catch (e) { mapping = {}; }

  for (const [kode, d] of Object.entries(neracaData)) {
    const namaTarget = d.nama.toLowerCase().replace(/\s+/g, ' ');
    let rowIdx = mapping[kode];
    if (rowIdx === undefined) {
      const match = findRowForNameVerbose(rowMap, namaTarget);
      rowIdx = match.row;
      if (rowIdx === undefined) {
        console.warn(`[Sheets][NR] Tidak menemukan baris untuk akun: "${d.nama}"`);
        continue;
      } else {
        console.log(`[Sheets][NR] Cocokkan "${d.nama}" -> row ${rowIdx} (method: ${match.method}, key: ${match.matchedKey})`);
      }
    } else {
      console.log(`[Sheets][NR] Menggunakan mapping eksplisit untuk "${d.nama}" -> row ${rowIdx}`);
    }

    // Jika neracaData memiliki nilaiPerBulan, tulis per bulan ke kolom sesuai
    const nilaiPerBulan = d.nilaiPerBulan || {};
    for (const mc of monthCols) {
      const nilaiRaw = nilaiPerBulan[mc.bln] ?? 0;
      let nilai = nilaiRaw;
      if (typeof nilai === 'string') nilai = Number(String(nilai).replace(/\./g,'').replace(/,/g,'.')) || 0;
      nilai = Number(nilai) || 0;
      const cell = `'${SHEET_NR}'!${colLetter(mc.idx)}${rowIdx + 1}`;
      updates.push({ range: cell, values: [[nilai]] });
    }
  }

  // Baris agregat (Jumlah ..., JUMLAH ASET, dll) sudah ada rumus di template — bot tidak perlu mengisinya.

  if (updates.length === 0) {
    console.warn('[Sheets] Tidak ada baris Neraca yang cocok dengan template. Cek nama akun di template.');
    return 0;
  }

  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: {
      valueInputOption: 'USER_ENTERED',
      data: updates,
    },
  });

  console.log(`[Sheets] Neraca: ${updates.length} sel diperbarui`);
  return updates.length;
}

// ─── Main export ──────────────────────────────────────────────
async function writeToGoogleSheets(labaRugiData, neracaData, bulanLabel) {
  const auth   = getAuth();
  const sheets = google.sheets({ version: 'v4', auth });

  const lrCount = await writeLabaRugi(sheets, labaRugiData, bulanLabel);
  const nrCount = await writeNeraca(sheets, neracaData, bulanLabel);

  return {
    url: `https://docs.google.com/spreadsheets/d/${SPREADSHEET_ID}/edit`,
    lrCount,
    nrCount,
  };
}

module.exports = { writeToGoogleSheets };

// ─── Analisis template: berikan saran mapping antara COA dan baris template ──
async function analyzeTemplateMappings() {
  const { COA_LABA_RUGI, COA_NERACA } = require('./consolidator');
  const auth = getAuth();
  const sheets = google.sheets({ version: 'v4', auth });

  const out = { laba_rugi: [], neraca: [] };

  // helper to build rowMap for a sheet
  async function buildRowMap(sheetName) {
    const rows = await readSheet(sheets, sheetName);
    const { headerRowIdx, colMap } = detectDateColumns(rows);
    const headerRow = rows[headerRowIdx] || [];
    let namaColIdx = headerRow.findIndex(cell => cell && String(cell).toLowerCase().includes('deskripsi'));
    if (namaColIdx < 0) {
      const minMonthIdx = Object.values(colMap).length ? Math.min(...Object.values(colMap)) : 2;
      namaColIdx = Math.max(0, minMonthIdx - 1);
    }
    const rowMap = {};
    for (let r = headerRowIdx + 1; r < rows.length; r++) {
      const cell = rows[r]?.[namaColIdx];
      if (!cell) continue;
      const key = String(cell).trim().toLowerCase().replace(/\s+/g, ' ');
      rowMap[key] = r;
    }
    return { rowMap, rows, headerRowIdx, colMap };
  }

  const lrInfo = await buildRowMap(SHEET_LR);
  const nrInfo = await buildRowMap(SHEET_NR);

  function scoreMatch(a, b) {
    const at = a.split(' ');
    const bt = b.split(' ');
    let score = 0;
    for (const x of at) if (bt.includes(x)) score++;
    return score;
  }

  for (const coa of COA_LABA_RUGI) {
    const name = coa.nama.toLowerCase().replace(/\s+/g, ' ');
    const candidates = Object.keys(lrInfo.rowMap).map(k => ({ key: k, row: lrInfo.rowMap[k], score: scoreMatch(name, k) }));
    candidates.sort((a,b)=>b.score-a.score);
    out.laba_rugi.push({ kode: coa.kode, nama: coa.nama, best: candidates.slice(0,5) });
  }

  for (const coa of COA_NERACA) {
    const name = coa.nama.toLowerCase().replace(/\s+/g, ' ');
    const candidates = Object.keys(nrInfo.rowMap).map(k => ({ key: k, row: nrInfo.rowMap[k], score: scoreMatch(name, k) }));
    candidates.sort((a,b)=>b.score-a.score);
    out.neraca.push({ kode: coa.kode, nama: coa.nama, best: candidates.slice(0,5) });
  }

  const outPath = path.join(__dirname, 'mapping_suggestions.json');
  fs.writeFileSync(outPath, JSON.stringify(out, null, 2), 'utf8');
  console.log('Mapping suggestions written to', outPath);
  return out;
}

module.exports.analyzeTemplateMappings = analyzeTemplateMappings;

// Terapkan saran mapping otomatis ke file mapping.json
function applyMappings(threshold = 2) {
  const suggPath = path.join(__dirname, 'mapping_suggestions.json');
  if (!fs.existsSync(suggPath)) throw new Error('mapping_suggestions.json belum ada. Jalankan analyzeTemplateMappings() terlebih dahulu.');
  const suggestions = JSON.parse(fs.readFileSync(suggPath, 'utf8'));
  const mapping = { laba_rugi: {}, neraca: {} };

  for (const e of suggestions.laba_rugi || []) {
    const best = (e.best || [])[0];
    if (best && typeof best.score === 'number' && best.score >= threshold) mapping.laba_rugi[e.kode] = best.row;
  }
  for (const e of suggestions.neraca || []) {
    const best = (e.best || [])[0];
    if (best && typeof best.score === 'number' && best.score >= threshold) mapping.neraca[e.kode] = best.row;
  }

  const outPath = path.join(__dirname, 'mapping.json');
  fs.writeFileSync(outPath, JSON.stringify(mapping, null, 2), 'utf8');
  console.log('Applied mappings saved to', outPath);
  return mapping;
}

module.exports.applyMappings = applyMappings;

// ─── Reset: kosongkan semua sel data di Google Sheets ────────
function buildClearUpdates(sheetName, rows, { headerRowIdx, colMap }, coaList, mappingKey) {
  if (headerRowIdx < 0 || Object.keys(colMap).length === 0) return [];

  const headerRow = rows[headerRowIdx] || [];
  let namaColIdx = headerRow.findIndex(c => c && String(c).toLowerCase().includes('deskripsi'));
  if (namaColIdx < 0) {
    const minMonthIdx = Math.min(...Object.values(colMap));
    namaColIdx = Math.max(0, minMonthIdx - 1);
  }

  const rowMap = {};
  for (let r = headerRowIdx + 1; r < rows.length; r++) {
    const cell = rows[r]?.[namaColIdx];
    if (!cell) continue;
    rowMap[String(cell).trim().toLowerCase().replace(/\s+/g, ' ')] = r;
  }

  let mapping = {};
  try {
    const mpath = path.join(__dirname, 'mapping.json');
    if (fs.existsSync(mpath)) mapping = JSON.parse(fs.readFileSync(mpath, 'utf8'))?.[mappingKey] || {};
  } catch (e) { mapping = {}; }

  const updates = [];
  for (const coa of coaList) {
    let rowIdx = mapping[coa.kode];
    if (rowIdx === undefined) {
      rowIdx = findRowForName(rowMap, coa.nama.toLowerCase().replace(/\s+/g, ' '));
    }
    if (rowIdx === undefined) continue;

    for (const [, colIdx] of Object.entries(colMap)) {
      updates.push({ range: `'${sheetName}'!${colLetter(colIdx)}${rowIdx + 1}`, values: [['']] });
    }
  }
  return updates;
}

async function clearGoogleSheets() {
  const { COA_LABA_RUGI, COA_NERACA } = require('./consolidator');
  const auth   = getAuth();
  const sheets = google.sheets({ version: 'v4', auth });

  const lrRows   = await readSheet(sheets, SHEET_LR);
  const lrDates  = detectDateColumns(lrRows);
  const lrUpdates = buildClearUpdates(SHEET_LR, lrRows, lrDates, COA_LABA_RUGI, 'laba_rugi');

  const nrRows   = await readSheet(sheets, SHEET_NR);
  const nrDates  = detectDateColumns(nrRows);
  const nrUpdates = buildClearUpdates(SHEET_NR, nrRows, nrDates, COA_NERACA, 'neraca');

  const allUpdates = [...lrUpdates, ...nrUpdates];
  if (allUpdates.length === 0) {
    console.warn('[Sheets][Reset] Tidak ada sel yang bisa direset.');
    return 0;
  }

  await sheets.spreadsheets.values.batchUpdate({
    spreadsheetId: SPREADSHEET_ID,
    requestBody: { valueInputOption: 'USER_ENTERED', data: allUpdates },
  });

  console.log(`[Sheets][Reset] ${allUpdates.length} sel dikosongkan.`);
  return allUpdates.length;
}

module.exports.clearGoogleSheets = clearGoogleSheets;
