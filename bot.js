// ============================================================
// DAxtro Financial Consolidation Bot
// Telegram Bot + Gemini AI Engine
// ============================================================

require('dotenv').config();
const TelegramBot = require('node-telegram-bot-api');
const { GoogleGenerativeAI } = require('@google/generative-ai');
const XLSX = require('xlsx');
const fs = require('fs');
const path = require('path');
const axios = require('axios');
const { consolidateReports } = require('./consolidator');
const { clearGoogleSheets } = require('./sheets-writer');

// ─── Init ────────────────────────────────────────────────────
const bot = new TelegramBot(process.env.TELEGRAM_BOT_TOKEN, { polling: true });
const genAI = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);
const model = genAI.getGenerativeModel({ model: 'gemini-1.5-flash' });

// ID Telegram koordinator yang boleh menjalankan /reset (isi di .env)
// Cara cari ID kamu: chat @userinfobot di Telegram
const ADMIN_IDS = (process.env.ADMIN_TELEGRAM_ID || '')
  .split(',')
  .map(s => s.trim())
  .filter(Boolean);

function isAdmin(msg) {
  if (ADMIN_IDS.length === 0) return true; // jika belum diset, izinkan semua (backward compat)
  return ADMIN_IDS.includes(String(msg.from?.id));
}

const UPLOAD_DIR = path.join(__dirname, 'uploads');
const OUTPUT_DIR = path.join(__dirname, 'outputs');
[UPLOAD_DIR, OUTPUT_DIR].forEach(d => fs.mkdirSync(d, { recursive: true }));

// ─── State: simpan file per bulan (global, bukan per chatId) ────
// uploadedFiles[bulanKey] = { mahardika: path, naradipta: path, pastika: path }
const uploadedFiles = {};

function getBulanKey() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, '0')}`;
}

function getState() {
  const key = getBulanKey();
  if (!uploadedFiles[key]) uploadedFiles[key] = {};
  return uploadedFiles[key];
}

// Restore state dari file yang sudah ada di disk
function restoreStateFromDisk() {
  const key = getBulanKey();
  if (!uploadedFiles[key]) uploadedFiles[key] = {};
  const pattern = new RegExp(`_(${key})_(mahardika|naradipta|pastika)\.xlsx$`);
  try {
    fs.readdirSync(UPLOAD_DIR).forEach(file => {
      const match = file.match(pattern);
      if (match) {
        const perusahaan = match[2];
        uploadedFiles[key][perusahaan] = path.join(UPLOAD_DIR, file);
        console.log(`[Restore] ${perusahaan}: ${file}`);
      }
    });
  } catch (e) {
    console.error('[Restore] Gagal membaca uploads dir:', e.message);
  }
}
restoreStateFromDisk();

// ─── Helper: download file dari Telegram ─────────────────────
async function downloadFile(fileId, destPath) {
  const fileInfo = await bot.getFile(fileId);
  const url = `https://api.telegram.org/file/bot${process.env.TELEGRAM_BOT_TOKEN}/${fileInfo.file_path}`;
  const response = await axios({ url, method: 'GET', responseType: 'stream' });
  const writer = fs.createWriteStream(destPath);
  response.data.pipe(writer);
  return new Promise((res, rej) => {
    writer.on('finish', res);
    writer.on('error', rej);
  });
}

// ─── Validasi file Excel ──────────────────────────────────────
function validateExcel(filePath, perusahaan) {
  const wb = XLSX.readFile(filePath);
  const sheets = wb.SheetNames;

  const requiredSheets = {
    mahardika: ['Laba Rugi Mahardika', 'Neraca Mahardika'],
    naradipta: ['Laba Rugi Naradipta', 'Neraca Naradipta'],
    pastika:   ['Laba Rugi Pastika',   'Neraca Pastika'],
  };

  const required = requiredSheets[perusahaan] || [];
  const missing = required.filter(s => !sheets.includes(s));

  if (missing.length > 0) {
    return { valid: false, reason: `Sheet wajib tidak ditemukan: ${missing.join(', ')}` };
  }
  return { valid: true };
}

// ─── Kirim status upload ──────────────────────────────────────
function statusMessage(state) {
  const icon = (v) => v ? '✅' : '⬜';
  return (
    `📊 *Status Upload Bulan Ini*\n\n` +
    `${icon(state.mahardika)} PT Pandu Mahardika Perdana\n` +
    `${icon(state.naradipta)} PT Pandu Naradipta Danendra\n` +
    `${icon(state.pastika)}  PT Pastika Niscala Dananjaya\n\n` +
    (state.mahardika && state.naradipta && state.pastika
      ? `✨ Semua file sudah diupload! Ketik /konsolidasi untuk memproses.`
      : `⏳ Masih menunggu upload dari perusahaan yang belum.`)
  );
}

// ─── /start ───────────────────────────────────────────────────
bot.onText(/\/start/, (msg) => {
  const chatId = msg.chat.id;
  bot.sendMessage(chatId,
    `🏢 *DAxtro Financial Consolidation Bot*\n\n` +
    `Bot ini membantu konsolidasi laporan keuangan 3 PT secara otomatis.\n\n` +
    `📌 *Cara upload:*\n` +
    `• /upload\\_pt1 — PT Pandu Mahardika Perdana\n` +
    `• /upload\\_pt2 — PT Pandu Naradipta Danendra\n` +
    `• /upload\\_pt3 — PT Pastika Niscala Dananjaya\n\n` +
    `📌 *Setelah semua file diupload:*\n` +
    `• /konsolidasi — Proses & generate laporan\n` +
    `• /status — Cek status upload\n` +
    `• /reset — Hapus upload bulan ini`,
    { parse_mode: 'Markdown' }
  );
});

// ─── /status ─────────────────────────────────────────────────
bot.onText(/\/status/, (msg) => {
  const state = getState();
  bot.sendMessage(msg.chat.id, statusMessage(state), { parse_mode: 'Markdown' });
});

// ─── /reset ──────────────────────────────────────────────────
bot.onText(/\/reset/, async (msg) => {
  const chatId = msg.chat.id;
  if (!isAdmin(msg)) {
    bot.sendMessage(chatId, '⛔ Hanya koordinator yang boleh melakukan /reset.');
    return;
  }

  const key = getBulanKey();
  uploadedFiles[key] = {};

  const sentMsg = await bot.sendMessage(chatId, '🔄 Mereset upload & data Google Sheets...');

  try {
    const cleared = await clearGoogleSheets();
    bot.editMessageText(
      `✅ Reset selesai!\n\n• Status upload bulan ini dikosongkan\n• ${cleared} sel data di Google Sheets dihapus\n• Baris total/summary tetap utuh (diisi otomatis oleh rumus)`,
      { chat_id: chatId, message_id: sentMsg.message_id }
    );
  } catch (err) {
    console.error('[Reset] Gagal reset Sheets:', err.message);
    bot.editMessageText(
      `⚠️ Status upload direset, tapi gagal menghapus data di Sheets:\n${err.message}`,
      { chat_id: chatId, message_id: sentMsg.message_id }
    );
  }
});

// ─── Handler upload per PT ────────────────────────────────────
const uploadHandlers = {
  '/upload_pt1': 'mahardika',
  '/upload_pt2': 'naradipta',
  '/upload_pt3': 'pastika',
};

const ptNames = {
  mahardika: 'PT Pandu Mahardika Perdana',
  naradipta: 'PT Pandu Naradipta Danendra',
  pastika:   'PT Pastika Niscala Dananjaya',
};

// Simpan sesi menunggu file
const waitingUpload = {}; // chatId -> perusahaan

Object.entries(uploadHandlers).forEach(([cmd, perusahaan]) => {
  bot.onText(new RegExp(cmd.replace('_', '\\_')), (msg) => {
    const chatId = msg.chat.id;
    waitingUpload[chatId] = perusahaan;
    bot.sendMessage(chatId,
      `📎 Silakan kirim file Excel (.xlsx) untuk *${ptNames[perusahaan]}*.\n\n` +
      `File harus mengandung sheet:\n` +
      `• Laba Rugi ${perusahaan.charAt(0).toUpperCase() + perusahaan.slice(1)}\n` +
      `• Neraca ${perusahaan.charAt(0).toUpperCase() + perusahaan.slice(1)}`,
      { parse_mode: 'Markdown' }
    );
  });
});

// ─── Terima dokumen ───────────────────────────────────────────
bot.on('document', async (msg) => {
  const chatId = msg.chat.id;
  const perusahaan = waitingUpload[chatId];

  if (!perusahaan) {
    return bot.sendMessage(chatId,
      '❓ Gunakan /upload\\_pt1, /upload\\_pt2, atau /upload\\_pt3 terlebih dahulu sebelum mengirim file.',
      { parse_mode: 'Markdown' }
    );
  }

  const doc = msg.document;
  if (!doc.file_name.endsWith('.xlsx')) {
    return bot.sendMessage(chatId, '❌ Format file tidak valid. Hanya file `.xlsx` yang diterima.');
  }

  const sentMsg = await bot.sendMessage(chatId, `⏳ Memvalidasi file untuk ${ptNames[perusahaan]}...`);

  try {
    const key = getBulanKey();
    const destPath = path.join(UPLOAD_DIR, `${chatId}_${key}_${perusahaan}.xlsx`);
    await downloadFile(doc.file_id, destPath);

    // Validasi sheet
    const validation = validateExcel(destPath, perusahaan);
    if (!validation.valid) {
      fs.unlinkSync(destPath);
      return bot.editMessageText(
        `❌ *Validasi Gagal*\n\n${validation.reason}\n\nPastikan file mengandung sheet yang benar.`,
        { chat_id: chatId, message_id: sentMsg.message_id, parse_mode: 'Markdown' }
      );
    }

    const state = getState();
    state[perusahaan] = destPath;
    delete waitingUpload[chatId];

    await bot.editMessageText(
      `✅ *File diterima!*\n\n` +
      `Perusahaan: ${ptNames[perusahaan]}\n` +
      `File: ${doc.file_name}\n\n` +
      statusMessage(state),
      { chat_id: chatId, message_id: sentMsg.message_id, parse_mode: 'Markdown' }
    );
  } catch (err) {
    console.error(err);
    bot.editMessageText(
      `❌ Terjadi kesalahan saat memproses file: ${err.message}`,
      { chat_id: chatId, message_id: sentMsg.message_id }
    );
  }
});

// ─── /konsolidasi ─────────────────────────────────────────────
bot.onText(/\/konsolidasi/, async (msg) => {
  const chatId = msg.chat.id;
  const state = getState();

  const missing = ['mahardika', 'naradipta', 'pastika'].filter(pt => !state[pt]);
  if (missing.length > 0) {
    return bot.sendMessage(chatId,
      `⚠️ Belum semua file diupload.\n\nMasih kurang:\n${missing.map(m => `• ${ptNames[m]}`).join('\n')}`,
      { parse_mode: 'Markdown' }
    );
  }

  const sentMsg = await bot.sendMessage(chatId,
    `🤖 *AI Engine sedang memproses...*\n\n` +
    `1️⃣ Membaca laporan keuangan 3 PT...\n` +
    `2️⃣ Normalisasi akun ke COA template...\n` +
    `3️⃣ Konsolidasi data...\n` +
    `4️⃣ Menulis ke Google Sheets template...\n\n` +
    `⏳ Mohon tunggu...`,
    { parse_mode: 'Markdown' }
  );

  try {
    const key = getBulanKey();

    // Proses konsolidasi dengan Gemini → tulis ke Google Sheets
    const result = await consolidateReports(
      { mahardika: state.mahardika, naradipta: state.naradipta, pastika: state.pastika },
      null,
      model
    );

    await bot.editMessageText(
      `✅ *Konsolidasi Selesai\\!*\n\n` +
      `📊 Ringkasan ${key}:\n\n` +
      `💰 *Laba Rugi Konsolidasi:*\n` +
      `• Total Pendapatan: ${formatRp(result.summary.totalPendapatan)}\n` +
      `• Total Beban Pokok: ${formatRp(result.summary.totalHPP)}\n` +
      `• Laba Kotor: ${formatRp(result.summary.labaKotor)}\n` +
      `• Total Beban Operasional: ${formatRp(result.summary.totalBebanOps)}\n` +
      `• Laba Bersih: ${formatRp(result.summary.labaBersih)}\n\n` +
      `🏦 *Neraca Konsolidasi:*\n` +
      `• Total Aset: ${formatRp(result.summary.totalAset)}\n` +
      `• Total Liabilitas: ${formatRp(result.summary.totalLiabilitas)}\n` +
      `• Total Ekuitas: ${formatRp(result.summary.totalEkuitas)}\n\n` +
      `📄 [Buka Google Sheets Template](${result.sheetsUrl})`,
      { chat_id: chatId, message_id: sentMsg.message_id, parse_mode: 'Markdown' }
    );

  } catch (err) {
    console.error(err);
    bot.editMessageText(
      `❌ *Proses gagal*\n\n${err.message}`,
      { chat_id: chatId, message_id: sentMsg.message_id, parse_mode: 'Markdown' }
    );
  }
});

// ─── /help ───────────────────────────────────────────────────
bot.onText(/\/help/, (msg) => {
  bot.sendMessage(msg.chat.id,
    `📋 *Panduan DAxtro Bot*\n\n` +
    `*Perintah:*\n` +
    `/start — Tampilkan menu utama\n` +
    `/upload\\_pt1 — Upload laporan PT Mahardika\n` +
    `/upload\\_pt2 — Upload laporan PT Naradipta\n` +
    `/upload\\_pt3 — Upload laporan PT Pastika\n` +
    `/status — Cek file yang sudah diupload\n` +
    `/konsolidasi — Proses laporan konsolidasi\n` +
    `/reset — Reset upload bulan ini\n` +
    `/help — Tampilkan panduan ini\n\n` +
    `*Format file:*\n` +
    `• File harus berformat .xlsx\n` +
    `• Harus mengandung sheet Laba Rugi & Neraca per perusahaan\n\n` +
    `*Alur kerja:*\n` +
    `1. Upload file 3 PT (pt1, pt2, pt3)\n` +
    `2. Jalankan /konsolidasi\n` +
    `3. Terima hasil Excel konsolidasi`,
    { parse_mode: 'Markdown' }
  );
});

// ─── Helper format Rupiah ─────────────────────────────────────
function formatRp(value) {
  if (!value && value !== 0) return 'N/A';
  const num = Number(value);
  if (isNaN(num)) return 'N/A';
  const abs = Math.abs(num);
  let str;
  if (abs >= 1e12) str = `Rp ${(num / 1e12).toFixed(2)} T`;
  else if (abs >= 1e9) str = `Rp ${(num / 1e9).toFixed(2)} M`;
  else if (abs >= 1e6) str = `Rp ${(num / 1e6).toFixed(2)} jt`;
  else str = `Rp ${num.toLocaleString('id-ID')}`;
  return num < 0 ? `(${str.replace('Rp -', 'Rp ')})` : str;
}

console.log('🤖 DAxtro Consolidation Bot is running...');
