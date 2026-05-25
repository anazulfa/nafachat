# DAxtro Financial Consolidation Bot 🤖

Bot Telegram untuk konsolidasi laporan keuangan 3 PT secara otomatis menggunakan **Gemini AI**.

---

## Arsitektur Sistem

```
User (Finance Tim)
    │
    ▼ /upload_pt1, /upload_pt2, /upload_pt3
Telegram Bot (Node.js)
    │
    ├─► Validasi file (.xlsx, cek sheet wajib)
    │
    ▼ /konsolidasi
AI Engine (Gemini 1.5 Flash)
    │
    ├─► Parsing sheet Laba Rugi & Neraca tiap PT
    ├─► Normalisasi akun ke COA template bersama
    ├─► Mapping akun tidak dikenali (Gemini AI)
    └─► Konsolidasi + generate Excel output
    │
    ▼
Output Excel → dikirim ke Telegram
```

---

## Struktur File

```
daxtr-bot/
├── bot.js           # Telegram Bot handler
├── consolidator.js  # AI Engine: parsing, normalisasi, konsolidasi
├── package.json
├── .env.example     # Template environment variables
├── .env             # (dibuat sendiri, jangan di-commit ke git)
├── uploads/         # File yang diupload (auto-created)
└── outputs/         # Hasil konsolidasi (auto-created)
```

---

## Setup (Langkah demi Langkah)

### 1. Buat Telegram Bot

1. Buka Telegram, cari **@BotFather**
2. Ketik `/newbot`
3. Ikuti instruksi, beri nama dan username bot
4. Salin **Bot Token** yang diberikan

### 2. Dapatkan Gemini API Key

1. Buka https://aistudio.google.com/app/apikey
2. Klik **Create API Key**
3. Salin API Key (gratis, sudah termasuk quota harian)

### 3. Install Dependencies

```bash
# Pastikan Node.js 18+ sudah terinstall
node --version

# Install packages
npm install
```

### 4. Konfigurasi Environment

```bash
# Salin template
cp .env.example .env

# Edit file .env
nano .env
```

Isi nilai:
```
TELEGRAM_BOT_TOKEN=1234567890:ABCdefGHIjklMNOpqrSTUvwxYZ
GEMINI_API_KEY=AIzaSy...
```

### 5. Jalankan Bot

```bash
# Development (auto-restart saat ada perubahan)
npm run dev

# Production
npm start
```

---

## Format File Excel yang Diterima

Setiap PT harus mengupload file `.xlsx` yang mengandung sheet:

| Perusahaan | Sheet Wajib |
|---|---|
| PT Pandu Mahardika Perdana | `Laba Rugi Mahardika`, `Neraca Mahardika` |
| PT Pandu Naradipta Danendra | `Laba Rugi Naradipta`, `Neraca Naradipta` |
| PT Pastika Niscala Dananjaya | `Laba Rugi Pastika`, `Neraca Pastika` |

### Struktur Sheet Laba Rugi
- Baris header harus mengandung nama bulan (`Januari`, `Februari`, dst.)
- Kolom pertama berisi nama akun
- Nilai numerik di kolom bulan

### Struktur Sheet Neraca
- Kolom pertama berisi nama akun
- Kolom data berisi nilai posisi akhir bulan (angka numerik)

---

## Perintah Bot

| Perintah | Fungsi |
|---|---|
| `/start` | Tampilkan menu utama |
| `/upload_pt1` | Upload laporan PT Mahardika |
| `/upload_pt2` | Upload laporan PT Naradipta |
| `/upload_pt3` | Upload laporan PT Pastika |
| `/status` | Cek file yang sudah diupload bulan ini |
| `/konsolidasi` | Proses dan generate laporan konsolidasi |
| `/reset` | Hapus semua upload bulan ini |
| `/help` | Tampilkan panduan |

---

## Output

Bot menghasilkan file Excel dengan 2 sheet:

1. **Laba Rugi Konsolidasi** — Total laba/rugi dari 3 PT per bulan (Januari–Desember)
2. **Neraca Konsolidasi** — Posisi aset, liabilitas, dan ekuitas gabungan 3 PT

---

## Cara Kerja AI Engine

1. **Parsing**: Membaca struktur akun dari sheet tiap PT
2. **Normalisasi COA**: Mencocokkan nama akun ke template COA standar DAxtro
3. **Gemini Mapping**: Akun yang tidak dikenali dikirim ke Gemini untuk saran mapping
4. **Konsolidasi**: Menjumlahkan nilai akun yang sama dari 3 PT
5. **Generate Excel**: Mengisi template konsolidasi dengan hasil

---

## Deployment ke VPS (Opsional)

```bash
# Install PM2 untuk production process manager
npm install -g pm2

# Jalankan dengan PM2
pm2 start bot.js --name daxtr-bot

# Auto-start saat reboot
pm2 startup
pm2 save

# Monitor
pm2 logs daxtr-bot
pm2 status
```

---

## Jadwal Otomatis (Opsional)

Untuk trigger konsolidasi otomatis setiap tanggal 5, tambahkan ke `.env`:
```
AUTO_SCHEDULE_CRON=0 9 5 * *
```

Lalu tambahkan package `node-cron` dan implementasikan logic-nya di `bot.js`.

---

## Troubleshooting

**Bot tidak merespons**
→ Cek `TELEGRAM_BOT_TOKEN` di `.env`, pastikan benar

**Error Gemini API**
→ Cek `GEMINI_API_KEY`, pastikan quota tidak habis di https://aistudio.google.com

**File tidak terbaca**
→ Pastikan nama sheet di file Excel sesuai format (case-sensitive)

**Konsolidasi hasilnya 0 semua**
→ Pastikan file masing-masing PT memiliki data di sheet yang benar
