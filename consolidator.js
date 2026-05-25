// ============================================================
// consolidator.js — AI Engine (Gemini) untuk parsing &
// konsolidasi laporan keuangan 3 PT
// ============================================================

const XLSX = require('xlsx');
const path = require('path');

// ─── COA Template (akun-akun standar) ───────────────────────
const COA_LABA_RUGI = [
  { kode: 'P001', nama: 'Pendapatan Mesin',                      kategori: 'PENDAPATAN' },
  { kode: 'P002', nama: 'Instalasi dan Maintenance (Garansi)',   kategori: 'PENDAPATAN' },
  { kode: 'P003', nama: 'Sparepart & Maintenance (Non Garansi)', kategori: 'PENDAPATAN' },
  { kode: 'P004', nama: 'Sparepart',                             kategori: 'PENDAPATAN' },
  { kode: 'H001', nama: 'HPP Mesin',                             kategori: 'HPP' },
  { kode: 'H002', nama: 'HPP Sparepart',                         kategori: 'HPP' },
  { kode: 'H003', nama: 'HPP Maintenance',                       kategori: 'HPP' },
  { kode: 'H004', nama: 'HPP Lain-lain',                         kategori: 'HPP' },
  { kode: 'H005', nama: 'Biaya Import',                          kategori: 'HPP' },
  { kode: 'H006', nama: 'Pengiriman & Pengangkutan Mesin',       kategori: 'HPP' },
  { kode: 'H007', nama: 'Peralatan & Perlengkapan',              kategori: 'HPP' },
  { kode: 'O001', nama: 'Gaji',                                  kategori: 'BEBAN_OPS' },
  { kode: 'O002', nama: 'BPJS Kesehatan',                        kategori: 'BEBAN_OPS' },
  { kode: 'O003', nama: 'BPJS Ketenagakerjaan',                  kategori: 'BEBAN_OPS' },
  { kode: 'O004', nama: 'Insentive',                             kategori: 'BEBAN_OPS' },
  { kode: 'O005', nama: 'Jaminan Hari Tua 3,7%',                 kategori: 'BEBAN_OPS' },
  { kode: 'O006', nama: 'THR',                                   kategori: 'BEBAN_OPS' },
  { kode: 'O007', nama: 'Bonus',                                 kategori: 'BEBAN_OPS' },
  { kode: 'O008', nama: 'Sewa',                                  kategori: 'BEBAN_OPS' },
  { kode: 'O009', nama: 'Telepon & Internet',                    kategori: 'BEBAN_OPS' },
  { kode: 'O010', nama: 'Listrik & Air',                         kategori: 'BEBAN_OPS' },
  { kode: 'O011', nama: 'Biaya Pengiriman Dokumen',              kategori: 'BEBAN_OPS' },
  { kode: 'O012', nama: 'Beban Perjalanan Dinas Management',     kategori: 'BEBAN_OPS' },
  { kode: 'O013', nama: 'Beban Perjalanan Dinas Sales',          kategori: 'BEBAN_OPS' },
  { kode: 'O014', nama: 'Beban Perjalanan Dinas Teknisi',        kategori: 'BEBAN_OPS' },
  { kode: 'O015', nama: 'Rumah Tangga Kantor',                   kategori: 'BEBAN_OPS' },
  { kode: 'O016', nama: 'Supplies Kantor',                       kategori: 'BEBAN_OPS' },
  { kode: 'O017', nama: 'Sistem Teknologi Informasi',            kategori: 'BEBAN_OPS' },
  { kode: 'O018', nama: 'Training',                              kategori: 'BEBAN_OPS' },
  { kode: 'O019', nama: 'Beban Digital Marketing',               kategori: 'BEBAN_OPS' },
  { kode: 'O020', nama: 'Pemeliharaan Kantor',                   kategori: 'BEBAN_OPS' },
  { kode: 'O021', nama: 'Pemeliharaan Kendaraan',                kategori: 'BEBAN_OPS' },
  { kode: 'O022', nama: 'Pemeliharaan Peralatan',                kategori: 'BEBAN_OPS' },
  { kode: 'O023', nama: 'Beban Penyusutan Gedung',               kategori: 'BEBAN_OPS' },
  { kode: 'O024', nama: 'Penyusutan Kantor',                     kategori: 'BEBAN_OPS' },
  { kode: 'O025', nama: 'Penyusutan Mesin & Peralatan',          kategori: 'BEBAN_OPS' },
  { kode: 'O026', nama: 'Penyusutan Kendaraan',                  kategori: 'BEBAN_OPS' },
  { kode: 'O027', nama: 'Pajak Lainnya',                         kategori: 'BEBAN_OPS' },
  { kode: 'O028', nama: 'Beban Operasional Lainnya',             kategori: 'BEBAN_OPS' },
  { kode: 'O029', nama: 'Beban Adm Lainnya',                     kategori: 'BEBAN_OPS' },
  { kode: 'O030', nama: 'Legal & Perijinan',                     kategori: 'BEBAN_OPS' },
  { kode: 'O031', nama: 'Pameran / Expo',                        kategori: 'BEBAN_OPS' },
  { kode: 'O032', nama: 'Seragam',                               kategori: 'BEBAN_OPS' },
  { kode: 'N001', nama: 'Penghasilan Lain-Lain',                 kategori: 'NON_OPS_IN' },
  { kode: 'N002', nama: 'Pendapatan Selisih Kurs',               kategori: 'NON_OPS_IN' },
  { kode: 'N003', nama: 'Pendapatan Jasa Giro',                  kategori: 'NON_OPS_IN' },
  { kode: 'N004', nama: 'Pendapatan Bunga Deposito',             kategori: 'NON_OPS_IN' },
  { kode: 'N005', nama: 'Bunga Bank',                            kategori: 'NON_OPS_IN' },
  { kode: 'B001', nama: 'Pajak Jasa Giro',                       kategori: 'NON_OPS_OUT' },
  { kode: 'B002', nama: 'Adm dan Pajak Bank',                    kategori: 'NON_OPS_OUT' },
];

const COA_NERACA = [
  { kode: 'AL001', nama: 'Kas Besar',                           kategori: 'KAS' },
  { kode: 'AL002', nama: 'Kas Kecil',                           kategori: 'KAS' },
  { kode: 'AL003', nama: 'Mandiri IDR',                         kategori: 'KAS' },
  { kode: 'AL004', nama: 'Deposito',                            kategori: 'KAS' },
  { kode: 'AL005', nama: 'Tabungan Arthaya',                    kategori: 'KAS' },
  { kode: 'AL006', nama: 'HSBC IDR',                            kategori: 'KAS' },
  { kode: 'AL007', nama: 'HSBC USD',                            kategori: 'KAS' },
  { kode: 'AL008', nama: 'Panin IDR',                           kategori: 'KAS' },
  { kode: 'AL009', nama: 'Piutang Dagang',                      kategori: 'PIUTANG' },
  { kode: 'AL010', nama: 'Persediaan Barang',                   kategori: 'PERSEDIAAN' },
  { kode: 'AL011', nama: 'Piutang Karyawan',                    kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL012', nama: 'Piutang Lainnya',                     kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL013', nama: 'Sewa Dibayar Dimuka',                 kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL014', nama: 'Uang Muka Pembelian',                 kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL015', nama: 'Beban Dibayar Muka',                  kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL016', nama: 'PPN Masukan',                         kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL017', nama: 'PPh Pasal 22 Dibayar Dimuka',         kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL018', nama: 'PPh Pasal 25 Dibayar Dimuka',         kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL019', nama: 'PPh Pasal 23 Dibayar Dimuka',         kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AL020', nama: 'Beban Dibayar Dimuka Pihak Ketiga',   kategori: 'ASET_LANCAR_LAIN' },
  { kode: 'AT001', nama: 'Gedung',                              kategori: 'ASET_TETAP' },
  { kode: 'AT002', nama: 'Inventaris Kantor',                   kategori: 'ASET_TETAP' },
  { kode: 'AT003', nama: 'Inventaris Mesin & Peralatan',        kategori: 'ASET_TETAP' },
  { kode: 'AT004', nama: 'Inventaris Kendaraan',                kategori: 'ASET_TETAP' },
  { kode: 'AT005', nama: 'Akumulasi Penyusutan Gedung',         kategori: 'AKUM_PENY' },
  { kode: 'AT006', nama: 'Ak. Peny Kantor',                     kategori: 'AKUM_PENY' },
  { kode: 'AT007', nama: 'Ak. Peny Mesin & Peralatan',          kategori: 'AKUM_PENY' },
  { kode: 'AT008', nama: 'Ak. Peny Kendaraan',                  kategori: 'AKUM_PENY' },
  { kode: 'LJ001', nama: 'Hutang Dagang',                       kategori: 'UTANG_USAHA' },
  { kode: 'LJ002', nama: 'Utang Gaji',                          kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ003', nama: 'Utang Pihak Ke 3',                    kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ004', nama: 'Utang Operasional',                   kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ005', nama: 'Utang Insentive',                     kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ006', nama: 'Utang Lain-Lain',                     kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ007', nama: 'Utang PPh Pasal 23',                  kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ008', nama: 'Utang PPh Pasal 21',                  kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ009', nama: 'Utang PPh Pasal 22',                  kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ010', nama: 'Utang PPh Pasal 4 (2)',               kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ011', nama: 'PPN Keluaran',                        kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ012', nama: 'Uang Muka Penjualan',                 kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LJ013', nama: 'Utang Leasing',                       kategori: 'UTANG_JANGKA_PENDEK' },
  { kode: 'LP001', nama: 'Hutang Dagang Jangka Panjang',        kategori: 'UTANG_JANGKA_PANJANG' },
  { kode: 'E001',  nama: 'Modal PT. Maesa Cipta Corporindo',    kategori: 'EKUITAS' },
  { kode: 'E002',  nama: 'Modal Bobby Wibowo',                  kategori: 'EKUITAS' },
  { kode: 'E003',  nama: 'Modal Anik Primawati',                kategori: 'EKUITAS' },
  { kode: 'E004',  nama: 'Modal Pandu Ardiansah',               kategori: 'EKUITAS' },
  { kode: 'E005',  nama: 'Laba Rugi Ditahan',                   kategori: 'EKUITAS' },
  { kode: 'E006',  nama: 'Laba Ditahan',                        kategori: 'EKUITAS' },
  { kode: 'E007',  nama: 'Equitas Saldo Awal',                  kategori: 'EKUITAS' },
  { kode: 'E008',  nama: 'Laba Tahun Ini',                      kategori: 'EKUITAS' },
];

// ─── Baca sheet laporan keuangan dari file xlsx ─────────────
function readSheetData(filePath, sheetName) {
  const wb = XLSX.readFile(filePath, { cellFormula: false, cellHTML: false });
  if (!wb.SheetNames.includes(sheetName)) return null;
  const ws = wb.Sheets[sheetName];
  const data = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
  return data;
}

// ─── Parse data Laba Rugi dari sheet ─────────────────────────
function parseLabaRugi(rows) {
  const result = {};

  function isHeaderOrTotalRow(nama) {
    if (!nama) return true;
    const t = String(nama).trim();
    if (!t) return true;

    // Skip total rows like "Jumlah ..."
    if (/^jumlah\b/i.test(t)) return true;

    // Skip section headers that are mostly uppercase (e.g., PENDAPATAN, BEBAN POKOK PENJUALAN, LABA KOTOR)
    const hasLetters = /[A-Za-z]/.test(t);
    const isAllUpper = hasLetters && t === t.toUpperCase();
    if (isAllUpper) return true;

    return false;
  }

  // Cari baris header bulan (baris yang mengandung "Januari")
  let headerRowIdx = -1;
  let monthCols = {}; // { 'Januari': colIndex, 'Februari': colIndex, ... }

  const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

  for (let i = 0; i < Math.min(10, rows.length); i++) {
    const row = rows[i];
    if (!row) continue;
    const janIdx = row.findIndex(cell => cell && String(cell).trim() === 'Januari');
    if (janIdx >= 0) {
      headerRowIdx = i;
      for (const bln of BULAN) {
        const idx = row.findIndex(cell => cell && String(cell).trim() === bln);
        if (idx >= 0) monthCols[bln] = idx;
      }
      break;
    }
  }

  if (headerRowIdx < 0) return result;

  // Parse baris data
  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;

    // Cari sel deskripsi (kolom yang mengandung nama akun)
    const descCell = row.find(cell => cell && typeof cell === 'string' && cell.trim().length > 2 &&
      !['#DIV/0!', '#REF!', '#VALUE!', '#N/A'].includes(String(cell).trim())
    );
    if (!descCell) continue;

    const nama = String(descCell).trim();
    if (!nama || nama.length < 2) continue;
    if (isHeaderOrTotalRow(nama)) continue;

    // Kumpulkan nilai per bulan
    const nilaiPerBulan = {};
    for (const [bln, colIdx] of Object.entries(monthCols)) {
      const val = row[colIdx];
      if (val !== null && val !== undefined && !isNaN(Number(val))) {
        nilaiPerBulan[bln] = Number(val);
      } else {
        nilaiPerBulan[bln] = 0;
      }
    }

    result[nama] = nilaiPerBulan;
  }

  return result;
}

// ─── Parse data Neraca dari sheet ────────────────────────────
function parseNeraca(rows) {
  const result = {};
  const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  let headerRowIdx = -1;
  const monthCols = {};

  for (let i = 0; i < Math.min(10, rows.length); i++) {
    const row = rows[i];
    if (!row) continue;
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (!cell) continue;
      const s = String(cell).trim();
      if (BULAN.includes(s)) {
        headerRowIdx = i;
        for (const bln of BULAN) {
          const idx = row.findIndex(cell2 => cell2 && String(cell2).trim() === bln);
          if (idx >= 0) monthCols[bln] = idx;
        }
        break;
      }
      if (/\d{1,2}[\-/ ](?:Jan|Feb|Mar|Apr|Mei|Jun|Jul|Agu|Aug|Sep|Okt|Oct|Nov|Des|Dec)/i.test(s)) {
        headerRowIdx = i;
        for (let c2 = 0; c2 < row.length; c2++) {
          const m = String(row[c2] || '').match(/(Jan|Feb|Mar|Apr|May|Mei|Jun|Jul|Aug|Agu|Sep|Oct|Okt|Nov|Dec|Des)/i);
          if (m) {
            const key = m[0].toLowerCase();
            const map = {
              jan: 'Januari', feb: 'Februari', mar: 'Maret', apr: 'April', may: 'Mei', mei: 'Mei',
              jun: 'Juni', jul: 'Juli', aug: 'Agustus', agu: 'Agustus', sep: 'September', oct: 'Oktober', okt: 'Oktober',
              nov: 'November', dec: 'Desember', des: 'Desember'
            };
            const mon = map[key];
            if (mon) monthCols[mon] = c2;
          }
        }
        break;
      }
      if (typeof cell === 'number' && cell > 40000 && cell < 50000) {
        headerRowIdx = i;
        for (let c2 = 0; c2 < row.length; c2++) {
          const v = row[c2];
          if (typeof v === 'number' && v > 40000 && v < 50000) {
            const jsDate = new Date((v - 25569) * 86400 * 1000);
            const mon = BULAN[jsDate.getMonth()];
            monthCols[mon] = c2;
          }
        }
        break;
      }
    }
    if (headerRowIdx >= 0) break;
  }

  if (headerRowIdx < 0) return result;

  for (let i = headerRowIdx + 1; i < rows.length; i++) {
    const row = rows[i];
    if (!row) continue;
    const descCell = row.find(cell => cell && typeof cell === 'string' && cell.trim().length > 2 &&
      !['#DIV/0!', '#REF!', '#VALUE!'].includes(String(cell).trim())
    );
    if (!descCell) continue;
    const nama = String(descCell).trim();
    const nilaiPerBulan = {};
    for (const [bln, colIdx] of Object.entries(monthCols)) {
      const v = row[colIdx];
      if (v !== null && v !== undefined && !isNaN(Number(v))) nilaiPerBulan[bln] = Number(v);
      else nilaiPerBulan[bln] = 0;
    }
    result[nama] = nilaiPerBulan;
  }

  return result;
}

// ─── Normalisasi nama akun ke COA standar ─────────────────────
function normalisasiAkun(namaAsli, daftarCOA) {
  const baseClean = (s) => String(s || '').toLowerCase().replace(/[^a-z0-9\s]/g, ' ').replace(/\s+/g, ' ').trim();

  // Alias normalization so template labels like "Harga Pokok Penjualan ..." match COA labels like "HPP ..."
  const normalizeForMatch = (s) => {
    let t = baseClean(s);
    t = t.replace(/\bharga\s*pokok\s*penjualan\b/g, 'hpp');
    t = t.replace(/\bbeban\s*pokok\s*penjualan\b/g, 'hpp');
    return t;
  };

  const namaClean = normalizeForMatch(namaAsli);

  for (const coa of daftarCOA) {
    const coaClean = normalizeForMatch(coa.nama);
    if (coaClean === namaClean) return coa;
    if (namaClean.includes(coaClean) || coaClean.includes(namaClean)) return coa;
  }

  return null;
}

// ─── Konsolidasi Laba Rugi ───────────────────────────────────
function konsolidasiLabaRugi(dataMap) {
  const consolidated = {};

  for (const coa of COA_LABA_RUGI) {
    const nilaiPerBulan = {};
    const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

    for (const bln of BULAN) {
      let total = 0;
      for (const [pt, data] of Object.entries(dataMap)) {
        for (const [namaAkun, nilaiMap] of Object.entries(data)) {
          const match = normalisasiAkun(namaAkun, COA_LABA_RUGI);
          if (match && match.kode === coa.kode) {
            total += nilaiMap[bln] || 0;
          }
        }
      }
      nilaiPerBulan[bln] = total;
    }

    consolidated[coa.kode] = {
      ...coa,
      nilaiPerBulan,
      total: Object.values(nilaiPerBulan).reduce((a, b) => a + b, 0),
    };
  }

  return consolidated;
}

// ─── Konsolidasi Neraca ─────────────────────────────────────
function konsolidasiNeraca(dataMap) {
  const consolidated = {};
  const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];

  for (const coa of COA_NERACA) {
    const nilaiPerBulan = {};
    const perPT = {};
    for (const b of BULAN) nilaiPerBulan[b] = 0;

    for (const [pt, data] of Object.entries(dataMap)) {
      const ptMonthVals = {};
      for (const [namaAkun, nilaiAkun] of Object.entries(data)) {
        const match = normalisasiAkun(namaAkun, COA_NERACA);
        if (match && match.kode === coa.kode) {
          for (const [b, v] of Object.entries(nilaiAkun || {})) {
            const num = (typeof v === 'number') ? v : (Number(v) || 0);
            ptMonthVals[b] = (ptMonthVals[b] || 0) + num;
            nilaiPerBulan[b] = (nilaiPerBulan[b] || 0) + num;
          }
          break;
        }
      }
      const totalPerPT = Object.values(ptMonthVals).reduce((a,b) => a+b, 0);
      perPT[pt] = totalPerPT;
    }

    const total = Object.values(nilaiPerBulan).reduce((a,b) => a+b, 0);
    consolidated[coa.kode] = { ...coa, perPT, total, nilaiPerBulan };
  }

  return consolidated;
}

// ─── Generate Excel output ───────────────────────────────────
function generateExcel(labaRugiData, neracaData, outputPath, bulanLabel) {
  const wb = XLSX.utils.book_new();
  const BULAN = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
  const rp = (v) => typeof v === 'number' ? v : 0;

  const lr_rows = [];
  lr_rows.push([`Konsolidasi Laba/Rugi — ${bulanLabel}`]);
  lr_rows.push([]);
  lr_rows.push(['Kode', 'Deskripsi', ...BULAN, 'Total']);

  const kategoriLabel = {
    PENDAPATAN: 'PENDAPATAN',
    HPP: 'BEBAN POKOK PENJUALAN',
    BEBAN_OPS: 'BEBAN OPERASIONAL',
    NON_OPS_IN: 'PENDAPATAN NON OPERASIONAL',
    NON_OPS_OUT: 'BEBAN NON OPERASIONAL',
  };

  let lastKat = null;
  const sumByKat = {};

  for (const coa of COA_LABA_RUGI) {
    const d = labaRugiData[coa.kode];
    if (!d) continue;

    if (coa.kategori !== lastKat) {
      lr_rows.push([]);
      lr_rows.push(['', kategoriLabel[coa.kategori] || coa.kategori]);
      lastKat = coa.kategori;
    }

    const row = [coa.kode, `    ${coa.nama}`];
    let rowTotal = 0;
    for (const bln of BULAN) {
      const v = rp(d.nilaiPerBulan[bln]);
      row.push(v);
      rowTotal += v;
    }
    row.push(rowTotal);
    lr_rows.push(row);

    if (!sumByKat[coa.kategori]) sumByKat[coa.kategori] = Array(12).fill(0);
    BULAN.forEach((_, i) => { sumByKat[coa.kategori][i] += rp(d.nilaiPerBulan[BULAN[i]]); });
  }

  lr_rows.push([]);
  const totPend  = sumByKat['PENDAPATAN']   || Array(12).fill(0);
  const totHPP   = sumByKat['HPP']          || Array(12).fill(0);
  const totOps   = sumByKat['BEBAN_OPS']    || Array(12).fill(0);
  const totNonIn = sumByKat['NON_OPS_IN']   || Array(12).fill(0);
  const totNonOt = sumByKat['NON_OPS_OUT']  || Array(12).fill(0);

  const labaKotor  = totPend.map((v,i) => v - totHPP[i]);
  const pendOps    = labaKotor.map((v,i) => v - totOps[i]);
  const labaBersih = pendOps.map((v,i) => v + totNonIn[i] - totNonOt[i]);

  lr_rows.push(['', 'Jumlah Pendapatan',            ...totPend,  totPend.reduce((a,b) => a+b, 0)]);
  lr_rows.push(['', 'Jumlah Beban Pokok Penjualan', ...totHPP,   totHPP.reduce((a,b) => a+b, 0)]);
  lr_rows.push(['', 'LABA KOTOR',                   ...labaKotor, labaKotor.reduce((a,b) => a+b, 0)]);
  lr_rows.push(['', 'Jumlah Beban Operasional',     ...totOps,   totOps.reduce((a,b) => a+b, 0)]);
  lr_rows.push(['', 'LABA OPERASIONAL',             ...pendOps,  pendOps.reduce((a,b) => a+b, 0)]);
  lr_rows.push(['', 'LABA BERSIH',                  ...labaBersih, labaBersih.reduce((a,b) => a+b, 0)]);

  const ws_lr = XLSX.utils.aoa_to_sheet(lr_rows);
  ws_lr['!cols'] = [{ wch: 8 }, { wch: 40 }, ...Array(13).fill({ wch: 18 })];
  XLSX.utils.book_append_sheet(wb, ws_lr, 'Laba Rugi Konsolidasi');

  const n_rows = [];
  n_rows.push([`Konsolidasi Neraca — ${bulanLabel}`]);
  n_rows.push([]);
  n_rows.push(['Kode', 'Deskripsi', 'Mahardika', 'Naradipta', 'Pastika', 'Total Konsolidasi']);

  const neracaKatLabel = {
    KAS: 'KAS DAN SETARA KAS',
    PIUTANG: 'PIUTANG USAHA',
    PERSEDIAAN: 'PERSEDIAAN',
    ASET_LANCAR_LAIN: 'ASET LANCAR LAINNYA',
    ASET_TETAP: 'NILAI HISTORIS ASET TETAP',
    AKUM_PENY: 'AKUMULASI PENYUSUTAN',
    UTANG_USAHA: 'UTANG USAHA',
    UTANG_JANGKA_PENDEK: 'KEWAJIBAN JANGKA PENDEK LAINNYA',
    UTANG_JANGKA_PANJANG: 'LIABILITAS JANGKA PANJANG',
    EKUITAS: 'EKUITAS',
  };

  let lastNKat = null;
  for (const coa of COA_NERACA) {
    const d = neracaData[coa.kode];
    if (!d) continue;

    if (coa.kategori !== lastNKat) {
      n_rows.push([]);
      n_rows.push(['', neracaKatLabel[coa.kategori] || coa.kategori]);
      lastNKat = coa.kategori;
    }

    n_rows.push([
      coa.kode,
      `    ${coa.nama}`,
      (d.perPT?.mahardika) || 0,
      (d.perPT?.naradipta) || 0,
      (d.perPT?.pastika) || 0,
      (d.total) || 0,
    ]);
  }

  let totalAset = 0, totalLia = 0, totalEk = 0;
  for (const coa of COA_NERACA) {
    const d = neracaData[coa.kode];
    if (!d) continue;
    const v = (d.total) || 0;
    const asetKat = ['KAS','PIUTANG','PERSEDIAAN','ASET_LANCAR_LAIN','ASET_TETAP','AKUM_PENY'];
    const liaKat  = ['UTANG_USAHA','UTANG_JANGKA_PENDEK','UTANG_JANGKA_PANJANG'];
    if (asetKat.includes(coa.kategori)) totalAset += v;
    else if (liaKat.includes(coa.kategori)) totalLia += v;
    else if (coa.kategori === 'EKUITAS') totalEk += v;
  }

  n_rows.push([]);
  n_rows.push(['', 'JUMLAH ASET',                '', '', '', totalAset]);
  n_rows.push(['', 'JUMLAH LIABILITAS',          '', '', '', totalLia]);
  n_rows.push(['', 'JUMLAH EKUITAS',             '', '', '', totalEk]);
  n_rows.push(['', 'JUMLAH LIABILITAS & EKUITAS','', '', '', totalLia + totalEk]);

  const ws_n = XLSX.utils.aoa_to_sheet(n_rows);
  ws_n['!cols'] = [{ wch: 8 }, { wch: 40 }, { wch: 22 }, { wch: 22 }, { wch: 22 }, { wch: 22 }];
  XLSX.utils.book_append_sheet(wb, ws_n, 'Neraca Konsolidasi');

  XLSX.writeFile(wb, outputPath);

  return {
    totalPendapatan: totPend?.reduce?.((a,b) => a+b, 0) || 0,
    totalHPP: 0,
    labaKotor: 0,
    totalBebanOps: 0,
    labaBersih: 0,
    totalAset,
    totalLiabilitas: totalLia,
    totalEkuitas: totalEk,
  };
}

// ─── Main: consolidateReports ─────────────────────────────────
async function consolidateReports(filePaths, outputPath, geminiModel) {
  const now = new Date();
  const bulanLabel = `${now.toLocaleString('id-ID', { month: 'long' })} ${now.getFullYear()}`;

  const ptSheets = {
    mahardika: { lr: 'Laba Rugi Mahardika', nr: 'Neraca Mahardika' },
    naradipta: { lr: 'Laba Rugi Naradipta', nr: 'Neraca Naradipta' },
    pastika:   { lr: 'Laba Rugi Pastika',   nr: 'Neraca Pastika'   },
  };

  const labaRugiDataMap = {};
  const neracaDataMap   = {};

  for (const [pt, sheets] of Object.entries(ptSheets)) {
    const filePath = filePaths[pt];
    if (!filePath) continue;

    const lrRows = readSheetData(filePath, sheets.lr);
    const nrRows = readSheetData(filePath, sheets.nr);

    labaRugiDataMap[pt] = lrRows ? parseLabaRugi(lrRows) : {};
    neracaDataMap[pt]   = nrRows ? parseNeraca(nrRows)   : {};
  }

  let geminiNotes = '';
  try {
    const akunTidakDikenali = [];
    for (const [pt, data] of Object.entries(labaRugiDataMap)) {
      for (const namaAkun of Object.keys(data)) {
        const match = normalisasiAkun(namaAkun, COA_LABA_RUGI);
        if (!match) akunTidakDikenali.push({ pt, namaAkun });
      }
    }

    if (akunTidakDikenali.length > 0 && geminiModel) {
      const prompt = `Kamu adalah asisten akuntansi Indonesia. Berikut adalah daftar nama akun dari laporan keuangan yang tidak ditemukan padanannya di COA standar:\n\n${akunTidakDikenali.map(a => `- [${a.pt}] "${a.namaAkun}"`).join('\n')}\n\nCOA standar yang tersedia:\n${COA_LABA_RUGI.map(c => `${c.kode}: ${c.nama} (${c.kategori})`).join('\n')}\n\nBerikan saran mapping untuk setiap akun yang tidak dikenali dalam format JSON array:`;
      const result = await geminiModel.generateContent(prompt);
      const text = result.response.text().replace(/```json|```/g, '').trim();
      const mappings = JSON.parse(text);
      geminiNotes = `Gemini menyarankan ${mappings.filter(m => m.kopiCOA).length} mapping tambahan untuk akun tidak dikenali.`;
    }
  } catch (e) {
    geminiNotes = 'Gemini mapping dilewati (opsional).';
  }

  const labaRugiKonsolidasi = konsolidasiLabaRugi(labaRugiDataMap);
  const neracaKonsolidasi   = konsolidasiNeraca(neracaDataMap);

  // ─── Hitung summary dari data konsolidasi ────────────────────
  function sumByKategori(data, ...kategoriList) {
    return Object.values(data)
      .filter(d => kategoriList.includes(d.kategori))
      .reduce((acc, d) => acc + (d.total || 0), 0);
  }

  const totalPendapatan = sumByKategori(labaRugiKonsolidasi, 'PENDAPATAN');
  const totalHPP        = sumByKategori(labaRugiKonsolidasi, 'HPP');
  const totalBebanOps   = sumByKategori(labaRugiKonsolidasi, 'BEBAN_OPS');
  const totalNonOpsIn   = sumByKategori(labaRugiKonsolidasi, 'NON_OPS_IN');
  const totalNonOpsOut  = sumByKategori(labaRugiKonsolidasi, 'NON_OPS_OUT');
  const labaKotor       = totalPendapatan - totalHPP;
  const labaBersih      = labaKotor - totalBebanOps + totalNonOpsIn - totalNonOpsOut;

  const totalAsetPositif  = sumByKategori(neracaKonsolidasi, 'KAS', 'PIUTANG', 'PERSEDIAAN', 'ASET_LANCAR_LAIN', 'ASET_TETAP');
  const totalAkumPeny     = sumByKategori(neracaKonsolidasi, 'AKUM_PENY');
  const totalAset         = totalAsetPositif + totalAkumPeny; // akum_peny biasanya negatif
  const totalLiabilitas   = sumByKategori(neracaKonsolidasi, 'UTANG_USAHA', 'UTANG_JANGKA_PENDEK', 'UTANG_JANGKA_PANJANG');
  const totalEkuitas      = sumByKategori(neracaKonsolidasi, 'EKUITAS');

  const summary = {
    totalPendapatan,
    totalHPP,
    labaKotor,
    totalBebanOps,
    labaBersih,
    totalAset,
    totalLiabilitas,
    totalEkuitas,
  };

  const sheetsWriter = require('./sheets-writer');
  const sheetsResult = await sheetsWriter.writeToGoogleSheets(labaRugiKonsolidasi, neracaKonsolidasi, bulanLabel);

  console.log(`✅ Konsolidasi selesai → Google Sheets diperbarui (LR: ${sheetsResult.lrCount} sel, Neraca: ${sheetsResult.nrCount} sel)`);
  console.log(`   Gemini: ${geminiNotes}`);

  return { summary, geminiNotes, sheetsUrl: sheetsResult.url, labaRugiKonsolidasi, neracaKonsolidasi };
}

module.exports = { consolidateReports, COA_LABA_RUGI, COA_NERACA };
