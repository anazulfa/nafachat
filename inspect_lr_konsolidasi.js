const path = require('path');
const { consolidateReports } = require('./consolidator');

(async () => {
  const base = path.join(__dirname, 'uploads');
  const files = {
    mahardika: path.join(base, '1374679796_2026-05_mahardika.xlsx'),
    naradipta: path.join(base, '1374679796_2026-05_naradipta.xlsx'),
    pastika: path.join(base, '1374679796_2026-05_pastika.xlsx'),
  };

  const result = await consolidateReports(files, null, null);
  const lr = result.labaRugiKonsolidasi;

  const pick = (code, months) => {
    const d = lr[code];
    if (!d) return { code, missing: true };
    const out = { code, nama: d.nama, values: {} };
    for (const m of months) out.values[m] = d.nilaiPerBulan?.[m] ?? null;
    return out;
  };

  const months = ['Januari', 'Februari', 'Maret', 'Mei'];
  console.log('LR sample:');
  console.log(JSON.stringify([
    pick('P001', months),
    pick('P002', months),
    pick('P003', months),
    pick('O001', months),
  ], null, 2));
})();
