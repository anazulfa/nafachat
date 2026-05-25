const path = require('path');
const { consolidateReports } = require('./consolidator');

(async () => {
  try {
    const base = path.join(__dirname, 'uploads');
    const files = {
      mahardika: path.join(base, '1374679796_2026-05_mahardika.xlsx'),
      naradipta: path.join(base, '1374679796_2026-05_naradipta.xlsx'),
      pastika:   path.join(base, '1374679796_2026-05_pastika.xlsx'),
    };

    console.log('Running consolidation test with files:', files);
    const result = await consolidateReports(files, null, null);
    console.log('Consolidation result summary:', result.summary);
    console.log('Sheets URL:', result.sheetsUrl);
  } catch (err) {
    console.error('Consolidation test failed:', err);
    process.exit(1);
  }
})();
