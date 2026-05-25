const fs = require('fs');
const path = require('path');
(async ()=>{
  const { consolidateReports, COA_LABA_RUGI, COA_NERACA } = require('./consolidator');
  const mapping = JSON.parse(fs.readFileSync(path.join(__dirname,'mapping.json'),'utf8'));

  // load sheet dumps
  const lrRows = JSON.parse(fs.readFileSync(path.join(__dirname,'Laba_Rugi_Konsolidasi.json'),'utf8'));
  const nrRows = JSON.parse(fs.readFileSync(path.join(__dirname,'Neraca_Konsolidasi.json'),'utf8'));

  // detect header row (we know it's row index 4 from dump) but find it programmatically
  function detectHeader(rows){
    for(let i=0;i<10 && i<rows.length;i++){
      const row = rows[i]||[];
      if(row.find(cell=> typeof cell==='string' && String(cell).trim().toLowerCase().includes('deskripsi'))) return i;
    }
    return 4;
  }

  function buildColMap(rows, headerIdx){
    const header = rows[headerIdx]||[];
    const map = {};
    const monthNames = ['Januari','Februari','Maret','April','Mei','Juni','Juli','Agustus','September','Oktober','November','Desember'];
    const abbrev = { jan:'Januari', feb:'Februari', mar:'Maret', apr:'April', may:'Mei', mei:'Mei', jun:'Juni', jul:'Juli', aug:'Agustus', agu:'Agustus', sep:'September', oct:'Oktober', okt:'Oktober', nov:'November', dec:'Desember', des:'Desember' };
    for(let c=0;c<header.length;c++){
      const cell = header[c];
      if(!cell) continue;
      const s = String(cell).trim();
      if(monthNames.includes(s)) map[s]=c;
      else{
        const m = s.match(/\b(Jan|Feb|Mar|Apr|May|Mei|Jun|Jul|Aug|Agu|Sep|Oct|Okt|Nov|Dec|Des)\b/i);
        if(m){ const key = (m[0]||'').toLowerCase(); map[abbrev[key]] = c; }
      }
    }
    return map;
  }

  const files = { mahardika: path.join(__dirname,'uploads','1374679796_2026-05_mahardika.xlsx'), naradipta: path.join(__dirname,'uploads','1374679796_2026-05_naradipta.xlsx'), pastika: path.join(__dirname,'uploads','1374679796_2026-05_pastika.xlsx') };
  const fakeModel = { generateContent: async ()=>({ response: { text: ()=> '[]' } }) };

  const res = await consolidateReports(files, null, fakeModel);
  const labaRugiKons = res.labaRugiKonsolidasi;
  const neracaKons = res.neracaKonsolidasi;

  const lrHeader = detectHeader(lrRows);
  const lrColMap = buildColMap(lrRows, lrHeader);
  const nrHeader = detectHeader(nrRows);
  const nrColMap = buildColMap(nrRows, nrHeader);

  const lrMismatches = [];
  const nrMismatches = [];

  function toNumberCell(v){
    if(v===null||v===undefined) return 0;
    let s = String(v).trim();
    // remove trailing commas like '0,' and thousand separators
    s = s.replace(/\./g,'').replace(/,/g,'.');
    // if ends with '.' remove
    if(s.endsWith('.')) s = s.slice(0,-1);
    const n = Number(s);
    return isNaN(n)?0:n;
  }

  const months = Object.keys(lrColMap);

  for(const coa of COA_LABA_RUGI){
    const code = coa.kode;
    const mappedRow = mapping.laba_rugi && mapping.laba_rugi[code];
    if(mappedRow===undefined) { lrMismatches.push({code, reason:'no mapping'}); continue; }
    for(const mon of months){
      const col = lrColMap[mon];
      const sheetVal = toNumberCell((lrRows[mappedRow]||[])[col]);
      const consVal = (labaRugiKons[code] && (labaRugiKons[code].nilaiPerBulan||{})[mon]) || 0;
      if(Math.abs(sheetVal - consVal) > 0.0001){
        lrMismatches.push({ code, nama: coa.nama, month: mon, sheetVal, consVal, row: mappedRow+1, col: colLetter(col) });
      }
    }
  }

  // helper colLetter
  function colLetter(n){ let s=''; n+=1; while(n>0){ const rem=(n-1)%26; s=String.fromCharCode(65+rem)+s; n=Math.floor((n-1)/26);} return s }

  // Neraca: compare total vs last month column
  const nrMonths = Object.keys(nrColMap).sort((a,b)=>Object.values(nrColMap)[Object.keys(nrColMap).indexOf(a)] - Object.values(nrColMap)[Object.keys(nrColMap).indexOf(b)]);
  const nrLastCol = nrColMap[nrMonths[nrMonths.length-1]];

  for(const coa of COA_NERACA){
    const code = coa.kode;
    const mappedRow = mapping.neraca && mapping.neraca[code];
    if(mappedRow===undefined) { nrMismatches.push({code, reason:'no mapping'}); continue; }
    const sheetVal = toNumberCell((nrRows[mappedRow]||[])[nrLastCol]);
    const consVal = (neracaKons[code] && neracaKons[code].total) || 0;
    if(Math.abs(sheetVal - consVal) > 0.0001){
      nrMismatches.push({ code, nama: coa.nama, sheetVal, consVal, row: mappedRow+1, col: colLetter(nrLastCol) });
    }
  }

  const out = { lrMismatches, nrMismatches };
  fs.writeFileSync(path.join(__dirname,'compare-result.json'), JSON.stringify(out,null,2),'utf8');
  console.log('Wrote compare-result.json. LR mismatches:', lrMismatches.length, 'NR mismatches:', nrMismatches.length);
})();