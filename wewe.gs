const KEY = 'Luwafu@2026'; // msimbo wa kuanzia; ukiubadilisha ndani ya mfumo, ule mpya ndio unaotumika
const TABS = {buy:['date','name','cat','qty','unit','total','sell','from','exp'],use:['date','name','qty','cost'],menu:['date','name','price','del'],
  orders:['date','no','table','waiter','ok','items','cust','phone','del'],exp:['date','name','amt','del'],staff:['name','del'],foods:['name','price','del'],day:['date','stock','mat','menu','staff'],settings:['pin']};

function doPost(e) {
  const q = JSON.parse(e.postData.contents);
  const saved = PropertiesService.getScriptProperties();
  if (q.key !== (saved.getProperty('key') || KEY)) return out({error: 'key'});
  if (q.newKey) {
    if (String(q.newKey).length < 8) return out({error: 'short'});
    saved.setProperty('key', String(q.newKey));
    return out({changed: true});
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const book = SpreadsheetApp.getActiveSpreadsheet(), props = PropertiesService.getScriptProperties();
    let rev = Number(props.getProperty('rev') || 0);
    const rows = [];
    Object.keys(TABS).forEach(t => {
      const cols = TABS[t];
      const sh = book.getSheetByName(t) || book.insertSheet(t);
      if (!sh.getLastRow()) sh.appendRow(['id','rev','data'].concat(cols));
      const all = sh.getDataRange().getValues();
      q.changes.filter(c => c.t === t).forEach(c => {
        let i = all.findIndex(r => r[0] === c.data.id);
        const old = i > 0 ? JSON.parse(all[i][2]) : {};
        const d = Object.assign({}, old, c.data);
        if (old.del) d.del = true;
        const row = [d.id, ++rev, JSON.stringify(d)].concat(cols.map(k => cell(d[k])));
        if (i < 0) i = all.push(row) - 1; else all[i] = row;
        sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
      });
      all.slice(1).forEach(r => { if (r[1] > q.since) rows.push({t: t, data: JSON.parse(r[2])}); });
    });
    props.setProperty('rev', String(rev));
    return out({rev: rev, rows: rows});
  } finally {
    lock.releaseLock();
  }
}
function cell(v) {
  if (v === undefined) return '';
  if (typeof v === 'object') v = JSON.stringify(v);
  return typeof v === 'string' && /^[=+\-@0]/.test(v) ? "'" + v : v; // zuia fomula, hifadhi sifuri za simu
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput('Huduma inafanya kazi');
}