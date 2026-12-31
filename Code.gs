const TOKEN = 'ПРИДУМАЙ_ДЛИННЫЙ_ПАРОЛЬ';
function doPost(e) {
  const req = JSON.parse(e.postData.contents);
  if (req.token !== TOKEN) return out({error: 'неверный пароль'});
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
    const p = ss.getSheetByName('Препараты'), j = ss.getSheetByName('Журнал');
    j.getRange('G1').setValue('opID');
    const read = (sh, n) => sh.getRange(1, 1, sh.getMaxRows(), n).getValues();
    const free = (rows, col) => rows.findIndex((r, i) => i > 0 && r[col] === '') + 1 || rows.length + 1;
    const put = (sh, row, vals) => {
      if (row > sh.getMaxRows()) sh.insertRowAfter(sh.getMaxRows());
      sh.getRange(row, 1, 1, vals.length).setValues([vals]);
    };
    const head = read(p, 14)[0];
    req.drugs.forEach(d => {
      const rows = read(p, 14);
      if (!rows.some(r => r[0] === d.ID)) put(p, free(rows, 1), head.map(h => d[h] || ''));
    });
    req.log.forEach(l => {
      const rows = read(j, 7);
      if (!rows.some(r => r[6] === l.op)) put(j, free(rows, 1), [new Date(l.time), l.name, l.act, l.qty, '', '', l.op]);
    });
    const drugs = read(p, 14).slice(1).filter(r => r[1] !== '').map(r => Object.fromEntries(head.map((h, i) =>
      [h, r[i] instanceof Date ? Utilities.formatDate(r[i], tz, 'yyyy-MM-dd') : r[i]])));
    const log = read(j, 7).map((r, i) => ({r, i})).slice(1).filter(x => x.r[1] !== '' && x.r[0] instanceof Date)
      .map(x => ({op: x.r[6] || 'row' + x.i, time: x.r[0].toISOString(), name: x.r[1], act: x.r[2], qty: Number(x.r[3])}));
    return out({drugs, log});
  } finally { lock.releaseLock(); }
}
const out = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
