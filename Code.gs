// Oila shajarasi — Google Apps Script API (Sheets = markaziy almashinuv, Drive = fotosuratlar)
// Sozlash: 1) EDIT_KEY ga o'zingiz o'ylab topgan uzun parol yozing (ixtiyoriy: VIEW_KEY — faqat ko'rish uchun).
// 2) Deploy → New deployment → Web app: Execute as = Me, Who has access = Anyone. 3) Triggers → backup (kunlik).
// Ilova havola (/exec) + kalit bilan ulanadi. Havola va kalitni faqat oilangizga bering.
const EDIT_KEY = 'CHANGE_ME_uzun_parol';
const VIEW_KEY = ''; // ixtiyoriy
const TB = {
  persons: ['id','last','first','middle','gender','birth','bplace','death','dplace','phone','address','job','edu','bio','notes','source','photo','pfile','pm','ctype','upd','dev','del'],
  marriages: ['id','a','b','status','date','place','note','upd','dev','del'],
  events: ['id','pid','date','title','place','desc','upd','dev','del']
};
const cache = {};
function sh_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(cols); s.getRange('A:Z').setNumberFormat('@'); s.setFrozenRows(1); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function obj_(head, r) { const o = {}; head.forEach((k, i) => o[k] = String(r[i])); return o; }
function tbl_(tb) {
  if (cache[tb]) return cache[tb];
  const s = sh_(tb, TB[tb]), v = s.getDataRange().getValues(), idx = {};
  v.forEach((r, i) => { if (i > 0) idx[String(r[0])] = i + 1; });
  return cache[tb] = { s, v, idx, next: v.length + 1 };
}
function role_(k) {
  if (!k || EDIT_KEY.indexOf('CHANGE_ME') === 0) return null;
  if (k === EDIT_KEY) return 'editor';
  if (VIEW_KEY && k === VIEW_KEY) return 'viewer';
  return null;
}
function folder_() { const it = DriveApp.getFoldersByName('FamilyTree'); return it.hasNext() ? it.next() : DriveApp.createFolder('FamilyTree'); }

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents), role = role_(d.key);
    if (!role) return out_({ error: 'auth' });
    const now = new Date().toISOString();

    if (d.action === 'pull') { // faqat "since" dan keyin o'zgargan qatorlar (o'chirilganlari ham)
      const data = {};
      for (const k in TB) { const t = tbl_(k), h = t.v[0]; data[k] = t.v.slice(1).filter(r => r[0] !== '' && String(r[h.indexOf('upd')]) > (d.since || '')).map(r => obj_(h, r)); }
      return out_({ role, now, data });
    }

    if (role === 'viewer') return out_({ error: 'perm' });

    if (d.action === 'upload') { // takroriy yuklashdan himoya: cid -> fileId
      const P = PropertiesService.getScriptProperties(), key = 'u_' + d.cid, had = P.getProperty(key);
      if (had) return out_({ id: had });
      const blob = Utilities.newBlob(Utilities.base64Decode(d.data.split(',')[1]), 'image/jpeg', d.name);
      const id = folder_().createFile(blob).getId(); P.setProperty(key, id);
      return out_({ id });
    }

    if (d.action === 'push') {
      const log = sh_('ChangeLog', ['time','user','cid','table','id','op','device','old','new']);
      const n = log.getLastRow() - 1, done = new Set(n > 0 ? log.getRange(2, 3, n, 1).getValues().flat().map(String) : []);
      const results = [], logRows = [], J = o => o ? JSON.stringify(o, (k, v) => k === 'photo' ? undefined : v) : '';
      d.changes.forEach(c => {
        const t = tbl_(c.tb); if (!t) return results.push({ cid: c.cid, error: 'bad' });
        const i = t.idx[c.row.id], cur = i ? obj_(t.v[0], t.v[i - 1]) : null;
        if (done.has(String(c.cid))) return results.push({ cid: c.cid, ok: true, row: cur || c.row }); // qayta yuborilgan: dublikat yaratilmaydi
        if (cur && !c.force && c.base && cur.upd !== c.base) return results.push({ cid: c.cid, conflict: true, row: cur });
        const row = Object.assign({}, c.row, { upd: new Date().toISOString(), dev: c.dev });
        const vals = TB[c.tb].map(k => String(row[k] == null ? '' : row[k]));
        const r = i || t.next++;
        t.s.getRange(r, 1, 1, vals.length).setValues([vals]); t.v[r - 1] = vals; t.idx[row.id] = r;
        done.add(String(c.cid));
        logRows.push([row.upd, 'key:' + role, c.cid, c.tb, row.id, c.op, c.dev, J(cur), J(row)]);
        results.push({ cid: c.cid, ok: true, row });
      });
      if (logRows.length) log.getRange(log.getLastRow() + 1, 1, logRows.length, logRows[0].length).setValues(logRows);
      return out_({ results });
    }
    return out_({ error: 'bad' });
  } finally { lock.releaseLock(); }
}
function doGet() { return out_({ ok: true }); }

// Kunlik zaxira: jadvalning nusxasi "FamilyTree" papkasiga (Triggers orqali ulang).
function backup() {
  DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).makeCopy('Shajara zaxira ' + new Date().toISOString().slice(0, 10), folder_());
}
