// Oila shajarasi — Google Sheets backend (Apps Script)
// 1) Google Cloud Console'da OAuth Client ID (Web) yarating va quyiga qo'ying.
// 2) Deploy → Web app: Execute as = Me, Who has access = Anyone.
// Kirish faqat Google tokeni orqali tekshiriladi. Skript egasi = admin, qolganlari "Users" varag'idagi ro'yxat bo'yicha.
const CLIENT_ID = '13194419555-ns27latjqnb6kpr5q6dr3c0hgl69u8qt.apps.googleusercontent.com';
const TB = {
  persons: ['id','last','first','middle','gender','birth','bplace','death','dplace','phone','address','job','edu','bio','notes','source','photo','pm','ctype','upd','del'],
  marriages: ['id','a','b','status','date','place','note','upd','del'],
  events: ['id','pid','date','title','place','desc','upd','del']
};
function sh_(name, cols) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(cols); s.getRange('A:Z').setNumberFormat('@'); s.setFrozenRows(1); }
  return s;
}
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function obj_(head, r) { const o = {}; head.forEach((k, i) => o[k] = String(r[i])); return o; }
function rows_(tb) { const v = sh_(tb, TB[tb]).getDataRange().getValues(); const h = v.shift(); return v.filter(r => r[0] !== '').map(r => obj_(h, r)); }
function user_(tok) {
  if (!tok) return null;
  const r = JSON.parse(UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(tok), { muteHttpExceptions: true }).getContentText());
  if (!r.email || r.aud !== CLIENT_ID) return null;
  const em = r.email.toLowerCase();
  if (em === Session.getEffectiveUser().getEmail().toLowerCase()) return { em, role: 'admin' };
  const u = sh_('Users', ['email', 'role']).getDataRange().getValues().find(x => String(x[0]).toLowerCase() === em);
  return u ? { em, role: String(u[1] || 'viewer') } : null; // role: admin | editor | viewer
}
function log_(who, tb, id, oldR, newR) {
  const s = sh_('ChangeLog', ['time','user','table','id','old','new']);
  const j = o => o ? JSON.stringify(o, (k, v) => k === 'photo' ? undefined : v) : '';
  s.appendRow([new Date().toISOString(), who, tb, id, j(oldR), j(newR)]);
}
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(25000);
  try {
    const d = JSON.parse(e.postData.contents), u = user_(d.token);
    if (!u) return out_({ error: 'auth' });
    if (d.action === 'list') {
      const data = {}; for (const k in TB) data[k] = rows_(k).filter(r => r.del !== '1');
      return out_({ role: u.role, data });
    }
    if (d.action === 'upsert') {
      if (u.role === 'viewer') return out_({ error: 'perm' });
      const tb = d.table; if (!TB[tb]) return out_({ error: 'bad' });
      const s = sh_(tb, TB[tb]), v = s.getDataRange().getValues();
      const i = v.findIndex((r, j) => j > 0 && String(r[0]) === d.row.id);
      const cur = i > 0 ? obj_(v[0], v[i]) : null;
      if (cur && !d.force && d.base && cur.upd !== d.base) return out_({ conflict: true, row: cur });
      const row = Object.assign({}, d.row, { upd: new Date().toISOString() });
      const vals = TB[tb].map(c => String(row[c] == null ? '' : row[c]));
      s.getRange(i > 0 ? i + 1 : s.getLastRow() + 1, 1, 1, vals.length).setValues([vals]);
      log_(u.em, tb, row.id, cur, row);
      return out_({ ok: true, row });
    }
    return out_({ error: 'bad' });
  } finally { lock.releaseLock(); }
}
function doGet() { return out_({ ok: true }); }
