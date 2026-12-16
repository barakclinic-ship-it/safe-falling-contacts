/**
 * אנשי קשר – קהילת נפילה בטוחה
 * API קטן מעל הגיליון: הדף ב-GitHub Pages קורא וכותב דרכו.
 *
 * התקנה (פעם אחת):
 * 1. בגיליון: הרחבות > Apps Script. מוחקים את מה שיש ומדביקים את הקובץ הזה.
 * 2. הגדרות הפרויקט (גלגל שיניים) > מאפייני סקריפט > מוסיפים KEY עם סיסמה משותפת לך ולעמית.
 * 3. פריסה > פריסה חדשה > סוג: אפליקציית אינטרנט.
 *    הפעלה בתור: אני.  מי יכול לגשת: כל אחד.
 * 4. מאשרים הרשאות ומעתיקים את כתובת ה-Web app (מסתיימת ב-/exec).
 */

const SHEET = 'אנשי קשר';
const POOLS = 'מאגרים';
const COLS = ['id', 'name', 'phone', 'email', 'city', 'age', 'prof', 'pool', 'isGroup', 'invited', 'attended', 'note', 'updated'];

function key_() { return PropertiesService.getScriptProperties().getProperty('KEY') || ''; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function sh_(n) { return SpreadsheetApp.getActive().getSheetByName(n); }
const yes_ = v => v === true || String(v).trim() === 'כן';

function readAll_() {
  const s = sh_(SHEET), last = s.getLastRow();
  const vals = last > 1 ? s.getRange(2, 1, last - 1, COLS.length).getDisplayValues() : [];
  const people = [];
  vals.forEach((r, i) => {
    if (!r[0] && !r[1]) return;
    people.push({
      id: r[0], name: r[1], phone: r[2], email: r[3], city: r[4],
      age: r[5] ? Number(r[5]) || null : null, prof: r[6], pool: r[7],
      isGroup: yes_(r[8]), invited: yes_(r[9]), attended: yes_(r[10]),
      note: r[11], updated: r[12], order: i
    });
  });
  const ps = sh_(POOLS), pl = ps.getLastRow();
  const pools = pl > 1 ? ps.getRange(2, 1, pl - 1, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean) : [];
  return { ok: true, people, pools };
}

function row_(p) {
  const now = Utilities.formatDate(new Date(), 'Asia/Jerusalem', 'dd/MM/yyyy HH:mm') + (p.by ? ' · ' + p.by : '');
  return [p.id, p.name || '', p.phone || '', p.email || '', p.city || '', p.age ? Number(p.age) : '',
    p.prof || '', p.pool || '', p.isGroup ? 'כן' : '', p.invited ? 'כן' : '', p.attended ? 'כן' : '', p.note || '', now];
}

function findRow_(s, id) {
  const last = s.getLastRow();
  if (last < 2) return 0;
  const ids = s.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function doGet(e) {
  if ((e.parameter.key || '') !== key_()) return out_({ ok: false, error: 'key' });
  return out_(readAll_());
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }
  if ((b.key || '') !== key_()) return out_({ ok: false, error: 'key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sh_(SHEET);
    if (b.action === 'upsert' && b.person && b.person.id) {
      const r = findRow_(s, b.person.id), v = row_(Object.assign({ by: b.by }, b.person));
      s.getRange(r || s.getLastRow() + 1, 1, 1, v.length).setValues([v]);
    } else if (b.action === 'delete' && b.id) {
      const r = findRow_(s, b.id);
      if (r) s.deleteRow(r);
    } else if (b.action === 'setPools' && Array.isArray(b.pools)) {
      const ps = sh_(POOLS);
      if (ps.getLastRow() > 1) ps.getRange(2, 1, ps.getLastRow() - 1, 1).clearContent();
      const list = b.pools.map(x => String(x).trim()).filter(Boolean);
      if (list.length) ps.getRange(2, 1, list.length, 1).setValues(list.map(x => [x]));
    }
    SpreadsheetApp.flush();
    return out_(readAll_());
  } finally {
    lock.releaseLock();
  }
}
