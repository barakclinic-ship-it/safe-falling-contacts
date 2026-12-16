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
 *
 * ספר טלפונים משותף: אנשי הקשר מה-CSV נשמרים בקובץ פרטי בגוגל דרייב של בעל הסקריפט
 * (לא בגיליון). הדף יכול רק לשאול "מה הטלפון של X" ולא לקבל את כל הרשימה.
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
  if (e.parameter.lookup) return out_(Object.assign({ ok: true }, lookup_(e.parameter.lookup)));
  if (e.parameter.survey) return out_(surveyRows_());
  if (e.parameter.bookSize) return out_({ ok: true, total: bookRaw_().length });
  return out_(readAll_());
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'json' }); }
  if (b.action === 'survey') return out_(survey_(b)); // public: anyone with the homework page can answer
  if ((b.key || '') !== key_()) return out_({ ok: false, error: 'key' });
  if (b.action === 'bookAdd') { const lk = LockService.getScriptLock(); lk.waitLock(20000); try { return out_(Object.assign({ ok: true }, bookAdd_(b.entries))); } finally { lk.releaseLock(); } }
  if (b.action === 'bookClear') { bookFile_().setContent('[]'); return out_({ ok: true, total: 0 }); }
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

/* ───────── shared phone book (private Drive file, lookup only) ───────── */
function skHe(w){w=w.replace(/(.)\1+/g,'$1').replace(/[הא]+$/,m=>m.length>1?m[0]:m);w=w.replace(/ג['׳]/g,'J').replace(/[זצ]['׳]/g,m=>m[0]=='ז'?'J':'C');
  const M={'ב':'B','ג':'G','ד':'D','ה':'K','ח':'K','כ':'K','ך':'K','ק':'K','ט':'T','ת':'T','ל':'L','מ':'M','ם':'M','נ':'N','ן':'N','ס':'S','ש':'S','צ':'C','ץ':'C','פ':'P','ף':'P','ר':'R','ז':'Z','J':'J','C':'C'};
  let o='';[...w].forEach((c,i)=>{if(c=='ו'){if(i==0)o+='B';return}if(c=='י'){if(i==0)o+='Y';return}if(c=='ה'&&i==w.length-1)return;o+=M[c]||''});
  return o.replace(/(.)\1+/g,'$1')}
function skEn(w){w=w.toLowerCase().replace(/[^a-z]/g,'');
  w=w.replace(/^ye?h/,'yk').replace(/ich$/,'iC').replace(/(tz|ts)/g,'C').replace(/(sh|sch)/g,'S').replace(/(ch|kh|ck)/g,'K').replace(/(ph|f)/g,'P').replace(/th/g,'T').replace(/h$/,'');
  const M={b:'B',v:'B',w:'B',g:'G',d:'D',h:'K',k:'K',c:'K',q:'K',t:'T',l:'L',m:'M',n:'N',s:'S',p:'P',r:'R',z:'Z',j:'J',x:'KS',C:'C',S:'S',K:'K',P:'P',T:'T'};
  let o='';[...w].forEach((c,i)=>{if(c=='y'){if(i==0)o+='Y';return}if('aeiou'.includes(c))return;o+=M[c]||''});
  return o.replace(/(.)\1+/g,'$1')}
const heW=t=>(String(t||'').replace(/[׳'"`’״]/g,'').match(/[א-ת]+/g)||[]);
const enW=t=>(String(t||'').match(/[A-Za-z]+/g)||[]);
const hasSeq=(arr,seq)=>{for(let i=0;i+seq.length<=arr.length;i++){let ok=true;for(let j=0;j<seq.length;j++)if(arr[i+j]!==seq[j]){ok=false;break}if(ok)return true}return false};
function bookEntry(raw,full,ph){const he=heW(raw);return{name:full,ph,he,sk:he.map(skHe),skEn:enW(raw).map(skEn)}}
function findIn(B,name){
  const T=heW(name);if(T.length<2)return{status:'short'};
  let hits=B.filter(c=>hasSeq(c.he,T)),fuzzy=false;
  if(!hits.length){const K=T.map(skHe);if(K.every(x=>x)&&K.join('').length>=3){hits=B.filter(c=>hasSeq(c.sk,K)||hasSeq(c.skEn,K));fuzzy=true}}
  if(!hits.length)return{status:'none'};
  const phs=[...new Set(hits.map(h=>h.ph))];
  if(phs.length>1)return{status:'many',hits,fuzzy};
  return{status:'one',ph:phs[0],cname:hits[0].name,fuzzy,hits};
}
function norm_(p){let d=String(p||'').replace(/\D/g,'');if(d.startsWith('972'))d='0'+d.slice(3);if(d&&!d.startsWith('0'))d='0'+d;return d}
function bookFile_(){
  const props=PropertiesService.getScriptProperties();let id=props.getProperty('BOOK_FILE');
  if(id){try{return DriveApp.getFileById(id)}catch(e){}}
  const f=DriveApp.createFile('sfc-phonebook.json','[]','application/json');props.setProperty('BOOK_FILE',f.getId());return f;
}
function bookRaw_(){try{return JSON.parse(bookFile_().getBlob().getDataAsString('UTF-8'))}catch(e){return []}}
let BOOK_CACHE_=null;
function book_(){if(!BOOK_CACHE_)BOOK_CACHE_=bookRaw_().map(([n,ph])=>bookEntry(n,n,ph));return BOOK_CACHE_}
function bookAdd_(entries){
  const cur=bookRaw_(),seen=new Set(cur.map(x=>x[0]+'|'+x[1]));let added=0;
  for(const e of entries||[]){if(!Array.isArray(e)||!e[0]||!e[1])continue;const ph=norm_(e[1]);if(ph.length<9||ph.length>10)continue;const k=e[0]+'|'+ph;if(!seen.has(k)){seen.add(k);cur.push([String(e[0]).slice(0,120),ph]);added++}}
  bookFile_().setContent(JSON.stringify(cur));return {added,total:cur.length};
}
function lookup_(name){
  const f=findIn(book_(),name);
  if(f.status==='one')return {status:'one',ph:f.ph,cname:f.cname,fuzzy:f.fuzzy};
  if(f.status==='many'){const m=new Map();f.hits.forEach(h=>{if(!m.has(h.ph))m.set(h.ph,h.name)});return {status:'many',fuzzy:f.fuzzy,options:[...m].slice(0,4).map(([ph,name])=>({ph,name}))}}
  return {status:f.status};
}

/* להרצה פעם אחת מהעורך: מאשר גישה לדרייב לספר הטלפונים */
function authorizeDrive(){ const f=bookFile_(); f.setContent(f.getBlob().getDataAsString('UTF-8')||'[]'); Logger.log('ספר טלפונים: '+f.getName()); }

/* ───────── homework questionnaire (public, append-only) ───────── */
const SURVEY = 'שאלון';
const SURVEY_COLS = ['תאריך','שם','טלפון','מקצוע / תחום','איזור','כמה נוגע (1-5)','כמה נוגע','למה','האם יעסוק בזה','מה יכול לתרום','פירוט תרומה','קורס מדריכים','פורמט מועדף','נפילה בטוחה דרך התחום שלי','מה הפתיע','מה יכול לעצור','מי עוד צריך להיות בקהילה','ריטריט'];
function survey_(b) {
  const f = b.data || {};
  if (b.hp) return { ok: true };                       // bots fill the hidden field
  const t = (v, n) => String(v == null ? '' : v).slice(0, n || 2000);
  const j = v => (Array.isArray(v) ? v : []).map(x => t(x, 80)).join(', ');
  if (!t(f.name, 80).trim()) return { ok: false, error: 'name' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    let sh = ss.getSheetByName(SURVEY);
    if (!sh) { sh = ss.insertSheet(SURVEY); sh.appendRow(SURVEY_COLS); sh.setFrozenRows(1); sh.setRightToLeft(true); }
    const touch = Array.isArray(f.touch) ? t(f.touch[0], 40) : '';
    const n = ['כמעט לא','מעט','בינוני','הרבה','מאוד, זה אישי'].indexOf(touch) + 1;
    const phone = t(f.phone, 30);
    sh.appendRow([new Date(), t(f.name, 80), phone ? "'" + phone : '', t(f.prof, 120), t(f.city, 80), n || '', touch, t(f.story),
      j(f.engage), j(f.give), t(f.giveTxt), j(f.course), t(f.fmt, 80), t(f.idea), t(f.insight), t(f.block), t(f.who), (f.retreat || []).length ? 'כן' : '']);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* תשובות השאלון לדשבורד (רק עם סיסמה) */
function surveyRows_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SURVEY);
  if (!sh || sh.getLastRow() < 2) return { ok: true, cols: SURVEY_COLS, rows: [] };
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, SURVEY_COLS.length).getDisplayValues();
  return { ok: true, cols: SURVEY_COLS, rows: v.filter(r => r[1]) };
}
