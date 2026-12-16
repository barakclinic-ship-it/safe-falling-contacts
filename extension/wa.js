// Runs on WhatsApp Web: sends the drafted message for the current person, waits a random delay, moves on.
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
const get = async () => (await chrome.storage.local.get('sfc')).sfc;
const put = (sfc) => chrome.storage.local.set({ sfc });
const rand = (a, b) => Math.round((a + Math.random() * (b - a)) * 1000);

let box;
function overlay(html) {
  if (!box) {
    box = document.createElement('div');
    box.style.cssText = 'position:fixed;top:12px;left:12px;z-index:99999;background:#111;color:#fff;font:14px/1.5 Arial,sans-serif;padding:12px 14px;border-radius:8px;direction:rtl;max-width:300px;box-shadow:0 4px 16px rgba(0,0,0,.3)';
    document.body.appendChild(box);
  }
  box.innerHTML = html + '<div style="margin-top:8px"><button id="sfc-stop" style="background:#fff;color:#111;border:0;border-radius:4px;padding:6px 12px;font-weight:bold;cursor:pointer">עצירה</button></div>';
  box.querySelector('#sfc-stop').onclick = async () => { const s = await get(); if (s) { s.running = false; await put(s); } overlay('נעצר. אפשר לסגור.'); };
}
const esc = (s) => String(s).replace(/[&<>]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));

function findSend() {
  const icon = document.querySelector('[data-icon="send"], [data-icon="wds-ic-send-filled"]');
  if (icon) return icon.closest('button') || icon.parentElement;
  return document.querySelector('footer button[aria-label="Send"], footer button[aria-label="שליחה"], footer button[aria-label="שלח"]');
}
function invalidPopup() {
  const t = document.querySelector('[role="dialog"]')?.innerText || '';
  return /invalid|לא תקין|אינו תקין|isn.t on WhatsApp|לא נמצא בוואטסאפ/i.test(t);
}
function composeText() {
  const ed = document.querySelector('footer [contenteditable="true"]');
  return ed ? ed.innerText.trim() : null;
}

async function step() {
  let s = await get();
  if (!s || !s.running) return;
  const p = s.queue[s.i];
  if (!p) { s.running = false; await put(s); overlay(`סיום ✓ נשלחו ${s.results.filter(r => r.ok).length} מתוך ${s.queue.length}`); return; }

  // Only act on the page load we navigated for this person.
  if (s.openedFor !== s.i + 1) {
    s.openedFor = s.i + 1; await put(s);
    location.href = `https://web.whatsapp.com/send?phone=${p.phone}&text=${encodeURIComponent(p.text)}`;
    return;
  }

  overlay(`(${s.i + 1}/${s.queue.length}) פותח צ׳אט עם <b>${esc(p.name)}</b>…`);
  let btn = null, bad = false;
  for (let t = 0; t < 90; t++) { // up to ~90s for WhatsApp Web to load
    bad = invalidPopup(); if (bad) break;
    btn = findSend(); if (btn && composeText()) break;
    await sleep(1000);
  }
  s = await get(); if (!s || !s.running) { overlay('נעצר.'); return; }

  let ok = false, why = '';
  if (bad) why = 'המספר לא בוואטסאפ';
  else if (!btn) why = 'וואטסאפ ווב לא נטען';
  else {
    await sleep(800 + Math.random() * 1500);
    btn.click();
    for (let t = 0; t < 10; t++) { await sleep(500); if (!composeText()) { ok = true; break; } }
    if (!ok) why = 'ההודעה לא נשלחה';
  }
  s.results.push({ id: p.id, name: p.name, ok, why, at: Date.now() });
  s.i++;
  if (s.i >= s.queue.length) { s.running = false; await put(s); overlay(`סיום ✓ נשלחו ${s.results.filter(r => r.ok).length} מתוך ${s.queue.length}`); return; }

  const wait = rand(s.min, s.max);
  s.nextAt = Date.now() + wait; await put(s);
  const next = s.queue[s.i];
  for (;;) {
    const left = Math.round((s.nextAt - Date.now()) / 1000);
    const cur = await get(); if (!cur || !cur.running) { overlay('נעצר.'); return; }
    if (left <= 0) break;
    overlay(`${ok ? '✓ נשלח ל' : '✗ לא נשלח ל'}${esc(p.name)}${why ? ' (' + why + ')' : ''}<br>הבא: <b>${esc(next.name)}</b> בעוד ${left} שניות<br>${s.i}/${s.queue.length}`);
    await sleep(1000);
  }
  s = await get(); if (!s || !s.running) return;
  s.openedFor = s.i + 1; await put(s);
  location.href = `https://web.whatsapp.com/send?phone=${next.phone}&text=${encodeURIComponent(next.text)}`;
}
step();
