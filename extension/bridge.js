// Runs on the contacts page: passes the queue to the extension and reports progress back.
const post = (o) => window.postMessage({ src: 'sfc-ext', ...o }, location.origin);
async function state() { return (await chrome.storage.local.get('sfc')).sfc || null; }
window.addEventListener('message', async (e) => {
  if (e.source !== window || !e.data || e.data.src !== 'sfc-page') return;
  const d = e.data;
  if (d.type === 'hello') { post({ type: 'ready', state: await state() }); }
  if (d.type === 'start' && Array.isArray(d.queue) && d.queue.length) {
    const min = Math.max(10, +d.min || 30), max = Math.max(min, +d.max || 90);
    const sfc = { queue: d.queue, i: 0, running: true, min, max, results: [], openedFor: 1, nextAt: 0, startedAt: Date.now() };
    await chrome.storage.local.set({ sfc });
    chrome.runtime.sendMessage({ type: 'open', person: d.queue[0] });
    post({ type: 'state', state: sfc });
  }
  if (d.type === 'stop') {
    const s = await state(); if (s) { s.running = false; await chrome.storage.local.set({ sfc: s }); }
  }
});
chrome.storage.onChanged.addListener((ch) => { if (ch.sfc) post({ type: 'state', state: ch.sfc.newValue }); });
window.addEventListener('DOMContentLoaded', async () => post({ type: 'ready', state: await state() }));
