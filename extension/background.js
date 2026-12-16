// Opens (or reuses) the WhatsApp Web tab for the next message.
const sendUrl = (p) => `https://web.whatsapp.com/send?phone=${p.phone}&text=${encodeURIComponent(p.text)}`;
async function openFor(p) {
  const tabs = await chrome.tabs.query({ url: 'https://web.whatsapp.com/*' });
  if (tabs.length) {
    await chrome.tabs.update(tabs[0].id, { url: sendUrl(p), active: true });
  } else {
    await chrome.tabs.create({ url: sendUrl(p), active: true });
  }
}
chrome.runtime.onMessage.addListener((m, _s, reply) => {
  if (m.type === 'open' && m.person) { openFor(m.person).then(() => reply({ ok: true })); return true; }
});
