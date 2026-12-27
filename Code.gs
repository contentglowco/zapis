// Booking backend. Paste into Extensions → Apps Script of an empty Google Sheet.
// Telegram (optional): Project settings → Script properties → BOT_TOKEN and CHAT_ID. Never put the token on GitHub.
const TIMES = ['09:00','10:00','11:00','12:00','14:00','15:00','16:00','17:00'];
function table() { return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }
function rows() { const s = table(); return s.getLastRow() ? s.getDataRange().getValues() : []; }
function reply(d) { return ContentService.createTextOutput(JSON.stringify(d)).setMimeType(ContentService.MimeType.JSON); }
// public: only busy hours, never names or phones. To free a slot, delete its row.
function doGet(e) { return reply({ busy: rows().filter(r => r[0] === e.parameter.date).map(r => r[1]) }); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    const clean = (v, n) => String(v || '').trim().slice(0, n);
    const date = clean(d.date, 10), time = clean(d.time, 5), name = clean(d.name, 40);
    const service = clean(d.service, 40), phone = clean(d.phone, 16).replace(/ /g, '');
    const today = Utilities.formatDate(new Date(), 'Europe/Chisinau', 'yyyy-MM-dd');
    if (d.site || !/^\d{4}-\d{2}-\d{2}$/.test(date) || date <= today || TIMES.indexOf(time) < 0 || !name || !/^\+?\d{8,15}$/.test(phone)) return reply({ error: 'err' });
    const all = rows();
    if (all.some(r => r[0] === date && r[1] === time)) return reply({ error: 'busy' });
    if (all.filter(r => r[0] === date && String(r[4]) === phone).length >= 2) return reply({ error: 'limit' });
    // the leading apostrophe keeps every cell plain text (no formulas, no date conversion)
    table().appendRow([date, time, service, name, phone].map(v => "'" + v));
    notify('Новая запись: ' + date + ' ' + time + '\n' + service + '\n' + name + ', ' + phone);
    return reply({ ok: true });
  } finally { lock.releaseLock(); }
}
function notify(text) {
  const p = PropertiesService.getScriptProperties(), token = p.getProperty('BOT_TOKEN'), chat = p.getProperty('CHAT_ID');
  if (!token || !chat) return;
  try { UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', { method: 'post', payload: { chat_id: chat, text: text }, muteHttpExceptions: true }); }
  catch (err) { console.log('Telegram notification failed'); }
}
