// Звук на телефон: пишет состояние видео (id, позиция, пуск/пауза) в «ящик» на npoint.io, телефон его читает.
// Часы ПК и телефона не сверяем (на 03 они отстают на минуты): в сообщении — момент по часам ПК, когда запись
// дойдёт до сервера (+ половина обычного времени ответа), телефон сам находит разницу часов по приходу сообщений.
const PAGE = 'https://esasabiyatov-afk.github.io/phone-sound/';

async function box() {
  let { box } = await chrome.storage.local.get('box');
  if (!box) {
    const r = await fetch('https://www.npoint.io/documents', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ contents: {}, original_contents: '{}' })
    });
    box = (await r.json()).token;
    await chrome.storage.local.set({ box });
  }
  return box;
}

const rtts = [];
let seq = 0, pending = null, writing = false, lastResult = { ok: false };

function halfRtt() {
  if (!rtts.length) return 300;
  const s = [...rtts].sort((a, b) => a - b);
  return s[Math.floor(s.length / 2)] / 2;
}

// пишем только самое свежее состояние и строго по одному — чтобы старое не затёрло новое
async function writeLoop() {
  if (writing) return;
  writing = true;
  while (pending) {
    const m = pending;
    pending = null;
    const now = Date.now(), h = halfRtt();
    const body = JSON.stringify({
      v: m.v, s: m.s, r: m.r, n: ++seq,
      p: m.s ? m.p + (now - m.local + h) / 1000 * m.r : m.p,
      c: Math.round(now + h)
    });
    try {
      const r = await fetch('https://api.npoint.io/' + (await box()), {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body
      });
      rtts.push(Date.now() - now);
      if (rtts.length > 15) rtts.shift();
      lastResult = { ok: r.ok, status: r.status };
    } catch (e) {
      lastResult = { ok: false, error: String(e) };
    }
  }
  writing = false;
}

chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  (async () => {
    if (msg.type === 'info') {
      const { enabled = true } = await chrome.storage.local.get('enabled');
      try {
        const b = await box();
        reply({ url: PAGE + '?k=' + b, enabled });
      } catch (e) {
        reply({ url: '', error: 'нет связи с npoint.io', enabled });
      }
    } else if (msg.type === 'enable') {
      await chrome.storage.local.set({ enabled: msg.enabled });
      reply({ ok: true });
    } else if (msg.type === 'state') {
      const { enabled = true } = await chrome.storage.local.get('enabled');
      if (!enabled) return reply({ ok: false, off: true });
      pending = msg;
      await writeLoop();
      reply(lastResult);
    }
  })();
  return true;
});
