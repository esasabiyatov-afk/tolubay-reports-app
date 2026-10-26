// Звук на телефон: пишет состояние видео (id, позиция, пуск/пауза) в «ящик» на npoint.io, телефон его читает.
// Часы ПК и телефона не сверяем (на 03 они отстают на минуты): в сообщении — момент по часам ПК, когда запись
// дойдёт до сервера (+ половина обычного времени ответа), телефон сам находит разницу часов по приходу сообщений.
const PAGE = 'https://esasabiyatov-afk.github.io/phone-sound/';

// один ящик на всё время: пока он создаётся (на 03 это бывает долго), остальные вызовы ждут его же,
// а не создают свои — иначе QR-код показывает один ящик, а состояние пишется в другой
let boxPromise = null;
function box() {
  if (!boxPromise) {
    boxPromise = (async () => {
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
    })();
    boxPromise.catch(() => { boxPromise = null; });
  }
  return boxPromise;
}

// Другие сайты (кино): видео идёт потоком m3u8 через свой плеер, адреса у video нет (blob:). Запоминаем по вкладке
// первый плейлист после паузы в запросах — это общий плейлист фильма (следом сразу грузятся плейлисты качеств).
const streams = {};  // tabId -> { url, at }
chrome.webRequest.onBeforeRequest.addListener(d => {
  if (d.tabId < 0 || !/\.m3u8?(\?|#|$)/i.test(new URL(d.url).pathname + '?')) return;
  const s = streams[d.tabId];
  if (!s || Date.now() - s.at > 5000) streams[d.tabId] = { url: d.url, at: Date.now() };
  else s.at = Date.now();
}, { urls: ['<all_urls>'] });
chrome.tabs.onRemoved.addListener(id => { delete streams[id]; });

const rtts = [];
let seq = 0, pending = null, writing = false, lastResult = { ok: false };

// половина самого быстрого ответа: запись почти никогда не доходит раньше — телефон не убежит вперёд
function halfRtt() {
  return rtts.length ? Math.min(...rtts) / 2 : 150;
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
      v: m.v, u: m.u, t: m.t, s: m.s, r: m.r, n: ++seq,
      p: m.s ? m.p + (now - m.local + h) / 1000 * m.r : m.p,
      c: Math.round(now + h)
    });
    try {
      const r = await fetch('https://api.npoint.io/' + (await box()), {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body
      });
      if (r.ok) rtts.push(Date.now() - now);
      if (rtts.length > 30) rtts.shift();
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
      if (!msg.v) {  // не YouTube: адрес файла видео или пойманный плейлист этой вкладки
        const tab = sender.tab || {};
        msg.u = msg.src && /^https?:/.test(msg.src) ? msg.src : (streams[tab.id] || {}).url;
        msg.t = tab.title || '';
        if (!msg.u) return reply({ ok: false, nosrc: true });
      }
      pending = msg;
      await writeLoop();
      reply(lastResult);
    }
  })();
  return true;
});
