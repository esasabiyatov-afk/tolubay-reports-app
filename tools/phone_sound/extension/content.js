// Звук на телефон: следит за видео (YouTube или любой сайт с плеером) и шлёт состояние; кнопка «📱» — QR-код для телефона.
(() => {
  const isYT = /(^|\.)youtube(-nocookie)?\.com$/.test(location.hostname);
  let video = null, lastKey = '', lastSent = 0, lastPos = 0, timer = null, status = '';

  function videoId() {
    if (!isYT) return null;
    const u = new URL(location.href);
    if (u.pathname === '/watch') return u.searchParams.get('v');
    const m = u.pathname.match(/^\/(shorts|live|embed)\/([\w-]{11})/);
    return m ? m[2] : null;
  }
  function isAd() {
    const p = document.querySelector('#movie_player');
    return !!(p && p.classList.contains('ad-showing'));
  }
  // на других сайтах — самое большое видео в этой рамке (мелкие — реклама и превью)
  function findVideo() {
    if (isYT) return document.querySelector('video.html5-main-video') || document.querySelector('video');
    let best = null, size = 0;
    for (const v of document.querySelectorAll('video')) {
      const s = v.clientWidth * v.clientHeight;
      if (v.clientWidth >= 300 && s > size) { best = v; size = s; }
    }
    return best;
  }
  const active = () => video && (isYT ? !!videoId() : video.currentTime > 0 && video.duration > 60);
  const key = () => (isYT ? videoId() : video.currentSrc) + '|' + (!video.paused && !isAd() && video.readyState > 2) + '|' + isAd();

  function send() {
    if (!active()) return;
    const ad = isAd();
    if (!ad) lastPos = video.currentTime;
    const playing = !video.paused && !ad && video.readyState > 2;
    lastKey = key();
    lastSent = Date.now();
    try {
      chrome.runtime.sendMessage(
        { type: 'state', v: videoId(), src: isYT ? '' : video.currentSrc, p: lastPos, local: Date.now(), s: playing, r: video.playbackRate },
        res => {
          status = res && res.off ? 'выключено' : res && res.nosrc ? 'не нашёл поток видео — перезапустите фильм' :
                   res && res.ok ? 'передаётся' : 'нет связи' + (res && res.status ? ' (' + res.status + ')' : '');
          updateButton();
        }
      );
    } catch (e) { /* дополнение перезагружено — страницу надо обновить */ }
  }
  function sendSoon() { clearTimeout(timer); timer = setTimeout(send, 200); }

  const EVENTS = ['play', 'playing', 'pause', 'seeked', 'ratechange', 'waiting'];
  setInterval(() => {
    const v = findVideo();
    if (v !== video) {
      if (video) EVENTS.forEach(e => video.removeEventListener(e, sendSoon));
      video = v;
      if (video) EVENTS.forEach(e => video.addEventListener(e, sendSoon));
    }
    if (!active()) return;
    if (!btn.isConnected) document.documentElement.appendChild(btn);
    const playing = !video.paused && !isAd() && video.readyState > 2;
    // изменилось видео/реклама — сразу; во время показа — раз в 5 с (по ним телефон сверяет часы)
    if (key() !== lastKey || (playing && Date.now() - lastSent > 5000)) send();
  }, 1000);
  // Кнопка и окно с QR-кодом
  const btn = document.createElement('div');
  btn.textContent = '📱';
  btn.title = 'Звук на телефон';
  Object.assign(btn.style, {
    position: 'fixed', left: '12px', [isYT ? 'bottom' : 'top']: '12px', zIndex: 2147483647, cursor: 'pointer',
    font: '22px sans-serif', background: '#fff', borderRadius: '50%', width: '44px', height: '44px',
    lineHeight: '44px', textAlign: 'center', boxShadow: '0 2px 8px rgba(0,0,0,.4)'
  });
  function updateButton() { btn.title = 'Звук на телефон' + (status ? ': ' + status : ''); }
  btn.onclick = showQr;  // кнопку показываем, когда в этой рамке найдено видео

  function showQr() {
    chrome.runtime.sendMessage({ type: 'info' }, info => {
      const box = document.createElement('div');
      Object.assign(box.style, {
        position: 'fixed', inset: 0, zIndex: 2147483647, background: 'rgba(0,0,0,.6)',
        display: 'flex', alignItems: 'center', justifyContent: 'center'
      });
      if (!info.url) {
        alert('Звук на телефон: ' + info.error + '. Попробуйте ещё раз через минуту.');
        return;
      }
      const qr = qrcode(0, 'M');
      qr.addData(info.url);
      qr.make();
      // YouTube запрещает innerHTML (Trusted Types) — собираем окно по элементам
      const el = (tag, css, text) => {
        const e = document.createElement(tag);
        if (css) e.style.cssText = css;
        if (text) e.textContent = text;
        return e;
      };
      const card = el('div', 'background:#fff;color:#000;padding:24px;border-radius:12px;text-align:center;font:16px sans-serif;max-width:420px');
      card.appendChild(el('div', 'font-size:20px;font-weight:bold;margin-bottom:8px', 'Звук на телефон'));
      card.appendChild(el('div', '', 'Отсканируйте камерой телефона и нажмите там «Включить звук».'));
      const img = el('img', 'display:block;margin:8px auto');
      img.src = qr.createDataURL(7, 12);
      card.appendChild(img);
      card.appendChild(el('div', 'font-size:12px;word-break:break-all;color:#555', info.url));
      const label = el('label', 'display:block;margin:12px 0');
      const on = el('input');
      on.type = 'checkbox';
      on.checked = info.enabled;
      on.onchange = () => chrome.runtime.sendMessage({ type: 'enable', enabled: on.checked }, () => { if (on.checked) send(); });
      label.appendChild(on);
      label.appendChild(document.createTextNode(' передавать на телефон'));
      card.appendChild(label);
      card.appendChild(el('div', 'font-size:13px;color:#555', 'Состояние: ' + (status || 'ещё ничего не передавалось')));
      const close = el('button', 'margin-top:12px;font-size:16px;padding:6px 24px', 'Закрыть');
      close.onclick = () => box.remove();
      card.appendChild(close);
      box.appendChild(card);
      box.onclick = e => { if (e.target === box) box.remove(); };
      document.documentElement.appendChild(box);
    });
  }
})();
