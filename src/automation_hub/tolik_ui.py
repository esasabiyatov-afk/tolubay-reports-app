"""Толик — маскот приложения (только украшение). Отдаётся как /tolik.js; на отчёты и запросы к АБС не влияет.

Рисунок и сценки — из макета mockups/tolik/tolik-ui.html (ветка claude/gifted-ptolemy-xf1agu).
"""

TOLIK_JS = r"""(function () {
'use strict';
try {
// ===================== персонаж =====================
const BODY = '#4f8cff', SHADE = '#3a72e6', DARK = '#1e1b2e', SHOE = '#26304d', ACC = '#ff8a3d';
const NS = 'http://www.w3.org/2000/svg';
const cl = (x, a = 0, b = 1) => Math.max(a, Math.min(b, x));
const seg = (t, a, b) => cl((t - a) / (b - a));
const io = p => p < .5 ? 2 * p * p : 1 - (-2 * p + 2) ** 2 / 2;
const outC = p => 1 - (1 - p) ** 3;
const outB = p => p <= 0 ? 0 : 1 + 2.7 * (p - 1) ** 3 + 1.7 * (p - 1) ** 2;
const lerp = (a, b, p) => a + (b - a) * p;
const SH = {L: [57, 103], R: [103, 103]};          // плечи
const ARM = [16, 16];                               // плечо и предплечье
const REST = {L: [50, 127], R: [110, 127]};         // руки опущены
let uid = 0;

function makeRig(svg) {
  const id = 'r' + (uid++);
  const eye = (i, cx) => `
   <g id="${id}eye${i}" transform="translate(${cx} 78)">
    <clipPath id="${id}c${i}"><ellipse cx="0" cy="0" rx="11" ry="13"/></clipPath>
    <g class="eNormal">
     <ellipse class="white" cx="0" cy="0" rx="11" ry="13" fill="#fff"/>
     <g clip-path="url(#${id}c${i})">
      <g class="pupil"><circle r="5.8" fill="${DARK}"/><circle cx="2.2" cy="-2.4" r="2" fill="#fff"/><circle cx="-2" cy="2.4" r=".9" fill="#fff"/><g class="spark" display="none"><circle cx="-2.6" cy="-2.2" r="1.3" fill="#fff"/><path d="M2.4 1.2 l.7 1.6 l1.6 .7 l-1.6 .7 l-.7 1.6 l-.7 -1.6 l-1.6 -.7 l1.6 -.7z" fill="#fff"/></g></g>
      <rect class="lidT" x="-17" y="-31" width="34" height="18" fill="${BODY}"/>
      <ellipse class="lidB" cx="0" cy="24" rx="16" ry="11" fill="${BODY}"/>
     </g>
    </g>
    <path class="eLine" d="M-9.5 1 H9.5" stroke="${DARK}" stroke-width="3.2" stroke-linecap="round" display="none"/>
    <path class="eHappy" d="M-9.5 4 Q0 -10.5 9.5 4" stroke="${DARK}" stroke-width="3.4" stroke-linecap="round" fill="none" display="none"/>
    <path class="tear" d="M-4 11 q3 5 0 7 q-3 -2 0 -7Z" fill="#7cc4ff" display="none"/>
   </g>`;
  const arm = side => `<g class="arm${side}"><path class="limb" fill="none" stroke="${SHADE}" stroke-width="6.2" stroke-linecap="round" stroke-linejoin="round"/><circle class="hand" r="4.6" fill="${BODY}" stroke="${SHADE}" stroke-width="1.8"/></g>`;
  svg.innerHTML = `
   <ellipse class="shadow" cx="80" cy="142" rx="26" ry="4" fill="#1e1b2e" opacity=".13"/>
   <g class="propsFloor"></g>
   <g class="root">
    <g class="propsBack"></g>
    <g class="legL"><rect x="-4" y="0" width="8" height="14" rx="4" fill="${SHADE}"/><ellipse cx="-1" cy="15" rx="7" ry="3.6" fill="${SHOE}"/></g>
    <g class="legR"><rect x="-4" y="0" width="8" height="14" rx="4" fill="${SHADE}"/><ellipse cx="1" cy="15" rx="7" ry="3.6" fill="${SHOE}"/></g>
    <path class="cow" d="M80 55 q-3 -10 6 -12" stroke="${BODY}" stroke-width="4" stroke-linecap="round" fill="none"/>
    <clipPath id="${id}body"><path d="M80 53 C101 53 112 67 112 86 L111 103 C110 120 98 128 80 128 C62 128 50 120 49 103 L48 86 C48 67 59 53 80 53Z"/></clipPath>
    <path class="skin" d="M80 53 C101 53 112 67 112 86 L111 103 C110 120 98 128 80 128 C62 128 50 120 49 103 L48 86 C48 67 59 53 80 53Z" fill="${BODY}"/>
    <g clip-path="url(#${id}body)"><ellipse class="skinShade" cx="96" cy="118" rx="34" ry="30" fill="${SHADE}"/><ellipse cx="62" cy="70" rx="5" ry="8" fill="#fff" opacity=".3"/></g>
    ${eye(0, 67.5)}${eye(1, 92.5)}
    <ellipse class="blush" cx="59" cy="96" rx="6.5" ry="3.6" fill="#ff7aa2" opacity="0"/><ellipse class="blush" cx="101" cy="96" rx="6.5" ry="3.6" fill="#ff7aa2" opacity="0"/>
    <g class="propsFront"></g>
    ${arm('L')}${arm('R')}
    <g class="propsHand"></g>
   </g>
   <g class="propsGround"></g>
   <g class="fx"></g>`;
  const $ = s => svg.querySelector(s);
  const parts = {root: $('.root'), shadow: $('.shadow'), legL: $('.legL'), legR: $('.legR'), cow: $('.cow'),
    armL: $('.armL'), armR: $('.armR'), eyes: [svg.querySelector(`#${id}eye0`), svg.querySelector(`#${id}eye1`)],
    floor: $('.propsFloor'), ground: $('.propsGround'), back: $('.propsBack'), front: $('.propsFront'), hand: $('.propsHand'), fx: $('.fx')};
  const rig = {svg, parts, blinkAt: 0, blinkT: -9};

  // поза по умолчанию: руки задаются точкой кисти, локоть сгибается сам
  rig.base = () => ({x: 0, y: 0, rot: 0, sx: 1, sy: 1, hLx: REST.L[0], hLy: REST.L[1], hRx: REST.R[0], hRy: REST.R[1], legL: 0, legR: 0,
    lookX: 0, lookY: 0, lookOL: 0, lookOR: 0, lidT: .2, lidTL: null, lidTR: null, lidAng: 0, lidB: .08, mode: 'normal', eyeSL: 1, eyeSR: 1, cow: 0, phones: 0, glasses: 0, glassY: 0, noBlink: false, blush: 0, flush: 0, tear: 0, sit: 0, dangle: 0, swing: 0});

  // двузвенная рука: плечо → локоть → кисть (локоть смотрит наружу)
  function limb(side, hx, hy) {
    const [sx, sy] = SH[side], [a, b] = ARM;
    let dx = hx - sx, dy = hy - sy, d = Math.hypot(dx, dy);
    const max = a + b - .5; if (d > max) { dx *= max / d; dy *= max / d; d = max; }
    const th = Math.atan2(dy, dx), al = Math.acos(cl((a * a + d * d - b * b) / (2 * a * d), -1, 1));
    const sgn = side === 'L' ? 1 : -1;
    const ex = sx + a * Math.cos(th + sgn * al), ey = sy + a * Math.sin(th + sgn * al);
    return {d: `M${sx} ${sy} L${ex.toFixed(1)} ${ey.toFixed(1)} L${(sx + dx).toFixed(1)} ${(sy + dy).toFixed(1)}`, hx: sx + dx, hy: sy + dy};
  }
  rig.hands = s => ({L: limb('L', s.hLx, s.hLy), R: limb('R', s.hRx, s.hRy)});

  rig.render = (s, t) => {
    const br = Math.sin(t * 2.6) * .014;
    const sx = s.sx * (1 + br), sy = s.sy * (1 - br);
    const sit = cl(s.sit), dg = cl(s.dangle);
    parts.root.setAttribute('transform', `translate(${s.x} ${s.y + 13 * sit + 15 * dg}) rotate(${s.rot} 80 140) translate(80 140) scale(${sx} ${sy}) translate(-80 -140)`);
    parts.shadow.setAttribute('transform', `translate(${s.x} 0) translate(80 142) scale(${cl(1 + s.y / 80, .3, 1.2)} 1) translate(-80 -142)`);
    // ноги: сидя — короче и подошвами к нам; на краю — свисают и болтаются
    const L = 14 * (1 - .75 * sit) + 9 * dg;
    [['legL', 71, -1, s.legL], ['legR', 89, 1, s.legR]].forEach(([k, x0, side, lift]) => {
      const g = parts[k];
      g.setAttribute('transform', `translate(${x0 + side * 6 * sit} ${124 - lift}) rotate(${dg * s.swing * side})`);
      g.querySelector('rect').setAttribute('height', L);
      const sh = g.querySelector('ellipse'); sh.setAttribute('cy', L + 1); sh.setAttribute('ry', 3.6 + 3.4 * sit); sh.setAttribute('rx', 7 - 1.2 * sit);
    });
    parts.cow.setAttribute('transform', `rotate(${s.cow} 80 55)`);
    const fl = cl(s.flush), bl = cl(s.blush);
    if (Math.abs(fl - (rig._fl ?? -1)) > .004) {
      rig._fl = fl;
      const mix = (a, b) => '#' + [1, 3, 5].map(i => Math.round(lerp(parseInt(a.substr(i, 2), 16), parseInt(b.substr(i, 2), 16), fl)).toString(16).padStart(2, '0')).join('');
      const sk = mix(BODY, '#ff5a6e'), sh = mix(SHADE, '#e03a55');
      svg.querySelectorAll('.skin, .lidT, .lidB, .hand').forEach(e => e.setAttribute('fill', sk));
      svg.querySelectorAll('.skinShade, .legL rect, .legR rect').forEach(e => e.setAttribute('fill', sh));
      svg.querySelectorAll('.limb, .hand').forEach(e => e.setAttribute('stroke', sh)); parts.cow.setAttribute('stroke', sk);
    }
    svg.querySelectorAll('.blush').forEach(e => e.setAttribute('opacity', bl * .75));
    const H = rig.hands(s);
    ['L', 'R'].forEach(k => { const p = parts['arm' + k]; p.querySelector('.limb').setAttribute('d', H[k].d); p.querySelector('.hand').setAttribute('cx', H[k].hx); p.querySelector('.hand').setAttribute('cy', H[k].hy); });
    rig.H = H;
    if (!s.noBlink && t > rig.blinkAt) { rig.blinkT = t; rig.blinkAt = t + 2.2 + Math.random() * 3.5; }
    const bp = (t - rig.blinkT) / .07, blink = bp >= 0 && bp < 2 ? 1 - Math.abs(bp - 1) : 0;
    parts.eyes.forEach((e, i) => {
      const mode = (i ? s.modeR : s.modeL) || s.mode, sc = i ? s.eyeSR : s.eyeSL, q = (s.eyeSq || [1, 1])[i];
      e.setAttribute('transform', `translate(${i ? 92.5 : 67.5} 78) scale(${sc} ${sc * q})`);
      e.querySelector('.eNormal').setAttribute('display', mode === 'line' || mode === 'happy' ? 'none' : 'inline');
      e.querySelector('.eLine').setAttribute('display', mode === 'line' ? 'inline' : 'none');
      e.querySelector('.eHappy').setAttribute('display', mode === 'happy' ? 'inline' : 'none');
      e.querySelector('.spark').setAttribute('display', mode === 'sparkle' ? 'inline' : 'none');
      const tear = e.querySelector('.tear'); tear.setAttribute('display', i === 0 && s.tear > .05 ? 'inline' : 'none'); tear.setAttribute('opacity', cl(s.tear)); tear.setAttribute('transform', `translate(0 ${(t * 16) % 16})`);
      e.querySelector('.pupil').setAttribute('transform', `translate(${cl(s.lookX + (i ? s.lookOR : s.lookOL), -1.1, 1.1) * 4} ${s.lookY * 4.2}) scale(${mode === 'wide' ? .72 : mode === 'tiny' ? .45 : mode === 'sparkle' ? 1.22 : 1})`);
      const lt = cl(Math.max(i ? s.lidTR : s.lidTL, blink), 0, 1.05), ang = (i ? -1 : 1) * s.lidAng;
      e.querySelector('.lidT').setAttribute('transform', `translate(0 ${lt * 26}) rotate(${ang} 0 -13)`);
      e.querySelector('.lidB').setAttribute('transform', `translate(0 ${-s.lidB * 13})`);
    });
  };

  // плавность: всё догоняет цель пружиной; [жёсткость, затухание]
  const SPR = {x: [260, .8], y: [420, .6], rot: [220, .55], sx: [340, .38], sy: [340, .38], hLx: [380, .62], hLy: [380, .62], hRx: [380, .62], hRy: [380, .62],
    legL: [500, .8], legR: [500, .8], lookX: [260, .8], lookY: [260, .8], lookOL: [260, .7], lookOR: [260, .7], lidT: [420, .85], lidTL: [420, .85], lidTR: [420, .85], lidAng: [300, .75], lidB: [300, .8],
    eyeSL: [220, .5], eyeSR: [220, .5], blush: [90, 1], flush: [60, 1], tear: [80, 1], sit: [200, .75], dangle: [200, .75], swing: [500, .8], phones: [180, .75], glasses: [260, .5], glassY: [300, .7]};
  const vel = {}, shown = ['normal', 'normal'], trans = [null, null];
  let cowV = 0;
  rig.step = (tg, t, dt, fast) => {
    tg.lidTL = tg.lidTL ?? tg.lidT; tg.lidTR = tg.lidTR ?? tg.lidT;
    if (!rig.cur) { rig.cur = {...tg, cowA: 0}; for (const k in SPR) vel[k] = 0; }
    const c = rig.cur, steps = Math.ceil(dt / .006), h = dt / steps;
    for (const k in SPR) {
      if ((k === 'x' || k === 'y') && Math.abs(tg[k] - c[k]) > 45) { c[k] = tg[k]; vel[k] = 0; continue; }
      let [w, z] = SPR[k];
      if (fast && fast[k]) w = fast[k];                         // быстрые движения: удар, бросок
      const d = 2 * Math.sqrt(w) * z;
      for (let n = 0; n < steps; n++) { vel[k] += ((tg[k] - c[k]) * w - vel[k] * d) * h; c[k] += vel[k] * h; }
    }
    const drive = tg.cow - vel.x * .5 - vel.rot * .08 + vel.y * .3;
    cowV += ((drive - c.cowA) * 160 - cowV * 2 * Math.sqrt(160) * .18) * dt; c.cowA += cowV * dt;
    const sq = [1, 1];
    for (let i = 0; i < 2; i++) {
      const want = (i ? tg.modeR : tg.modeL) || tg.mode;
      if (want !== shown[i] && (!trans[i] || trans[i].to !== want)) trans[i] = {to: want, p: 0};
      if (trans[i]) { trans[i].p += dt / .2; if (trans[i].p >= .5) shown[i] = trans[i].to; if (trans[i].p >= 1) trans[i] = null; else sq[i] = Math.max(.08, Math.abs(Math.cos(trans[i].p * Math.PI))); }
    }
    rig.vel = vel;
    rig.render({...c, mode: shown[0], modeL: shown[0], modeR: shown[1], cow: c.cowA, eyeSq: sq, noBlink: tg.noBlink}, t);
  };
  rig.set = (layer, html) => { const el = parts[layer]; if (el._h !== html) { el.innerHTML = html; el._h = html; } };
  rig.poof = (x, y, n = 7) => {
    for (let i = 0; i < n; i++) {
      const c = document.createElementNS(NS, 'circle'), a = i / n * Math.PI * 2;
      c.setAttribute('cx', x); c.setAttribute('cy', y); c.setAttribute('r', 4); c.setAttribute('fill', '#dfe4f2');
      parts.fx.appendChild(c);
      c.animate([{transform: 'translate(0,0) scale(.6)', opacity: .95}, {transform: `translate(${Math.cos(a) * 14}px,${Math.sin(a) * 14}px) scale(1.6)`, opacity: 0}], {duration: 420, easing: 'ease-out'}).onfinish = () => c.remove();
    }
  };
  rig.dust = (x, y) => {
    for (let i = 0; i < 6; i++) {
      const c = document.createElementNS(NS, 'circle'), dir = i < 3 ? -1 : 1;
      c.setAttribute('cx', x); c.setAttribute('cy', y); c.setAttribute('r', 2.6); c.setAttribute('fill', '#d5d9e6');
      parts.fx.appendChild(c);
      c.animate([{transform: 'translate(0,0) scale(.6)', opacity: .9}, {transform: `translate(${dir * (10 + i % 3 * 6)}px,${-3 - i % 3 * 2}px) scale(1.5)`, opacity: 0}], {duration: 380, easing: 'ease-out'}).onfinish = () => c.remove();
    }
  };
  // всплывающие надписи отключены: всё видно по движению и глазам
  rig.steam = (x, y) => {
    const c = document.createElementNS(NS, 'circle'); c.setAttribute('cx', x); c.setAttribute('cy', y); c.setAttribute('r', 3.4); c.setAttribute('fill', '#dfe4f2');
    parts.fx.appendChild(c);
    c.animate([{transform: 'translate(0,0) scale(.5)', opacity: .9}, {transform: `translate(${x < 80 ? -8 : 8}px,-18px) scale(1.8)`, opacity: 0}], {duration: 650, easing: 'ease-out'}).onfinish = () => c.remove();
  };
  rig.sparkle = (x, y) => {
    const c = document.createElementNS(NS, 'path'); c.setAttribute('d', `M${x} ${y - 5} L${x + 1.4} ${y - 1.4} L${x + 5} ${y} L${x + 1.4} ${y + 1.4} L${x} ${y + 5} L${x - 1.4} ${y + 1.4} L${x - 5} ${y} L${x - 1.4} ${y - 1.4}Z`); c.setAttribute('fill', '#ffc94d');
    c.style.transformBox = 'fill-box'; c.style.transformOrigin = 'center'; parts.fx.appendChild(c);
    c.animate([{transform: 'scale(0) rotate(0)', opacity: 1}, {transform: 'scale(1.2) rotate(90deg)', opacity: 1, offset: .4}, {transform: 'scale(0) rotate(180deg)', opacity: 0}], {duration: 800, easing: 'ease-out'}).onfinish = () => c.remove();
  };
  rig.text = () => {};
  rig.textPop = (txt, x, y, color = DARK, size = 11) => {
    const e = document.createElementNS(NS, 'text');
    Object.entries({x, y, 'font-size': size, 'font-weight': 900, fill: color, 'text-anchor': 'middle', 'font-family': 'system-ui,Segoe UI,sans-serif', stroke: '#fff', 'stroke-width': 3, 'paint-order': 'stroke'}).forEach(([k, v]) => e.setAttribute(k, v));
    e.textContent = txt; e.style.transformBox = 'fill-box'; e.style.transformOrigin = 'center';
    parts.fx.appendChild(e);
    e.animate([{transform: 'translateY(0) scale(.4)', opacity: 0}, {transform: 'translateY(-4px) scale(1.15)', opacity: 1, offset: .25}, {transform: 'translateY(-16px) scale(1)', opacity: 0}], {duration: 1000, easing: 'ease-out'}).onfinish = () => e.remove();
  };
  return rig;
}

// ===================== вещи (рисуются у реальных кистей) =====================
// бумажная лента калькулятора: вверх, завиток, вниз — и кольцами на полу
const TAPE = (() => {
  const p = [[84, 96], [86, 93.5], [90, 92.2], [95, 93], [99, 97], [102, 108], [105, 127], [107, 146]];   // ниже глаз
  for (let i = 0; i < 9; i++) for (let j = 1; j <= 16; j++) { const a = Math.PI / 2 + j / 16 * Math.PI * 2; p.push([112 + Math.cos(a) * 13 * (1 - i * .04), 147 - i * 2.4 + Math.sin(a) * 3.5]); }
  return p;
})();
const P = {
  desk: k => `<g transform="translate(80 140) scale(${k}) translate(-80 -140)"><rect x="50" y="116" width="60" height="24" rx="3" fill="#d9c4a6"/><rect x="50" y="116" width="60" height="4" rx="2" fill="#e8d7bd"/></g>`,
  laptopBack: (k, lid = 1) => `<g transform="translate(80 116) scale(${k}) translate(-80 -116)"><path d="M58 ${116 - 26 * lid} L102 ${116 - 26 * lid} L104 116 L56 116Z" fill="#c9cede"/><circle cx="80" cy="${116 - 13 * lid}" r="${4.5 * lid}" fill="#fff" opacity=".7"/><rect x="54" y="114" width="52" height="4" rx="2" fill="#aab1c5"/></g>`,
  stack: (x, y, k, tilt, slide) => `<g transform="translate(${x} ${y}) rotate(${tilt}) scale(${k})">
     ${[0, 1, 2, 3, 4].map(i => `<rect x="${-19 + [0, 2, -2, 1, -1][i]}" y="${-5 - i * 5.4}" width="38" height="5.4" rx="1" fill="#fff" stroke="#c9ccd6" stroke-width="1.1"/>`).join('')}
     ${slide === null ? '' : `<rect x="${-19 + slide}" y="-32" width="38" height="5.4" rx="1" fill="#fff" stroke="#c9ccd6" stroke-width="1.1"/>`}</g>`,
  cup: (h, k, rot, level, ice) => `<g transform="translate(${h.hx} ${h.hy}) rotate(${rot}) scale(${k})">
     <clipPath id="cupc"><path d="M-6 -16 L6 -16 L4.5 4 L-4.5 4Z"/></clipPath>
     <path d="M-6 -16 L6 -16 L4.5 4 L-4.5 4Z" fill="#eef5ff" stroke="#c9ccd6" stroke-width="1.3"/>
     <g clip-path="url(#cupc)"><rect x="-8" y="${4 - 18 * level}" width="16" height="22" fill="#b08968"/>
      <rect x="${-3 + ice}" y="${-4 - 10 * level}" width="4" height="4" rx="1" fill="#fff" opacity=".9"/><rect x="${1 - ice}" y="${-1 - 10 * level}" width="4" height="4" rx="1" fill="#fff" opacity=".9"/></g>
     <rect x="-7" y="-19" width="14" height="4" rx="2" fill="#2b2f45"/><path d="M1 -19 L4 -30" stroke="${ACC}" stroke-width="2.4" stroke-linecap="round"/></g>`,
  stamp: (x, y, k) => `<g transform="translate(${x} ${y}) scale(${k})"><rect x="-4" y="-14" width="8" height="12" rx="3.5" fill="#2b2f45"/><rect x="-11" y="-3" width="22" height="9" rx="2" fill="${ACC}"/><rect x="-11" y="5" width="22" height="3" fill="#d9661c"/></g>`,
  paper: (k, mark, squash) => `<g transform="translate(80 152) scale(${k} ${k * squash}) translate(-80 -152)"><path d="M58 148 L102 148 L108 156 L52 156Z" fill="#fff" stroke="#c9ccd6" stroke-width="1.2"/>${mark ? `<path d="M74 152 l3.5 2.6 l7 -5.4" stroke="${ACC}" stroke-width="2.4" fill="none" stroke-linecap="round"/>` : ''}</g>`,
  phone: (x, y, k, sc) => `<g transform="translate(${x} ${y}) scale(${k})"><rect x="-8.5" y="-13" width="17" height="25" rx="3.5" fill="#2b2f45"/><rect x="-6.8" y="-10.5" width="13.6" height="19.5" rx="1.5" fill="#9fd0ff"/>
     ${[0, 1, 2, 3].map(i => `<rect x="-5" y="${-9.5 + ((i * 5 + sc) % 18)}" width="10" height="2.6" rx="1" fill="#fff" opacity=".85"/>`).join('')}</g>`,
  sheet: (x, y, k, flip, rot = 0) => `<g transform="translate(${x} ${y}) rotate(${rot}) scale(${k * flip} ${k})"><rect x="-13" y="-16" width="26" height="30" rx="1.5" fill="#fff" stroke="#c9ccd6" stroke-width="1.2"/>${flip > 0 ? `<path d="M-8 -9 h16 M-8 -4 h16 M-8 1 h16 M-8 6 h10" stroke="#d6d9e2" stroke-width="1.8"/>` : `<path d="M-6 -4 l3 3 l7 -7" stroke="${ACC}" stroke-width="2.2" fill="none"/>`}</g>`,
  bill: (x, y, rot, k) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) rotate(${rot.toFixed(0)}) scale(${k})"><rect x="-11" y="-6" width="22" height="12" rx="1.5" fill="#9ee0a6" stroke="#3d9a57" stroke-width="1.1"/><circle r="3.2" fill="none" stroke="#3d9a57" stroke-width="1"/><path d="M-8 -3.5 v7 M8 -3.5 v7" stroke="#3d9a57" stroke-width=".9"/></g>`,
  billFlat: (x, y, rot) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) rotate(${rot})"><rect x="-11" y="-1.8" width="22" height="3.6" rx="1" fill="#9ee0a6" stroke="#3d9a57" stroke-width="1"/></g>`,
  pack: (x, y, k, th) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) scale(${k})"><rect x="-12" y="${-th}" width="24" height="${th * 2}" rx="1.5" fill="#9ee0a6" stroke="#3d9a57" stroke-width="1.1"/><rect x="-3" y="${-th - .5}" width="6" height="${th * 2 + 1}" fill="#f2e3b3" stroke="#c9a85a" stroke-width=".7"/></g>`,
  calc: (x, y, k) => `<g transform="translate(${x} ${y}) scale(${k})"><rect x="-11" y="-15" width="22" height="29" rx="3" fill="#3a4060"/><rect x="-8" y="-12" width="16" height="6" rx="1" fill="#bfe8c4"/><path d="M-1 -9 h2 M2.5 -9 h2 M6 -9 h.1" stroke="#2b5d33" stroke-width="1.6" stroke-linecap="round"/>${[0, 1, 2].map(c => [0, 1, 2, 3].map(w => `<rect x="${-8 + c * 5.8}" y="${-3 + w * 4.2}" width="4.4" height="3.2" rx=".8" fill="${c === 2 && w === 3 ? ACC : '#e6e9f2'}"/>`).join('')).join('')}</g>`,
  tape: L => {
    const pts = [TAPE[0]];
    for (let i = 1; i < TAPE.length && L > 0; i++) {
      const [ax, ay] = TAPE[i - 1], [bx, by] = TAPE[i], d = Math.hypot(bx - ax, by - ay);
      if (d <= L) { pts.push(TAPE[i]); L -= d; } else { pts.push([ax + (bx - ax) * L / d, ay + (by - ay) * L / d]); L = 0; }
    }
    const pl = pts.map(p => p[0].toFixed(1) + ',' + p[1].toFixed(1)).join(' ');
    return `<polyline points="${pl}" fill="none" stroke="#c9ccd6" stroke-width="5.6" stroke-linejoin="round" stroke-linecap="round"/><polyline points="${pl}" fill="none" stroke="#fff" stroke-width="3.8" stroke-linejoin="round" stroke-linecap="round"/>`;
  },
  abacus: (k, bx, skip) => `<g transform="translate(80 113) scale(${k}) translate(-80 -113)"><rect x="56" y="100" width="48" height="26" rx="2.5" fill="#fbf3e6" stroke="#9a6532" stroke-width="3"/>
     ${[105, 111, 117, 123].map((y, r) => `<path d="M58 ${y} H102" stroke="#a7adbb" stroke-width="1"/>` + bx[r].map((x, i) => skip && r === 0 && i === 5 ? '' : `<ellipse cx="${x.toFixed(1)}" cy="${y}" rx="2.3" ry="2.7" fill="${r % 2 ? '#5b3a1e' : '#e8590c'}"/>`).join('')).join('')}</g>`,
  watch: (x, y, a, k, t) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) scale(${k * 1.35})"><rect transform="rotate(${a.toFixed(0)})" x="-2.6" y="-4.8" width="5.2" height="9.6" rx="1.3" fill="#2b2f45"/><circle r="3.7" fill="#fff" stroke="#2b2f45" stroke-width="1.3"/><path d="M0 0 V-2.5" stroke="${DARK}" stroke-width=".8" stroke-linecap="round" transform="rotate(${(t * 360) % 360})"/><path d="M0 0 H1.8" stroke="${ACC}" stroke-width=".9" stroke-linecap="round"/></g>`,
  homeBubble: k => `<g transform="translate(122 32) scale(${k})"><circle cx="-17" cy="24" r="2" fill="#fff" stroke="#c9ccd6" stroke-width="1"/><circle cx="-11" cy="17" r="3.2" fill="#fff" stroke="#c9ccd6" stroke-width="1"/><ellipse rx="17" ry="13" fill="#fff" stroke="#c9ccd6" stroke-width="1.2"/>
     <rect x="-6.5" y="-1" width="13" height="9" fill="#ffd8b8"/><path d="M-9 0 L0 -8.5 L9 0" stroke="${ACC}" stroke-width="2.4" fill="none" stroke-linecap="round" stroke-linejoin="round"/><rect x="-1.8" y="2.5" width="3.6" height="5.5" fill="#9a6532"/><rect x="3" y="0.5" width="2.6" height="2.6" fill="#9fd0ff"/></g>`,
  briefcase: (x, y, k) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) scale(${k})"><path d="M-4 1 v-3.4 h8 v3.4" stroke="#5b3a1e" stroke-width="1.8" fill="none"/><rect x="-10" y="1" width="20" height="13" rx="2" fill="#9a6532"/><rect x="-10" y="5.5" width="20" height="1.5" fill="#7a4d24"/><rect x="-1.5" y="4.6" width="3" height="3" rx=".6" fill="#ffc94d"/></g>`,
  bang: k => `<g transform="translate(80 26) scale(${k})"><circle r="9" fill="${ACC}"/><rect x="-1.6" y="-6" width="3.2" height="7" rx="1.6" fill="#fff"/><circle cy="3.8" r="1.7" fill="#fff"/></g>`,
};

// ===================== сценки =====================
// сценка задаёт цели (кисти, взгляд, позу) по времени; пружины делают движение плавным и «весомым»
// медленное «саркастичное» моргание: веко опускается и поднимается не спеша
const slowBlink = (s, t, a, b, base = .45) => { s.noBlink = true; s.lidT = base + (1.02 - base) * Math.sin(Math.PI * seg(t, a, b)); };
const stare = s => { s.lookX = 0; s.lookY = 0; s.lidT = .45; s.lidB = .05; };   // невозмутимый взгляд прямо на вас

const CLIPS = [
  {name: 'Работает', note: 'крышка хлопнула по пальцам — взгляд в камеру', dur: 7.6, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .35)) * (1 - seg(t, 7.1, 7.4));
    if (ev(0)) { r.poof(80, 126); r.poof(80, 104, 5); }
    const on = t > .25 && t < 7.1;
    let lid = 1;
    if (on) {
      const tapL = Math.max(0, Math.sin(t * 19)) * 2.4, tapR = Math.max(0, Math.sin(t * 19 + 2.2)) * 2.4;
      s.hLx = 61; s.hLy = 113 + tapL; s.hRx = 99; s.hRy = 113 + tapR;
      s.lookY = .55; s.lookX = Math.sin(t * 1.3) * .25; s.lidT = .32; s.lidB = .05;
    }
    if (t > 2.6 && t < 3.4) { s.hLy = 113; s.hRy = 113; s.lidT = .42; s.lookY = .7; s.lookX = .5; s.eyeSR = 1.06; }
    if (t > 3.7 && t < 4.4) { s.lookY = 0; s.lookX = .2; s.lidB = .3; s.lidT = .25; }
    // крышка захлопывается прямо на пальцы
    if (t >= 4.6 && t < 6.4) lid = t < 4.72 ? 1 - seg(t, 4.6, 4.72) : t < 6.0 ? 0 : seg(t, 6.0, 6.4);
    if (t >= 4.72 && t < 6.0) { s.hLy = 116; s.hRy = 116; }
    if (t >= 4.72 && t < 5.05) { s.mode = 'wide'; s.lidT = 0; s.sy = .9; s.y = 1; }
    if (t >= 5.05 && t < 6.0) { stare(s); slowBlink(s, t, 5.4, 5.85); }
    if (t >= 6.0 && t < 6.4) { s.hLy = 104; s.hRy = 104; s.rot = -3; }                         // выдернул руки
    if (ev(4.72)) r.dust(80, 114);
    r.set('front', P.desk(k) + P.laptopBack(k, lid));
    r.set('hand', lid < .3 && k > .1 ? `<rect x="55" y="111" width="50" height="5" rx="2" fill="#b8bfd2"/>` : '');
  }},
  {name: 'Несёт стопку', note: 'лист падает — он уходит, бросив его', dur: 8.6, mk: () => ({tilt: 0, tv: 0}), f(s, t, r, ev, st, dt) {
    if (ev(0)) r.poof(80, 140, 6);
    const k = outB(seg(t, 0, .3));
    let held = false;
    const crouch = seg(t, .35, .7) * (1 - seg(t, 1.05, 1.45));
    s.sy = 1 - .18 * crouch; s.sx = 1 + .06 * crouch;
    if (t > .5 && t < 1.05) { s.hLx = 60; s.hLy = 142; s.hRx = 100; s.hRy = 142; s.lookY = .9; s.lidT = .3; }
    if (t >= 1.05) { held = true; const lift = io(seg(t, 1.05, 1.6)); s.hLx = 60; s.hRx = 100; s.hLy = s.hRy = lerp(142, 122, lift); s.rot = -3 * lift; }
    const walk = seg(t, 1.9, 4.3), out = seg(t, 7.3, 8.6);
    s.x = Math.sin(walk * Math.PI * 2) * -16 + lerp(0, 75, out);
    const walking = (t > 1.9 && t < 4.3) || t > 7.3;
    if (walking) { const ph = t * 10; s.legL = Math.max(0, Math.sin(ph)) * 4; s.legR = Math.max(0, -Math.sin(ph)) * 4; s.y = -Math.abs(Math.sin(ph)) * 1.6; }
    if (held) { const acc = (r.vel ? r.vel.x : 0) + (walking ? Math.sin(t * 10) * 25 : 0); st.tv += (-st.tilt * 90 - st.tv * 5 - acc * .9) * dt; st.tilt += st.tv * dt; s.lookY = -.5; s.lidT = .25; }
    // верхний лист соскальзывает и падает на пол; он смотрит на лист, на вас — и уходит, бросив его
    const H = r.H;
    let slide = 0, fallHTML = '', floorSheet = '';
    const sheet = (x, y, a) => `<g transform="translate(${x} ${y}) rotate(${a})"><rect x="-19" y="-2.7" width="38" height="5.4" rx="1" fill="#fff" stroke="#c9ccd6" stroke-width="1.1"/></g>`;
    if (t > 4.5 && t < 4.85) slide = lerp(0, 22, io(seg(t, 4.5, 4.85)));
    const gone = t >= 4.85;
    if (t >= 4.85 && t < 5.45 && H) {
      const p = seg(t, 4.85, 5.45), x0 = (H.L.hx + H.R.hx) / 2 + 22, y0 = (H.L.hy + H.R.hy) / 2 - 22;
      fallHTML = sheet(lerp(x0, 116, p) + Math.sin(p * 9) * 5, lerp(y0, 151, p * p), Math.sin(p * 8) * 30);
    }
    if (t >= 5.45) floorSheet = sheet(116, 151, 4);
    if (t > 4.5 && t < 5.6) { s.lookX = .8; s.lookY = lerp(-.4, 1, seg(t, 4.6, 5.45)); s.lidT = .15; }
    if (t >= 5.6 && t < 6.4) { stare(s); slowBlink(s, t, 5.8, 6.25); }
    if (t >= 6.4 && t < 7.0) { s.lookX = .8; s.lookY = 1; s.lidT = .35; s.sy = 1 + .04 * Math.max(0, Math.sin((t - 6.4) * 16)); }   // посмотрел, пожал плечами
    r.set('ground', (held ? '' : P.stack(80, 152, k, 0, 0)) + floorSheet);
    r.set('front', held && H ? P.stack((H.L.hx + H.R.hx) / 2, (H.L.hy + H.R.hy) / 2 + 10, k, st.tilt, gone ? null : slide) : '');
    r.set('hand', fallHTML);
  }},
  {name: 'Холодный кофе', note: 'бросил стакан — тот вернулся на голову', dur: 7.4, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3));
    if (ev(0)) r.poof(108, 120);
    let rot = 0, level = 1, ice = 0;
    const toFace = io(seg(t, .4, .85)) * (1 - io(seg(t, 2.6, 2.9)));
    s.hRx = lerp(110, 84, toFace); s.hRy = lerp(124, 128, toFace);
    if (t > .9 && t < 2.6) { s.lidT = .75; level = 1 - seg(t, 1, 2.5) * .95; }
    else if (t >= 2.6) level = .05;
    if (t > 2.9 && t < 3.8) { s.hRx = 108 + Math.sin(t * 38) * 3; s.hRy = 112; rot = Math.sin(t * 38) * 12; ice = Math.sin(t * 38) * 3; s.lookX = .8; s.lookY = .2; s.lidT = .3; }
    if (t > 3.8 && t < 4.2) { s.hRx = 116; s.hRy = 116; s.lookX = 1; }
    if (t >= 4.2 && t < 4.6) { s.hRx = 98; s.hRy = 72; r.fast = {hRx: 1800, hRy: 1800}; }
    let cupHTML = '', headHTML = '';
    if (t < 4.45 && r.H) cupHTML = P.cup(r.H.R, k, rot, level, ice);
    // летит вверх и… возвращается точно на макушку, вверх дном
    if (t >= 4.45 && t < 5.25) {
      const p = seg(t, 4.45, 5.25), x = lerp(100, 80, p) + Math.sin(p * Math.PI) * 18, y = lerp(68, 36, p) - Math.sin(p * Math.PI) * 70;
      cupHTML = P.cup({hx: x, hy: y}, 1, 540 * p + 180 * p, .05, 0);
      s.lookX = (x - 80) / 25; s.lookY = -1; s.lidT = .05;
    }
    if (t >= 5.25 && t < 6.8) headHTML = P.cup({hx: 80, hy: 36}, 1, 180, .05, 0);
    if (t >= 5.25 && t < 5.5) { s.sy = .86; s.lidT = .9; }                                         // бум
    if (ev(5.25)) r.dust(80, 52);
    if (t >= 5.5 && t < 6.3) { stare(s); slowBlink(s, t, 5.75, 6.2); }
    if (t >= 6.3 && t < 6.8) { s.hRx = 92; s.hRy = 72; s.lookY = -1; }                         // снимает
    if (ev(6.8)) r.poof(84, 44, 6);
    if (t > 6.8) { s.lidB = .3; s.lidT = .3; s.lookX = .4; }
    r.set('hand', cupHTML); r.set('front', headHTML);
  }},
  {name: 'Ставит печать', note: 'печать прилипла — отрывает рывком', dur: 6.2, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 5.8, 6.1));
    if (ev(0)) { r.poof(80, 104); r.poof(80, 152, 5); }
    let hy = 112, squash = 1;
    s.lookY = .6; s.lidT = .3;
    if (t > .5 && t < 1.25) { hy = 100; s.sy = 1.07; s.rot = -5; s.lookY = .9; s.lidT = .35; }
    if (t >= 1.25 && t < 1.45) { hy = 144; s.sy = .8; s.sx = 1.06; r.fast = {hLy: 2600, hRy: 2600, sy: 1600, sx: 1600}; }
    if (ev(1.33)) r.dust(80, 155);
    if (t > 1.3 && t < 1.42) squash = .7;
    // прилипла: тянет, тянет…
    if (t >= 1.45 && t < 2.4) { hy = 144; s.rot = -7; s.sy = 1.04; s.x = Math.sin(t * 60) * .8; s.lidT = .5; s.lidAng = 10; s.lookY = 1; }
    // …и отрывается: улетает назад
    if (t >= 2.4 && t < 2.9) { hy = 98; s.rot = -13; s.y = -2; s.mode = 'wide'; s.lidT = 0; r.fast = {hLy: 2400, hRy: 2400, rot: 900}; }
    if (t >= 2.9 && t < 3.6) { hy = 112; s.lookY = 1; s.lidT = .25; }
    if (t >= 3.6 && t < 4.0) { s.y = 1.8; s.lookY = .6; }
    if (t >= 4.0) { s.lidB = .35; s.lookY = 0; s.lookX = .2; }
    if (t >= 4.7 && t < 5.4) { stare(s); s.lidB = .3; slowBlink(s, t, 4.8, 5.3, .4); }        // «пожалуйста»
    s.hLx = 72; s.hRx = 88; s.hLy = hy; s.hRy = hy;
    const H = r.H || {L: {hx: 72, hy: 112}, R: {hx: 88, hy: 112}};
    r.set('ground', P.paper(k, t > 1.33, squash));
    r.set('front', P.stamp((H.L.hx + H.R.hx) / 2, (H.L.hy + H.R.hy) / 2 + 2, k));
  }},
  {name: 'Ждёт АБС', note: 'медленно хлопает: «браво, АБС»', dur: 7.6, mk: () => ({}), f(s, t, r, ev) {
    const show = t < 2.6 || t > 5.6;
    const k = show ? (t < 2.6 ? outB(seg(t, 0, .3)) * (1 - seg(t, 2.4, 2.6)) : outB(seg(t, 5.6, 5.9)) * (1 - seg(t, 7.2, 7.5))) : 0;
    if (ev(0) || ev(5.6)) r.poof(80, 110);
    if (ev(2.5)) r.poof(80, 110, 5);
    s.hLx = 72; s.hLy = 116; s.hRx = 88;
    s.hRy = 116 - Math.sin(((t * 1.6) % 1) * Math.PI) * 6;
    s.lookY = .85; s.lidT = .3;
    // саркастичные аплодисменты: медленно, глядя прямо на вас
    if (t >= 2.7 && t < 5.5) {
      const ph = ((t - 2.7) / .8) % 1, sep = 12 * (.5 + .5 * Math.cos(ph * Math.PI * 2));
      s.hLx = 80 - 2 - sep; s.hRx = 80 + 2 + sep; s.hLy = s.hRy = 110;
      stare(s); s.lidT = .5; s.lidB = .12;
      if (t > 4.2 && t < 4.7) slowBlink(s, t, 4.2, 4.7, .5);
    }
    if (t > 6 && t < 7.2) s.legR = Math.max(0, Math.sin(t * 13)) * 4;
    r.set('front', k > .02 ? P.phone(80, 112, k, t * 14) : '');
  }},
  {name: 'Проверяет лист', note: 'читает вверх ногами, глаза в кучу', dur: 6.6, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 6.2, 6.5));
    if (ev(0)) r.poof(80, 104);
    s.hLx = 68; s.hLy = 108; s.hRx = 92; s.hRy = 108;
    let rot = 180;
    if (t > .4 && t < 2.0) { s.lookOL = .8; s.lookOR = -.8; s.lookY = .5; s.lidT = .42; s.rot = 10 * seg(t, .4, 1.2); }   // глаза в кучу, наклон головы
    if (t >= 2.0 && t < 2.3) { s.mode = 'wide'; s.lidT = 0; }                                    // дошло
    if (t >= 2.3 && t < 2.9) { const p = io(seg(t, 2.3, 2.9)); rot = 180 * (1 - p); const a = rot * Math.PI / 180;
      s.hLx = 80 - 12 * Math.cos(a); s.hLy = 108 - 12 * Math.sin(a); s.hRx = 80 + 12 * Math.cos(a); s.hRy = 108 + 12 * Math.sin(a); }
    if (t >= 2.9) rot = 0;
    if (t >= 3.0 && t < 4.6) { const read = seg(t, 3.0, 4.6), line = Math.min(3, Math.floor(read * 4)); s.lookX = -.7 + ((read * 4) % 1) * 1.4; s.lookY = .35 + line * .15; s.lidT = .3; }
    if (t > 4.7 && t < 5.1) s.y = 1.8;
    if (t >= 5.1) { s.lidB = .3; s.lookY = 0; }
    r.set('front', P.sheet(80, 104, k, 1, rot));
  }},
  {name: 'Готово', note: '«йес», подпрыгнул — и снова невозмутим', dur: 5.4, mk: () => ({}), f(s, t, r, ev) {
    s.lookY = 0; s.lidT = .22;
    if (t > .3 && t < .75) { s.hRx = 116; s.hRy = 90; s.sy = 1.03; s.lidT = .3; }
    if (t >= .75 && t < 1.05) { s.hRx = 100; s.hRy = 116; s.sy = .93; s.y = 1.5; r.fast = {hRx: 2200, hRy: 2200, sy: 1400}; }
    if (t >= 1.05 && t < 2.1) { s.lidB = .45; s.lidT = .24; s.hLx = 50; s.hLy = 96; s.hRx = 110; s.hRy = 96; s.y = -Math.abs(Math.sin((t - 1.05) * 6)) * 9; s.cow = Math.sin(t * 20) * 14; }   // радостные прыжки
    if (t >= 2.1 && t < 4.8) { stare(s); slowBlink(s, t, 3.0, 3.5); }                             // будто ничего не было
  }},
  {name: 'Ошибка', note: 'медленно поворачивается к камере', dur: 6, mk: () => ({}), f(s, t, r, ev) {
    const bk = outB(seg(t, 0, .25)) * (1 - seg(t, .9, 1.1));
    if (t < .6) { s.mode = 'wide'; s.lidT = .02; s.lidB = 0; s.rot = -4; s.y = -3; s.hLx = 54; s.hLy = 114; s.hRx = 106; s.hRy = 114; s.lookX = -1; }
    else if (t < 1.9) { s.lookX = lerp(-1, 0, io(seg(t, .6, 1.3))); s.lookY = 0; s.lidT = .45; if (t > 1.35) slowBlink(s, t, 1.35, 1.85); }
    else if (t < 3.4) { s.hRx = 104; s.hRy = 66 + Math.sin(t * 22) * 2.5; s.lookY = -.9; s.lookX = lerp(-1, 1, io(seg(t, 2.0, 3.3))); s.lidT = .3; }
    else if (t < 4.7) { s.hLx = 42; s.hLy = 106; s.hRx = 118; s.hRy = 106; s.sy = 1.04; s.y = -1.5; s.lidT = .35; s.lidB = .15; }
    else { s.lidT = .25; s.lookX = .5; s.lidB = .25; }
    r.set('front', bk > .01 ? P.bang(bk) : '');
  }},
  {name: 'Сидит на краю', note: 'болтает ногами, зевает', dur: 7.2, mk: () => ({}), idle: true, f(s, t, r, ev) {
    if (ev(0) && !r.inUI) r.poof(80, 146, 6);
    const on = t > .3 && t < 6.7;
    s.dangle = on ? 1 : 0; s.swing = Math.sin(t * 3.2) * 20;
    if (on) { s.hLx = 50; s.hLy = 132; s.hRx = 110; s.hRy = 132; s.lookX = Math.sin(t * .8) * .8; s.lidT = .25; }
    if (t > 3.0 && t < 3.9) { s.mode = 'line'; s.sy = 1.06; s.hLx = 46; s.hLy = 78; s.hRx = 114; s.hRy = 78; s.swing = 0; }   // зевнул и потянулся
    if (t > 4.6 && t < 5.5) { stare(s); slowBlink(s, t, 4.8, 5.3); }
    r.set('floor', r.inUI ? '' : `<g opacity="${outB(seg(t, 0, .3)) * (1 - seg(t, 6.8, 7.1))}"><rect x="42" y="141" width="76" height="12" rx="2" fill="#d9c4a6"/><rect x="42" y="141" width="76" height="3" rx="1.5" fill="#e8d7bd"/></g>`);
  }},
  {name: 'Лежит с телефоном', note: 'телефон падает на лицо', dur: 8.4, mk: () => ({}), idle: true, f(s, t, r, ev) {
    const down = t > .2 && t < 7.4;
    if (down) { s.rot = 90; s.x = -44; s.y = -32; }
    const k = outB(seg(t, .7, 1.0)) * (1 - seg(t, 7.1, 7.4));
    if (ev(.7)) r.poof(48, 84, 5);
    // держит телефон над лицом (у лежащего «вверх» — это влево)
    let px = 44, py = 82;
    if (down) { s.lookX = -1; s.lookY = 0; s.lidT = .3; s.hLx = 50; s.hLy = 72; s.hRx = 50; s.hRy = 92 - Math.sin(((t * 1.6) % 1) * Math.PI) * 4; }
    if (t > 4.2 && t < 5.4) { px = 70; py = 82; s.hLx = 64; s.hRx = 64; s.hRy = 92; }                       // выскользнул — прямо на лицо
    if (t > 4.2 && t < 4.4) { s.sy = .9; }
    if (ev(4.25)) r.dust(64, 80);
    if (t > 5.4 && t < 6.6) { stare(s); slowBlink(s, t, 5.7, 6.2); }
    r.set('hand', k > .02 ? `<g transform="rotate(-90 ${px} ${py})">${P.phone(px, py, k, t * 14)}</g>` : '');
  }},
  {name: 'Медитирует', note: 'взлетает, подглядывает, падает', dur: 7.2, mk: () => ({}), idle: true, f(s, t, r, ev) {
    const on = t > .3 && t < 6.8;
    s.sit = on ? 1 : 0;
    if (on) { s.hLx = 54; s.hLy = 126; s.hRx = 106; s.hRy = 126; s.mode = 'line'; }
    if (t > 1 && t < 5.4) s.y = -lerp(0, 10, seg(t, 1, 2.4)) - Math.sin(t * 1.8) * 2.5;              // левитирует
    if (t > 3.0 && t < 4.0) { s.modeR = 'normal'; s.lookX = -.7; s.lidTR = .4; }                         // подглядывает одним глазом
    if (t >= 5.4 && t < 5.6) { s.y = 0; r.fast = {y: 3000}; }
    if (t >= 5.4 && t < 6.0) { s.mode = 'wide'; s.lidT = 0; s.sy = t < 5.55 ? .86 : 1; }
    if (ev(5.45)) r.dust(80, 142);
    if (t >= 6.0 && t < 6.8) stare(s);
  }},
  {name: 'Дремлет сидя', note: 'клюёт носом и вздрагивает', dur: 6.6, mk: () => ({}), idle: true, f(s, t, r, ev) {
    const on = t > .3 && t < 6.2;
    s.sit = on ? 1 : 0;
    if (on) { s.hLx = 70; s.hLy = 126; s.hRx = 90; s.hRy = 126; s.lidT = lerp(.45, .92, seg(t, .5, 4)); s.noBlink = true; }
    const nod = Math.max(0, Math.sin(t * 2.2)) * seg(t, .8, 4.4);
    s.y = nod * 3; s.sy = 1 - nod * .05; s.rot = nod * 4;
    if (t > 4.4 && t < 4.8) { s.y = 6; s.sy = .9; s.rot = 8; }                                            // клюнул носом
    if (t >= 4.8 && t < 5.4) { s.mode = 'wide'; s.lidT = 0; s.y = -4; s.cow = -16; s.rot = 0; s.sy = 1; s.lookX = Math.sin(t * 14); }   // проснулся
    if (t >= 5.4 && t < 6.2) { stare(s); }
  }},
  {name: 'Жонглирует', note: 'мячик прилетает по макушке', dur: 7.4, mk: () => ({}), idle: true, f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 7.0, 7.3));
    if (ev(0)) r.poof(80, 96, 6);
    const ball = (x, y) => `<circle cx="${x}" cy="${y}" r="4.6" fill="${ACC}" stroke="#d9661c" stroke-width="1.2"/><circle cx="${x - 1.4}" cy="${y - 1.6}" r="1.3" fill="#fff" opacity=".7"/>`;
    let html = '';
    s.hLx = 62; s.hLy = 112; s.hRx = 98; s.hRy = 112;
    if (t < 4.0) {
      // каскад: дуга справа налево, низом — обратно
      s.hRy = 112 - Math.max(0, Math.sin(t * 9.4)) * 6; s.hLy = 112 - Math.max(0, -Math.sin(t * 9.4)) * 6;
      for (let i = 0; i < 3; i++) {
        const p = (t * 1.5 + i / 3) % 1;
        const [x, y] = p < .75 ? [lerp(98, 62, p / .75), 108 - Math.sin(Math.PI * p / .75) * 56] : [lerp(62, 98, (p - .75) / .25), 108];
        html += ball(x, y);
        if (i === 0) { s.lookX = (x - 80) / 30; s.lookY = (y - 78) / 40; }
      }
      s.lidT = .22;
    } else {
      // один мячик подлетел слишком высоко — и прямо в макушку
      html += ball(r.H ? r.H.L.hx : 62, (r.H ? r.H.L.hy : 112) - 5) + ball(r.H ? r.H.R.hx : 98, (r.H ? r.H.R.hy : 112) - 5);
      const p = seg(t, 4.0, 4.9);
      if (t < 4.9) { html += ball(lerp(98, 80, p), lerp(108, 50, p) - Math.sin(Math.PI * p) * 70); s.lookY = -1; s.lookX = 0; s.lidT = .05; }
      else if (t < 5.5) { const q = seg(t, 4.9, 5.5); html += ball(lerp(80, 128, q), 50 + (150 - 50) * q * q - Math.sin(Math.PI * q) * 20); }
      if (t >= 4.9 && t < 5.15) { s.sy = .88; s.lidT = .9; }
      if (t >= 5.3 && t < 6.6) { stare(s); slowBlink(s, t, 5.6, 6.1); }
    }
    if (ev(4.9)) r.dust(80, 52);
    r.set('hand', k > .05 ? `<g opacity="${k}">${html}</g>` : '');
  }},
  {name: 'Работает сидя', note: 'ноутбук на коленях', dur: 6.6, mk: () => ({}), f(s, t, r, ev) {
    const on = t > .2 && t < 6.2;
    s.sit = on ? 1 : 0;
    const k = outB(seg(t, .3, .6)) * (1 - seg(t, 5.9, 6.2));
    if (ev(.3)) r.poof(80, 112, 6);
    if (on) {
      s.hLx = 62; s.hLy = 116 + Math.max(0, Math.sin(t * 18)) * 2.4; s.hRx = 98; s.hRy = 116 + Math.max(0, Math.sin(t * 18 + 2)) * 2.4;
      s.lookY = .6; s.lidT = .34; s.lookX = Math.sin(t * 1.2) * .2;
    }
    if (t > 3.2 && t < 4.2) { s.lookY = 0; s.lookX = 0; s.lidB = .3; s.lidT = .24; }
    r.set('front', k > .02 ? `<g transform="translate(0 6)">${P.laptopBack(k)}</g>` : '');
  }},
  {name: 'Ждёт лёжа', note: 'барабанит пальцами, вздыхает', dur: 7.6, mk: () => ({}), f(s, t, r, ev) {
    const down = t > .2 && t < 6.7;
    if (down) {
      s.rot = 90; s.x = -44; s.y = -32;
      s.hLx = 82; s.hLy = 112 - Math.max(0, Math.sin(t * 14)) * 3; s.hRx = 96; s.hRy = 112 - Math.max(0, Math.sin(t * 14 + 1.5)) * 3;   // пальцы по животу
      s.lookX = -1; s.lidT = .42;
    }
    if (t > 2.6 && t < 3.6) { s.sx = 1 + .06 * Math.sin(seg(t, 2.6, 3.6) * Math.PI); s.lidT = .7; }        // глубокий вздох
    if (t > 3.8 && t < 5.0) { s.lookX = -1; s.lookY = lerp(-1, 1, io(seg(t, 3.8, 5.0))); s.lidT = .36; }   // закатил глаза
    if (t > 5.1 && t < 6.4) { stare(s); slowBlink(s, t, 5.4, 5.9); }
  }},
  {name: 'Пора домой', note: 'глянул на часы — домой хочется… но работа', dur: 8.2, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 7.8, 8.1));
    if (ev(0)) r.poof(64, 104, 5);
    const legs = (ph, a) => { s.legL = Math.max(0, Math.sin(ph)) * a; s.legR = Math.max(0, -Math.sin(ph)) * a; };
    // поднял руку с часами к глазам
    if (t < 1.7) { const up = io(seg(t, .2, .6)); s.hLx = lerp(50, 72, up); s.hLy = lerp(127, 98, up); s.lookX = -.4; s.lookY = .7; s.lidT = .3; }
    if (t >= .7 && t < 1.3) { s.mode = 'wide'; s.lidT = 0; s.lidB = 0; s.cow = -14; s.y = -2; }                     // уже столько?!
    if (t >= 1.3 && t < 1.7) { s.hRx = 79 + Math.sin(t * 30) * 1.5; s.hRy = 96; }                                   // постучал по стеклу
    if (t >= 1.7 && t < 2.6) { s.hLx = 52; s.hLy = 82; s.rot = -6; s.lookX = -.9; s.lookY = -.3; s.lidT = .35; }    // к уху: идут ли?
    if (t >= 2.6 && t < 3.5) {                                                                                       // вам, стуча по часам: «время видели?»
      s.hLx = 68; s.hLy = 104; s.hRx = 77 + Math.max(0, Math.sin(t * 16)) * 3; s.hRy = 101;
      stare(s); s.lidAng = -14; s.lidT = .25;
    }
    if (t >= 3.5 && t < 4.7) {                                                                                       // мечтает о доме
      s.mode = 'sparkle'; s.lidT = 0; s.lidB = 0; s.blush = .7; s.lookX = .6; s.lookY = -.8;
      s.hLx = 70; s.hLy = 110; s.hRx = 90; s.hRy = 110; s.rot = Math.sin(t * 3) * 4; s.cow = Math.sin(t * 6) * 8;
    }
    // собрался: портфель в руке, машет «пока» и уходит…
    if (t >= 4.7 && t < 5.6) {
      s.x = 18 * io(seg(t, 4.7, 5.5)); legs(t * 11, 4); s.rot = 4; s.y = -Math.abs(Math.sin(t * 11)) * 1.5;
      s.hRx = 112; s.hRy = 122; s.hLx = 48 + Math.sin(t * 14) * 5; s.hLy = 80; s.lookX = .2; s.lookY = 0; s.lidT = .2; s.lidB = .38;
    }
    if (t >= 5.6 && t < 6.1) { s.x = 18; s.hRx = 112; s.hRy = 122; s.lookX = -1; s.lookY = .4; s.lidT = .3; s.rot = -3; }   // …оглянулся на работу
    if (t >= 6.1 && t < 6.9) {                                                                                       // вздохнул и поплёлся обратно
      s.x = 18 * (1 - io(seg(t, 6.1, 6.8))); legs(t * 8, 3); s.rot = -3; s.sy = .95;
      s.lidT = .6; s.lidAng = -14; s.lookY = .5; s.lookX = -.4; s.hRx = 110; s.hRy = 128; s.cow = 22;
    }
    if (t >= 6.9 && t < 7.8) { stare(s); s.lidAng = -12; s.cow = 18; s.sy = .97; slowBlink(s, t, 7.05, 7.6, .5); }
    if (ev(4.7)) r.poof(112, 124, 5);
    if (ev(6.9)) r.poof(112, 128, 5);
    const H = r.H;
    let hand = '';
    if (H) {
      // часы на левом запястье, чуть выше кисти по предплечью
      const dx = SH.L[0] - H.L.hx, dy = SH.L[1] - H.L.hy, d = Math.hypot(dx, dy) || 1;
      hand += P.watch(H.L.hx + dx / d * 5.5, H.L.hy + dy / d * 5.5, Math.atan2(dy, dx) * 180 / Math.PI, k, t);
    }
    const bk = outB(seg(t, 3.4, 3.75)) * (1 - seg(t, 4.6, 4.8));
    if (bk > .02) hand += P.homeBubble(bk);
    r.set('hand', hand);
    r.set('front', t >= 4.7 && t < 6.9 && H ? P.briefcase(H.R.hx, H.R.hy, 1) : '');
  }},
  // ---------- деньги и расчёты ----------
  {name: 'Считает деньги', note: 'разогнался — пачка разлетелась денежным дождём', dur: 7.6, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 7.2, 7.5));
    if (ev(0)) r.poof(68, 108, 6);
    const T = cl(t - .6, 0, 3.6), phi = 2 * T + .8 * T * T, n = Math.floor(phi), f = phi % 1;   // темп всё быстрее
    const counting = t > .6 && t < 4.2, PX = 106, PY = 150;
    s.hLx = 62; s.hLy = 114; s.hRx = 90; s.hRy = 112; s.lookY = .5; s.lookX = -.3; s.lidT = .3;
    let fly = '', ground = '';
    if (counting) {
      s.hRx = lerp(74, 96, io(f)); s.hRy = lerp(108, 114, io(f)) - Math.sin(f * Math.PI) * 4;    // пальцем отщёлкивает купюру
      const x = lerp(70, PX, f), y = lerp(106, PY - Math.min(n, 14) * 1.3, f) - Math.sin(f * Math.PI) * 18;
      fly = P.bill(x, y, f * 220, .9);
      s.lookX = cl((x - 80) / 26, -1, 1); s.lookY = cl((y - 78) / 40, -1, 1); s.lidT = .26;
      if (T > 1.2 && T < 2.4) s.lidB = .32;                                                     // нравится
      if (T > 2.6) { s.lookOL = .75; s.lookOR = -.75; s.cow = Math.sin(t * 25) * 12; }          // в глазах зарябило
    }
    for (let i = 0; i < (counting ? Math.min(n, 14) : 14); i++) ground += P.billFlat(PX + ((i * 7) % 5 - 2), PY - i * 1.3, (i * 13) % 9 - 4);
    r.set('front', t < 4.2 && r.H ? P.pack(r.H.L.hx + 7, r.H.L.hy - 3, k, 4.5 - 2.5 * cl(T / 3.6)) : '');
    if (ev(4.2)) r.poof(68, 106, 7);
    if (t >= 4.2) {
      // пачка «взорвалась»: купюры взлетают и медленно планируют вниз
      const p = t - 4.2;
      let back = '';
      for (let j = 0; j < 9; j++) {
        const a = j / 8 * 2 - 1, top = 14 + (j % 3) * 12, x0 = 78 + a * 52, sway = q => Math.sin(q * 5 + j) * 8;
        let b;
        if (p < .35) { const q = outC(p / .35); b = P.bill(lerp(68, x0, q), lerp(106, top, q), a * 120 * q, .75); }
        else {
          const q = p - .35, y = top + q * 62;
          if (y < PY) b = P.bill(x0 + sway(q), y, Math.sin(q * 5 + j) * 35, .75);
          else { ground += P.billFlat(x0 + sway((PY - top) / 62), PY, a * 8); continue; }
        }
        if (j % 2) back += b; else fly += b;
      }
      r.set('back', back);
      if (p < .3) { s.mode = 'wide'; s.lidT = 0; s.hLx = 50; s.hLy = 96; s.hRx = 110; s.hRy = 96; s.lookY = -1; }
      else if (p < 1.9) {                                                                        // денежный дождь!
        s.mode = 'sparkle'; s.lidT = 0; s.lidB = 0; s.blush = .8; s.lookY = -.7; s.lookX = Math.sin(p * 3) * .7;
        s.hLx = 50 + Math.sin(p * 9) * 4; s.hLy = 86; s.hRx = 110 - Math.sin(p * 9) * 4; s.hRy = 86; s.y = -Math.abs(Math.sin(p * 6)) * 4; s.cow = Math.sin(p * 18) * 12;
      } else if (p < 2.4) { s.lookY = 1; s.lookX = 0; s.lidT = .3; }                               // …а на полу бардак
      else if (p < 3.0) { stare(s); slowBlink(s, p, 2.45, 2.95); }
    }
    if (t < 4.2) r.set('back', '');
    r.set('hand', k > .02 ? `<g opacity="${k}">${fly}</g>` : '');
    r.set('ground', k > .02 ? `<g opacity="${k}">${ground}</g>` : '');
  }},
  {name: 'Калькулятор', note: 'лента ползёт и ползёт — уже по колено', dur: 7.8, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 7.4, 7.7));
    if (ev(0)) r.poof(76, 110, 6);
    s.hLx = 63; s.hLy = 116; s.hRx = 84; s.hRy = 110; s.lookY = .55; s.lookX = .1; s.lidT = .32;
    if (t > .4 && t < 5.0) { s.hRx = 83 + Math.sin(t * 3.3) * 4; s.hRy = 107 + Math.max(0, Math.sin(t * 20)) * 3.5; }   // тыкает кнопки
    const L = 480 * seg(t, .5, 5.0) ** 1.3;
    if (t > 1.7 && t < 2.3) { s.lookX = .5; s.lookY = -.4; }                                    // глянул на ленту
    if (t > 2.9 && t < 3.6) { s.lookX = .6; s.lookY = .2; s.lidT = .2; s.lidB = .34; }           // доволен: работа кипит
    if (t >= 4.2 && t < 5.0) { s.lookX = .9; s.lookY = 1; s.lidT = .1; s.eyeSL = 1.1; s.eyeSR = 1.1; }   // …а лента уже по колено
    if (t >= 5.0 && t < 5.6) { s.mode = 'wide'; s.lidT = 0; s.lookX = .9; s.lookY = .9; s.hRx = 100; s.hRy = 100; s.cow = -12; }
    if (t >= 5.6 && t < 6.3) { s.lookY = .2; s.lookX = lerp(.9, 0, io(seg(t, 5.6, 6.0))); s.lidT = .4; s.lidAng = -12; s.sy = .97; }   // уныло
    if (t >= 6.3 && t < 7.2) { stare(s); slowBlink(s, t, 6.5, 7.0); }
    r.set('front', P.calc(76, 110, k));
    r.set('ground', k > .05 && L > 1 ? `<g opacity="${k}">${P.tape(L)}</g>` : '');
  }},
  {name: 'Счёты', note: 'щёлк-щёлк — костяшка улетела и укатилась', dur: 8.6, mk: () => ({cnt: [2, 4, 1, 3], bx: null, hb: null, fi: 0, lost: null}), f(s, t, r, ev, st, dt) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 8.2, 8.5));
    if (ev(0)) r.poof(80, 112, 6);
    const RY = [105, 111, 117, 123], LX = i => 61.5 + i * 4.6, RX = i => 98.5 - (5 - i) * 4.6;
    if (!st.bx) st.bx = st.cnt.map(c => [0, 1, 2, 3, 4, 5].map(i => i < c ? LX(i) : RX(i)));
    const FL = [.6, 1.0, 1.35, 1.7, 2.0, 2.3, 2.55, 2.8, 3.0, 3.2, 3.4, 3.6, 3.8, 4.0, 4.2];
    while (st.fi < FL.length && t >= FL[st.fi]) {                 // щелчок: костяшка уезжает влево; ряд полный — смахнул весь
      const rod = (st.fi * 3 + 1) % 4;
      if (st.cnt[rod] < 6) { st.hb = {rod, i: st.cnt[rod], d: 1}; st.cnt[rod]++; } else { st.cnt[rod] = 0; st.hb = {rod, i: 0, d: -1}; }
      st.fi++;
    }
    st.bx.forEach((row, rr) => row.forEach((x, i) => { row[i] += ((i < st.cnt[rr] ? LX(i) : RX(i)) - x) * Math.min(1, dt * 20); }));
    // одна рука держит рамку, другая щёлкает (влево — правой, смахнуть вправо — левой)
    s.hLx = 56; s.hLy = 113; s.hRx = 104; s.hRy = 113; s.lookY = .6; s.lidT = .36;
    if (st.hb && t < 4.5) { const hx = st.bx[st.hb.rod][st.hb.i] + 3 * st.hb.d, hy = RY[st.hb.rod];
      if (st.hb.d > 0) { s.hRx = hx; s.hRy = hy; } else { s.hLx = hx; s.hLy = hy; } s.lookX = (hx - 80) / 30; }
    if (t > 2.0 && t < 3.3) { s.lidB = .35; s.lidT = .3; s.lidAng = 0; }                         // втянулся
    if (t >= 3.3 && t < 4.5) { s.lookX = .2; s.lookY = 0; s.lidTL = .36; s.lidTR = .2; s.lidB = .3; s.lidAng = 0; }   // щёлкает не глядя — «смотри, как умею»
    if (ev(4.5)) { st.lost = {x: st.bx[0][5]}; }
    if (t >= 4.5 && t < 4.75) { s.hRx = 66; s.hRy = 104; r.fast = {hRx: 2600, hRy: 2600}; }     // слишком сильный щелчок
    let bead = '';
    if (st.lost) {
      const p = t - 4.5, x0 = st.lost.x;
      let x, y;
      if (p < .6) { const q = p / .6; x = lerp(x0, 38, q); y = lerp(105, 147, q) - Math.sin(Math.PI * q) * 32; }
      else if (p < .9) { const q = (p - .6) / .3; x = lerp(38, 46, q); y = 147 - Math.sin(Math.PI * q) * 9; }
      else { const q = cl((p - .9) / 1.7); x = lerp(46, 185, q * q * .3 + q * .7); y = 147; }
      if (x < 168) bead = `<ellipse cx="${x.toFixed(1)}" cy="${y.toFixed(1)}" rx="2.3" ry="2.7" fill="#e8590c"/>`;
      if (p < 2.6) { s.lookX = cl((x - 80) / 30, -1, 1); s.lookY = cl((y - 78) / 45, -1, 1); s.lidTL = s.lidTR = null; s.lidT = p < .9 ? 0 : .25; s.lidB = 0; if (p < .9) s.mode = 'wide'; }
      else if (p < 3.2) { s.lookX = -.3; s.lookY = .6; s.lidTL = .5; s.lidTR = .1; s.lidB = 0; }  // считает костяшки: одной не хватает
      else if (p < 3.8) { s.lidTL = s.lidTR = null; stare(s); slowBlink(s, p, 3.3, 3.75); }
    }
    r.set('front', P.abacus(k, st.bx, !!st.lost));
    r.set('ground', k > .02 ? bead : '');
  }},
  {name: 'Монеты столбиком', note: 'башня качается… последняя монетка — и всё рассыпалось', dur: 8.4, mk: () => ({}), f(s, t, r, ev) {
    const k = outB(seg(t, 0, .3)) * (1 - seg(t, 8.0, 8.3));
    s.sit = t > .15 && t < 8.0 ? 1 : 0;
    if (ev(.15)) r.poof(108, 144, 6);
    const SX = 108, BASE = 149, CH = 3.1, LIFT = 13;                     // сидя тело опущено на 13
    const TS = [.7, 1.15, 1.55, 1.95, 2.3, 2.65, 3.0, 3.35, 3.7, 6.0];  // кладёт по одной; последнюю — очень медленно
    const n = 3 + TS.filter(x => t >= x).length;
    s.hLx = 56; s.hLy = 124; s.hRx = 116; s.hRy = 110; s.lookX = .75; s.lookY = .4; s.lidT = .32;
    let held = false;
    TS.forEach((at, i) => {
      const a = i === TS.length - 1 ? .85 : .38;
      if (t >= at - a && t < at) { const q = io(seg(t, at - a, at)); s.hRx = lerp(118, SX, q); s.hRy = lerp(104, BASE - n * CH - LIFT - 3, q); s.lookY = lerp(.1, .5, q); held = true; }
    });
    let wob = 0;
    if (t > 2.6 && t < 3.9) wob = Math.sin(t * 14) * .25;
    if (t >= 3.9 && t < 5.3) wob = Math.sin((t - 3.9) * 9) * 1.6 * (1 - seg(t, 3.9, 5.3));
    if (t > 1.4 && t < 2.6) { s.lidB = .34; s.lidT = .26; }                                       // нравится
    else if (t >= 3.9 && t < 4.9) {                                                               // качается! замер от страха
      s.mode = 'tiny'; s.lidT = 0; s.lidB = 0; s.noBlink = true; s.hLx = 88; s.hLy = 112; s.hRx = 120; s.hRy = 112; s.lookX = .8; s.lookY = .2; s.x = Math.sin(t * 60) * .5; s.cow = -12;
    } else if (t >= 4.9 && t < 5.2) { s.mode = 'happy'; s.sx = 1.04; s.sy = .95; }                // фух
    else if (t >= 5.2 && t < 6.05) { s.lidT = .5; s.lidB = .2; s.noBlink = true; }                // осторожно…
    const crash = t >= 6.05;
    if (crash && t < 6.5) { s.mode = 'wide'; s.lidT = 0; s.hLx = 50; s.hLy = 98; s.hRx = 112; s.hRy = 98; s.cow = -14; }
    if (t >= 6.5 && t < 7.1) { s.lidAng = -14; s.lidT = .36; s.lookY = .7; s.lookX = .5; s.cow = 20; }   // грустно
    if (t >= 7.1 && t < 7.9) { stare(s); slowBlink(s, t, 7.25, 7.75); }
    const coin = (x, y, sq = 1) => `<g transform="translate(${x.toFixed(1)} ${y.toFixed(1)}) scale(1 ${sq.toFixed(2)})"><ellipse cy="1.4" rx="7.5" ry="2.6" fill="#d39a1c"/><ellipse rx="7.5" ry="2.6" fill="#f5c542" stroke="#c7951f" stroke-width=".8"/><ellipse cy="-.2" rx="4.6" ry="1.3" fill="none" stroke="#fde68a" stroke-width=".7"/></g>`;
    let html = '';
    if (!crash) for (let i = 0; i < n; i++) html += coin(SX + wob * i * .9, BASE - i * CH);
    else {
      const p = t - 6.05;
      for (let i = 0; i < n; i++) {
        const vx = ((i * 37) % 11 - 5) * 9 + 6, vy = -(18 + (i * 13) % 17 * 2), x0 = SX, y0 = BASE - i * CH;
        const tl = (-vy + Math.sqrt(vy * vy + 640 * (150 - y0))) / 320, pp = Math.min(p, tl);     // летит до пола и лежит
        html += coin(x0 + vx * pp, y0 + vy * pp + 160 * pp * pp, p < tl ? Math.cos(p * 14 + i) : .9);
      }
    }
    if (held && r.H) html += coin(r.H.R.hx, r.H.R.hy + LIFT + 1);
    r.set('ground', k > .02 ? `<g opacity="${k}">${html}</g>` : '');
  }},
];

const EMOS = [
  {name: 'Радость', f: (s, t) => { const h = Math.abs(Math.sin(t * 5)); s.mode = 'happy'; s.y = -h * 9; s.sy = 1 + h * .04; s.hLx = 46; s.hLy = 88 - h * 6; s.hRx = 114; s.hRy = 88 - h * 6; s.cow = Math.sin(t * 18) * 14; s.blush = .6; }},
  {name: 'Восторг', f: (s, t, r) => { s.mode = 'sparkle'; s.lidT = 0; s.lidB = 0; s.blush = .8; s.hLx = 70; s.hLy = 104; s.hRx = 90; s.hRy = 104; s.y = Math.sin(t * 3) * 1.5 - 1; s.sy = 1.03;
    if (Math.random() < .03) r.sparkle(50 + Math.random() * 60, 40 + Math.random() * 30); }},
  {name: 'Злость', f: (s, t, r) => { s.flush = 1; s.lidAng = 26; s.lidT = .46; s.mode = 'tiny'; s.x = Math.sin(t * 55) * 1.2; s.hLx = 56; s.hLy = 118; s.hRx = 104; s.hRy = 118; s.sy = .97 + Math.sin(t * 9) * .02;
    if (Math.random() < .07) r.steam(Math.random() < .5 ? 52 : 108, 60); }},
  {name: 'Страх', f: (s, t) => { s.mode = 'tiny'; s.lidT = 0; s.lidB = 0; s.sy = .9; s.x = Math.sin(t * 70) * 1.3; s.hLx = 64; s.hLy = 100; s.hRx = 96; s.hRy = 100; s.lookX = Math.sin(t * 7) > 0 ? .7 : -.7; s.cow = -14; }},
  {name: 'Паника', f: (s, t) => { s.mode = 'tiny'; s.lidT = 0; s.lookX = Math.sin(t * 11); s.legL = Math.max(0, Math.sin(t * 22)) * 6; s.legR = Math.max(0, -Math.sin(t * 22)) * 6; s.y = -Math.abs(Math.sin(t * 22)) * 3;
    s.hLx = 48 + Math.sin(t * 22) * 4; s.hLy = 80 + Math.sin(t * 22) * 8; s.hRx = 112 - Math.sin(t * 22) * 4; s.hRy = 80 - Math.sin(t * 22) * 8; s.rot = Math.sin(t * 11) * 4; }},
  {name: 'Грусть', f: (s, t) => { s.lidAng = -16; s.lidT = .34; s.lookY = .6; s.sy = .94; s.tear = 1; s.hLx = 56; s.hLy = 128; s.hRx = 104; s.hRy = 128; s.rot = Math.sin(t * .9) * 2; s.cow = 22; }},
  {name: 'Смущение', f: (s, t) => { s.blush = 1; s.lookX = -.8; s.lookY = .45; s.lidB = .32; s.lidT = .2; s.hLx = 75 + Math.sin(t * 4) * 2; s.hLy = 118; s.hRx = 85 - Math.sin(t * 4) * 2; s.hRy = 118; s.rot = -4; }},
  {name: 'Спокоен', f: s => { s.lidT = .22; }},
  {name: 'Сосредоточен', f: (s, t) => { s.lidT = .42; s.lookY = .55; s.lidAng = 6; s.lookX = Math.sin(t * 1.4) * .3; }},
  {name: 'Доволен', f: s => { s.lidT = .25; s.lidB = .38; }},
  {name: 'Ухмылка', f: s => { s.lidTL = .35; s.lidTR = .2; s.lidB = .3; s.lookX = .5; }},
  {name: 'Косится', f: s => { s.lookX = 1; s.lidTL = .48; s.lidTR = .3; }},
  {name: 'Взгляд в камеру', f: (s, t) => { stare(s); const b = (t % 3.6) / 3.6; if (b > .75) slowBlink(s, b, .75, 1); }},
  {name: 'Глаза в кучу', f: (s, t) => { s.lookOL = .85; s.lookOR = -.85; s.lidT = .3; s.rot = Math.sin(t * 1.5) * 4; s.cow = Math.sin(t * 6) * 10; }},
  {name: 'Скептичен', f: s => { s.lidTL = .5; s.lidTR = .1; s.lookX = -.3; s.lidAng = 4; }},
  {name: 'Раздражён', f: s => { s.lidAng = 16; s.lidT = .4; s.lookX = -.5; }},
  {name: 'Удивлён', f: s => { s.mode = 'wide'; s.lidT = 0; s.lidB = 0; s.cow = -10; }},
  {name: 'Устал', f: s => { s.lidT = .62; s.lidAng = -6; s.sy = .96; s.lookY = .4; }},
];

// ===================== Толик в приложении =====================
// Только украшение: сам ничего не делает, лишь смотрит, идут ли долгие запросы /api/... (fetch) и что они вернули.
// Любая ошибка внутри — Толик тихо выключается до перезагрузки страницы, приложение работает как обычно.
const OFF_KEY = 'tolik_off';
const css = document.createElement('style');
// Толик живёт внутри окна: в правом нижнем углу верхней карточки открытой вкладки (как в макете).
// Слой — поверх страницы (по размеру body, лишнего не прокручивает) и прокручивается вместе с ней: координаты страничные.
css.textContent = `body.tlk-on{position:relative}#tlk_layer{position:absolute;left:0;top:0;right:0;bottom:0;overflow:hidden;pointer-events:none;z-index:4}
#tlk{position:absolute;left:0;top:0;width:104px;height:104px;pointer-events:none;cursor:grab;touch-action:none;user-select:none;-webkit-user-select:none}
#tlk.drag{cursor:grabbing}#tlk svg{width:100%;height:100%;overflow:visible;display:block}#tlk .root{pointer-events:visiblePainted}
body.tlk-on section.tlk-home{padding-right:76px;min-height:92px}
.tlk-pbar{position:relative;height:22px;box-sizing:border-box;border:1.5px solid #9aa7b8;border-radius:11px;background:#f3f5f8;max-width:470px;margin:86px 56px 4px 0;overflow:hidden;transition:opacity .4s}
.tlk-pbar.out{opacity:0}.tlk-pfill{height:100%;width:0;background:linear-gradient(#6be6a6,#22b86a);transition:width .3s linear}.tlk-pfill.err{background:linear-gradient(#ffb199,#e8590c)}
.tlk-ppct{position:absolute;top:0;bottom:0;display:flex;align-items:center;font-weight:700;font-size:12px;font-variant-numeric:tabular-nums;color:#17212b;transition:right .3s linear}
.tlk-ppct.in{color:#fff;text-shadow:0 1px 1px #0005}
.top label.tlk-sw{display:inline-flex;align-items:center;gap:3px;margin:0 0 0 auto;color:#8a94a3;font-size:11px;cursor:pointer}.top label.tlk-sw input{width:auto;margin:0}
@media print{#tlk_layer,.tlk-pbar{display:none}}`;
document.head.appendChild(css);
const layer = document.createElement('div');
layer.id = 'tlk_layer';
layer.innerHTML = '<div id="tlk" role="img" aria-label="Толик" title="Толик. Можно тыкнуть или перетащить"><svg viewBox="0 0 160 160"></svg></div>';
document.body.appendChild(layer);
const $ = id => document.getElementById(id);
const rnd = (a, b) => a + Math.random() * (b - a);
const sleep = ms => new Promise(r => setTimeout(r, ms));
const pick = a => a[Math.floor(Math.random() * a.length)];
const VW = () => document.documentElement.clientWidth, VH = () => document.documentElement.clientHeight;
const rect = e => { const r = e.getBoundingClientRect(), o = layer.getBoundingClientRect(); return {x: r.left - o.left, y: r.top - o.top, w: r.width, h: r.height}; };
const view = () => { const o = layer.getBoundingClientRect(); return {x0: Math.max(0, -o.left), y0: Math.max(0, -o.top), x1: Math.min(o.width, VW() - o.left), y1: Math.min(o.height, VH() - o.top)}; };   // видимая часть слоя
const shown = e => !!(e && e.isConnected && e.getClientRects().length);
// открытая вкладка и её верхняя карточка — «дом» Толика
const activeTab = () => [...document.querySelectorAll('div[id^="tab_"]')].find(shown);
const homeSec = () => { const t = activeTab(); return t ? [...t.querySelectorAll('section')].find(shown) : null; };
let off = false, dead = false, busy = false, lastBtn = null;
// главная кнопка (жирная надпись; не вкладка, не окно входа, не мелкая, не «Сохранить…») — только после её нажатия
// Толик тянет полосу (заказчик 24.10.2026: «Проводки филиалов», «Найти», «Обновить» и т.п. — без полосы)
const mainBtn = b => !!(b && b.querySelector('b') && !b.closest('.tabs,#login_box') && !b.classList.contains('tp-small') && !/^\s*Сохранить/.test(b.textContent));
document.addEventListener('click', e => { const b = e.target.closest && e.target.closest('button'); if (b) lastBtn = mainBtn(b) ? {b, t: performance.now()} : null; }, true);

const Tolik = (() => {
  const box = $('tlk'), rig = makeRig(box.querySelector('svg'));
  rig.inUI = true;
  const CL = Object.fromEntries(CLIPS.map(c => [c.name, c]));
  const EM = Object.fromEntries(EMOS.map(e => [e.name, e]));
  const FEET = 142 / 160, size = 104;                        // где ноги внутри рисунка
  box.style.transformOrigin = `50% ${FEET * 100}%`;
  const pos = {x: 0, y: 0}, vel = {y: 0};
  let tpK = 1, landEmo = 'Страх', act = null, walk = null, flash = null, mode = 'idle', pointer = null, lastMove = performance.now(), quirkAt = performance.now() / 1000 + 6;
  let atHome = false, homeT = 0, goHomeAt = 0;
  const now = () => performance.now() / 1000;
  let homeEl = null;
  function homeSpot() {
    const s = homeSec();
    if (s !== homeEl) { if (homeEl) homeEl.classList.remove('tlk-home'); homeEl = s; if (s) s.classList.add('tlk-home'); }
    if (!s) { const v = view(); return {x: v.x1 - 60, y: v.y1 - 4}; }      // вкладки не видно (окно входа) — угол окна
    const r = rect(s);
    return {x: r.x + r.w - 48, y: r.y + r.h - 6};
  }
  function floorBelow(x, y) {
    let best = null;
    const t = activeTab();
    if (t) t.querySelectorAll('section').forEach(e => {
      if (!shown(e)) return; const r = rect(e);
      for (const top of [r.y, r.y + r.h - 6]) if (x >= r.x && x <= r.x + r.w && top >= y - 3 && (best === null || top < best)) best = top;
    });
    return best === null ? Math.min(y + 400, view().y1 - 4) : best;
  }

  // ---------- полоса загрузки — в окне под нажатой кнопкой; проценты по замерам: шаги и секунды против прошлых прогонов этой кнопки ----------
  const bar = document.createElement('div');
  bar.className = 'tlk-pbar';
  bar.innerHTML = '<div class="tlk-pfill"></div><span class="tlk-ppct">0%</span>';
  const fill = bar.firstChild, pct = bar.lastChild;
  const prog = {on: false, v: 0, real: null, secs: 0, chk: 0};
  let barGone = 0;
  // куда вставить: после ряда с нажатой кнопкой (нажали только что), иначе — в конец верхней карточки
  function mountBar() {
    const s = homeSec();
    let a = lastBtn && performance.now() - lastBtn.t < 4000 && shown(lastBtn.b) ? lastBtn.b : null;
    if (a) { while (a.parentElement && a.parentElement.tagName !== 'SECTION' && /flex|grid/.test(getComputedStyle(a.parentElement).display)) a = a.parentElement; }
    if (a && a.parentElement) a.after(bar);
    else if (s) s.appendChild(bar);
    else return false;
    return true;
  }
  function progStart() {
    clearTimeout(barGone);
    Object.assign(prog, {on: true, v: 0, real: null, secs: 0, chk: 0});
    fill.classList.remove('err'); bar.classList.remove('out'); setP(0);
    mountBar();
  }
  function setP(v) {
    v = Math.max(0, Math.min(100, Math.round(v * 100)));
    fill.style.width = v + '%';
    pct.textContent = prog.real === null && prog.on ? (prog.secs ? 'работаю… ' + prog.secs + ' с' : 'работаю…') : v + '%';   // первый раз — сколько всего, ещё не знаем
    const push = pushInfo.on, inside = v >= 15 && !push, pushL = push && v > 80;   // толкает — стоит слева от края, проценты справа
    pct.classList.toggle('in', inside || pushL);
    pct.style.right = inside ? `calc(${100 - v}% + 18px)` : '';
    pct.style.left = inside ? '' : pushL ? '10px' : `calc(${v}% + ${push ? 12 : 66}px)`;
  }
  function progTick(t, dt) {
    if (!prog.on) return;
    if (t > prog.chk) { prog.chk = t + .5; if (!shown(bar)) mountBar(); }       // перешли на другую вкладку или страница перерисовалась
    const goal = prog.real === null ? .04 : prog.real;           // плавно догоняет настоящее значение, назад не идёт
    if (prog.v < goal) prog.v = Math.min(goal, prog.v + Math.max(.002, (goal - prog.v) * Math.min(1, dt * 3)));
    setP(prog.v);
  }
  function real(v, secs) { prog.real = v; prog.secs = secs; }
  function progEnd() { prog.on = false; bar.classList.add('out'); barGone = setTimeout(() => bar.remove(), 450); }

  // ---------- действия: сценка, эмоция, ходьба ----------
  function play(name, maxDur) {
    return new Promise(res => { if (act) act.res('cut'); const c = CL[name]; act = {kind: 'clip', c, t0: now(), dur: Math.min(c.dur, maxDur || c.dur), prev: -1, st: c.mk(), res}; });
  }
  function emo(name, dur) {
    return new Promise(res => { if (act) act.res('cut'); act = {kind: 'emo', e: EM[name], t0: now(), dur, res}; });
  }
  function stopAct() { if (act) { act.res('cut'); act = null; } rig.set('front', ''); rig.set('hand', ''); rig.set('ground', ''); rig.set('floor', ''); rig.set('back', ''); }
  // далеко или на другой высоте — исчезает с «пуфом» и появляется на месте; рядом — идёт ногами
  function walkTo(spot, tp) {
    stopAct();
    if (Math.hypot(spot.x - pos.x, spot.y - pos.y) < 2) return Promise.resolve('ok');
    tp = tp || Math.abs(spot.y - pos.y) > 6 || Math.abs(spot.x - pos.x) > 90;
    return new Promise(res => { if (walk) walk.res('cut'); walk = {to: spot, res, tp, t0: now()}; });
  }
  function appPoof(x, y) {
    const r0 = size * .13;
    for (let i = 0; i < 8; i++) {
      const d = document.createElement('div'), a = i / 8 * Math.PI * 2;
      d.style.cssText = `position:absolute;left:${x - r0 / 2}px;top:${y - r0 / 2}px;width:${r0}px;height:${r0}px;border-radius:50%;background:#dfe4f2;pointer-events:none`;
      layer.appendChild(d);
      d.animate([{transform: 'translate(0,0) scale(.6)', opacity: .95}, {transform: `translate(${Math.cos(a) * size * .32}px,${Math.sin(a) * size * .24}px) scale(1.7)`, opacity: 0}], {duration: 460, easing: 'ease-out'}).onfinish = () => d.remove();
    }
  }
  function flashEmo(name, dur) { flash = {e: EM[name], t0: now(), dur}; }

  // ---------- кадр: каждый кадр экрана (обычно 60 в секунду), во сне — 10; свёрнутое окно браузер сам не рисует ----------
  let last = performance.now(), raf = 0;
  function frame(tms) {
    raf = 0;
    if (off || dead) return;
    raf = requestAnimationFrame(frame);
    if (mode === 'sleep' && tms - last < 100) return;
    const dt = Math.min(.05, (tms - last) / 1000); last = tms;
    try { draw(tms / 1000, dt); } catch (e) { kill(e); }
  }
  function draw(t, dt) {
    const s = rig.base();
    rig.fast = null;
    progTick(t, dt);
    if (mode === 'drag') {
      EM['Паника'].f(s, t, rig);
    } else if (mode === 'fall') {
      vel.y += 1400 * dt; pos.y += vel.y * dt;
      s.mode = 'wide'; s.lidT = 0; s.hLx = 48; s.hLy = 84; s.hRx = 112; s.hRy = 84;
      if (pos.y >= fallFloor) { pos.y = fallFloor; mode = 'land'; landT = t; }
    } else if (walk && walk.tp) {
      // телепорт: сжался в точку — пуф — выскочил на новом месте
      const p = (t - walk.t0) / .55;
      if (p < .4) { tpK = 1 - io(p / .4); s.mode = 'line'; s.sy = 1.12; s.sx = .9; s.hLx = 58; s.hLy = 88; s.hRx = 102; s.hRy = 88; }
      else {
        if (!walk.jumped) { walk.jumped = true; appPoof(pos.x, pos.y - size * .3); pos.x = walk.to.x; pos.y = walk.to.y; appPoof(pos.x, pos.y - size * .3); }
        tpK = outB(cl((p - .4) / .6)); if (p < .75) { s.mode = 'wide'; s.lidT = 0; }
      }
      if (p >= 1) { tpK = 1; const w = walk; walk = null; w.res('ok'); }
    } else if (walk) {
      const dx = walk.to.x - pos.x, dy = walk.to.y - pos.y, d = Math.hypot(dx, dy), sp = 150;
      if (d < 2) { pos.x = walk.to.x; pos.y = walk.to.y; const w = walk; walk = null; w.res('ok'); }
      else {
        const k = Math.min(1, sp * dt / d); pos.x += dx * k; pos.y += dy * k;
        const ph = t * 12; s.legL = Math.max(0, Math.sin(ph)) * 5; s.legR = Math.max(0, -Math.sin(ph)) * 5; s.y = -Math.abs(Math.sin(ph)) * 2.5;
        s.rot = Math.sign(dx) * 5; s.lookX = Math.sign(dx) * .8; s.lidT = .25;
      }
    } else if (pull.on && !act) {
      pullFrame(s, t, dt);
    } else if (act) {
      const tt = t - act.t0;
      if (tt >= act.dur) { const a = act; act = null; rig.set('front', ''); rig.set('hand', ''); rig.set('ground', ''); rig.set('back', ''); a.res('end'); }
      else if (act.kind === 'clip') {
        const a = act, ev = at => (a.prev < at && tt >= at);
        a.c.f(s, tt, rig, ev, a.st, dt); a.prev = tt;
        s.x = cl(s.x, -46, 18);                               // не уходит со своего места (лёжа смещается влево)
      } else act.e.f(s, t, rig);
    } else if (mode === 'idle' || mode === 'sleep') idleFrame(s, t);
    if (mode === 'land') {
      const p = t - landT;
      if (p < .18) { s.sy = .78; s.sx = 1.1; }
      else if (p < 1.6) EM[landEmo].f(s, t, rig); else if (p < 2.6) stare(s); else { mode = busy ? 'work' : 'idle'; goHomeAt = t + 6; }
    }
    if (flash) { const p = t - flash.t0; if (p < flash.dur) flash.e.f(s, t, rig); else flash = null; }
    // дома: карточка выросла/сдвинулась — стоит в её углу; уронили в другом месте — через 6 с идёт домой
    if ((mode === 'idle' || mode === 'sleep') && !walk && !drag && t > homeT) {
      homeT = t + .3;
      if (atHome) { const h = homeSpot(); pos.x = h.x; pos.y = h.y; }
      else if (goHomeAt && t > goHomeAt && !act) { goHomeAt = 0; goHome(); }
    }
    rig.step(s, t, dt, rig.fast);
    box.style.transform = `translate(${pos.x - size / 2}px,${pos.y - size * FEET}px) scale(${tpK})`;
  }
  let fallFloor = 0, landT = 0;
  async function goHome() { const r = await walkTo(homeSpot()); if (r === 'ok' && !job) atHome = true; }

  // ---------- без работы ----------
  let idleQuirk = null;
  function idleFrame(s, t) {
    if (pointer) { const c = {x: pos.x, y: pos.y - size * .45}; s.lookX = cl((pointer.x - c.x) / 260, -1, 1); s.lookY = cl((pointer.y - c.y) / 260, -1, 1); }
    if (performance.now() - lastMove > 40000) { mode = 'sleep'; s.mode = 'line'; s.sy = .97; s.rot = Math.sin(t) * 2; return; }
    if (idleQuirk) {
      const p = t - idleQuirk.t0;
      if (p > idleQuirk.dur) idleQuirk = null;
      else if (idleQuirk.k === 'side') { s.lookX = .95; s.lidTL = .45; s.lidTR = .28; }
      else if (idleQuirk.k === 'cross') { s.lookX = 0; s.lookOL = .85; s.lookOR = -.85; s.cow = Math.sin(t * 20) * 12; }
      else if (idleQuirk.k === 'blink') { stare(s); slowBlink(s, p, .2, 1.0); }
      else if (idleQuirk.k === 'emo') EM[idleQuirk.e].f(s, t, rig);
    } else if (t > quirkAt) {
      quirkAt = t + rnd(8, 14);
      // то короткая причуда, то целая сценка: сидит, лежит, медитирует, жонглирует…; вечером — «Пора домой»
      if ((lateDay() && !homeShown) || Math.random() < .5) { if (!idleBag.length) idleBag = [...IDLE].sort(() => Math.random() - .5); play(wantHome(.35) ? 'Пора домой' : idleBag.pop()); quirkAt = t + rnd(12, 20); }
      else if (Math.random() < .5) idleQuirk = {k: pick(['side', 'cross', 'blink']), t0: t, dur: 1.3};
      else idleQuirk = {k: 'emo', e: pick(['Доволен', 'Ухмылка', 'Удивлён', 'Смущение', 'Скептичен', 'Восторг', 'Устал', 'Радость', 'Страх']), t0: t, dur: 1.6};
    }
  }
  document.addEventListener('pointermove', e => {
    if (off || dead) return;
    const o = layer.getBoundingClientRect(); pointer = {x: e.clientX - o.left, y: e.clientY - o.top};
    lastMove = performance.now();
    if (mode === 'sleep') { mode = 'idle'; flashEmo('Удивлён', .5); }
    if (drag) dragMove(e);
  }, {passive: true});

  // ---------- руки пользователя: тык, перетаскивание ----------
  let drag = null, pokes = [];
  box.addEventListener('pointerdown', e => { e.preventDefault(); try { e.target.setPointerCapture(e.pointerId); } catch (x) {} drag = {sx: e.clientX, sy: e.clientY, moved: false}; });
  function dragMove(e) {
    if (!drag) return;
    if (!drag.moved && Math.hypot(e.clientX - drag.sx, e.clientY - drag.sy) > 6) {
      if (busy) { drag = null; flashEmo(pick(['Раздражён', 'Косится', 'Скептичен']), .9); return; }
      drag.moved = true; stopAct(); walk = null; mode = 'drag'; atHome = false; box.classList.add('drag');
    }
    if (drag.moved) { const o = layer.getBoundingClientRect(), v = view(); pos.x = cl(e.clientX - o.left, v.x0 + 30, v.x1 - 30); pos.y = cl(e.clientY - o.top + size * .35, v.y0 + size, v.y1 - 4); }
  }
  box.addEventListener('pointerup', () => {
    if (!drag) return;
    const d = drag; drag = null; box.classList.remove('drag');
    if (d.moved) { landEmo = pick(['Страх', 'Глаза в кучу', 'Смущение', 'Злость', 'Удивлён']); mode = 'fall'; vel.y = 0; fallFloor = floorBelow(pos.x, pos.y); return; }
    // тык: машет; три тыка подряд — злится
    const t = now(); pokes = pokes.filter(p => t - p < 3); pokes.push(t);
    if (busy) { flashEmo(pick(['Раздражён', 'Смущение', 'Удивлён', 'Косится']), .8); return; }
    if (pokes.length >= 3) { pokes = []; emo('Злость', 1.6).then(r => r === 'end' && emo('Взгляд в камеру', 1.4)); }
    else waveHand();
  });
  function waveHand() {
    flash = {t0: now(), dur: 1.3, e: {f: (s, t) => { s.hRx = 114 + Math.sin(t * 16) * 5; s.hRy = 76; s.lidB = .35; s.lidT = .18; s.lookX = 0; s.lookY = 0; }}};
  }

  // ---------- работа: то тянет полосу, то делает другие дела (деньги, расчёты, бумаги) ----------
  const IDLE = ['Холодный кофе', 'Сидит на краю', 'Лежит с телефоном', 'Медитирует', 'Дремлет сидя', 'Жонглирует', 'Считает деньги', 'Счёты'];
  const WORK = ['Считает деньги', 'Калькулятор', 'Счёты', 'Монеты столбиком', 'Считает деньги', 'Калькулятор', 'Счёты', 'Монеты столбиком',
    'Работает', 'Несёт стопку', 'Ставит печать', 'Проверяет лист', 'Ждёт АБС', 'Работает сидя'];
  // «Пора домой» — только вечером, после 17:00: первый раз сразу, дальше время от времени
  const lateDay = () => new Date().getHours() >= 17;
  let homeShown = false;
  const wantHome = p => { if (!lateDay()) return false; if (!homeShown || Math.random() < p) { homeShown = true; return true; } return false; };
  let idleBag = [], workBag = [], lastWork = '', job = null;
  function nextWork() {
    if (lastWork !== 'Пора домой' && wantHome(.3)) return lastWork = 'Пора домой';
    if (!workBag.length) workBag = [...WORK].sort(() => Math.random() - .5);
    let w = workBag.pop(); if (w === lastWork && workBag.length) { workBag.unshift(w); w = workBag.pop(); }
    return lastWork = w;
  }
  const pushInfo = {on: false, slid: false};
  const pull = {pushAt: 0, on: false, beat: null, bt0: 0, nextBeat: 0, lastEnd: null, stall: 0, selfDone: false, pushDone: false, slidDone: false, ph: 0};
  function barGeom() { if (!shown(bar)) mountBar(); const f = rect(fill), b = rect(bar); return {end: f.x + f.w, top: b.y, floor: b.y + b.h, x0: b.x, x1: b.x + b.w}; }
  const grabSpot = () => ({x: barGeom().end + 30 * size / 120, y: barGeom().floor});
  function clipSpot() {
    const g = barGeom(), spots = [];
    if (g.x1 - 50 > g.end + 80) spots.push({x: g.x1 - 50, y: g.top});        // встал прямо на полосу — на пустую часть
    if (g.end > g.x0 + 150) spots.push({x: g.x0 + 50, y: g.top});            // …или на уже заполненную
    return spots.length ? pick(spots) : {x: g.x0 + 50, y: g.top};
  }
  function startPull(first) {
    Object.assign(pull, {on: true, beat: null, nextBeat: now() + 2.5, lastEnd: null, stall: 0, slidDone: false});
    if (first) Object.assign(pull, {selfDone: false, pushDone: false, pushAt: now() + rnd(4, 6)});
  }
  function pullFrame(s, t, dt) {
    const g = barGeom(), target = g.end + 30 * size / 120;
    const speed = pull.lastEnd == null ? 0 : (g.end - pull.lastEnd) / Math.max(dt, .001); pull.lastEnd = g.end;
    pull.stall = speed < 4 ? pull.stall + dt : 0;
    const strain = cl((pull.stall - .5) / 1.2);
    pos.y = g.floor;
    if (!pull.beat && (t > pull.nextBeat || (t > pull.pushAt && !pull.pushDone))) {
      const opts = strain > .3 ? ['wipe', 'bored', 'slip', 'push', 'push', 'look'] : ['regrip', 'wipe', 'look', 'proud', 'peek', 'slip'];
      if (!pull.selfDone && speed > 4 && g.end < g.x1 - 80) opts.push('self', 'self');
      pull.beat = t > pull.pushAt && !pull.pushDone ? 'push' : pick(opts); pull.bt0 = t;
      if (pull.beat === 'self') pull.selfDone = true;
      if (pull.beat === 'push') { pull.pushDone = true; pull.slidDone = false; pushInfo.on = true; pushInfo.slid = false; }
    }
    const B = pull.beat, p = t - pull.bt0;
    const DUR = {push: 6.4, regrip: 1.2, wipe: 1.0, slip: 1.6, look: 1.4, self: 3.0, yes: 1.0, fall: 1.4, proud: 1.4, bored: 1.8, peek: 1.4};
    if (B && p > DUR[B]) { if (B === 'push') pushInfo.on = false; pull.beat = null; pull.nextBeat = t + rnd(3, 5.5); }
    let follow = true;
    // держит край полосы левой рукой и откидывается назад; едет — доволен, застряла — тужится, зажмурившись
    s.rot = 10 + 6 * strain; s.hLx = 40; s.hLy = 127; s.hRx = 116 + Math.sin(t * 2.5) * 4; s.hRy = 104 + Math.sin(t * 2.5) * 3;
    s.lidT = .3; s.lidB = .28; s.lookX = -.8; s.lookY = .4;
    if (speed > 4) { pull.ph += dt * 9; s.legL = Math.max(0, Math.sin(pull.ph)) * 3; s.legR = Math.max(0, -Math.sin(pull.ph)) * 3; }
    if (strain > .3) {
      s.legL = Math.max(0, Math.sin(t * 24)) * 4; s.legR = Math.max(0, -Math.sin(t * 24)) * 4; s.x = Math.sin(t * 50) * .8;
      s.lidT = .5; s.lidB = .3; s.sy = 1 - .04 * strain; if (strain > .7) s.mode = 'line';
      if (Math.random() < .06) rig.dust(70 + Math.random() * 20, 143);
    }
    if (B === 'regrip') { if (p > .15 && p < .95) { s.hLx = 76 + Math.sin(t * 30) * 3; s.hLy = 112; s.hRx = 84 - Math.sin(t * 30) * 3; s.hRy = 112; s.rot = 2; s.lookY = .6; s.mode = 'normal'; } }
    if (B === 'wipe') { s.hRx = lerp(104, 64, io(cl(p / .8))); s.hRy = 70; s.lidT = .55; s.mode = 'normal'; }
    if (B === 'slip') {
      if (p < .7) { s.sit = 1; s.rot = -6; s.mode = 'wide'; s.lidT = 0; s.hRx = 116; s.hRy = 88; }
      else { s.blush = .8; s.lookX = .7; s.lookY = .5; s.lidT = .3; s.mode = 'normal'; }
    }
    if (B === 'look') { s.mode = 'normal'; s.lookX = 0; s.lookY = 0; slowBlink(s, p, .4, 1.0, .5); }
    if (B === 'proud') { s.mode = 'sparkle'; s.lidT = 0; s.lidB = 0; s.blush = .6; s.lookX = 0; s.lookY = 0; s.hRx = 112; s.hRy = 84 + Math.sin(p * 14) * 3; }
    if (B === 'bored') { s.mode = 'normal'; s.lidT = .64; s.lidAng = -6; s.lookY = .5; s.rot = 6; if (p > .5 && p < 1.3) { s.mode = 'line'; s.sy = 1.07; s.hRx = 112; s.hRy = 74; } }
    if (B === 'peek') { s.mode = p > .7 ? 'happy' : 'normal'; s.lookX = -1; s.lookY = .9; s.lidT = .2; s.lidB = 0; s.y = p > .7 ? -Math.abs(Math.sin(p * 9)) * 2 : 0; }
    if (B === 'self') {
      // отпустил — а полоса едет сама; посмотрел на неё, на вас, и бегом догонять
      if (p < 2.2) { follow = false; s.mode = 'normal'; s.rot = 0; s.hLx = REST.L[0]; s.hLy = REST.L[1]; s.hRx = REST.R[0]; s.hRy = REST.R[1]; s.lookX = -1; s.lookY = .4; s.lidT = .25; }
      if (p > 1.2 && p < 2.2) { stare(s); slowBlink(s, p, 1.3, 1.9); }
      if (p >= 2.2) { const ph = t * 16; s.legL = Math.max(0, Math.sin(ph)) * 5; s.legR = Math.max(0, -Math.sin(ph)) * 5; s.rot = -6; }
    }
    if (B === 'yes') { s.mode = 'happy'; s.blush = .6; if (p < .35) { s.hRx = 118; s.hRy = 88; } else if (p < .6) { s.hRx = 102; s.hRy = 116; rig.fast = {hRx: 2200, hRy: 2200}; } }
    if (B === 'push') {
      // обходит край и пытается толкнуть полосу — не идёт, даже откатывается, ноги буксуют, плюх
      follow = false; s.mode = 'normal';
      const back = g.end - 32 * size / 120, legs = (f, a) => { s.legL = Math.max(0, Math.sin(f)) * a; s.legR = Math.max(0, -Math.sin(f)) * a; };
      s.hLx = REST.L[0]; s.hLy = REST.L[1]; s.hRx = REST.R[0]; s.hRy = REST.R[1]; s.lidB = .08;
      if (p < .8) {
        pos.x += (back - pos.x) * Math.min(1, dt * 6); legs(t * 13, 5); s.y = -Math.abs(Math.sin(t * 13)) * 2;
        s.rot = -5; s.lookX = .8; s.lookY = .3; s.lidT = .2; s.lidB = .3;
        if (p > .5) { s.hLx = 112; s.hLy = 116; s.hRx = 120; s.hRy = 120; }
      } else if (p < 3.6) {
        const k = cl((p - .8) / 1.6);
        if (p > 2.4 && !pull.slidDone) { pull.slidDone = true; pushInfo.slid = true; }
        pos.x += (back - pos.x) * Math.min(1, dt * 10);
        s.rot = -12 - 6 * k; s.hLx = 114; s.hLy = 122; s.hRx = 122; s.hRy = 126;
        legs(t * (18 + 14 * k), 5); s.x = Math.sin(t * 50) * (.6 + k);
        s.lookX = .9; s.lookY = .3; s.lidT = .45 + .2 * k; s.lidB = .3; if (k > .5) s.mode = 'line';
        if (p > 2.4 && p < 2.9) { s.mode = 'tiny'; s.lidT = 0; s.lidB = 0; s.cow = -14; }
        if (Math.random() < .12) rig.dust(54 + Math.random() * 16, 143);
      } else if (p < 4.6) {
        s.sit = 1; s.rot = 8; s.hLx = 44; s.hLy = 92; s.hRx = 116; s.hRy = 92; s.lookX = 0;
        if (p < 4.0) { s.mode = 'wide'; s.lidT = 0; } else { s.blush = .9; s.lidT = .3; s.lidB = .3; s.lookX = .8; s.lookY = .4; }
      } else if (p < 5.7) {
        s.sit = 1; s.hLx = 46; s.hLy = 124; s.hRx = 114; s.hRy = 124; stare(s); slowBlink(s, p, 4.9, 5.5);
      } else {
        pos.x += (target - pos.x) * Math.min(1, dt * 7); legs(t * 13, 5); s.rot = 5; s.lookX = -.8; s.lidT = .3;
      }
    }
    if (B === 'fall') { follow = false; s.mode = 'normal'; if (p < .3) pos.x += dt * 70; s.sit = 1; s.rot = -8; s.hLx = 46; s.hLy = 124; s.hRx = 114; s.hRy = 124; s.lookX = 0; if (p < .5) { s.mode = 'wide'; s.lidT = 0; } else { s.lidB = .4; s.lidT = .25; } }
    if (follow) pos.x += (target - pos.x) * Math.min(1, dt * (B === 'self' ? 6 : 12));
  }
  // цикл работы: потянул полосу 7–11 с → исчез → сделал другое дело рядом → вернулся к полосе
  async function workLoop(j) {
    let first = true;
    while (job === j) {
      await walkTo(grabSpot(), true);
      if (job !== j) return;
      startPull(first); first = false;
      const until = now() + rnd(7, 11);
      while (job === j && (now() < until || pull.beat)) await sleep(100);
      if (job !== j) return;
      pull.on = false; pushInfo.on = false;
      await walkTo(clipSpot(), true);
      if (job !== j) return;
      await play(nextWork());
    }
  }
  function cutWalk() { if (walk) { const w = walk; walk = null; w.res('cut'); } tpK = 1; }
  function stepStart() {
    if (job) return;
    mode = 'work'; atHome = false; goHomeAt = 0; flashEmo('Восторг', .7);
    workLoop(job = {});
  }
  function stepDone() {
    if (pull.on && !pull.beat) { pull.beat = 'yes'; pull.bt0 = now(); }
    else flash = {t0: now(), dur: .9, e: {f: s => { s.mode = 'happy'; s.blush = .6; }}};
  }
  async function stepFail() {
    job = null; pull.on = false; pushInfo.on = false; cutWalk();
    fill.classList.add('err'); setTimeout(() => fill.classList.remove('err'), 1600);
    await play('Ошибка', 4.8);
    await emo('Грусть', 1.4);
    if (busy && !job) workLoop(job = {});
  }
  async function finish(ok, n) {
    job = null; pushInfo.on = false; cutWalk();
    if (ok) { prog.real = 1; prog.v = 1; }                    // ответ пришёл — работа сделана
    // последний рывок до 100%, отпускает и плюхается на попу
    if (!pull.on) { await walkTo(grabSpot(), true); startPull(false); }
    pull.pushDone = true; pull.nextBeat = now() + 99;
    for (let i = 0; i < 15 && barGeom().end < barGeom().x1 - 3; i++) await sleep(100);
    pull.beat = 'fall'; pull.bt0 = now(); await sleep(1400);
    pull.on = false;
    if (ok === n) { await emo('Радость', 2.2); await emo('Восторг', 1.0); await emo('Взгляд в камеру', 1.3); }
    else if (ok) { await emo('Смущение', 1.6); await emo('Взгляд в камеру', 1.3); }
    else await emo('Грусть', 2.4);
    mode = 'idle'; quirkAt = now() + 7;
    await goHome();
    progEnd();                                                // полосу убирает, когда сам ушёл с неё домой
  }
  // перешли на другую вкладку — без работы перебирается в угол её карточки
  function tabChanged() { if (busy || mode === 'drag' || mode === 'fall') return; if (mode === 'sleep') mode = 'idle'; stopAct(); atHome = false; goHome(); }
  function notice(btn) {
    if (mode !== 'idle' || act || walk) return;
    const r = rect(btn); flash = {t0: now(), dur: 1.2, e: {f: s => { s.lookX = cl((r.x + r.w / 2 - pos.x) / 120, -1, 1); s.lookY = cl((r.y - pos.y + size * .4) / 120, -1, 1); s.lidT = .12; s.lidB = .2; }}};
  }
  function oops() { if (mode === 'idle' && !act && !walk) flashEmo(pick(['Смущение', 'Удивлён', 'Косится']), 1.2); }
  // выключили — всё бросает и прячется; включили — появляется с «пуфом» в углу
  function reset() {
    job = null; pull.on = false; pushInfo.on = false; walk = null; drag = null; flash = null; stopAct(); progEnd(); mode = 'idle';
  }
  function appear() {
    const h = homeSpot(); pos.x = h.x; pos.y = h.y; tpK = 0;
    walk = {to: h, tp: true, t0: now() - .22, res: () => { atHome = true; waveHand(); }};
    if (!raf) { last = performance.now(); raf = requestAnimationFrame(frame); }
  }
  function unhome() { if (homeEl) homeEl.classList.remove('tlk-home'); homeEl = null; bar.remove(); }
  return {stepStart, stepDone, stepFail, finish, notice, oops, reset, appear, progStart, real, tabChanged, unhome};
})();

function kill(e) {
  dead = true;
  try { console.warn('Толик выключен до перезагрузки страницы:', e); layer.remove(); document.body.classList.remove('tlk-on'); Tolik.unhome(); } catch (x) {}
}
function setOff(v) {
  off = v;
  try { v ? localStorage.setItem(OFF_KEY, '1') : localStorage.removeItem(OFF_KEY); } catch (e) {}
  layer.style.display = v ? 'none' : '';
  document.body.classList.toggle('tlk-on', !v);
  Tolik.reset(); busy = false; finishing = false; req.n = 0;
  if (v) Tolik.unhome();
  if (!v && !dead) Tolik.appear();
}

// ---------- долгие запросы приложения: > 1,2 с — Толик «работает»; ответ пришёл — радуется или огорчается ----------
const req = {n: 0, ok: 0, bad: 0, idleAt: 0};
let finishing = false, again = false;
function longStart() {
  if (off || dead) return;
  if (finishing) { again = true; return; }
  if (!busy) { busy = true; req.ok = 0; req.bad = 0; Tolik.progStart(); Tolik.stepStart(); }
}
function longEnd(good) {
  if (off || dead || !busy || finishing) return;
  if (good) { req.ok++; Tolik.stepDone(); } else { req.bad++; Tolik.stepFail().catch(kill); }
}
const routes = new Map();                          // идущие работы: маршрут → сколько запросов
function track(url, p) {
  if (!/\/api\//.test(url) || /\/api\/(ping|bye|progress)\b/.test(url)) return;
  // работа = запрос сразу после нажатия кнопки или продолжение уже идущей работы; фоновые подгрузки не показываем
  if (!(busy || req.n || lastBtn && performance.now() - lastBtn.t < 1500)) return;
  req.n++;
  const route = (url.match(/\/api\/[^?#]*/) || [''])[0];
  routes.set(route, (routes.get(route) || 0) + 1);
  let lt = setTimeout(() => { lt = 0; try { longStart(); } catch (e) { kill(e); } }, 1200);
  const end = good => {
    try {
      req.n = Math.max(0, req.n - 1); routes.get(route) > 1 ? routes.set(route, routes.get(route) - 1) : routes.delete(route); if (!req.n) req.idleAt = performance.now();
      if (lt) { clearTimeout(lt); if (!good && !busy && !off && !dead) Tolik.oops(); }
      else longEnd(good);
    } catch (e) { kill(e); }
  };
  p.then(r => end(r.ok), () => end(false));
}
const origFetch = window.fetch;
window.fetch = function (u) {
  const p = origFetch.apply(this, arguments);      // запрос уходит как обычно; Толик только смотрит
  try { if (!dead) track(String(u && u.url || u), p); } catch (e) {}
  return p;
};
// ход работы — раз в секунду спрашивает у приложения, сколько шагов АБС сделано (только пока идёт работа)
let polling = false;
setInterval(() => {
  if (!busy || finishing || off || dead || polling || !routes.size) return;
  polling = true;
  origFetch('/api/progress', {method: 'POST', headers: {'Content-Type': 'application/json'}, body: '{}'}).then(r => r.json()).then(d => {
    // доля = больше из «шагов АБС» и «секунд» против середины прошлых прогонов; 100% — только когда пришёл ответ
    let f = 1, secs = 0, any = false;
    for (const j of d.jobs || []) if (routes.has(j.route)) {
      any = true; secs = Math.max(secs, Math.round(j.elapsed));
      const k = j.secs ? Math.max(j.expected ? j.done / j.expected : 0, j.elapsed / j.secs) : null;
      f = k === null || f === null ? null : Math.min(f, k);
    }
    if (any && busy && !finishing) Tolik.real(f === null ? null : Math.min(.99, f), secs);
  }).catch(() => {}).then(() => { polling = false; });
}, 1000);
// все запросы кончились и 1,5 с новых нет — дотягивает полосу до конца
setInterval(() => {
  try {
    if (!busy || finishing || off || dead || req.n || performance.now() - req.idleAt < 1500) return;
    finishing = true;
    Tolik.finish(req.ok, req.ok + req.bad).catch(kill).then(() => {
      busy = false; finishing = false;
      if (again && req.n) { again = false; longStart(); } again = false;
    });
  } catch (e) { kill(e); }
}, 500);
document.addEventListener('pointerover', e => {
  try { const b = e.target.closest && e.target.closest('button'); if (b && b.querySelector('b') && !b.closest('.tabs') && !off && !dead) Tolik.notice(b); } catch (x) {}
}, {passive: true});
// вкладки переключает showTab страницы — Толик только узнаёт об этом после неё
if (typeof window.showTab === 'function') {
  const origShowTab = window.showTab;
  window.showTab = function () {
    const r = origShowTab.apply(this, arguments);
    try { if (!off && !dead) Tolik.tabChanged(); } catch (e) { kill(e); }
    return r;
  };
}

// переключатель «Толик» справа в верхней строке (запоминается на этом компьютере)
const top = document.querySelector('.top');
if (top) {
  const sw = document.createElement('label');
  sw.className = 'tlk-sw'; sw.title = 'Толик — просто украшение, на отчёты не влияет. Снимите галочку, чтобы спрятать';
  sw.innerHTML = '<input type="checkbox"> Толик';
  const cb = sw.querySelector('input');
  let saved = false; try { saved = localStorage.getItem(OFF_KEY) === '1'; } catch (e) {}
  cb.checked = !saved;
  cb.addEventListener('change', () => { try { setOff(!cb.checked); } catch (e) { kill(e); } });
  top.appendChild(sw);
  if (saved) { off = true; layer.style.display = 'none'; } else { document.body.classList.add('tlk-on'); Tolik.appear(); }
} else { document.body.classList.add('tlk-on'); Tolik.appear(); }

} catch (e) { try { console.warn('Толик не запустился:', e); var l = document.getElementById('tlk_layer'); if (l) l.remove(); } catch (x) {} }
})();
"""
