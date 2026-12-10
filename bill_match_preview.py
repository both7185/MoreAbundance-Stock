"""
The page editor of 🔗 จับคู่บิล (step ⑤ Preview): every page of the PDF, one under the other, as it will print.

* Pictures can be dragged and resized on a page (the corners keep the shape), like Canva. Pictures that were paired
  (the automatic ones) can be moved and resized on their page but not removed.
* ＋ between the pages (and at the end) inserts an empty page. Pages added by hand can be removed (🗑).
* The tray on the left holds extra pictures (uploaded pictures and PDF pages, one picture per page) and the
  uploaded pictures that are in no PDF yet. Drag one onto a page, or onto a ＋ to get a new page with it, or click it
  and then click a page. Pictures placed by hand can be moved to another page or removed (✕ / Delete).
* ↶ undoes, ↺ จัดใหม่ puts a page's own pictures back where they were.

It is a Streamlit custom component (st.components.v2, no build step). Python sends the pages (bill_match.compose)
and the pictures' URLs; after every change the component sends the whole document back as the state value "doc":
{'out', 'ver', 'pages': [{'key', 'auto', 'items': [{'img', 'x', 'y', 'w', 'h'}]}]} (points from the top left).
"""
from __future__ import annotations

import streamlit as st

CSS = r"""
:host{--acc:var(--st-primary-color,#ff4b4b);--txt:var(--st-text-color,#31333f);
--soft:var(--st-secondary-background-color,#f0f2f6);--line:rgba(128,128,128,.35)}
*{box-sizing:border-box}
.bmp{display:flex;gap:18px;align-items:flex-start;font-family:var(--st-font,"Source Sans Pro",sans-serif);
color:var(--txt);font-size:14px;user-select:none;-webkit-user-select:none}
.tray{position:sticky;top:64px;flex:none;width:236px;max-height:calc(100vh - 84px);overflow-y:auto;overflow-x:hidden;
background:var(--soft);border-radius:10px;padding:10px}
.tray h4{margin:0 0 2px;font-size:15px}
.tray .hint{font-size:12px;opacity:.75;margin:0 0 8px;line-height:1.35}
.grp-h{font-weight:600;font-size:13px;margin:10px 0 6px}
.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}
.ti{position:relative;min-width:0;background:#fff;border:2px solid transparent;border-radius:6px;padding:3px;cursor:grab;
box-shadow:0 1px 2px rgba(0,0,0,.15)}
.ti:hover{border-color:var(--line)}
.ti.armed{border-color:var(--acc)}
.ti img{display:block;width:100%;height:92px;object-fit:contain;pointer-events:none}
.ti .cap{font-size:11px;line-height:1.2;color:#333;margin-top:2px;overflow:hidden;text-overflow:ellipsis;
white-space:nowrap}
.ti .used{position:absolute;top:4px;left:4px;background:#2e7d32;color:#fff;font-size:10px;border-radius:8px;
padding:0 5px}
.doc{flex:1;min-width:0;display:flex;flex-direction:column;align-items:center}
.bar{position:sticky;top:60px;z-index:5;display:flex;gap:8px;align-items:center;flex-wrap:wrap;justify-content:center;
background:var(--soft);border-radius:18px;padding:4px 10px;margin-bottom:6px}
.bar .info{font-size:13px;opacity:.85}
.bar .arm{font-size:13px;color:var(--acc);font-weight:600}
button{font:inherit;font-size:13px;color:var(--txt);background:transparent;border:1px solid var(--line);
border-radius:14px;padding:2px 10px;cursor:pointer}
button:hover{border-color:var(--acc);color:var(--acc)}
button:disabled{opacity:.4;cursor:default;border-color:var(--line);color:var(--txt)}
.gap{width:var(--sw);display:flex;align-items:center;gap:8px;height:34px}
.gap::before,.gap::after{content:"";flex:1;border-top:1px dashed var(--line)}
.gap button{border-style:dashed;font-size:12px;padding:1px 10px;opacity:.75}
.gap:hover button,.gap.over button{opacity:1;border-color:var(--acc);color:var(--acc)}
.gap.over{background:color-mix(in srgb,var(--acc) 12%,transparent);border-radius:8px}
.gap.last{height:44px}
.pg{width:var(--sw)}
.pg-h{display:flex;align-items:center;gap:8px;margin:0 0 4px;font-size:13px}
.pg-h .n{font-weight:700}
.pg-h .l{flex:1;opacity:.8;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pg-h button{font-size:12px;padding:0 8px}
.sheet{position:relative;width:var(--sw);aspect-ratio:var(--pw)/var(--ph);background:#fff;
box-shadow:0 1px 5px rgba(0,0,0,.3);touch-action:none}
.sheet.over{box-shadow:0 0 0 3px var(--acc)}
.sheet.armed{cursor:copy}
.sheet .empty{position:absolute;inset:10%;display:flex;align-items:center;justify-content:center;text-align:center;
border:2px dashed #ccc;border-radius:10px;color:#999;font-size:13px;padding:10px;pointer-events:none}
.it{position:absolute;cursor:move;touch-action:none}
.it img{display:block;width:100%;height:100%;pointer-events:none}
.it.framed{outline:1px solid #c8c8c8;outline-offset:-1px}
.it:hover{outline:1px solid var(--acc);outline-offset:0}
.it.sel{outline:2px solid var(--acc);outline-offset:0;z-index:2}
.it.drag{opacity:.85;pointer-events:none;z-index:9}
.h{position:absolute;width:14px;height:14px;background:#fff;border:2px solid var(--acc);border-radius:50%;display:none;
z-index:3}
.it.sel .h{display:block}
.h.tl{left:-8px;top:-8px;cursor:nwse-resize}.h.br{right:-8px;bottom:-8px;cursor:nwse-resize}
.h.tr{right:-8px;top:-8px;cursor:nesw-resize}.h.bl{left:-8px;bottom:-8px;cursor:nesw-resize}
.tools{position:absolute;top:6px;right:6px;display:none;gap:4px;z-index:4}
.it.sel .tools{display:flex}
.tools button,.tools span{background:rgba(255,255,255,.95);color:#333;border:1px solid #bbb;font-size:12px;
border-radius:12px;padding:1px 7px;white-space:nowrap}
.tools button:hover{color:var(--acc);border-color:var(--acc)}
@media (max-width:760px){.bmp{flex-direction:column}.tray{position:static;width:auto;max-height:260px}
.grid{grid-template-columns:repeat(4,minmax(0,1fr))}}
"""

JS = r"""
const APPS = new WeakMap();
let dragId = null;                         // the tray picture being dragged (HTML drag and drop)

export default function (component) {
  const { data, setStateValue, parentElement } = component;
  let app = APPS.get(parentElement);
  if (!app) { app = createApp(parentElement); APPS.set(parentElement, app); }
  app.send = setStateValue;
  app.update(data);
}

function createApp(root) {
  const S = { out: null, sig: null, ver: 0, pw: 595.5, ph: 842.25, pages: [], imgs: {}, tray: [], sel: null,
              armed: null, zoom: 1, hist: [], active: false };
  const app = { send: null };
  const el = document.createElement('div');
  el.className = 'bmp';
  root.appendChild(el);
  let nid = 0;
  const uid = (p) => p + Date.now().toString(36) + (nid++).toString(36);
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const r2 = (v) => Math.round(v * 100) / 100;
  const M = 18;                            // page margin (points), as the automatic layout
  const mk = (tag, cls, text) => { const n = document.createElement(tag); if (cls) n.className = cls;
    if (text !== undefined) n.textContent = text; return n; };
  const fitWH = (w, h, bw, bh) => { const s = Math.min(bw / w, bh / h); return [w * s, h * s]; };
  let docEl = null, trayEl = null, barEl = null;

  app.update = (d) => {
    if (S.out === d.out && S.sig === d.sig && d.ver <= S.ver) return;     // our own change coming back
    if (S.out !== d.out) S.hist = [];
    Object.assign(S, { out: d.out, sig: d.sig, ver: d.ver, pw: d.pw, ph: d.ph, imgs: d.imgs || {},
                       tray: d.tray || [], sel: null });
    S.pages = (d.pages || []).map((p) => ({ key: p.key, auto: !!p.auto, label: p.label || '',
      dflt: p.dflt || null, items: (p.items || []).map((i) => ({ ...i, k: uid('i') })) }));
    if (S.armed && !S.imgs[S.armed]) S.armed = null;
    render();
  };

  // ---------------------------------------------------------------- sending
  function commit() {
    S.ver += 1;
    const doc = { out: S.out, ver: S.ver, pages: S.pages.map((p) => ({ key: p.key, auto: p.auto,
      items: p.items.map((i) => ({ img: i.img, x: r2(i.x), y: r2(i.y), w: r2(i.w), h: r2(i.h) })) })) };
    if (app.send) app.send('doc', doc);
    refreshBar();
    refreshTray();
  }
  function snapshot() {
    S.hist.push(JSON.stringify(S.pages));
    if (S.hist.length > 60) S.hist.shift();
  }
  function undo() {
    if (!S.hist.length) return;
    S.pages = JSON.parse(S.hist.pop());
    S.sel = null;
    render();
    commit();
  }

  // ---------------------------------------------------------------- drawing
  function render() {
    el.innerHTML = '';
    el.style.setProperty('--pw', S.pw);
    el.style.setProperty('--ph', S.ph);
    el.style.setProperty('--sw', `min(100%, ${Math.round(430 * S.zoom)}px)`);
    trayEl = mk('div', 'tray');
    drawTray();
    docEl = mk('div', 'doc');
    barEl = mk('div', 'bar');
    docEl.appendChild(barEl);
    refreshBar();
    S.pages.forEach((p, i) => { docEl.appendChild(gapEl(i, false)); docEl.appendChild(pageEl(p, i)); });
    docEl.appendChild(gapEl(S.pages.length, true));
    el.append(trayEl, docEl);
  }

  function refreshBar() {
    if (!barEl) return;
    barEl.innerHTML = '';
    const u = mk('button', '', '↶ ย้อนกลับ');
    u.title = 'ย้อนสิ่งที่ทำล่าสุด (Ctrl+Z)';
    u.disabled = !S.hist.length;
    u.onclick = undo;
    const zm = mk('button', '', '−'); zm.title = 'ย่อหน้า';
    zm.onclick = () => { S.zoom = Math.max(0.6, r2(S.zoom - 0.2)); render(); };
    const zp = mk('button', '', '+'); zp.title = 'ขยายหน้า';
    zp.onclick = () => { S.zoom = Math.min(1.8, r2(S.zoom + 0.2)); render(); };
    barEl.append(u, zm, mk('span', 'info', `${Math.round(S.zoom * 100)}%`), zp,
                 mk('span', 'info', `${S.pages.length} หน้า`));
    if (S.armed) {
      barEl.appendChild(mk('span', 'arm', 'คลิกที่หน้าเพื่อวางรูปที่เลือก (Esc = ยกเลิก)'));
    }
  }

  function uses(id) {
    let n = 0;
    for (const p of S.pages) for (const i of p.items) if (i.img === id) n += 1;
    return n;
  }

  function drawTray() {
    trayEl.innerHTML = '';
    trayEl.appendChild(mk('h4', '', 'รูปสำหรับวางเอง'));
    trayEl.appendChild(mk('p', 'hint', 'ลากรูปไปวางบนหน้า หรือวางบนปุ่ม ＋ เพื่อได้หน้าใหม่ • หรือคลิกรูปแล้วคลิกที่หน้า'));
    let any = false;
    for (const g of S.tray) {
      if (!g.ids.length) continue;
      any = true;
      trayEl.appendChild(mk('div', 'grp-h', `${g.title} (${g.ids.length})`));
      const grid = mk('div', 'grid');
      for (const id of g.ids) {
        const im = S.imgs[id];
        if (!im) continue;
        const t = mk('div', 'ti' + (S.armed === id ? ' armed' : ''));
        t.dataset.id = id;
        t.draggable = true;
        t.title = im.n;
        const img = mk('img'); img.src = im.u; img.alt = ''; img.loading = 'lazy';
        t.append(img, mk('div', 'cap', im.n));
        const n = uses(id);
        if (n) t.appendChild(mk('span', 'used', n > 1 ? `ใช้แล้ว ${n}` : 'ใช้แล้ว'));
        t.addEventListener('dragstart', (e) => {
          dragId = id; e.dataTransfer.setData('text/plain', 'bm:' + id); e.dataTransfer.effectAllowed = 'copy';
        });
        t.addEventListener('dragend', () => { dragId = null; clearOver(); });
        t.addEventListener('click', () => { S.armed = S.armed === id ? null : id; refreshArmed(); });
        grid.appendChild(t);
      }
      trayEl.appendChild(grid);
    }
    if (!any) trayEl.appendChild(mk('p', 'hint', 'ยังไม่มีรูป — อัปรูปหรือ PDF ในช่อง "เพิ่มรูปหรือ PDF" ด้านบน'));
  }

  function refreshTray() {
    if (!trayEl) return;
    trayEl.querySelectorAll('.ti').forEach((t) => {
      const n = uses(t.dataset.id);
      let b = t.querySelector('.used');
      if (!n) { if (b) b.remove(); return; }
      if (!b) { b = mk('span', 'used'); t.appendChild(b); }
      b.textContent = n > 1 ? `ใช้แล้ว ${n}` : 'ใช้แล้ว';
    });
  }

  function refreshArmed() {
    trayEl.querySelectorAll('.ti').forEach((t) => t.classList.toggle('armed', t.dataset.id === S.armed));
    el.querySelectorAll('.sheet').forEach((s) => s.classList.toggle('armed', !!S.armed));
    el.querySelectorAll('.gap button').forEach((b) => {
      b.textContent = S.armed ? '＋ แทรกหน้าพร้อมรูปที่เลือก' : (b.dataset.last ? '＋ เพิ่มหน้าท้ายไฟล์' : '＋ แทรกหน้า');
    });
    refreshBar();
  }

  function clearOver() { el.querySelectorAll('.over').forEach((n) => n.classList.remove('over')); }

  function gapEl(at, last) {
    const g = mk('div', 'gap' + (last ? ' last' : ''));
    const b = mk('button', '', S.armed ? '＋ แทรกหน้าพร้อมรูปที่เลือก' : (last ? '＋ เพิ่มหน้าท้ายไฟล์' : '＋ แทรกหน้า'));
    if (last) b.dataset.last = '1';
    b.title = 'แทรกหน้าว่างตรงนี้ (ลากรูปมาวางที่ปุ่มนี้ = หน้าใหม่พร้อมรูป)';
    b.onclick = () => insertPage(at, S.armed);
    g.appendChild(b);
    g.addEventListener('dragover', (e) => { if (!dragId) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy';
      g.classList.add('over'); });
    g.addEventListener('dragleave', () => g.classList.remove('over'));
    g.addEventListener('drop', (e) => { e.preventDefault(); const id = dragId; dragId = null; clearOver();
      if (id) insertPage(at, id); });
    return g;
  }

  function pageEl(p, i) {
    const w = mk('div', 'pg');
    w.dataset.i = i;
    const h = mk('div', 'pg-h');
    h.append(mk('span', 'n', `หน้า ${i + 1}`), mk('span', 'l', p.auto ? p.label : 'หน้าที่เพิ่มเอง'));
    if (p.auto && p.dflt) {
      const b = mk('button', '', '↺ จัดใหม่');
      b.title = 'วางรูปที่จับคู่ไว้ของหน้านี้กลับที่เดิม (รูปที่เพิ่มเองยังอยู่)';
      b.onclick = () => resetPage(i);
      h.appendChild(b);
    }
    if (!p.auto) {
      const b = mk('button', '', '🗑 ลบหน้า');
      b.onclick = () => { snapshot(); S.pages.splice(i, 1); S.sel = null; render(); commit(); };
      h.appendChild(b);
    }
    const sh = mk('div', 'sheet' + (S.armed ? ' armed' : ''));
    sh.dataset.i = i;
    p.items.forEach((it, j) => sh.appendChild(itemEl(i, it, j)));
    if (!p.items.length) sh.appendChild(mk('div', 'empty', 'ลากรูปจากด้านซ้ายมาวางที่นี่'));
    sh.addEventListener('dragover', (e) => { if (!dragId) return; e.preventDefault(); e.dataTransfer.dropEffect = 'copy';
      sh.classList.add('over'); });
    sh.addEventListener('dragleave', (e) => { if (e.target === sh) sh.classList.remove('over'); });
    sh.addEventListener('drop', (e) => { e.preventDefault(); const id = dragId; dragId = null; clearOver();
      if (id) placeAt(id, +sh.dataset.i, e.clientX, e.clientY); });
    sh.addEventListener('pointerdown', (e) => {
      if (e.target !== sh && !e.target.classList.contains('empty')) return;
      if (S.armed) { placeAt(S.armed, +sh.dataset.i, e.clientX, e.clientY); S.armed = null; refreshArmed(); return; }
      select(null);
    });
    w.append(h, sh);
    return w;
  }

  function renderPage(i) {
    const old = docEl.querySelector(`.pg[data-i="${i}"]`);
    if (old) old.replaceWith(pageEl(S.pages[i], i));
  }

  function pos(n, it) {
    n.style.left = (it.x / S.pw * 100) + '%';
    n.style.top = (it.y / S.ph * 100) + '%';
    n.style.width = (it.w / S.pw * 100) + '%';
    n.style.height = (it.h / S.ph * 100) + '%';
  }

  function itemEl(i, it, j) {
    const n = mk('div', 'it' + (it.fixed ? ' fixed' : '') + (it.frame ? ' framed' : '') + (S.sel === it.k ? ' sel' : ''));
    n.dataset.k = it.k;
    pos(n, it);
    const img = mk('img');
    img.src = (S.imgs[it.img] || {}).u || '';
    img.alt = '';
    img.draggable = false;
    n.appendChild(img);
    for (const c of ['tl', 'tr', 'bl', 'br']) {
      const h = mk('div', 'h ' + c);
      h.addEventListener('pointerdown', (e) => startResize(e, i, it, c));
      n.appendChild(h);
    }
    const tools = mk('div', 'tools');
    const f = mk('button', '', '⤢ เต็มหน้า');
    f.title = 'ขยายให้เต็มหน้า';
    f.addEventListener('pointerdown', (e) => e.stopPropagation());
    f.onclick = (e) => { e.stopPropagation(); fitItem(i, it); };
    tools.appendChild(f);
    if (it.fixed) {
      const l = mk('span', '', '🔒 จับคู่แล้ว');
      l.title = 'รูปที่จับคู่ไว้ ย้ายและย่อขยายได้ในหน้านี้ แต่ลบไม่ได้';
      tools.appendChild(l);
    } else {
      const x = mk('button', '', '✕ เอาออก');
      x.addEventListener('pointerdown', (e) => e.stopPropagation());
      x.onclick = (e) => { e.stopPropagation(); removeItem(i, it); };
      tools.appendChild(x);
    }
    n.appendChild(tools);
    n.addEventListener('pointerdown', (e) => startMove(e, i, it));
    return n;
  }

  function select(k) {
    S.sel = k;
    el.querySelectorAll('.it').forEach((n) => n.classList.toggle('sel', n.dataset.k === k));
  }

  // ---------------------------------------------------------------- editing
  function placeAt(id, i, cx, cy) {
    const im = S.imgs[id];
    const sh = docEl.querySelector(`.sheet[data-i="${i}"]`);
    if (!im || !sh) return;
    const r = sh.getBoundingClientRect(), k = S.pw / r.width;
    let w, h, x, y;
    if (!S.pages[i].items.length) {           // an empty page: the picture fills it (inside the margins)
      [w, h] = fitWH(im.w, im.h, S.pw - 2 * M, S.ph - 2 * M);
      x = (S.pw - w) / 2; y = (S.ph - h) / 2;
    } else {                                  // half the page, where it was dropped
      [w, h] = fitWH(im.w, im.h, S.pw * 0.5, S.ph * 0.5);
      x = clamp((cx - r.left) * k - w / 2, 0, S.pw - w); y = clamp((cy - r.top) * k - h / 2, 0, S.ph - h);
    }
    snapshot();
    const it = { k: uid('i'), img: id, x, y, w, h, fixed: false, frame: !!im.f };
    S.pages[i].items.push(it);
    S.sel = it.k;
    renderPage(i);
    commit();
  }

  function insertPage(at, id) {
    snapshot();
    const p = { key: uid('m'), auto: false, label: '', items: [] };
    const im = id ? S.imgs[id] : null;
    if (im) {
      const [w, h] = fitWH(im.w, im.h, S.pw - 2 * M, S.ph - 2 * M);
      p.items.push({ k: uid('i'), img: id, x: (S.pw - w) / 2, y: (S.ph - h) / 2, w, h, fixed: false, frame: !!im.f });
    }
    S.pages.splice(at, 0, p);
    S.armed = null;
    S.sel = null;
    render();
    commit();
  }

  function removeItem(i, it) {
    if (it.fixed) return;
    const p = S.pages[i], j = p.items.indexOf(it);
    if (j < 0) return;
    snapshot();
    p.items.splice(j, 1);
    S.sel = null;
    renderPage(i);
    commit();
  }

  function fitItem(i, it) {
    snapshot();
    const [w, h] = fitWH(it.w, it.h, S.pw - 2 * M, S.ph - 2 * M);
    Object.assign(it, { w, h, x: (S.pw - w) / 2, y: (S.ph - h) / 2 });
    renderPage(i);
    commit();
  }

  function resetPage(i) {
    const p = S.pages[i];
    if (!p.dflt) return;
    snapshot();
    const own = new Set(p.dflt.map((d) => d.img));
    const mine = p.items.filter((it) => !(it.fixed && own.has(it.img)));
    p.items = p.dflt.map((d) => ({ ...d, k: uid('i') })).concat(mine);
    S.sel = null;
    renderPage(i);
    commit();
  }

  // the scrolling box around the app (Streamlit scrolls its main area, not the window)
  let scroller = null;
  function findScroller() {
    let n = root.host || root.parentNode;
    while (n && n !== document) {
      if (n instanceof Element) {
        const o = getComputedStyle(n).overflowY;
        if ((o === 'auto' || o === 'scroll') && n.scrollHeight > n.clientHeight) return n;
      }
      n = n.parentNode || n.host;
    }
    return document.scrollingElement;
  }
  let edge = null;
  function edgeScroll(ev, again) {
    if (!scroller) scroller = findScroller();
    const v = ev.clientY < 90 ? -1 : (ev.clientY > window.innerHeight - 50 ? 1 : 0);
    if (!v) { stopEdge(); return; }
    if (edge) { edge.ev = ev; return; }
    edge = { ev, raf: 0 };
    const step = () => {
      if (!edge) return;
      const dir = edge.ev.clientY < 90 ? -1 : (edge.ev.clientY > window.innerHeight - 50 ? 1 : 0);
      if (!dir) { stopEdge(); return; }
      scroller.scrollTop += dir * 16;
      again(edge.ev);
      edge.raf = requestAnimationFrame(step);
    };
    edge.raf = requestAnimationFrame(step);
  }
  function stopEdge() { if (edge) cancelAnimationFrame(edge.raf); edge = null; }

  function sheetAt(x, y) {
    const src = root.elementsFromPoint ? root : document;
    for (const n of src.elementsFromPoint(x, y)) {
      const s = n.closest && n.closest('.sheet');
      if (s && el.contains(s)) return +s.dataset.i;
    }
    return null;
  }

  function startMove(e, i, it) {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    S.active = true;
    if (S.armed) {                       // a tray picture is waiting to be placed: put it here
      placeAt(S.armed, i, e.clientX, e.clientY);
      S.armed = null;
      refreshArmed();
      return;
    }
    select(it.k);
    const node = e.currentTarget, sh = node.parentElement;
    const r0 = sh.getBoundingClientRect(), k = S.pw / r0.width;
    const gx = (e.clientX - r0.left) * k - it.x, gy = (e.clientY - r0.top) * k - it.y;
    const sx = e.clientX, sy = e.clientY, free = !it.fixed;
    let moved = false;
    const place = (ev) => {
      const r = sh.getBoundingClientRect();
      let nx = (ev.clientX - r.left) * k - gx, ny = (ev.clientY - r.top) * k - gy;
      if (!free) { nx = clamp(nx, 0, S.pw - it.w); ny = clamp(ny, 0, S.ph - it.h); }
      node.style.left = (nx / S.pw * 100) + '%';
      node.style.top = (ny / S.ph * 100) + '%';
    };
    const mv = (ev) => {
      if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 4) return;
      if (!moved) { moved = true; snapshot(); node.classList.add('drag'); }
      place(ev);
      edgeScroll(ev, place);
    };
    const up = (ev) => {
      window.removeEventListener('pointermove', mv);
      window.removeEventListener('pointerup', up);
      window.removeEventListener('pointercancel', up);
      stopEdge();
      node.classList.remove('drag');
      if (!moved) return;
      let ti = i;
      if (free) { const t = sheetAt(ev.clientX, ev.clientY); if (t !== null) ti = t; }
      const r = docEl.querySelector(`.sheet[data-i="${ti}"]`).getBoundingClientRect();
      it.x = clamp((ev.clientX - r.left) * k - gx, 0, S.pw - it.w);
      it.y = clamp((ev.clientY - r.top) * k - gy, 0, S.ph - it.h);
      if (ti !== i) {
        const src = S.pages[i].items;
        src.splice(src.indexOf(it), 1);
        S.pages[ti].items.push(it);
        renderPage(i);
      }
      renderPage(ti);
      commit();
    };
    window.addEventListener('pointermove', mv);
    window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel', up);
  }

  function startResize(e, i, it, c) {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    S.active = true;
    select(it.k);
    const node = e.currentTarget.parentElement, sh = node.parentElement;
    const ratio = it.w / it.h, R = c.includes('r') ? 1 : -1, B = c.includes('b') ? 1 : -1;
    const ax = R > 0 ? it.x : it.x + it.w, ay = B > 0 ? it.y : it.y + it.h;
    const before = JSON.stringify(S.pages);
    let changed = false;
    const mv = (ev) => {
      const r = sh.getBoundingClientRect(), k = S.pw / r.width;
      const px = (ev.clientX - r.left) * k, py = (ev.clientY - r.top) * k;
      let w = Math.max((px - ax) * R, (py - ay) * B * ratio, 16);
      w = Math.min(w, R > 0 ? S.pw - ax : ax, (B > 0 ? S.ph - ay : ay) * ratio);
      const h = w / ratio;
      Object.assign(it, { w, h, x: R > 0 ? ax : ax - w, y: B > 0 ? ay : ay - h });
      changed = true;
      pos(node, it);
    };
    const up = () => {
      window.removeEventListener('pointermove', mv);
      window.removeEventListener('pointerup', up);
      window.removeEventListener('pointercancel', up);
      if (!changed) return;
      S.hist.push(before);
      commit();
    };
    window.addEventListener('pointermove', mv);
    window.addEventListener('pointerup', up);
    window.addEventListener('pointercancel', up);
  }

  // ---------------------------------------------------------------- keys
  window.addEventListener('pointerdown', (e) => {
    if (!el.isConnected) return;
    S.active = e.composedPath().includes(el);
    if (!S.active && S.sel) select(null);
  }, true);
  let nudge = null;
  window.addEventListener('keydown', (e) => {
    if (!el.isConnected || !S.active) return;
    const t = e.composedPath()[0];
    if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.isContentEditable)) return;
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z') { e.preventDefault(); undo(); return; }
    if (e.key === 'Escape') { S.armed = null; refreshArmed(); select(null); return; }
    let found = null;
    S.pages.forEach((p, i) => p.items.forEach((it) => { if (it.k === S.sel) found = [i, it]; }));
    if (!found) return;
    const [i, it] = found;
    if (e.key === 'Delete' || e.key === 'Backspace') { e.preventDefault(); removeItem(i, it); return; }
    const d = { ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] }[e.key];
    if (!d) return;
    e.preventDefault();
    if (!nudge) snapshot();
    const s = e.shiftKey ? 10 : 1;
    it.x = clamp(it.x + d[0] * s, 0, S.pw - it.w);
    it.y = clamp(it.y + d[1] * s, 0, S.ph - it.h);
    const n = el.querySelector(`.it[data-k="${it.k}"]`);
    if (n) pos(n, it);
    clearTimeout(nudge);
    nudge = setTimeout(() => { nudge = null; commit(); }, 500);
  });

  return app;
}
"""

_component = None


def editor(data: dict, key: str, on_change) -> None:
    """Show the page editor. data: {'out', 'sig', 'ver', 'pw', 'ph', 'pages', 'imgs', 'tray'}."""
    global _component
    if _component is None:
        _component = st.components.v2.component("bill_match_preview", css=CSS, js=JS)
    _component(data=data, key=key, on_doc_change=on_change, height="content")
