'use strict';
/* =========================================================
   예배 슬라이드 — PPTX 편집 · 이중 화면 송출 웹앱
   모델 단위: EMU (1pt = 12700 EMU). 화면 글자 크기는 cqw(슬라이드 폭 기준)로 그려
   썸네일 / 편집창 / TV 송출창 어디서나 같은 모양이 나옵니다.
   ========================================================= */

/* ---------- 유틸 ---------- */
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => [...r.querySelectorAll(s)];
const uid = () => Math.random().toString(36).slice(2, 9);
const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
const EMU_PT = 12700;
function el(tag, cls, html) { const e = document.createElement(tag); if (cls) e.className = cls; if (html != null) e.innerHTML = html; return e; }
function toast(msg, ms = 2600) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(toast._t); toast._t = setTimeout(() => t.classList.remove('show'), ms);
}
const hexLum = h => { const n = parseInt(h, 16); return (0.299 * ((n >> 16) & 255) + 0.587 * ((n >> 8) & 255) + 0.114 * (n & 255)) / 255; };
const SERIF = /바탕|명조|궁서|Times|Batang|Myungjo|Georgia|Serif/i;
const FONTS = ['맑은 고딕', '나눔고딕', '나눔바른고딕', '나눔명조', '굴림', '돋움', '바탕', '궁서', 'HY견고딕', 'Arial', 'Times New Roman'];
const SWATCH = ['FFFFFF', '000000', 'FFE066', '7DD3FC', 'FCA5A5', '86EFAC', 'FDBA74', 'C4B5FD'];
const BG_SWATCH = ['000000', '0B1220', '1E3A5F', '3B0D0D', '14341F', 'FFFFFF', 'F5EFE0', '4A3B2A'];
function fontCss(f) {
  f = (f || '맑은 고딕').replace(/["\\]/g, '');
  const fb = SERIF.test(f) ? '"Noto Serif KR","Batang",serif' : '"Malgun Gothic","Noto Sans KR","Apple SD Gothic Neo",sans-serif';
  return `"${f}",${fb}`;
}

/* ---------- 상태 ---------- */
const S = {
  W: 12192000, H: 6858000,          // 슬라이드 크기(EMU) 16:9
  slides: [], images: {},            // images: id -> dataURL
  cur: 0, sel: null,
  mode: 'edit', live: 0, blank: false,
  name: '새 예배.pptx', dirty: false, imported: false
};
const IMG = S.images;
const isOutput = location.hash === '#output';

const curSlide = () => S.slides[S.cur];
const findShape = id => { for (const s of S.slides) { const f = s.shapes.find(x => x.id === id); if (f) return f; } return null; };
const curShape = () => { const s = curSlide(); return (s && S.sel) ? s.shapes.find(x => x.id === S.sel) || null : null; };

function mkRun(t, sz, c, b, i, f) { return { t, sz, c: c || 'FFFFFF', b: !!b, i: !!i, f: f || '맑은 고딕' }; }
function mkSlide(bg) { return { id: uid(), bg: bg ? { color: bg.color, img: bg.img || null } : { color: '000000', img: null }, shapes: [] }; }
function defTextColor(slide) { return slide.bg.img ? 'FFFFFF' : (hexLum(slide.bg.color) > 0.6 ? '000000' : 'FFFFFF'); }
function mkText(slide, o = {}) {
  const sz = o.sz || Math.round(44 * S.W / 12192000);
  return {
    id: uid(), type: 'text',
    x: o.x ?? S.W * 0.1, y: o.y ?? S.H * 0.35, w: o.w ?? S.W * 0.8, h: o.h ?? S.H * 0.3, rot: 0,
    fill: null, fa: 1, va: o.va || 'm', sh: !!o.sh, lock: false,
    paras: o.paras || [{ align: o.align || 'center', lh: 1, sz, runs: [mkRun(o.text ?? '내용을 입력하세요', sz, o.color || defTextColor(slide), o.b, false, o.font)] }]
  };
}

/* ---------- 히스토리 ---------- */
const hist = { undo: [], redo: [] };
let lastSnap = '';
const snapNow = () => JSON.stringify({ W: S.W, H: S.H, slides: S.slides });
function resetHist() { hist.undo = []; hist.redo = []; lastSnap = snapNow(); }
function commit() {
  const n = snapNow(); if (n === lastSnap) return false;
  hist.undo.push(lastSnap); if (hist.undo.length > 150) hist.undo.shift();
  hist.redo = []; lastSnap = n; changed(); return true;
}
function restore(str) {
  const o = JSON.parse(str); S.W = o.W; S.H = o.H; S.slides = o.slides;
  S.cur = clamp(S.cur, 0, S.slides.length - 1); S.live = clamp(S.live, 0, S.slides.length - 1);
  if (!curShape()) S.sel = null;
  fullRender(); changed();
}
function undo() { finishEdit(); if (!hist.undo.length) return; hist.redo.push(lastSnap); lastSnap = hist.undo.pop(); restore(lastSnap); }
function redo() { finishEdit(); if (!hist.redo.length) return; hist.undo.push(lastSnap); lastSnap = hist.redo.pop(); restore(lastSnap); }

/* ---------- 슬라이드 그리기 ---------- */
const cqw = pt => (pt * EMU_PT / S.W * 100).toFixed(4) + 'cqw';
const pctX = v => (v / S.W * 100).toFixed(4) + '%';
const pctY = v => (v / S.H * 100).toFixed(4) + '%';

function renderSlide(host, slide) {
  host.innerHTML = '';
  host.style.aspectRatio = S.W + ' / ' + S.H;
  const sl = el('div', 'slide');
  sl.style.backgroundColor = '#' + slide.bg.color;
  if (slide.bg.img && IMG[slide.bg.img]) sl.style.backgroundImage = `url("${IMG[slide.bg.img]}")`;
  slide.shapes.forEach(sh => sl.appendChild(renderShape(sh)));
  host.appendChild(sl);
}
function setGeom(e, sh) {
  e.style.left = pctX(sh.x); e.style.top = pctY(sh.y); e.style.width = pctX(sh.w); e.style.height = pctY(sh.h);
  e.style.transform = sh.rot ? `rotate(${sh.rot}deg)` : '';
}
function renderShape(sh) {
  const d = el('div', 'shape'); d.dataset.id = sh.id; setGeom(d, sh);
  if (sh.lock) d.classList.add('locked');
  if (sh.fill) {
    const n = parseInt(sh.fill, 16);
    d.style.background = sh.fa != null && sh.fa < 1 ? `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${sh.fa})` : '#' + sh.fill;
  }
  if (sh.geom === 'ellipse') d.classList.add('ell');
  if (sh.geom === 'round') d.classList.add('rr');
  if (sh.type === 'image') {
    const im = new Image(); im.src = IMG[sh.img] || ''; im.draggable = false; d.appendChild(im);
  } else if (sh.type === 'text') {
    d.classList.add('t');
    d.style.justifyContent = { t: 'flex-start', m: 'center', b: 'flex-end' }[sh.va || 't'];
    if (sh.sh) d.classList.add('sh');
    sh.paras.forEach(p => d.appendChild(renderPara(p)));
  }
  return d;
}
function renderPara(p) {
  const pe = el('div', 'p');
  pe.style.textAlign = p.align || 'left';
  pe.style.lineHeight = (1.2 * (p.lh || 1)).toFixed(3);
  const first = p.runs[0];
  pe.style.fontSize = cqw((first && first.sz) || p.sz || 18);
  p.runs.forEach(r => {
    if (r.t === '') return;
    const s = document.createElement('span'); s.textContent = r.t;
    s.style.fontSize = cqw(r.sz); s.style.color = '#' + r.c;
    s.style.fontWeight = r.b ? '700' : '400'; s.style.fontStyle = r.i ? 'italic' : 'normal';
    s.style.fontFamily = fontCss(r.f);
    pe.appendChild(s);
  });
  if (!pe.childNodes.length) pe.appendChild(document.createElement('br'));
  return pe;
}

/* ---------- 변경 알림 / 자동저장 ---------- */
let saveTimer = 0, syncTimer = 0;
function changed() {
  S.dirty = true; updateTitle();
  clearTimeout(saveTimer); saveTimer = setTimeout(autosave, 1500);
  clearTimeout(syncTimer); syncTimer = setTimeout(() => sendDeck(false), 200);
  refreshThumb(S.cur); renderLayers();
  if (S.mode === 'live') renderLive();
  $('#bUndo').disabled = !hist.undo.length; $('#bRedo').disabled = !hist.redo.length;
}
function updateTitle() {
  $('#fname').textContent = (S.dirty ? '● ' : '') + S.name;
  document.title = (S.dirty ? '● ' : '') + S.name + ' — 예배 슬라이드';
}

/* ---------- IndexedDB 자동저장 ---------- */
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('worship-pptx', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('kv');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function idbSet(k, v) { try { const db = await idb(); await new Promise((res, rej) => { const t = db.transaction('kv', 'readwrite'); t.objectStore('kv').put(v, k); t.oncomplete = res; t.onerror = rej; }); } catch (e) { } }
async function idbGet(k) { try { const db = await idb(); return await new Promise((res, rej) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = rej; }); } catch (e) { return null; } }
function usedImages() {
  const u = {}; S.slides.forEach(s => { if (s.bg.img) u[s.bg.img] = IMG[s.bg.img]; s.shapes.forEach(h => { if (h.img) u[h.img] = IMG[h.img]; }); });
  return u;
}
function autosave() {
  idbSet('autosave', { W: S.W, H: S.H, slides: S.slides, images: usedImages(), name: S.name, cur: S.cur, imported: S.imported, t: Date.now() });
}
function loadState(o) {
  S.W = o.W; S.H = o.H; S.slides = o.slides;
  Object.keys(IMG).forEach(k => delete IMG[k]); Object.assign(IMG, o.images || {});
  S.name = o.name || '새 예배.pptx'; S.cur = clamp(o.cur || 0, 0, S.slides.length - 1); S.live = S.cur;
  S.sel = null; S.blank = false; S.imported = !!o.imported;
  resetHist(); S.dirty = false;
}

/* ---------- 렌더링 총괄 ---------- */
function fullRender() { renderThumbs(); renderEditor(); renderProps(); renderLayers(); renderLive(); updateTitle(); }
function fitStage() {
  const w = $('#stageWrap'); if (!w) return;
  const aw = w.clientWidth - 40, ah = w.clientHeight - 40; if (aw <= 0 || ah <= 0) return;
  const px = Math.max(100, Math.min(aw, ah * S.W / S.H));
  $('#stageMain').style.width = px + 'px';
}
function renderEditor() {
  const st = $('#stageMain'); fitStage();
  const sd = curSlide(); if (!sd) return;
  renderSlide(st, sd);
  st.appendChild(el('div', 'ui'));
  renderUI();
}
function renderUI() {
  const ui = $('#stageMain .ui'); if (!ui) return; ui.innerHTML = '';
  const sh = curShape(); if (!sh) return;
  const b = el('div', 'selbox' + (editingEl ? ' off' : '')); setGeom(b, sh);
  ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w'].forEach(h => { const d = el('div', 'hd ' + h); d.dataset.h = h; b.appendChild(d); });
  ui.appendChild(b);
}
function refreshThumb(i) {
  const li = $(`#thumbs .th[data-i="${i}"] .stage`); if (li && S.slides[i]) renderSlide(li, S.slides[i]);
}
function renderThumbs() {
  const box = $('#thumbs'); const keep = box.scrollTop; box.innerHTML = '';
  S.slides.forEach((sd, i) => {
    const li = el('div', 'th'); li.dataset.i = i; li.draggable = true;
    li.innerHTML = `<span class="no">${i + 1}</span><div class="stage"></div>`;
    if (sd.hide) { li.classList.add('hide'); li.insertAdjacentHTML('beforeend', '<span class="hb">숨김</span>'); }
    renderSlide(li.firstElementChild.nextElementSibling, sd);
    if (S.mode === 'live') { if (i === S.live) li.classList.add('live'); } else if (i === S.cur) li.classList.add('sel');
    li.onclick = () => onThumb(i);
    li.ondragstart = e => { e.dataTransfer.setData('text/plain', String(i)); e.dataTransfer.effectAllowed = 'move'; };
    li.ondragover = e => { e.preventDefault(); li.classList.add('over'); };
    li.ondragleave = () => li.classList.remove('over');
    li.ondrop = e => { e.preventDefault(); li.classList.remove('over'); const f = +e.dataTransfer.getData('text/plain'); if (!isNaN(f)) moveSlide(f, i); };
    box.appendChild(li);
  });
  box.scrollTop = keep;
}
function markThumbs() {
  $$('#thumbs .th').forEach(li => {
    const i = +li.dataset.i; li.classList.remove('sel', 'live');
    if (S.mode === 'live') { if (i === S.live) li.classList.add('live'); } else if (i === S.cur) li.classList.add('sel');
  });
  const t = $(`#thumbs .th[data-i="${S.mode === 'live' ? S.live : S.cur}"]`); if (t) t.scrollIntoView({ block: 'nearest' });
}
function onThumb(i) {
  if (S.mode === 'live') { goLive(i); return; }
  finishEdit(); S.cur = i; S.sel = null; markThumbs(); renderEditor(); renderProps(); renderLayers();
}

/* ---------- 슬라이드 조작 ---------- */
function addSlide(dup) {
  finishEdit();
  const base = curSlide(); let ns;
  if (dup) ns = JSON.parse(JSON.stringify(base)), ns.id = uid(), ns.shapes.forEach(s => s.id = uid());
  else ns = mkSlide(base ? base.bg : null);
  S.slides.splice(S.cur + 1, 0, ns); S.cur++; S.sel = null;
  commit(); fullRender();
}
function delSlide() {
  finishEdit();
  if (S.slides.length <= 1) { S.slides[0] = mkSlide(S.slides[0].bg); } else { S.slides.splice(S.cur, 1); S.cur = Math.min(S.cur, S.slides.length - 1); }
  S.sel = null; commit(); fullRender();
}
function moveSlide(from, to) {
  if (from === to || from < 0 || to < 0 || from >= S.slides.length || to >= S.slides.length) return;
  finishEdit();
  const [m] = S.slides.splice(from, 1); S.slides.splice(to, 0, m);
  if (S.mode === 'live') { S.live = to; } else S.cur = to;
  commit(); fullRender();
}

/* ---------- 개체 추가 ---------- */
function addText() {
  finishEdit(); const sd = curSlide();
  const sh = mkText(sd, { sh: !!sd.bg.img });
  sd.shapes.push(sh); S.sel = sh.id; commit(); renderEditor(); renderProps(); renderLayers();
  startEdit(sh, true);
}
function addRect() {
  finishEdit(); const sd = curSlide();
  const sh = { id: uid(), type: 'rect', x: S.W * 0.1, y: S.H * 0.6, w: S.W * 0.8, h: S.H * 0.3, rot: 0, fill: '000000', fa: 0.55, geom: 'rect', lock: false };
  sd.shapes.push(sh); S.sel = sh.id; commit(); renderEditor(); renderProps();
}
function loadImg(src) { return new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; }); }
async function fileToImage(file) {
  const raw = await new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(r.result); r.onerror = rej; r.readAsDataURL(file); });
  const im = await loadImg(raw);
  const mx = Math.max(im.naturalWidth, im.naturalHeight);
  const okType = /^data:image\/(png|jpeg|gif);/.test(raw);
  if (okType && mx <= 2400) return { url: raw, w: im.naturalWidth, h: im.naturalHeight };
  const k = Math.min(1, 2400 / mx), w = Math.round(im.naturalWidth * k), h = Math.round(im.naturalHeight * k);
  const c = document.createElement('canvas'); c.width = w; c.height = h; c.getContext('2d').drawImage(im, 0, 0, w, h);
  const png = /^data:image\/(png|svg|webp|gif)/.test(raw);
  return { url: png ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', 0.9), w, h };
}
async function addImageFile(file, asBg) {
  try {
    finishEdit();
    const r = await fileToImage(file); const id = uid(); IMG[id] = r.url; const sd = curSlide();
    if (asBg) { sd.bg.img = id; commit(); fullRender(); return; }
    const sc = Math.min(S.W * 0.8 / r.w, S.H * 0.8 / r.h), w = r.w * sc, h = r.h * sc;
    const sh = { id: uid(), type: 'image', x: (S.W - w) / 2, y: (S.H - h) / 2, w, h, rot: 0, img: id, lock: false };
    sd.shapes.push(sh); S.sel = sh.id; commit(); renderEditor(); renderProps();
  } catch (e) { toast('그림을 불러오지 못했습니다'); }
}
let imgAsBg = false;
function pickImage(asBg) { imgAsBg = asBg; const f = $('#fileImg'); f.value = ''; f.click(); }

/* ---------- 개체 조작 ---------- */
function select(id) { S.sel = id; renderUI(); renderProps(); renderLayers(); }
function mut(fn, rerender = true) {
  const sh = curShape(); if (!sh) return; fn(sh); commit(); if (rerender) { renderEditor(); renderProps(); }
}
function delShape() { const sd = curSlide(); const sh = curShape(); if (!sh) return; finishEdit(); sd.shapes = sd.shapes.filter(x => x.id !== sh.id); S.sel = null; commit(); renderEditor(); renderProps(); }
function dupShape() { const sd = curSlide(); const sh = curShape(); if (!sh) return; finishEdit(); const n = JSON.parse(JSON.stringify(sh)); n.id = uid(); n.x += S.W * 0.02; n.y += S.H * 0.03; n.lock = false; sd.shapes.push(n); S.sel = n.id; commit(); renderEditor(); renderProps(); }
function zOrder(front) { const sd = curSlide(); const sh = curShape(); if (!sh) return; sd.shapes = sd.shapes.filter(x => x !== sh); front ? sd.shapes.push(sh) : sd.shapes.unshift(sh); commit(); renderEditor(); renderProps(); }
function fitShape() { mut(sh => { sh.x = 0; sh.y = 0; sh.w = S.W; sh.h = S.H; sh.rot = 0; sh.lock = sh.type === 'image'; }); }
let clip = null;

/* ---------- 마우스: 이동 / 크기 ---------- */
function stageRect() { return $('#stageMain').getBoundingClientRect(); }
function geomUpdate(sh) {
  const d = $(`#stageMain .shape[data-id="${sh.id}"]`); if (d) setGeom(d, sh);
  const b = $('#stageMain .selbox'); if (b) setGeom(b, sh);
}
function guides(v, h) {
  const ui = $('#stageMain .ui'); if (!ui) return;
  $$('.guide', ui).forEach(g => g.remove());
  if (v) ui.appendChild(el('div', 'guide v')); if (h) ui.appendChild(el('div', 'guide h'));
}
function startMove(e, sh) {
  const r = stageRect(), k = S.W / r.width, sx = e.clientX, sy = e.clientY, ox = sh.x, oy = sh.y; let moved = false;
  const mv = ev => {
    if (!moved && Math.hypot(ev.clientX - sx, ev.clientY - sy) < 3) return; moved = true;
    let nx = ox + (ev.clientX - sx) * k, ny = oy + (ev.clientY - sy) * k, gv = false, gh = false;
    if (!ev.altKey) {
      const T = S.W * 0.007;
      if (Math.abs(nx + sh.w / 2 - S.W / 2) < T) { nx = S.W / 2 - sh.w / 2; gv = true; }
      if (Math.abs(ny + sh.h / 2 - S.H / 2) < T) { ny = S.H / 2 - sh.h / 2; gh = true; }
    }
    sh.x = nx; sh.y = ny; geomUpdate(sh); guides(gv, gh);
  };
  const up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); guides(false, false); if (moved) { commit(); renderProps(); } };
  addEventListener('pointermove', mv); addEventListener('pointerup', up);
}
function startResize(e, hnd) {
  const sh = curShape(); if (!sh) return;
  const r = stageRect(), k = S.W / r.width, sx = e.clientX, sy = e.clientY;
  const o = { x: sh.x, y: sh.y, w: sh.w, h: sh.h }; const ratio = o.w / o.h; const keep = sh.type === 'image' && hnd.length === 2;
  const min = S.W * 0.02;
  const mv = ev => {
    const dx = (ev.clientX - sx) * k, dy = (ev.clientY - sy) * k;
    let { x, y, w, h } = o;
    if (hnd.includes('e')) w = o.w + dx; if (hnd.includes('w')) { w = o.w - dx; x = o.x + dx; }
    if (hnd.includes('s')) h = o.h + dy; if (hnd.includes('n')) { h = o.h - dy; y = o.y + dy; }
    if (keep) { h = w / ratio; if (hnd.includes('n')) y = o.y + o.h - h; }
    if (w < min) { if (hnd.includes('w')) x = o.x + o.w - min; w = min; }
    if (h < min) { if (hnd.includes('n')) y = o.y + o.h - min; h = min; }
    sh.x = x; sh.y = y; sh.w = w; sh.h = h; geomUpdate(sh);
  };
  const up = () => { removeEventListener('pointermove', mv); removeEventListener('pointerup', up); commit(); renderProps(); };
  addEventListener('pointermove', mv); addEventListener('pointerup', up);
}

/* ---------- 글 편집 (contenteditable) ---------- */
let editingEl = null, editingId = null, savedRange = null;
function startEdit(sh, selectAll) {
  finishEdit();
  const d = $(`#stageMain .shape[data-id="${sh.id}"]`); if (!d || sh.type !== 'text') return;
  S.sel = sh.id; editingId = sh.id; editingEl = d;
  d.contentEditable = 'true'; d.classList.add('editing');
  const sb = $('#stageMain .selbox'); if (sb) sb.classList.add('off');
  d.addEventListener('focusout', onEditOut); d.addEventListener('keydown', onEditKey); d.addEventListener('paste', onEditPaste);
  d.focus();
  try { document.execCommand('defaultParagraphSeparator', false, 'div'); } catch (e) { }
  const r = document.createRange(); r.selectNodeContents(d); if (!selectAll) r.collapse(false);
  const s = getSelection(); s.removeAllRanges(); s.addRange(r); savedRange = r.cloneRange();
  renderProps();
}
function onEditOut(e) {
  const rt = e.relatedTarget;
  if (rt && rt.closest && rt.closest('#props,#etools')) return;
  finishEdit();
}
function onEditKey(e) { if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); finishEdit(); } }
function onEditPaste(e) {
  e.preventDefault();
  const t = (e.clipboardData || window.clipboardData).getData('text/plain');
  document.execCommand('insertText', false, t);
}
function finishEdit() {
  if (!editingEl) return;
  const d = editingEl, id = editingId; editingEl = null; editingId = null;
  d.removeEventListener('focusout', onEditOut); d.removeEventListener('keydown', onEditKey); d.removeEventListener('paste', onEditPaste);
  d.contentEditable = 'false'; d.classList.remove('editing');
  const sh = findShape(id);
  if (sh) sh.paras = readText(d, sh);
  getSelection().removeAllRanges(); savedRange = null;
  commit(); if (isConnected(d) || true) { renderEditor(); renderProps(); }
}
function isConnected(n) { return n && n.isConnected; }

function readText(d, sh) {
  const stageW = d.closest('.stage').clientWidth || 1;
  const k = (S.W / EMU_PT) / stageW;               // px → pt
  const old = sh.paras[0] || { align: 'center', lh: 1, runs: [mkRun('', 44)] };
  const oldRun = (old.runs && old.runs[0]) || mkRun('', 44);
  const paras = []; let curP = null;
  const rgb2hex = c => { const m = c.match(/\d+(\.\d+)?/g); if (!m) return 'FFFFFF'; return [m[0], m[1], m[2]].map(v => (+v | 0).toString(16).padStart(2, '0')).join('').toUpperCase(); };
  const mkP = blk => {
    const cs = getComputedStyle(blk);
    const al = { start: 'left', left: 'left', center: 'center', right: 'right', end: 'right', justify: 'justify' }[cs.textAlign] || 'left';
    const p = { align: al, lh: old.lh || 1, sz: Math.round(parseFloat(cs.fontSize) * k * 10) / 10, runs: [] };
    paras.push(p); return p;
  };
  const runOf = (node, t) => {
    const e = node.nodeType === 1 ? node : node.parentElement; const cs = getComputedStyle(e);
    return {
      t, sz: Math.round(parseFloat(cs.fontSize) * k * 10) / 10, c: rgb2hex(cs.color),
      b: parseInt(cs.fontWeight) >= 600, i: cs.fontStyle === 'italic',
      f: (cs.fontFamily.split(',')[0] || '').replace(/["']/g, '').trim() || '맑은 고딕'
    };
  };
  const walk = (node, blk) => {
    for (const c of node.childNodes) {
      if (c.nodeType === 3) {
        const t = c.nodeValue.replace(/[\u200b\r]/g, '').replace(/\n/g, ''); if (t === '') continue;
        if (!curP) curP = mkP(blk);
        const r = runOf(c, t), last = curP.runs[curP.runs.length - 1];
        if (last && last.sz === r.sz && last.c === r.c && last.b === r.b && last.i === r.i && last.f === r.f) last.t += t; else curP.runs.push(r);
      } else if (c.nodeType === 1) {
        if (c.tagName === 'BR') {
          if (!curP) { mkP(blk); } else curP = null;
          if (c.nextSibling === null && curP === null) { /* 줄 끝 BR */ }
        } else if (/^(DIV|P|LI)$/.test(c.tagName)) {
          curP = null; walk(c, c); curP = null;
        } else walk(c, blk);
      }
    }
  };
  walk(d, d);
  // 줄 끝 BR 때문에 생긴 불필요한 빈 문단 정리: '<div>글<br></div>' 형태는 위 로직상 문제 없음
  if (!paras.length) paras.push({ align: old.align || 'center', lh: old.lh || 1, sz: oldRun.sz, runs: [] });
  paras.forEach(p => { if (!p.runs.length) { p.sz = p.sz || oldRun.sz; } });
  return paras;
}

function inEditSel() { return !!(editingEl && savedRange && !savedRange.collapsed); }
function withSel(fn) {
  editingEl.focus();
  if (savedRange) { const s = getSelection(); s.removeAllRanges(); s.addRange(savedRange); }
  document.execCommand('styleWithCSS', false, true);
  fn();
  const s = getSelection(); if (s.rangeCount) savedRange = s.getRangeAt(0).cloneRange();
}
function forRuns(sh, fn) { sh.paras.forEach(p => { p.runs.forEach(fn); }); }
function allRuns(sh) { const a = []; forRuns(sh, r => a.push(r)); return a; }

function fmtColor(hex) {
  if (inEditSel()) { withSel(() => document.execCommand('foreColor', false, '#' + hex)); return; }
  finishEdit(); mut(sh => forRuns(sh, r => r.c = hex));
}
function fmtFont(f) {
  if (inEditSel()) { withSel(() => document.execCommand('fontName', false, f)); return; }
  finishEdit(); mut(sh => forRuns(sh, r => r.f = f));
}
function fmtToggle(kind) {
  if (inEditSel()) { withSel(() => document.execCommand(kind === 'b' ? 'bold' : 'italic')); return; }
  finishEdit();
  mut(sh => { const rs = allRuns(sh); const on = !rs.every(r => r[kind]); rs.forEach(r => r[kind] = on); });
}
function fmtSize(pt, rel) {
  pt = Math.round(pt * 10) / 10;
  if (inEditSel()) {
    withSel(() => {
      let cur = pt;
      if (rel) { const s = getSelection(); const n = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement); if (n) cur = parseFloat(getComputedStyle(n).fontSize) * (S.W / EMU_PT) / editingEl.closest('.stage').clientWidth + pt; }
      cur = clamp(cur, 6, 400);
      document.execCommand('fontSize', false, '7');
      $$('font[size="7"],span[style*="xxx-large"]', editingEl).forEach(n => { const sp = document.createElement('span'); sp.style.fontSize = cqw(cur); sp.innerHTML = n.innerHTML; n.replaceWith(sp); });
      $('#fSize').value = Math.round(cur);
    });
    return;
  }
  finishEdit();
  mut(sh => {
    const rs = allRuns(sh); const base = rs[0] ? rs[0].sz : (sh.paras[0] ? sh.paras[0].sz : 44);
    const v = clamp(rel ? base + pt : pt, 6, 400);
    forRuns(sh, r => r.sz = v); sh.paras.forEach(p => p.sz = v);
  });
}
function fmtAlign(a) { finishEdit(); mut(sh => sh.paras.forEach(p => p.align = a)); }
function fmtVA(v) { finishEdit(); mut(sh => sh.va = v); }
function fmtLh(v) { finishEdit(); mut(sh => sh.paras.forEach(p => p.lh = +v)); }

/* ---------- 속성 패널 ---------- */
function buildSwatches() {
  $$('#props .sw').forEach(box => {
    const kind = box.dataset.sw; const list = kind === 'bg' ? BG_SWATCH : SWATCH;
    list.forEach(c => {
      const b = el('button'); b.style.background = '#' + c; b.title = '#' + c;
      b.onclick = () => {
        if (kind === 'bg') setBgColor(c);
        else if (kind === 'txt') fmtColor(c);
        else if (kind === 'fill') { finishEdit(); mut(sh => { sh.fill = c; }); }
      };
      box.appendChild(b);
    });
  });
}
function setBgColor(c) { finishEdit(); curSlide().bg.color = c; commit(); renderEditor(); renderProps(); }
function renderProps() {
  const sh = curShape(), sd = curSlide(); if (!sd) return;
  $('#bgColor').value = '#' + sd.bg.color;
  $('#pShape').hidden = !(sh && sh.type === 'text' || sh && sh.type === 'rect');
  $('#pObj').hidden = !sh;
  if (sh) {
    const isT = sh.type === 'text';
    $$('#pShape h4, #pShape .row').forEach((n, i) => { });
    const textRows = $$('#pShape > *'); textRows.forEach((n, i) => { n.hidden = !isT && i < 8 ? true : false; });
    if (isT) {
      const r = allRuns(sh)[0]; const p = sh.paras[0] || {};
      $('#fFont').value = (r && r.f) || '맑은 고딕';
      if (!(editingEl && document.activeElement === $('#fSize'))) $('#fSize').value = Math.round((r && r.sz) || p.sz || 44);
      $('#fColor').value = '#' + ((r && r.c) || 'FFFFFF').toLowerCase();
      $('#fLh').value = String(p.lh || 1);
      $('#fShadow').checked = !!sh.sh;
      $('#fB').classList.toggle('on', allRuns(sh).length > 0 && allRuns(sh).every(x => x.b));
      $('#fI').classList.toggle('on', allRuns(sh).length > 0 && allRuns(sh).every(x => x.i));
      ['L', 'C', 'R'].forEach(a => $('#a' + a).classList.toggle('on', p.align === { L: 'left', C: 'center', R: 'right' }[a]));
      ['T', 'M', 'B'].forEach(a => $('#v' + a).classList.toggle('on', (sh.va || 't') === a.toLowerCase()));
    }
    $('#fillOn').checked = !!sh.fill;
    $('#fillColor').value = '#' + (sh.fill || '000000').toLowerCase();
    $('#fillA').value = Math.round((sh.fa ?? 1) * 100);
    $('#oLock').textContent = sh.lock ? '🔓 잠금 해제' : '🔒 잠금';
    $('#oFit').hidden = sh.type === 'text';
  }
}
function layerName(sh) {
  if (sh.type === 'text') { const t = sh.paras.map(p => p.runs.map(r => r.t).join('')).join(' ').trim(); return '글  ' + (t.slice(0, 22) || '(빈 글상자)'); }
  if (sh.type === 'image') return '그림';
  return '박스';
}
function renderLayers() {
  const box = $('#layers'); box.innerHTML = ''; const sd = curSlide(); if (!sd) return;
  [...sd.shapes].reverse().forEach(sh => {
    const d = el('div', 'layer' + (sh.id === S.sel ? ' sel' : ''));
    d.innerHTML = `<span class="nm"></span><span class="lk${sh.lock ? ' on' : ''}" title="잠금">🔒</span>`;
    d.firstChild.textContent = layerName(sh);
    d.onclick = e => {
      if (e.target.classList.contains('lk')) { finishEdit(); sh.lock = !sh.lock; commit(); renderEditor(); renderProps(); return; }
      finishEdit(); select(sh.id);
    };
    box.appendChild(d);
  });
  if (!sd.shapes.length) box.innerHTML = '<div class="small">이 슬라이드에는 개체가 없습니다.</div>';
}

/* ---------- 진행(송출) ---------- */
function setMode(m) {
  finishEdit();
  if (m === S.mode) return;
  S.mode = m;
  document.body.classList.toggle('live', m === 'live');
  $('#mEdit').classList.toggle('on', m === 'edit'); $('#mLive').classList.toggle('on', m === 'live');
  $('#center').hidden = m === 'live'; $('#livepane').hidden = m !== 'live';
  if (m === 'live') { S.live = S.cur; sendDeck(false); }
  else { S.cur = S.live; }
  renderThumbs(); if (m === 'edit') { renderEditor(); renderProps(); renderLayers(); } renderLive();
  if (m === 'live') postOut({ t: 'state', live: S.live, blank: S.blank });
}
function renderLive() {
  if (S.mode !== 'live') return;
  const a = S.slides[S.live], nx = stepIdx(S.live, 1), b = nx >= 0 ? S.slides[nx] : null;
  const stL = $('#stLive'); renderSlide(stL, a);
  if (S.blank) { const bl = el('div'); bl.id = 'liveBlank'; bl.textContent = '검은 화면 (송출 중지)'; stL.appendChild(bl); }
  const stN = $('#stNext');
  if (b) renderSlide(stN, b); else { stN.innerHTML = ''; stN.style.aspectRatio = S.W + ' / ' + S.H; stN.appendChild(el('div', 'endmsg', '마지막 슬라이드입니다')); }
  $('#liveInfo').textContent = `${S.live + 1} / ${S.slides.length}`;
  $('#lBlank').classList.toggle('on', S.blank);
}
function goLive(i) {
  S.live = clamp(i, 0, S.slides.length - 1); S.cur = S.live; S.blank = false;
  markThumbs(); renderLive(); postOut({ t: 'state', live: S.live, blank: S.blank });
}
function toggleBlank() { S.blank = !S.blank; renderLive(); postOut({ t: 'state', live: S.live, blank: S.blank }); }

/* ---------- 송출창 통신 ---------- */
const chan = ('BroadcastChannel' in window) ? new BroadcastChannel('pptx-worship-v1') : null;
let outWin = null, outAlive = 0; const sentImgs = new Set();
function postOut(m) { if (chan) try { chan.postMessage(m); } catch (e) { } }
const outConnected = () => Date.now() - outAlive < 5000;
function sendDeck(full) {
  if (!chan || (!outConnected() && !full)) return;
  if (full) sentImgs.clear();
  const used = usedImages(), add = {}; let n = 0;
  for (const k in used) if (!sentImgs.has(k)) { add[k] = used[k]; sentImgs.add(k); n++; }
  if (n) postOut({ t: 'imgs', add });
  postOut({ t: 'deck', W: S.W, H: S.H, slides: S.slides, live: S.live, blank: S.blank });
}
async function openOutput() {
  let feat = 'popup=yes,width=1280,height=720,left=80,top=80';
  try {
    if (window.getScreenDetails) {
      const d = await window.getScreenDetails();
      const other = d.screens.find(s => s !== d.currentScreen && !s.isInternal) || d.screens.find(s => s !== d.currentScreen);
      if (other) feat = `popup=yes,left=${other.availLeft},top=${other.availTop},width=${other.availWidth},height=${other.availHeight}`;
    }
  } catch (e) { /* 권한 거부 → 기본 위치 */ }
  if (outWin && !outWin.closed) { outWin.focus(); return; }
  outWin = window.open(location.href.split('#')[0] + '#output', 'pptx_worship_output', feat);
  if (!outWin) toast('팝업이 차단되었습니다. 주소창의 팝업 허용을 눌러 주세요.', 5000);
  else toast('송출창이 열렸습니다. TV 화면으로 옮긴 뒤 더블클릭하면 전체화면이 됩니다.', 5000);
}
if (chan && !isOutput) {
  chan.onmessage = e => {
    const m = e.data;
    if (m.t === 'hello') { outAlive = Date.now(); sendDeck(true); postOut({ t: 'state', live: S.live, blank: S.blank }); }
    else if (m.t === 'ping') { const was = outConnected(); outAlive = Date.now(); if (!was) sendDeck(true); }
    else if (m.t === 'key') handleKey(m.k);
  };
  setInterval(() => {
    const ok = outConnected(); const c = $('#outChip'); c.classList.toggle('ok', ok);
    $('#outTxt').textContent = ok ? '송출창 연결됨' : '송출창 열기';
  }, 1000);
}

/* ---------- 키보드 ---------- */
/* 숨김 슬라이드는 앞/뒤 이동에서 건너뜀 (썸네일 클릭·식순 바로가기로는 직접 이동 가능) */
function stepIdx(from, d) { for (let i = from + d; i >= 0 && i < S.slides.length; i += d) if (!S.slides[i].hide) return i; return -1; }
function handleKey(k) {
  if (k === 'next') { const i = stepIdx(S.live, 1); if (i >= 0) goLive(i); }
  else if (k === 'prev') { const i = stepIdx(S.live, -1); if (i >= 0) goLive(i); }
  else if (k === 'blank') toggleBlank();
  else if (k === 'first') { const i = S.slides[0].hide ? stepIdx(0, 1) : 0; if (i >= 0) goLive(i); }
  else if (k === 'last') { const n = S.slides.length - 1; const i = S.slides[n].hide ? stepIdx(n, -1) : n; if (i >= 0) goLive(i); }
}
function toggleHide() {
  finishEdit(); const sd = curSlide(); if (!sd) return;
  sd.hide = !sd.hide; commit(); renderThumbs(); markThumbs();
}
const KEYMAP = {
  ArrowRight: 'next', ArrowDown: 'next', PageDown: 'next', ' ': 'next', Enter: 'next',
  ArrowLeft: 'prev', ArrowUp: 'prev', PageUp: 'prev', Backspace: 'prev',
  b: 'blank', B: 'blank', '.': 'blank', ',': 'blank', Home: 'first', End: 'last',
  MediaTrackNext: 'next', MediaTrackPrevious: 'prev', NavigateNext: 'next', NavigatePrevious: 'prev'
};
function onKey(e) {
  const t = e.target;
  const inField = t.matches && (t.matches('input:not([type=color]):not([type=range]),textarea,select') || t.isContentEditable);
  const mod = e.ctrlKey || e.metaKey;
  if (mod) {
    const k = e.key.toLowerCase();
    if (k === 's') { e.preventDefault(); savePptx(); return; }
    if (k === 'o') { e.preventDefault(); $('#fileOpen').click(); return; }
    if (inField) return;
    if (k === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); return; }
    if (k === 'y') { e.preventDefault(); redo(); return; }
    if (S.mode === 'edit') {
      if (k === 'd') { e.preventDefault(); dupShape(); return; }
      if (k === 'c' && curShape()) { clip = JSON.parse(JSON.stringify(curShape())); return; }
      if (k === 'v' && clip) { e.preventDefault(); const n = JSON.parse(JSON.stringify(clip)); n.id = uid(); n.x += S.W * 0.02; n.y += S.H * 0.03; curSlide().shapes.push(n); S.sel = n.id; commit(); renderEditor(); renderProps(); return; }
    }
    return;
  }
  if (inField) return;
  if (S.mode === 'live') {
    if (e.key === 'Escape') { setMode('edit'); return; }
    const a = KEYMAP[e.key]; if (a) { e.preventDefault(); handleKey(a); }
    return;
  }
  if (e.key === 'F5') { e.preventDefault(); setMode('live'); return; }
  if ((e.key === 'h' || e.key === 'H') && !curShape()) { e.preventDefault(); toggleHide(); return; }
  const sh = curShape();
  if ((e.key === 'Delete' || e.key === 'Backspace') && sh) { e.preventDefault(); delShape(); return; }
  if (e.key === 'Escape') { select(null); return; }
  if (e.key === 'Enter' && sh && sh.type === 'text' && !sh.lock) { e.preventDefault(); startEdit(sh, false); return; }
  if (e.key.startsWith('Arrow')) {
    e.preventDefault();
    if (sh && !sh.lock) {
      const st = S.W * (e.shiftKey ? 0.02 : 0.004);
      if (e.key === 'ArrowLeft') sh.x -= st; if (e.key === 'ArrowRight') sh.x += st;
      if (e.key === 'ArrowUp') sh.y -= st; if (e.key === 'ArrowDown') sh.y += st;
      geomUpdate(sh); clearTimeout(onKey._t); onKey._t = setTimeout(() => commit(), 400);
    } else {
      const d = (e.key === 'ArrowLeft' || e.key === 'ArrowUp') ? -1 : 1; onThumb(clamp(S.cur + d, 0, S.slides.length - 1));
    }
  }
}

/* =========================================================
   PPTX 가져오기
   ========================================================= */
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const ch = (n, ln) => n ? [...n.children].filter(c => c.localName === ln) : [];
const c1 = (n, ln) => ch(n, ln)[0] || null;
const pth = (n, ...l) => { for (const x of l) { n = c1(n, x); if (!n) return null; } return n; };
const at = (n, a) => n ? n.getAttribute(a) : null;
const HANGUL = /[\u3131-\u318E\uAC00-\uD7A3]/;
const PRST = { black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080' };
function resolvePath(dir, t) {
  if (t.startsWith('/')) return t.slice(1);
  const out = []; for (const p of (dir + t).split('/')) { if (p === '..') out.pop(); else if (p && p !== '.') out.push(p); } return out.join('/');
}
function hex2rgb(h) { const n = parseInt(h, 16); return [(n >> 16) & 255, (n >> 8) & 255, n & 255]; }
function rgb2hexs(r, g, b) { return [r, g, b].map(v => clamp(Math.round(v), 0, 255).toString(16).padStart(2, '0')).join('').toUpperCase(); }
function rgb2hsl(r, g, b) {
  r /= 255; g /= 255; b /= 255; const mx = Math.max(r, g, b), mn = Math.min(r, g, b); let h = 0, s = 0; const l = (mx + mn) / 2;
  if (mx !== mn) { const d = mx - mn; s = l > .5 ? d / (2 - mx - mn) : d / (mx + mn); h = mx === r ? (g - b) / d + (g < b ? 6 : 0) : mx === g ? (b - r) / d + 2 : (r - g) / d + 4; h /= 6; }
  return [h, s, l];
}
function hsl2rgb(h, s, l) {
  if (s === 0) return [l * 255, l * 255, l * 255];
  const f = (p, q, t) => { if (t < 0) t += 1; if (t > 1) t -= 1; return t < 1 / 6 ? p + (q - p) * 6 * t : t < .5 ? q : t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p; };
  const q = l < .5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
  return [f(p, q, h + 1 / 3) * 255, f(p, q, h) * 255, f(p, q, h - 1 / 3) * 255];
}
function colorFrom(par, T, cm, ph) {
  if (!par) return null;
  const c = [...par.children].find(n => ['srgbClr', 'schemeClr', 'sysClr', 'prstClr'].includes(n.localName)); if (!c) return null;
  let hex = '000000';
  if (c.localName === 'srgbClr') hex = at(c, 'val') || hex;
  else if (c.localName === 'sysClr') hex = at(c, 'lastClr') || hex;
  else if (c.localName === 'prstClr') hex = PRST[at(c, 'val')] || hex;
  else { let v = at(c, 'val'); if (v === 'phClr') hex = ph || hex; else { v = cm[v] || v; hex = T.colors[v] || hex; } }
  let [r, g, b] = hex2rgb(hex), alpha = 1;
  for (const m of c.children) {
    const v = +at(m, 'val') / 100000;
    switch (m.localName) {
      case 'lumMod': { let [h, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(h, s, clamp(l * v, 0, 1)); break; }
      case 'lumOff': { let [h, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(h, s, clamp(l + v, 0, 1)); break; }
      case 'satMod': { let [h, s, l] = rgb2hsl(r, g, b); [r, g, b] = hsl2rgb(h, clamp(s * v, 0, 1), l); break; }
      case 'tint': r = r * v + 255 * (1 - v); g = g * v + 255 * (1 - v); b = b * v + 255 * (1 - v); break;
      case 'shade': r *= v; g *= v; b *= v; break;
      case 'alpha': alpha = v; break;
    }
  }
  return { hex: rgb2hexs(r, g, b), a: alpha };
}
const normType = t => ({ ctrTitle: 'title', subTitle: 'body', obj: 'body', '': 'body' }[t] || t || 'body');
function phOf(sp) { const p = pth(sp, 'nvSpPr', 'nvPr', 'ph'); return p ? { type: at(p, 'type') || 'body', idx: at(p, 'idx') } : null; }
function findPh(root, ph, byIdx) {
  if (!root || !ph) return null; let a = null, b = null;
  for (const sp of root.getElementsByTagNameNS('http://schemas.openxmlformats.org/presentationml/2006/main', 'sp')) {
    const p = phOf(sp); if (!p) continue;
    if (byIdx && ph.idx != null && p.idx === ph.idx && !a) a = sp;
    if (normType(p.type) === normType(ph.type) && !b) b = sp;
  }
  return a || b;
}
async function cropImage(dataUrl, l, t, r, b) {
  const im = await loadImg(dataUrl); const W = im.naturalWidth, H = im.naturalHeight;
  const sx = W * l, sy = H * t, sw = W * (1 - l - r), sh = H * (1 - t - b); if (sw < 2 || sh < 2) return dataUrl;
  const c = document.createElement('canvas'); c.width = Math.round(sw); c.height = Math.round(sh); c.getContext('2d').drawImage(im, sx, sy, sw, sh, 0, 0, c.width, c.height);
  return dataUrl.startsWith('data:image/png') ? c.toDataURL('image/png') : c.toDataURL('image/jpeg', 0.92);
}

async function parsePptx(buf) {
  const zip = await JSZip.loadAsync(buf);
  const xc = {}, rc = {}, images = {}, mediaIds = {}, themeCache = {};
  const warn = { tbl: 0, other: 0, img: 0 };
  const X = async p => { if (p in xc) return xc[p]; const f = zip.file(p); xc[p] = f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; return xc[p]; };
  const R = async part => {
    if (rc[part]) return rc[part]; const dir = part.replace(/[^/]*$/, ''), nm = part.split('/').pop();
    const x = await X(dir + '_rels/' + nm + '.rels'); const m = {};
    if (x) for (const r of x.documentElement.children) {
      if (r.getAttribute('TargetMode') === 'External') continue;
      m[r.getAttribute('Id')] = { type: r.getAttribute('Type').split('/').pop(), path: resolvePath(dir, r.getAttribute('Target')) };
    }
    return rc[part] = m;
  };
  const media = async p => {
    if (mediaIds[p]) return mediaIds[p]; const f = zip.file(p); if (!f) return null;
    const ext = p.split('.').pop().toLowerCase();
    const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp', bmp: 'image/bmp', svg: 'image/svg+xml' }[ext];
    if (!mime) { warn.img++; return null; }
    const id = uid(); images[id] = 'data:' + mime + ';base64,' + await f.async('base64'); return mediaIds[p] = id;
  };
  const themeOf = async tp => {
    if (themeCache[tp]) return themeCache[tp];
    const T = { colors: {}, major: {}, minor: {} }; const x = tp && await X(tp);
    if (x) {
      const root = x.documentElement, cs = pth(root, 'themeElements', 'clrScheme');
      if (cs) for (const n of cs.children) { const c = n.children[0]; if (c) T.colors[n.localName] = c.localName === 'sysClr' ? at(c, 'lastClr') : at(c, 'val'); }
      const fs = pth(root, 'themeElements', 'fontScheme');
      for (const k of ['major', 'minor']) { const f = c1(fs, k + 'Font'); T[k] = { lt: at(c1(f, 'latin'), 'typeface'), ea: at(c1(f, 'ea'), 'typeface') }; }
    }
    return themeCache[tp] = T;
  };

  const pres = await X('ppt/presentation.xml'); if (!pres) throw new Error('PPTX 형식이 아닙니다');
  const sz = pth(pres.documentElement, 'sldSz');
  const W = +at(sz, 'cx') || 12192000, H = +at(sz, 'cy') || 6858000;
  const prels = await R('ppt/presentation.xml');
  const defText = pth(pres.documentElement, 'defaultTextStyle');
  const slidePaths = ch(pth(pres.documentElement, 'sldIdLst'), 'sldId').map(n => (prels[n.getAttributeNS(NS_R, 'id')] || {}).path).filter(Boolean);
  const rel2 = async (rels, rid) => { const r = rels[rid]; return r ? r.path : null; };

  const slides = [];
  for (const sp of slidePaths) {
    const sx = await X(sp); if (!sx) continue; const sr = await R(sp);
    const layoutPath = Object.values(sr).find(r => r.type === 'slideLayout')?.path;
    const lx = layoutPath ? await X(layoutPath) : null, lr = layoutPath ? await R(layoutPath) : {};
    const masterPath = Object.values(lr).find(r => r.type === 'slideMaster')?.path;
    const mx = masterPath ? await X(masterPath) : null, mr = masterPath ? await R(masterPath) : {};
    const themePath = Object.values(mr).find(r => r.type === 'theme')?.path;
    const T = await themeOf(themePath);
    const cm = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2' };
    const cmn = mx && pth(mx.documentElement, 'clrMap'); if (cmn) for (const a of cmn.attributes) cm[a.name] = a.value;
    const defColor = T.colors[cm.tx1] || '000000';

    const ctx = { T, cm, defColor, mx, lx, defText, rels: sr };
    const colOf = (par, ph) => colorFrom(par, T, cm, ph);
    const fillOf = pr => {
      if (!pr) return undefined;
      for (const c of pr.children) {
        switch (c.localName) {
          case 'noFill': return null;
          case 'solidFill': return colOf(c);
          case 'gradFill': return colOf(ch(c1(c, 'gsLst'), 'gs')[0]);
          case 'pattFill': return colOf(c1(c, 'fgClr'));
          case 'blipFill': { const b = c1(c, 'blip'); return { rid: b && b.getAttributeNS(NS_R, 'embed'), part: pr, bf: c }; }
        }
      }
      return undefined;
    };
    const bgOf = async (root, rels) => {
      const bg = pth(root.documentElement, 'cSld', 'bg'); if (!bg) return null;
      const pr = c1(bg, 'bgPr');
      if (pr) {
        const f = fillOf(pr);
        if (f && f.rid) { const p = await rel2(rels, f.rid); const id = p && await media(p); if (id) return { color: 'FFFFFF', img: id }; }
        else if (f && f.hex) return { color: f.hex, img: null };
      }
      const ref = c1(bg, 'bgRef'); if (ref) { const c = colOf(ref); if (c) return { color: c.hex, img: null }; }
      return null;
    };
    let bg = await bgOf(sx, sr) || (lx && await bgOf(lx, lr)) || (mx && await bgOf(mx, mr)) || { color: T.colors[cm.bg1] || 'FFFFFF', img: null };

    /* 텍스트 스타일 체인 */
    const lstOf = s => s && pth(s, 'txBody', 'lstStyle');
    const chainOf = (ph, shapeLst, lvl) => {
      const L = 'lvl' + (lvl + 1) + 'pPr', out = [];
      const add = l => { const n = l && c1(l, L); if (n) out.push(n); };
      add(shapeLst);
      if (ph) { add(lstOf(findPh(lx && lx.documentElement, ph, true))); add(lstOf(findPh(mx && mx.documentElement, ph, false))); }
      const ts = mx && pth(mx.documentElement, 'txStyles');
      if (ts) add(c1(ts, ph ? (normType(ph.type) === 'title' ? 'titleStyle' : 'bodyStyle') : 'otherStyle'));
      add(defText); return out;
    };
    const rprop = (rPr, chain, get) => { let v = rPr ? get(rPr) : null; if (v != null) return v; for (const n of chain) { const d = c1(n, 'defRPr'); v = d ? get(d) : null; if (v != null) return v; } return null; };
    const themeFont = (f, ea) => {
      if (!f) return null;
      if (f.startsWith('+mj')) return (T.major[f.endsWith('ea') ? 'ea' : 'lt']) || null;
      if (f.startsWith('+mn')) return (T.minor[f.endsWith('ea') ? 'ea' : 'lt']) || null;
      return f;
    };

    const parseText = (sp, ph, isDecor) => {
      const tb = c1(sp, 'txBody'); if (!tb) return null;
      const bp = c1(tb, 'bodyPr'); const lst = c1(tb, 'lstStyle');
      let scale = 1; const na = bp && c1(bp, 'normAutofit'); if (na && at(na, 'fontScale')) scale = +at(na, 'fontScale') / 100000;
      const phBody = k => { let v = at(bp, k); if (v != null) return v; if (ph && !isDecor) { v = at(pth(findPh(lx && lx.documentElement, ph, true), 'txBody', 'bodyPr'), k); if (v != null) return v; v = at(pth(findPh(mx && mx.documentElement, ph, false), 'txBody', 'bodyPr'), k); } return v; };
      const ins = { l: +(phBody('lIns') ?? 91440), t: +(phBody('tIns') ?? 45720), r: +(phBody('rIns') ?? 91440), b: +(phBody('bIns') ?? 45720) };
      const va = { t: 't', ctr: 'm', b: 'b' }[phBody('anchor') || 't'] || 't';
      const paras = [];
      for (const p of ch(tb, 'p')) {
        const pPr = c1(p, 'pPr'); const lvl = +at(pPr, 'lvl') || 0; const chain = chainOf(ph, lst, lvl);
        const algn = at(pPr, 'algn') || chain.map(n => at(n, 'algn')).find(Boolean) || 'l';
        const lnG = n => { const ls = n && c1(n, 'lnSpc'); const sp2 = ls && c1(ls, 'spcPct'); return sp2 ? +at(sp2, 'val') / 100000 : null; };
        let lh = lnG(pPr); if (lh == null) for (const n of chain) { lh = lnG(n); if (lh != null) break; } if (lh == null) lh = 1;
        const align = { l: 'left', ctr: 'center', r: 'right', just: 'justify', dist: 'justify' }[algn] || 'left';
        let cur = { align, lh, sz: 18, runs: [] }; const list = [cur];
        const endR = c1(p, 'endParaRPr');
        for (const c of p.children) {
          if (c.localName === 'br') { cur = { align, lh, sz: cur.sz, runs: [] }; list.push(cur); continue; }
          if (c.localName !== 'r' && c.localName !== 'fld') continue;
          const rPr = c1(c, 'rPr'); const t = (c1(c, 't') || {}).textContent || ''; if (t === '') continue;
          let szv = rprop(rPr, chain, n => at(n, 'sz')); szv = (szv ? +szv / 100 : 18) * scale;
          const b = rprop(rPr, chain, n => at(n, 'b')), i = rprop(rPr, chain, n => at(n, 'i'));
          const cf = rprop(rPr, chain, n => { const sf = c1(n, 'solidFill'); return sf ? colOf(sf) : null; });
          let face;
          if (HANGUL.test(t)) {
            face = themeFont(rprop(rPr, chain, n => at(c1(n, 'ea'), 'typeface')), true) || themeFont(T.minor.ea) || '맑은 고딕';
            if (!face || face === '') face = '맑은 고딕';
          } else face = themeFont(rprop(rPr, chain, n => at(c1(n, 'latin'), 'typeface'))) || T.minor.lt || '맑은 고딕';
          cur.runs.push({ t, sz: Math.round(szv * 10) / 10, c: (cf && cf.hex) || defColor, b: b === '1' || b === 'true', i: i === '1' || i === 'true', f: face });
          cur.sz = Math.round(szv * 10) / 10;
        }
        if (!cur.runs.length && endR && at(endR, 'sz')) cur.sz = +at(endR, 'sz') / 100 * scale;
        paras.push(...list);
      }
      const has = paras.some(p => p.runs.length);
      return { paras, va, ins, has };
    };

    /* 도형 트리 순회 */
    const shapes = [];
    const xfrmOf = (node, tf) => {
      const x = node && (pth(node, 'spPr', 'xfrm') || pth(node, 'grpSpPr', 'xfrm') || c1(node, 'xfrm')); if (!x) return null;
      const off = c1(x, 'off'), ext = c1(x, 'ext'); if (!off || !ext) return null;
      let X0 = +at(off, 'x'), Y0 = +at(off, 'y'), W0 = +at(ext, 'cx'), H0 = +at(ext, 'cy');
      if (tf) { X0 = tf.ox + (X0 - tf.cx) * tf.sx; Y0 = tf.oy + (Y0 - tf.cy) * tf.sy; W0 *= tf.sx; H0 *= tf.sy; }
      return { x: X0, y: Y0, w: W0, h: H0, rot: (+at(x, 'rot') || 0) / 60000 };
    };
    const walk = async (tree, rels, tf, isDecor, hasPh) => {
      for (const c of tree.children) {
        const nm = c.localName;
        if (nm === 'grpSp') {
          const gx = pth(c, 'grpSpPr', 'xfrm'); let tf2 = tf;
          if (gx) {
            const o = c1(gx, 'off'), e = c1(gx, 'ext'), co = c1(gx, 'chOff'), ce = c1(gx, 'chExt');
            if (o && e && co && ce) {
              const g = xfrmOf(c, tf); const cw = +at(ce, 'cx') || 1, chh = +at(ce, 'cy') || 1;
              tf2 = { ox: g.x, oy: g.y, cx: +at(co, 'x'), cy: +at(co, 'y'), sx: g.w / cw, sy: g.h / chh };
            }
          }
          await walk(c, rels, tf2, isDecor, hasPh); continue;
        }
        if (nm === 'graphicFrame') { warn.tbl++; continue; }
        if (nm === 'cxnSp') continue;
        if (nm === 'pic') {
          const bf = c1(c, 'blipFill'); const bl = bf && c1(bf, 'blip'); const rid = bl && bl.getAttributeNS(NS_R, 'embed');
          const p = rid && await rel2(rels, rid); let id = p && await media(p); const g = xfrmOf(c, tf);
          if (!id || !g) { warn.other++; continue; }
          const sr2 = bf && c1(bf, 'srcRect');
          if (sr2) {
            const l = +(at(sr2, 'l') || 0) / 100000, t = +(at(sr2, 't') || 0) / 100000, r = +(at(sr2, 'r') || 0) / 100000, b = +(at(sr2, 'b') || 0) / 100000;
            if (l || t || r || b) { const nid = uid(); images[nid] = await cropImage(images[id], l, t, r, b); id = nid; }
          }
          const full = g.w >= W * 0.9 && g.h >= H * 0.9;
          shapes.push({ id: uid(), type: 'image', x: g.x, y: g.y, w: g.w, h: g.h, rot: g.rot, img: id, lock: full });
          continue;
        }
        if (nm !== 'sp') continue;
        const ph = phOf(c);
        if (isDecor && ph) continue;                              // 레이아웃/마스터의 자리표시자는 제외
        if (ph && ['dt', 'ftr', 'sldNum', 'hdr'].includes(ph.type)) continue;
        const spPr = c1(c, 'spPr'); let g = xfrmOf(c, tf);
        if (!g && ph && !isDecor) {
          const a = findPh(lx && lx.documentElement, ph, true); g = a && xfrmOf(a, null);
          if (!g) { const b = findPh(mx && mx.documentElement, ph, false); g = b && xfrmOf(b, null); }
        }
        if (!g) continue;
        const prst = at(pth(spPr, 'prstGeom'), 'prst') || (pth(spPr, 'custGeom') ? 'cust' : 'rect');
        let f = fillOf(spPr);
        if (f === undefined) { const fr = pth(c, 'style', 'fillRef'); if (fr && at(fr, 'idx') !== '0') f = colOf(fr); }
        let fillHex = null, fa = 1, fimg = null;
        if (f && f.hex) { fillHex = f.hex; fa = f.a; }
        else if (f && f.rid) { const p = await rel2(rels, f.rid); fimg = p && await media(p); }
        const tx = parseText(c, ph, isDecor);
        const hasText = tx && tx.has;
        if (fimg && !hasText) { shapes.push({ id: uid(), type: 'image', x: g.x, y: g.y, w: g.w, h: g.h, rot: g.rot, img: fimg, lock: g.w >= W * 0.9 && g.h >= H * 0.9 }); continue; }
        if (hasText) {
          const ins = tx.ins;
          shapes.push({
            id: uid(), type: 'text', x: g.x + ins.l, y: g.y + ins.t, w: Math.max(g.w - ins.l - ins.r, 1), h: Math.max(g.h - ins.t - ins.b, 1), rot: g.rot,
            fill: fillHex, fa, va: tx.va, sh: false, lock: false, paras: tx.paras, geom: undefined
          });
          if (fillHex && (ins.l || ins.t)) { /* 채우기는 안쪽 영역에만 적용됨(근사) */ }
        } else if (fillHex && ['rect', 'ellipse', 'roundRect'].includes(prst)) {
          shapes.push({ id: uid(), type: 'rect', x: g.x, y: g.y, w: g.w, h: g.h, rot: g.rot, fill: fillHex, fa, geom: prst === 'ellipse' ? 'ellipse' : prst === 'roundRect' ? 'round' : 'rect', lock: g.w >= W * 0.9 && g.h >= H * 0.9 });
        } else if (fillHex) warn.other++;
      }
    };
    // 마스터 → 레이아웃 → 슬라이드 순서로 쌓기
    const showMaster = at(lx && lx.documentElement, 'showMasterSp') !== '0' && at(sx.documentElement, 'showMasterSp') !== '0';
    if (mx && showMaster) { const t = pth(mx.documentElement, 'cSld', 'spTree'); if (t) await walk(t, mr, null, true); }
    if (lx) { const t = pth(lx.documentElement, 'cSld', 'spTree'); if (t) await walk(t, lr, null, true); }
    const stree = pth(sx.documentElement, 'cSld', 'spTree'); if (stree) await walk(stree, sr, null, false);
    slides.push({ id: uid(), bg, shapes, hide: at(sx.documentElement, 'show') === '0' });
  }
  if (!slides.length) throw new Error('슬라이드를 찾지 못했습니다');
  return { W, H, slides, images, warn };
}

async function importFile(file) {
  if (!file) return;
  if (/\.ppt$/i.test(file.name)) { alert('구형 .ppt 파일은 이 앱에서 직접 열 수 없습니다.\n\nPowerPoint(또는 한쇼·LibreOffice)에서 이 파일을 열어 “다른 이름으로 저장 → PowerPoint 프레젠테이션(.pptx)”으로 저장한 뒤 다시 열어 주세요.'); return; }
  if (!/\.pptx$/i.test(file.name)) { alert('.pptx 파일을 선택해 주세요.'); return; }
  if (S.dirty && !confirm('저장하지 않은 변경 내용이 있습니다. 그래도 이 파일을 열까요?')) return;
  try {
    toast('불러오는 중…', 10000);
    const r = await parsePptx(await file.arrayBuffer());
    S.W = r.W; S.H = r.H; S.slides = r.slides;
    Object.keys(IMG).forEach(k => delete IMG[k]); Object.assign(IMG, r.images);
    S.name = file.name; S.imported = true; S.cur = 0; S.live = 0; S.sel = null; S.blank = false;
    resetHist(); S.dirty = false; fullRender(); sendDeck(true); autosave();
    const w = r.warn, notes = [];
    if (w.tbl) notes.push(`표/차트 ${w.tbl}개`); if (w.other) notes.push(`일부 도형 ${w.other}개`); if (w.img) notes.push(`지원하지 않는 그림 ${w.img}개`);
    toast(`슬라이드 ${r.slides.length}장을 불러왔습니다.` + (notes.length ? ` (가져오지 못함: ${notes.join(', ')})` : ''), notes.length ? 7000 : 3000);
  } catch (e) { console.error(e); toast('파일을 열지 못했습니다: ' + e.message, 6000); }
}

/* =========================================================
   PPTX 저장
   ========================================================= */
async function coverImage(dataUrl, ar) {
  const im = await loadImg(dataUrl); const w = im.naturalWidth, h = im.naturalHeight;
  if (Math.abs(w / h - ar) < 0.01 && /^data:image\/(png|jpeg|gif)/.test(dataUrl)) return dataUrl;
  let sw = w, sh = h, sx = 0, sy = 0;
  if (w / h > ar) { sw = h * ar; sx = (w - sw) / 2; } else { sh = w / ar; sy = (h - sh) / 2; }
  const ow = Math.min(1920, Math.round(sw)), oh = Math.round(ow / ar);
  const c = document.createElement('canvas'); c.width = ow; c.height = oh; c.getContext('2d').drawImage(im, sx, sy, sw, sh, 0, 0, ow, oh);
  return c.toDataURL('image/jpeg', 0.9);
}
async function normImg(dataUrl) {
  if (/^data:image\/(png|jpeg|gif);/.test(dataUrl)) return dataUrl;
  const im = await loadImg(dataUrl); const c = document.createElement('canvas'); c.width = im.naturalWidth || 100; c.height = im.naturalHeight || 100; c.getContext('2d').drawImage(im, 0, 0);
  return c.toDataURL('image/png');
}
const pxData = u => u.replace(/^data:/, '');
async function buildPptx() {
  const pres = new PptxGenJS();
  pres.defineLayout({ name: 'APP', width: S.W / 914400, height: S.H / 914400 }); pres.layout = 'APP';
  pres.title = S.name;
  const I = v => +(v / 914400).toFixed(4);
  for (const sd of S.slides) {
    const sl = pres.addSlide(); if (sd.hide) sl.hidden = true;
    if (sd.bg.img && IMG[sd.bg.img]) sl.background = { data: pxData(await coverImage(IMG[sd.bg.img], S.W / S.H)) };
    else sl.background = { color: sd.bg.color };
    for (const sh of sd.shapes) {
      const geo = { x: I(sh.x), y: I(sh.y), w: I(sh.w), h: I(sh.h) };
      if (sh.type === 'image') {
        if (!IMG[sh.img]) continue;
        sl.addImage({ data: pxData(await normImg(IMG[sh.img])), ...geo, rotate: sh.rot || 0 });
      } else if (sh.type === 'rect') {
        const shape = sh.geom === 'ellipse' ? pres.ShapeType.ellipse : sh.geom === 'round' ? pres.ShapeType.roundRect : pres.ShapeType.rect;
        sl.addShape(shape, { ...geo, rotate: sh.rot || 0, fill: { color: sh.fill || '000000', transparency: Math.round((1 - (sh.fa ?? 1)) * 100) }, line: { type: 'none' } });
      } else {
        const runs = []; const lastP = sh.paras.length - 1;
        sh.paras.forEach((p, pi) => {
          const rr = p.runs.length ? p.runs : [{ t: ' ', sz: p.sz || 18, c: 'FFFFFF', b: false, i: false, f: '맑은 고딕' }];
          rr.forEach((r, ri) => {
            const o = { fontFace: r.f || '맑은 고딕', fontSize: +(+r.sz).toFixed(1), bold: !!r.b, italic: !!r.i, color: r.c, align: p.align || 'left', lineSpacingMultiple: p.lh || 1, paraSpaceBefore: 0, paraSpaceAfter: 0 };
            if (ri === rr.length - 1 && pi !== lastP) o.breakLine = true;
            runs.push({ text: r.t, options: o });
          });
        });
        const opt = { ...geo, margin: 0, valign: { t: 'top', m: 'middle', b: 'bottom' }[sh.va || 't'], rotate: sh.rot || 0, wrap: true, fit: 'none' };
        if (sh.fill) opt.fill = { color: sh.fill, transparency: Math.round((1 - (sh.fa ?? 1)) * 100) };
        if (sh.sh) opt.shadow = { type: 'outer', color: '000000', opacity: 0.85, blur: 5, offset: 2, angle: 45 };
        sl.addText(runs, opt);
      }
    }
  }
  return await pres.write({ outputType: 'blob' });
}
async function savePptx() {
  finishEdit();
  const base = S.name.replace(/\.(pptx?|PPTX?)$/, '') + (S.imported ? '_편집' : '');
  const suggested = base + '.pptx';
  try {
    let handle = null;
    if (window.showSaveFilePicker) {
      try {
        handle = await showSaveFilePicker({ suggestedName: suggested, types: [{ description: 'PowerPoint', accept: { 'application/vnd.openxmlformats-officedocument.presentationml.presentation': ['.pptx'] } }] });
      } catch (e) { if (e.name === 'AbortError') return; handle = null; }
    }
    toast('저장하는 중…', 8000);
    const blob = await buildPptx();
    if (handle) { const w = await handle.createWritable(); await w.write(blob); await w.close(); S.name = handle.name; }
    else { const a = el('a'); a.href = URL.createObjectURL(blob); a.download = suggested; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(a.href), 4000); S.name = suggested; }
    S.imported = false; S.dirty = false; updateTitle(); autosave(); toast('저장했습니다: ' + S.name);
  } catch (e) { console.error(e); toast('저장 실패: ' + e.message, 6000); }
}

/* ---------- 새로 만들기 ---------- */
function newDeck(ratio) {
  S.W = ratio === '43' ? 9144000 : 12192000; S.H = 6858000;
  const sd = mkSlide({ color: '000000' });
  S.slides = [sd]; Object.keys(IMG).forEach(k => delete IMG[k]);
  S.cur = 0; S.live = 0; S.sel = null; S.name = '새 예배.pptx'; S.imported = false; S.blank = false;
  resetHist(); S.dirty = false; fullRender(); sendDeck(true); autosave();
}

/* ---------- 텍스트 → 슬라이드 ---------- */
function makeTextSlides() {
  const raw = $('#tTxt').value.replace(/\r/g, '').trim(); if (!raw) { toast('내용을 입력해 주세요'); return false; }
  const blocks = raw.split(/\n\s*\n+/).map(b => b.split('\n').map(l => l.trim()).filter(Boolean)).filter(b => b.length);
  const size = +$('#tSize').value || 54, color = $('#tColor').value.slice(1).toUpperCase(), cap = $('#tCap').value.trim();
  const same = $('#tBgMode').value === 'same', bgc = $('#tBg').value.slice(1).toUpperCase(), fit = $('#tFit').checked, shd = $('#tShadow').checked;
  const base = curSlide();
  const wpt = S.W / EMU_PT, hpt = S.H / EMU_PT, bw = wpt * 0.9, bh = hpt * (cap ? 0.74 : 0.82);
  const widthEm = s => { let w = 0; for (const ch of s) w += HANGUL.test(ch) || /[\u3000-\u9fff\uff00-\uffef]/.test(ch) ? 1 : (/[A-Z0-9]/.test(ch) ? 0.68 : (ch === ' ' ? 0.3 : 0.55)); return w; };
  const out = [];
  blocks.forEach(lines => {
    const bg = same && base ? { color: base.bg.color, img: base.bg.img } : { color: bgc, img: null };
    const sd = mkSlide(bg); let sz = size;
    if (fit) {
      // 줄바꿈을 고려해, 상자 안에 들어가는 가장 큰 글자 크기를 찾음
      const wrapW = bw * 0.94;
      for (sz = size; sz > 14; sz -= 1) {
        const n = lines.reduce((t, l) => t + Math.max(1, Math.ceil(widthEm(l) * sz / wrapW)), 0);
        if (n * sz * 1.28 <= bh) break;
      }
      sz = Math.max(14, Math.floor(sz));
    }
    sd.shapes.push({
      id: uid(), type: 'text', x: S.W * 0.05, y: S.H * 0.06, w: S.W * 0.9, h: S.H * (cap ? 0.74 : 0.88), rot: 0, fill: null, fa: 1, va: 'm', sh: shd || !!bg.img, lock: false,
      paras: lines.map(l => ({ align: 'center', lh: 1.05, sz, runs: [mkRun(l, sz, color, false, false, '맑은 고딕')] }))
    });
    if (cap) sd.shapes.push({
      id: uid(), type: 'text', x: S.W * 0.05, y: S.H * 0.84, w: S.W * 0.9, h: S.H * 0.1, rot: 0, fill: null, fa: 1, va: 'm', sh: shd || !!bg.img, lock: false,
      paras: [{ align: 'right', lh: 1, sz: 22, runs: [mkRun(cap, 22, color, false, false, '맑은 고딕')] }]
    });
    out.push(sd);
  });
  finishEdit();
  S.slides.splice(S.cur + 1, 0, ...out); S.cur += 1; S.sel = null;
  commit(); fullRender(); toast(`슬라이드 ${out.length}장을 추가했습니다`);
  return true;
}

/* =========================================================
   송출창 (TV 화면)
   ========================================================= */
function initOutput() {
  document.body.classList.add('out');
  const A = $('#outA'), B = $('#outB'); let front = A, hintT = 0, idleT = 0, drawn = '';
  const hint = $('#outHint'); hint.hidden = false; setTimeout(() => hint.style.opacity = 0, 6000);
  function fit() {
    const ar = S.W / S.H, vw = innerWidth, vh = innerHeight;
    const w = Math.min(vw, vh * ar); [A, B].forEach(s => { s.style.width = w + 'px'; });
  }
  function draw() {
    fit(); const sd = S.slides[S.live];
    const key = S.blank ? 'blank' : JSON.stringify([S.live, sd && sd.id, sd && JSON.stringify(sd)]).length + ':' + S.live + (sd ? sd.id : '');
    const back = front === A ? B : A;
    if (S.blank || !sd) { A.classList.remove('on'); B.classList.remove('on'); drawn = 'blank'; return; }
    renderSlide(back, sd);
    back.classList.add('on'); front.classList.remove('on'); front = back; drawn = key;
  }
  const chanO = chan;
  chanO.onmessage = e => {
    const m = e.data;
    if (m.t === 'imgs') Object.assign(IMG, m.add);
    else if (m.t === 'deck') { S.W = m.W; S.H = m.H; S.slides = m.slides; S.live = m.live; S.blank = m.blank; draw(); }
    else if (m.t === 'state') { S.live = m.live; S.blank = m.blank; draw(); }
  };
  postOut({ t: 'hello' });
  setInterval(() => postOut({ t: 'ping' }), 2000);
  addEventListener('resize', fit);
  const toggleFs = () => { if (document.fullscreenElement) document.exitFullscreen(); else document.documentElement.requestFullscreen().catch(() => { }); };
  addEventListener('dblclick', toggleFs);
  addEventListener('keydown', e => {
    if (e.key === 'f' || e.key === 'F') { toggleFs(); return; }
    const a = KEYMAP[e.key]; if (a) { e.preventDefault(); postOut({ t: 'key', k: a }); }
  });
  addEventListener('mousemove', () => { document.body.classList.remove('idle'); clearTimeout(idleT); idleT = setTimeout(() => document.body.classList.add('idle'), 1800); });
  idleT = setTimeout(() => document.body.classList.add('idle'), 3000);
  document.title = '송출 화면';
}

/* =========================================================
   초기화 / 이벤트 연결
   ========================================================= */
function initMain() {
  // 글꼴 목록
  FONTS.forEach(f => { const o = el('option'); o.value = f; o.textContent = f; o.style.fontFamily = fontCss(f); $('#fFont').appendChild(o); });
  buildSwatches();

  // 패널: 버튼 클릭 시 편집 중인 글의 포커스를 유지
  ['#props', '#etools'].forEach(sel => $(sel).addEventListener('mousedown', e => { if (e.target.closest('button')) e.preventDefault(); }));
  document.addEventListener('selectionchange', () => {
    if (!editingEl) return; const s = getSelection();
    if (s.rangeCount && editingEl.contains(s.anchorNode)) {
      savedRange = s.getRangeAt(0).cloneRange();
      const n = s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement;
      if (n && document.activeElement !== $('#fSize')) $('#fSize').value = Math.round(parseFloat(getComputedStyle(n).fontSize) * (S.W / EMU_PT) / editingEl.closest('.stage').clientWidth);
    }
  });

  // 상단
  $('#bClose').onclick = () => {
    if (S.dirty && !confirm('저장하지 않은 변경 내용이 있습니다. 저장하지 않고 닫을까요?')) return;
    if (S.mode === 'live') setMode('edit');
    newDeck(S.W === 9144000 ? '43' : '169'); toast('파일을 닫았습니다');
  };
  $('#bNew').onclick = () => { if (S.dirty && !confirm('저장하지 않은 변경 내용이 있습니다. 새로 만들까요?')) return; $('#dlgNew').showModal(); };
  $('#nCancel').onclick = () => $('#dlgNew').close();
  $('#fNew').onsubmit = () => { newDeck($('#nRatio').value); };
  $('#bOpen').onclick = () => { $('#fileOpen').value = ''; $('#fileOpen').click(); };
  $('#fileOpen').onchange = e => importFile(e.target.files[0]);
  $('#bSave').onclick = savePptx;
  $('#bUndo').onclick = undo; $('#bRedo').onclick = redo;
  $('#fname').onclick = () => { const n = prompt('파일 이름', S.name.replace(/\.pptx?$/i, '')); if (n) { S.name = n.replace(/[\\/:*?"<>|]/g, '') + '.pptx'; S.imported = false; updateTitle(); autosave(); } };
  $('#mEdit').onclick = () => setMode('edit'); $('#mLive').onclick = () => setMode('live');
  $('#outChip').onclick = openOutput; $('#lOpen').onclick = openOutput;

  // 슬라이드 목록 버튼
  $('#sAdd').onclick = () => addSlide(false); $('#sDup').onclick = () => addSlide(true); $('#sDel').onclick = delSlide;
  $('#sHide').onclick = toggleHide; $('#sUp').onclick = () => moveSlide(S.cur, S.cur - 1); $('#sDown').onclick = () => moveSlide(S.cur, S.cur + 1);

  // 추가 도구
  $('#aText').onclick = addText; $('#aRect').onclick = addRect; $('#aImg').onclick = () => pickImage(false);
  $('#aLyric').onclick = () => { finishEdit(); $('#dlgText').showModal(); $('#tTxt').focus(); };
  $('#tCancel').onclick = () => $('#dlgText').close();
  $('#fText').onsubmit = e => { if (!makeTextSlides()) { e.preventDefault(); } };
  $('#fileImg').onchange = e => { const f = e.target.files[0]; if (f) addImageFile(f, imgAsBg); };

  // 슬라이드 배경
  $('#bgColor').oninput = e => { curSlide().bg.color = e.target.value.slice(1).toUpperCase(); renderEditor(); refreshThumb(S.cur); };
  $('#bgColor').onchange = () => { commit(); };
  $('#bgImg').onclick = () => pickImage(true);
  $('#bgNone').onclick = () => { finishEdit(); curSlide().bg.img = null; commit(); renderEditor(); };
  $('#bgAll').onclick = () => { finishEdit(); const b = curSlide().bg; S.slides.forEach(s => s.bg = { color: b.color, img: b.img }); commit(); fullRender(); toast('모든 슬라이드에 배경을 적용했습니다'); };

  // 글자 서식
  $('#fFont').onchange = e => fmtFont(e.target.value);
  $('#fSize').onchange = e => fmtSize(+e.target.value || 44, false);
  $('#fPlus').onclick = () => fmtSize(2, true); $('#fMinus').onclick = () => fmtSize(-2, true);
  $('#fB').onclick = () => fmtToggle('b'); $('#fI').onclick = () => fmtToggle('i');
  $('#aL').onclick = () => fmtAlign('left'); $('#aC').onclick = () => fmtAlign('center'); $('#aR').onclick = () => fmtAlign('right');
  $('#vT').onclick = () => fmtVA('t'); $('#vM').onclick = () => fmtVA('m'); $('#vB').onclick = () => fmtVA('b');
  $('#fLh').onchange = e => fmtLh(e.target.value);
  $('#fColor').onchange = e => fmtColor(e.target.value.slice(1).toUpperCase());
  $('#fShadow').onchange = e => { finishEdit(); mut(sh => sh.sh = e.target.checked); };
  $('#fillOn').onchange = e => { finishEdit(); mut(sh => { sh.fill = e.target.checked ? ($('#fillColor').value.slice(1).toUpperCase()) : null; if (e.target.checked && sh.fa == null) sh.fa = 1; }); };
  $('#fillColor').onchange = e => { finishEdit(); mut(sh => sh.fill = e.target.value.slice(1).toUpperCase()); };
  $('#fillA').oninput = e => { const sh = curShape(); if (!sh) return; sh.fa = e.target.value / 100; if (!sh.fill) { sh.fill = '000000'; $('#fillOn').checked = true; } const d = $(`#stageMain .shape[data-id="${sh.id}"]`); if (d) { const n = parseInt(sh.fill, 16); d.style.background = `rgba(${(n >> 16) & 255},${(n >> 8) & 255},${n & 255},${sh.fa})`; } };
  $('#fillA').onchange = () => { commit(); renderEditor(); };

  // 개체
  $('#oFront').onclick = () => zOrder(true); $('#oBack').onclick = () => zOrder(false);
  $('#oCenterH').onclick = () => { finishEdit(); mut(sh => sh.x = (S.W - sh.w) / 2); };
  $('#oCenterV').onclick = () => { finishEdit(); mut(sh => sh.y = (S.H - sh.h) / 2); };
  $('#oFit').onclick = () => { finishEdit(); fitShape(); };
  $('#oDup').onclick = dupShape; $('#oDel').onclick = delShape;
  $('#oLock').onclick = () => { finishEdit(); mut(sh => sh.lock = !sh.lock); };

  // 진행
  $('#lNext').onclick = () => handleKey('next'); $('#lPrev').onclick = () => handleKey('prev'); $('#lBlank').onclick = toggleBlank;

  // 스테이지 마우스
  const st = $('#stageMain');
  st.addEventListener('pointerdown', e => {
    if (S.mode !== 'edit') return;
    if (editingEl && editingEl.contains(e.target)) return;
    const hd = e.target.closest('.hd');
    if (hd) { e.preventDefault(); startResize(e, hd.dataset.h); return; }
    const se = e.target.closest('.shape'); const sh = se && findShape(se.dataset.id);
    if (editingEl) finishEdit();
    if (sh && !sh.lock) { e.preventDefault(); if (S.sel !== sh.id) select(sh.id); startMove(e, sh); }
    else if (S.sel) select(null);
  });
  st.addEventListener('dblclick', e => {
    const se = e.target.closest('.shape'); const sh = se && findShape(se.dataset.id);
    if (sh && sh.type === 'text' && !sh.lock) startEdit(sh, false);
  });

  // 키보드 / 붙여넣기 / 드롭
  document.addEventListener('keydown', onKey);
  document.addEventListener('paste', e => {
    if (editingEl || S.mode !== 'edit') return;
    const f = [...(e.clipboardData?.files || [])].find(x => x.type.startsWith('image/'));
    if (f) { e.preventDefault(); addImageFile(f, false); }
  });
  let dragN = 0;
  addEventListener('dragenter', e => { if (e.dataTransfer && [...e.dataTransfer.types].includes('Files')) { dragN++; $('#drop').hidden = false; } });
  addEventListener('dragleave', () => { dragN = Math.max(0, dragN - 1); if (!dragN) $('#drop').hidden = true; });
  addEventListener('dragover', e => { if (e.dataTransfer && [...e.dataTransfer.types].includes('Files')) e.preventDefault(); });
  addEventListener('drop', e => {
    dragN = 0; $('#drop').hidden = true;
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]; if (!f) return; e.preventDefault();
    if (/\.pptx?$/i.test(f.name)) importFile(f); else if (f.type.startsWith('image/') && S.mode === 'edit') addImageFile(f, false);
  });
  new ResizeObserver(() => { fitStage(); }).observe($('#stageWrap'));
  addEventListener('beforeunload', e => { if (S.dirty) { e.preventDefault(); e.returnValue = ''; } });
  addEventListener('pagehide', () => { try { autosave(); } catch (e) { } });
}

async function boot() {
  if (isOutput) { initOutput(); return; }
  initMain();
  const saved = await idbGet('autosave');
  if (saved && saved.slides && saved.slides.length) { loadState(saved); toast('이전 작업을 불러왔습니다'); }
  else { S.slides = [mkSlide({ color: '000000' })]; const sd = S.slides[0]; sd.shapes.push(mkText(sd, { text: '예배 슬라이드', sz: 60 })); resetHist(); }
  fullRender();
  changed.skipFirst = true; S.dirty = false; updateTitle();
  $('#bUndo').disabled = true; $('#bRedo').disabled = true;
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) navigator.serviceWorker.register('sw.js').catch(() => { });
}
boot();
